//! Password-protected (ECMA-376 encrypted) .docx files, port of
//! apps/docs/src/main/docx-encryption.ts.
//!
//! An encrypted docx is a CFB (OLE2) container holding the real zip as an
//! `EncryptedPackage` stream. Word and WPS write Agile (AES-256/SHA-512) or
//! Standard (AES-128/SHA-1) encryption; both open here (office-crypto), and
//! saves are written with Agile encryption like Word 2013+
//! (ms-offcrypto-writer).
//!
//! Passwords live in memory only, per document window, as in the Electron
//! build: the password of the bytes on disk (used for reopening and for
//! recovery copies) and the password the user chose for the next save
//! (Review > Protect), which only takes effect once that save lands.

use std::collections::{HashMap, HashSet};
use std::io::Cursor;
use std::path::{Path, PathBuf};
use std::sync::{LazyLock, Mutex};

/// CFB signature: an encrypted package, not a zip.
pub fn is_encrypted(bytes: &[u8]) -> bool {
    bytes.starts_with(&[0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1])
}

/// Why a decrypt failed, in the renderer's `DecryptOpenResult` words.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum DecryptFail {
    WrongPassword,
    Unsupported,
}

impl DecryptFail {
    pub fn reason(self) -> &'static str {
        match self {
            DecryptFail::WrongPassword => "wrong-password",
            DecryptFail::Unsupported => "unsupported",
        }
    }
}

/// The plain docx inside an encrypted package. office-crypto does not check
/// the password verifier, so a wrong password shows as bytes that are not a
/// zip.
pub fn decrypt(bytes: &[u8], password: &str) -> Result<Vec<u8>, DecryptFail> {
    match office_crypto::decrypt_from_bytes(bytes.to_vec(), password) {
        Ok(plain) if plain.starts_with(b"PK\x03\x04") => Ok(plain),
        Ok(_) => Err(DecryptFail::WrongPassword),
        Err(office_crypto::DecryptError::Unimplemented(_)) => Err(DecryptFail::Unsupported),
        // a wrong password can also break the padding of the last segment
        Err(office_crypto::DecryptError::InvalidStructure) => Err(DecryptFail::WrongPassword),
        Err(_) => Err(DecryptFail::Unsupported),
    }
}

/// Agile-encrypt a plain docx with `password`.
pub fn encrypt(plain: &[u8], password: &str) -> std::io::Result<Vec<u8>> {
    use std::io::Write as _;
    let mut rng = rand::rng();
    let mut writer = ms_offcrypto_writer::Ecma376AgileWriter::create(
        &mut rng,
        password,
        Cursor::new(Vec::new()),
    )?;
    writer.write_all(plain)?;
    Ok(writer.into_inner()?.into_inner())
}

#[derive(Clone, Debug)]
struct Intent {
    password: Option<String>,
    revision: u64,
}

#[derive(Default)]
struct WindowPasswords {
    /// password that decrypts the bytes on disk, by path
    disk: HashMap<PathBuf, String>,
    /// desired password for the next save of an existing document, by path
    desired: HashMap<PathBuf, Intent>,
    /// desired password for the first save of a pathless document
    pending_new: Option<Intent>,
    /// paths whose on-disk bytes are encrypted
    disk_encrypted: HashSet<PathBuf>,
}

struct Store {
    windows: HashMap<String, WindowPasswords>,
    next_revision: u64,
}

static STORE: LazyLock<Mutex<Store>> = LazyLock::new(|| {
    Mutex::new(Store {
        windows: HashMap::new(),
        next_revision: 1,
    })
});

fn with_window<T>(label: &str, f: impl FnOnce(&mut WindowPasswords) -> T) -> T {
    let mut store = STORE.lock().unwrap();
    f(store.windows.entry(label.to_string()).or_default())
}

/// Record the on-disk password after an open (None: the file is plain).
pub fn remember_disk(label: &str, path: &Path, password: Option<&str>) {
    with_window(label, |w| {
        match password {
            Some(p) => w.disk.insert(path.to_path_buf(), p.to_string()),
            None => w.disk.remove(path),
        };
        mark_disk_encrypted(w, path, password.is_some());
    });
}

fn mark_disk_encrypted(w: &mut WindowPasswords, path: &Path, encrypted: bool) {
    if encrypted {
        w.disk_encrypted.insert(path.to_path_buf());
    } else {
        w.disk_encrypted.remove(path);
    }
}

/// Password for the bytes on disk, or None for a plain document.
pub fn disk_password(label: &str, path: &Path) -> Option<String> {
    with_window(label, |w| w.disk.get(path).cloned())
}

/// Review > Protect: the desired password for the next save (None clears it).
pub fn set_desired(label: &str, path: Option<&Path>, password: Option<String>) {
    let mut store = STORE.lock().unwrap();
    let revision = store.next_revision;
    store.next_revision += 1;
    let w = store.windows.entry(label.to_string()).or_default();
    let intent = Intent { password, revision };
    match path {
        Some(path) => {
            w.desired.insert(path.to_path_buf(), intent);
        }
        None => w.pending_new = Some(intent),
    }
}

/// The last revision handed out, captured before a document swap.
pub fn current_revision() -> u64 {
    STORE.lock().unwrap().next_revision - 1
}

/// Drop intents recorded up to `through` (the renderer took another document).
pub fn discard_intents(label: &str, through: u64) {
    with_window(label, |w| {
        w.desired.retain(|_, intent| intent.revision > through);
        if w.pending_new
            .as_ref()
            .is_some_and(|i| i.revision <= through)
        {
            w.pending_new = None;
        }
    });
}

/// The password state a save starts from.
#[derive(Clone, Debug)]
pub struct SaveSnapshot {
    source: Option<PathBuf>,
    pub password: Option<String>,
    revision: Option<u64>,
}

pub fn snapshot(label: &str, source: Option<&Path>) -> SaveSnapshot {
    with_window(label, |w| {
        let intent = match source {
            Some(path) => w.desired.get(path).cloned(),
            None => w.pending_new.clone(),
        };
        let password = match &intent {
            Some(intent) => intent.password.clone(),
            None => source.and_then(|p| w.disk.get(p).cloned()),
        };
        SaveSnapshot {
            source: source.map(Path::to_path_buf),
            password,
            revision: intent.map(|i| i.revision),
        }
    })
}

/// Bytes to write for a save: encrypted when the snapshot has a password.
pub fn bytes_for_save(snapshot: &SaveSnapshot, plain: Vec<u8>) -> std::io::Result<Vec<u8>> {
    match &snapshot.password {
        Some(password) => encrypt(&plain, password),
        None => Ok(plain),
    }
}

/// After the write landed: the saved path's disk password is the snapshot's,
/// and an intent recorded while the save ran stays for the next save.
/// Returns whether such an intent remains for `saved`.
pub fn commit_save(label: &str, snap: &SaveSnapshot, saved: &Path) -> bool {
    with_window(label, |w| {
        match &snap.password {
            Some(p) => w.disk.insert(saved.to_path_buf(), p.clone()),
            None => w.disk.remove(saved),
        };
        mark_disk_encrypted(w, saved, snap.password.is_some());
        match &snap.source {
            None => {
                let current = w.pending_new.take();
                w.desired.remove(saved);
                if let Some(current) = current {
                    if Some(current.revision) != snap.revision {
                        w.desired.insert(saved.to_path_buf(), current);
                    }
                }
            }
            Some(source) if source == saved => {
                if w.desired.get(source).map(|i| i.revision) == snap.revision {
                    w.desired.remove(source);
                }
            }
            Some(source) => {
                let current = w.desired.remove(source);
                w.desired.remove(saved);
                if let Some(current) = current {
                    if Some(current.revision) != snap.revision {
                        w.desired.insert(saved.to_path_buf(), current);
                    }
                }
            }
        }
        w.desired.contains_key(saved)
    })
}

/// Recovery copies follow the disk: encrypted with the disk password when the
/// file on disk is encrypted, and skipped (None) if that password is missing,
/// so plaintext never lands next to an encrypted original.
pub fn recovery_bytes(label: &str, path: &Path, plain: Vec<u8>) -> Option<Vec<u8>> {
    let (encrypted, password) = with_window(label, |w| {
        (w.disk_encrypted.contains(path), w.disk.get(path).cloned())
    });
    if !encrypted {
        return Some(plain);
    }
    encrypt(&plain, &password?).ok()
}

/// The window closed: its passwords go with it.
pub fn forget(label: &str) {
    STORE.lock().unwrap().windows.remove(label);
}

#[cfg(test)]
mod tests {
    use super::*;

    fn tiny_docx() -> Vec<u8> {
        // a zip header is all the checks look at; real content round-trips too
        let mut bytes = b"PK\x03\x04".to_vec();
        bytes.extend((0..10_000u32).map(|i| (i % 251) as u8));
        bytes
    }

    #[test]
    fn round_trips_through_agile_encryption() {
        let plain = tiny_docx();
        let sealed = encrypt(&plain, "Vật lí 10").unwrap();
        assert!(is_encrypted(&sealed));
        assert_eq!(decrypt(&sealed, "Vật lí 10").unwrap(), plain);
        assert_eq!(decrypt(&sealed, "wrong"), Err(DecryptFail::WrongPassword));
    }

    #[test]
    fn plain_bytes_are_not_encrypted() {
        assert!(!is_encrypted(&tiny_docx()));
    }

    #[test]
    fn save_uses_the_intent_and_keeps_a_newer_one() {
        let label = "test-intents";
        let path = Path::new("/tmp/a.docx");
        remember_disk(label, path, None);
        set_desired(label, Some(path), Some("one".into()));
        let snap = snapshot(label, Some(path));
        assert_eq!(snap.password.as_deref(), Some("one"));
        // the user changes the password again while the save is in flight
        set_desired(label, Some(path), Some("two".into()));
        assert!(commit_save(label, &snap, path));
        assert_eq!(disk_password(label, path).as_deref(), Some("one"));
        let next = snapshot(label, Some(path));
        assert_eq!(next.password.as_deref(), Some("two"));
        assert!(!commit_save(label, &next, path));
        // no intent left: the disk password carries over
        assert_eq!(snapshot(label, Some(path)).password.as_deref(), Some("two"));
        forget(label);
    }

    #[test]
    fn first_save_takes_the_pending_password() {
        let label = "test-new";
        set_desired(label, None, Some("pw".into()));
        let snap = snapshot(label, None);
        assert_eq!(snap.password.as_deref(), Some("pw"));
        let saved = Path::new("/tmp/new.docx");
        assert!(!commit_save(label, &snap, saved));
        assert_eq!(disk_password(label, saved).as_deref(), Some("pw"));
        forget(label);
    }

    #[test]
    fn discard_keeps_intents_after_the_cutoff() {
        let label = "test-discard";
        let a = Path::new("/tmp/x.docx");
        set_desired(label, Some(a), Some("old".into()));
        let cut = current_revision();
        set_desired(label, None, Some("new".into()));
        discard_intents(label, cut);
        assert_eq!(snapshot(label, Some(a)).password, None);
        assert_eq!(snapshot(label, None).password.as_deref(), Some("new"));
        forget(label);
    }

    #[test]
    fn recovery_copies_follow_the_disk() {
        let label = "test-recovery";
        let path = Path::new("/tmp/r.docx");
        remember_disk(label, path, Some("pw"));
        let copy = recovery_bytes(label, path, tiny_docx()).unwrap();
        assert!(is_encrypted(&copy));
        assert_eq!(decrypt(&copy, "pw").unwrap(), tiny_docx());
        remember_disk(label, path, None);
        assert!(!is_encrypted(
            &recovery_bytes(label, path, tiny_docx()).unwrap()
        ));
        forget(label);
    }
}
