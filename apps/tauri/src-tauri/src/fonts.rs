//! Installed-font metrics for the Docs editor (`docs:font-metrics`,
//! `docs:font-aliases`): a Rust port of packages/font-metrics (sfnt.ts and
//! metrics.ts), which the Electron main process answers with Node `fs`.
//!
//! The Docs pagination reads each family's vertical metrics (hhea, OS/2 typo
//! and win groups) to reproduce Word's line heights, so this must give the
//! same answers as the TypeScript package for the same installed fonts:
//! exact family-name matching after normalization, the Regular-ish face of a
//! family, every face of a .ttc collection, small targeted table reads.

use std::collections::{HashMap, HashSet};
use std::fs::File;
use std::io::{Read, Seek, SeekFrom};
use std::path::{Path, PathBuf};
use std::sync::{LazyLock, Mutex};

use serde::Serialize;

/// Same as `norm` in sfnt.ts: NFKC-folded, lower case, no spaces, dashes or
/// underscores. Only the compatibility folds family names actually use are
/// applied (full-width ASCII and the ideographic space).
pub fn norm(s: &str) -> String {
    s.chars()
        .map(|c| match c {
            '\u{FF01}'..='\u{FF5E}' => char::from_u32(c as u32 - 0xFEE0).unwrap_or(c),
            '\u{3000}' => ' ',
            _ => c,
        })
        .flat_map(char::to_lowercase)
        .filter(|c| !c.is_whitespace() && *c != '-' && *c != '_')
        .collect()
}

#[derive(Clone, Debug, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct FaceVerticalMetrics {
    pub units_per_em: u16,
    pub hhea_ascender: i16,
    pub hhea_descender: i16,
    pub hhea_line_gap: i16,
    pub typo_ascender: Option<i16>,
    pub typo_descender: Option<i16>,
    pub typo_line_gap: Option<i16>,
    pub win_ascent: Option<u16>,
    pub win_descent: Option<u16>,
    pub use_typo_metrics: bool,
    pub x_avg_char_width: Option<i16>,
    pub code_page_range1: Option<u32>,
}

#[derive(Clone, Debug)]
struct FamilyRecord {
    name: String,
    name_id: u16,
    platform: u16,
    language: u16,
}

#[derive(Default)]
struct FaceNames {
    ps: Vec<String>,
    families: Vec<String>,
    subfamilies: Vec<String>,
    family_records: Vec<FamilyRecord>,
}

#[derive(Clone, Debug)]
struct FaceRef {
    path: PathBuf,
    offset: u64,
    style: String,
    records: Vec<FamilyRecord>,
}

#[derive(Default)]
struct FontIndex {
    by_family: HashMap<String, Vec<FaceRef>>,
}

const TTC_TAG: u32 = 0x7474_6366;
const SFNT_FLAVORS: [u32; 3] = [0x0001_0000, 0x7472_7565, 0x4f54_544f];

fn be16(b: &[u8], at: usize) -> u16 {
    u16::from_be_bytes([b[at], b[at + 1]])
}

fn be32(b: &[u8], at: usize) -> u32 {
    u32::from_be_bytes([b[at], b[at + 1], b[at + 2], b[at + 3]])
}

fn read_at(file: &mut File, pos: u64, len: usize) -> std::io::Result<Vec<u8>> {
    let mut buf = vec![0u8; len];
    file.seek(SeekFrom::Start(pos))?;
    file.read_exact(&mut buf)?;
    Ok(buf)
}

type TableDir = HashMap<[u8; 4], (u64, usize)>;

fn read_table_dir(file: &mut File, offset: u64) -> std::io::Result<Option<TableDir>> {
    let head = read_at(file, offset, 12)?;
    if !SFNT_FLAVORS.contains(&be32(&head, 0)) {
        return Ok(None);
    }
    let count = be16(&head, 4) as usize;
    if count == 0 || count > 64 {
        return Ok(None);
    }
    let dir = read_at(file, offset + 12, 16 * count)?;
    let mut tables = HashMap::new();
    for t in 0..count {
        let tag = [
            dir[16 * t],
            dir[16 * t + 1],
            dir[16 * t + 2],
            dir[16 * t + 3],
        ];
        tables.insert(
            tag,
            (
                be32(&dir, 16 * t + 8) as u64,
                be32(&dir, 16 * t + 12) as usize,
            ),
        );
    }
    Ok(Some(tables))
}

fn read_table(
    file: &mut File,
    tables: &TableDir,
    tag: &[u8; 4],
    max_len: usize,
) -> std::io::Result<Option<Vec<u8>>> {
    match tables.get(tag) {
        Some(&(off, len)) if len >= 2 && len <= max_len => read_at(file, off, len).map(Some),
        _ => Ok(None),
    }
}

fn is_canonical_record(platform: u16, language: u16) -> bool {
    match platform {
        0 | 3 => language == 0 || language == 0x0409,
        1 => language == 0,
        _ => false,
    }
}

fn utf16be(bytes: &[u8]) -> String {
    let units: Vec<u16> = bytes
        .chunks_exact(2)
        .map(|c| u16::from_be_bytes([c[0], c[1]]))
        .collect();
    String::from_utf16_lossy(&units)
}

fn parse_names(buf: &[u8]) -> FaceNames {
    let mut out = FaceNames::default();
    if buf.len() < 6 {
        return out;
    }
    let count = be16(buf, 2) as usize;
    let str_base = be16(buf, 4) as usize;
    for i in 0..count {
        let r = 6 + 12 * i;
        if r + 12 > buf.len() {
            break;
        }
        let platform = be16(buf, r);
        let encoding = be16(buf, r + 2);
        let language = be16(buf, r + 4);
        let name_id = be16(buf, r + 6);
        let is_family = name_id == 1 || name_id == 16;
        let list = match name_id {
            6 => &mut out.ps,
            1 | 16 => &mut out.families,
            2 | 17 => &mut out.subfamilies,
            _ => continue,
        };
        let len = be16(buf, r + 8) as usize;
        let off = str_base + be16(buf, r + 10) as usize;
        if off + len > buf.len() {
            continue;
        }
        let raw = &buf[off..off + len];
        let s = if platform == 0 || platform == 3 {
            utf16be(raw)
        } else if platform == 1 && encoding == 0 {
            raw.iter().map(|&b| b as char).collect()
        } else {
            continue;
        };
        if s.is_empty() {
            continue;
        }
        if !list.contains(&s) {
            list.push(s.clone());
        }
        if is_family {
            out.family_records.push(FamilyRecord {
                name: s,
                name_id,
                platform,
                language,
            });
        }
    }
    out
}

fn face_offsets(file: &mut File) -> std::io::Result<Vec<u64>> {
    if be32(&read_at(file, 0, 4)?, 0) != TTC_TAG {
        return Ok(vec![0]);
    }
    let n = be32(&read_at(file, 8, 4)?, 0) as usize;
    if n > 64 {
        return Ok(Vec::new());
    }
    let o = read_at(file, 12, 4 * n)?;
    Ok((0..n).map(|i| be32(&o, 4 * i) as u64).collect())
}

fn index_file(path: &Path, index: &mut FontIndex) {
    let Ok(mut file) = File::open(path) else {
        return;
    };
    let Ok(offsets) = face_offsets(&mut file) else {
        return;
    };
    for offset in offsets {
        let names = (|| -> std::io::Result<Option<FaceNames>> {
            let Some(tables) = read_table_dir(&mut file, offset)? else {
                return Ok(None);
            };
            Ok(read_table(&mut file, &tables, b"name", 1 << 20)?
                .filter(|b| b.len() >= 6)
                .map(|b| parse_names(&b)))
        })();
        let Ok(Some(names)) = names else { continue };
        let style_text: Vec<&str> = names
            .families
            .iter()
            .chain(names.subfamilies.iter())
            .map(String::as_str)
            .collect();
        let face = FaceRef {
            path: path.to_path_buf(),
            offset,
            style: norm(&style_text.join(" ")),
            records: names.family_records.clone(),
        };
        for family in &names.families {
            index
                .by_family
                .entry(norm(family))
                .or_default()
                .push(face.clone());
        }
        let _ = &names.ps;
    }
}

fn font_files(dir: &Path, depth: u32, out: &mut Vec<PathBuf>) {
    let Ok(entries) = std::fs::read_dir(dir) else {
        return;
    };
    for entry in entries.flatten() {
        let full = entry.path();
        // follows symlinks, like the stat in sfnt.ts
        let Ok(meta) = std::fs::metadata(&full) else {
            continue;
        };
        if meta.is_dir() {
            if depth > 0 {
                font_files(&full, depth - 1, out);
            }
        } else if meta.is_file() {
            let ext = full
                .extension()
                .and_then(|e| e.to_str())
                .map(str::to_ascii_lowercase);
            if matches!(ext.as_deref(), Some("ttf" | "otf" | "ttc" | "otc")) {
                out.push(full);
            }
        }
    }
}

/// AssetsV2 font catalogs, newest version first (sfnt.ts appleFontAssetRoots).
fn apple_font_asset_roots(assets_v2: &Path) -> Vec<PathBuf> {
    let mut roots: Vec<(PathBuf, u32, usize)> = Vec::new();
    let bases = [
        assets_v2.to_path_buf(),
        assets_v2.join("PreinstalledAssetsV2/InstallWithOs"),
    ];
    for (rank, base) in bases.iter().enumerate() {
        let Ok(entries) = std::fs::read_dir(base) else {
            continue;
        };
        for entry in entries.flatten() {
            let name = entry.file_name().to_string_lossy().to_string();
            if let Some(ver) = name
                .strip_prefix("com_apple_MobileAsset_Font")
                .and_then(|v| v.parse::<u32>().ok())
            {
                roots.push((base.join(&name), ver, rank));
            }
        }
    }
    roots.sort_by(|a, b| b.1.cmp(&a.1).then(a.2.cmp(&b.2)));
    roots.into_iter().map(|r| r.0).collect()
}

fn font_dirs() -> Vec<PathBuf> {
    let home = std::env::var_os("HOME").map(PathBuf::from);
    let mut dirs = Vec::new();
    if cfg!(target_os = "macos") {
        dirs.push(PathBuf::from("/System/Library/Fonts"));
        dirs.push(PathBuf::from("/System/Library/Fonts/Supplemental"));
        dirs.push(PathBuf::from("/Library/Fonts"));
        if let Some(home) = &home {
            dirs.push(home.join("Library/Fonts"));
        }
        dirs.extend(apple_font_asset_roots(Path::new(
            "/System/Library/AssetsV2",
        )));
    } else {
        dirs.push(PathBuf::from("/usr/share/fonts"));
        dirs.push(PathBuf::from("/usr/local/share/fonts"));
        if let Some(home) = &home {
            dirs.push(home.join(".fonts"));
        }
    }
    dirs
}

static INDEX: LazyLock<FontIndex> = LazyLock::new(|| {
    let mut index = FontIndex::default();
    for dir in font_dirs() {
        let mut files = Vec::new();
        font_files(&dir, 2, &mut files);
        for file in files {
            index_file(&file, &mut index);
        }
    }
    index
});

static METRICS: LazyLock<Mutex<HashMap<String, Option<FaceVerticalMetrics>>>> =
    LazyLock::new(|| Mutex::new(HashMap::new()));

/// sfnt.ts styleTokens.
fn style_tokens(text: &str) -> Vec<&'static str> {
    const ALTERNATIVES: [&str; 13] = [
        "semibold",
        "extrabold",
        "demibold",
        "demi",
        "bold",
        "italic",
        "oblique",
        "light",
        "thin",
        "medium",
        "heavy",
        "black",
        "regular",
    ];
    let s = norm(text);
    let bytes = s.as_bytes();
    let mut out = Vec::new();
    let mut i = 0;
    'scan: while i < bytes.len() {
        for alt in ALTERNATIVES {
            if s[i..].starts_with(alt) {
                out.push(match alt {
                    "oblique" => "italic",
                    "demi" => "demibold",
                    other => other,
                });
                i += alt.len();
                continue 'scan;
            }
        }
        // `w\d`: Hiragino-style weight numbers
        if bytes[i] == b'w' && i + 1 < bytes.len() && bytes[i + 1].is_ascii_digit() {
            out.push(match bytes[i + 1] {
                b'0' => "w0",
                b'1' => "w1",
                b'2' => "w2",
                b'3' => "w3",
                b'4' => "w4",
                b'5' => "w5",
                b'6' => "w6",
                b'7' => "w7",
                b'8' => "w8",
                _ => "w9",
            });
            i += 2;
            continue;
        }
        // advance one whole character (names can be non-ASCII)
        i += s[i..].chars().next().map_or(1, char::len_utf8);
    }
    out
}

/// sfnt.ts styleScore with no wanted tokens: the Regular-ish face wins.
fn regular_score(face: &FaceRef) -> i32 {
    const REGULARISH: [&str; 4] = ["regular", "medium", "w3", "w4"];
    let have = style_tokens(&face.style);
    let extras = have.iter().filter(|t| !REGULARISH.contains(t)).count() as i32;
    let bonus = i32::from(have.iter().any(|t| REGULARISH.contains(t)));
    bonus - extras
}

fn parse_face_metrics(path: &Path, offset: u64) -> std::io::Result<Option<FaceVerticalMetrics>> {
    let mut file = File::open(path)?;
    let Some(tables) = read_table_dir(&mut file, offset)? else {
        return Ok(None);
    };
    let head = read_table(&mut file, &tables, b"head", 512)?;
    let hhea = read_table(&mut file, &tables, b"hhea", 512)?;
    let (Some(head), Some(hhea)) = (head, hhea) else {
        return Ok(None);
    };
    if head.len() < 20 || hhea.len() < 10 {
        return Ok(None);
    }
    let units_per_em = be16(&head, 18);
    if units_per_em == 0 {
        return Ok(None);
    }
    let os2 = read_table(&mut file, &tables, b"OS/2", 512)?;
    let os2 = os2.as_deref();
    let len = os2.map_or(0, <[u8]>::len);
    let i16_at = |at: usize| os2.map(|b| be16(b, at) as i16);
    Ok(Some(FaceVerticalMetrics {
        units_per_em,
        hhea_ascender: be16(&hhea, 4) as i16,
        hhea_descender: be16(&hhea, 6) as i16,
        hhea_line_gap: be16(&hhea, 8) as i16,
        typo_ascender: if len >= 74 { i16_at(68) } else { None },
        typo_descender: if len >= 74 { i16_at(70) } else { None },
        typo_line_gap: if len >= 74 { i16_at(72) } else { None },
        win_ascent: if len >= 78 {
            os2.map(|b| be16(b, 74))
        } else {
            None
        },
        win_descent: if len >= 78 {
            os2.map(|b| be16(b, 76))
        } else {
            None
        },
        use_typo_metrics: len >= 64 && os2.is_some_and(|b| be16(b, 62) & 0x80 != 0),
        x_avg_char_width: if len >= 4 { i16_at(2) } else { None },
        code_page_range1: if len >= 82 {
            os2.map(|b| be32(b, 78))
        } else {
            None
        },
    }))
}

/// metrics.ts familyVerticalMetrics: the Regular-ish face of an installed
/// family (exact normalized name), or None when it is not installed.
pub fn family_vertical_metrics(family: &str) -> Option<FaceVerticalMetrics> {
    let key = norm(family);
    if key.is_empty() {
        return None;
    }
    if let Some(hit) = METRICS.lock().unwrap().get(&key) {
        return hit.clone();
    }
    let face = INDEX.by_family.get(&key).and_then(|faces| {
        // stable sort, best first, like the TS sort on a copy
        let mut ranked: Vec<&FaceRef> = faces.iter().collect();
        ranked.sort_by_key(|f| std::cmp::Reverse(regular_score(f)));
        ranked.first().copied()
    });
    let metrics = face.and_then(|f| parse_face_metrics(&f.path, f.offset).ok().flatten());
    METRICS.lock().unwrap().insert(key, metrics.clone());
    metrics
}

/// sfnt.ts familyAliases: the other spellings of the same family slot, the
/// canonical (en-US) ones first.
pub fn family_aliases(name: &str) -> Vec<String> {
    let key = norm(name);
    if key.is_empty() {
        return Vec::new();
    }
    let Some(faces) = INDEX.by_family.get(&key) else {
        return Vec::new();
    };
    let mut canonical = Vec::new();
    let mut localized = Vec::new();
    let mut seen: HashSet<String> = HashSet::from([key.clone()]);
    for face in faces {
        let slots: HashSet<(u16, u16)> = face
            .records
            .iter()
            .filter(|r| norm(&r.name) == key)
            .map(|r| (r.platform, r.name_id))
            .collect();
        if slots.is_empty() {
            continue;
        }
        for record in &face.records {
            if !slots.contains(&(record.platform, record.name_id)) {
                continue;
            }
            if !seen.insert(norm(&record.name)) {
                continue;
            }
            if is_canonical_record(record.platform, record.language) {
                canonical.push(record.name.clone());
            } else {
                localized.push(record.name.clone());
            }
        }
    }
    canonical.extend(localized);
    canonical
}

/// Build the font index off the UI thread before the first document needs it.
pub fn warm_up() {
    std::thread::spawn(|| {
        LazyLock::force(&INDEX);
    });
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn norm_matches_the_typescript_folding() {
        assert_eq!(norm("Times New Roman"), "timesnewroman");
        assert_eq!(norm("Noto_Sans-CJK SC"), "notosanscjksc");
        assert_eq!(norm("\u{FF2D}\u{FF33} Mincho"), "msmincho");
    }

    #[test]
    fn style_tokens_take_the_longest_alternative() {
        assert_eq!(style_tokens("Arial Bold Italic"), vec!["bold", "italic"]);
        assert_eq!(style_tokens("Foo Demibold"), vec!["demibold"]);
        assert_eq!(style_tokens("Helvetica Oblique"), vec!["italic"]);
        assert_eq!(style_tokens("Hiragino Sans W3"), vec!["w3"]);
    }

    #[test]
    fn regular_face_outranks_bold() {
        let face = |style: &str| FaceRef {
            path: PathBuf::new(),
            offset: 0,
            style: norm(style),
            records: Vec::new(),
        };
        assert!(regular_score(&face("Arial Regular")) > regular_score(&face("Arial Bold")));
        assert!(regular_score(&face("Arial")) > regular_score(&face("Arial Italic")));
    }

    #[test]
    fn name_table_records_keep_platform_and_language() {
        // one Windows en-US family record "Ab" (UTF-16BE)
        let mut buf = vec![0, 0, 0, 1, 0, 18];
        buf.extend_from_slice(&[0, 3, 0, 1, 0x04, 0x09, 0, 1, 0, 4, 0, 0]);
        buf.extend_from_slice(&[0, b'A', 0, b'b']);
        let names = parse_names(&buf);
        assert_eq!(names.families, vec!["Ab".to_string()]);
        assert_eq!(names.family_records[0].language, 0x0409);
        assert!(is_canonical_record(3, 0x0409));
    }

    #[test]
    fn installed_fonts_parse_when_present() {
        // smoke test against whatever the machine has; skipped without fonts
        let Some((family, _)) = INDEX.by_family.iter().next() else {
            return;
        };
        let _ = family_vertical_metrics(family);
        let _ = family_aliases(family);
    }
}
