#!/bin/sh
# deb/rpm post-install. Replaces electron-builder's default template, so its
# chrome-sandbox and AppArmor steps are repeated here (genoffice#2150).
set -e
for app in "/opt/DTOffice" "/opt/DT Office" /opt/GenOffice; do
  [ -d "$app" ] && break
done
# Chromium aborts when the SUID helper exists without 4755; Chrome's deb sets it unconditionally.
[ -f "$app/chrome-sandbox" ] && { chown root:root "$app/chrome-sandbox" 2>/dev/null || true; chmod 4755 "$app/chrome-sandbox" 2>/dev/null || true; }
# Ubuntu 24.04+ restricts unprivileged userns; --skip-kernel-load doubles as the abi/4.0 check.
profile_src="$app/resources/apparmor-profile"
profile_dst="/etc/apparmor.d/genoffice"
if [ -f "$profile_src" ] && apparmor_status --enabled >/dev/null 2>&1; then
  if apparmor_parser --skip-kernel-load --debug "$profile_src" >/dev/null 2>&1; then
    cp -f "$profile_src" "$profile_dst"
    if ! { [ -x /usr/bin/ischroot ] && /usr/bin/ischroot; } && command -v apparmor_parser >/dev/null 2>&1; then
      apparmor_parser --replace --write-cache --skip-read-cache "$profile_dst" || true
    fi
  fi
fi
# electron-builder stamps every MIME type it registers with
# <icon name="x-office-document"/>, which overrides the system's per-type
# icons (spreadsheet, presentation, text, pdf...) for all 21 types we claim
# (genoffice#2126). Dropping the line lets each type fall back to its
# freedesktop generic-icon; the glob/MimeType associations are untouched.
mime="/usr/share/mime/packages/genoffice.xml"
if [ -f "$mime" ] && grep -q '<icon name="x-office-document"' "$mime"; then
  sed -i '/<icon name="x-office-document"/d' "$mime"
fi
command -v update-mime-database >/dev/null 2>&1 && update-mime-database /usr/share/mime >/dev/null 2>&1 || true
command -v update-desktop-database >/dev/null 2>&1 && update-desktop-database /usr/share/applications >/dev/null 2>&1 || true
# KDE Plasma's Dolphin lists the "Create New" menu from the XDG templates
# directories, which include the system-wide /usr/share/templates
# (genoffice#2384). Only our three exact file names are written, so another
# suite's templates are never overwritten here or removed later. AppImage
# runs no install script, and a payload without shell-new skips this.
shell_new="$app/resources/shell-new"
templates_dir="/usr/share/templates"
if [ -d "$shell_new" ]; then
  mkdir -p "$templates_dir"
  for ext in docx xlsx pptx; do
    case "$ext" in
      docx) name="DTOffice Document.docx" ;;
      xlsx) name="DTOffice Spreadsheet.xlsx" ;;
      pptx) name="DTOffice Presentation.pptx" ;;
    esac
    # cp -f is the fallback for a busybox install(1) without -m. A template
    # that cannot be written must not fail the whole package install.
    install -m 0644 "$shell_new/blank.$ext" "$templates_dir/$name" 2>/dev/null ||
      cp -f "$shell_new/blank.$ext" "$templates_dir/$name" || true
  done
fi
# Expose the document CLI and preserve the historical alias. Keep foreign commands.
for command in dtoffice genoffice; do
  launcher="$app/resources/cli/$command"
  link="/usr/bin/$command"
  [ -x "$launcher" ] || continue
  if [ -L "$link" ]; then
    case "$(readlink "$link")" in
      "/opt/DTOffice"/*|"/opt/DT Office"/*|/opt/GenOffice/*) ;;
      *) if [ -e "$link" ]; then
           echo "$command: $link is another program, left as is" >&2
           continue
         fi ;;
    esac
  elif [ -e "$link" ]; then
    echo "$command: $link is another program, left as is" >&2
    continue
  fi
  ln -sfn "$launcher" "$link"
done
exit 0
