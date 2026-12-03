#!/bin/sh
set -e
app="/opt/Neuprose"
[ -f "$app/chrome-sandbox" ] && { chown root:root "$app/chrome-sandbox" 2>/dev/null || true; chmod 4755 "$app/chrome-sandbox" 2>/dev/null || true; }
profile_src="$app/resources/apparmor-profile"
profile_dst="/etc/apparmor.d/neuprose"
if [ -f "$profile_src" ] && apparmor_status --enabled >/dev/null 2>&1; then
  if apparmor_parser --skip-kernel-load --debug "$profile_src" >/dev/null 2>&1; then
    cp -f "$profile_src" "$profile_dst"
    if ! { [ -x /usr/bin/ischroot ] && /usr/bin/ischroot; } && command -v apparmor_parser >/dev/null 2>&1; then
      apparmor_parser --replace --write-cache --skip-read-cache "$profile_dst" || true
    fi
  fi
fi
mime="/usr/share/mime/packages/neuprose.xml"
if [ -f "$mime" ] && grep -q '<icon name="x-office-document"' "$mime"; then
  sed -i '/<icon name="x-office-document"/d' "$mime"
fi
command -v update-mime-database >/dev/null 2>&1 && update-mime-database /usr/share/mime >/dev/null 2>&1 || true
command -v update-desktop-database >/dev/null 2>&1 && update-desktop-database /usr/share/applications >/dev/null 2>&1 || true
shell_new="$app/resources/shell-new"
templates_dir="/usr/share/templates"
if [ -d "$shell_new" ]; then
  mkdir -p "$templates_dir"
  for ext in docx xlsx pptx; do
    case "$ext" in
      docx) name="Neuprose Document.docx" ;;
      xlsx) name="Neuprose Spreadsheet.xlsx" ;;
      pptx) name="Neuprose Presentation.pptx" ;;
    esac
    install -m 0644 "$shell_new/blank.$ext" "$templates_dir/$name" 2>/dev/null ||
      cp -f "$shell_new/blank.$ext" "$templates_dir/$name" || true
  done
fi
launcher="$app/resources/cli/neuprose"
link="/usr/bin/neuprose"
[ -x "$launcher" ] || exit 0
if [ -L "$link" ]; then
  case "$(readlink "$link")" in
    /opt/Neuprose/*) ;;
    *) [ -e "$link" ] && { echo "neuprose: $link is another program, left as is; run: ln -s $launcher $link" >&2; exit 0; } ;;
  esac
elif [ -e "$link" ]; then
  echo "neuprose: $link is another program, left as is; run: ln -s $launcher $link" >&2
  exit 0
fi
ln -sfn "$launcher" "$link"
exit 0
