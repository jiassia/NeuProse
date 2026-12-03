#!/bin/sh
case "$1" in
  0|remove|purge) ;;
  *) exit 0 ;;
esac
command -v update-mime-database >/dev/null 2>&1 && update-mime-database /usr/share/mime >/dev/null 2>&1 || true
profile="/etc/apparmor.d/neuprose"
if [ -f "$profile" ]; then
  if apparmor_status --enabled >/dev/null 2>&1 && ! { [ -x /usr/bin/ischroot ] && /usr/bin/ischroot; } && command -v apparmor_parser >/dev/null 2>&1; then
    apparmor_parser --remove "$profile" >/dev/null 2>&1 || true
  fi
  rm -f "$profile"
fi
link="/usr/bin/neuprose"
if [ -L "$link" ]; then
  case "$(readlink "$link")" in
    /opt/Neuprose/*) rm -f "$link" ;;
  esac
fi
for name in "Neuprose Document.docx" "Neuprose Spreadsheet.xlsx" "Neuprose Presentation.pptx"; do
  rm -f "/usr/share/templates/$name"
done
exit 0
