#!/bin/sh
if [ ! -x /app/extra/app/opt/Neuprose/neuprose ]; then
  /app/bin/apply_extra || exit 1
fi
export ELECTRON_OZONE_PLATFORM_HINT="${ELECTRON_OZONE_PLATFORM_HINT:-auto}"
exec /app/bin/zypak-wrapper.sh /app/extra/app/opt/Neuprose/neuprose "$@"
