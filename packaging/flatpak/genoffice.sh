#!/bin/sh
# GenOffice Flatpak launcher (packaging/flatpak, genoffice#1858). The first
# launch unpacks the extra-data deb into /app/extra/app, then Zypak runs the
# bundled Electron so its own sandbox works inside the Flatpak sandbox.
# ELECTRON_OZONE_PLATFORM_HINT lets Electron pick Wayland when the session
# offers it and fall back to X11 otherwise.
find_binary() {
  for product in DTOffice "DT Office" GenOffice; do
    bin="/app/extra/app/opt/$product/genoffice"
    [ -x "$bin" ] && return 0
  done
  return 1
}
if ! find_binary; then
  /app/bin/apply_extra && find_binary || exit 1
fi
export ELECTRON_OZONE_PLATFORM_HINT="${ELECTRON_OZONE_PLATFORM_HINT:-auto}"
exec /app/bin/zypak-wrapper.sh "$bin" "$@"
