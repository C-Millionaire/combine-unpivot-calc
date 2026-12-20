#!/bin/bash
# Install the built .oxt in a throwaway profile, start LibreOffice on a virtual screen, run the checks.
# GUI=1 also clicks through the menu and dialogs (GUIONLY=1: only that).
# KEEP=1 leaves LibreOffice running for GUI checks (display and pipe are in test/out/env).
set -uo pipefail
cd "$(dirname "$0")"; rm -rf out; mkdir -p out/work; P="$PWD/out/profile"; pipe=cu$$
disp=:$((90 + RANDOM % 400))
Xvfb $disp -screen 0 1280x860x24 >/dev/null 2>&1 & X=$!
unopkg add -s -f "-env:UserInstallation=file://$P" ../dist/*.oxt || exit 1
until DISPLAY=$disp xdotool getdisplaygeometry >/dev/null 2>&1; do sleep .1; done
DISPLAY=$disp dbus-run-session -- xfwm4 --compositor=off >/dev/null 2>&1 & # own session bus: leaves the desktop settings alone
DISPLAY=$disp SAL_USE_VCLPLUGIN=gtk3 GDK_BACKEND=x11 WAYLAND_DISPLAY= soffice "-env:UserInstallation=file://$P" --norestore --nologo --nofirststartwizard "--accept=pipe,name=$pipe;urp;" --calc >out/soffice.log 2>&1 & L=$!
echo "D=$disp PIPE=$pipe X=$X L=$L" > out/env
rc=0
[ -n "${GUIONLY:-}" ] || { python3 test_lo.py $pipe "$PWD/out/work" || rc=1; }
if [ -n "${GUI:-}${GUIONLY:-}" ]; then DISPLAY=$disp timeout 150 python3 gui.py $pipe || rc=1; fi
if [ -z "${KEEP:-}" ]; then pkill -f -- "-env:UserInstallation=file://$P"; kill $L $X 2>/dev/null ; fi
exit $rc
