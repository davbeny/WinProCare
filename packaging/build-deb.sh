#!/bin/sh
# Construit dist/linuxcare_<version>_all.deb
set -eu
umask 022
cd "$(dirname "$0")/.."
VERSION=$(sed -n 's/^__version__ = "\(.*\)"/\1/p' linuxcare/__init__.py)
STAGE=$(mktemp -d)
trap 'rm -rf "$STAGE"' EXIT
chmod 755 "$STAGE"
mkdir -p "$STAGE/DEBIAN" "$STAGE/usr/lib/linuxcare/linuxcare" "$STAGE/usr/bin" "$STAGE/usr/share/applications" dist
install -m 644 linuxcare/*.py "$STAGE/usr/lib/linuxcare/linuxcare/"
cat > "$STAGE/usr/bin/linuxcare" <<'PY'
#!/usr/bin/python3 -I
import sys
sys.path.insert(0, "/usr/lib/linuxcare")
sys.dont_write_bytecode = True
from linuxcare.cli import main
sys.exit(main())
PY
chmod 755 "$STAGE/usr/bin/linuxcare"
cat > "$STAGE/usr/share/applications/linuxcare.desktop" <<'DESKTOP'
[Desktop Entry]
Type=Application
Name=LinuxCare
Comment=Maintenance prudente pour Ubuntu et Debian
Exec=linuxcare
Icon=utilities-system-monitor
Terminal=false
Categories=System;Utility;
DESKTOP
cat > "$STAGE/DEBIAN/control" <<CONTROL
Package: linuxcare
Version: $VERSION
Section: admin
Priority: optional
Architecture: all
Depends: python3 (>= 3.8), python3-gi, python3-gi-cairo, gir1.2-gtk-3.0, procps
Recommends: pkexec | policykit-1, libglib2.0-bin, xdg-utils
Maintainer: davbeny <davbeny@users.noreply.github.com>
Description: Maintenance prudente pour Ubuntu et Debian
 Analyse avec recommandations, carte du disque, doublons, applications,
 historique restaurable, mises à jour et nettoyages avec mode simulation.
CONTROL
dpkg-deb --root-owner-group --build "$STAGE" "dist/linuxcare_${VERSION}_all.deb"
