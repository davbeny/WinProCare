#!/bin/sh
# Construit MacCare.app (signature locale uniquement).
set -eu
cd "$(dirname "$0")"
# UNIVERSAL=1 produit un binaire Intel + Apple Silicon (Xcode complet nécessaire).
ARCHS=""
if [ "${UNIVERSAL:-0}" = "1" ]; then ARCHS="--arch arm64 --arch x86_64"; fi
swift build -c release $ARCHS
APP=MacCare.app
rm -rf "$APP"
mkdir -p "$APP/Contents/MacOS" "$APP/Contents/Resources/fr.lproj"
printf '"CFBundleName" = "MacCare";\n' > "$APP/Contents/Resources/fr.lproj/InfoPlist.strings"
cp "$(swift build -c release $ARCHS --show-bin-path)/MacCare" "$APP/Contents/MacOS/MacCare"
cat > "$APP/Contents/Info.plist" <<'PLIST'
<?xml version="1.0" encoding="UTF-8"?>
<!DOCTYPE plist PUBLIC "-//Apple//DTD PLIST 1.0//EN" "http://www.apple.com/DTDs/PropertyList-1.0.dtd">
<plist version="1.0"><dict>
<key>CFBundleExecutable</key><string>MacCare</string>
<key>CFBundleDevelopmentRegion</key><string>fr</string>
<key>CFBundleLocalizations</key><array><string>fr</string></array>
<key>CFBundleIdentifier</key><string>local.maccare</string>
<key>CFBundleName</key><string>MacCare</string>
<key>CFBundlePackageType</key><string>APPL</string>
<key>CFBundleShortVersionString</key><string>2.0</string>
<key>LSMinimumSystemVersion</key><string>13.0</string>
<key>NSHighResolutionCapable</key><true/>
</dict></plist>
PLIST
codesign --force --sign - "$APP"
echo "Terminé : $APP"
