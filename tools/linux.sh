#!/usr/bin/env bash
set -euo pipefail
cd "$(dirname "$0")/.."
[[ $(uname -m) == x86_64 ]]
version=$(awk -F'"' '/^version = / {print $2; exit}' Cargo.toml)
[[ $version =~ ^[0-9]+\.[0-9]+\.[0-9]+$ ]]
work=$(mktemp -d)
trap 'rm -rf -- "$work"' EXIT
root=$work/stage
mkdir -p dist "$root/DEBIAN" "$root/usr/share/applications"
install -Dm755 "${CARGO_TARGET_DIR:-target}/release/ecan_logger" "$root/usr/bin/ecan_logger"
install -Dm644 assets/ecan-logger.png "$root/usr/share/pixmaps/ecan-logger.png"
install -Dm644 LICENSE "$root/usr/share/licenses/ecan-logger/LICENSE"
install -Dm644 -t "$root/usr/share/doc/ecan-logger" THIRD_PARTY_NOTICES.md docs/manuals/ECAN-Logger*.pdf
cat > "$root/usr/share/applications/ecan-logger.desktop" <<'EOF'
[Desktop Entry]
Type=Application
Name=ECAN Logger
Comment=Capture CAN frames with the ECAN-U01
Comment[pt_BR]=Capture quadros CAN com o ECAN-U01
Comment[zh_CN]=使用 ECAN-U01 采集 CAN 报文
Exec=ecan_logger
Icon=ecan-logger
Terminal=false
Categories=Development;Electronics;
EOF
cat > "$root/DEBIAN/control" <<EOF
Package: ecan-logger
Version: $version-1
Architecture: amd64
Section: electronics
Priority: optional
Maintainer: ECAN Logger <SrMarkLau@users.noreply.github.com>
Homepage: https://github.com/SrMarkLau/ecan_logger
Depends: libc6 (>= 2.39), libgcc-s1, libgl1, libegl1, libx11-6, libx11-xcb1, libxcb1, libxcursor1, libxi6, libxrandr2, libxkbcommon0, libxkbcommon-x11-0, libwayland-client0, libwayland-cursor0, xdg-desktop-portal
Description: Dual-channel CAN monitor for the ECAN-U01
 Capture CAN frames, mark events and export recordings.
EOF
dpkg-deb --root-owner-group --build "$root" "dist/ecan-logger_${version}-1_amd64.deb"

cat > "$work/ecan-logger.spec" <<EOF
Name: ecan-logger
Version: $version
Release: 1
Summary: Dual-channel CAN monitor for the ECAN-U01
License: MIT
URL: https://github.com/SrMarkLau/ecan_logger
Requires: libGL.so.1()(64bit), libEGL.so.1()(64bit), libX11.so.6()(64bit), libX11-xcb.so.1()(64bit), libxcb.so.1()(64bit), libXcursor.so.1()(64bit), libXi.so.6()(64bit), libXrandr.so.2()(64bit), libxkbcommon.so.0()(64bit), libxkbcommon-x11.so.0()(64bit), libwayland-client.so.0()(64bit), libwayland-cursor.so.0()(64bit), xdg-desktop-portal

%description
Capture CAN frames, mark events and export recordings.

%install
mkdir -p "%{buildroot}"
cp -a "$root/usr" "%{buildroot}/"

%files
%defattr(-,root,root,-)
/usr/bin/ecan_logger
/usr/share/applications/ecan-logger.desktop
/usr/share/pixmaps/ecan-logger.png
%doc /usr/share/doc/ecan-logger
%license /usr/share/licenses/ecan-logger
EOF
rpmbuild -bb --define "_topdir $work/rpm" "$work/ecan-logger.spec"
cp "$work/rpm/RPMS/x86_64/ecan-logger-$version-1.x86_64.rpm" dist/
