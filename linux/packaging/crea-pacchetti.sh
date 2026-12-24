#!/usr/bin/env bash
# Crea AppImage, .deb e .rpm autosufficienti (Qt incluso).
#
#   QT_ROOT=/percorso/Qt/6.8.3/gcc_64 packaging/crea-pacchetti.sh <eseguibile> <cartella-uscita>
#
# QT_ROOT  cartella con lib/ plugins/ libexec/ resources/ translations/
# LIBDIRS  (facoltativa) cartelle, separate da ':', in cui cercare le altre librerie
# RUNTIME  (facoltativa) runtime AppImage "type2" già scaricato
#
# Va eseguito su Ubuntu 22.04 o più vecchia, altrimenti i pacchetti non partono sulle
# distribuzioni meno recenti. Servono: patchelf squashfs-tools dpkg rpm curl
set -euo pipefail
EXE=$(realpath "$1"); mkdir -p "$2"; OUT=$(realpath "$2")
: "${QT_ROOT:?indicare QT_ROOT}"
LINUX=$(cd "$(dirname "$0")/.." && pwd)
VER=$(sed -n 's/^project(FatturaView VERSION \([0-9.]*\).*/\1/p' "$LINUX/CMakeLists.txt")
W=$(mktemp -d); trap 'rm -r "$W"' EXIT
A="$W/app"
mkdir -p "$A"/{bin,lib,libexec,resources,translations,plugins,share/fatturaview/Resources}

# --- programma e Qt ---------------------------------------------------------
cp "$EXE" "$A/bin/fatturaview"
cp "$LINUX"/../Resources/*.xsl "$A/share/fatturaview/Resources/"
cp "$LINUX/../LICENSE" "$A/share/fatturaview/"
cp "$LINUX/packaging/LICENZE-TERZE-PARTI.txt" "$A/share/fatturaview/"
cp "$QT_ROOT/libexec/QtWebEngineProcess" "$A/libexec/"
for f in "$QT_ROOT"/resources/*; do case "$f" in *devtools*|*.debug.*) ;; *) cp "$f" "$A/resources/";; esac; done
cp -r "$QT_ROOT/translations/qtwebengine_locales" "$A/translations/"
find "$A/translations/qtwebengine_locales" -type f ! -name 'it.pak' ! -name 'en-US.pak' -delete
cp "$QT_ROOT/translations/qtbase_it.qm" "$A/translations/"
P="$QT_ROOT/plugins"
for d in platformthemes printsupport tls xcbglintegrations platforminputcontexts iconengines imageformats \
         wayland-shell-integration wayland-graphics-integration-client wayland-decoration-client; do
    [ -d "$P/$d" ] && cp -r "$P/$d" "$A/plugins/"
done
mkdir -p "$A/plugins/platforms"; cp "$P"/platforms/libq{xcb,wayland,offscreen}*.so "$A/plugins/platforms/"
rm -f "$A"/plugins/imageformats/libqpdf.so "$A"/plugins/platforminputcontexts/libqtvirtualkeyboard*.so
printf '[Paths]\nPrefix = ..\n' | tee "$A/bin/qt.conf" > "$A/libexec/qt.conf"

# --- librerie ---------------------------------------------------------------
# Restano a carico del sistema: glibc, driver grafici, X11/Wayland di base, font, audio, stampa
SISTEMA='^(ld-linux.*|lib(c|m|dl|rt|pthread|resolv|util|stdc\+\+|gcc_s|GL|EGL|GLX|GLdispatch|OpenGL|drm|gbm|X11|X11-xcb|xcb|Xext|Xau|Xdmcp|fontconfig|freetype|expat|z|asound|glib-2\.0|gobject-2\.0|gio-2\.0|gmodule-2\.0|gthread-2\.0|dbus-1|cups|gssapi_krb5|krb5|k5crypto|krb5support|com_err|keyutils|udev|systemd|gtk-3|gdk-3|gdk_pixbuf-2\.0|pango.*|cairo.*|atk-1\.0|harfbuzz|wayland-.*|vulkan)\.so.*)$'
IFS=: read -ra DIRS <<< "$QT_ROOT/lib:${LIBDIRS:-}:/usr/lib/x86_64-linux-gnu:/usr/lib/x86_64-linux-gnu/nss"
trova() { local d; for d in "${DIRS[@]}"; do [ -n "$d" ] && [ -e "$d/$1" ] && { echo "$d/$1"; return; }; done; return 1; }
copia_dip() {
    local n f
    for n in $(patchelf --print-needed "$1"); do
        [[ $n =~ $SISTEMA ]] && continue
        [ -e "$A/lib/$n" ] && continue
        if f=$(trova "$n"); then cp -L "$f" "$A/lib/$n"; copia_dip "$A/lib/$n"; else echo "manca: $n (per $(basename "$1"))" >&2; fi
    done
}
while read -r f; do copia_dip "$f"; done < <(find "$A/bin" "$A/libexec" "$A/plugins" -type f \( -name '*.so' -o -name fatturaview -o -name QtWebEngineProcess \))
# caricate a tempo di esecuzione
for n in libssl.so.3 libcrypto.so.3 libsoftokn3.so libfreebl3.so libfreeblpriv3.so; do
    [ -e "$A/lib/$n" ] || { cp -L "$(trova $n)" "$A/lib/$n"; copia_dip "$A/lib/$n"; }
done
chmod -R u+w "$A"
patchelf --set-rpath '$ORIGIN/../lib' "$A/bin/fatturaview" "$A/libexec/QtWebEngineProcess"
for f in "$A"/lib/*.so*; do patchelf --set-rpath '$ORIGIN' "$f"; done
for f in "$A"/plugins/*/*.so; do patchelf --set-rpath '$ORIGIN/../../lib' "$f"; done
strip --strip-unneeded "$A/bin/fatturaview"
chmod -R a+rX "$A"

# Scheda con autore e descrizione, letta dai centri software (GNOME Software, Discover...)
META="$W/it.fatturaview.FatturaView.metainfo.xml"
sed "s/@VERSIONE@/$VER/; s/@DATA@/$(date -u +%F)/" "$LINUX/packaging/it.fatturaview.FatturaView.metainfo.xml" > "$META"

GLIBC=$(find "$A" -type f \( -name '*.so*' -o -path '*/bin/fatturaview' -o -name QtWebEngineProcess \) -print0 | xargs -0 objdump -T 2>/dev/null | grep -oE 'GLIBC_2\.[0-9]+' | sort -Vu | tail -1)
echo "glibc minima richiesta: $GLIBC"

# --- AppImage ---------------------------------------------------------------
D="$W/AppDir"; cp -r "$A" "$D"
cp "$LINUX/packaging/fatturaview.desktop" "$LINUX/packaging/fatturaview.png" "$D/"
mkdir -p "$D/usr/share/metainfo"; cp "$META" "$D/usr/share/metainfo/"
ln -s fatturaview.png "$D/.DirIcon"; ln -s bin/fatturaview "$D/AppRun"
rm "$D/AppRun"; printf '#!/bin/sh\nexec "$(dirname "$(readlink -f "$0")")/bin/fatturaview" "$@"\n' > "$D/AppRun"; chmod +x "$D/AppRun"
RUNTIME=${RUNTIME:-$W/runtime}
[ -e "$RUNTIME" ] || curl -fsSL -o "$RUNTIME" https://github.com/AppImage/type2-runtime/releases/download/continuous/runtime-x86_64
mksquashfs "$D" "$W/sq" -root-owned -noappend -comp zstd -Xcompression-level 19 -b 1M -quiet -no-progress
AI="$OUT/FatturaView-$VER-x86_64.AppImage"; cat "$RUNTIME" "$W/sq" > "$AI"; chmod +x "$AI"

# --- struttura comune a .deb e .rpm ------------------------------------------
R="$W/root"; mkdir -p "$R/opt" "$R/usr/bin" "$R/usr/share/applications" "$R/usr/share/icons/hicolor/256x256/apps"
cp -r "$A" "$R/opt/fatturaview"
ln -s /opt/fatturaview/bin/fatturaview "$R/usr/bin/fatturaview"
cp "$LINUX/packaging/fatturaview.desktop" "$R/usr/share/applications/"
cp "$LINUX/packaging/fatturaview.png" "$R/usr/share/icons/hicolor/256x256/apps/"
mkdir -p "$R/usr/share/metainfo"; cp "$META" "$R/usr/share/metainfo/"
chmod -R u=rwX,go=rX "$R"

# --- .deb -------------------------------------------------------------------
B="$W/deb"; cp -r "$R" "$B"; mkdir "$B/DEBIAN"
mkdir -p "$B/usr/share/doc/fatturaview"
cat > "$B/usr/share/doc/fatturaview/copyright" <<C
Format: https://www.debian.org/doc/packaging-manuals/copyright-format/1.0/
Upstream-Name: FatturaView
Upstream-Contact: Roberto Ferri
Source: https://github.com/ferriroberto/FatturaView

Files: *
Copyright: 2026 Roberto Ferri
License: Expat
$(tail -n +5 "$LINUX/../LICENSE" | tr -d '\r' | sed 's/^$/./; s/^/ /')
Comment: Librerie incluse e relative licenze: /opt/fatturaview/share/fatturaview/LICENZE-TERZE-PARTI.txt
C
chmod -R u=rwX,go=rX "$B/usr/share/doc"
cat > "$B/DEBIAN/control" <<C
Package: fatturaview
Version: $VER
Architecture: amd64
Maintainer: Roberto Ferri <73124515+ferriroberto@users.noreply.github.com>
Installed-Size: $(du -sk "$R" | cut -f1)
Section: office
Priority: optional
Homepage: https://www.fatturaview.it
Depends: libc6 (>= ${GLIBC#GLIBC_}), libstdc++6, libgl1, libegl1, libfontconfig1, libfreetype6, libglib2.0-0t64 | libglib2.0-0, libdbus-1-3, libasound2t64 | libasound2, libcups2t64 | libcups2, libgssapi-krb5-2, libx11-6, libx11-xcb1, libxcb1, libxext6, libexpat1, libdrm2, libgbm1, libwayland-client0, libwayland-cursor0, libwayland-egl1, libudev1
Description: Visualizzatore di fatture elettroniche
 Apre fatture elettroniche XML, P7M e archivi ZIP, le mostra con i fogli di
 stile Ministero e Assosoftware, ne estrae gli allegati e le stampa o converte
 in PDF. Le fatture non vengono mai inviate in rete.
 .
 Autore: Roberto Ferri
C
dpkg-deb --root-owner-group -Zxz --build "$B" "$OUT/fatturaview_${VER}_amd64.deb" >/dev/null

# --- .rpm -------------------------------------------------------------------
if command -v rpmbuild >/dev/null; then
cat > "$W/f.spec" <<S
Name: fatturaview
Version: $VER
Release: 1
Summary: Visualizzatore di fatture elettroniche
License: MIT AND LGPL-3.0-only
Vendor: Roberto Ferri
Packager: Roberto Ferri
URL: https://www.fatturaview.it
AutoReqProv: no
Requires: $(for l in libGL.so.1 libEGL.so.1 libfontconfig.so.1 libfreetype.so.6 libglib-2.0.so.0 libdbus-1.so.3 libasound.so.2 libcups.so.2 libX11.so.6 libX11-xcb.so.1 libxcb.so.1 libXext.so.6 libexpat.so.1 libdrm.so.2 libgbm.so.1 libwayland-client.so.0 libwayland-cursor.so.0 libwayland-egl.so.1 libudev.so.1; do printf '%s()(64bit), ' $l; done)libc.so.6($GLIBC)(64bit)
%global __os_install_post %{nil}
%global debug_package %{nil}
%global _build_id_links none
%description
Apre fatture elettroniche XML, P7M e archivi ZIP, le mostra con i fogli di
stile Ministero e Assosoftware, ne estrae gli allegati e le stampa o converte in PDF.

Autore: Roberto Ferri
%install
cp -a $R/. %{buildroot}/
%files
/opt/fatturaview
/usr/bin/fatturaview
/usr/share/applications/fatturaview.desktop
/usr/share/icons/hicolor/256x256/apps/fatturaview.png
/usr/share/metainfo/it.fatturaview.FatturaView.metainfo.xml
S
rpmbuild -bb --quiet --define "_topdir $W/rpm" --define "_binary_payload w19.zstdio" "$W/f.spec"
cp "$W"/rpm/RPMS/*/*.rpm "$OUT/"
fi
ls -lh "$OUT"
