#!/bin/bash
# Derived from FairEdit scripts/linux.sh (Apache License 2.0).
# Prepare the Ubuntu 22.04 link and runtime files without installing target packages on the host.
set -euo pipefail
export LC_ALL=C
case $1 in
  x86_64) arch=amd64; mirror=https://archive.ubuntu.com/ubuntu ;;
  aarch64) arch=arm64; mirror=https://ports.ubuntu.com/ubuntu-ports ;;
  *) exit 2 ;;
esac
triple=$1-linux-gnu
root=$2
mkdir -p "$(dirname "$root")"
work=$(mktemp -d "$root.build.XXXXXXXX")
trap 'rm -rf -- "$work"' EXIT
mkdir -p "$work"/{lists/partial,debs/partial,root}
touch "$work/status"
keyring=${UBUNTU_KEYRING:-/usr/share/keyrings/ubuntu-archive-keyring.gpg}
for suite in jammy jammy-updates jammy-security; do
  echo "deb [arch=$arch signed-by=$keyring] $mirror $suite main universe"
done > "$work/sources.list"

# Resolve the complete target dependency tree, independent of the runner's installed packages.
apt=(apt-get -q -o APT::Architecture="$arch" -o Acquire::Languages=none
  -o Acquire::Retries=3 -o APT::Update::Error-Mode=any
  -o Dir::Etc::sourcelist="$work/sources.list" -o Dir::Etc::sourceparts=-
  -o Dir::State::status="$work/status" -o Dir::State::lists="$work/lists"
  -o Dir::Cache="$work" -o Dir::Cache::archives="$work/debs")
"${apt[@]}" update
"${apt[@]}" -y --no-install-recommends --download-only install \
  libwebkit2gtk-4.1-dev libgtk-3-dev libsoup-3.0-dev libc6-dev libgcc-11-dev
for deb in "$work/debs/"*.deb; do
  dpkg-deb --extract "$deb" "$work/root"
done

# Cache the compiler inputs and shared libraries. GPU drivers, LLVM and other
# programs from the distribution are unnecessary for a headless version check.
lib=usr/lib/$triple
mkdir -p "$work/sdk/lib" "$work/sdk/usr/share" "$work/sdk/$lib"
mv "$work/root/lib/$triple" "$work/sdk/lib/"
if [[ $arch == amd64 ]]; then
  mkdir "$work/sdk/lib64"
  ln -s "../lib/$triple/ld-linux-x86-64.so.2" "$work/sdk/lib64/"
else
  ln -s "$triple/ld-linux-aarch64.so.1" "$work/sdk/lib/"
fi
mv "$work/root/usr/include" "$work/sdk/usr/"
mv "$work/root/usr/lib/gcc" "$work/sdk/usr/lib/"
mv "$work/root/usr/share/pkgconfig" "$work/sdk/usr/share/"
mv "$work/root/$lib/pkgconfig" "$work/sdk/$lib/"
find "$work/root/$lib" -maxdepth 1 \( -name '*.so*' -o -name '*.o' -o -name '*.a' \) \
  ! -name 'libLLVM*' -exec mv -t "$work/sdk/$lib" -- {} +
# Redirect absolute development symlinks (such as libdbus-1.so) into this sysroot.
find "$work/sdk/$lib" -maxdepth 1 -type l -lname "/lib/$triple/*" -print0 |
  while IFS= read -r -d '' link; do
    library="$work/sdk$(readlink "$link")"
    test -f "$library"
    ln -srf "$library" "$link"
  done
mv "$work/sdk" "$root"
