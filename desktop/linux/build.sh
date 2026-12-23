#!/bin/bash
# Release linker setup derived from FairEdit scripts/linux.sh (Apache License 2.0).
# With no argument, use the native development libraries. An explicit target
# selects the release build against Ubuntu 22.04, including for x86_64.
set -euo pipefail
cd "$(dirname "$0")/.."
export LC_ALL=C
case ${1:-$(uname -m)} in
  x86_64) arch=x86_64; cpu=x86_64; machine='Advanced Micro Devices X86-64'
    loader=lib64/ld-linux-x86-64.so.2
    digest=2fca8b443c92510f1483a883f60061ad09b46b978b2631c807cd873a47ec260d ;;
  arm64|aarch64) arch=arm64; cpu=aarch64; machine=AArch64
    loader=lib/ld-linux-aarch64.so.1
    digest=00cbdfcf917cc6c0ff6d3347d59e0ca1f7f45a6df1a428a0d6d8a78664d87444 ;;
  *) echo "Usage: $0 [x86_64|arm64]" >&2; exit 2 ;;
esac
target=$cpu-unknown-linux-gnu
triple=$cpu-linux-gnu
mkdir -p "${CARGO_TARGET_DIR:-target}/dist"
out=$(cd "${CARGO_TARGET_DIR:-target}" && pwd)
work=$(mktemp -d "$out/appimage-$arch.XXXXXXXX")
trap 'rm -rf -- "$work"' EXIT
app=$work/AppDir
image=$out/dist/VibeOffice-Linux-$arch.AppImage
run=()
if [[ $cpu != "$(uname -m)" ]]; then
  run=("qemu-$cpu")
fi

if (( $# )); then
  sdk=$out/jammy/$cpu
  root=$sdk/sysroot
  if [[ ! -d $root ]]; then linux/jammy.sh "$cpu" "$root"; fi
  export PKG_CONFIG_SYSROOT_DIR="$root" PKG_CONFIG_PATH='' PKG_CONFIG_ALLOW_CROSS=1
  export PKG_CONFIG_LIBDIR="$root/usr/lib/$triple/pkgconfig:$root/usr/share/pkgconfig"
  cat > "$sdk/cc" <<'EOF'
#!/bin/sh
exec clang --target="$CARGO_BUILD_TARGET" --sysroot="$PKG_CONFIG_SYSROOT_DIR" -fuse-ld=lld "$@"
EOF
  chmod 755 "$sdk/cc"
  export CARGO_BUILD_TARGET="$target"
  export "CC_${target//-/_}=$sdk/cc" "AR_${target//-/_}=llvm-ar"
  # --target scopes this linker to target crates. Host build scripts and
  # proc macros keep the same Cargo fingerprints for all three builds.
  export CARGO_ENCODED_RUSTFLAGS="-Clinker=$sdk/cc"
fi
pkg-config --print-errors --exists gtk+-3.0 webkit2gtk-4.1 libsoup-3.0
desktop-file-validate linux/vibeoffice.desktop
version=$(../tools/current-tree-version.sh)
short=$(echo "$version" | cut -c2-11 | awk -F. '{ printf "%d.%d.%d", $1, $2, $3 }')
VO_VERSION=$version TAURI_CONFIG="{\"version\":\"$short\"}" cargo build --release --locked --target "$target"
binary=$out/$target/release/vibeoffice
readelf -h "$binary" | grep -F "$machine"
readelf -d "$binary" | grep -F '[libwebkit2gtk-4.1.so.0]'
glibc=$(readelf -V "$binary" | grep -oE 'GLIBC_[0-9.]+' | sort -Vu | tail -1)
echo "Linux $arch requires $glibc"
if (( $# )); then
  printf '%s\n' "$glibc" GLIBC_2.35 | sort -Vc
fi

install -Dm755 "$binary" "$app/usr/bin/vibeoffice"
install -m755 linux/AppRun "$app/AppRun"
cp linux/vibeoffice.desktop "$app/"
cp ../public/icons/icon.svg "$app/vibeoffice.svg"
cp icons/icon.png "$app/.DirIcon"
# Unmodified type2-runtime, release 20251108. See desktop/licenses/appimage-runtime.txt.
curl -fsSL --retry 3 --connect-timeout 15 --max-time 120 --max-filesize 2097152 \
  -o "$work/runtime" "https://github.com/AppImage/type2-runtime/releases/download/20251108/runtime-$cpu"
echo "$digest  $work/runtime" | sha256sum -c -
readelf -h "$work/runtime" | grep -F "$machine"
mksquashfs "$app" "$work/app.squashfs" -all-root -noappend -comp zstd -quiet -no-progress
cat "$work/runtime" "$work/app.squashfs" > "$work/image"
chmod 755 "$work/image"

# The runtime and its embedded executable must both run on the selected CPU.
(cd "$work" && "${run[@]}" ./image --appimage-extract)
extracted=$work/squashfs-root
cmp linux/AppRun "$extracted/AppRun"
test -x "$extracted/AppRun"
cmp "$binary" "$extracted/usr/bin/vibeoffice"
if (( $# )); then
  actual=$("${run[@]}" "$root/$loader" --inhibit-cache --library-path "$root/lib/$triple:$root/usr/lib/$triple" \
    "$extracted/usr/bin/vibeoffice" --version)
else
  actual=$("$extracted/AppRun" --version)
fi
echo "$actual"
test "$actual" = "VibeOffice $version"
mv "$work/image" "$image"
sha256sum "$image"
