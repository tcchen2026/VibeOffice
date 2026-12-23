#!/bin/bash
# Package the universal binary in CI. No certificate or API key is needed to compile it.
# Derived from FairEdit scripts/macos.sh (Apache License 2.0).
set -euo pipefail
cd "$(dirname "$0")/.."
case $1 in
  adhoc) MACOS_DEVELOPER_ID=- exec macos/build.sh dmg --package-only ;;
  dmg) : "${ASC_KEY_ID:?}" "${ASC_ISSUER_ID:?}" "${ASC_KEY_P8:?}" ;;
  appstore) : "${PROVISION_PROFILE:?Missing Mac App Store provisioning profile}" ;;
  *) echo "Usage: $0 adhoc|dmg|appstore" >&2; exit 2 ;;
esac
: "${P12:?Missing signing certificate}" "${P12_PASSWORD:?Missing certificate password}"
export -n P12 P12_PASSWORD PROVISION_PROFILE ASC_KEY_P8
work=$(mktemp -d "${RUNNER_TEMP:?}/vibeoffice-sign.XXXXXXXX")
keychain=$work/signing.keychain-db
cleanup() {
  if [[ -f $keychain ]]; then security delete-keychain "$keychain" || true; fi
  rm -rf -- "$work"
}
trap cleanup EXIT

umask 077
previous=$(security list-keychains -d user)
pass=$(openssl rand -hex 24)
security create-keychain -p "$pass" "$keychain"
security set-keychain-settings -lut 7200 "$keychain"
security unlock-keychain -p "$pass" "$keychain"
printf '%s' "$P12" | base64 --decode > "$work/cert.p12"
security import "$work/cert.p12" -k "$keychain" -P "$P12_PASSWORD" -T /usr/bin/codesign -T /usr/bin/productbuild
unset P12 P12_PASSWORD
rm "$work/cert.p12"
security set-key-partition-list -S apple-tool:,apple: -s -k "$pass" "$keychain" >/dev/null
unset pass
# Preserve spaces in the runner's keychain paths when adding our keychain first.
search=("$keychain")
while IFS='"' read -r _ path _; do
  if [[ -n $path ]]; then search+=("$path"); fi
done <<< "$previous"
security list-keychains -d user -s "${search[@]}"

if [[ $1 == dmg ]]; then
  identity=$(security find-identity -v -p codesigning "$keychain" | awk '/"Developer ID Application: / {print $2}')
  if [[ ! $identity =~ ^[[:xdigit:]]{40}$ ]] ||
      ! security find-identity -v -p codesigning | grep -F " $identity " >/dev/null; then
    echo "Expected one valid Developer ID Application identity in the keychain search list." >&2
    exit 1
  fi
  export MACOS_DEVELOPER_ID=$identity ASC_KEY_PATH="$work/AuthKey.p8"
  printf '%s\n' "$ASC_KEY_P8" > "$ASC_KEY_PATH"
  unset ASC_KEY_P8
else
  export MACOS_PROVISION_PROFILE="$work/appstore.provisionprofile"
  printf '%s' "$PROVISION_PROFILE" | base64 --decode > "$MACOS_PROVISION_PROFILE"
  unset PROVISION_PROFILE
fi
umask 022
macos/build.sh "$1" --package-only
