#!/bin/sh
set -eu
BASE='https://dist.senkanthal.org/office'; CHANNEL=${SENKANTHAL_OFFICE_CHANNEL:-}; VERSION=${SENKANTHAL_OFFICE_VERSION:-}
ROOT="$HOME/Library/Containers/com.microsoft.Word/Data/Documents/wef"; MANIFEST="$ROOT/senkanthal-office.xml"; STATE="$ROOT/senkanthal-office.json"; ID='3cbbf743-a810-4706-8cdb-52356548a384'
if [ -n "$CHANNEL" ]; then case "$CHANNEL" in stable|beta|prerelease|latest) ;; *) echo 'Channel must be stable, beta, prerelease or latest.' >&2; exit 2 ;; esac; fi
case "$VERSION" in ''|v[0-9]*.[0-9]*.[0-9]*|v[0-9]*.[0-9]*.[0-9]*-beta.[0-9]*|v[0-9]*.[0-9]*.[0-9]*-rc.[0-9]*) ;; *) echo 'Version must be a published SemVer tag.' >&2; exit 2 ;; esac
command -v curl >/dev/null 2>&1 || { echo 'curl is required.' >&2; exit 127; }; command -v shasum >/dev/null 2>&1 || { echo 'shasum is required.' >&2; exit 127; }
if pgrep -x 'Microsoft Word' >/dev/null 2>&1; then echo 'Microsoft Word is running. Close Word and run the installer again. Word was not terminated.' >&2; exit 1; fi
tmp=$(mktemp -d "${TMPDIR:-/tmp}/senkanthal-office.XXXXXX"); trap 'rm -rf "$tmp"' EXIT HUP INT TERM
fetch() { case "$1" in https://dist.senkanthal.org/*) curl -fsSL --proto '=https' --tlsv1.2 --max-redirs 3 -o "$2" "$1" ;; *) echo 'Refusing an unexpected download origin.' >&2; exit 1 ;; esac; }
channel_version() { local channel_file="$tmp/$1-release.json"; if fetch "$BASE/$1/release.json" "$channel_file" 2>/dev/null; then sed -n 's/.*"version"[[:space:]]*:[[:space:]]*"\([^"]*\)".*/\1/p' "$channel_file" | head -n 1; fi; }
select_channel() {
  echo 'Available Senkanthal Office channels:'
  stable=$(channel_version stable || true); beta=$(channel_version beta || true); prerelease=$(channel_version prerelease || true)
  [ -n "$stable" ] && case "$stable" in *-*) stable='unavailable' ;; esac; [ -z "$stable" ] && stable='unavailable'
  [ -z "$beta" ] && beta='unavailable'; [ -z "$prerelease" ] && prerelease='unavailable'
  printf '%s\n' "[1] stable: $stable" "[2] beta: $beta" "[3] prerelease: $prerelease"
  while :; do
    printf 'Select a channel (1-3, or name): '; read -r choice
    case "$choice" in ''|1|stable) [ "$stable" != unavailable ] && { CHANNEL=stable; return; } ;; 2|beta) [ "$beta" != unavailable ] && { CHANNEL=beta; return; } ;; 3|prerelease) [ "$prerelease" != unavailable ] && { CHANNEL=prerelease; return; } ;; esac
    echo 'Choose an available channel by number or name.'
  done
}
if [ -z "$VERSION" ] && [ -z "$CHANNEL" ]; then select_channel; fi
if [ -n "$VERSION" ]; then fetch "$BASE/versions/$VERSION/release.json" "$tmp/release.json"; else [ "$CHANNEL" = latest ] && CHANNEL=stable; fetch "$BASE/$CHANNEL/release.json" "$tmp/release.json"; fi
release=$(sed -n 's/.*"version"[[:space:]]*:[[:space:]]*"\([^"]*\)".*/\1/p' "$tmp/release.json" | head -n 1)
case "$release" in v[0-9]*.[0-9]*.[0-9]*|v[0-9]*.[0-9]*.[0-9]*-beta.[0-9]*|v[0-9]*.[0-9]*.[0-9]*-rc.[0-9]*) ;; *) echo 'Release metadata is invalid.' >&2; exit 1 ;; esac
[ -z "$VERSION" ] || [ "$release" = "$VERSION" ] || { echo 'Requested version does not match release metadata.' >&2; exit 1; }; case "$CHANNEL:$release" in stable:v*-*) echo 'No stable release is available for the stable channel.' >&2; exit 1 ;; esac
fetch "$BASE/versions/$release/manifest.xml" "$tmp/manifest.xml"; fetch "$BASE/versions/$release/SHA256SUMS" "$tmp/SHA256SUMS"
grep -E '^([0-9a-fA-F]{64})[[:space:]]+\*?manifest\.xml$' "$tmp/SHA256SUMS" > "$tmp/manifest.sums" || { echo 'SHA256SUMS has no manifest.xml entry.' >&2; exit 1; }
(cd "$tmp" && shasum -a 256 -c manifest.sums >/dev/null) || { echo 'Manifest checksum verification failed.' >&2; exit 1; }
grep -Eq '<Id>[[:space:]]*'$ID'[[:space:]]*</Id>' "$tmp/manifest.xml" || { echo 'Manifest production identity is invalid.' >&2; exit 1; }
if grep -Eq '<!DOCTYPE|<!ENTITY|SYSTEM|PUBLIC' "$tmp/manifest.xml"; then echo 'Manifest contains prohibited external XML declarations.' >&2; exit 1; fi
if command -v xmllint >/dev/null 2>&1; then xmllint --nonet --noout "$tmp/manifest.xml" || { echo 'Manifest is not well-formed XML.' >&2; exit 1; }; fi
expected="$BASE/versions/$release/"; if grep -Eo 'https?://[^"<]+' "$tmp/manifest.xml" | grep -vF "$expected" >/dev/null 2>&1; then echo 'Manifest contains an unexpected resource origin.' >&2; exit 1; fi
mkdir -p "$ROOT"; cp "$tmp/manifest.xml" "$ROOT/.senkanthal-office.xml.new"; mv "$ROOT/.senkanthal-office.xml.new" "$MANIFEST"
channel_value=stable; [ -n "$VERSION" ] && channel_value=''
printf '{"schemaVersion":1,"product":"office","version":"%s","channel":"%s"}\n' "$release" "$channel_value" > "$STATE"
echo 'Senkanthal Office installed successfully. Restart Microsoft Word to access the sideloaded add-in.'
