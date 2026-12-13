#!/bin/bash
set -euo pipefail

manifest="${1:?Pass the generated manifest.xml}"
output="${2:?Pass the output .pkg path}"
version="$(sed -nE 's@^[[:space:]]*<Version>([0-9]+\.[0-9]+\.[0-9]+\.[0-9]+)</Version>[[:space:]]*$@\1@p' "$manifest")"
if [[ ! "$version" =~ ^[0-9]+\.[0-9]+\.[0-9]+\.[0-9]+$ ]]; then
  echo "Expected a four-part manifest version." >&2
  exit 1
fi

work="$(mktemp -d)"
trap 'rm -rf -- "$work"' EXIT
target='Library/Containers/com.microsoft.Word/Data/Documents/wef'
mkdir -p "$work/payload/$target" "$work/resources"
install -m 644 "$manifest" "$work/payload/$target/senkanthal-tools.xml"

pkgbuild --root "$work/payload" --install-location /   --identifier org.senkanthal.tools.word --version "$version" "$work/word.pkg"

cat > "$work/Distribution" <<'XML'
<?xml version="1.0" encoding="utf-8"?>
<installer-gui-script minSpecVersion="2">
  <title>Senkanthal Tools for Word</title>
  <domains enable_anywhere="false" enable_currentUserHome="true" enable_localSystem="false"/>
  <options customize="never" />
  <conclusion file="Conclusion.txt"/>
  <choices-outline><line choice="word"/></choices-outline>
  <choice id="word" visible="false"><pkg-ref id="org.senkanthal.tools.word"/></choice>
  <pkg-ref id="org.senkanthal.tools.word">word.pkg</pkg-ref>
</installer-gui-script>
XML
printf '%s\n' 'Quit and reopen Microsoft Word. Open a document and choose Senkanthal Tools under Home > Add-ins.' > "$work/resources/Conclusion.txt"

set --
if [[ -n "${MACOS_INSTALLER_IDENTITY:-}" ]]; then
  set -- --sign "$MACOS_INSTALLER_IDENTITY"
fi
productbuild --distribution "$work/Distribution" --resources "$work/resources"   --package-path "$work" "$@" "$output"
