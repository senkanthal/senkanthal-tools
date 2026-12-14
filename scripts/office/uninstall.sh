#!/bin/sh
set -eu
root="$HOME/Library/Containers/com.microsoft.Word/Data/Documents/wef"
manifest="$root/senkanthal-office.xml"
if [ ! -f "$manifest" ]; then echo 'Senkanthal Office is already uninstalled.'; exit 0; fi
echo "Senkanthal Office installation detected: $manifest"
printf 'Remove this Senkanthal Office installation? (Y/N): '; read -r choice
case "$choice" in [Yy]|[Yy][Ee][Ss]) ;; *) echo 'Uninstall cancelled.'; exit 0 ;; esac
if pgrep -x 'Microsoft Word' >/dev/null 2>&1; then echo 'Microsoft Word is running. Close Word and run uninstall again. Word was not terminated.' >&2; exit 1; fi
rm -f "$root/senkanthal-office.xml" "$root/senkanthal-office.json"
echo 'Senkanthal Office was removed. Other Office add-ins and user documents were preserved.'
