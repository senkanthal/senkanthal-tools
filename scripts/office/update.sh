#!/bin/sh
set -eu
curl -fsSL --proto '=https' --tlsv1.2 https://dist.senkanthal.org/office/install.sh | sh
