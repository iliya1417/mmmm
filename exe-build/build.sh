#!/usr/bin/env bash
# Rebuilds the standalone Windows launcher:
#   release-windows/Sherkat-1.0.0-x64.exe
#
# The exe embeds dist/windows-offline-app.html (the fully self-contained
# offline build) and opens it with the default browser on double-click.
#
# Requires: npm install (root), pip install ziglang
set -euo pipefail
cd "$(dirname "$0")/.."

if [ ! -f dist/windows-offline-app.html ]; then
  echo ">> building web app (npm run build)"
  npm run build
fi

echo ">> generating payload.h"
python3 - <<'EOF'
import os
data = open('dist/windows-offline-app.html', 'rb').read()
with open('exe-build/payload.h', 'w', encoding='ascii') as f:
    f.write('/* Auto-generated from dist/windows-offline-app.html. Do not edit. */\n')
    f.write(f'static const unsigned int payload_len = {len(data)}u;\n')
    f.write('static const unsigned char payload[] = {\n')
    for i in range(0, len(data), 16):
        f.write(','.join(f'0x{b:02x}' for b in data[i:i + 16]))
        f.write(',\n')
    f.write('};\n')
print(f"   payload: {os.path.getsize('exe-build/payload.h')} bytes of C source")
EOF

mkdir -p release-windows
echo ">> cross-compiling with zig (x86_64-windows-gnu)"
python3 -m ziglang cc -target x86_64-windows-gnu -O2 \
  -o "release-windows/Sherkat-1.0.0-x64.exe" \
  exe-build/launcher.c -lshell32 -Wl,--subsystem,windows

rm -f release-windows/*.pdb exe-build/payload.h
echo ">> done: release-windows/Sherkat-1.0.0-x64.exe"
