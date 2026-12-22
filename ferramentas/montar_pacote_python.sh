#!/bin/sh
# Remonta pacote_python/ (Python 3.13 para Windows + bibliotecas do requirements.txt).
# Rodar em Linux ou WSL com uv e pip. Depois, troque a versao em pacote_python/versao.txt:
# os computadores preparam o Python de novo na proxima abertura.
set -e
RAIZ=$(cd "$(dirname "$0")/.." && pwd)
TMP=$(mktemp -d)
UV_PYTHON_INSTALL_DIR="$TMP/py" uv python install cpython-3.13.14-windows-x86_64-none
RT="$TMP/runtime"
mv "$TMP"/py/cpython-3.13.14-windows-x86_64-none "$RT"
pip install -q --only-binary=:all: --platform win_amd64 --python-version 3.13 --implementation cp \
    --target "$RT/Lib/site-packages" -r "$RAIZ/requirements.txt"
rm -rf "$RT"/include "$RT"/libs "$RT"/Lib/test "$RT"/Lib/idlelib "$RT"/Lib/turtledemo "$RT"/Lib/ensurepip \
       "$RT"/tcl/*.lib "$RT"/tcl/nmake "$RT"/tcl/tix8.4.3 "$RT"/DLLs/_test*.pyd "$RT"/DLLs/_ctypes_test.pyd \
       "$RT"/Lib/site-packages/bin
find "$RT" -type l -delete
find "$RT" -name __pycache__ -type d -prune -exec rm -rf {} +
rm -f "$RAIZ"/pacote_python/python-win64.zip.*
(cd "$RT" && python3 -c "
import os,zipfile
with zipfile.ZipFile('$TMP/p.zip','w',zipfile.ZIP_DEFLATED,compresslevel=9) as z:
    for r,_,fs in os.walk('.'):
        for f in fs: z.write(os.path.join(r,f))")
split -b 45m -d -a 3 --numeric-suffixes=1 "$TMP/p.zip" "$RAIZ/pacote_python/python-win64.zip."
rm -rf "$TMP"
ls -la "$RAIZ/pacote_python"
