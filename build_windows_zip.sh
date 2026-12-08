#!/bin/bash
# Monta dist/gerador_bi_mpox_v<versão>.zip: o Python "embeddable" para Windows, as bibliotecas pandas, numpy e openpyxl
# (wheels win_amd64) e a pasta app/ deste repositório, mais o .bat e o LEIA-ME. O zip roda em Windows sem instalar nada.
#
#   ./build_windows_zip.sh
#
# Precisa de: curl, um Python com pip (variável PYTHON; padrão python3) e rede até python.org e PyPI.
# A pasta de trabalho da montagem é build/ (variável BUILD_DIR para usar outra, por exemplo com os arquivos já baixados).
set -euo pipefail
HERE="$(cd "$(dirname "$0")" && pwd)"
PY="${PYTHON:-python3}"
BUILD="${BUILD_DIR:-$HERE/build}"
OUT="$HERE/dist"
NOME=gerador_bi_mpox
PY_VER=3.14.4
EMB="python-${PY_VER}-embed-amd64.zip"
# sha256 do arquivo baixado de python.org em 2026-11-15 (a página da versão publica assinatura sigstore, não um hash simples)
EMB_SHA256=cda80a9b1e75c0f1b4f9872ca1b417f0d19bce32facc811aea9180e70fad5fb9
LIBS=("pandas==3.1.0" "numpy==2.5.4" "openpyxl==3.1.5")
VERSAO="$("$PY" -c "import re,sys;print(re.search(r'^VERSAO = \"([^\"]+)\"', open(sys.argv[1], encoding='utf-8').read(), re.M).group(1))" "$HERE/app/rodar_bi.py")"
STAGE="$OUT/${NOME}_v${VERSAO}"

mkdir -p "$BUILD/wheels" "$OUT"
[ -f "$BUILD/$EMB" ] || curl -sSL -o "$BUILD/$EMB" "https://www.python.org/ftp/python/${PY_VER}/${EMB}"
(cd "$BUILD" && echo "$EMB_SHA256  $EMB" | sha256sum -c -)

rm -rf "$STAGE" && mkdir -p "$STAGE/python"
"$PY" -m zipfile -e "$BUILD/$EMB" "$STAGE/python"
# O arquivo ._pth fixa o sys.path do interpretador embutido (ele passa a ignorar o PYTHONPATH da máquina)
printf 'python314.zip\n.\nLib\\site-packages\n..\\app\n\nimport site\n' > "$STAGE/python/python314._pth"

# wheels para Windows x64 / CPython 3.14 (sem rede, se já estiverem em $BUILD/wheels)
"$PY" -m pip download -q --no-index --find-links "$BUILD/wheels" --dest "$BUILD/wheels" --platform win_amd64 --only-binary=:all: \
    --python-version 3.14 --implementation cp "${LIBS[@]}" 2>/dev/null || \
"$PY" -m pip download -q --dest "$BUILD/wheels" --platform win_amd64 --only-binary=:all: --python-version 3.14 \
    --implementation cp "${LIBS[@]}"
"$PY" -m pip install -q --no-index --find-links "$BUILD/wheels" --target "$STAGE/python/Lib/site-packages" \
    --platform win_amd64 --only-binary=:all: --python-version 3.14 --implementation cp "${LIBS[@]}"
rm -rf "$STAGE/python/Lib/site-packages/bin"

cp -r "$HERE/app" "$STAGE/app"
cp "$HERE/gerar_bi_mpox.bat" "$STAGE/"
sed "s/@VERSAO@/$VERSAO/; s/@PYVER@/$PY_VER/" "$HERE/LEIA-ME.txt" > "$STAGE/LEIA-ME.txt"
find "$STAGE/app" -name __pycache__ -type d -exec rm -rf {} +
# o .bat e o LEIA-ME precisam ser legíveis no Windows: fim de linha CRLF; o LEIA-ME com BOM, para o Bloco de Notas mostrar os acentos
sed -i 's/\r$//; s/$/\r/' "$STAGE/gerar_bi_mpox.bat" "$STAGE/LEIA-ME.txt"
sed -i '1s/^/\xef\xbb\xbf/' "$STAGE/LEIA-ME.txt"

# o que entrou, com sha256
{
  echo "$NOME versão $VERSAO — montado em $(date +%Y-%m-%d) — Python $PY_VER, ${LIBS[*]}"
  (cd "$STAGE/app" && find . -type f ! -name CONTEUDO.txt | sort | xargs sha256sum)
} > "$STAGE/app/CONTEUDO.txt"

ZIP="$OUT/${NOME}_v${VERSAO}.zip"
rm -f "$ZIP"
"$PY" - "$STAGE" "$ZIP" <<'PYEOF'
import os, sys, zipfile
stage, out = sys.argv[1], sys.argv[2]
base = os.path.basename(stage)
with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED, compresslevel=6) as z:
    for root, _, files in os.walk(stage):
        for f in sorted(files):
            p = os.path.join(root, f)
            z.write(p, os.path.join(base, os.path.relpath(p, stage)))
print(out, os.path.getsize(out), "bytes")
PYEOF
sha256sum "$ZIP"
