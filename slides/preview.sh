#!/usr/bin/env bash
# Render slides/micromagnetics-iop2026.pptx to slides/preview/deck.pdf + contact sheets.
# (Snap LibreOffice cannot read hidden folders or /tmp, so we work in slides/_render.)
set -euo pipefail
cd "$(dirname "$0")"
mkdir -p _render preview
cp micromagnetics-iop2026.pptx _render/deck.pptx
libreoffice --headless --convert-to pdf --outdir _render _render/deck.pptx > /dev/null
cp _render/deck.pdf preview/deck.pdf
rm -f _render/p-*.png preview/sheet-*.png
pdftoppm -r 50 -png preview/deck.pdf _render/p 2> /dev/null
files=(_render/p-*.png)
for ((i = 0; i < ${#files[@]}; i += 9)); do
  montage "${files[@]:i:9}" -tile 3x3 -geometry +6+6 -background '#bbb' "preview/sheet-$((i / 9 + 1)).png"
done
echo "preview: $(pwd)/preview/deck.pdf"
