#!/usr/bin/env python3
"""
Re-encode every .pptx in slides_src/ into src/slides.js.
Run after editing slide templates so the add-in picks up the new content.

Usage:  python3 encode_slides.py
"""
import base64, os, sys

SRC = 'slides_src'
OUT = 'src/slides.js'

if not os.path.isdir(SRC):
    print(f'ERROR: {SRC} not found. Run from the add-in root.', file=sys.stderr)
    sys.exit(1)

lines = [
    "// AUTO-GENERATED — do not edit by hand. Run encode_slides.py to refresh.",
    "// Each entry is one slide template, base64-encoded .pptx bytes.",
    "",
    "window.ThoughtronsSlides = {",
]
files = sorted(f for f in os.listdir(SRC) if f.endswith('.pptx'))
for f in files:
    name = f[:-5]
    with open(os.path.join(SRC, f), 'rb') as fp:
        lines.append(f'  "{name}": "{base64.b64encode(fp.read()).decode()}",')
lines.append("};")

with open(OUT, 'w') as f:
    f.write('\n'.join(lines))

print(f'Wrote {OUT}  ·  {len(files)} slides  ·  {os.path.getsize(OUT)/1024:.1f} KB')
