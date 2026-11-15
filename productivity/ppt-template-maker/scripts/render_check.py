#!/usr/bin/env python3
"""pptx 전체를 렌더링해 contact_sheet.png 생성. 사용: python3 render_check.py file.pptx [outdir] [cols]"""
import sys, os, glob, subprocess, shutil
f = sys.argv[1]; out = sys.argv[2] if len(sys.argv) > 2 else 'render_out'; cols = int(sys.argv[3]) if len(sys.argv) > 3 else 4
shutil.rmtree(out, ignore_errors=True); os.makedirs(out)
subprocess.run(['soffice', '--headless', '--convert-to', 'pdf', '--outdir', out, f], check=True, capture_output=True)
pdf = glob.glob(os.path.join(out, '*.pdf'))[0]
subprocess.run(['pdftoppm', '-r', '40', '-png', pdf, os.path.join(out, 's')], check=True)
from PIL import Image
im = [Image.open(x) for x in sorted(glob.glob(os.path.join(out, 's-*.png')))]
w, h = im[0].size; r = (len(im) + cols - 1) // cols
S = Image.new('RGB', (w * cols, h * r), 'white')
for i, x in enumerate(im): S.paste(x, ((i % cols) * w, (i // cols) * h))
S.save(os.path.join(out, 'contact_sheet.png')); print(len(im), '장 →', os.path.join(out, 'contact_sheet.png'))
