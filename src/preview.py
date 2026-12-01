"""Renderiza los PDF de entregables/ a hojas de contacto PNG para revisión visual.

Uso: .venv/bin/python src/preview.py <carpeta_salida>
"""
import sys
from pathlib import Path

import pymupdf
from PIL import Image

ROOT = Path(__file__).resolve().parent.parent
out = Path(sys.argv[1])
out.mkdir(parents=True, exist_ok=True)
for name, cols, dpi in (("Informe", 4, 55), ("Presentacion", 3, 45)):
    doc = pymupdf.open(ROOT / "entregables" / f"{name}.pdf")
    ims = []
    for page in doc:
        pm = page.get_pixmap(dpi=dpi)
        ims.append(Image.frombytes("RGB", (pm.width, pm.height), pm.samples))
    w, h = ims[0].size
    rows = (len(ims) + cols - 1) // cols
    sheet = Image.new("RGB", (w * cols, h * rows), "gray")
    for i, im in enumerate(ims):
        sheet.paste(im, ((i % cols) * w, (i // cols) * h))
    sheet.save(out / f"{name}_sheet.png")
    print(name, doc.page_count, "páginas")
