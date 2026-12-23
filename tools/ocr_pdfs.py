"""OCR the scanned legal PDFs listed in reference/legal_text/_index.tsv (text < 500 chars) for the ids given on the command line.
usage: python tools/ocr_pdfs.py 0081 0204 ...   (writes reference/legal_text/<id>.ocr.txt)"""
import sys, os, io, fitz, numpy as np
from rapidocr_onnxruntime import RapidOCR
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
LT = os.path.join(ROOT, "reference", "legal_text")
BASE = r"P:\Loss Reserving Group\Student Loans\Commutations\Trust Legal Documentation"
idx = {l.split("\t")[0]: l.rstrip("\n").split("\t")[2] for l in open(os.path.join(LT, "_index.tsv"), encoding="utf-8")}
ocr = RapidOCR()
for k in sys.argv[1:]:
    p = os.path.join(BASE, idx[k].lstrip(".\\"))
    out = os.path.join(LT, f"{k}.ocr.txt")
    if os.path.exists(out):
        continue
    try:
        doc = fitz.open(p)
        parts = []
        for pg in range(min(len(doc), 25)):
            pix = doc[pg].get_pixmap(dpi=170)
            img = np.frombuffer(pix.samples, dtype=np.uint8).reshape(pix.h, pix.w, pix.n)[:, :, :3]
            res, _ = ocr(img)
            parts.append(f"--- page {pg+1} ---\n" + "\n".join(r[1] for r in (res or [])))
        open(out, "w", encoding="utf-8").write("\n".join(parts))
        print(k, len(doc), "pages ok", flush=True)
    except Exception as e:
        print(k, "ERR", e, flush=True)
