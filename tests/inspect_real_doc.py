from docx import Document
from pathlib import Path

files = [
    r'C:\Users\rey\OneDrive\Desktop\RAPPORT\RAPPORT DE STAGE  la blanche.docx',
    r'C:\Users\rey\OneDrive\Desktop\RAPPORT\memoire tcheuffa.docx',
    r'C:\Users\rey\OneDrive\Desktop\RAPPORT\couverture memoire tcheuffa.docx'
]

for fp in files:
    p = Path(fp)
    if not p.exists(): continue
    print(f"\n==========================================")
    print(f"ANALYSE : {p.name}")
    doc = Document(str(p))
    print(f"Sections : {len(doc.sections)}")
    for idx, s in enumerate(doc.sections):
        ht = s.header.paragraphs[0].text if s.header.paragraphs else ""
        ft = s.footer.paragraphs[0].text if s.footer.paragraphs else ""
        print(f"  Sec {idx} | Header: {repr(ht)} | Footer: {repr(ft)}")
    print("--- 15 premiers paragraphes non vides ---")
    c = 0
    for i, para in enumerate(doc.paragraphs):
        t = para.text.strip()
        if t:
            print(f"  p[{i:3d}] ({para.style.name}): {repr(t[:80])}")
            c += 1
            if c >= 15: break
