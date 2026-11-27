"""MemoFormat CM - moteur de mise en page academique (prototype).

Travaille directement sur le .docx de l'etudiant (images conservees) :
styles, detection des titres, legendes numerotees, page de garde, 3 sections
(garde sans numero / liminaires en romain / corps en arabe), champs Word (TOC).
"""
import os, re, shutil, subprocess, time, unicodedata
from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_ALIGN_PARAGRAPH as AL
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

MAXW = int(Cm(15.5))  # largeur utile : 21 - 3 - 2,5 cm

H1_TITRES = {"DEDICACE", "DEDICACES", "REMERCIEMENTS", "AVANT-PROPOS", "AVANT PROPOS", "RESUME",
             "ABSTRACT", "SIGLES ET ABREVIATIONS", "LISTE DES SIGLES ET ABREVIATIONS",
             "INTRODUCTION", "INTRODUCTION GENERALE", "GENERAL INTRODUCTION", "CONCLUSION",
             "CONCLUSION GENERALE", "GENERAL CONCLUSION", "BIBLIOGRAPHIE", "REFERENCES",
             "REFERENCES BIBLIOGRAPHIQUES", "WEBOGRAPHIE", "ANNEXE", "ANNEXES",
             "ACKNOWLEDGEMENTS", "DEDICATION"}
INTROS = {"INTRODUCTION", "INTRODUCTION GENERALE", "GENERAL INTRODUCTION"}
DROP = {"SOMMAIRE", "TABLE DES MATIERES", "LISTE DES FIGURES", "LISTE DES TABLEAUX",
        "TABLE OF CONTENTS", "LIST OF FIGURES", "LIST OF TABLES"}  # regeneres automatiquement

RE_CHAP = re.compile(r'^(CHAPITRE|CHAPTER|PARTIE|PART)\s+([IVXLC]+|\d+|PREMIER|UN|DEUX)\b', re.I)
RE_ROM = re.compile(r'^[IVX]{1,5}[\.\)\-]\s+\S')
RE_LET = re.compile(r'^[A-Z][\.\)]\s+\S')
RE_D3 = re.compile(r'^\d+\.\d+\.\d+\.?\s+\S')
RE_D2 = re.compile(r'^\d+\.\d+\.?\s+\S')
RE_NUM = re.compile(r'^\d{1,2}[\.\)]\s+\S')
RE_CAP = re.compile(r'^(figure|fig\.?|graphique|tableau|table)\s*\d*\s*[:.\-–—]\s*(.+)$', re.I)


def _norm(s):
    s = unicodedata.normalize('NFKD', s).encode('ascii', 'ignore').decode().upper()
    return re.sub(r'\s+', ' ', s).strip(' :.-')


# ---------- styles ----------
def _style(doc, name):
    try:
        return doc.styles[name]
    except KeyError:
        s = doc.styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)
        s.base_style = doc.styles['Normal']
        return s


def _font(s, name, size, bold=None, italic=None):
    f = s.font
    f.name, f.size = name, Pt(size)
    f.color.rgb = RGBColor(0, 0, 0)
    if bold is not None: f.bold = bold
    if italic is not None: f.italic = italic
    rf = s.element.get_or_add_rPr().find(qn('w:rFonts'))
    if rf is not None:
        for a in ('w:asciiTheme', 'w:hAnsiTheme', 'w:eastAsiaTheme', 'w:cstheme'):
            rf.attrib.pop(qn(a), None)
        rf.set(qn('w:cs'), name); rf.set(qn('w:eastAsia'), name)


def _pf(s, al=AL.LEFT, before=0, after=0, ls=1.0, left=0, first=0, keep=False, pb=False):
    f = s.paragraph_format
    f.alignment, f.space_before, f.space_after, f.line_spacing = al, Pt(before), Pt(after), ls
    f.left_indent, f.first_line_indent = Cm(left), Cm(first)
    f.keep_with_next, f.page_break_before = keep, pb


def _styles(doc, font, size):
    n = doc.styles['Normal']
    _font(n, font, size)
    _pf(n, AL.JUSTIFY, 0, 6, 1.5, first=1.25)
    for lvl, (sz, al, sb, sa) in {1: (size + 2, AL.CENTER, 0, 12), 2: (size + 1, AL.LEFT, 12, 6),
                                  3: (size, AL.LEFT, 10, 4)}.items():
        s = _style(doc, f'Heading {lvl}')
        _font(s, font, sz, bold=True, italic=(lvl == 3))
        s.font.all_caps = (lvl == 1)
        ppr = s.element.pPr
        if ppr is not None:
            for e in ppr.findall(qn('w:numPr')): ppr.remove(e)
        _pf(s, al, sb, sa, 1.15, keep=True, pb=(lvl == 1))
    c = _style(doc, 'Caption')
    _font(c, font, size - 1, bold=True, italic=False)
    _pf(c, AL.CENTER, 6, 12, 1.0)
    for i, nm in enumerate(('toc 1', 'toc 2', 'toc 3', 'table of figures')):
        s = _style(doc, nm)
        _font(s, font, size, bold=(i == 0))
        _pf(s, AL.LEFT, 0, 4, 1.15, left=(0.6 * i if i < 3 else 0))
    tt = _style(doc, 'Texte tableau')
    _font(tt, font, size - 1)
    _pf(tt, AL.LEFT, 2, 2, 1.0)
    tl = _style(doc, 'Titre liminaire')
    _font(tl, font, size + 2, bold=True)
    _pf(tl, AL.CENTER, 0, 18, 1.15, pb=True)


# ---------- champs Word ----------
def _fc(p, kind):
    r = p.add_run()
    e = OxmlElement('w:fldChar'); e.set(qn('w:fldCharType'), kind)
    r._r.append(e)


def _fld(p, instr, shown=''):
    _fc(p, 'begin')
    r = p.add_run()
    it = OxmlElement('w:instrText'); it.set(qn('xml:space'), 'preserve'); it.text = f' {instr} '
    r._r.append(it)
    _fc(p, 'separate'); p.add_run(shown); _fc(p, 'end')


# ---------- analyse du manuscrit ----------
def _gras(p):
    return all(r.bold for r in p.runs if r.text.strip())


def _niveau(p, t, n):
    m = re.match(r'(heading|titre)\s*(\d)', p.style.name or '', re.I)
    if m: return min(int(m.group(2)), 3)
    if n in H1_TITRES: return 1
    if not (len(t) <= 120 and len(t.split()) <= 18 and not t.endswith((',', ';'))): return None
    if RE_CHAP.match(t): return 1
    if t.endswith('.'): return None
    if RE_D3.match(t): return 3
    if RE_D2.match(t): return 2
    if RE_ROM.match(t): return 2          # I. II. -> Titre 2
    if RE_LET.match(t): return 3          # A. B. -> Titre 3
    if RE_NUM.match(t) and _gras(p): return 3  # 1. 2. (en gras) -> Titre 3
    return None


def _strip(p, keep_ind=False):
    ppr = p._p.pPr
    if ppr is not None:
        for tag in ('w:spacing', 'w:jc', 'w:contextualSpacing', 'w:pageBreakBefore') + (() if keep_ind else ('w:ind',)):
            for e in ppr.findall(qn(tag)): ppr.remove(e)
    for r in p.runs:
        rpr = r._r.rPr
        if rpr is not None:
            for tag in ('w:rFonts', 'w:sz', 'w:szCs', 'w:color'):
                for e in rpr.findall(qn(tag)): rpr.remove(e)


def _legende(doc, p, m, langue):
    seq = 'Tableau' if m.group(1).lower() in ('tableau', 'table') else 'Figure'
    lab = ('Table' if langue == 'en' else 'Tableau') if seq == 'Tableau' else 'Figure'
    txt = m.group(2).strip()
    for r in list(p.runs): r._r.getparent().remove(r._r)
    p.add_run(lab + ' ')
    _fld(p, f'SEQ {seq} \\* ARABIC', '1')
    p.add_run(' : ' + txt)
    p.style = _style(doc, 'Caption')
    return 'fig' if seq == 'Figure' else 'tab'


def _classify(doc, rap, langue):
    intro, skip = None, False
    for p in list(doc.paragraphs):
        for br in p._p.xpath('.//w:br[@w:type="page"]'): br.getparent().remove(br)
        t = p.text.strip(); n = _norm(t)
        media = bool(p._p.xpath('.//w:drawing | .//w:pict'))
        if n in DROP: skip = True
        elif skip and n in H1_TITRES: skip = False
        if skip or (not t and not media):
            p._p.getparent().remove(p._p); continue
        lvl = _niveau(p, t, n)
        m = RE_CAP.match(t) if lvl is None else None
        if lvl:
            p.style = _style(doc, f'Heading {lvl}'); rap['titres'][lvl - 1] += 1
            if lvl == 1 and intro is None and n in INTROS: intro = p
        elif m and len(t) < 220:
            rap[_legende(doc, p, m, langue)] += 1
        elif not p.style.name.lower().startswith(('list', 'liste')):
            p.style = doc.styles['Normal']
        _strip(p, keep_ind=bool(p._p.xpath('./w:pPr/w:numPr')))
        if media and not t:
            p.alignment = AL.CENTER
            p.paragraph_format.first_line_indent = Cm(0)
            p.paragraph_format.keep_with_next = True
    return intro


def _tables_images(doc, rap):
    body = doc.element.body
    for t in doc.tables:
        rap['tableaux'] += 1
        for row in t.rows:
            for c in row.cells:
                for p in c.paragraphs:
                    p.style = doc.styles['Texte tableau']; _strip(p)
    for inl in body.iter(qn('wp:inline')):
        rap['images'] += 1
        ext = inl.find(qn('wp:extent')); cx, cy = int(ext.get('cx')), int(ext.get('cy'))
        if cx > MAXW:
            k = MAXW / cx
            ext.set('cx', str(int(cx * k))); ext.set('cy', str(int(cy * k)))
            for a in inl.iter(qn('a:ext')):
                if a.get('cx'): a.set('cx', str(int(cx * k))); a.set('cy', str(int(cy * k)))
    flottants = len(body.findall('.//' + qn('wp:anchor')))
    if flottants: rap['alertes'].append(f"{flottants} image(s) flottante(s) non réajustée(s) : à vérifier.")
    if rap['images'] > rap['fig']: rap['alertes'].append(f"{rap['images'] - rap['fig']} image(s) sans légende « Figure n : … ».")
    if rap['tableaux'] > rap['tab']: rap['alertes'].append(f"{rap['tableaux'] - rap['tab']} tableau(x) sans légende « Tableau n : … ».")


# ---------- blocs generes ----------
def _block(doc, fn):
    body = doc.element.body; start = len(body) - 1
    fn()
    return list(body)[start:-1]


def _brk():
    p = OxmlElement('w:p'); ppr = OxmlElement('w:pPr')
    ppr.append(OxmlElement('w:sectPr')); p.append(ppr)
    return p


def _box(tbl):
    tp = tbl._tbl.tblPr
    b = OxmlElement('w:tblBorders')
    for e in ('top', 'left', 'bottom', 'right'):
        x = OxmlElement(f'w:{e}')
        for k, v in (('val', 'single'), ('sz', '12'), ('space', '0'), ('color', '000000')): x.set(qn(f'w:{k}'), v)
        b.append(x)
    look = tp.find(qn('w:tblLook'))
    look.addprevious(b) if look is not None else tp.append(b)


def _cover(doc, m, logo, logo_ent, langue):
    T = lambda fr, en: fr if langue == 'fr' else en

    def fmt(p, sz=12, b=False, i=False, al=AL.CENTER, before=0, after=0, txt=''):
        pf = p.paragraph_format
        pf.first_line_indent, pf.line_spacing = Cm(0), 1.0
        pf.space_before, pf.space_after = Pt(before), Pt(after)
        p.alignment = al
        if txt:
            r = p.add_run(txt); r.bold, r.italic = b, i; r.font.size = Pt(sz)
        return p

    L = [("RÉPUBLIQUE DU CAMEROUN", 1, 0), ("Paix – Travail – Patrie", 0, 1), ("*****", 0, 0),
         (m.get('ministere', '').upper(), 1, 0), ("*****", 0, 0), (m.get('universite', '').upper(), 1, 0)]
    R = [("REPUBLIC OF CAMEROON", 1, 0), ("Peace – Work – Fatherland", 0, 1), ("*****", 0, 0),
         (m.get('ministere_en', '').upper(), 1, 0)]
    t = doc.add_table(rows=1, cols=2)
    for cell, lines in zip(t.rows[0].cells, (L, R)):
        for k, (tx, b, i) in enumerate([x for x in lines if x[0]]):
            fmt(cell.paragraphs[0] if k == 0 else cell.add_paragraph(), 10, b, i, txt=tx)
    t2 = doc.add_table(rows=1, cols=2)
    for cell, img in zip(t2.rows[0].cells, (logo, logo_ent)):
        p = fmt(cell.paragraphs[0], 10, before=18)
        if img: p.add_run().add_picture(img, width=Cm(3))
    fmt(doc.add_paragraph(), 14, True, before=30, txt=m.get('type', 'RAPPORT DE STAGE'))
    if m.get('filiere'): fmt(doc.add_paragraph(), 12, before=6, txt=T('Filière : ', 'Field: ') + m['filiere'])
    if m.get('niveau'): fmt(doc.add_paragraph(), 12, txt=T('Niveau : ', 'Level: ') + m['niveau'])
    fmt(doc.add_paragraph(), 12, before=18)
    box = doc.add_table(rows=1, cols=1); _box(box)
    fmt(box.rows[0].cells[0].paragraphs[0], 16, True, before=10, after=10, txt=m.get('theme', '').upper())
    etu = m.get('etudiant', '') + (f" ({m['matricule']})" if m.get('matricule') else '')
    rows = [(T('Rédigé et soutenu par :', 'Written and defended by:'), etu),
            (T('Encadreur académique :', 'Academic supervisor:'), m.get('encadreur_acad', '')),
            (T('Encadreur professionnel :', 'Professional supervisor:'), m.get('encadreur_pro', '')),
            (T('Entreprise d’accueil :', 'Host company:'), m.get('entreprise', ''))]
    first = True
    for lab, val in rows:
        if val.strip():
            p = fmt(doc.add_paragraph(), 12, before=24 if first else 6, al=AL.LEFT)
            r = p.add_run(lab + ' '); r.bold = True; p.add_run(val); first = False
    fmt(doc.add_paragraph(), 12, True, before=36, txt=T('Année académique ', 'Academic year ') + m.get('annee', ''))


def _toc(doc, rap, langue):
    T = lambda fr, en: fr if langue == 'fr' else en
    ph = T('Clic droit > Mettre à jour le champ pour afficher la table.', 'Right-click > Update field to display.')

    def bloc(titre, instr):
        doc.add_paragraph(titre, style=_style(doc, 'Titre liminaire'))
        p = doc.add_paragraph(); p.paragraph_format.first_line_indent = Cm(0)
        _fld(p, instr, ph)

    bloc(T('SOMMAIRE', 'TABLE OF CONTENTS'), 'TOC \\o "1-3" \\h \\z \\u')
    if rap['fig']: bloc(T('LISTE DES FIGURES', 'LIST OF FIGURES'), 'TOC \\h \\z \\c "Figure"')
    if rap['tab']: bloc(T('LISTE DES TABLEAUX', 'LIST OF TABLES'), 'TOC \\h \\z \\c "Tableau"')


# ---------- sections & pagination ----------
def _sections(doc):
    S = doc.sections
    for s in S:
        s.page_width, s.page_height = Cm(21), Cm(29.7)
        s.left_margin = Cm(3)
        s.right_margin = s.top_margin = s.bottom_margin = Cm(2.5)
        s.header_distance = s.footer_distance = Cm(1.25)
        s.gutter = Cm(0)
    for i, fmt in ((1, 'lowerRoman'), (2, 'decimal')):  # 0 = garde : aucun numero
        s = S[i]; s.footer.is_linked_to_previous = False
        p = s.footer.paragraphs[0]
        for r in list(p.runs): r._r.getparent().remove(r._r)
        p.alignment = AL.CENTER
        p.paragraph_format.first_line_indent = Cm(0); p.paragraph_format.line_spacing = 1.0
        _fld(p, 'PAGE', '1')
        pg = OxmlElement('w:pgNumType'); pg.set(qn('w:fmt'), fmt); pg.set(qn('w:start'), '1')
        s._sectPr.find(qn('w:pgMar')).addnext(pg)


def formater(src, out, meta, font='Times New Roman', size=12, logo=None, logo_ent=None, langue='fr'):
    """src/out : chemins .docx. meta : dict (voir app.py). Retourne un rapport d'analyse."""
    doc = Document(src); body = doc.element.body
    rap = {'titres': [0, 0, 0], 'fig': 0, 'tab': 0, 'images': 0, 'tableaux': 0, 'alertes': []}
    for sp in body.xpath('.//w:p/w:pPr/w:sectPr'): sp.getparent().remove(sp)
    fin = body.find(qn('w:sectPr'))
    if fin is None: fin = OxmlElement('w:sectPr'); body.append(fin)
    for ch in list(fin): fin.remove(ch)
    for sdt in body.findall(qn('w:sdt')):  # ancien sommaire Word
        if any('TOC' in (x.text or '') for x in sdt.iter(qn('w:instrText'))): body.remove(sdt)
    _styles(doc, font, size)
    intro = _classify(doc, rap, langue)
    _tables_images(doc, rap)
    first = body[0]
    for e in _block(doc, lambda: _cover(doc, meta, logo, logo_ent, langue)): first.addprevious(e)
    first.addprevious(_brk())
    if intro is None:
        rap['alertes'].append("Aucune « Introduction générale » détectée : la numérotation arabe démarre au 1er titre du manuscrit.")
    anchor = intro._p if intro is not None else first
    for e in _block(doc, lambda: _toc(doc, rap, langue)): anchor.addprevious(e)
    anchor.addprevious(_brk())
    _sections(doc)
    uf = OxmlElement('w:updateFields'); uf.set(qn('w:val'), 'true')
    doc.settings.element.append(uf)
    doc.core_properties.title = meta.get('theme', ''); doc.core_properties.author = meta.get('etudiant', '')
    doc.save(out)
    return rap


# ---------- PDF (LibreOffice) ----------
def export_pdf(docx_path, outdir, port=2002):
    """Retourne (chemin_pdf | None, message). Met a jour le sommaire si le module uno est disponible."""
    soffice = shutil.which('soffice') or shutil.which('libreoffice')
    if not soffice: return None, "LibreOffice introuvable : PDF non généré."
    pdf = os.path.join(outdir, os.path.splitext(os.path.basename(docx_path))[0] + '.pdf')
    try:
        import uno
        from com.sun.star.beans import PropertyValue
    except ImportError:
        subprocess.run([soffice, '--headless', '--convert-to', 'pdf', '--outdir', outdir, docx_path], check=True, timeout=180)
        return pdf, "PDF généré, mais sommaire NON mis à jour (module uno absent : apt install python3-uno)."
    proc = subprocess.Popen([soffice, '--headless', '--norestore', f'--accept=socket,host=localhost,port={port};urp;'])
    try:
        local = uno.getComponentContext()
        res = local.ServiceManager.createInstanceWithContext('com.sun.star.bridge.UnoUrlResolver', local)
        ctx = None
        for _ in range(40):
            try:
                ctx = res.resolve(f'uno:socket,host=localhost,port={port};urp;StarOffice.ComponentContext'); break
            except Exception:
                time.sleep(1)
        if ctx is None: return None, "Connexion à LibreOffice impossible."
        desk = ctx.ServiceManager.createInstanceWithContext('com.sun.star.frame.Desktop', ctx)
        pv = lambda n, v: PropertyValue(Name=n, Value=v)
        d = desk.loadComponentFromURL(uno.systemPathToFileUrl(os.path.abspath(docx_path)), '_blank', 0, (pv('Hidden', True),))
        for _ in range(2):  # 2 passes : les numeros de page bougent apres la 1re mise a jour
            idx = d.getDocumentIndexes()
            for i in range(idx.getCount()): idx.getByIndex(i).update()
        d.storeToURL(uno.systemPathToFileUrl(os.path.abspath(pdf)), (pv('FilterName', 'writer_pdf_Export'),))
        d.close(True)
        return pdf, "PDF généré, sommaire mis à jour."
    finally:
        proc.terminate()
