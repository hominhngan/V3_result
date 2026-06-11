# -*- coding: utf-8 -*-
import copy
import openpyxl
import docx
from docx.shared import Pt
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

SRC_XLSX = 'Book1.xlsx'
REF_DOCX = 'Manuscipt V1.docx'
TGT_DOCX = 'Manuscript 3.docx'
import sys
OUT_DOCX = sys.argv[1] if len(sys.argv) > 1 else 'Manuscript 3.docx'

FONT = 'Times New Roman'
SZ = Pt(11)

# ---------------- read workbook ----------------
wb = openpyxl.load_workbook(SRC_XLSX, data_only=True)

def fmt(v):
    if v is None:
        return ''
    if isinstance(v, float):
        s = ('%.10f' % v).rstrip('0').rstrip('.')
        return s if s != '-0' else '0'
    return str(v)

def sheet_rows(name):
    ws = wb[name]
    out = []
    for row in ws.iter_rows(values_only=True):
        out.append(list(row))
    return out

def arrow(s):
    return s.replace('->', '→') if isinstance(s, str) else s

# ---- Table 1: Model evaluation results (loadings + reliability) ----
ws1 = wb['Sheet1']
rows1 = list(ws1.iter_rows(values_only=True))
headers1 = rows1[0]
constr_cols = {i: h for i, h in enumerate(headers1) if h}
loadings = {}  # construct -> list of (qnum, item, loading)
for r in rows1[1:]:
    item = r[0]
    if item is None:
        continue
    for ci, h in constr_cols.items():
        v = r[ci]
        if v not in (None, ''):
            loadings.setdefault(h, []).append((int(str(item)[1:]) if str(item)[1:].isdigit() else 0, item, v))

rel = {}  # construct -> (CA, rho_a, rho_c, AVE)
for r in sheet_rows('Sheet2')[1:]:
    if r[0]:
        rel[r[0]] = (r[1], r[2], r[3], r[4])

# reflective constructs = those present in Sheet2, in Sheet2 order
sheet2_order = [r[0] for r in sheet_rows('Sheet2')[1:] if r[0]]

t1_header = ['Latent constructs', 'Items', 'Loadings', 'CA', 'CR (rho_a)', 'CR (rho_c)', 'AVE']
t1_rows = []
for c in sheet2_order:
    items = sorted(loadings.get(c, []))
    ca, ra, rc, ave = rel[c]
    for idx, (_, item, load) in enumerate(items):
        if idx == 0:
            t1_rows.append([c, str(item), fmt(load), fmt(ca), fmt(ra), fmt(rc), fmt(ave)])
        else:
            t1_rows.append([c, str(item), fmt(load), '', '', '', ''])

# ---- Table 2: Outer weights of formative constructs ----
ow = sheet_rows('Outer weight')
t2_header = [fmt(x) for x in ow[0]]
t2_header[0] = ''
t2_rows = [[arrow(fmt(c)) for c in r] for r in ow[1:] if any(c not in (None, '') for c in r)]

# ---- Table 3: HTMT ----
s3 = sheet_rows('Sheet3')
t3_header = [fmt(x) for x in s3[0]]
t3_rows = [[fmt(c) for c in r] for r in s3[1:] if any(c not in (None, '') for c in r)]

# ---- Table 4: Model fit (Saturated model block of Sheet4) ----
s4 = sheet_rows('Sheet4')
# find the fit block: a row whose 2nd cell == 'Saturated model'
fit_header_idx = None
for i, r in enumerate(s4):
    if len(r) > 1 and r[1] == 'Saturated model':
        fit_header_idx = i
        break
t4_header = ['', 'Saturated model']
t4_rows = []
for r in s4[fit_header_idx + 1:]:
    if r[0]:
        t4_rows.append([fmt(r[0]), fmt(r[1])])

# ---- Tables 5,6,7: Direct / Indirect / Total ----
def effects_table(name):
    rs = sheet_rows(name)
    hdr = [fmt(x) for x in rs[0]]
    hdr[0] = ''
    body = [[arrow(fmt(c)) for c in r] for r in rs[1:] if any(c not in (None, '') for c in r)]
    return hdr, body

t5_header, t5_rows = effects_table('Direct ')
t6_header, t6_rows = effects_table('Indirect')
t7_header, t7_rows = effects_table('Total')

# ---- Table 8: Predictive capability (R2 + Q2predict blocks of Sheet4) ----
# R2 block: rows with construct in col0 and R-square in col1 (top of Sheet4)
r2 = {}
q2 = {}
order_keys = []
for r in s4[:fit_header_idx]:   # only the explanatory/predictive blocks, before model-fit
    # R2 block: col0 name, col1 numeric R2, col2 R2-adjusted
    if r and isinstance(r[0], str) and r[0] != '' and len(r) > 2 and isinstance(r[1], (int, float)):
        if r[0] not in r2:
            order_keys.append(r[0])
        r2[r[0]] = (r[1], r[2])
    # Q2 block lives in cols 6..9: col6 name, col7 Q2predict, col8 RMSE, col9 MAE
    if len(r) > 9 and isinstance(r[6], str) and isinstance(r[7], (int, float)):
        q2[r[6]] = (r[7], r[8], r[9])

t8_header = ['', 'R-square', 'R-square adjusted', 'Q²predict', 'RMSE', 'MAE']
t8_order = order_keys
t8_rows = []
for k in t8_order:
    a, b = r2[k]
    c, d, e = q2.get(k, ('', '', ''))
    t8_rows.append([k, fmt(a), fmt(b), fmt(c), fmt(d), fmt(e)])

# ================= document assembly =================
ref = docx.Document(REF_DOCX)
# capture pPr templates
def grab_pPr(doc, idx):
    p = doc.paragraphs[idx]._p
    pPr = p.find(qn('w:pPr'))
    return copy.deepcopy(pPr) if pPr is not None else None

cap_pPr = grab_pPr(ref, 101)   # caption
h2_pPr = grab_pPr(ref, 98)     # 5.2 heading
h3_pPr = grab_pPr(ref, 107)    # 5.3.1 sub heading

doc = docx.Document(TGT_DOCX)

# find reference paragraph "6. Discussion"
ref_p = None
for p in doc.paragraphs:
    if p.text.strip() == '6. Discussion':
        ref_p = p
        break
if ref_p is None:
    raise SystemExit('Could not find "6. Discussion" anchor')
anchor = ref_p._p

def style_run(r, bold=False, italic=False):
    r.font.name = FONT
    r.font.size = SZ
    r.font.bold = bold
    if italic:
        r.font.italic = True
    rPr = r._element.get_or_add_rPr()
    rFonts = rPr.find(qn('w:rFonts'))
    if rFonts is None:
        rFonts = OxmlElement('w:rFonts')
        rPr.insert(0, rFonts)
    for a in ('w:ascii', 'w:hAnsi', 'w:cs', 'w:eastAsia'):
        rFonts.set(qn(a), FONT)

def new_para_before(anchor_el, pPr_template):
    p = OxmlElement('w:p')
    if pPr_template is not None:
        p.append(copy.deepcopy(pPr_template))
    anchor_el.addprevious(p)
    return docx.text.paragraph.Paragraph(p, None)

def add_heading(text, pPr_template):
    para = new_para_before(anchor, pPr_template)
    r = para.add_run(text)
    style_run(r, bold=True)
    return para

def add_caption(num, desc):
    para = new_para_before(anchor, cap_pPr)
    r1 = para.add_run('Table %d.' % num)
    style_run(r1, bold=True)
    r2 = para.add_run(' ' + desc)
    style_run(r2, bold=False)
    return para

def add_blank():
    p = OxmlElement('w:p')
    anchor.addprevious(p)

def set_cell_borders(tc, top=False, bottom=False):
    tcPr = tc.get_or_add_tcPr()
    old = tcPr.find(qn('w:tcBorders'))
    if old is not None:
        tcPr.remove(old)
    b = OxmlElement('w:tcBorders')
    for edge in ('top', 'left', 'bottom', 'right'):
        e = OxmlElement('w:' + edge)
        if (edge == 'top' and top) or (edge == 'bottom' and bottom):
            e.set(qn('w:val'), 'single')
            e.set(qn('w:sz'), '4')
            e.set(qn('w:space'), '0')
            e.set(qn('w:color'), 'auto')
        else:
            e.set(qn('w:val'), 'nil')
        b.append(e)
    tcPr.append(b)

def set_valign(tc):
    tcPr = tc.get_or_add_tcPr()
    v = tcPr.find(qn('w:vAlign'))
    if v is None:
        v = OxmlElement('w:vAlign')
        tcPr.append(v)
    v.set(qn('w:val'), 'center')

def add_table(header, rows, total_w=9195):
    ncol = len(header)
    data = [header] + rows
    nrow = len(data)
    tbl = doc.add_table(rows=nrow, cols=ncol)
    tblel = tbl._tbl
    # tblPr: fixed layout + width, no default borders
    tblPr = tbl._tbl.tblPr
    # width
    tblW = tblPr.find(qn('w:tblW'))
    if tblW is None:
        tblW = OxmlElement('w:tblW')
        tblPr.append(tblW)
    tblW.set(qn('w:w'), str(total_w))
    tblW.set(qn('w:type'), 'dxa')
    layout = OxmlElement('w:tblLayout')
    layout.set(qn('w:type'), 'fixed')
    tblPr.append(layout)
    # column widths: col0 wider
    if ncol > 1:
        w0 = int(total_w * 0.30) if ncol <= 7 else int(total_w * 0.18)
        rest = (total_w - w0) // (ncol - 1)
        widths = [w0] + [rest] * (ncol - 1)
    else:
        widths = [total_w]
    # apply
    for ri in range(nrow):
        is_header = (ri == 0)
        is_last = (ri == nrow - 1)
        for ci in range(ncol):
            cell = tbl.cell(ri, ci)
            # width
            tcPr = cell._tc.get_or_add_tcPr()
            tcW = tcPr.find(qn('w:tcW'))
            if tcW is None:
                tcW = OxmlElement('w:tcW')
                tcPr.append(tcW)
            tcW.set(qn('w:w'), str(widths[ci]))
            tcW.set(qn('w:type'), 'dxa')
            set_valign(cell._tc)
            top = is_header
            bottom = is_header or is_last
            set_cell_borders(cell._tc, top=top, bottom=bottom)
            # text
            para = cell.paragraphs[0]
            pf = para.paragraph_format
            pf.space_before = Pt(0)
            pf.space_after = Pt(0)
            pf.line_spacing = 1.15
            if ci == 0:
                para.alignment = None
            else:
                from docx.enum.text import WD_ALIGN_PARAGRAPH
                para.alignment = WD_ALIGN_PARAGRAPH.CENTER
            txt = data[ri][ci] if ci < len(data[ri]) else ''
            r = para.add_run('' if txt is None else str(txt))
            style_run(r, bold=is_header)
    # move table before anchor
    anchor.addprevious(tblel)
    return tbl

# ---------------- emit content ----------------
add_heading('5.2. Measurement model evaluation', h2_pPr)

add_caption(1, 'Model evaluation results')
add_table(t1_header, t1_rows)
add_blank()

add_caption(2, 'Outer weights of formative constructs')
add_table(t2_header, t2_rows)
add_blank()

add_caption(3, 'Discriminant validity through Heterotrait-monotrait ratio (HTMT)')
add_table(t3_header, t3_rows)
add_blank()

add_heading('5.3. Structural model evaluation', h2_pPr)
add_heading('5.3.1. Model fit', h3_pPr)
add_caption(4, 'Model fit')
add_table(t4_header, t4_rows)
add_blank()

add_heading('5.3.2. Effects', h3_pPr)
add_caption(5, 'Direct effects')
add_table(t5_header, t5_rows)
add_blank()

add_caption(6, 'Indirect effects')
add_table(t6_header, t6_rows)
add_blank()

add_caption(7, 'Total effects')
add_table(t7_header, t7_rows)
add_blank()

add_heading('5.3.3. Model prediction', h3_pPr)
add_caption(8, 'Predictive capability')
add_table(t8_header, t8_rows)
add_blank()

doc.save(OUT_DOCX)
print('Saved', OUT_DOCX)
print('Counts: T1', len(t1_rows), 'T2', len(t2_rows), 'T3', len(t3_rows),
      'T4', len(t4_rows), 'T5', len(t5_rows), 'T6', len(t6_rows),
      'T7', len(t7_rows), 'T8', len(t8_rows))
