"""Build the blue resume template (履歷自傳表公版) as .docx with {{placeholders}}.
Usage: python3 make_template.py resume-template.docx logo.png"""
import sys
from docx import Document
from docx.shared import Pt, Cm, RGBColor, Emu
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.section import WD_SECTION
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

OUT, LOGO = sys.argv[1], sys.argv[2]

NAVY, BLUE, LIGHT, LINE, TEXT, MUTED, PALE = '0A2F5C', '1565C0', 'EAF3FD', 'C9D9EE', '1B2A3D', '5B6B80', 'F7FAFE'
EA_FONT, LAT_FONT = 'Microsoft JhengHei', 'Arial'
PAGE_W = Cm(21.0) - Cm(1.6) * 2  # usable width

doc = Document()
sec = doc.sections[0]
sec.page_width, sec.page_height = Cm(21.0), Cm(29.7)
sec.left_margin = sec.right_margin = Cm(1.6)
sec.top_margin, sec.bottom_margin = Cm(1.3), Cm(1.4)
sec.header_distance, sec.footer_distance = Cm(0.6), Cm(0.6)

# default style
st = doc.styles['Normal']
st.font.name = LAT_FONT
st.font.size = Pt(10)
st.font.color.rgb = RGBColor.from_string(TEXT)
st.element.rPr.rFonts.set(qn('w:eastAsia'), EA_FONT)
st.paragraph_format.space_after = Pt(0)
st.paragraph_format.space_before = Pt(0)
st.paragraph_format.line_spacing = 1.15


def run(p, text, size=10, bold=False, color=TEXT, spacing=None):
    r = p.add_run(text)
    r.font.size = Pt(size)
    r.font.bold = bold
    r.font.color.rgb = RGBColor.from_string(color)
    r.font.name = LAT_FONT
    r._element.rPr.rFonts.set(qn('w:eastAsia'), EA_FONT)
    if spacing:
        sp = OxmlElement('w:spacing'); sp.set(qn('w:val'), str(spacing)); r._element.rPr.append(sp)
    return r


def shade(cell, color):
    tcPr = cell._tc.get_or_add_tcPr()
    s = OxmlElement('w:shd'); s.set(qn('w:val'), 'clear'); s.set(qn('w:color'), 'auto'); s.set(qn('w:fill'), color)
    tcPr.append(s)


def borders(cell, color=LINE, size=4, sides=('top', 'left', 'bottom', 'right')):
    tcPr = cell._tc.get_or_add_tcPr()
    b = OxmlElement('w:tcBorders')
    for side in ('top', 'left', 'bottom', 'right'):
        e = OxmlElement('w:' + side)
        if side in sides:
            e.set(qn('w:val'), 'single'); e.set(qn('w:sz'), str(size)); e.set(qn('w:color'), color)
        else:
            e.set(qn('w:val'), 'nil')
        b.append(e)
    tcPr.append(b)


def margins(cell, top=70, bottom=70, left=110, right=110):
    tcPr = cell._tc.get_or_add_tcPr()
    m = OxmlElement('w:tcMar')
    for k, v in (('top', top), ('left', left), ('bottom', bottom), ('right', right)):
        e = OxmlElement('w:' + k); e.set(qn('w:w'), str(v)); e.set(qn('w:type'), 'dxa'); m.append(e)
    tcPr.append(m)


def no_table_borders(t):
    tblPr = t._tbl.tblPr
    b = OxmlElement('w:tblBorders')
    for side in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV'):
        e = OxmlElement('w:' + side); e.set(qn('w:val'), 'nil'); b.append(e)
    tblPr.append(b)


def fixed(t, widths):
    t.autofit = False
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    tblPr = t._tbl.tblPr
    lay = OxmlElement('w:tblLayout'); lay.set(qn('w:type'), 'fixed'); tblPr.append(lay)
    for row in t.rows:
        for i, c in enumerate(row.cells):
            c.width = widths[i]
    grid = t._tbl.tblGrid
    for i, gc in enumerate(grid.findall(qn('w:gridCol'))):
        gc.set(qn('w:w'), str(int(widths[i] / 635)))


def para_border_bottom(p, color=BLUE, size=12):
    pPr = p._p.get_or_add_pPr()
    b = OxmlElement('w:pBdr'); e = OxmlElement('w:bottom')
    e.set(qn('w:val'), 'single'); e.set(qn('w:sz'), str(size)); e.set(qn('w:space'), '3'); e.set(qn('w:color'), color)
    b.append(e); pPr.append(b)


def spacer(pt=6):
    p = doc.add_paragraph(); p.paragraph_format.space_after = Pt(0)
    r = p.add_run(''); r.font.size = Pt(pt)
    p.paragraph_format.line_spacing = Pt(pt)
    return p


def band(title, subtitle, right_label, right_value, big=True):
    t = doc.add_table(rows=1, cols=3)
    no_table_borders(t)
    w = [Cm(2.3), PAGE_W - Cm(2.3) - Cm(3.8), Cm(3.8)]
    fixed(t, w)
    a, b, c = t.rows[0].cells
    for cell in (a, b, c):
        shade(cell, NAVY); margins(cell, 140, 140, 160, 160); cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
    pa = a.paragraphs[0]; pa.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pa.add_run().add_picture(LOGO, width=Cm(1.55 if big else 1.2))
    pb = b.paragraphs[0]
    run(pb, '奇美醫療財團法人奇美醫院', 9, False, 'BFD8F5', 20)
    p2 = b.add_paragraph(); run(p2, title, 14 if big else 13, True, 'FFFFFF')
    p3 = b.add_paragraph(); run(p3, subtitle, 9, False, '9EC5F0')
    pc = c.paragraphs[0]; pc.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    run(pc, right_label, 8, False, '9EC5F0')
    q = c.add_paragraph(); q.alignment = WD_ALIGN_PARAGRAPH.RIGHT; run(q, right_value, 14, True, 'FFFFFF')
    return t


def section(no, title):
    spacer(10)
    p = doc.add_paragraph()
    run(p, no + '  ', 12, True, BLUE)
    run(p, title, 12, True, NAVY)
    para_border_bottom(p, BLUE, 12)
    p.paragraph_format.space_after = Pt(5)
    return p


def kv_table(rows):
    """rows: list of [(label, value), (label, value)] or [(label, value)] (full width)."""
    L = Cm(2.9)
    V = (PAGE_W - L * 2) / 2
    t = doc.add_table(rows=len(rows), cols=4)
    no_table_borders(t)
    fixed(t, [L, V, L, V])
    for i, pairs in enumerate(rows):
        cells = t.rows[i].cells
        if len(pairs) == 1:
            m = cells[1].merge(cells[3])
            groups = [(cells[0], m, pairs[0])]
        else:
            groups = [(cells[0], cells[1], pairs[0]), (cells[2], cells[3], pairs[1])]
        for lc, vc, (lab, val) in groups:
            shade(lc, LIGHT); borders(lc); borders(vc); margins(lc); margins(vc)
            lc.vertical_alignment = vc.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            run(lc.paragraphs[0], lab, 9.5, True, NAVY)
            run(vc.paragraphs[0], val, 10, False, TEXT)
    return t


def text_box(value, min_lines=0):
    t = doc.add_table(rows=1, cols=1)
    no_table_borders(t); fixed(t, [PAGE_W])
    c = t.rows[0].cells[0]
    shade(c, PALE); borders(c, LINE, 4); margins(c, 140, 140, 180, 180)
    p = c.paragraphs[0]; p.paragraph_format.line_spacing = 1.5
    run(p, value, 10.5, False, TEXT)
    return t


# ---------------- footer ----------------
fp = sec.footer.paragraphs[0]
fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
pPr = fp._p.get_or_add_pPr(); b = OxmlElement('w:pBdr'); e = OxmlElement('w:top')
e.set(qn('w:val'), 'single'); e.set(qn('w:sz'), '4'); e.set(qn('w:space'), '4'); e.set(qn('w:color'), LINE); b.append(e); pPr.append(b)
run(fp, '奇美醫療財團法人奇美醫院 教學部　｜　116 年度 PGY 甄試報名資料　｜　{{serial}}　{{nameZh}}', 8, False, MUTED)

# ================= PAGE 1：履歷 =================
band('116 年度畢業後一般醫學訓練（PGY）甄試', '報名資料｜履歷表', '報名序號', '{{serial}}')
spacer(10)

# profile block: 4 kv columns + photo column
L = Cm(2.6); P = Cm(3.5); V = (PAGE_W - L * 2 - P - Cm(0.3)) / 2 - Cm(0.12)
prof = [
    [('姓名', '{{nameZh}}'), ('英文姓名', '{{nameEn}}')],
    [('性別', '{{gender}}'), ('婚姻', '{{marital}}')],
    [('出生日期', '{{birth}}'), ('出生地', '{{birthplace}}')],
    [('身分證字號', '{{idNo}}'), ('甄選時段', '{{session}}')],
    [('手機', '{{mobile}}'), ('E-mail', '{{email}}')],
]
t = doc.add_table(rows=len(prof), cols=6)
no_table_borders(t)
fixed(t, [L, V, L, V, Cm(0.3), P])
for i, pairs in enumerate(prof):
    cells = t.rows[i].cells
    for j, (lab, val) in enumerate(pairs):
        lc, vc = cells[j * 2], cells[j * 2 + 1]
        shade(lc, LIGHT); borders(lc); borders(vc); margins(lc, 90, 90); margins(vc, 90, 90)
        lc.vertical_alignment = vc.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
        run(lc.paragraphs[0], lab, 9.5, True, NAVY)
        if lab == '姓名':
            run(vc.paragraphs[0], val, 13, True, NAVY)
        else:
            run(vc.paragraphs[0], val, 10, False, TEXT)
photo = t.cell(0, 5).merge(t.cell(len(prof) - 1, 5))
t.cell(0, 4).merge(t.cell(len(prof) - 1, 4))
borders(photo, BLUE, 8); shade(photo, PALE); margins(photo, 60, 60, 60, 60)
photo.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
pp = photo.paragraphs[0]; pp.alignment = WD_ALIGN_PARAGRAPH.CENTER
run(pp, '{{photo}}', 9, False, MUTED)

section('01', '聯絡資訊')
kv_table([
    [('通訊地址', '{{addrMail}}')],
    [('戶籍地址', '{{addrHome}}')],
    [('連絡電話', '{{telContact}}'), ('戶籍電話', '{{telHome}}')],
])

section('02', '家庭狀況')
kv_table([
    [('父親', '{{father}}')],
    [('母親', '{{mother}}')],
    [('配偶', '{{spouse}}')],
    [('親屬在本院服務', '{{relative}}')],
])

section('03', '學歷')
kv_table([
    [('畢業學校', '{{school}}'), ('科系', '{{dept}}')],
    [('畢業年月', '{{grad}}'), ('年制', '{{years}}')],
    [('訓練制度', '{{trainType}}'), ('公費生', '{{publicFunded}}')],
    [('實習醫院', '{{internHosp}}')],
])

section('04', '兵役與身分別')
kv_table([
    [('兵役狀況', '{{military}}')],
    [('身分別', '{{identity}}')],
])

# ================= PAGE 2+：自傳 =================
pb = doc.add_paragraph(); pb.paragraph_format.page_break_before = True
pb.paragraph_format.line_spacing = Pt(2); pb.add_run('').font.size = Pt(2)
band('自傳', '{{nameZh}}　｜　{{school}} {{dept}}', '報名序號', '{{serial}}', big=False)

section('05', '實見習醫院／期間')
text_box('{{bioHosp}}')
essays = [
    ('06', '家庭狀況及個人興趣及專長', 'bioFamily'),
    ('07', '參與學校社團活動及擔任幹部經歷', 'bioClub'),
    ('08', '實習階段之學習心得（含參加校內或實習醫院服務事蹟）', 'bioIntern'),
    ('09', '選擇本院為 PGY 訓練醫院考量原因', 'bioReason'),
    ('10', '將來選擇住院醫師訓練醫院、科別及其考量因素', 'bioFuture'),
    ('11', '特殊事蹟', 'bioSpecial'),
]
for no, title, key in essays:
    section(no, title)
    text_box('{{' + key + '}}')

section('12', '檢附資料與聲明')
kv_table([
    [('檢附資料', '{{pdfName}}（{{pdfSize}}）')],
    [('送出時間', '{{submittedAt}}')],
])
spacer(6)
t = doc.add_table(rows=1, cols=1); no_table_borders(t); fixed(t, [PAGE_W])
c = t.rows[0].cells[0]; shade(c, 'FFF8E8'); borders(c, 'F0D9A8', 6); margins(c, 120, 120, 180, 180)
p = c.paragraphs[0]; p.paragraph_format.line_spacing = 1.4
run(p, '聲明　', 10, True, '7A4A00')
run(p, '本人聲明依誠信原則確實填寫資料，並願意接受貴院查證；如有虛偽陳述，願無條件接受取消錄取資格。所附資格證明文件如有偽造、變造或不實等情事者，同意貴院通報衛生福利部取消應考資格及錄取資格。（報名者已於線上勾選同意）', 9.5, False, '7A4A00')

doc.save(OUT)
print('saved', OUT)
