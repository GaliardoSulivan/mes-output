"""
MES 文档生成器 — 基础样式库
字体：微软雅黑（对齐 MES功能设计模版.docx 规范）
用法：其他文档生成脚本 from doc_generator_base import *
"""

from docx import Document
from docx.shared import Pt, RGBColor, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

# ── 字体 ──────────────────────────────────────────────
FONT = '微软雅黑'

# ── 颜色常量（十六进制字符串）─────────────────────────
C_H1        = '1F497D'   # H1 深蓝
C_H2        = '2E75B6'   # H2 中蓝
C_H3        = '404040'   # H3 深灰
C_BODY      = '333333'   # 正文
C_TBL_HDR   = '1F497D'   # 表头背景
C_TBL_ALT   = 'EEF4FB'   # 交替行浅蓝
C_TBL_WHITE = 'FFFFFF'   # 普通行白
C_NOTE_BG   = 'FFF8E7'   # 备注米黄
C_DIVIDER   = 'BDD7EE'   # 分隔线
C_WHITE     = 'FFFFFF'
C_FOOTER    = 'AAAAAA'


# ══════════════════════════════════════════════════════
#  内部工具
# ══════════════════════════════════════════════════════

def _run(run, size_pt, color_hex=C_BODY, bold=False, italic=False):
    """统一设置 run 字体（微软雅黑 + 颜色 + 字号）"""
    run.font.name = FONT
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.get_or_add_rFonts()
    rFonts.set(qn('w:eastAsia'), FONT)
    rFonts.set(qn('w:ascii'),    FONT)
    rFonts.set(qn('w:hAnsi'),    FONT)
    run.font.size   = Pt(size_pt)
    run.font.bold   = bold
    run.font.italic = italic
    run.font.color.rgb = RGBColor.from_string(color_hex)


def _cell_bg(cell, hex_color: str):
    tc   = cell._tc
    tcPr = tc.get_or_add_tcPr()
    for old in tcPr.findall(qn('w:shd')):
        tcPr.remove(old)
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'),   'clear')
    shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'),  hex_color)
    tcPr.append(shd)


def _cell_borders(table, color='B8CCE4'):
    for row in table.rows:
        for cell in row.cells:
            tc   = cell._tc
            tcPr = tc.get_or_add_tcPr()
            for old in tcPr.findall(qn('w:tcBorders')):
                tcPr.remove(old)
            tcB = OxmlElement('w:tcBorders')
            for side in ('top','left','bottom','right','insideH','insideV'):
                b = OxmlElement(f'w:{side}')
                b.set(qn('w:val'),   'single')
                b.set(qn('w:sz'),    '4')
                b.set(qn('w:space'), '0')
                b.set(qn('w:color'), color)
                tcB.append(b)
            tcPr.append(tcB)


# ══════════════════════════════════════════════════════
#  文档初始化
# ══════════════════════════════════════════════════════

def init_doc() -> Document:
    """创建 A4 文档，设置页边距，全局字体微软雅黑"""
    doc = Document()
    sec = doc.sections[0]
    sec.page_width    = Cm(21)
    sec.page_height   = Cm(29.7)
    sec.left_margin   = Cm(2.5)
    sec.right_margin  = Cm(2.5)
    sec.top_margin    = Cm(2.5)
    sec.bottom_margin = Cm(2.0)

    # 全局正文字体
    normal = doc.styles['Normal']
    normal.font.name = FONT
    nEl = normal.element
    nRpr = nEl.get_or_add_rPr()
    nFonts = nRpr.get_or_add_rFonts()
    nFonts.set(qn('w:eastAsia'), FONT)
    return doc


# ══════════════════════════════════════════════════════
#  封面
# ══════════════════════════════════════════════════════

def add_cover(doc, title: str, subtitle: str = ''):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(24)
    p.paragraph_format.space_after  = Pt(4)
    _run(p.add_run(title), 22, C_H1, bold=True)

    if subtitle:
        p2 = doc.add_paragraph()
        p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p2.paragraph_format.space_after = Pt(14)
        _run(p2.add_run(subtitle), 13, C_H2)

    # 分隔线
    pd = doc.add_paragraph()
    pd.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pd.paragraph_format.space_before = Pt(2)
    pd.paragraph_format.space_after  = Pt(10)
    _run(pd.add_run('─' * 66), 8, C_DIVIDER)


# ══════════════════════════════════════════════════════
#  标题（对齐模版：H1=18pt, H2=14pt, H3=11pt）
# ══════════════════════════════════════════════════════

def add_h1(doc, text: str):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(18)
    p.paragraph_format.space_after  = Pt(2)
    _run(p.add_run(text), 18, C_H1, bold=True)
    # 标题下细蓝线
    pl = doc.add_paragraph()
    pl.paragraph_format.space_before = Pt(0)
    pl.paragraph_format.space_after  = Pt(6)
    _run(pl.add_run('─' * 50), 8, C_DIVIDER)


def add_h2(doc, text: str):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after  = Pt(4)
    _run(p.add_run(text), 14, C_H2, bold=True)


def add_h3(doc, text: str):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(8)
    p.paragraph_format.space_after  = Pt(2)
    _run(p.add_run(text), 11, C_H3, bold=True)


# ══════════════════════════════════════════════════════
#  正文 / 列表 / 备注
# ══════════════════════════════════════════════════════

def add_body(doc, text: str, bold=False, indent_cm=0.0):
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(3)
    if indent_cm:
        p.paragraph_format.left_indent = Cm(indent_cm)
    _run(p.add_run(text), 10.5, C_BODY, bold=bold)
    return p


def add_bullet(doc, text: str, level=0):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Cm(0.5 + level * 0.5)
    p.paragraph_format.space_after = Pt(2)
    _run(p.add_run(f'•  {text}'), 10.5, C_BODY)


def add_numbered(doc, items: list):
    for i, text in enumerate(items, 1):
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Cm(0.5)
        p.paragraph_format.space_after = Pt(3)
        _run(p.add_run(f'{i}.  {text}'), 10.5, C_BODY)


def add_note(doc, text: str):
    """设计决策 / 备注块（米黄底色斜体）"""
    p = doc.add_paragraph()
    p.paragraph_format.left_indent  = Cm(0.6)
    p.paragraph_format.right_indent = Cm(0.6)
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after  = Pt(6)
    _run(p.add_run('📌  ' + text), 10, '595959', italic=True)
    pPr = p._p.get_or_add_pPr()
    for old in pPr.findall(qn('w:shd')):
        pPr.remove(old)
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'),   'clear')
    shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'),  C_NOTE_BG)
    pPr.append(shd)


# ══════════════════════════════════════════════════════
#  表格
# ══════════════════════════════════════════════════════

def add_table(doc, headers: list, rows: list, col_widths: list = None):
    """
    标准 MES 表格：深蓝表头 + 交替行 + 细边框
    col_widths: 各列宽度（cm），不传则自动均分页宽
    """
    table = doc.add_table(rows=1 + len(rows), cols=len(headers))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.style     = 'Table Grid'

    # 表头
    for i, h in enumerate(headers):
        cell = table.rows[0].cells[i]
        _cell_bg(cell, C_TBL_HDR)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        _run(p.add_run(h), 10, C_WHITE, bold=True)

    # 数据行
    for ri, row_data in enumerate(rows):
        bg = C_TBL_ALT if ri % 2 == 0 else C_TBL_WHITE
        for ci, val in enumerate(row_data):
            cell = table.rows[ri + 1].cells[ci]
            _cell_bg(cell, bg)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            _run(p.add_run(str(val)), 10, C_BODY)

    # 列宽
    if col_widths:
        for i, w in enumerate(col_widths):
            for row in table.rows:
                row.cells[i].width = Cm(w)

    _cell_borders(table)
    doc.add_paragraph().paragraph_format.space_after = Pt(4)
    return table


# ══════════════════════════════════════════════════════
#  页脚
# ══════════════════════════════════════════════════════

def add_footer_note(doc, text='本文档由 MES 实施团队编制，如有异议请在 3 个工作日内反馈。'):
    doc.add_paragraph()
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _run(p.add_run(text), 9, C_FOOTER, italic=True)
