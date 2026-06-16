#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Recreate the beverage recipe sheet (Chinese tea shop) as a .docx file using python-docx.
"""

from docx import Document
from docx.shared import Cm, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import copy

# ── helpers ──────────────────────────────────────────────────────────────────

def hex_to_rgb(hex_color):
    hex_color = hex_color.lstrip('#')
    return tuple(int(hex_color[i:i+2], 16) for i in (0, 2, 4))


def set_cell_bg(cell, hex_color):
    """Fill a table cell with a solid background colour."""
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear')
    shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'), hex_color.lstrip('#'))
    tcPr.append(shd)


def set_cell_text(cell, text, bold=False, font_size=9, font_name='SimSun',
                  align=WD_ALIGN_PARAGRAPH.CENTER, color=None):
    cell.text = ''
    p = cell.paragraphs[0]
    p.alignment = align
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    run = p.add_run(text)
    run.bold = bold
    run.font.size = Pt(font_size)
    run.font.name = font_name
    # CJK font
    rPr = run._r.get_or_add_rPr()
    rFonts = OxmlElement('w:rFonts')
    rFonts.set(qn('w:eastAsia'), font_name)
    rPr.insert(0, rFonts)
    if color:
        r, g, b = hex_to_rgb(color)
        run.font.color.rgb = RGBColor(r, g, b)


def set_col_width(table, col_index, width_cm):
    for row in table.rows:
        if col_index < len(row.cells):
            cell = row.cells[col_index]
            tc = cell._tc
            tcPr = tc.get_or_add_tcPr()
            tcW = tcPr.find(qn('w:tcW'))
            if tcW is None:
                tcW = OxmlElement('w:tcW')
                tcPr.append(tcW)
            tcW.set(qn('w:w'), str(int(width_cm * 567)))
            tcW.set(qn('w:type'), 'dxa')


def merge_cells_vertical(table, col, row_start, row_end):
    """Merge cells in the same column across rows row_start..row_end (0-based)."""
    cells = [table.cell(r, col) for r in range(row_start, row_end + 1)]
    cells[0].merge(cells[-1])


def add_instruction_para(doc, text, font_size=8.5):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.left_indent = Cm(0)
    run = p.add_run(text)
    run.font.size = Pt(font_size)
    run.font.name = 'SimSun'
    rPr = run._r.get_or_add_rPr()
    rFonts = OxmlElement('w:rFonts')
    rFonts.set(qn('w:eastAsia'), 'SimSun')
    rPr.insert(0, rFonts)
    return p


def style_table(table):
    """Remove default table style and set all borders to thin black."""
    table.style = 'Table Grid'


def add_table_header_row(table, row_idx, texts, bg_color, col_spans=None):
    """
    Fill a header row. col_spans is a list of (start_col, end_col) merges to apply first.
    """
    row = table.rows[row_idx]
    if col_spans:
        for start, end in col_spans:
            table.cell(row_idx, start).merge(table.cell(row_idx, end))
    for i, text in enumerate(texts):
        cell = table.cell(row_idx, i)
        set_cell_bg(cell, bg_color)
        set_cell_text(cell, text, bold=True, font_size=9)


# ── document setup ────────────────────────────────────────────────────────────

doc = Document()

# A4 landscape
section = doc.sections[0]
section.page_width = Cm(29.7)
section.page_height = Cm(21.0)
section.orientation = 1  # landscape

# Narrow margins
for attr in ('left_margin', 'right_margin', 'top_margin', 'bottom_margin'):
    setattr(section, attr, Cm(1.0))

# Default paragraph spacing
style = doc.styles['Normal']
style.font.name = 'SimSun'
style.font.size = Pt(9)

# ── colours ───────────────────────────────────────────────────────────────────
C_JASMINE   = 'CCFF99'   # 茉莉绿茶  yellow-green
C_DIAN_RED  = 'FFCCCC'   # 2号滇红   pink
C_MATCHA    = '99CC99'   # 抹茶      green
C_SAGO      = '99CCCC'   # 西米      blue-green
C_CHEESE    = 'CCE5FF'   # 咸奶酪奶盖 light blue
C_RICE      = 'CC99CC'   # 血糯米    purple
C_PEARL     = 'FFCC99'   # 黑糖珍珠  orange/tan
C_PISTACHIO = 'CCFFCC'   # 开心果奶盖 light green
C_ICE       = 'E0E0E0'   # 冰水      gray
C_COCOA     = 'FFE4B5'   # 可可酱    light brown

# We'll lay out the recipe sheet in a single large table (3-column wrapper)
# Each cell of the wrapper contains one recipe table + instruction text.
# This gives us a 3-column layout without actual text boxes.

wrapper = doc.add_table(rows=4, cols=3)
wrapper.style = 'Table Grid'
# Remove visible borders on wrapper by setting to nil
for row in wrapper.rows:
    for cell in row.cells:
        tc = cell._tc
        tcPr = tc.get_or_add_tcPr()
        tcBorders = OxmlElement('w:tcBorders')
        for side in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV'):
            border = OxmlElement(f'w:{side}')
            border.set(qn('w:val'), 'nil')
            tcBorders.append(border)
        tcPr.append(tcBorders)

# Set equal column widths ~9 cm each
total_width = 27.5  # cm available
col_w = total_width / 3
for row in wrapper.rows:
    for cell in row.cells:
        tc = cell._tc
        tcPr = tc.get_or_add_tcPr()
        tcW = OxmlElement('w:tcW')
        tcW.set(qn('w:w'), str(int(col_w * 567)))
        tcW.set(qn('w:type'), 'dxa')
        tcPr.append(tcW)
        # top-align
        vAlign = OxmlElement('w:vAlign')
        vAlign.set(qn('w:val'), 'top')
        tcPr.append(vAlign)


def get_wrapper_cell(row, col):
    return wrapper.cell(row, col)


def add_inner_table(wrapper_cell, num_rows, num_cols):
    """Add a table inside a wrapper cell."""
    # Clear the cell first
    wrapper_cell.text = ''
    for p in wrapper_cell.paragraphs:
        p.clear()
    tbl = wrapper_cell.add_table(num_rows, num_cols)
    tbl.style = 'Table Grid'
    return tbl


def add_para_to_cell(wrapper_cell, text, font_size=8):
    p = wrapper_cell.add_paragraph()
    p.paragraph_format.space_before = Pt(1)
    p.paragraph_format.space_after = Pt(2)
    run = p.add_run(text)
    run.font.size = Pt(font_size)
    run.font.name = 'SimSun'
    rPr = run._r.get_or_add_rPr()
    rFonts = OxmlElement('w:rFonts')
    rFonts.set(qn('w:eastAsia'), 'SimSun')
    rPr.insert(0, rFonts)
    return p


def fill_row(table, row_idx, texts, bg=None, bold=False, font_size=9, col_spans=None):
    if col_spans:
        for s, e in col_spans:
            try:
                table.cell(row_idx, s).merge(table.cell(row_idx, e))
            except Exception:
                pass
    for i, text in enumerate(texts):
        try:
            cell = table.cell(row_idx, i)
        except IndexError:
            continue
        if bg:
            set_cell_bg(cell, bg)
        set_cell_text(cell, text, bold=bold, font_size=font_size)


# =============================================================================
# TABLE 1: 茉莉绿茶  (row=0, col=0)
# =============================================================================
wc = get_wrapper_cell(0, 0)
wc.text = ''
t1 = wc.add_table(4, 6)
t1.style = 'Table Grid'

# Row 0: header (merged first col across rows 0)
fill_row(t1, 0, ['茉莉绿茶', '冰块', '热水(75℃+)', '茶叶', '泡制计时', '冰块'],
         bg=C_JASMINE, bold=True)
fill_row(t1, 1, ['小量', '145克', '1.5L', '50克', '6分钟', '750克'], font_size=9)
fill_row(t1, 2, ['大量', '290克', '3L', '100克', '', '1500克'], font_size=9)

# Merge 泡制计时 rows 1-2 (col 4)
t1.cell(1, 4).merge(t1.cell(2, 4))

# Row 3: merged across all for label (配方说明 row not needed per spec)
# Actually spec has only 3 data rows. Let's remove row 3 by not using it.
# We already created 4 rows; use row 3 as a spacer or leave blank (it'll show as empty row)
# Better: recreate with 3 rows
# Actually we created 4 rows. Let's just leave row 3 empty or hide it.
# We'll set row 3 height to near-zero
tr = t1.rows[3]._tr
trPr = tr.get_or_add_trPr()
trHeight = OxmlElement('w:trHeight')
trHeight.set(qn('w:val'), '1')
trHeight.set(qn('w:hRule'), 'exact')
trPr.append(trHeight)

add_para_to_cell(wc, '(取1L量杯)称取冰块备用→(取5L量桶)量取热水→热水中加入降温冰→倒茶叶→把勺顺时针搅3-4圈→不加盖→计时→计时到前，释取冰块倒入保温茶桶备用→时间到，过滤茶汤至茶桶(尾段不要)→把勺搅匀', font_size=8)

# =============================================================================
# TABLE 2: 2号滇红  (row=0, col=1)
# =============================================================================
wc = get_wrapper_cell(0, 1)
wc.text = ''
t2 = wc.add_table(3, 5)
t2.style = 'Table Grid'

fill_row(t2, 0, ['2号滇红', '热水(95℃+)', '茶叶', '泡制计时', '冰块'],
         bg=C_DIAN_RED, bold=True)
fill_row(t2, 1, ['小量', '1.5L', '50克', '10分钟', '1000克'], font_size=9)
fill_row(t2, 2, ['大量', '3L', '100克', '', '2000克'], font_size=9)
t2.cell(1, 3).merge(t2.cell(2, 3))

add_para_to_cell(wc, '流程：(取5L量桶)量取热水→(单独量茶叶)倒茶叶→把勺顺时针搅10圈→加盖(实盖)→泡制计时→释取冰块倒入保温茶桶备用→时间到，过滤茶汤至茶桶(尾段不要)→把勺搅匀', font_size=8)

# =============================================================================
# TABLE 3: 抹茶  (row=0, col=2)
# =============================================================================
wc = get_wrapper_cell(0, 2)
wc.text = ''
t3 = wc.add_table(3, 4)
t3.style = 'Table Grid'

fill_row(t3, 0, ['抹茶液', '抹茶粉', '淡奶油', '直饮水'], bg=C_MATCHA, bold=True)
fill_row(t3, 1, ['小份', '10g', '50g', '200g'], font_size=9)
fill_row(t3, 2, ['大份', '20g', '100g', '400g'], font_size=9)

add_para_to_cell(wc, '操作流程：取冰沙机杯先加直饮水、淡奶油、抹茶粉、盖盖放冰沙机打约40秒；打好后倒入保险壶放冰箱冷藏', font_size=8)

# =============================================================================
# TABLE 4: 西米  (row=1, col=0)
# =============================================================================
wc = get_wrapper_cell(1, 0)
wc.text = ''
t4 = wc.add_table(4, 5)
t4.style = 'Table Grid'

fill_row(t4, 0, ['西米', '热水', '西米', '直饮水', '糖浆'], bg=C_SAGO, bold=True)
fill_row(t4, 1, ['配比一', '1500ml', '50克', '100ml', '40'], font_size=9)
fill_row(t4, 2, ['配比二', '2000ml', '100克', '200ml', '80'], font_size=9)
fill_row(t4, 3, ['配比三', '4000ml', '200克', '400ml', '160'], font_size=9)

add_para_to_cell(wc, '珍珠锅加热水按②键流程烧水加西米熬制，用直饮水和糖浆配制糖水，熬制完成后取出沥水后立即用冷水冲洗降温，倒入糖水中备用。', font_size=8)

# =============================================================================
# TABLE 5: 咸奶酪奶盖  (row=1, col=1)
# =============================================================================
wc = get_wrapper_cell(1, 1)
wc.text = ''
t5 = wc.add_table(3, 5)
t5.style = 'Table Grid'

fill_row(t5, 0, ['咸奶酪奶盖', '奶油奶酪', '纯牛奶', '淡奶油', '白糖'],
         bg=C_CHEESE, bold=True)
fill_row(t5, 1, ['小份', '80g', '60g', '250g', '35g'], font_size=9)
fill_row(t5, 2, ['大份', '160g', '120g', '500g', '70g'], font_size=9)

add_para_to_cell(wc, '打蛋器铁锅中加奶油奶酪、冰纯牛奶，最低速打约25秒搅匀后，依次加入淡奶油、炼乳搅拌均匀放入打蛋器快速打发。打发至状态层层叠起，缓缓回落3-5秒', font_size=8)

# =============================================================================
# TABLE 6: 血糯米  (row=1, col=2)
# =============================================================================
wc = get_wrapper_cell(1, 2)
wc.text = ''
t6 = wc.add_table(3, 6)
t6.style = 'Table Grid'

fill_row(t6, 0, ['血糯米', '热水', '血糯米', '糯米', '白砂糖', '煮时间'],
         bg=C_RICE, bold=True)
fill_row(t6, 1, ['配比一', '250+500ml', '80g', '60g', '50g', '30分钟'], font_size=9)
fill_row(t6, 2, ['配比二', '500ml+1L', '170g', '130g', '100g', ''], font_size=9)
t6.cell(1, 5).merge(t6.cell(2, 5))

add_para_to_cell(wc, '称取并混合糯米后清洗搓洗2次，清洗干净。称取250ml/500ml热水加入珍珠锅里，按一下【③】号键亮灯再点击【开始】。无需其他操作。', font_size=8)
add_para_to_cell(wc, '煮制时间到后，将称好的白砂糖倒入煮好血糯米锅中搅拌白砂糖完全融化至粘稠度后按保温键保温备用。', font_size=8)

# =============================================================================
# TABLE 7: 黑糖珍珠  (row=2, col=0)
# =============================================================================
wc = get_wrapper_cell(2, 0)
wc.text = ''
t7 = wc.add_table(5, 7)
t7.style = 'Table Grid'

fill_row(t7, 0, ['黑糖珍珠', '热水', '珍珠', '黑糖粉', '煮珍珠', '焖珍珠', '炒珍珠'],
         bg=C_PEARL, bold=True)
fill_row(t7, 1, ['配比一', '2000ml', '250g', '110g', '30分钟', '', ''], font_size=9)
fill_row(t7, 2, ['配比二', '2500ml', '450g', '200g', '30分钟', '30分钟', '5分钟'], font_size=9)
fill_row(t7, 3, ['配比三', '4000ml', '900g', '400g', '30分钟', '', ''], font_size=9)
fill_row(t7, 4, ['配比四', '6000ml', '1350g', '600g', '30分钟', '', ''], font_size=9)

# Merge 焖珍珠 and 炒珍珠 for rows 1,3,4 (配比一,三,四)
for r in [1, 3, 4]:
    t7.cell(r, 5).merge(t7.cell(r, 6))
    set_cell_text(t7.cell(r, 5), '30分钟', font_size=9)

add_para_to_cell(wc, '1. 将装有热水的内锅放入珍珠锅里，按一下【①】号键亮灯再点击【开始】按键后，【开始】按键会亮红灯，代表机器已经开始运作。', font_size=7.5)
add_para_to_cell(wc, '2. 水烧开沸腾鸣笛，看到【加珍珠】按键红灯发亮时，先把需要加的珍珠量称取后倒入滤网中，在水槽轻轻抖动滤掉粉末。打开锅盖加入对应的珍珠量，用黑色珍珠勺搅拌30下，必须确认珍珠已全部搅开，避免粘黏结块', font_size=7.5)
add_para_to_cell(wc, '3. 加完珍珠后，→【煮珍珠】隔5分钟搅拌一次，直到【焖珍珠】无需其他操作，按键开沸腾鸣笛，打开锅盖，搅拌均匀把锅里的水滤掉加入对应量的黑糖粉，搅拌黑糖粉完全融化后，手动长按开始键3秒闪亮，按→【进度调整键】至【煮水键】→按【开始键】边煮边搅拌5分钟黑糖粉完全融化至粘稠度。', font_size=7.5)
add_para_to_cell(wc, '再次长按【开始键】3秒闪亮按【进度调整键】至【珍珠球】设置时间6小时保温，隔半小时搅拌一次。', font_size=7.5)

# =============================================================================
# TABLE 8: 开心果奶盖  (row=2, col=1)
# =============================================================================
wc = get_wrapper_cell(2, 1)
wc.text = ''
t8 = wc.add_table(3, 6)
t8.style = 'Table Grid'

fill_row(t8, 0, ['开心果奶盖', '奶油奶酪', '纯牛奶', '开心果酱', 'NATA', '白糖'],
         bg=C_PISTACHIO, bold=True)
fill_row(t8, 1, ['小份', '80g', '60g', '30g', '250g', '35g'], font_size=9)
fill_row(t8, 2, ['大份', '160g', '120g', '60g', '500g', '70g'], font_size=9)

add_para_to_cell(wc, '① 将切好的芝士和开心果酱放入打蛋机锅，用1-2档底速搅拌1分钟后，用刮刀刮一下周边和底部，用3-4档中速搅拌1分钟后转高速搅拌1-2分钟，打至芝士蓬松。', font_size=7.5)
add_para_to_cell(wc, '② 将纯牛奶和糖混合搅拌均至2档，缓慢加入纯牛奶，至搅拌均匀后，倒出至量杯中，备用。', font_size=7.5)
add_para_to_cell(wc, '③ 将淡奶油倒入打蛋机，用1-2档底速搅拌1分钟后，用3-4档中速搅拌1分钟后转高速搅拌30秒-1分钟。', font_size=7.5)
add_para_to_cell(wc, '④ 打蛋机调至2档，将芝士液缓慢倒入奶油中，搅拌均匀即可。', font_size=7.5)
add_para_to_cell(wc, '⑤ 将打好的芝士奶盖，倒入量杯中，轻震动几下，密封冷藏保存。', font_size=7.5)

# =============================================================================
# TABLE 9: 冰水  (row=2, col=2)  — small table, then TABLE 10 below it
# =============================================================================
wc = get_wrapper_cell(2, 2)
wc.text = ''
t9 = wc.add_table(3, 3)
t9.style = 'Table Grid'

fill_row(t9, 0, ['冰水', '冰块', '饮用水'], bg=C_ICE, bold=True)
fill_row(t9, 1, ['早上进店', '3L', '3L'], font_size=9)
fill_row(t9, 2, ['中途补水', '2L', '至4L'], font_size=9)

# =============================================================================
# TABLE 10: 可可酱  (row=3, col=0) — span all 3 cols by merging wrapper cells
# =============================================================================
# Merge wrapper row 3 cells 0,1,2
wrapper.cell(3, 0).merge(wrapper.cell(3, 2))
wc = get_wrapper_cell(3, 0)
wc.text = ''

t10 = wc.add_table(4, 6)
t10.style = 'Table Grid'

fill_row(t10, 0, ['可可酱', '高乐高', '可可粉', '可可酱', '热水', '淡奶油'],
         bg=C_COCOA, bold=True)
fill_row(t10, 1, ['配比1', '90g', '20g', '10g', '100g', '50g'], font_size=9)
fill_row(t10, 2, ['配比2', '180g', '40g', '20g', '200g', '100g'], font_size=9)
fill_row(t10, 3, ['配比3', '450g', '100g', '50g', '500g', '250g'], font_size=9)

add_para_to_cell(wc, '取容器加入高乐高、可可粉、可可酱+热水→搅拌完全融化后+淡奶油。搅拌拉丝光滑即可。', font_size=8)

# ── save ──────────────────────────────────────────────────────────────────────
output_path = '/home/user/doco/recipe_tables.docx'
doc.save(output_path)
print(f'Saved: {output_path}')
