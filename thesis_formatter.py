#!/usr/bin/env python3
"""
毕业论文一键排版工具 (Thesis Formatter)

按照高校毕业论文规范对 .docx 文件进行自动排版，支持：
  1. 正文格式化（字体、字号、行距、缩进、图表标题、页面设置）
  2. 生成目录页（三级标题、点线前导符、页码估算）
  3. 添加参考文献（GB/T 7714-2015）及交叉引用
  4. 修复目录悬挂缩进

使用方法：
  python thesis_formatter.py --input 论文.docx
  python thesis_formatter.py --input 论文.docx --output 排版后.docx
  python thesis_formatter.py --input 论文.docx --only format
  python thesis_formatter.py --input 论文.docx --refs references.json

GitHub: https://github.com/Lang-Li-1/thesis-formatter
"""

import re
import json
import os
import sys
import shutil
import zipfile
import argparse
from docx import Document
from docx.shared import Pt, Cm, Emu, Twips
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn, nsdecls
from docx.oxml import parse_xml
from lxml import etree


# ================================================================
#  通用常量
# ================================================================

FONT_SIZE = {
    '三号': Pt(16),
    '小三号': Pt(15),
    '四号': Pt(14),
    '小四号': Pt(12),
    '五号': Pt(10.5),
    '小五号': Pt(9),
}

CONTENT_WIDTH_EMU = Cm(14.66)  # A4 内容区域宽度: 21cm - 3.17cm*2

RIGHT_TAB_POS_TWIPS = int(16 * 567)  # 目录右侧制表位 ≈16cm


# ================================================================
#  通用工具函数
# ================================================================

def set_font_east_asia(run, font_name):
    """设置 run 的中文（东亚）字体"""
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn('w:rFonts'))
    if rFonts is None:
        rFonts = parse_xml(f'<w:rFonts {nsdecls("w")} />')
        rPr.insert(0, rFonts)
    rFonts.set(qn('w:eastAsia'), font_name)


def set_run_font(run, cn_font='宋体', en_font='Times New Roman', size=None, bold=False):
    """统一设置 run 的中英文字体、字号、加粗"""
    run.font.name = en_font
    set_font_east_asia(run, cn_font)
    if size is not None:
        run.font.size = size
    run.font.bold = bold


def set_paragraph_format(para, alignment=None, line_spacing=None,
                         space_before=None, space_after=None,
                         first_line_indent=None, page_break_before=False):
    """设置段落格式"""
    pf = para.paragraph_format
    if alignment is not None:
        pf.alignment = alignment
    if line_spacing is not None:
        pf.line_spacing = line_spacing
    if space_before is not None:
        pf.space_before = space_before
    if space_after is not None:
        pf.space_after = space_after
    if first_line_indent is not None:
        pf.first_line_indent = first_line_indent
    pf.page_break_before = page_break_before


def format_all_runs(para, cn_font='宋体', en_font='Times New Roman', size=None, bold=False):
    """对段落中的所有 run 统一设置字体"""
    for run in para.runs:
        set_run_font(run, cn_font, en_font, size, bold)


def set_line_spacing_exact(para, spacing_value):
    """设置行距倍数"""
    pPr = para._element.get_or_add_pPr()
    spacing = pPr.find(qn('w:spacing'))
    if spacing is None:
        spacing = parse_xml(f'<w:spacing {nsdecls("w")} />')
        pPr.append(spacing)
    line_val = int(240 * spacing_value)
    spacing.set(qn('w:line'), str(line_val))
    spacing.set(qn('w:lineRule'), 'auto')


def clear_outline_level(para):
    """清除段落的大纲级别"""
    pPr = para._element.get_or_add_pPr()
    outline_lvl = pPr.find(qn('w:outlineLvl'))
    if outline_lvl is not None:
        pPr.remove(outline_lvl)


def add_page_break_before(para):
    """在段落前添加分页符"""
    pPr = para._element.get_or_add_pPr()
    page_break = parse_xml(f'<w:pageBreakBefore {nsdecls("w")} w:val="true"/>')
    pPr.append(page_break)


def identify_paragraph_type(text):
    """识别段落类型"""
    stripped = text.strip()
    if not stripped:
        return 'empty'
    if stripped == '摘要':
        return 'abstract_title_cn'
    if stripped == 'Abstract':
        return 'abstract_title_en'
    if stripped.startswith('关键词'):
        return 'keywords_cn'
    if stripped.lower().startswith('key words') or stripped.lower().startswith('keywords'):
        return 'keywords_en'
    if re.match(r'^表\s*\d', stripped):
        return 'table_caption'
    if re.match(r'^图\s*\d', stripped):
        return 'figure_caption'
    if stripped == '参考文献':
        return 'ref_heading'
    if stripped == '致谢' or stripped == '致  谢':
        return 'ack_heading'
    # 一级标题: "1 绪论"
    if re.match(r'^\d{1}\s+\S', stripped) and not re.match(r'^\d+\.\d', stripped):
        return 'chapter'
    # 二级标题: "1.1 ..."
    if re.match(r'^\d+\.\d+\s+\S', stripped) and not re.match(r'^\d+\.\d+\.\d', stripped):
        return 'section'
    # 三级标题: "1.1.1 ..."
    if re.match(r'^\d+\.\d+\.\d+\s+\S', stripped):
        return 'subsection'
    # 款级: "(1)..." 或 "（1）..."
    if re.match(r'^[（\(]\d+[）\)]', stripped):
        return 'item'
    return 'body'


# ================================================================
#  模块一：正文格式化
# ================================================================

def get_paragraph_images(para):
    """获取段落中所有的图片"""
    images = []
    for drawing in para._element.findall('.//' + qn('wp:inline')):
        images.append(('inline', drawing))
    for drawing in para._element.findall('.//' + qn('wp:anchor')):
        images.append(('anchor', drawing))
    return images


def resize_image_to_width(drawing_element, target_width_emu):
    """将图片缩放到指定宽度，保持宽高比"""
    extent = drawing_element.find(qn('wp:extent'))
    if extent is None:
        return
    cx = int(extent.get('cx', 0))
    cy = int(extent.get('cy', 0))
    if cx <= 0:
        return
    scale = target_width_emu / cx
    new_cx = int(target_width_emu)
    new_cy = int(cy * scale)
    extent.set('cx', str(new_cx))
    extent.set('cy', str(new_cy))
    for ext in drawing_element.findall('.//' + qn('a:ext')):
        ecx = int(ext.get('cx', 0))
        ecy = int(ext.get('cy', 0))
        if ecx > 0:
            ext.set('cx', str(new_cx))
            ext.set('cy', str(int(ecy * (target_width_emu / ecx))))


def insert_paragraph_after(para, text):
    """在指定段落后插入新段落"""
    new_p = parse_xml(f'<w:p {nsdecls("w")}/>')
    para._element.addnext(new_p)
    from docx.text.paragraph import Paragraph
    new_para = Paragraph(new_p, para._element.getparent())
    if text:
        new_para.add_run(text)
    return new_para


def determine_figure_chapter(para_index, paragraphs):
    """根据图片位置向前查找所属章号"""
    for j in range(para_index - 1, -1, -1):
        text = paragraphs[j].text.strip()
        m = re.match(r'^(\d{1})\s+', text)
        if m:
            return m.group(1)
        m2 = re.match(r'^(\d+)\.\d', text)
        if m2:
            return m2.group(1)
    return '1'


def guess_caption_name(img_para_idx, paragraphs):
    """根据图片周围的上下文猜测图的标题名"""
    for j in range(img_para_idx - 1, max(img_para_idx - 10, -1), -1):
        text = paragraphs[j].text.strip()
        m = re.match(r'^\d+\.\d+\.\d+\s+(.+)', text)
        if m:
            return f'{m.group(1)}图'
        m = re.match(r'^\d+\.\d+\s+(.+)', text)
        if m:
            return f'{m.group(1)}图'
    return '系统功能图'


def format_table(table, doc):
    """格式化表格：三线表样式"""
    for i, row in enumerate(table.rows):
        for cell in row.cells:
            for para in cell.paragraphs:
                if i == 0:
                    format_all_runs(para, cn_font='黑体', en_font='Times New Roman',
                                    size=FONT_SIZE['五号'], bold=True)
                else:
                    format_all_runs(para, cn_font='宋体', en_font='Times New Roman',
                                    size=FONT_SIZE['五号'], bold=False)
                para.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
                set_line_spacing_exact(para, 1.25)


def format_document(doc):
    """模块一：正文格式化"""
    print("\n" + "=" * 60)
    print("  模块一：正文格式化")
    print("=" * 60)

    # 1. 页面设置
    for section in doc.sections:
        section.top_margin = Cm(2.54)
        section.bottom_margin = Cm(2.54)
        section.left_margin = Cm(3.17)
        section.right_margin = Cm(3.17)
    print("  [OK] 页面设置 (A4, 上下2.54cm, 左右3.17cm)")

    # 2. 图标题处理
    paragraphs = list(doc.paragraphs)
    image_paras = []

    for i, para in enumerate(paragraphs):
        images = get_paragraph_images(para)
        if images:
            has_caption = False
            for j in range(i + 1, min(i + 3, len(paragraphs))):
                next_text = paragraphs[j].text.strip()
                if re.match(r'^图\s*\d', next_text):
                    has_caption = True
                    break
                if next_text and not re.match(r'^图', next_text):
                    break
            image_paras.append((i, has_caption, images))

    all_figures = []
    for idx, has_caption, images in image_paras:
        chapter = determine_figure_chapter(idx, paragraphs)
        if has_caption:
            for j in range(idx + 1, min(idx + 3, len(paragraphs))):
                next_text = paragraphs[j].text.strip()
                if re.match(r'^图\s*\d', next_text):
                    m = re.match(r'^图\s*\d+[-\.]\d+\s*(.*)', next_text)
                    caption_name = m.group(1) if m else next_text
                    all_figures.append((idx, 'existing', chapter, caption_name, j))
                    break
        else:
            caption_name = guess_caption_name(idx, paragraphs)
            all_figures.append((idx, 'missing', chapter, caption_name, None))

    chapter_counter = {}
    captions_to_add = []
    captions_to_update = []

    for fig_info in all_figures:
        idx, fig_type, chapter, caption_name, caption_para_idx = fig_info
        if chapter not in chapter_counter:
            chapter_counter[chapter] = 0
        chapter_counter[chapter] += 1
        fig_num = chapter_counter[chapter]
        new_caption = f'图 {chapter}-{fig_num} {caption_name}'
        if fig_type == 'missing':
            captions_to_add.append((idx, new_caption))
        else:
            captions_to_update.append((caption_para_idx, new_caption))

    for caption_para_idx, new_caption in captions_to_update:
        para = paragraphs[caption_para_idx]
        for run in para.runs:
            run.text = ''
        if para.runs:
            para.runs[0].text = new_caption
        else:
            para.add_run(new_caption)

    for img_para_idx, caption_text in reversed(captions_to_add):
        insert_paragraph_after(paragraphs[img_para_idx], caption_text)

    paragraphs = list(doc.paragraphs)
    print(f"  [OK] 图标题处理 (更新 {len(captions_to_update)} 个, 新增 {len(captions_to_add)} 个)")

    # 3. 图片尺寸
    target_width = int(CONTENT_WIDTH_EMU)
    img_count = 0
    for para in paragraphs:
        images = get_paragraph_images(para)
        for img_type, drawing in images:
            resize_image_to_width(drawing, target_width)
            img_count += 1
        if images:
            para.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
            para.paragraph_format.first_line_indent = Pt(0)
    print(f"  [OK] 图片尺寸调整 ({img_count} 张)")

    # 4. 段落格式化
    context = 'abstract_cn'
    for i, para in enumerate(paragraphs):
        text = para.text
        ptype = identify_paragraph_type(text)

        if ptype == 'abstract_title_cn':
            context = 'abstract_cn'
        elif ptype == 'abstract_title_en':
            context = 'abstract_en'
        elif ptype == 'chapter':
            context = 'body'

        if ptype == 'abstract_title_cn':
            format_all_runs(para, cn_font='黑体', en_font='Times New Roman',
                            size=FONT_SIZE['三号'], bold=True)
            set_paragraph_format(para, alignment=WD_ALIGN_PARAGRAPH.CENTER,
                                 space_before=Pt(0), space_after=Pt(0),
                                 first_line_indent=Pt(0))
            set_line_spacing_exact(para, 1.5)

        elif ptype == 'abstract_title_en':
            format_all_runs(para, cn_font='黑体', en_font='Times New Roman',
                            size=FONT_SIZE['三号'], bold=True)
            set_paragraph_format(para, alignment=WD_ALIGN_PARAGRAPH.CENTER,
                                 space_before=Pt(0), space_after=Pt(0),
                                 first_line_indent=Pt(0))
            set_line_spacing_exact(para, 1.5)
            add_page_break_before(para)

        elif ptype == 'keywords_cn':
            _format_keywords(para, text, cn_sep='：', fallback_sep=':',
                             label_sep='：')

        elif ptype == 'keywords_en':
            _format_keywords(para, text, cn_sep=':', fallback_sep='：',
                             label_sep=': ')

        elif ptype == 'chapter':
            format_all_runs(para, cn_font='黑体', en_font='Times New Roman',
                            size=FONT_SIZE['三号'], bold=True)
            set_paragraph_format(para, alignment=WD_ALIGN_PARAGRAPH.CENTER,
                                 space_before=Pt(24), space_after=Pt(18),
                                 first_line_indent=Pt(0))
            set_line_spacing_exact(para, 1.5)
            add_page_break_before(para)

        elif ptype == 'section':
            format_all_runs(para, cn_font='黑体', en_font='Times New Roman',
                            size=FONT_SIZE['小四号'], bold=True)
            set_paragraph_format(para, alignment=WD_ALIGN_PARAGRAPH.LEFT,
                                 space_before=Pt(6), space_after=Pt(6),
                                 first_line_indent=Pt(0))
            set_line_spacing_exact(para, 1.5)

        elif ptype == 'subsection':
            format_all_runs(para, cn_font='黑体', en_font='Times New Roman',
                            size=FONT_SIZE['小四号'], bold=False)
            set_paragraph_format(para, alignment=WD_ALIGN_PARAGRAPH.LEFT,
                                 space_before=Pt(6), space_after=Pt(6),
                                 first_line_indent=Pt(0))
            set_line_spacing_exact(para, 1.5)

        elif ptype == 'table_caption':
            para.style = doc.styles['Normal']
            clear_outline_level(para)
            format_all_runs(para, cn_font='黑体', en_font='Times New Roman',
                            size=FONT_SIZE['五号'], bold=True)
            set_paragraph_format(para, alignment=WD_ALIGN_PARAGRAPH.CENTER,
                                 space_before=Pt(6), space_after=Pt(3),
                                 first_line_indent=Pt(0))
            set_line_spacing_exact(para, 1.25)

        elif ptype == 'figure_caption':
            para.style = doc.styles['Normal']
            clear_outline_level(para)
            format_all_runs(para, cn_font='宋体', en_font='Times New Roman',
                            size=FONT_SIZE['五号'], bold=False)
            set_paragraph_format(para, alignment=WD_ALIGN_PARAGRAPH.CENTER,
                                 space_before=Pt(3), space_after=Pt(6),
                                 first_line_indent=Pt(0))
            set_line_spacing_exact(para, 1.25)

        elif ptype in ('body', 'item'):
            if context in ('abstract_cn', 'abstract_en'):
                format_all_runs(para, cn_font='宋体', en_font='Times New Roman',
                                size=FONT_SIZE['小四号'], bold=False)
                set_paragraph_format(para, alignment=WD_ALIGN_PARAGRAPH.JUSTIFY,
                                     first_line_indent=Pt(24))
                set_line_spacing_exact(para, 1.5)
            else:
                format_all_runs(para, cn_font='宋体', en_font='Times New Roman',
                                size=FONT_SIZE['小四号'], bold=False)
                set_paragraph_format(para, alignment=WD_ALIGN_PARAGRAPH.JUSTIFY,
                                     first_line_indent=Pt(24),
                                     space_before=Pt(0), space_after=Pt(0))
                set_line_spacing_exact(para, 1.5)

        elif ptype == 'empty':
            images = get_paragraph_images(para)
            if not images:
                format_all_runs(para, cn_font='宋体', en_font='Times New Roman',
                                size=FONT_SIZE['小四号'], bold=False)
                set_line_spacing_exact(para, 1.5)

    print("  [OK] 段落格式化完成")

    # 5. 表格格式化
    for table in doc.tables:
        format_table(table, doc)
        tbl = table._tbl
        tblPr = tbl.find(qn('w:tblPr'))
        if tblPr is None:
            tblPr = parse_xml(f'<w:tblPr {nsdecls("w")} />')
            tbl.insert(0, tblPr)
        borders_xml = f'''
        <w:tblBorders {nsdecls("w")}>
            <w:top w:val="single" w:sz="12" w:space="0" w:color="000000"/>
            <w:left w:val="none" w:sz="0" w:space="0" w:color="000000"/>
            <w:bottom w:val="single" w:sz="12" w:space="0" w:color="000000"/>
            <w:right w:val="none" w:sz="0" w:space="0" w:color="000000"/>
            <w:insideH w:val="single" w:sz="4" w:space="0" w:color="000000"/>
            <w:insideV w:val="none" w:sz="0" w:space="0" w:color="000000"/>
        </w:tblBorders>
        '''
        existing_borders = tblPr.find(qn('w:tblBorders'))
        if existing_borders is not None:
            tblPr.remove(existing_borders)
        tblPr.append(parse_xml(borders_xml))
    print(f"  [OK] 表格格式化 ({len(doc.tables)} 个三线表)")


def _format_keywords(para, text, cn_sep, fallback_sep, label_sep):
    """格式化关键词段落（中文/英文通用）"""
    keyword_text = text.strip()
    if cn_sep in keyword_text:
        label, content = keyword_text.split(cn_sep, 1)
    elif fallback_sep in keyword_text:
        label, content = keyword_text.split(fallback_sep, 1)
    else:
        label, content = keyword_text, ''

    for run in para.runs:
        run.text = ''
    if para.runs:
        para.runs[0].text = label + label_sep
        set_run_font(para.runs[0], cn_font='黑体', en_font='Times New Roman',
                     size=FONT_SIZE['四号'], bold=True)
        if content:
            new_run = para.add_run(content.strip())
            set_run_font(new_run, cn_font='宋体', en_font='Times New Roman',
                         size=FONT_SIZE['小四号'], bold=False)
    else:
        run1 = para.add_run(label + label_sep)
        set_run_font(run1, cn_font='黑体', en_font='Times New Roman',
                     size=FONT_SIZE['四号'], bold=True)
        if content:
            run2 = para.add_run(content.strip())
            set_run_font(run2, cn_font='宋体', en_font='Times New Roman',
                         size=FONT_SIZE['小四号'], bold=False)

    set_paragraph_format(para, alignment=WD_ALIGN_PARAGRAPH.LEFT,
                         space_before=Pt(12), space_after=Pt(0),
                         first_line_indent=Pt(0))
    set_line_spacing_exact(para, 1.5)


# ================================================================
#  模块二：生成目录
# ================================================================

def collect_headings(doc):
    """自动收集所有标题段落"""
    headings = []
    heading_pattern = re.compile(r'^(\d+(?:\.\d+){0,2})\s+(.+)$')

    for i, p in enumerate(doc.paragraphs):
        text = p.text.strip()
        if not text:
            continue
        m = heading_pattern.match(text)
        if m:
            num_part = m.group(1)
            dots = num_part.count('.')
            level = min(dots + 1, 3)
            headings.append((level, text, i))

    # 特殊标题
    for i, p in enumerate(doc.paragraphs):
        text = p.text.strip()
        if text in ('参考文献', '致谢', '致  谢'):
            headings.append((1, text, i))

    return headings


def find_toc_insert_position(doc):
    """自动检测目录插入位置：在第一个一级标题之前"""
    for i, p in enumerate(doc.paragraphs):
        text = p.text.strip()
        if re.match(r'^\d{1}\s+\S', text) and not re.match(r'^\d+\.\d', text):
            return i
    # 如果没有找到章标题，在摘要之后
    for i, p in enumerate(doc.paragraphs):
        if p.text.strip() == '摘要':
            return i
    return 0


def estimate_page_numbers(headings, total_paragraphs):
    """根据段落位置粗略估算页码（按比例估算）"""
    # 假设平均每页约 30 个段落（含空段落）
    PARAS_PER_PAGE = 30
    page_map = {}
    for level, text, para_idx in headings:
        # 一级标题会分页，所以计算时考虑章节分页
        estimated_page = max(1, para_idx // PARAS_PER_PAGE + 1)
        page_map[para_idx] = estimated_page
    return page_map


def create_toc_paragraph(body, ref_para, level, text, page_num):
    """创建一个目录条目段落"""
    new_p = parse_xml(f'<w:p {nsdecls("w")}></w:p>')
    pPr = etree.SubElement(new_p, qn('w:pPr'))

    tabs = etree.SubElement(pPr, qn('w:tabs'))
    tab = etree.SubElement(tabs, qn('w:tab'))
    tab.set(qn('w:val'), 'right')
    tab.set(qn('w:leader'), 'dot')
    tab.set(qn('w:pos'), str(RIGHT_TAB_POS_TWIPS))

    spacing = etree.SubElement(pPr, qn('w:spacing'))
    spacing.set(qn('w:line'), '360')
    spacing.set(qn('w:lineRule'), 'auto')

    if level >= 2:
        ind = etree.SubElement(pPr, qn('w:ind'))
        indent_twips = (level - 1) * 480
        ind.set(qn('w:left'), str(indent_twips))

    font_east_asia = '黑体' if level == 1 else '宋体'
    is_bold = level == 1

    run1 = etree.SubElement(new_p, qn('w:r'))
    rPr1 = etree.SubElement(run1, qn('w:rPr'))
    rFonts1 = etree.SubElement(rPr1, qn('w:rFonts'))
    rFonts1.set(qn('w:ascii'), 'Times New Roman')
    rFonts1.set(qn('w:hAnsi'), 'Times New Roman')
    rFonts1.set(qn('w:eastAsia'), font_east_asia)
    sz1 = etree.SubElement(rPr1, qn('w:sz'))
    sz1.set(qn('w:val'), '24')
    szCs1 = etree.SubElement(rPr1, qn('w:szCs'))
    szCs1.set(qn('w:val'), '24')
    if is_bold:
        etree.SubElement(rPr1, qn('w:b'))

    t1 = etree.SubElement(run1, qn('w:t'))
    t1.set(qn('xml:space'), 'preserve')
    t1.text = text

    run_tab = etree.SubElement(new_p, qn('w:r'))
    etree.SubElement(run_tab, qn('w:tab'))

    run2 = etree.SubElement(new_p, qn('w:r'))
    rPr2 = etree.SubElement(run2, qn('w:rPr'))
    rFonts2 = etree.SubElement(rPr2, qn('w:rFonts'))
    rFonts2.set(qn('w:ascii'), 'Times New Roman')
    rFonts2.set(qn('w:hAnsi'), 'Times New Roman')
    rFonts2.set(qn('w:eastAsia'), '宋体')
    sz2 = etree.SubElement(rPr2, qn('w:sz'))
    sz2.set(qn('w:val'), '24')
    szCs2 = etree.SubElement(rPr2, qn('w:szCs'))
    szCs2.set(qn('w:val'), '24')
    t2 = etree.SubElement(run2, qn('w:t'))
    t2.text = str(page_num)

    ref_para.addprevious(new_p)
    return new_p


def create_toc_title(body, ref_para):
    """创建 '目录' 标题段落"""
    new_p = parse_xml(f'<w:p {nsdecls("w")}></w:p>')
    pPr = etree.SubElement(new_p, qn('w:pPr'))
    jc = etree.SubElement(pPr, qn('w:jc'))
    jc.set(qn('w:val'), 'center')
    spacing = etree.SubElement(pPr, qn('w:spacing'))
    spacing.set(qn('w:after'), '200')

    run = etree.SubElement(new_p, qn('w:r'))
    rPr = etree.SubElement(run, qn('w:rPr'))
    rFonts = etree.SubElement(rPr, qn('w:rFonts'))
    rFonts.set(qn('w:ascii'), '黑体')
    rFonts.set(qn('w:hAnsi'), '黑体')
    rFonts.set(qn('w:eastAsia'), '黑体')
    sz = etree.SubElement(rPr, qn('w:sz'))
    sz.set(qn('w:val'), '32')
    szCs = etree.SubElement(rPr, qn('w:szCs'))
    szCs.set(qn('w:val'), '32')
    etree.SubElement(rPr, qn('w:b'))
    t = etree.SubElement(run, qn('w:t'))
    t.text = '目  录'

    ref_para.addprevious(new_p)
    return new_p


def generate_toc(doc):
    """模块二：生成目录页"""
    print("\n" + "=" * 60)
    print("  模块二：生成目录页")
    print("=" * 60)

    body = doc.element.body
    headings = collect_headings(doc)
    print(f"  找到 {len(headings)} 个标题")

    total_paras = len(doc.paragraphs)
    page_map = estimate_page_numbers(headings, total_paras)

    # 自动检测插入位置
    insert_idx = find_toc_insert_position(doc)
    insert_before_para = doc.paragraphs[insert_idx]._element
    print(f"  目录将插入到段落 {insert_idx} 之前")

    create_toc_title(body, insert_before_para)

    for level, text, para_idx in headings:
        page = page_map.get(para_idx, 1)
        create_toc_paragraph(body, insert_before_para, level, text, page)

    # 目录后分页
    new_p = parse_xml(f'<w:p {nsdecls("w")}><w:r><w:br w:type="page"/></w:r></w:p>')
    insert_before_para.addprevious(new_p)

    print("  [OK] 目录页生成完成")
    print("  [!] 页码为估算值，请在 Word 中更新域以获得准确页码")


# ================================================================
#  模块三：添加参考文献
# ================================================================

_bookmark_id_counter = 100


def get_next_bookmark_id():
    global _bookmark_id_counter
    _bookmark_id_counter += 1
    return str(_bookmark_id_counter)


def add_bookmark_around_run(run, bookmark_name):
    bm_id = get_next_bookmark_id()
    bm_start = parse_xml(
        f'<w:bookmarkStart {nsdecls("w")} w:id="{bm_id}" w:name="{bookmark_name}"/>'
    )
    bm_end = parse_xml(
        f'<w:bookmarkEnd {nsdecls("w")} w:id="{bm_id}"/>'
    )
    run._element.addprevious(bm_start)
    run._element.addnext(bm_end)


def create_hyperlink(paragraph, bookmark_name, display_text):
    """创建指向书签的上标蓝色超链接"""
    hyperlink = etree.SubElement(paragraph._element, qn('w:hyperlink'))
    hyperlink.set(qn('w:anchor'), bookmark_name)
    hyperlink.set(qn('w:history'), '1')

    new_run = etree.SubElement(hyperlink, qn('w:r'))
    rPr = etree.SubElement(new_run, qn('w:rPr'))
    rFonts = etree.SubElement(rPr, qn('w:rFonts'))
    rFonts.set(qn('w:ascii'), 'Times New Roman')
    rFonts.set(qn('w:hAnsi'), 'Times New Roman')
    rFonts.set(qn('w:eastAsia'), '宋体')
    sz = etree.SubElement(rPr, qn('w:sz'))
    sz.set(qn('w:val'), '18')
    szCs = etree.SubElement(rPr, qn('w:szCs'))
    szCs.set(qn('w:val'), '18')
    vertAlign = etree.SubElement(rPr, qn('w:vertAlign'))
    vertAlign.set(qn('w:val'), 'superscript')
    color = etree.SubElement(rPr, qn('w:color'))
    color.set(qn('w:val'), '0000FF')
    u = etree.SubElement(rPr, qn('w:u'))
    u.set(qn('w:val'), 'single')
    t = etree.SubElement(new_run, qn('w:t'))
    t.set(qn('xml:space'), 'preserve')
    t.text = display_text


def add_superscript_text(paragraph, text):
    new_run = etree.SubElement(paragraph._element, qn('w:r'))
    rPr = etree.SubElement(new_run, qn('w:rPr'))
    rFonts = etree.SubElement(rPr, qn('w:rFonts'))
    rFonts.set(qn('w:ascii'), 'Times New Roman')
    rFonts.set(qn('w:hAnsi'), 'Times New Roman')
    rFonts.set(qn('w:eastAsia'), '宋体')
    sz = etree.SubElement(rPr, qn('w:sz'))
    sz.set(qn('w:val'), '18')
    szCs = etree.SubElement(rPr, qn('w:szCs'))
    szCs.set(qn('w:val'), '18')
    vertAlign = etree.SubElement(rPr, qn('w:vertAlign'))
    vertAlign.set(qn('w:val'), 'superscript')
    t = etree.SubElement(new_run, qn('w:t'))
    t.set(qn('xml:space'), 'preserve')
    t.text = text


def insert_single_citation(paragraph, ref_num):
    """在段落末尾插入 [n] 上标超链接"""
    add_superscript_text(paragraph, "[")
    create_hyperlink(paragraph, f"_Ref{ref_num}", str(ref_num))
    add_superscript_text(paragraph, "]")


def set_hanging_indent(paragraph, left_cm, hanging_cm):
    """设置悬挂缩进"""
    pPr = paragraph._element.get_or_add_pPr()
    ind = pPr.find(qn('w:ind'))
    if ind is None:
        ind = parse_xml(f'<w:ind {nsdecls("w")}/>')
        pPr.append(ind)
    ind.set(qn('w:left'), str(int(left_cm * 567)))
    ind.set(qn('w:hanging'), str(int(hanging_cm * 567)))


def load_references_config(refs_path):
    """从 JSON 文件加载参考文献配置

    JSON 格式:
    {
      "references": [
        "[1]  Author A. Title[J]. Journal, 2020, 1(1): 1-10.",
        "[2]  Author B. ..."
      ],
      "citations": [
        {"paragraph": 11, "ref": 13, "reason": "讨论XX"},
        ...
      ]
    }
    """
    with open(refs_path, 'r', encoding='utf-8') as f:
        config = json.load(f)
    references = config.get('references', [])
    citations = []
    for c in config.get('citations', []):
        citations.append((c['paragraph'], c['ref'], c.get('reason', '')))
    return references, citations


def add_references(doc, references, citations):
    """模块三：添加参考文献及交叉引用"""
    print("\n" + "=" * 60)
    print("  模块三：添加参考文献 (GB/T 7714-2015)")
    print("=" * 60)

    if not references:
        print("  [!] 未提供参考文献，跳过")
        return

    total_paras = len(doc.paragraphs)

    # 添加参考文献章节标题
    heading_para = doc.add_paragraph()
    heading_para.style = doc.styles['Heading 1']
    heading_run = heading_para.add_run("参考文献")
    heading_run.font.size = Pt(16)
    heading_run.font.bold = True
    heading_run.font.name = '黑体'
    heading_run._element.rPr.rFonts.set(qn('w:eastAsia'), '黑体')
    heading_para.alignment = WD_ALIGN_PARAGRAPH.CENTER

    for i, ref_text in enumerate(references, 1):
        para = doc.add_paragraph()
        para.paragraph_format.line_spacing = 1.5
        set_hanging_indent(para, 1.2, 1.2)

        bracket_end = ref_text.index(']') + 1
        label = ref_text[:bracket_end]
        body = ref_text[bracket_end:]

        label_run = para.add_run(label)
        label_run.font.size = FONT_SIZE['小四号']
        label_run.font.name = 'Times New Roman'
        label_run._element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')
        add_bookmark_around_run(label_run, f"_Ref{i}")

        body_run = para.add_run(body)
        body_run.font.size = FONT_SIZE['小四号']
        body_run.font.name = 'Times New Roman'
        body_run._element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')

    print(f"  [OK] 已添加 {len(references)} 条参考文献")

    # 插入交叉引用
    if citations:
        cited_refs = set()
        skipped = 0
        for para_idx, ref_num, reason in citations:
            if para_idx >= total_paras:
                skipped += 1
                continue
            para = doc.paragraphs[para_idx]
            if not para.text.strip():
                skipped += 1
                continue
            insert_single_citation(para, ref_num)
            cited_refs.add(ref_num)

        print(f"  [OK] 已插入 {len(cited_refs)} 处交叉引用")
        if skipped:
            print(f"  [!] 跳过 {skipped} 处无效引用位置")
        uncited = sorted(set(range(1, len(references) + 1)) - cited_refs)
        if uncited:
            print(f"  [!] 未自动引用: {uncited} (可在 Word 中手动添加)")
    else:
        print("  [!] 未提供引用位置配置，跳过交叉引用插入")


# ================================================================
#  模块四：修复目录悬挂缩进
# ================================================================

W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
W_PREFIX = '{' + W_NS + '}'
XML_NS = {'w': W_NS}


def detect_toc_style_ids(xml_bytes):
    """自动检测文档中 TOC 相关的 styleId"""
    root = etree.fromstring(xml_bytes)
    toc_styles = {}  # styleId -> level

    for style in root.findall('.//w:style', XML_NS):
        style_id = style.get(f'{W_PREFIX}styleId', '')
        name_elem = style.find('w:name', XML_NS)
        if name_elem is not None:
            name_val = name_elem.get(f'{W_PREFIX}val', '').lower()
            # 匹配 "toc 1", "toc 2", "toc 3" 等
            m = re.match(r'toc\s*(\d+)', name_val)
            if m:
                level = int(m.group(1))
                if level <= 3:
                    toc_styles[style_id] = level

    return toc_styles


def get_toc_indent_config(toc_styles):
    """根据检测到的 TOC 样式生成缩进配置"""
    config = {}
    for style_id, level in toc_styles.items():
        if level == 1:
            config[style_id] = {'left': '0', 'firstLine': '0'}
        elif level == 2:
            config[style_id] = {'left': '420', 'firstLine': '0'}
        elif level == 3:
            config[style_id] = {'left': '840', 'firstLine': '0'}
    return config


def fix_toc_xml(xml_bytes, toc_indent, target='styles'):
    """修复 XML 中 TOC 样式的缩进"""
    root = etree.fromstring(xml_bytes)
    changes = 0

    if target == 'styles':
        elements = root.findall('.//w:style', XML_NS)
        id_attr = f'{W_PREFIX}styleId'
    else:
        elements = root.findall('.//w:p', XML_NS)
        id_attr = None

    for elem in elements:
        if target == 'styles':
            style_id = elem.get(id_attr, '')
            if style_id not in toc_indent:
                continue
            indent_spec = toc_indent[style_id]
            pPr = elem.find('w:pPr', XML_NS)
        else:
            pPr = elem.find('w:pPr', XML_NS)
            if pPr is None:
                continue
            pStyle = pPr.find('w:pStyle', XML_NS)
            if pStyle is None:
                continue
            style_val = pStyle.get(f'{W_PREFIX}val', '')
            if style_val not in toc_indent:
                continue
            indent_spec = toc_indent[style_val]

        if pPr is None:
            pPr = etree.SubElement(elem, f'{W_PREFIX}pPr')

        ind = pPr.find('w:ind', XML_NS)
        if ind is None:
            ind = etree.SubElement(pPr, f'{W_PREFIX}ind')

        for attr in ['hanging', 'hangingChars', 'firstLineChars', 'firstLine',
                      'left', 'leftChars']:
            full_attr = f'{W_PREFIX}{attr}'
            if full_attr in ind.attrib:
                del ind.attrib[full_attr]

        ind.set(f'{W_PREFIX}left', indent_spec['left'])
        ind.set(f'{W_PREFIX}firstLine', indent_spec['firstLine'])
        changes += 1

    return etree.tostring(root, xml_declaration=True, encoding='UTF-8', standalone=True), changes


def fix_toc_indent(input_path, output_path):
    """模块四：修复目录悬挂缩进（直接操作 docx ZIP 包）"""
    print("\n" + "=" * 60)
    print("  模块四：修复目录悬挂缩进")
    print("=" * 60)

    temp_file = output_path + '.tmp'

    # 先读取 styles.xml 检测 TOC 样式 ID
    with zipfile.ZipFile(input_path, 'r') as zin:
        styles_xml = zin.read('word/styles.xml')

    toc_styles = detect_toc_style_ids(styles_xml)
    if not toc_styles:
        print("  [!] 未检测到 TOC 样式，跳过")
        return

    toc_indent = get_toc_indent_config(toc_styles)
    print(f"  检测到 {len(toc_styles)} 个 TOC 样式: {dict(toc_styles)}")

    with zipfile.ZipFile(input_path, 'r') as zin:
        with zipfile.ZipFile(temp_file, 'w', zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                data = zin.read(item.filename)

                if item.filename == 'word/styles.xml':
                    data, n = fix_toc_xml(data, toc_indent, target='styles')
                    print(f"  [OK] styles.xml: 修复 {n} 个 TOC 样式")

                elif item.filename == 'word/document.xml':
                    data, n = fix_toc_xml(data, toc_indent, target='document')
                    print(f"  [OK] document.xml: 修复 {n} 个 TOC 段落")

                zout.writestr(item, data)

    shutil.move(temp_file, output_path)
    print("  [OK] 目录缩进修复完成")


# ================================================================
#  主程序
# ================================================================

def main():
    parser = argparse.ArgumentParser(
        description='毕业论文一键排版工具 - Thesis Formatter',
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog='''
示例:
  %(prog)s -i 论文.docx                          # 全流程排版（不含参考文献）
  %(prog)s -i 论文.docx -r references.json       # 全流程排版 + 参考文献
  %(prog)s -i 论文.docx --only format             # 仅格式化正文
  %(prog)s -i 论文.docx --only toc                # 仅生成目录
  %(prog)s -i 论文.docx --only references -r refs.json  # 仅添加参考文献
  %(prog)s -i 论文.docx --only fix-toc            # 仅修复目录缩进
        '''
    )
    parser.add_argument('--input', '-i', required=True,
                        help='输入 docx 文件路径')
    parser.add_argument('--output', '-o', default=None,
                        help='输出 docx 文件路径（默认: 输入文件名_formatted.docx）')
    parser.add_argument('--refs', '-r', default=None,
                        help='参考文献配置 JSON 文件路径')
    parser.add_argument('--only', choices=['format', 'toc', 'references', 'fix-toc'],
                        help='仅运行指定模块')
    parser.add_argument('--no-backup', action='store_true',
                        help='不创建备份文件')
    args = parser.parse_args()

    input_path = os.path.abspath(args.input)

    if not os.path.exists(input_path):
        print(f"错误：文件不存在: {input_path}")
        sys.exit(1)

    if not input_path.lower().endswith('.docx'):
        print(f"错误：仅支持 .docx 文件")
        sys.exit(1)

    # 默认输出文件名
    if args.output:
        output_path = os.path.abspath(args.output)
    else:
        base, ext = os.path.splitext(input_path)
        output_path = f"{base}_formatted{ext}"

    # 创建备份
    if not args.no_backup:
        backup_path = input_path.replace('.docx', '_backup.docx')
        if not os.path.exists(backup_path):
            shutil.copy2(input_path, backup_path)
            print(f"备份已创建: {backup_path}")

    # 加载参考文献配置
    references = []
    citations = []
    if args.refs:
        refs_path = os.path.abspath(args.refs)
        if not os.path.exists(refs_path):
            print(f"错误：参考文献配置文件不存在: {refs_path}")
            sys.exit(1)
        references, citations = load_references_config(refs_path)
        print(f"已加载 {len(references)} 条参考文献, {len(citations)} 处引用")

    print(f"\n输入文件: {input_path}")
    print(f"输出文件: {output_path}")

    run_all = args.only is None

    if run_all or args.only == 'format':
        doc = Document(input_path)
        format_document(doc)
        doc.save(output_path)
        input_path = output_path

    if run_all or args.only == 'toc':
        doc = Document(input_path)
        generate_toc(doc)
        doc.save(output_path)
        input_path = output_path

    if run_all or args.only == 'references':
        if references:
            doc = Document(input_path)
            add_references(doc, references, citations)
            doc.save(output_path)
            input_path = output_path
        elif args.only == 'references':
            print("\n错误：使用 --only references 时需要通过 --refs 指定参考文献配置文件")
            sys.exit(1)

    if run_all or args.only == 'fix-toc':
        fix_toc_indent(input_path, output_path)

    print("\n" + "=" * 60)
    print("  全部完成!")
    print("=" * 60)
    print(f"  输出文件: {output_path}")
    print(f"\n提示:")
    print(f"  1. 请在 Word 中打开文件，按 Ctrl+A 全选后按 F9 更新域")
    print(f"  2. 检查目录页码是否正确")
    print(f"  3. 检查图表编号是否连续")


if __name__ == '__main__':
    main()
