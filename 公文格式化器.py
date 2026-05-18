"""
公文格式化器模块
按照国家标准公文格式规范生成DOCX文件
支持智能识别文本结构并自动组织公文格式
"""

import os
import re
from pathlib import Path
from docx import Document
from docx.shared import Pt, Cm, Emu
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn


# 公文字体文件夹路径
FONT_DIR = Path(__file__).parent / '公文字体'

# 字体映射（字体名称 -> 字体文件名）
FONT_MAPPING = {
    '方正小标宋_GBK': '方正小标宋_GBK_0.TTF',
    '仿宋_GB2312': '仿宋_GB2312_0.ttf',
    '楷体_GB2312': '楷体_GB2312.TTF',
    '黑体': '黑体.ttf',
    '仿宋': '仿宋.ttf',
}

# 标题级别枚举
TITLE_LEVEL_MAIN = 'main_title'       # 公文标题
TITLE_LEVEL_1 = 'level_1'             # 一级标题：一、二、三、
TITLE_LEVEL_2 = 'level_2'             # 二级标题：（一）（二）
TITLE_LEVEL_3 = 'level_3'             # 三级标题：1. 2. 3.
TITLE_LEVEL_4 = 'level_4'             # 四级标题：（1）（2）
TITLE_LEVEL_ATTACHMENT = 'attachment' # 附件标题
BODY_TEXT = 'body'                     # 正文


# 公文常见关键词
GONGWEN_KEYWORDS = [
    '通知', '报告', '请示', '批复', '决定', '命令', '公告', '通告',
    '通报', '议案', '会议纪要', '函', '意见', '规定', '办法',
    '方案', '计划', '总结', '讲话', '工作要点', '实施方案'
]


def split_long_paragraph(text: str) -> list[tuple[str, str]]:
    """
    智能拆分长段落，识别其中的子标题和内容
    返回 [(文本, 类型), ...] 列表
    """
    results = []

    # 收集所有可能的分割点，按位置排序
    split_points = []

    # 模式1: "1、" "2、" "3、" 数字标记
    for match in re.finditer(r'(?<![0-9])(\d+)[、]([一-鿿0-9])', text):
        pos = match.start()
        num = match.group(1)
        # 检查前面字符
        if pos > 0:
            prev_char = text[pos-1]
            if prev_char.isdigit() or prev_char in '.':
                continue
        # 检查后面是否是小数
        after_pos = pos + len(match.group(0))
        if after_pos < len(text):
            next_chars = text[after_pos:after_pos + 5]
            if re.match(r'^[.,]', next_chars):
                continue
        split_points.append((pos, 'num', num))

    # 模式2: "一是""二是""三是" 中文数字标记
    for match in re.finditer(r'(?<![一-鿿])([一二三四五六七八九十]+是)', text):
        pos = match.start()
        if pos > 0 and text[pos-1] == '第':
            continue
        split_points.append((pos, 'yishi', match.group(1)))

    # 按位置排序
    split_points.sort(key=lambda x: x[0])

    if not split_points:
        return [(text, BODY_TEXT)]

    # 添加引言部分
    first_pos = split_points[0][0]
    if first_pos > 0:
        intro = text[:first_pos].strip()
        if intro:
            results.append((intro, BODY_TEXT))

    # 处理每个分割点
    for i, (pos, marker_type, marker) in enumerate(split_points):
        # 获取该部分的内容
        if i + 1 < len(split_points):
            end_pos = split_points[i + 1][0]
        else:
            end_pos = len(text)

        content = text[pos:end_pos].strip()

        if marker_type == 'num':
            # 数字标记：作为二级标题
            title_match = re.match(r'\d+[、]([^：。]+[：]?)', content)
            if title_match:
                title = title_match.group(1).strip()
                full_title = f"{marker}、{title}"
                if len(full_title) <= 50:
                    results.append((full_title, TITLE_LEVEL_2))
                    remaining = content[len(title_match.group(0)):].strip()
                    if remaining:
                        results.append((remaining, BODY_TEXT))
                else:
                    results.append((full_title, BODY_TEXT))
            else:
                results.append((content, BODY_TEXT))

        elif marker_type == 'yishi':
            # "一是""二是"标记：作为一级标题
            title_match = re.match(r'([^，。]+[。]?)', content)
            if title_match:
                title = title_match.group(1).strip()
                if len(title) <= 50:
                    results.append((title, TITLE_LEVEL_1))
                    remaining = content[len(title):].strip()
                    if remaining:
                        results.append((remaining, BODY_TEXT))
                else:
                    results.append((title[:30], TITLE_LEVEL_1))
                    results.append((content[30:], BODY_TEXT))
            else:
                results.append((content, BODY_TEXT))

    return results


def smart_analyze_content(lines: list[str]) -> list[tuple[str, str]]:
    """
    智能分析文本内容，自动识别结构
    """
    if not lines:
        return []

    results = []
    main_title = None

    # 第一步：检查是否有明确的标题行
    for i, line in enumerate(lines):
        line = line.strip()
        if not line:
            continue

        # 检查是否是独立的标题行
        if len(line) <= 30 and not line.endswith(('。', '，', '；', '！', '？')):
            # 可能是标题
            if i == 0 or (i == 1 and len(lines[0].strip()) == 0):
                main_title = line
                results.append((line, TITLE_LEVEL_MAIN))
                continue

    # 第二步：处理剩余内容
    content_start = 1 if main_title and results else 0

    for i in range(content_start, len(lines)):
        line = lines[i].strip()
        if not line:
            continue

        # 检测明确的标题格式
        para_type = detect_explicit_title(line)

        if para_type != BODY_TEXT:
            results.append((line, para_type))
        else:
            # 如果是长段落，尝试智能拆分
            if len(line) > 100:
                split_results = split_long_paragraph(line)
                results.extend(split_results)
            else:
                results.append((line, BODY_TEXT))

    return results


def detect_explicit_title(text: str) -> str:
    """
    检测明确的标题格式
    """
    text = text.strip()

    if not text:
        return BODY_TEXT

    # 附件标题
    if text.startswith('附件：') or text.startswith('附件:') or text.startswith('附：'):
        return TITLE_LEVEL_ATTACHMENT

    # 一级标题：一、二、三、... 或 第一章/第一条
    if re.match(r'^[一二三四五六七八九十]+[、．.]', text) or re.match(r'^第[一二三四五六七八九十]+[部篇章节条]', text):
        return TITLE_LEVEL_1

    # 二级标题：（一）（二）...
    if re.match(r'^（[一二三四五六七八九十]+）', text) or re.match(r'^\([一二三四五六七八九十]+\)', text):
        return TITLE_LEVEL_2

    # 三级标题：1. 2. 3. ... 或 第1条
    if re.match(r'^\d+[、．.]', text) or re.match(r'^第\d+[条款项]', text):
        return TITLE_LEVEL_3

    # 四级标题：（1）（2）...
    if re.match(r'^（\d+）', text) or re.match(r'^\(\d+\)', text):
        return TITLE_LEVEL_4

    return BODY_TEXT


def detect_paragraph_type(text: str, is_first_paragraph: bool = False) -> str:
    """
    智能检测段落类型（标题级别或正文）
    """
    text = text.strip()

    if not text:
        return BODY_TEXT

    # 附件标题
    if text.startswith('附件：') or text.startswith('附件:') or text.startswith('附：'):
        return TITLE_LEVEL_ATTACHMENT

    # 一级标题：一、二、三、... 或 第一章/第一条
    if re.match(r'^[一二三四五六七八九十]+[、．.]', text) or re.match(r'^第[一二三四五六七八九十]+[部篇章节条]', text):
        return TITLE_LEVEL_1

    # 二级标题：（一）（二）...
    if re.match(r'^（[一二三四五六七八九十]+）', text) or re.match(r'^\([一二三四五六七八九十]+\)', text):
        return TITLE_LEVEL_2

    # 三级标题：1. 2. 3. ... 或 第1条
    if re.match(r'^\d+[、．.]', text) or re.match(r'^第\d+[条款项]', text):
        return TITLE_LEVEL_3

    # 四级标题：（1）（2）...
    if re.match(r'^（\d+）', text) or re.match(r'^\(\d+\)', text):
        return TITLE_LEVEL_4

    # 检查是否可能是未格式化的标题
    if is_first_paragraph and len(text) <= 30:
        return TITLE_LEVEL_MAIN

    return BODY_TEXT


def create_document_with_format() -> Document:
    """
    创建带有公文格式页面设置的空白文档
    """
    doc = Document()

    # 设置页面格式
    section = doc.sections[0]
    section.page_width = Cm(21)       # A4宽度
    section.page_height = Cm(29.7)    # A4高度
    section.top_margin = Cm(3.7)      # 上边距
    section.bottom_margin = Cm(3.5)   # 下边距
    section.left_margin = Cm(2.8)     # 左边距
    section.right_margin = Cm(2.6)    # 右边距

    return doc


def set_font_for_run(run, font_name: str, font_size: int, bold: bool = False):
    """
    为Run设置字体
    """
    # 设置中文字体
    run.font.name = font_name
    run._element.rPr.rFonts.set(qn('w:eastAsia'), font_name)

    # 设置字号
    run.font.size = Pt(font_size)

    # 设置加粗
    if bold:
        run.font.bold = True


def set_paragraph_format(paragraph, alignment=WD_ALIGN_PARAGRAPH.JUSTIFY,
                         line_spacing=30, first_line_indent_chars=2):
    """
    设置段落格式
    """
    # 对齐方式
    paragraph.alignment = alignment

    # 行距（固定值30磅）
    paragraph.paragraph_format.line_spacing = Pt(line_spacing)

    # 首行缩进（按字符数计算）
    if first_line_indent_chars > 0:
        # 3号字约为16pt，2字符缩进约为32pt
        paragraph.paragraph_format.first_line_indent = Pt(16 * first_line_indent_chars)

    # 段落间距
    paragraph.paragraph_format.space_before = Pt(0)
    paragraph.paragraph_format.space_after = Pt(0)


def add_main_title(doc: Document, text: str):
    """
    添加公文标题（方正小标宋_GBK，2号，居中）
    """
    para = doc.add_paragraph()
    run = para.add_run(text)
    set_font_for_run(run, '方正小标宋_GBK', 22, bold=False)
    set_paragraph_format(para, alignment=WD_ALIGN_PARAGRAPH.CENTER,
                         line_spacing=30, first_line_indent_chars=0)


def add_body_text(doc: Document, text: str):
    """
    添加正文（仿宋_GB2312，3号，两端对齐，首行缩进2字符）
    """
    para = doc.add_paragraph()
    run = para.add_run(text)
    set_font_for_run(run, '仿宋_GB2312', 16, bold=False)
    set_paragraph_format(para, alignment=WD_ALIGN_PARAGRAPH.JUSTIFY,
                         line_spacing=30, first_line_indent_chars=2)


def add_level1_title(doc: Document, text: str):
    """
    添加一级标题（黑体，3号，首行缩进2字符）
    """
    para = doc.add_paragraph()
    run = para.add_run(text)
    set_font_for_run(run, '黑体', 16, bold=False)
    set_paragraph_format(para, alignment=WD_ALIGN_PARAGRAPH.JUSTIFY,
                         line_spacing=30, first_line_indent_chars=2)


def add_level2_title(doc: Document, text: str):
    """
    添加二级标题（楷体_GB2312，3号，首行缩进2字符）
    """
    para = doc.add_paragraph()
    run = para.add_run(text)
    set_font_for_run(run, '楷体_GB2312', 16, bold=False)
    set_paragraph_format(para, alignment=WD_ALIGN_PARAGRAPH.JUSTIFY,
                         line_spacing=30, first_line_indent_chars=2)


def add_level3_title(doc: Document, text: str):
    """
    添加三级标题（仿宋_GB2312加粗，3号，首行缩进2字符）
    """
    para = doc.add_paragraph()
    run = para.add_run(text)
    set_font_for_run(run, '仿宋_GB2312', 16, bold=True)
    set_paragraph_format(para, alignment=WD_ALIGN_PARAGRAPH.JUSTIFY,
                         line_spacing=30, first_line_indent_chars=2)


def add_level4_title(doc: Document, text: str):
    """
    添加四级标题（仿宋_GB2312，3号，首行缩进2字符）
    """
    para = doc.add_paragraph()
    run = para.add_run(text)
    set_font_for_run(run, '仿宋_GB2312', 16, bold=False)
    set_paragraph_format(para, alignment=WD_ALIGN_PARAGRAPH.JUSTIFY,
                         line_spacing=30, first_line_indent_chars=2)


def add_attachment_title(doc: Document, text: str):
    """
    添加附件标题（黑体，3号，左对齐）
    """
    para = doc.add_paragraph()
    run = para.add_run(text)
    set_font_for_run(run, '黑体', 16, bold=False)
    set_paragraph_format(para, alignment=WD_ALIGN_PARAGRAPH.LEFT,
                         line_spacing=30, first_line_indent_chars=0)


def format_paragraph(doc: Document, text: str, para_type: str):
    """
    根据段落类型添加相应格式的段落
    """
    if para_type == TITLE_LEVEL_MAIN:
        add_main_title(doc, text)
    elif para_type == TITLE_LEVEL_1:
        add_level1_title(doc, text)
    elif para_type == TITLE_LEVEL_2:
        add_level2_title(doc, text)
    elif para_type == TITLE_LEVEL_3:
        add_level3_title(doc, text)
    elif para_type == TITLE_LEVEL_4:
        add_level4_title(doc, text)
    elif para_type == TITLE_LEVEL_ATTACHMENT:
        add_attachment_title(doc, text)
    else:
        add_body_text(doc, text)


def convert_to_gongwen(lines: list[str], output_path: str, title: str = None):
    """
    将文本行列表转换为公文格式DOCX文件
    支持智能识别文本结构

    参数:
        lines: 文本行列表
        output_path: 输出文件路径
        title: 公文标题（如果为None则自动识别或使用第一行）
    """
    doc = create_document_with_format()

    if not lines:
        doc.save(output_path)
        return

    # 智能分析文本结构
    structured_content = smart_analyze_content(lines)

    if not structured_content:
        doc.save(output_path)
        return

    # 处理标题
    if title:
        add_main_title(doc, title)
        # 空一行
        doc.add_paragraph()
        start_idx = 0
    else:
        # 检查第一段是否是标题类型
        first_text, first_type = structured_content[0]
        if first_type == TITLE_LEVEL_MAIN:
            add_main_title(doc, first_text)
            doc.add_paragraph()
            start_idx = 1
        else:
            # 尝试自动识别标题
            first_text = first_text.strip()
            if len(first_text) <= 30:
                add_main_title(doc, first_text)
                doc.add_paragraph()
                start_idx = 1
            else:
                # 第一段太长，不作为标题
                start_idx = 0

    # 处理正文内容
    for i in range(start_idx, len(structured_content)):
        text, para_type = structured_content[i]
        text = text.strip()
        if not text:
            continue

        format_paragraph(doc, text, para_type)

    # 保存文档
    doc.save(output_path)


def batch_convert(input_dir: str, output_dir: str, title: str = None):
    """
    批量转换文件夹中的所有支持文件

    参数:
        input_dir: 输入文件夹路径
        output_dir: 输出文件夹路径
        title: 公文标题（如果为None则使用每个文件的第一行）
    """
    from 文档提取器 import extract_text, get_supported_extensions

    # 确保输出目录存在
    os.makedirs(output_dir, exist_ok=True)

    # 获取支持的扩展名
    supported_exts = get_supported_extensions()

    # 统计
    total = 0
    success = 0
    failed = 0

    # 遍历输入目录
    for root, dirs, files in os.walk(input_dir):
        for filename in files:
            ext = Path(filename).suffix.lower()
            if ext in supported_exts:
                total += 1
                input_path = os.path.join(root, filename)

                # 生成输出文件名
                stem = Path(filename).stem
                output_filename = f"{stem}_公文.docx"
                output_path = os.path.join(output_dir, output_filename)

                try:
                    # 提取文本
                    lines = extract_text(input_path)

                    # 转换为公文格式
                    convert_to_gongwen(lines, output_path, title)

                    print(f"[成功] {filename} -> {output_filename}")
                    success += 1
                except Exception as e:
                    print(f"[失败] {filename}: {e}")
                    failed += 1

    print(f"\n转换完成: 共{total}个文件, 成功{success}个, 失败{failed}个")
