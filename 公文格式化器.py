"""
公文格式化器模块
按照国家标准公文格式规范生成DOCX文件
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


def detect_paragraph_type(text: str) -> str:
    """
    检测段落类型（标题级别或正文）
    """
    text = text.strip()

    # 公文标题（通常在文档开头，较短且没有特殊前缀）
    # 这里简化处理，实际可能需要更复杂的逻辑

    # 一级标题：一、二、三、...十、
    if re.match(r'^[一二三四五六七八九十]+、', text):
        return TITLE_LEVEL_1

    # 二级标题：（一）（二）...
    if re.match(r'^（[一二三四五六七八九十]+）', text):
        return TITLE_LEVEL_2

    # 三级标题：1. 2. 3. ...
    if re.match(r'^\d+\.', text):
        return TITLE_LEVEL_3

    # 四级标题：（1）（2）...
    if re.match(r'^（\d+）', text):
        return TITLE_LEVEL_4

    # 附件标题
    if text.startswith('附件：') or text.startswith('附件:'):
        return TITLE_LEVEL_ATTACHMENT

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
    if para_type == TITLE_LEVEL_1:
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

    参数:
        lines: 文本行列表
        output_path: 输出文件路径
        title: 公文标题（如果为None则使用第一行作为标题）
    """
    doc = create_document_with_format()

    if not lines:
        doc.save(output_path)
        return

    # 处理标题
    if title:
        add_main_title(doc, title)
        # 空一行
        doc.add_paragraph()
        start_idx = 0
    else:
        # 使用第一行作为标题
        add_main_title(doc, lines[0])
        # 空一行
        doc.add_paragraph()
        start_idx = 1

    # 处理正文内容
    for i in range(start_idx, len(lines)):
        text = lines[i].strip()
        if not text:
            continue

        para_type = detect_paragraph_type(text)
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
