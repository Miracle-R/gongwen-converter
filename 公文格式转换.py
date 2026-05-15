"""
公文格式转换工具
将各种格式的文档转换为国家标准公文格式

使用方法:
    单文件转换: python 公文格式转换.py -i 输入文件.docx -o 输出文件.docx
    批量转换:   python 公文格式转换.py -d 输入文件夹 -o 输出文件夹
    指定标题:   python 公文格式转换.py -d 输入文件夹 -o 输出文件夹 -t "关于XXX的通知"
"""

import argparse
import os
import sys
from pathlib import Path

# 添加当前目录到模块搜索路径
sys.path.insert(0, str(Path(__file__).parent))

from 文档提取器 import extract_text, get_supported_extensions
from 公文格式化器 import convert_to_gongwen, batch_convert


def single_file_convert(input_file: str, output_file: str, title: str = None):
    """转换单个文件"""
    try:
        lines = extract_text(input_file)
        convert_to_gongwen(lines, output_file, title)
        print(f"[成功] {input_file} -> {output_file}")
        return True
    except Exception as e:
        print(f"[失败] {input_file}: {e}")
        return False


def main():
    parser = argparse.ArgumentParser(
        description='公文格式转换工具 - 将各种文档转换为国家标准公文格式',
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
示例:
  转换单个文件:
    python 公文格式转换.py -i 文档.docx -o 输出.docx

  批量转换文件夹:
    python 公文格式转换.py -d 输入文件夹 -o 输出文件夹

  指定公文标题:
    python 公文格式转换.py -d 输入文件夹 -o 输出文件夹 -t "关于XXX的通知"

支持的文件格式:
  文本:     .txt
  Word:     .docx .doc
  Excel:    .xlsx .xls
  PPT:      .pptx .ppt
  WPS文字:  .wps .wpt
  WPS表格:  .et .ett
  WPS演示:  .dps .dpt
  图片:     .png .jpg .jpeg .bmp .tiff (需要安装Tesseract-OCR)

注意: WPS格式需要安装WPS Office
        """
    )

    # 输入参数组
    input_group = parser.add_mutually_exclusive_group(required=True)
    input_group.add_argument('-i', '--input', help='输入文件路径')
    input_group.add_argument('-d', '--dir', help='输入文件夹路径（批量转换）')

    # 输出参数
    parser.add_argument('-o', '--output', required=True, help='输出文件/文件夹路径')

    # 可选参数
    parser.add_argument('-t', '--title', help='指定公文标题（如不指定则使用文件第一行）')

    args = parser.parse_args()

    # 单文件转换模式
    if args.input:
        if not os.path.exists(args.input):
            print(f"错误: 输入文件不存在: {args.input}")
            sys.exit(1)

        # 如果输出是目录，则生成默认文件名
        if os.path.isdir(args.output):
            stem = Path(args.input).stem
            output_file = os.path.join(args.output, f"{stem}_公文.docx")
        else:
            output_file = args.output

        # 确保输出目录存在
        os.makedirs(os.path.dirname(os.path.abspath(output_file)), exist_ok=True)

        success = single_file_convert(args.input, output_file, args.title)
        sys.exit(0 if success else 1)

    # 批量转换模式
    elif args.dir:
        if not os.path.exists(args.dir):
            print(f"错误: 输入文件夹不存在: {args.dir}")
            sys.exit(1)

        if not os.path.isdir(args.dir):
            print(f"错误: {args.dir} 不是文件夹")
            sys.exit(1)

        print(f"开始批量转换: {args.dir}")
        print(f"输出目录: {args.output}")
        if args.title:
            print(f"指定标题: {args.title}")
        print("-" * 50)

        batch_convert(args.dir, args.output, args.title)


if __name__ == '__main__':
    main()
