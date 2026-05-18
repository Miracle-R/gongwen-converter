"""
文档提取器模块
支持从TXT、DOCX、XLSX、PPTX、WPS、图片等格式中提取文本内容
"""

import os
import sys
import chardet
import tempfile
from pathlib import Path


def _is_wps_installed() -> bool:
    """检查WPS是否已安装"""
    try:
        import win32com.client
        # 尝试创建WPS应用对象
        try:
            wps = win32com.client.Dispatch("Kwps.Application")
            wps.Quit()
            return True
        except:
            pass
        try:
            wps = win32com.client.Dispatch("KWPS.Application")
            wps.Quit()
            return True
        except:
            pass
        return False
    except ImportError:
        return False


def _convert_doc_to_docx(doc_path: str) -> str:
    """将旧版Word文档(.doc)转换为DOCX，返回临时文件路径"""
    import win32com.client
    import pythoncom

    pythoncom.CoInitialize()
    word = None
    doc = None
    try:
        # 尝试创建Microsoft Word应用
        word = win32com.client.Dispatch("Word.Application")
        word.Visible = False
        word.DisplayAlerts = False

        # 打开doc文件
        doc = word.Documents.Open(os.path.abspath(doc_path))

        # 保存为DOCX
        temp_dir = tempfile.gettempdir()
        temp_path = os.path.join(temp_dir, f"doc_convert_{os.getpid()}.docx")
        doc.SaveAs2(temp_path, FileFormat=16)  # 16 = docx格式

        doc.Close()
        word.Quit()

        return temp_path
    except Exception as e:
        if doc:
            try:
                doc.Close()
            except:
                pass
        if word:
            try:
                word.Quit()
            except:
                pass
        raise RuntimeError(f"Word文档转换失败: {e}。请确保已安装Microsoft Office。")
    finally:
        pythoncom.CoUninitialize()


def _convert_wps_to_docx(wps_path: str) -> str:
    """将WPS文字文档转换为DOCX，返回临时文件路径"""
    import win32com.client
    import pythoncom

    pythoncom.CoInitialize()
    wps = None
    doc = None
    try:
        # 尝试创建WPS文字应用
        try:
            wps = win32com.client.Dispatch("Kwps.Application")
        except:
            wps = win32com.client.Dispatch("KWPS.Application")

        wps.Visible = False
        wps.DisplayAlerts = False

        # 打开WPS文件
        doc = wps.Documents.Open(os.path.abspath(wps_path))

        # 保存为DOCX
        temp_dir = tempfile.gettempdir()
        temp_path = os.path.join(temp_dir, f"wps_convert_{os.getpid()}.docx")
        doc.SaveAs2(temp_path, FileFormat=16)  # 16 = docx格式

        doc.Close()
        wps.Quit()

        return temp_path
    except Exception as e:
        if doc:
            try:
                doc.Close()
            except:
                pass
        if wps:
            try:
                wps.Quit()
            except:
                pass
        raise RuntimeError(f"WPS文字文档转换失败: {e}")
    finally:
        pythoncom.CoUninitialize()


def _convert_et_to_xlsx(et_path: str) -> str:
    """将WPS表格转换为XLSX，返回临时文件路径"""
    import win32com.client
    import pythoncom

    pythoncom.CoInitialize()
    et = None
    wb = None
    try:
        # 尝试创建WPS表格应用
        try:
            et = win32com.client.Dispatch("Ket.Application")
        except:
            et = win32com.client.Dispatch("KET.Application")

        et.Visible = False
        et.DisplayAlerts = False

        # 打开WPS表格文件
        wb = et.Workbooks.Open(os.path.abspath(et_path))

        # 保存为XLSX
        temp_dir = tempfile.gettempdir()
        temp_path = os.path.join(temp_dir, f"et_convert_{os.getpid()}.xlsx")
        wb.SaveAs(temp_path, FileFormat=51)  # 51 = xlsx格式

        wb.Close()
        et.Quit()

        return temp_path
    except Exception as e:
        if wb:
            try:
                wb.Close()
            except:
                pass
        if et:
            try:
                et.Quit()
            except:
                pass
        raise RuntimeError(f"WPS表格转换失败: {e}")
    finally:
        pythoncom.CoUninitialize()


def _convert_dps_to_pptx(dps_path: str) -> str:
    """将WPS演示转换为PPTX，返回临时文件路径"""
    import win32com.client
    import pythoncom

    pythoncom.CoInitialize()
    dps = None
    pres = None
    try:
        # 尝试创建WPS演示应用
        try:
            dps = win32com.client.Dispatch("Kwpp.Application")
        except:
            dps = win32com.client.Dispatch("KWPP.Application")

        dps.Visible = False

        # 打开WPS演示文件
        pres = dps.Presentations.Open(os.path.abspath(dps_path))

        # 保存为PPTX
        temp_dir = tempfile.gettempdir()
        temp_path = os.path.join(temp_dir, f"dps_convert_{os.getpid()}.pptx")
        pres.SaveAs(temp_path, FileFormat=24)  # 24 = pptx格式

        pres.Close()
        dps.Quit()

        return temp_path
    except Exception as e:
        if pres:
            try:
                pres.Close()
            except:
                pass
        if dps:
            try:
                dps.Quit()
            except:
                pass
        raise RuntimeError(f"WPS演示转换失败: {e}")
    finally:
        pythoncom.CoUninitialize()


def detect_encoding(file_path: str) -> str:
    """检测文件编码"""
    with open(file_path, 'rb') as f:
        raw_data = f.read()
        result = chardet.detect(raw_data)
        return result['encoding'] or 'utf-8'


def extract_from_txt(file_path: str) -> list[str]:
    """从TXT文件提取文本，自动检测编码"""
    encoding = detect_encoding(file_path)
    try:
        with open(file_path, 'r', encoding=encoding) as f:
            content = f.read()
    except (UnicodeDecodeError, LookupError):
        # 尝试常见编码
        for enc in ['utf-8', 'gbk', 'gb2312', 'gb18030', 'big5']:
            try:
                with open(file_path, 'r', encoding=enc) as f:
                    content = f.read()
                break
            except (UnicodeDecodeError, LookupError):
                continue
        else:
            raise ValueError(f"无法识别文件编码: {file_path}")

    # 按行分割，去除空行
    lines = [line.strip() for line in content.splitlines() if line.strip()]
    return lines


def extract_from_docx(file_path: str) -> list[str]:
    """从DOCX文件提取文本"""
    from docx import Document
    doc = Document(file_path)
    lines = []
    for para in doc.paragraphs:
        text = para.text.strip()
        if text:
            lines.append(text)
    return lines


def extract_from_xlsx(file_path: str) -> list[str]:
    """从XLSX文件提取文本"""
    from openpyxl import load_workbook
    wb = load_workbook(file_path, data_only=True)
    lines = []
    for sheet in wb.worksheets:
        for row in sheet.iter_rows(values_only=True):
            row_text = []
            for cell in row:
                if cell is not None:
                    row_text.append(str(cell).strip())
            if row_text:
                lines.append(' '.join(row_text))
    return lines


def extract_from_pptx(file_path: str) -> list[str]:
    """从PPTX文件提取文本"""
    from pptx import Presentation
    prs = Presentation(file_path)
    lines = []
    for slide in prs.slides:
        for shape in slide.shapes:
            if hasattr(shape, "text"):
                text = shape.text.strip()
                if text:
                    lines.append(text)
    return lines


def extract_from_image(file_path: str) -> list[str]:
    """从图片文件提取文本（需要安装Tesseract-OCR）"""
    try:
        import pytesseract
        from PIL import Image
        # 设置Tesseract路径（Windows默认安装路径）
        pytesseract.pytesseract.tesseract_cmd = r'C:\Program Files\Tesseract-OCR\tesseract.exe'
        img = Image.open(file_path)
        text = pytesseract.image_to_string(img, lang='chi_sim+eng')
        lines = [line.strip() for line in text.splitlines() if line.strip()]
        return lines
    except ImportError:
        raise ImportError("请安装pytesseract和Pillow，并确保已安装Tesseract-OCR")
    except Exception as e:
        raise RuntimeError(f"图片OCR识别失败: {e}")


def extract_from_doc(file_path: str) -> list[str]:
    """从旧版Word文档(.doc)提取文本"""
    temp_path = None
    try:
        # 转换为DOCX
        temp_path = _convert_doc_to_docx(file_path)
        # 提取文本
        lines = extract_from_docx(temp_path)
        return lines
    finally:
        # 清理临时文件
        if temp_path and os.path.exists(temp_path):
            try:
                os.remove(temp_path)
            except:
                pass


def extract_from_wps(file_path: str) -> list[str]:
    """从WPS文字文档(.wps)提取文本"""
    temp_path = None
    try:
        # 转换为DOCX
        temp_path = _convert_wps_to_docx(file_path)
        # 提取文本
        lines = extract_from_docx(temp_path)
        return lines
    finally:
        # 清理临时文件
        if temp_path and os.path.exists(temp_path):
            try:
                os.remove(temp_path)
            except:
                pass


def extract_from_et(file_path: str) -> list[str]:
    """从WPS表格(.et)提取文本"""
    temp_path = None
    try:
        # 转换为XLSX
        temp_path = _convert_et_to_xlsx(file_path)
        # 提取文本
        lines = extract_from_xlsx(temp_path)
        return lines
    finally:
        # 清理临时文件
        if temp_path and os.path.exists(temp_path):
            try:
                os.remove(temp_path)
            except:
                pass


def extract_from_dps(file_path: str) -> list[str]:
    """从WPS演示(.dps)提取文本"""
    temp_path = None
    try:
        # 转换为PPTX
        temp_path = _convert_dps_to_pptx(file_path)
        # 提取文本
        lines = extract_from_pptx(temp_path)
        return lines
    finally:
        # 清理临时文件
        if temp_path and os.path.exists(temp_path):
            try:
                os.remove(temp_path)
            except:
                pass


def extract_text(file_path: str) -> list[str]:
    """
    根据文件扩展名自动选择提取方法
    返回提取的文本行列表
    """
    ext = Path(file_path).suffix.lower()

    extractors = {
        # 文本文件
        '.txt': extract_from_txt,
        '.text': extract_from_txt,
        # Microsoft Office格式
        '.docx': extract_from_docx,
        '.doc': extract_from_doc,
        '.xlsx': extract_from_xlsx,
        '.xls': extract_from_xlsx,
        '.pptx': extract_from_pptx,
        '.ppt': extract_from_pptx,
        # WPS格式
        '.wps': extract_from_wps,      # WPS文字
        '.wpt': extract_from_wps,      # WPS文字模板
        '.et': extract_from_et,        # WPS表格
        '.ett': extract_from_et,       # WPS表格模板
        '.dps': extract_from_dps,      # WPS演示
        '.dpt': extract_from_dps,      # WPS演示模板
        # 图片格式
        '.png': extract_from_image,
        '.jpg': extract_from_image,
        '.jpeg': extract_from_image,
        '.bmp': extract_from_image,
        '.tiff': extract_from_image,
        '.tif': extract_from_image,
    }

    extractor = extractors.get(ext)
    if extractor is None:
        raise ValueError(f"不支持的文件格式: {ext}")

    return extractor(file_path)


def get_supported_extensions() -> list[str]:
    """获取支持的文件扩展名列表"""
    return [
        # 文本文件
        '.txt', '.text',
        # Microsoft Office格式
        '.docx', '.doc', '.xlsx', '.xls', '.pptx', '.ppt',
        # WPS格式
        '.wps', '.wpt',  # WPS文字
        '.et', '.ett',   # WPS表格
        '.dps', '.dpt',  # WPS演示
        # 图片格式
        '.png', '.jpg', '.jpeg', '.bmp', '.tiff', '.tif'
    ]
