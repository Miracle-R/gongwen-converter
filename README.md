# 公文格式转换工具

将各种格式的文档转换为国家标准公文格式的DOCX文件。

## 功能特点

- 支持多种文档格式：TXT、DOCX、XLSX、PPTX、WPS全系列
- 支持图片OCR识别（需安装Tesseract-OCR）
- 按照国家标准公文格式规范自动排版
- 支持批量转换整个文件夹
- 命令行界面，简单易用

## 安装依赖

```bash
pip install -r requirements.txt
```

## 使用方法

### 转换单个文件
```bash
python 公文格式转换.py -i 输入文件.docx -o 输出文件.docx
```

### 批量转换文件夹
```bash
python 公文格式转换.py -d 输入文件夹 -o 输出文件夹
```

### 指定公文标题
```bash
python 公文格式转换.py -d 输入文件夹 -o 输出文件夹 -t "关于XXX的通知"
```

## 支持的文件格式

| 类型 | 格式 |
|------|------|
| 文本 | .txt |
| Word | .docx .doc |
| Excel | .xlsx .xls |
| PPT | .pptx .ppt |
| WPS文字 | .wps .wpt |
| WPS表格 | .et .ett |
| WPS演示 | .dps .dpt |
| 图片 | .png .jpg .jpeg .bmp .tiff |

## 公文格式规范

- **标题**：方正小标宋_GBK，2号，居中
- **正文**：仿宋_GB2312，3号，两端对齐，首行缩进2字符
- **一级标题**（一、二、）：黑体，3号
- **二级标题**（（一）（二））：楷体_GB2312，3号
- **三级标题**（1. 2.）：仿宋_GB2312加粗，3号
- **四级标题**（（1）（2））：仿宋_GB2312，3号

## 打包为EXE

```bash
pip install pyinstaller
pyinstaller --onefile --name "公文格式转换" --add-data "文档提取器.py;." --add-data "公文格式化器.py;." --add-data "公文字体;公文字体" --console 公文格式转换.py
```

## 注意事项

- WPS格式需要系统已安装WPS Office
- 图片OCR需要安装Tesseract-OCR
- 字体文件在 `公文字体` 文件夹中
