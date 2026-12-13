# PDF 工具箱（PDFTool）

一个绿色免安装的 Windows 桌面 PDF 工具箱，基于 Python + tkinter 开发。

## 功能

- **页面提取**：打开 PDF，选择/删除页面，提取选中页另存
- **文件合并**：把多个 PDF 和图片按顺序合成一个 PDF（图片自动适配 A4、保持比例居中）
- **Word / MD 转 PDF**：批量转换
- **MD 转 Word**：批量转换
- **创建 MD**：把 PDF 转成 Markdown，支持扫描件自动 OCR
- **OCR 识别**：批量识别 PDF / 图片，结果可导出为 TXT、Markdown、Word 或可搜索 PDF

## 界面

采用深色质感主题（方案 B，深蓝灰底 + 柔和蓝主色）。

## 环境要求

- Windows 系统
- Python 3.10+（开发与打包使用 3.13）

## 本地运行

```bash
# 1. 安装依赖
pip install -r requirements.txt

# 2. 启动程序
python pdf_editor.py
```

## 打包为 exe（Windows）

项目自带 `PDFTool.spec`（PyInstaller 配置），可使用项目内的虚拟环境打包：

```bash
venv_pack\Scripts\python.exe -m PyInstaller PDFTool.spec --clean --noconfirm
```

打包产物在 `dist/` 目录（该目录默认不纳入版本管理）。

## 依赖

详见 `requirements.txt`。主要依赖：pymupdf、pypdf、Pillow、python-docx、python-pptx、openpyxl、rapidocr、onnxruntime 等。

第三方许可见 `THIRD_PARTY_LICENSES.md`。
