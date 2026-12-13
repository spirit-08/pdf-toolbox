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

详见 `requirements.txt`。主要依赖：pymupdf、pypdf、Pillow、python-docx、python-pptx、openpyxl、rapidocr、onnxruntime 等。本项目使用的第三方库及其开源协议清单见 `THIRD_PARTY_LICENSES.md`。

## 许可（License）

本项目采用 **MIT License** 开源，详见根目录的 `LICENSE` 文件。你可以自由使用、复制、修改、合并、发布、分发、再授权和/或出售本软件的副本，但须保留版权声明和许可文本。

### 免责声明

本软件按"**原样**"（AS IS）提供，不提供任何明示或暗示的保证，包括但不限于适销性、特定用途适用性和不侵权的保证。在任何情况下，作者或版权持有人均不对因使用本软件或与之相关的任何索赔、损害或其他责任负责。

### 第三方组件

本项目依赖的第三方库各自遵循其原始开源协议（如 PyMuPDF、PyInstaller、pypdf、Pillow、rapidocr 等），完整清单见 `THIRD_PARTY_LICENSES.md`。若你将本程序打包为可执行文件对外分发，请自行遵守相应上游组件（特别是 AGPL/GPL 类）的许可要求。

### 关于 PyMuPDF（AGPL-3.0）的说明

本项目使用 PyMuPDF 进行 PDF 渲染与页面处理，该库采用 **AGPL-3.0 / 商业双许可**。为免误会，边界说明如下：

- **个人使用、分享源码**：没有问题。本项目只是调用该库的功能，并未复制或修改其代码；各依赖按其各自的协议独立生效。
- **打包成 exe 大规模对外发布或商业收费**：需注意 AGPL 义务——通常要一并提供完整对应源码，并允许接收者继续修改与再分发。
- 若希望不受此约束地商业分发，可行路径：把本项目整体改用 AGPL-3.0 授权、向 Artifex 购买 PyMuPDF 商业许可，或改用 MIT/BSD 类的 PDF 库。

本项目为个人学习娱乐之作，以上内容仅供对外分发时参考。
