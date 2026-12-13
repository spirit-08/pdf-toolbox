# -*- mode: python ; coding: utf-8 -*-
from PyInstaller.utils.hooks import collect_data_files, collect_submodules

# RapidOCR 的模型与配置必须一起打包，否则运行时无法离线识别
datas = []
datas += collect_data_files('rapidocr', includes=['*.yaml', '*.yml'])
datas += collect_data_files('rapidocr', includes=['models/*.onnx'])

hiddenimports = []
hiddenimports += collect_submodules('rapidocr')
# 创建MD 模块的依赖都是函数内惰性导入，需显式声明
hiddenimports += ['pptx', 'openpyxl', 'xlrd', 'markdownify',
                  'bs4', 'XlsxWriter', 'docx.table', 'docx.text.paragraph']

a = Analysis(
    ['pdf_editor.py'],
    pathex=[],
    binaries=[],
    datas=datas,
    hiddenimports=hiddenimports,
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[],
    noarchive=False,
    optimize=0,
)
pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.datas,
    [],
    name='PDFTool',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,
    upx_exclude=[],
    runtime_tmpdir=r'C:\Users\PC\Desktop\导航小程序\PDF2WordRevive\dist\_runtime_tmp',
    console=False,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
)
