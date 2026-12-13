# -*- mode: python ; coding: utf-8 -*-
from PyInstaller.utils.hooks import collect_data_files, collect_submodules

# onedir 版：启动时不需要向系统 TEMP 解压 _MEIxxxxxx，从根本上消除
# "Could not create temporary directory!"（单文件 exe 首次运行被 Defender
# 实时防护拦截大批量临时文件写入时才触发）。
# 关闭 UPX：UPX 压缩的 bootloader 是 Defender 行为检测的常见误判来源。
datas = []
datas += collect_data_files('rapidocr', includes=['*.yaml', '*.yml'])
datas += collect_data_files('rapidocr', includes=['models/*.onnx'])

hiddenimports = []
hiddenimports += collect_submodules('rapidocr')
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
    [],
    exclude_binaries=True,
    name='PDFTool',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,
    console=False,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
)

coll = COLLECT(
    exe,
    a.binaries,
    a.datas,
    strip=False,
    upx=False,
    name='PDFTool',
)
