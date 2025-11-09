# -*- mode: python ; coding: utf-8 -*-

# 题库管理系统 Windows 可执行打包配置（函数级注释替代：整体说明）
# - 使用 PyInstaller 的 spec 文件确保包含运行所需的资源与模块；
# - 主入口为 `run.py`，其负责在打包环境下启动 Flask 应用；
# - datas 中显式包含静态模板与配置文件，避免运行时缺失；
# - console=True 保留控制台便于日志输出与定位问题。

block_cipher = None

a = Analysis(
    ['run.py'],
    pathex=[],
    binaries=[],
    datas=[
        ('templates', 'templates'),
        ('standard_field_config.json', '.'),
        ('page_content.html', '.'),
        ('papers.html', '.'),
        ('stats.html', '.'),
    ],
    hiddenimports=[
        'sqlalchemy.dialects.sqlite',
        'flask',
        'openpyxl',
        'docx',
        'pandas',
        'numpy',
    ],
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
    name='PHRL题库管理系统',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    console=True,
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
    upx=True,
    upx_exclude=[],
    name='PHRL题库管理系统'
)