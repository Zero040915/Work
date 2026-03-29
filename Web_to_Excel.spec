# -*- mode: python ; coding: utf-8 -*-


a = Analysis(
    ['web_to_excel.py'],
    pathex=[],
    binaries=[],
    datas=[],
    hiddenimports=[
        # Selenium 核心
        'selenium',
        'selenium.webdriver',
        'selenium.webdriver.common',
        'selenium.webdriver.common.by',
        'selenium.webdriver.support',
        'selenium.webdriver.support.ui',
        'selenium.webdriver.remote',
        'selenium.webdriver.remote.command',
        
        # Edge 浏览器
        'selenium.webdriver.edge',
        'selenium.webdriver.edge.service',
        'selenium.webdriver.edge.options',
        'selenium.webdriver.edge.webdriver',
        
        # Chrome 浏览器
        'selenium.webdriver.chrome',
        'selenium.webdriver.chrome.service',
        'selenium.webdriver.chrome.options',
        'selenium.webdriver.chrome.webdriver',
        
        # 其他浏览器（备用）
        'selenium.webdriver.firefox',
        'selenium.webdriver.ie',
        'selenium.webdriver.safari',
        
        # openpyxl
        'openpyxl',
        'openpyxl.cell',
        'openpyxl.workbook',
        'openpyxl.worksheet',
        
        # pynput
        'pynput',
        'pynput.keyboard',
        'pynput.keyboard._base',
        'pynput.keyboard._win32',
        
        # 其他标准库
        'json',
        'time',
        're',
        'keyboard',
        'urllib3',
        'certifi',
        
        # webdriver-manager（自动管理浏览器驱动）
        'webdriver_manager',
        'webdriver_manager.core',
        'webdriver_manager.microsoft',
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
    a.binaries,
    a.datas,
    [],
    name='Web_to_Excel',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    upx_exclude=[],
    runtime_tmpdir=None,
    console=True,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
)
