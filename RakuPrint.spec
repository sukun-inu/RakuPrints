# -*- mode: python ; coding: utf-8 -*-

import re
import sys
from pathlib import Path

from PyInstaller.utils.win32.versioninfo import (
    FixedFileInfo,
    StringFileInfo,
    StringStruct,
    StringTable,
    VarFileInfo,
    VarStruct,
    VSVersionInfo,
)

block_cipher = None

# exe のプロパティに出る版は、app/version.py から作る。
# 以前は file_version_info.txt に手で書いていて、直し忘れて v0.3.1〜v0.3.3 の exe が 0.3.0 と名乗っていた。
# インストーラーの版は、できあがった exe から読む（installer.iss）ので、版を書く場所は app/version.py だけになる。
VERSION = re.search(r'__version__ = "(\d+\.\d+\.\d+)"', Path(SPECPATH, 'app', 'version.py').read_text('utf-8')).group(1)
VERSION_TUPLE = (*map(int, VERSION.split('.')), 0)

version_info = VSVersionInfo(
    ffi=FixedFileInfo(filevers=VERSION_TUPLE, prodvers=VERSION_TUPLE, mask=0x3F, flags=0x0, OS=0x40004, fileType=0x1),
    kids=[
        StringFileInfo(
            [
                StringTable(
                    '041103A4',
                    [
                        StringStruct('CompanyName', 'Hibiki Suzuki'),
                        StringStruct('FileDescription', 'らーく印刷 - 印刷ジョブ管理ツール'),
                        StringStruct('FileVersion', VERSION),
                        StringStruct('InternalName', 'RakuPrint'),
                        StringStruct('LegalCopyright', 'Copyright © 2026 Hibiki Suzuki'),
                        StringStruct('OriginalFilename', 'RakuPrint.exe'),
                        StringStruct('ProductName', 'らーく印刷'),
                        StringStruct('ProductVersion', VERSION),
                    ],
                )
            ]
        ),
        VarFileInfo([VarStruct('Translation', [0x0411, 0x03A4])]),
    ],
)

a = Analysis(
    ['app\\main.py'],
    pathex=[],
    binaries=[],
    datas=[
        ('icon.ico', '.'),
        ('icon.png', '.'),
        # アプリの「リリースノート」の画面が読む（通信しないで見せるため）。
        ('RELEASE_NOTES', 'RELEASE_NOTES'),
        # 矢印とチェックの印の絵（app/ui/theme.py）。無くてもエラーにはならず、印の見えない画面になる。
        ('app/ui/icons', 'app/ui/icons'),
        # 部品の表と、ライセンスの文。いっしょに渡す決まりで、アプリの［ライセンス］の画面が読む（app/licenses.py）。
        ('licenses', 'licenses'),
        # Python の文は、版によって変わる（いっしょに入る小さな部品の分も書いてある）。いま入れる Python のものを使う。
        (str(Path(sys.base_prefix, 'LICENSE.txt')), 'licenses/Python'),
    ],
    hiddenimports=[
        'win32print',
        'win32api',
        'win32con',
        'win32gui',
        'pywintypes',
        'PySide6.QtCore',
        'PySide6.QtGui',
        'PySide6.QtWidgets',
        'PySide6.QtPrintSupport',
        'pymupdf',
    ],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[
        # 更新は Windows の部品（WinHTTP）で取る。入れると、Qt の通信の部品と、2 つ目の OpenSSL が付いてくる。
        'PySide6.QtNetwork',
        # Office を呼び出す部品に付いている、開発者のための窓。入れると、Microsoft の MFC が付いてくる。
        'pywin',
        'win32ui',
    ],
    # Python の部品を exe の中に入れず、版ごとのフォルダーに置く。PDF や Office の部品は、使うときに初めて読む。exe の中だと、
    # 窓を開いたまま更新されたとき（ほかの人の画面や、会社が裏で配ったとき）に、新しい版の exe を読んでしまう。
    noarchive=True,
    optimize=0,
    cipher=block_cipher,
)

# PyInstaller は、Qt の部品を、使うかどうかを見ずに種類ごと入れる。入れたぶん、インストーラーが太り、守る決まりも増える。
UNUSED_QT = (
    # 画面のキーボード。これは LGPL では使えず（GPL だけ）、使わない Qt Quick の一式まで連れてくる。
    'plugins/platforminputcontexts/',
    'Qt6VirtualKeyboard.dll',
    'Qt6Quick',
    'Qt6Qml',
    'Qt6OpenGL.dll',
    # PDF を絵として読む部品。PDF は PyMuPDF で読む。
    'plugins/imageformats/qpdf.dll',
    'Qt6Pdf.dll',
    # 離れたところのタッチパネルを使う部品。Qt の通信の部品を連れてくる。
    'plugins/generic/',
    'Qt6Network.dll',
    # グラフィックの部品が無い PC で、代わりに 3D を描くもの（20 MB）。画面は 3D を使わずに描いている。
    'opengl32sw.dll',
)
a.binaries = [
    item
    for item in a.binaries
    if not item[0].replace('\\', '/').removeprefix('PySide6/').startswith(UNUSED_QT)
]

pyz = PYZ(a.pure, cipher=block_cipher)

exe = EXE(
    pyz,
    a.scripts,
    [],
    exclude_binaries=True,
    name='RakuPrint',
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
    icon=['icon.ico'],
    version=version_info,
    # 中身のフォルダーの名前を、版ごとに変える（理由は installer.iss の MyAppContents）。
    contents_directory=f'app-{VERSION}',
)

coll = COLLECT(
    exe,
    a.binaries,
    a.datas,
    strip=False,
    upx=False,
    upx_exclude=[],
    name='RakuPrint',
)
