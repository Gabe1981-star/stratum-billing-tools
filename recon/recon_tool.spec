# -*- mode: python ; coding: utf-8 -*-
"""PyInstaller spec for Stratum Billings Recon Tool."""

from pathlib import Path
import importlib.util

block_cipher = None
streamlit_spec = importlib.util.find_spec('streamlit')
streamlit_root = Path(streamlit_spec.origin).parent
site_packages = streamlit_root.parent

datas = [
    ('recon_app.py', '.'),
    (str(streamlit_root / 'static'), 'streamlit/static'),
    (str(streamlit_root / 'runtime'), 'streamlit/runtime'),
]
main_py = streamlit_root / '__main__.py'
if main_py.exists():
    datas.append((str(main_py), 'streamlit'))

_meta_packages = [
    'streamlit', 'altair', 'pandas', 'numpy', 'pyarrow', 'click', 'tornado',
    'packaging', 'pydeck', 'watchdog', 'gitpython', 'GitPython', 'toml',
    'rich', 'pillow', 'Pillow', 'openpyxl', 'xlrd', 'protobuf',
]
for pkg in _meta_packages:
    for dist_info in site_packages.glob(f'{pkg}*.dist-info'):
        datas.append((str(dist_info), dist_info.name))

hidden_imports = [
    'streamlit', 'streamlit.web.cli', 'streamlit.web.server',
    'streamlit.runtime', 'streamlit.runtime.scriptrunner',
    'streamlit.runtime.scriptrunner.magic_funcs',
    'streamlit.runtime.legacy_caching', 'streamlit.runtime.legacy_caching.hashing',
    'streamlit.runtime.caching', 'streamlit.runtime.caching.storage',
    'streamlit.runtime.caching.storage.local_disk_cache_storage',
    'streamlit.components.v1', 'streamlit.delta_generator', 'streamlit.proto',
    'streamlit.logger', 'streamlit.config', 'streamlit.source_util',
    'streamlit.util', 'streamlit.watcher',
    'streamlit.watcher.local_sources_watcher', 'altair', 'pandas', 'openpyxl',
    'xlrd', 'click', 'tornado', 'tornado.platform.asyncio', 'packaging',
    'pyarrow', 'pyarrow.vendored.version', 'pydeck', 'validators', 'tzlocal',
    'rich', 'gitpython', 'toml', 'watchdog',
]

a = Analysis(
    ['launcher.py'], pathex=['.'], binaries=[], datas=datas,
    hiddenimports=hidden_imports, hookspath=[], hooksconfig={},
    runtime_hooks=[], excludes=['matplotlib', 'tkinter', 'PyQt5', 'wx', 'IPython', 'notebook'],
    win_no_prefer_redirects=False, win_private_assemblies=False,
    cipher=block_cipher, noarchive=False,
)
pyz = PYZ(a.pure, a.zipped_data, cipher=block_cipher)
exe = EXE(
    pyz, a.scripts, [], exclude_binaries=True,
    name='Stratum_Billings_Recon_Tool', debug=False,
    bootloader_ignore_signals=False, strip=False, upx=True,
    console=False, disable_windowed_traceback=False, target_arch=None,
    codesign_identity=None, entitlements_file=None, icon=None,
)
coll = COLLECT(
    exe, a.binaries, a.zipfiles, a.datas, strip=False, upx=True,
    upx_exclude=[], name='Stratum_Billings_Recon_Tool',
)
