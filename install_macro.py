#!/usr/bin/env python3
"""
install_macro.py  —  安装 FcsvHandler 脚本到 LibreOffice 共享目录

用法：python install_macro.py

功能：
  1. 复制脚本到 share/Scripts/python
  2. 写入事件绑定配置
  3. 添加自定义菜单
"""

import ctypes
import os
import re
import shutil
import subprocess
import sys
import winreg
from pathlib import Path

SCRIPT_DIR = Path(__file__).parent.resolve()
APPDATA = Path(os.environ.get('APPDATA', ''))
LO_USER_DIR = APPDATA / 'LibreOffice' / '4' / 'user'
REGMOD_FILE = LO_USER_DIR / 'registrymodifications.xcu'
MENUBAR_FILE = LO_USER_DIR / 'config' / 'soffice.cfg' / 'modules' / 'scalc' / 'menubar' / 'menubar.xml'


def _is_admin() -> bool:
    try:
        return ctypes.windll.shell32.IsUserAnAdmin()
    except Exception:
        return False


def _run_as_admin():
    params = ' '.join([f'"{arg}"' if ' ' in arg else arg for arg in sys.argv])
    rc = ctypes.windll.shell32.ShellExecuteW(None, "runas", sys.executable, params, None, 1)
    if rc <= 32:
        print(f'错误：无法以管理员权限运行 (rc={rc})')
        sys.exit(1)
    sys.exit(0)


def _find_lo_install_path() -> Path | None:
    for hkey, subkey in [
        (winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\LibreOffice\LibreOffice"),
        (winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\WOW6432Node\LibreOffice\LibreOffice"),
        (winreg.HKEY_CURRENT_USER, r"SOFTWARE\LibreOffice\LibreOffice"),
    ]:
        try:
            with winreg.OpenKey(hkey, subkey) as key:
                val, _ = winreg.QueryValueEx(key, "Path")
                if val:
                    p = Path(val)
                    if p.exists():
                        return p
        except (FileNotFoundError, OSError):
            pass

    for base in ['C:\\Program Files', 'C:\\Program Files (x86)',
                 os.environ.get('ProgramFiles', ''),
                 os.environ.get('ProgramFiles(x86)', '')]:
        p = Path(base) / 'LibreOffice'
        if p.exists():
            return p
    return None


def _kill_libreoffice():
    """关闭 LibreOffice"""
    for proc in ['soffice.bin', 'soffice.exe']:
        try:
            subprocess.run(['taskkill', '/F', '/IM', proc, '/T'],
                          capture_output=True, timeout=10)
        except Exception:
            pass


def _event_items() -> list[str]:
    """生成事件绑定配置项"""
    py_open = 'vnd.sun.star.script:FcsvHandler.py$OnFcsvOpen?language=Python&amp;location=share'
    py_save = 'vnd.sun.star.script:FcsvHandler.py$OnFcsvSave?language=Python&amp;location=share'
    return [
        f'<item oor:path="/org.openoffice.Office.Events/ApplicationEvents/Bindings"><node oor:name="OnLoad" oor:op="replace"><prop oor:name="BindingURL" oor:op="fuse"><value>{py_open}</value></prop></node></item>',
        f'<item oor:path="/org.openoffice.Office.Events/ApplicationEvents/Bindings"><node oor:name="OnSave" oor:op="replace"><prop oor:name="BindingURL" oor:op="fuse"><value>{py_save}</value></prop></node></item>',
    ]


def register_events() -> bool:
    """写入事件绑定"""
    if not REGMOD_FILE.exists():
        print('  [warn] 配置文件不存在，请先启动一次 LibreOffice')
        return False

    text = REGMOD_FILE.read_text(encoding='utf-8')
    lines = text.splitlines()

    # 移除旧的绑定
    targets = ('OnLoad', 'OnSave')
    kept = [
        line for line in lines
        if not ('/org.openoffice.Office.Events/ApplicationEvents/Bindings' in line
                and any(f'oor:name="{n}"' in line for n in targets))
    ]

    # 找插入位置
    try:
        idx = next(i for i, line in enumerate(kept) if line.strip() == '</oor:items>')
    except StopIteration:
        print('  [error] 配置文件格式异常')
        return False

    # 插入新配置
    kept[idx:idx] = _event_items()
    REGMOD_FILE.write_text('\n'.join(kept) + '\n', encoding='utf-8')
    return True


def add_menu_items() -> bool:
    """添加自定义菜单项"""
    lo_install = _find_lo_install_path()
    if not lo_install:
        print('  [warn] 未找到 LibreOffice 安装路径')
        return False

    # 默认菜单文件路径
    default_menubar = lo_install / 'share' / 'config' / 'soffice.cfg' / 'modules' / 'scalc' / 'menubar' / 'menubar.xml'

    # 如果用户菜单文件不存在，从默认菜单复制
    if not MENUBAR_FILE.exists():
        if not default_menubar.exists():
            print('  [warn] 默认菜单文件不存在，请先启动一次 LibreOffice Calc')
            return False
        MENUBAR_FILE.parent.mkdir(parents=True, exist_ok=True)
        shutil.copy2(default_menubar, MENUBAR_FILE)
        print('      已复制默认菜单配置')

    text = MENUBAR_FILE.read_text(encoding='utf-8')

    # 检查是否已有 FcsvHandler 菜单项
    if 'FcsvHandler.py' in text:
        print('  [OK] 菜单项已存在')
        return True

    # 在文件菜单的 AddDirect 后插入菜单项
    pattern = r'(<menu:menuitem menu:id="\.uno:AddDirect"\s*/>)'
    new_items = r'''\1
   <menu:menuitem menu:id="vnd.sun.star.script:FcsvHandler.py$NewFcsv?language=Python&amp;location=share" menu:label="新建/另存FCSV"/>'''

    text = re.sub(pattern, new_items, text, count=1)
    MENUBAR_FILE.write_text(text, encoding='utf-8')
    return True


def install():
    if not _is_admin():
        print('需要管理员权限，正在提权...')
        _run_as_admin()
        return

    print('=' * 60)
    print('FcsvHandler 安装程序')
    print('=' * 60)

    lo_install = _find_lo_install_path()
    if not lo_install:
        print('错误: 未找到 LibreOffice')
        sys.exit(1)

    target_dir = lo_install / 'share' / 'Scripts' / 'python'
    print(f'LibreOffice: {lo_install}')
    print()

    # 关闭 LO
    print('[1/4] 关闭 LibreOffice...')
    _kill_libreoffice()

    # 复制脚本
    print('[2/4] 复制脚本...')
    target_dir.mkdir(parents=True, exist_ok=True)
    shutil.copy2(SCRIPT_DIR / 'FcsvHandler.py', target_dir / 'FcsvHandler.py')
    shutil.copy2(SCRIPT_DIR / 'fods_lxml.py', target_dir / 'fods_lxml.py')
    print(f'      FcsvHandler.py + fods_lxml.py')

    try:
        import xml, xml.etree, xml.etree.ElementTree
        etree_dir = target_dir / 'xml' / 'etree'
        etree_dir.mkdir(parents=True, exist_ok=True)
        shutil.copy2(Path(xml.__file__), target_dir / 'xml' / '__init__.py')
        shutil.copy2(Path(xml.etree.__file__), etree_dir / '__init__.py')
        shutil.copy2(Path(xml.etree.ElementTree.__file__), etree_dir / 'ElementTree.py')
        print('      xml.etree.ElementTree')
    except Exception as e:
        print(f'      [warn] xml.etree: {e}')

    # 注册事件
    print('[3/4] 注册事件绑定...')
    if register_events():
        print('      OnLoad / OnSave')
    else:
        print('      [warn] 事件绑定失败')

    # 添加菜单
    print('[4/4] 添加自定义菜单...')
    if add_menu_items():
        print('      文件菜单 → 新建/另存FCSV')

    print()
    print('=' * 60)
    print('安装完成!')
    print('=' * 60)
    print()
    print('功能：')
    print('  - 双击 .fcsv 文件自动在 Calc 中打开')
    print('  - Ctrl+S 自动保存回 .fcsv')
    print('  - 文件菜单 → 新建/另存FCSV')


if __name__ == '__main__':
    install()
