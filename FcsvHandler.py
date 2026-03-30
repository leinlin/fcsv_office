"""
FcsvHandler.py  —  LibreOffice Python 宏，实现 .fcsv 文件透明编辑

打开：直接调用 fods_lxml.restore()，生成临时 fods，再用 UNO 打开
保存：用 UNO storeToURL 另存临时 fods，再调用 fods_lxml.parse()/export()

安装位置：%APPDATA%/LibreOffice/4/user/Scripts/python/FcsvHandler.py
"""

import sys
import os
import tempfile

import traceback
from pathlib import Path

import uno
import unohelper
from com.sun.star.beans import PropertyValue
from com.sun.star.document import XDocumentEventListener

# ── fods_lxml 所在目录加入 sys.path ─────────────────────────────────────────
# LibreOffice 的 Python 脚本框架里有时不会提供 __file__，需要兜底

def _resolve_this_dir() -> Path:
    # 优先使用 __file__
    script_file = globals().get('__file__')
    if script_file:
        return Path(script_file).resolve().parent

    # 环境变量覆盖
    env_dir = os.environ.get('FCSV_SCRIPT_DIR', '').strip()
    if env_dir:
        return Path(env_dir).resolve()

    # 兜底：从注册表找 LO share 目录
    try:
        import winreg
        for hkey, subkey in [
            (winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\LibreOffice\LibreOffice"),
            (winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\WOW6432Node\LibreOffice\LibreOffice"),
            (winreg.HKEY_CURRENT_USER, r"SOFTWARE\LibreOffice\LibreOffice"),
        ]:
            try:
                with winreg.OpenKey(hkey, subkey) as key:
                    val, _ = winreg.QueryValueEx(key, "Path")
                    if val:
                        return (Path(val) / 'share' / 'Scripts' / 'python').resolve()
            except (FileNotFoundError, OSError):
                pass
    except Exception:
        pass

    # 最后兜底：常见安装路径
    pf = os.environ.get('ProgramFiles', 'C:\\Program Files')
    pf86 = os.environ.get('ProgramFiles(x86)', 'C:\\Program Files (x86)')
    for base in [pf, pf86]:
        p = Path(base) / 'LibreOffice' / 'share' / 'Scripts' / 'python'
        if p.exists():
            return p.resolve()

    return Path.cwd().resolve()


_THIS_DIR = _resolve_this_dir()
_FODS_LXML_SEARCH = [
    _THIS_DIR,
    Path(os.environ.get('FCSV_SCRIPT_DIR', '')).resolve() if os.environ.get('FCSV_SCRIPT_DIR', '').strip() else None,
]
for _d in _FODS_LXML_SEARCH:
    if _d and (_d / 'fods_lxml.py').exists():
        if str(_d) not in sys.path:
            sys.path.insert(0, str(_d))
        break


# ── UNO 辅助 ────────────────────────────────────────────────────────────────

def _ctx():
    return uno.getComponentContext()

def _desktop():
    ctx = _ctx()
    smgr = ctx.ServiceManager
    return smgr.createInstanceWithContext('com.sun.star.frame.Desktop', ctx)

def _prop(name, value):
    p = PropertyValue()
    p.Name  = name
    p.Value = value
    return p

def _msgbox(msg, title='FcsvHandler', kind=1):
    """kind: 1=info, 2=warning, 3=error"""
    try:
        ctx  = _ctx()
        smgr = ctx.ServiceManager
        # 取当前框架的窗口作为父窗口，避免黑色背景
        desktop = smgr.createInstanceWithContext('com.sun.star.frame.Desktop', ctx)
        frame   = desktop.getCurrentFrame()
        parent  = frame.getContainerWindow() if frame else None
        tk      = smgr.createInstanceWithContext('com.sun.star.awt.Toolkit', ctx)
        box_type = {1: 0, 2: 48, 3: 16}.get(kind, 0)
        tk.createMessageBox(parent, box_type, 1, title, str(msg)).execute()
    except Exception:
        pass

def _get_doc_prop(doc, name):
    try:
        return doc.DocumentProperties.UserDefinedProperties.getPropertyValue(name)
    except Exception:
        return ''

def _set_doc_prop(doc, name, value):
    props = doc.DocumentProperties.UserDefinedProperties
    try:
        props.addProperty(name, 0, '')
    except Exception:
        pass
    props.setPropertyValue(name, value)

def _path_from_url(url):
    return uno.fileUrlToSystemPath(url)

def _url_from_path(path):
    return uno.systemPathToFileUrl(path)


# ── 日志 ─────────────────────────────────────────────────────────────────────

_LOG_FILE = Path(os.environ.get('TEMP', tempfile.gettempdir())) / 'FcsvHandler.log'

def _log(msg: str):
    try:
        with open(_LOG_FILE, 'a', encoding='utf-8') as f:
            import datetime
            f.write(f'[{datetime.datetime.now():%H:%M:%S}] {msg}\n')
    except Exception:
        pass


# ── 打开方向 ─────────────────────────────────────────────────────────────────

def OpenFcsv(*args):
    """手动打开 .fcsv 文件（宏菜单调用）"""
    ctx  = _ctx()
    smgr = ctx.ServiceManager
    from com.sun.star.ui.dialogs.TemplateDescription import FILEOPEN_SIMPLE
    fp = smgr.createInstanceWithContext('com.sun.star.ui.dialogs.FilePicker', ctx)
    fp.initialize((FILEOPEN_SIMPLE,))
    fp.appendFilter('FCSV Files (*.fcsv)', '*.fcsv')
    fp.appendFilter('All Files (*.*)', '*.*')
    fp.setCurrentFilter('FCSV Files (*.fcsv)')

    if fp.execute() != 1:
        return
    files = fp.getSelectedFiles()
    if not files:
        return

    fcsv_path = _path_from_url(files[0])
    DoOpenFcsv(fcsv_path)


def DoOpenFcsv(fcsv_path: str):
    """解析 fcsv → 生成临时 fods → UNO 打开（必须在 LO 主线程调用）"""
    _log(f'DoOpenFcsv: start fcsv_path={fcsv_path!r}')
    try:
        import fods_lxml
    except ImportError as e:
        _log(f'DoOpenFcsv: ImportError {e}')
        _msgbox(f'无法导入 fods_lxml：{e}\n\n请确认 fods_lxml.py 与本脚本在同一目录。', kind=3)
        return

    # 生成临时 fods
    tmp_fd, tmp_fods = tempfile.mkstemp(suffix='.fods', prefix='fcsv_restore_')
    os.close(tmp_fd)
    _log(f'DoOpenFcsv: tmp_fods={tmp_fods!r}')

    try:
        fods_lxml.restore(fcsv_path, tmp_fods)
        _log(f'DoOpenFcsv: restore OK')
    except Exception as e:
        _log(f'DoOpenFcsv: restore failed: {e}\n{traceback.format_exc()}')
        _msgbox(f'restore 失败：\n{e}', kind=3)
        try:
            os.unlink(tmp_fods)
        except Exception:
            pass
        return

    # 用 UNO 打开临时 fods（必须在主线程）
    try:
        desktop = _desktop()
        url = _url_from_path(tmp_fods)
        open_args = (
            _prop('MacroExecutionMode', 4),
            _prop('Hidden', False),
        )
        _log(f'DoOpenFcsv: loadComponentFromURL url={url!r}')
        doc = desktop.loadComponentFromURL(url, '_blank', 0, open_args)
    except Exception as e:
        _log(f'DoOpenFcsv: loadComponentFromURL failed: {e}\n{traceback.format_exc()}')
        _msgbox(f'打开临时 fods 失败：\n{e}', kind=3)
        return

    if doc is None:
        _log('DoOpenFcsv: doc is None')
        _msgbox('无法打开临时 fods 文件。', kind=3)
        return

    # 记录原始 fcsv 路径
    _set_doc_prop(doc, 'FcsvOriginalPath', fcsv_path)

    # 设置标题
    title = Path(fcsv_path).name
    doc.setTitle(f'{title} [fcsv]')
    _log(f'DoOpenFcsv: done, title={title}')


# ── 保存方向 ─────────────────────────────────────────────────────────────────

def SaveFcsv(*args):
    """把当前文档保存回关联的 .fcsv 文件"""
    _log('SaveFcsv: start')
    try:
        import fods_lxml
    except ImportError as e:
        _msgbox(f'无法导入 fods_lxml：{e}', kind=3)
        return

    ctx  = _ctx()
    smgr = ctx.ServiceManager
    desktop = smgr.createInstanceWithContext('com.sun.star.frame.Desktop', ctx)
    doc = desktop.getCurrentComponent()
    if doc is None:
        return

    fcsv_path = _get_doc_prop(doc, 'FcsvOriginalPath')
    if not fcsv_path:
        _msgbox('当前文档未关联 .fcsv 文件。\n请通过 OpenFcsv 打开。', kind=2)
        return

    _log(f'SaveFcsv: fcsv_path={fcsv_path!r}')
    tmp_fd, tmp_fods = tempfile.mkstemp(suffix='.fods', prefix='fcsv_parse_')
    os.close(tmp_fd)

    try:
        doc.storeToURL(_url_from_path(tmp_fods), (
            _prop('FilterName', 'OpenDocument Spreadsheet Flat XML'),
            _prop('FilterFlags', 0x20),
            _prop('OverwriteWarning', False),
        ))
        _log('SaveFcsv: storeToURL OK')
    except Exception as e:
        _log(f'SaveFcsv: storeToURL failed: {e}')
        _msgbox(f'保存失败：\n{e}', kind=3)
        try: os.unlink(tmp_fods)
        except Exception: pass
        return

    # parse fods → fcsv
    try:
        fo_doc = fods_lxml.parse(tmp_fods)
        fods_lxml.export(fo_doc, fcsv_path)
        _log('SaveFcsv: export OK')
    except Exception as e:
        _log(f'SaveFcsv: export failed: {e}\n{traceback.format_exc()}')
        _msgbox(f'导出 fcsv 失败：\n{e}', kind=3)
        return
    finally:
        try: os.unlink(tmp_fods)
        except Exception: pass

    doc.setModified(False)
    _log(f'SaveFcsv: done → {fcsv_path}')


# ── 临时 fods → 原始 fcsv 路径映射 ──────────────────────────────────────────
_PENDING_FCSV: dict = {}

# ── 应用事件回调 ─────────────────────────────────────────────────────────────

def OnFcsvOpen(*args):
    """
    应用级 OnLoad 事件回调。
    策略（全程主线程，无子线程调 UNO）：
      1. 第一次触发（.fcsv）：restore → 存映射 → 关闭原文档 → os.startfile(tmp.fods)
      2. 第二次触发（tmp.fods）：从映射取 fcsv_path → 设文档属性和标题
    """
    try:
        event = args[0] if args else None
        if event is None:
            return
        doc = event.Source
        if doc is None:
            return

        url = ''
        try:
            url = doc.getURL()
        except Exception:
            return

        _log(f'OnFcsvOpen: url={url}')
        url_lower = url.lower()

        # ── 第二次触发：tmp fods 打开，设文档属性 ────────────────────────────
        if 'fcsv_restore_' in url_lower and url_lower.endswith('.fods'):
            sys_path = _path_from_url(url).lower()
            origin = _PENDING_FCSV.pop(sys_path, None)
            _log(f'OnFcsvOpen: fods origin={origin!r}')
            if origin:
                try:
                    _set_doc_prop(doc, 'FcsvOriginalPath', origin)
                    doc.setTitle(f'{Path(origin).name} [fcsv]')
                    _log('OnFcsvOpen: doc props set OK')
                except Exception as e:
                    _log(f'OnFcsvOpen: set props failed: {e}')
            return

        if not url_lower.endswith('.fcsv'):
            return

        fcsv_path = _path_from_url(url)
        _log(f'OnFcsvOpen: fcsv_path={fcsv_path!r}')

        # ── 步骤1：restore（纯 Python，主线程，不调 UNO）─────────────────────
        try:
            import fods_lxml
        except ImportError as e:
            _log(f'OnFcsvOpen: ImportError fods_lxml: {e}')
            _msgbox(f'无法导入 fods_lxml：{e}', kind=3)
            return

        tmp_fd, tmp_fods = tempfile.mkstemp(suffix='.fods', prefix='fcsv_restore_')
        os.close(tmp_fd)
        _log(f'OnFcsvOpen: tmp_fods={tmp_fods!r}')

        try:
            fods_lxml.restore(fcsv_path, tmp_fods)
            _log('OnFcsvOpen: restore OK')
        except Exception as e:
            _log(f'OnFcsvOpen: restore failed: {e}\n{traceback.format_exc()}')
            _msgbox(f'restore 失败：\n{e}', kind=3)
            try: os.unlink(tmp_fods)
            except Exception: pass
            return

        # 存映射，等 fods 打开后设属性
        _PENDING_FCSV[tmp_fods.lower()] = fcsv_path
        _log('OnFcsvOpen: pending registered')

        # ── 步骤2：关闭原始文档 ───────────────────────────────────────────────
        try:
            doc.setModified(False)
            doc.close(False)
            _log('OnFcsvOpen: original doc closed')
        except Exception as _ce:
            _log(f'OnFcsvOpen: close ignored: {_ce}')

        # ── 步骤3：os.startfile 让系统用 LO 打开 tmp.fods（不调 UNO，不死锁）
        _log(f'OnFcsvOpen: os.startfile {tmp_fods!r}')
        try:
            os.startfile(tmp_fods)
            _log('OnFcsvOpen: startfile sent')
        except Exception as e:
            _log(f'OnFcsvOpen: startfile failed: {e}')
            _msgbox(f'打开 fods 失败：\n{e}', kind=3)

    except Exception as e:
        _log(f'OnFcsvOpen outer error: {e}\n{traceback.format_exc()}')


def OnFcsvSave(*args):
    """
    应用级 Document is going to be saved 事件回调。
    只处理有 FcsvOriginalPath 属性的文档。
    """
    try:
        event = args[0] if args else None
        if event is None:
            return
        doc = event.Source
        if doc is None:
            return

        fcsv_path = _get_doc_prop(doc, 'FcsvOriginalPath')
        _log(f'OnFcsvSave: fcsv_path={fcsv_path!r}')
        if not fcsv_path:
            return

        # 取消 LO 默认保存行为
        try:
            event.cancel = True
        except Exception:
            pass

        SaveFcsv()
    except Exception as e:
        _log(f'OnFcsvSave error: {e}\n{traceback.format_exc()}')


# ── 另存为 fcsv ──────────────────────────────────────────────────────────────

def NewFcsv(*args):
    """
    把当前文档另存为 .fcsv 并绑定。
    弹出保存对话框，用户选定路径后：
      1. 把当前文档 export 成临时 fods
      2. fods_lxml.parse() + export() 写出 .fcsv
      3. 绑定 FcsvOriginalPath，更新标题
    """
    try:
        import fods_lxml
    except ImportError as e:
        _msgbox(f'无法导入 fods_lxml：{e}', kind=3)
        return

    ctx  = _ctx()
    smgr = ctx.ServiceManager

    # 取当前文档
    desktop = smgr.createInstanceWithContext('com.sun.star.frame.Desktop', ctx)
    doc = desktop.getCurrentComponent()
    if doc is None:
        _msgbox('没有打开的文档。', kind=2)
        return

    # 弹出保存对话框（FileSave 模式，按钮显示"保存"）
    from com.sun.star.ui.dialogs.TemplateDescription import FILESAVE_SIMPLE
    fp = smgr.createInstanceWithContext('com.sun.star.ui.dialogs.FilePicker', ctx)
    fp.initialize((FILESAVE_SIMPLE,))
    fp.appendFilter('FCSV Files (*.fcsv)', '*.fcsv')
    fp.appendFilter('All Files (*.*)', '*.*')
    fp.setCurrentFilter('FCSV Files (*.fcsv)')

    # 预填文件名（去掉扩展名 + .fcsv）
    try:
        cur_url = doc.getURL()
        if cur_url:
            cur_name = Path(_path_from_url(cur_url)).stem + '.fcsv'
            fp.setDefaultName(cur_name)
    except Exception:
        pass

    if fp.execute() != 1:
        return
    files = fp.getSelectedFiles()
    if not files:
        return

    fcsv_path = _path_from_url(files[0])
    # 确保扩展名
    if not fcsv_path.lower().endswith('.fcsv'):
        fcsv_path += '.fcsv'
    _log(f'NewFcsv: fcsv_path={fcsv_path!r}')

    # 检查当前文档是否是 Calc 表格
    try:
        doc.getSheets()  # SpreadsheetDocument 才有这个方法
    except Exception:
        _msgbox('当前文档不是表格文件，无法另存为 fcsv。\n请先打开或新建一个 Calc 表格。', kind=2)
        return

    # export 当前文档为临时 fods（FilterFlags=0x20 = 静默，不弹格式确认框）
    tmp_fd, tmp_fods = tempfile.mkstemp(suffix='.fods', prefix='fcsv_save_')
    os.close(tmp_fd)

    try:
        doc.storeToURL(_url_from_path(tmp_fods), (
            _prop('FilterName', 'OpenDocument Spreadsheet Flat XML'),
            _prop('FilterFlags', 0x20),
            _prop('OverwriteWarning', False),
        ))
        _log('NewFcsv: storeToURL OK')
    except Exception as e:
        _log(f'NewFcsv: storeToURL failed: {e}')
        _msgbox(f'导出 fods 失败：\n{e}', kind=3)
        try: os.unlink(tmp_fods)
        except Exception: pass
        return

    # parse fods → fcsv
    try:
        fo_doc = fods_lxml.parse(tmp_fods)
        fods_lxml.export(fo_doc, fcsv_path)
        _log('NewFcsv: export OK')
    except Exception as e:
        _log(f'NewFcsv: export failed: {e}\n{traceback.format_exc()}')
        _msgbox(f'导出 fcsv 失败：\n{e}', kind=3)
        try: os.unlink(tmp_fods)
        except Exception: pass
        return


    # 删除临时 fods
    try: os.unlink(tmp_fods)
    except Exception: pass

    # 关闭原文档
    try:
        doc.setModified(False)
        doc.close(False)
        _log('NewFcsv: original doc closed')
    except Exception as _ce:
        _log(f'NewFcsv: close ignored: {_ce}')

    # 直接打开 fcsv 文件，OnFcsvOpen 会自动处理
    _log(f'NewFcsv: os.startfile {fcsv_path!r}')
    try:
        os.startfile(fcsv_path)
        _log(f'NewFcsv: done → {fcsv_path}')
    except Exception as e:
        _log(f'NewFcsv: startfile failed: {e}')
        _msgbox(f'打开文件失败：\n{e}', kind=3)




# ── 扩展初始化：注册全局事件监听器 ─────────────────────────────────────────

_EVENT_LISTENER = None

class _FcsvDocumentEventListener(unohelper.Base, XDocumentEventListener):
    """文档事件监听器"""
    def notifyDocumentEvent(self, name, source, args):
        _log(f'DocumentEventListener: {name}')
        if name == 'OnLoad':
            # 创建一个事件对象
            class _Event:
                pass
            ev = _Event()
            ev.Source = source
            OnFcsvOpen(ev)
        elif name in ('OnSave', 'OnSaveDoc', 'OnSaveAsDoc'):
            class _Event:
                pass
            ev = _Event()
            ev.Source = source
            OnFcsvSave(ev)

    def disposing(self, source):
        pass


def RegisterEvents(*args):
    """注册全局事件监听器"""
    global _EVENT_LISTENER
    if _EVENT_LISTENER is not None:
        _msgbox('事件监听器已注册。', kind=1)
        return

    try:
        ctx = _ctx()
        smgr = ctx.ServiceManager

        # 获取全局事件广播器
        broadcaster = smgr.createInstanceWithContext(
            'com.sun.star.frame.GlobalEventBroadcaster', ctx)

        _EVENT_LISTENER = _FcsvDocumentEventListener()
        broadcaster.addDocumentEventListener(_EVENT_LISTENER)

        _log('RegisterEvents: OK')
        _msgbox('全局事件监听器已注册！\n\n现在可以：\n- 双击 .fcsv 文件打开\n- Ctrl+S 自动保存', kind=1)

    except Exception as e:
        _log(f'RegisterEvents failed: {e}\n{traceback.format_exc()}')
        _msgbox(f'注册失败：\n{e}', kind=3)


# ── 供 LibreOffice 宏菜单发现的导出列表 ─────────────────────────────────────
g_exportedScripts = (OpenFcsv, SaveFcsv, NewFcsv, RegisterEvents, OnFcsvOpen, OnFcsvSave)
