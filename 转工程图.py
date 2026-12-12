# -*- coding: utf-8 -*-
r"""
批量转工程图工具  v1.3
=====================
把 SLDPRT / STEP(.stp) 零件批量变成「带 GB 图框 + 4 视图 + 尺寸 + 孔标注」的工程图，
同时导出同名 PDF。

用法：
  双击 一键转工程图.bat            （处理 输入\ 文件夹里所有零件）
  或命令行： python 转工程图.py --input "目录" --output "目录"

依赖：SolidWorks（已安装即可，脚本会自动启动）、python + pywin32
"""

import argparse
import os
import sys
import time
import traceback

try:
    import pythoncom
    import win32com.client as win32
    from win32com.client import VARIANT, dynamic
except ImportError:
    print('缺少 pywin32，请先执行：  python -m pip install pywin32')
    sys.exit(1)

# ---------------------------------------------------------------- 配置
HERE = os.path.dirname(os.path.abspath(__file__))
DEFAULT_TPL = os.path.join(HERE, '模板', 'gb_frame_predef.drwdot')
DEFAULT_IN = os.path.join(HERE, '输入')
DEFAULT_OUT = os.path.join(HERE, '输出')
def find_sw_exe():
    """自动定位 sldworks.exe：环境变量 SLDWORKS_EXE → 注册表 → 常见安装目录。"""
    env = os.environ.get('SLDWORKS_EXE', '').strip('"')
    if env and os.path.isfile(env):
        return env
    try:
        import winreg
        for root in (winreg.HKEY_LOCAL_MACHINE, winreg.HKEY_CURRENT_USER):
            for base in (r'SOFTWARE\SolidWorks', r'SOFTWARE\WOW6432Node\SolidWorks'):
                try:
                    k = winreg.OpenKey(root, base)
                except OSError:
                    continue
                try:
                    for i in range(winreg.QueryInfoKey(k)[0]):
                        name = winreg.EnumKey(k, i)
                        if not name.upper().startswith('SOLIDWORKS'):
                            continue
                        for sub in ('Setup\\SolidWorks Folder', 'Setup'):
                            try:
                                s = winreg.OpenKey(k, name + '\\' + sub)
                                folder = winreg.QueryValueEx(s, 'SolidWorks Folder')[0]
                                exe = os.path.join(folder, 'sldworks.exe')
                                if os.path.isfile(exe):
                                    return exe
                            except OSError:
                                continue
                finally:
                    k.Close()
    except ImportError:
        pass
    import glob as _glob
    for drive in ('C:\\', 'D:\\', 'E:\\'):
        for pat in ('Program Files\\SOLIDWORKS Corp\\SOLIDWORKS\\sldworks.exe',
                    'Program Files\\SolidWorks Corp\\SolidWorks\\sldworks.exe',
                    'SW*\\SOLIDWORKS Corp\\SOLIDWORKS\\sldworks.exe'):
            hits = sorted(_glob.glob(drive + pat))
            if hits:
                return hits[-1]
    return ''


SW_EXE = find_sw_exe()

PART_EXT = {'.sldprt'}
NEUTRAL_EXT = {'.step', '.stp', '.igs', '.iges', '.x_t', '.x_b', '.sat'}

# 图纸区域（米）。A4 0.297 x 0.21，标题栏在右下角。
FRAME = (0.026, 0.054, 0.276, 0.197)
# 4 个视图槽（左-下 到 右-上）：前视 / 上视 / 右视 / 等轴测
SLOTS = (
    (0.026, 0.1255, 0.150, 0.197),   # 前视  左上
    (0.026, 0.054, 0.150, 0.1255),   # 上视  左下
    (0.150, 0.1255, 0.276, 0.197),   # 右视  右上
    (0.150, 0.054, 0.276, 0.1255),   # 等轴测 右下
)
STD_SCALES = [1/50.0, 1/20.0, 1/10.0, 1/5.0, 1/4.0, 1/3.0, 1/2.0,
              1.0, 2.0, 3.0, 4.0, 5.0, 10.0]
TITLE_BLOCK = (0.104, 0.0, 0.297, 0.053)   # 标题栏禁区 x1,y1,x2,y2
TITLE_NAME_XY = (0.2666, 0.0363)           # 标题栏「图样名称」格中心（米）

# swInsertAnnotation_e 位掩码：模型尺寸 + 标记尺寸 + 孔向导轮廓 + 孔向导定位 + 孔标注
ANN_FLAGS = 8 | 32768 | 65536 | 131072 | 1048576
SW_DOC_PART = 1
SW_DOC_DRAWING = 3


# ---------------------------------------------------------------- 工具函数
def log(msg, fh=None):
    line = '[%s] %s' % (time.strftime('%H:%M:%S'), msg)
    print(line, flush=True)
    if fh:
        fh.write(line + '\n')
        fh.flush()


SW_APP = None


def connect_sw():
    """连接正在运行的 SolidWorks，没有就启动一个。"""
    try:
        return win32.GetActiveObject('SldWorks.Application')
    except Exception:
        pass
    exe = SW_EXE if (SW_EXE and os.path.isfile(SW_EXE)) else 'sldworks.exe'
    import subprocess
    try:
        subprocess.Popen([exe])
    except OSError:
        raise RuntimeError('找不到 sldworks.exe，请先手动打开 SolidWorks，'
                           '或用环境变量 SLDWORKS_EXE 指定完整路径')
    for _ in range(60):
        time.sleep(3)
        try:
            return win32.GetActiveObject('SldWorks.Application')
        except Exception:
            continue
    raise RuntimeError('SolidWorks 启动失败，请手动打开 SolidWorks 后重试')


def _sw_pid():
    """当前 sldworks.exe 的进程号，没有就 None。"""
    import subprocess
    try:
        out = subprocess.run(['tasklist', '/FI', 'IMAGENAME eq sldworks.exe',
                              '/FO', 'CSV', '/NH'], capture_output=True, text=True,
                             timeout=30).stdout or ''
    except Exception:
        return None
    import csv, io
    for row in csv.reader(io.StringIO(out)):
        if len(row) >= 2 and row[0].lower() == 'sldworks.exe':
            try:
                return int(row[1])
            except ValueError:
                continue
    return None


def _pid_alive(pid):
    """进程还在跑吗（不依赖 COM，SolidWorks 卡死/崩溃时也能判断）。"""
    import ctypes
    if not pid:
        return False
    k32 = ctypes.windll.kernel32
    h = k32.OpenProcess(0x1000, False, int(pid))       # PROCESS_QUERY_LIMITED_INFORMATION
    if not h:
        return False
    try:
        code = ctypes.c_ulong()
        if not k32.GetExitCodeProcess(h, ctypes.byref(code)):
            return False
        return code.value == 259                        # STILL_ACTIVE
    finally:
        k32.CloseHandle(h)


def _rpc_dead(err):
    """异常是不是「SolidWorks 进程没了」（COM 报 RPC 服务器不可用 / 调用被拒）。"""
    if isinstance(err, OSError) and getattr(err, 'winerror', None) in (-2147023174, -2147023170):
        return True
    s = repr(err)
    return ('RPC 服务器不可用' in s or 'RPC server is unavailable' in s
            or '-2147023174' in s or '调用被拒绝' in s or '-2147023170' in s)


def restart_sw():
    """结束残留的 SolidWorks 进程并重新启动，返回 (app, pid)。"""
    import subprocess
    try:
        subprocess.run(['taskkill', '/F', '/IM', 'sldworks.exe'],
                       capture_output=True, timeout=60)
    except Exception:
        pass
    for _ in range(30):
        if _sw_pid() is None:
            break
        time.sleep(1)
    exe = SW_EXE if (SW_EXE and os.path.isfile(SW_EXE)) else 'sldworks.exe'
    try:
        subprocess.Popen([exe])
    except OSError:
        raise RuntimeError('找不到 sldworks.exe，请手动打开 SolidWorks')
    # 注意：ISldWorks 没有 GetTitle 之类的轻量属性，别在这里做「探测性调用」，
    # 一旦属性名不存在就会一直被 except 吃掉，白等 4 分钟。
    for _ in range(80):
        time.sleep(3)
        try:
            app = win32.GetActiveObject('SldWorks.Application')
        except Exception:
            continue
        time.sleep(2)                        # 让它把启动画面/对话框走完
        return app, _sw_pid()
    raise RuntimeError('SolidWorks 重启失败（等了 4 分钟仍未注册到 COM）')


def _cleanup_partial(app, out_dir, stem):
    """清掉这一件留下的半成品文档（绝不误关用户自己的文档）。"""
    try:
        ad = app.ActiveDoc
        if ad is not None:
            p = ad.GetPathName or ''
            if p and os.path.abspath(p).lower().startswith(os.path.abspath(out_dir).lower()):
                app.CloseDoc(p)
    except Exception:
        pass
    try:
        for d in (app.GetDocuments() or ()):
            md = dynamic.DumbDispatch(d, 'IModelDoc2')
            t = md.GetTitle or ''
            if not (md.GetPathName or '') and t.lower().startswith(stem.lower()):
                app.CloseDoc(t)
    except Exception:
        pass


def views_of(dd):
    """返回图纸里的全部视图（第 1 个是图纸本身，Type=1；其余 Type=7）。"""
    res = []
    for _ in range(10):
        try:
            raw = dd.GetViews
            break
        except AttributeError:
            # 两个进程同时驱动同一个 SolidWorks 时 ActiveDoc 会瞬时错乱，等一下重试
            time.sleep(1.0)
            dd = SW_APP.ActiveDoc
            if dd is None:
                raise RuntimeError('SolidWorks 当前没有活动文档（是否还有另一个转换进程在跑？）')
    else:
        raise RuntimeError('取不到图纸视图（SolidWorks 忙或被其它程序占用）')
    inner = raw[0] if (len(raw) == 1 and isinstance(raw[0], tuple)) else raw
    for it in inner:
        try:
            res.append(dynamic.DumbDispatch(it, 'IView'))
        except Exception:
            pass
    return res


def named_views(dd):
    return [v for v in views_of(dd) if v.Type == 7]


def vbox(v):
    o = v.GetOutline
    return (float(o[0]), float(o[1]), float(o[2]), float(o[3]))


def snap_scale(target):
    best = STD_SCALES[0]
    for s in STD_SCALES:
        if s <= target * 1.0001:
            best = s
    return best


def layout_views(dd, logf=None):
    """把 4 个视图等比缩放到各自槽位并居中。"""
    vs = named_views(dd)
    if len(vs) < 4:
        log('  警告：视图数不是 4（实际 %d），跳过排版' % len(vs), logf)
        return
    vs = vs[:4]
    fac = 1e9
    for v, slot in zip(vs, SLOTS):
        x1, y1, x2, y2 = vbox(v)
        w = max(x2 - x1, 1e-4)
        h = max(y2 - y1, 1e-4)
        fac = min(fac, (slot[2] - slot[0]) / w, (slot[3] - slot[1]) / h)
    cur = float(vs[0].ScaleDecimal)
    target = snap_scale(cur * fac * 0.92)
    if abs(target - cur) > 1e-9:
        for v in vs:
            try:
                v.ScaleDecimal = target
            except Exception:
                pass
        try:
            dd.EditRebuild3
        except Exception:
            pass
        log('  视图比例 -> %s' % fmt_scale(target), logf)
    for v, slot in zip(vs, SLOTS):
        try:
            x1, y1, x2, y2 = vbox(v)
            cx, cy = (x1 + x2) / 2.0, (y1 + y2) / 2.0
            tx, ty = (slot[0] + slot[2]) / 2.0, (slot[1] + slot[3]) / 2.0
            v.Position = VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8,
                                 [cx + (tx - cx), cy + (ty - cy)])
        except Exception as e:
            log('  视图居中失败：%r' % (e,), logf)
    try:
        dd.EditRebuild3
    except Exception:
        pass


def fmt_scale(s):
    if s >= 1:
        return '%d:1' % int(round(s)) if abs(s - round(s)) < 1e-6 else '%.2f:1' % s
    return '1:%d' % int(round(1.0 / s)) if abs(1.0 / s - round(1.0 / s)) < 1e-6 else '1:%.2f' % (1.0 / s)


def collect_annotations(dd):
    out = []
    for v in named_views(dd):
        try:
            raw = v.GetAnnotations
        except Exception:
            continue
        for it in raw or ():
            try:
                a = dynamic.DumbDispatch(it, 'IAnnotation')
                p = a.GetPosition
                if p is None:
                    continue
                out.append((a, float(p[0]), float(p[1]), float(p[2])))
            except Exception:
                continue
    return out


def sheet_notes(dd):
    """图纸（sheet）上的注释：返回 [(IAnnotation, INote, x, y), ...]"""
    out = []
    try:
        raw = dd.GetViews
    except Exception:
        return out
    inner = raw[0] if (len(raw) == 1 and isinstance(raw[0], tuple)) else raw
    if not inner:
        return out
    try:
        sheet = dynamic.DumbDispatch(inner[0], 'IView')
    except Exception:
        return out
    try:
        anns = sheet.GetAnnotations or ()
    except Exception:
        return out
    for it in anns:
        try:
            a = dynamic.DumbDispatch(it, 'IAnnotation')
            p = a.GetPosition
            if p is None:
                continue
            spec = a.GetSpecificAnnotation
            if spec is None:
                continue
            n = dynamic.DumbDispatch(spec, 'INote')
            out.append((a, n, float(p[0]), float(p[1])))
        except Exception:
            continue
    return out


def scale_text(s):
    """把视图比例实数转成 '1:2' / '2:1' 这样的文字。"""
    from fractions import Fraction
    if not s or s <= 0:
        return '1:1'
    if s >= 1:
        n = Fraction(s).limit_denominator(50)
        return '%d:%d' % (n.numerator, n.denominator) if n.denominator != 1 else '%d:1' % n.numerator
    n = Fraction(1.0 / s).limit_denominator(50)
    return '1:%d' % round(float(n))


def wrap_name(name, limit=13):
    """名字太长就在 '-' 处折成两行，避免溢出「图样名称」格。"""
    if len(name) <= limit:
        return name
    cuts = [i for i, c in enumerate(name) if c in '-－_']
    if not cuts:
        return name
    best = min(cuts, key=lambda k: max(k + 1, len(name) - k - 1))
    a = name[:best + 1]
    b = name[best + 1:]
    if not a or not b:
        return name
    return a + '\n' + b


def set_title(dd, name, logf=None):
    """把标题栏「图样名称」填成零件名（模板里是占位文字 '“图样名称”'）。"""
    notes = sheet_notes(dd)
    hit = False
    for _a, n, x, y in notes:
        if abs(x - TITLE_NAME_XY[0]) < 0.008 and abs(y - TITLE_NAME_XY[1]) < 0.006:
            try:
                n.SetText(wrap_name(name))
                hit = True
            except Exception as e:
                log('  标题栏写入失败：%r' % (e,), logf)
            break
    if not hit:
        for _a, n, _x, _y in notes:
            try:
                t = n.GetText or ''
            except Exception:
                t = ''
            if '图样名称' in t:
                try:
                    n.SetText(name)
                    hit = True
                except Exception:
                    pass
                break
    if hit:
        log('  标题栏：图样名称 -> %s' % name, logf)
    else:
        log('  警告：没找到标题栏「图样名称」格', logf)


def set_scale_note(dd, logf=None):
    """把标题栏「比例」格填成视图的实际比例（模板里是静态文字）。"""
    s = None
    for v in named_views(dd):
        try:
            s = float(v.ScaleDecimal)
            break
        except Exception:
            continue
    if not s:
        return
    txt = scale_text(s)
    for _a, n, x, y in sheet_notes(dd):
        if abs(x - 0.2349) < 0.007 and abs(y - 0.032) < 0.005:
            try:
                n.SetText(txt)
                log('  标题栏：比例 -> %s' % txt, logf)
            except Exception as e:
                log('  比例写入失败：%r' % (e,), logf)
            return


def tidy_annotations(dd, logf=None):
    """把跑出图框 / 压标题栏 / 互相重叠的标注挪回可读位置。"""
    anns = collect_annotations(dd)
    if not anns:
        return 0
    # 内框以内的安全区（标注文字不要压到图框线）
    rx1, ry1, rx2, ry2 = FRAME[0] + 0.005, FRAME[1] + 0.004, FRAME[2] - 0.005, FRAME[3] - 0.007
    tx1, ty1, tx2, ty2 = TITLE_BLOCK
    moved = 0
    for a, x, y, z in anns:
        nx, ny = x, y
        if not (rx1 <= x <= rx2):
            nx = min(max(x, rx1), rx2)
        if not (ry1 <= y <= ry2):
            ny = min(max(y, ry1), ry2)
        if tx1 < nx < tx2 and ny < ty2:
            ny = ty2 + 0.006
        if abs(nx - x) > 1e-6 or abs(ny - y) > 1e-6:
            try:
                a.SetPosition2(nx, ny, z)
                moved += 1
            except Exception:
                pass
    # 成对重叠：同簇标注上下错开
    for _ in range(3):
        pts = [(a, *pp) for a, *pp in ((a, x, y, z) for a, x, y, z in collect_annotations(dd))]
        for i in range(len(pts)):
            a1, x1, y1, z1 = pts[i]
            for j in range(i + 1, len(pts)):
                a2, x2, y2, z2 = pts[j]
                if abs(x1 - x2) < 0.0055 and abs(y1 - y2) < 0.0045:
                    ny = max(y1, y2) + 0.0055
                    if ny > ry2:
                        ny = min(y1, y2) - 0.0055
                    try:
                        a2.SetPosition2(x2, ny, z2)
                        y2 = ny
                        moved += 1
                    except Exception:
                        pass
    if moved:
        log('  标注整理：挪动 %d 处' % moved, logf)
    return moved


# ---------------------------------------------------------------- 文档卫生
def _doc_snapshot(app):
    """记录当前打开的文档标题，用来事后判断哪些是这一轮新开的。"""
    snap = set()
    try:
        for d in (app.GetDocuments() or ()):
            try:
                md = dynamic.DumbDispatch(d, 'IModelDoc2')
                snap.add((md.GetTitle or '').lower())
            except Exception:
                pass
    except Exception:
        pass
    return snap


def _close_new_docs(app, snap):
    """关掉快照之后新出现的文档。

    导入 STEP 后 SaveAs2 有时会把「已改名的副本」丢在内存里（标题是 SLDPRT 名、
    路径为空）。这个残留文档会让后面 InsertModelInPredefinedView 命中的是内存文档而
    不是磁盘文件，工程图保存后视图全部失去关联 —— 打开就是一张空白图纸（v1.0 实测）。
    """
    closed = 0
    try:
        for d in (app.GetDocuments() or ()):
            try:
                md = dynamic.DumbDispatch(d, 'IModelDoc2')
                t = (md.GetTitle or '').lower()
            except Exception:
                continue
            if t and t not in snap:
                try:
                    app.CloseDoc(t)
                    closed += 1
                except Exception:
                    pass
    except Exception:
        pass
    return closed


def _close_orphan_docs(app, stem):
    """关掉「标题是这个零件、但没有任何路径」的残留文档（不动用户正常打开的文件）。"""
    for ext in ('.SLDPRT', '.STEP', '.STP', '.SLDDRW'):
        t = (stem + ext).lower()
        try:
            for d in (app.GetDocuments() or ()):
                md = dynamic.DumbDispatch(d, 'IModelDoc2')
                if (md.GetTitle or '').lower() == t and not (md.GetPathName or ''):
                    app.CloseDoc(md.GetTitle)
        except Exception:
            pass


def _model_less_views(dd, model_path, logf=None):
    """返回完全没有关联模型的视图名 —— 空白图纸就是这些视图。"""
    bad = []
    try:
        vs = named_views(dd)
    except Exception:
        return bad
    want = os.path.normcase(os.path.abspath(model_path)) if model_path else ''
    other = ''
    for v in vs:
        try:
            ref = v.GetReferencedModelName
        except Exception:
            continue          # 读不到就不判，宁放行不误杀
        if not ref:
            bad.append(v.GetName2)
        elif want and os.path.normcase(os.path.abspath(ref)) != want:
            other = ref        # 指向别的路径：同名零件已在 SW 里打开，能用，只是要提醒
    if other and logf:
        log('  注意：这个零件已经开在 SolidWorks 里（%s），图纸引用的是那一份'
            % other, logf)
    return bad


# ---------------------------------------------------------------- 单件流程
def import_neutral(app, src, native_dir, logf=None):
    """STEP/IGES 等中性格式 -> 存成 SLDPRT，返回该 SLDPRT 路径。"""
    before = _doc_snapshot(app)      # 必须在导入之前拍快照，否则认不出导入产生的文档
    data = None
    try:
        data = app.GetImportFileData(src)
    except Exception:
        data = None
    doc = None
    err = 0
    try:
        res = app.LoadFile4(src, 'r', data, 0)
        if isinstance(res, tuple):
            doc, err = res[0], res[1]
        else:
            doc = res
    except Exception as e:
        log('  导入失败：%r' % (e,), logf)
        return None
    if err or doc is None:
        log('  导入失败（错误码 %s）' % err, logf)
        return None
    os.makedirs(native_dir, exist_ok=True)
    stem = os.path.splitext(os.path.basename(src))[0]
    native = os.path.join(native_dir, stem + '.SLDPRT')
    d = app.ActiveDoc
    try:
        if os.path.isfile(native):
            os.remove(native)
    except Exception:
        pass
    try:
        d.SaveAs2(native, 0, False, True)   # 返回值不可靠，用文件是否落盘判断
    except Exception as e:
        log('  SLDPRT 另存失败：%r' % (e,), logf)
    # 关掉这一轮新开的全部文档：STEP 来源的文档标题还是 STEP 名、SaveAs2 之后
    # 还可能留一个「路径为空」的副本，不清干净就会污染下一步建工程图（出空白图）。
    gone = _close_new_docs(app, before)
    for key in (native, src):
        try:
            app.CloseDoc(key)
        except Exception:
            pass
    if gone:
        log('  清理导入残留文档 %d 个' % gone, logf)
    if not os.path.isfile(native):
        return None
    log('  STEP 已转为 %s' % os.path.basename(native), logf)
    return native


def make_drawing(app, model_path, out_dir, tpl, stem, want_pdf=True, logf=None):
    drw = os.path.join(out_dir, stem + '.SLDDRW')
    pdf = os.path.join(out_dir, stem + '.pdf')
    for f in (drw, pdf):
        try:
            if os.path.isfile(f):
                os.remove(f)
        except Exception:
            pass

    # 防御：内存里若还留着这个零件（无路径的残留文档），插视图会命中它而不是
    # 磁盘文件，最后存出来是空白图纸。先清掉。
    _close_orphan_docs(app, stem)

    # ---- 第一步：建图（插预定义视图 + 排版），存盘后关掉。
    # SolidWorks 里「导入模型尺寸」只对已经从磁盘打开的工程图有效，
    # 刚新建还没存盘的图调用 InsertModelAnnotations 是空操作，所以必须分两趟。
    app.NewDocument(tpl, 0, 0, 0)
    dd = app.ActiveDoc
    if dd is None:
        raise RuntimeError('新建工程图失败')
    ok = dd.InsertModelInPredefinedView(model_path)
    try:
        dd.EditRebuild3
    except Exception:
        pass
    if not ok:
        raise RuntimeError('预定义视图插入失败（模板或零件路径有问题）')
    orphan = _model_less_views(dd, model_path, logf)
    if orphan:
        raise RuntimeError('视图没有关联到零件文件（%s），继续做也只会得到空白图纸'
                           % '、'.join(orphan))

    layout_views(dd, logf)

    try:
        dd.SaveAs2(drw, 0, False, True)
    except Exception as e:
        log('  保存异常：%r' % (e,), logf)
    try:
        app.CloseDoc(drw)
    except Exception:
        pass
    if not os.path.isfile(drw):
        raise RuntimeError('保存工程图失败')

    # ---- 第二步：重新打开工程图，导入模型尺寸/孔标注，整理，导出 PDF
    m, err, _w = app.OpenDoc6(drw, SW_DOC_DRAWING, 1, '', 0, 0)
    if m is None:
        raise RuntimeError('重新打开工程图失败（错误码 %s）' % err)
    dd = app.ActiveDoc
    try:
        dd.InsertModelAnnotations4(0, ANN_FLAGS, True, False, False, False, False, False)
        dd.EditRebuild3
    except Exception as e:
        log('  标注导入异常：%r' % (e,), logf)
    time.sleep(0.5)

    tidy_annotations(dd, logf)
    set_title(dd, stem, logf)
    set_scale_note(dd, logf)

    try:
        dd.SaveAs2(drw, 0, False, True)
    except Exception as e:
        log('  保存异常：%r' % (e,), logf)
    log('  OK -> %s' % os.path.basename(drw), logf)
    if want_pdf:
        try:
            dd.SaveAs2(pdf, 0, True, False)
        except Exception as e:
            log('  PDF 导出失败：%r' % (e,), logf)
        if os.path.isfile(pdf):
            log('  PDF -> %s' % os.path.basename(pdf), logf)
    app.CloseDoc(drw)
    return drw


# ---------------------------------------------------------------- 主流程
def main():
    ap = argparse.ArgumentParser(description='批量把零件转成工程图 + PDF')
    ap.add_argument('--input', default=DEFAULT_IN, help='零件所在文件夹（默认 输入\\）')
    ap.add_argument('--output', default=DEFAULT_OUT, help='工程图输出文件夹（默认 输出\\）')
    ap.add_argument('--template', default=DEFAULT_TPL, help='带预定义视图的 .drwdot 模板')
    ap.add_argument('--no-pdf', action='store_true', help='只出工程图，不导出 PDF')
    ap.add_argument('--only', default='', help='只处理文件名包含该字符串的零件')
    ap.add_argument('--skip-existing', action='store_true',
                    help='已经出过工程图的零件跳过（批次中断后接着跑用）')
    ap.add_argument('--restart-every', type=int, default=8,
                    help='每成功 N 件重启一次 SolidWorks 清理状态（0=不重启，默认 8）')
    args = ap.parse_args()

    if not os.path.isfile(args.template):
        print('找不到模板：%s' % args.template)
        return 2
    os.makedirs(args.input, exist_ok=True)
    os.makedirs(args.output, exist_ok=True)
    log_path = os.path.join(args.output, '转换日志.txt')
    fh = open(log_path, 'a', encoding='utf-8')
    log('=' * 60, fh)

    files = []
    for root, _dirs, names in os.walk(args.input):
        for n in names:
            ext = os.path.splitext(n)[1].lower()
            if ext in PART_EXT or ext in NEUTRAL_EXT:
                if n.startswith('~$'):
                    continue
                p = os.path.join(root, n)
                if args.only and args.only not in n:
                    continue
                files.append(p)
    files.sort()
    log('待处理 %d 个零件' % len(files), fh)
    if not files:
        log('输入文件夹里没有 SLDPRT / STEP 文件', fh)
        return 1

    # 单实例锁：两个转换进程同时驱动一个 SolidWorks 会互相抢文档
    lock = os.path.join(args.output, '转换中.lock')
    try:
        if os.path.isfile(lock):
            stale = True
            try:
                old_pid = int(open(lock).read().strip() or 0)
            except Exception:
                old_pid = 0
            if old_pid:
                try:
                    os.kill(old_pid, 0)   # 进程还活着
                    stale = False
                except OSError:
                    stale = True
            if stale:
                os.remove(lock)
        fd = os.open(lock, os.O_CREAT | os.O_EXCL | os.O_WRONLY)
        os.write(fd, str(os.getpid()).encode())
        os.close(fd)
    except FileExistsError:
        log('已经有一个转换进程在运行（%s）' % lock, fh)
        print('已经有一个转换进程在运行，等它跑完再来。')
        return 4

    global SW_APP
    SW_APP = connect_sw()
    app = SW_APP
    sw_pid = _sw_pid()
    native_dir = os.path.join(args.output, 'STEP转零件')
    done, fail, skipped = 0, [], 0
    last_restart_at = 0
    retries = 2          # 单件最多重试 2 次（SolidWorks 崩溃也算一次）
    for i, src in enumerate(files, 1):
        stem = os.path.splitext(os.path.basename(src))[0]
        drw = os.path.join(args.output, stem + '.SLDDRW')
        pdf = os.path.join(args.output, stem + '.pdf')
        if args.skip_existing and os.path.isfile(drw) and (args.no_pdf or os.path.isfile(pdf)):
            log('[%d/%d] %s  已经生成过，跳过' % (i, len(files), os.path.basename(src)), fh)
            skipped += 1
            continue
        log('[%d/%d] %s' % (i, len(files), os.path.basename(src)), fh)
        attempt = 0
        while True:
            attempt += 1
            if sw_pid and not _pid_alive(sw_pid):
                log('  SolidWorks 进程已经不在了，先重启', fh)
                try:
                    app, sw_pid = restart_sw()
                except Exception as e:
                    log('  重启失败：%r' % (e,), fh)
                    fail.append((os.path.basename(src), repr(e)))
                    break
            try:
                ext = os.path.splitext(src)[1].lower()
                if ext in NEUTRAL_EXT:
                    model = import_neutral(app, src, native_dir, fh)
                    if not model:
                        raise RuntimeError('中性格式导入失败')
                    log('  提示：STEP 件没有建模特征，只能出视图/图框，'
                        '尺寸和孔标注需要手工补（要自动标注请直接放 SLDPRT）', fh)
                else:
                    model = src
                make_drawing(app, model, args.output, args.template, stem,
                             want_pdf=not args.no_pdf, logf=fh)
                done += 1
                break
            except Exception as e:
                dead = _rpc_dead(e)
                log('  %s：%r' % ('SolidWorks 崩溃了' if dead else '失败', e), fh)
                _cleanup_partial(app, args.output, stem)
                # 这一件写出来的文件可能是坏的（SolidWorks 崩在写入/打开时），重来先删掉
                for f in (drw, pdf):
                    try:
                        os.remove(f)
                    except OSError:
                        pass
                if attempt <= retries:
                    if dead:
                        log('  重启 SolidWorks 后重试这一件（第 %d 次重试）' % attempt, fh)
                        try:
                            app, sw_pid = restart_sw()
                        except Exception as e2:
                            log('  重启失败：%r' % (e2,), fh)
                            fail.append((os.path.basename(src), repr(e)))
                            break
                    else:
                        log('  重试第 %d 次' % attempt, fh)
                    continue
                fail.append((os.path.basename(src), repr(e)))
                break
        if (args.restart_every and done and done % args.restart_every == 0
                and done != last_restart_at):
            last_restart_at = done
            log('  已连续处理 %d 件，重启 SolidWorks 清理状态' % done, fh)
            try:
                app, sw_pid = restart_sw()
            except Exception as e:
                log('  重启失败：%r' % (e,), fh)
    log('-' * 60, fh)
    log('完成 %d / %d%s' % (done, len(files), ('（跳过 %d 个已完成的）' % skipped) if skipped else ''), fh)
    for n, e in fail:
        log('  失败：%s  (%s)' % (n, e), fh)
    log('输出目录：%s' % args.output, fh)
    try:
        os.remove(lock)
    except Exception:
        pass
    return 0 if not fail else 3


if __name__ == '__main__':
    sys.exit(main())
