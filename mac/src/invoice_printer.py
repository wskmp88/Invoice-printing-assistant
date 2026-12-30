# -*- coding: utf-8 -*-
"""
发票打印助手
============
把报销 Excel 里嵌入的发票 / 采购凭证图片自动提取出来, 按订单分组,
勾选后自动排版并直接发送到打印机, 节省纸张。

排版模式: 单面 / 双面  ×  整页(每页1张) / 二分之一(每页2张) / 四分之一(每页4张)
双面打印为长边翻页(书本式), 需要打印机支持自动双面。

用法:  python invoice_printer.py
"""

import io
import ctypes
import math
import json
import base64
import hashlib
import os
import random
import re
import shutil
import subprocess
import sys
import tempfile
import time
import zipfile
import posixpath
import threading
import traceback
from dataclasses import dataclass
from xml.etree import ElementTree as ET

import tkinter as tk
from tkinter import ttk, filedialog, messagebox, simpledialog

from PIL import Image, ImageDraw, ImageFont, ImageTk

try:
    import openpyxl
    HAS_OPENPYXL = True
except ImportError:
    HAS_OPENPYXL = False

try:
    import pypdfium2
    HAS_PDFIUM = True
except ImportError:
    HAS_PDFIUM = False

try:
    from pillow_heif import register_heif_opener
    register_heif_opener()                       # HEIC/HEIF(iPhone 照片)
    try:                                         # 旧版 Pillow 无原生 AVIF 时补上
        from pillow_heif import register_avif_opener
        register_avif_opener()
    except Exception:
        pass
    HAS_HEIF = True
except Exception:
    HAS_HEIF = False

try:
    from tkinterdnd2 import DND_FILES, TkinterDnD
    HAS_DND = True
except Exception:
    DND_FILES = None
    TkinterDnD = None
    HAS_DND = False

DND_LOG_FILE = os.path.join(tempfile.gettempdir(), '发票打印助手_拖放日志.txt')

# 平台标识: Windows 全功能; macOS 走 CUPS 打印 + 系统 Vision OCR, 剪贴板/COM 能力受限
IS_MAC = (sys.platform == 'darwin')
IS_WIN = (os.name == 'nt')


def _cups_tool(name):
    """macOS 的 CUPS 命令行工具路径(图形界面程序的 PATH 可能不含 /usr/bin)"""
    return shutil.which(name) or '/usr/bin/' + name


def _cups_env():
    """调 CUPS 命令行工具时的环境变量: 强制输出英文提示文字。

    macOS 的 CUPS 工具按「系统语言」输出, 认的语言变量只有 LANG, 而且必须同时有
    SOFTWARE 这个变量才生效。从访达/程序坞启动的程序里这两个变量都没有, 于是中文
    系统下 `lpstat -p` 每行是「打印机XXX闲置，启用时间始于…」(措辞随系统版本不同,
    名称前后连空格都没有)而不是「printer XXX is idle. …」——v4.3 及以前的 Mac 版只认
    英文行首, 结果一台打印机都列不出来(英文系统的打包机上测不出来)。"""
    env = dict(os.environ)
    env.update(SOFTWARE='invoice-printer', LANG='C', LC_ALL='C', LC_MESSAGES='C')
    return env


def _cups_run(args, timeout=15):
    """跑一个 CUPS 工具(英文输出), 返回 CompletedProcess; 出错直接抛给调用方"""
    return subprocess.run([_cups_tool(args[0])] + list(args[1:]),
                          capture_output=True, text=True, encoding='utf-8',
                          errors='replace', timeout=timeout, env=_cups_env())


def _dnd_log(msg):
    """拖放诊断日志: 记录注册/收包/解析全过程, 拖放无反应时供远程排查"""
    try:
        with open(DND_LOG_FILE, 'a', encoding='utf-8') as f:
            f.write(time.strftime('[%m-%d %H:%M:%S] ') + msg + '\n')
    except Exception:
        pass


def _clipboard_files():
    """读剪贴板中的文件列表(CF_HDROP), 供 Ctrl+V 导入"""
    out = []
    if IS_MAC:
        return out        # mac 版暂不支持文件粘贴(拖入可用)
    try:
        u32, s32 = ctypes.windll.user32, ctypes.windll.shell32
        CF_HDROP = 15
        # 64 位句柄必须显式声明原型: 默认 c_int 会把大句柄符号扩展成非法指针
        u32.IsClipboardFormatAvailable.argtypes = [ctypes.c_uint]
        u32.OpenClipboard.argtypes = [ctypes.c_void_p]
        u32.GetClipboardData.argtypes = [ctypes.c_uint]
        u32.GetClipboardData.restype = ctypes.c_void_p
        s32.DragQueryFileW.argtypes = [ctypes.c_void_p, ctypes.c_uint,
                                       ctypes.c_wchar_p, ctypes.c_uint]
        if not u32.IsClipboardFormatAvailable(CF_HDROP):
            return out
        opened = False
        for _ in range(4):            # 剪贴板可能被其他程序短暂占用, 重试
            if u32.OpenClipboard(None):
                opened = True
                break
            time.sleep(0.03)
        if not opened:
            return out
        try:
            h = u32.GetClipboardData(CF_HDROP)
            if not h:
                return out
            n = s32.DragQueryFileW(h, 0xFFFFFFFF, None, 0)
            buf = ctypes.create_unicode_buffer(260)
            for i in range(n):
                if s32.DragQueryFileW(h, i, buf, 260):
                    out.append(buf.value)
        finally:
            u32.CloseClipboard()
    except Exception as ex:
        _dnd_log('剪贴板读取失败: %r' % ex)
    return out

APP_TITLE = '发票打印助手'
APP_VERSION = 'v4.4'
PRINT_DPI = 300    # 送打印机时页面渲染精度
PDF_DPI = 200      # 导出 PDF 的精度(体积/清晰度折中)
PREVIEW_DPI = 60   # 预览窗口精度

PAPERS_MM = {'A4': (210.0, 297.0), 'Letter': (215.9, 279.4)}


def app_dir():
    """程序所在目录(兼容 PyInstaller 打包后的 exe)"""
    if getattr(sys, 'frozen', False):
        return os.path.dirname(os.path.abspath(sys.executable))
    return os.path.dirname(os.path.abspath(__file__))


def app_data_dir():
    """用户数据目录: Win=%APPDATA%\\发票打印助手, mac=~/Library/Application Support
    设置/缓存不放 exe 旁边——exe 在桌面时会往桌面掉 json 文件,
    容易被误当成病毒生成的可疑文件"""
    if IS_MAC:
        base = os.path.expanduser('~/Library/Application Support')
    else:
        base = os.environ.get('APPDATA') or app_dir()
    d = os.path.join(base, '发票打印助手')
    try:
        os.makedirs(d, exist_ok=True)
    except Exception:
        d = app_dir()
    return d


def _migrate_old_data():
    """老版本把 settings/ocr_cache 放在 exe 旁边, 静默搬到新数据目录(一次性)"""
    src_dir = app_dir()
    if src_dir == app_data_dir():
        return
    for name in ('settings.json', 'ocr_cache.json'):
        try:
            src = os.path.join(src_dir, name)
            dst = os.path.join(app_data_dir(), name)
            if os.path.isfile(src) and not os.path.isfile(dst):
                shutil.copyfile(src, dst)
        except Exception:
            pass


_migrate_old_data()

SETTINGS_FILE = os.path.join(app_data_dir(), 'settings.json')

TEMPLATE_FILE = '备用金报销模版.xlsx'


def embedded_template_path():
    """内置备用金报销模版路径: 打包后在解包目录, 源码运行在程序目录"""
    candidates = []
    if getattr(sys, 'frozen', False) and hasattr(sys, '_MEIPASS'):
        candidates.append(os.path.join(sys._MEIPASS, TEMPLATE_FILE))
    candidates.append(os.path.join(app_dir(), TEMPLATE_FILE))
    for c in candidates:
        if os.path.isfile(c):
            return c
    return None

BUNDLED_FONT = 'NotoSansSC-Regular.otf'   # macOS 打包时内置的开源中文字体(SIL OFL 授权)
MAC_OCR_BIN = 'ocr_lines'                 # macOS 内置的 OCR 小工具(系统 Vision 框架)


def _resource_path(name):
    """随程序分发的资源文件路径: 打包后在 sys._MEIPASS;
    源码运行时到源码附近的 assets/、build/ 目录找。找不到返回 None"""
    cands = []
    base = getattr(sys, '_MEIPASS', '')
    if base:
        cands.append(os.path.join(base, name))
    here = app_dir()
    cands += [os.path.join(here, name), os.path.join(here, 'assets', name),
              os.path.join(here, 'build', name),
              os.path.join(here, os.pardir, 'assets', name),
              os.path.join(here, os.pardir, 'build', name)]
    for c in cands:
        if os.path.isfile(c):
            return os.path.normpath(c)
    return None

# ---------------------------------------------------------------- OPC(xlsx) 解析

NS_MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
NS_DRW = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing'
NS_A = 'http://schemas.openxmlformats.org/drawingml/2006/main'
NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
NS_PR = 'http://schemas.openxmlformats.org/package/2006/relationships'
NS_ETC = 'http://www.wps.cn/officeDocument/2017/etCustomData'


def q(ns, tag):
    return '{%s}%s' % (ns, tag)


def norm_path(base_dir, target):
    """把 OPC rels 的相对 Target 归一化为包内路径"""
    t = (target or '').replace('\\', '/')
    if t.startswith('/'):
        return t.lstrip('/')
    return posixpath.normpath(posixpath.join(base_dir, t))


def rels_path_for(path):
    d, b = posixpath.split(path)
    return posixpath.join(d, '_rels', b + '.rels')


def extract_cellimages(zf, names):
    """WPS“单元格内嵌图片”清单 (xl/cellimages.xml): {图片ID: 包内媒体路径}"""
    if 'xl/cellimages.xml' not in names:
        return {}
    root = ET.fromstring(zf.read('xl/cellimages.xml'))
    rels = {}
    if 'xl/_rels/cellimages.xml.rels' in names:
        rels = {r.get('Id'): r.get('Target')
                for r in ET.fromstring(zf.read('xl/_rels/cellimages.xml.rels'))}
    out = {}
    for ci in root.iter(q(NS_ETC, 'cellImage')):
        name = rid = None
        for cnv in ci.iter(q(NS_DRW, 'cNvPr')):
            name = cnv.get('name')
            break
        for blip in ci.iter(q(NS_A, 'blip')):
            rid = blip.get(q(NS_R, 'embed'))
            break
        tgt = rels.get(rid)
        if name and tgt:
            out[name] = norm_path('xl', tgt)
    return out


DISPIMG_RE = re.compile(r'DISPIMG\(\s*"([^"]+)"')


def col_letters_to_num(letters):
    n = 0
    for ch in letters:
        n = n * 26 + (ord(ch) - 64)
    return n


def extract_dispimg_cells(sheet_root):
    """扫描工作表里 =DISPIMG("ID_xxx") 公式单元格, 返回 [(行, 列, 图片ID)]"""
    out = []
    for c in sheet_root.iter(q(NS_MAIN, 'c')):
        f = c.find(q(NS_MAIN, 'f'))
        if f is None or not f.text or 'DISPIMG' not in f.text:
            continue
        m = DISPIMG_RE.search(f.text)
        ref = re.match(r'([A-Z]+)(\d+)', c.get('r') or '')
        if m and ref:
            out.append((int(ref.group(2)),
                        col_letters_to_num(ref.group(1)), m.group(1)))
    return out


def extract_excel_images(path):
    """读取 xlsx, 返回嵌入图片列表 [{sheet, row, col, filename, data}, ...]
    row/col 为图片所在单元格(1 基)。支持两种存放方式:
    1. 标准浮动图片 (xl/drawings 锚点)
    2. WPS 单元格内嵌图片 (=DISPIMG 公式 + xl/cellimages.xml)"""
    out = []
    with zipfile.ZipFile(path) as zf:
        names = set(zf.namelist())
        wbx = ET.fromstring(zf.read('xl/workbook.xml'))
        wbrels = {r.get('Id'): r.get('Target')
                  for r in ET.fromstring(zf.read('xl/_rels/workbook.xml.rels'))}
        cellmap = extract_cellimages(zf, names)
        for sh in wbx.find(q(NS_MAIN, 'sheets')):
            sheet_name = sh.get('name')
            target = wbrels.get(sh.get(q(NS_R, 'id')))
            if not target:
                continue
            sheet_path = norm_path('xl', target)
            if sheet_path not in names:
                continue
            sroot = ET.fromstring(zf.read(sheet_path))
            order = 0

            def add(row, col, media):
                nonlocal order
                if media and media in names:
                    out.append({'sheet': sheet_name, 'row': row, 'col': col,
                                'filename': posixpath.basename(media),
                                'data': zf.read(media), 'order': order})
                    order += 1

            # 方式1: 标准浮动图片
            dnode = sroot.find(q(NS_MAIN, 'drawing'))
            if dnode is not None:
                sr_path = rels_path_for(sheet_path)
                if sr_path in names:
                    srels = {r.get('Id'): r.get('Target')
                             for r in ET.fromstring(zf.read(sr_path))}
                    drawing_path = norm_path(
                        posixpath.dirname(sheet_path),
                        srels.get(dnode.get(q(NS_R, 'id')), ''))
                    if drawing_path in names:
                        drels_path = rels_path_for(drawing_path)
                        drels = {}
                        if drels_path in names:
                            drels = {r.get('Id'): r.get('Target')
                                     for r in ET.fromstring(zf.read(drels_path))}
                        droot = ET.fromstring(zf.read(drawing_path))
                        for anchor in droot:
                            row = col = 0
                            frm = anchor.find(q(NS_DRW, 'from'))
                            if frm is not None:
                                col = int(frm.findtext(q(NS_DRW, 'col'), '0') or 0)
                                row = int(frm.findtext(q(NS_DRW, 'row'), '0') or 0)
                            seen = set()
                            for blip in anchor.iter(q(NS_A, 'blip')):
                                rid = blip.get(q(NS_R, 'embed'))
                                if not rid or rid in seen:
                                    continue
                                seen.add(rid)
                                add(row + 1, col + 1,
                                    norm_path(posixpath.dirname(drawing_path),
                                              drels.get(rid, '')))
            # 方式2: WPS 单元格内嵌图片
            if cellmap:
                for row, col, img_id in extract_dispimg_cells(sroot):
                    add(row, col, cellmap.get(img_id))
    return out


# ---------------------------------------------------------------- 订单分组

ORDER_HINT_GROUPS = (
    ('订单号', '订单编号', '订单', '单号', '合同号', '工单号', '申请单', '报销单'),
    ('编号', '序号'),        # 弱线索: 没有订单号列时用序号列区分行
)
AMOUNT_RE = re.compile(r'^[\d.,%\s¥￥元:：/-]+$')
ID_RE1 = re.compile(r'[A-Za-z]\d{3,}')          # 如 SO20260101-001
ID_RE2 = re.compile(r'(?<!\d)\d{6,}(?!\d)')      # 6 位以上连续数字


def build_merged_map(ws):
    """合并单元格内坐标 -> 左上角坐标"""
    m = {}
    for rng in ws.merged_cells.ranges:
        tl = (rng.min_row, rng.min_col)
        for r in range(rng.min_row, rng.max_row + 1):
            for c in range(rng.min_col, rng.max_col + 1):
                m[(r, c)] = tl
    return m


def _cell_text(ws, row, col, mmap):
    rr, cc = mmap.get((row, col), (row, col))
    v = ws.cell(row=rr, column=cc).value
    return '' if v is None else str(v).strip()


def detect_order_col(ws):
    """在前 20 行 × 40 列里找表头含“订单/单号/序号”等关键词的列
    返回 (列号, 表头行号), 找不到返回 (None, 0)"""
    lim_r = min(ws.max_row or 1, 20)
    lim_c = min(ws.max_column or 1, 40)
    for hints in ORDER_HINT_GROUPS:
        for r in range(1, lim_r + 1):
            for c in range(1, lim_c + 1):
                v = ws.cell(row=r, column=c).value
                if v is None:
                    continue
                s = str(v).strip()
                for h in hints:
                    if h in s:
                        return (c, r)
    return (None, 0)


def find_label(ws, mmap, ocol, orow, row):
    """确定某行图片的订单标签"""
    if ocol:
        # 合并单元格的订单号通常写在组首行, 从图片行向上找最近的非空值
        for r in range(row, orow, -1):
            t = _cell_text(ws, r, ocol, mmap)
            if t:
                return t
    lim_c = min(ws.max_column or 1, 40)
    fallback = ''
    for c in range(1, lim_c + 1):
        t = _cell_text(ws, row, c, mmap)
        if not t or len(t) > 60:
            continue
        if 'DISPIMG' in t or 'CELLIMAGE' in t:   # WPS 内嵌图公式串
            continue
        if AMOUNT_RE.match(t):          # 金额/日期之类不像单号
            continue
        if ID_RE1.search(t) or ID_RE2.search(t):
            return t
        if not fallback:
            fallback = t
    return fallback or None


DETAIL_HINTS = ('名称', '用途', '金额', '发票详情')


def scan_headers(ws, orow):
    """扫描表头区: 返回 ({关键词: 列号}, {列号: 表头文字})"""
    lim_r = min(ws.max_row or 1, orow if orow else 8)
    lim_c = min(ws.max_column or 1, 40)
    dcols, hmap = {}, {}
    for r in range(1, lim_r + 1):
        for c in range(1, lim_c + 1):
            v = ws.cell(row=r, column=c).value
            if v is None:
                continue
            s = str(v).strip()
            if s:
                hmap[c] = s.replace('\n', ' ')[:12]   # 靠近数据的行优先
            for h in DETAIL_HINTS:
                if h in s and h not in dcols:
                    dcols[h] = c
    return dcols, hmap


def _fmt_amount(t):
    if re.fullmatch(r'\d+(\.\d+)?', t.replace(',', '')):
        return '¥' + t.replace(',', '')
    return t


def build_detail(ws, mmap, dcols, row, is_invoice=False):
    """拼该行的关键信息: 名称 / 用途 / 金额 / 发票详情。
    发票详情列内粘有发票图片时, 无论单元格文字是什么都记为“有”"""
    parts = []
    for h in DETAIL_HINTS:
        if h == '发票详情':
            if is_invoice:
                parts.append('发票详情:有')
            else:
                c = dcols.get(h)
                if c:
                    t = _cell_text(ws, row, c, mmap)
                    if t:
                        parts.append('发票详情:%s' % t.replace('\n', ' ')[:12])
            continue
        c = dcols.get(h)
        if not c:
            continue
        t = _cell_text(ws, row, c, mmap)
        if not t:
            continue
        if h == '金额':
            t = _fmt_amount(t)
        parts.append('%s:%s' % (h, t.replace('\n', ' ')[:28]))
    return ' / '.join(parts)


def _detail_amount(detail):
    m = re.search(r'金额:([^ /｜]+)', detail)
    return m.group(1) if m else ''


def group_display(chunk):
    """分组行(序号行): 序号 【名称】【用途】【金额】【发票详情】【购买方】"""
    it = chunk[0]
    parts = [it.label]
    m = re.search(r'名称:([^/｜]+)', it.detail)
    if m:
        parts.append('【%s】' % m.group(1).strip())
    m = re.search(r'用途:([^/｜]+)', it.detail)
    if m:
        parts.append('【%s】' % m.group(1).strip())
    m = re.search(r'金额:([^/｜]+)', it.detail)
    if m:
        parts.append('【%s】' % m.group(1).strip())
    m = re.search(r'发票详情:([^/｜]+)', it.detail)
    if m:
        parts.append('【发票详情:%s】' % m.group(1).strip())
    buyer = next((x.buyer for x in chunk if x.buyer), '')
    if buyer:
        parts.append('【购买方:%s】' % buyer)
    return it.label + (' ' + ''.join(parts[1:]) if len(parts) > 1 else '')


# ---------------------------------------------------------------- 发票购买方识别

PS_OCR_PS1 = r'''
param([string]$Path)
$ErrorActionPreference = 'Stop'
try { [Console]::OutputEncoding = New-Object System.Text.UTF8Encoding($false) } catch {}
Add-Type -AssemblyName System.Runtime.WindowsRuntime
$null = [Windows.Media.Ocr.OcrEngine, Windows.Foundation, ContentType=WindowsRuntime]
$null = [Windows.Graphics.Imaging.BitmapDecoder, Windows.Foundation, ContentType=WindowsRuntime]
$null = [Windows.Storage.StorageFile, Windows.Storage, ContentType=WindowsRuntime]
$null = [Windows.Storage.Streams.IRandomAccessStream, Windows.Foundation, ContentType=WindowsRuntime]
$asTask = ([System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object {
    $_.Name -eq 'AsTask' -and $_.GetParameters().Count -eq 1 -and
    $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncOperation`1' })[0]
function Await($WinRtTask, $ResultType) {
    $netTask = $asTask.MakeGenericMethod($ResultType).Invoke($null, @($WinRtTask))
    $netTask.Wait(-1) | Out-Null
    $netTask.Result
}
$file = Await ([Windows.Storage.StorageFile]::GetFileFromPathAsync($Path)) ([Windows.Storage.StorageFile])
$stream = Await ($file.OpenAsync([Windows.Storage.FileAccessMode]::Read)) ([Windows.Storage.Streams.IRandomAccessStream])
$decoder = Await ([Windows.Graphics.Imaging.BitmapDecoder]::CreateAsync($stream)) ([Windows.Graphics.Imaging.BitmapDecoder])
$bitmap = Await ($decoder.GetSoftwareBitmapAsync()) ([Windows.Graphics.Imaging.SoftwareBitmap])
$engine = [Windows.Media.Ocr.OcrEngine]::TryCreateFromUserProfileLanguages()
if ($engine) {
    $result = Await ($engine.RecognizeAsync($bitmap)) ([Windows.Media.Ocr.OcrResult])
    $lines = @($result.Lines | ForEach-Object {
        $words = @($_.Words | ForEach-Object {
            $r = $_.BoundingRect
            [pscustomobject]@{ x = [int]$r.X; y = [int]$r.Y
                               w = [int]$r.Width; h = [int]$r.Height }
        })
        if ($words.Count -gt 0) {
            $minX = ($words.x | Measure-Object -Minimum).Minimum
            $minY = ($words.y | Measure-Object -Minimum).Minimum
            $maxR = ($words | ForEach-Object { $_.x + $_.w } |
                     Measure-Object -Maximum).Maximum
            $maxB = ($words | ForEach-Object { $_.y + $_.h } |
                     Measure-Object -Maximum).Maximum
            [pscustomobject]@{ t = $_.Text
                               x = [int]$minX; y = [int]$minY
                               w = [int]($maxR - $minX); h = [int]($maxB - $minY) }
        } else {
            [pscustomobject]@{ t = $_.Text; x = 0; y = 0; w = 0; h = 0 }
        }
    })
    ConvertTo-Json -InputObject $lines -Compress
}
'''

_ocr_ps1_path = None


def _mac_ocr_bin():
    """macOS 内置 OCR 小工具(Vision 框架)的路径; 没有则返回 None。
    环境变量 INVOICE_OCR_BIN 可强制指定(自测用)"""
    env = os.environ.get('INVOICE_OCR_BIN')
    if env and os.path.isfile(env):
        return env
    return _resource_path(MAC_OCR_BIN)


def ocr_available():
    """本机的系统 OCR 是否可用(购买方自动识别依赖它)。
    不可用时购买方需手动指定(双击列表行), 不影响打印"""
    if IS_MAC:
        return _mac_ocr_bin() is not None
    return os.name == 'nt'


def _ocr_jpeg(data, max_side=2400):
    """送 OCR 前的预处理: 用 Pillow 解码后统一转成长边不超过 max_side 的 JPEG。
    Excel 里的图片格式五花八门(EMF/WMF/TIFF/HEIC...), 系统 OCR 未必都能直接读;
    顺带限制尺寸加快识别。解码失败返回 None(调用方把原始字节原样交给系统再试)"""
    try:
        im = Image.open(io.BytesIO(data))
        im.load()
        if im.mode in ('RGBA', 'LA', 'P'):
            im = im.convert('RGBA')
            bg = Image.new('RGB', im.size, (255, 255, 255))
            bg.paste(im, mask=im.getchannel('A'))
            im = bg
        elif im.mode != 'RGB':
            im = im.convert('RGB')
        if max(im.size) > max_side:
            im.thumbnail((max_side, max_side), Image.Resampling.LANCZOS)
        buf = io.BytesIO()
        im.save(buf, format='JPEG', quality=92)
        return buf.getvalue()
    except Exception:
        return None


def _mac_ocr_image_lines(data, ext='.png', timeout=30):
    """macOS: 调内置 ocr_lines(系统 Vision 框架, 支持中文, 离线)。
    输出结构与 Windows OCR 一致, 后续提取逻辑两边通用"""
    binp = _mac_ocr_bin()
    if not binp:
        return []
    blob = _ocr_jpeg(data)
    suffix = '.jpg'
    if blob is None:
        blob, suffix = data, (ext or '.jpg')
    fd, img = tempfile.mkstemp(suffix=suffix)
    r = None
    try:
        with os.fdopen(fd, 'wb') as f:
            f.write(blob)
        try:
            if not os.access(binp, os.X_OK):     # 个别拷贝方式会丢可执行位
                os.chmod(binp, 0o755)
        except OSError:
            pass
        r = subprocess.run([binp, img], capture_output=True, timeout=timeout)
    except Exception:
        return []
    finally:
        try:
            os.remove(img)
        except OSError:
            pass
    if r.returncode != 0:        # 5 = 系统不支持中文识别; 其余为图片/识别错误
        return []
    try:
        parsed = json.loads(r.stdout.decode('utf-8', 'ignore') or '[]')
    except ValueError:
        return []
    if isinstance(parsed, dict):
        parsed = [parsed]
    return [p for p in parsed if isinstance(p, dict) and p.get('t')]


def ocr_image_lines(data, ext='.png', timeout=30):
    """用系统自带 OCR 识别图片, 返回带坐标的行列表
    [{'t': 文本, 'x','y','w','h': 像素框}], 失败返回 []。
    Windows 走 Windows.Media.Ocr(PowerShell); macOS 走内置 ocr_lines(Vision 框架)"""
    global _ocr_ps1_path
    if IS_MAC:
        return _mac_ocr_image_lines(data, ext, timeout)
    if os.name != 'nt':
        return []
    try:
        import subprocess
        if _ocr_ps1_path is None:
            _ocr_ps1_path = os.path.join(tempfile.gettempdir(),
                                         'invoice_printer_ocr.ps1')
            with open(_ocr_ps1_path, 'w', encoding='ascii', errors='ignore') as f:
                f.write(PS_OCR_PS1)
        fd, img = tempfile.mkstemp(suffix=ext)
        try:
            with os.fdopen(fd, 'wb') as f:
                f.write(data)
            r = subprocess.run(
                ['powershell', '-NoProfile', '-ExecutionPolicy', 'Bypass',
                 '-File', _ocr_ps1_path, '-Path', img],
                capture_output=True, timeout=timeout,
                creationflags=getattr(subprocess, 'CREATE_NO_WINDOW', 0))
            out = r.stdout.decode('utf-8', 'ignore').strip()
            parsed = json.loads(out)
            if isinstance(parsed, dict):
                parsed = [parsed]
            return [p for p in parsed if isinstance(p, dict) and p.get('t')]
        finally:
            try:
                os.remove(img)
            except OSError:
                pass
    except Exception:
        return []


BUYER_STOP = (r'纳税人识别|统一社会信用|登记号|地址|电话|开户|账号|密码区|'
              r'发票号码|发票代码|开票日期|价税合计|合计|税额|校验码|机器编号|'
              r'项目名称|货物|规格|销售方|销方名称|购方名称|收款人|复核|开票人|'
              r'备注|名称[:：]|$')
# 发票左侧“购买方”是竖排, OCR 常把它和“名称”混成 购名称/购买名称 等
BUYER_RES = (
    re.compile(r'购买方名称[:：]?(.{2,40}?)(' + BUYER_STOP + ')'),
    re.compile(r'购名称[:：]?(.{2,40}?)(' + BUYER_STOP + ')'),
    re.compile(r'购买名称[:：]?(.{2,40}?)(' + BUYER_STOP + ')'),
    re.compile(r'购买方[:：]?(.{2,40}?)(' + BUYER_STOP + ')'),
)
_BUYER_NOISE = '信销购码了之的及与等方'
_BUYER_VALUE_NOISE = ('发票', '统一代码', '税号', '号码', '日期', '销售',
                      '密码', '盖章', '税率', '价税', '金额', '合计')
_ORG_SUFFIX = re.compile(
    r'(公司|企业|集团|中心|商行|经营部|门市部|厂|店|部|所|馆|院|'
    r'合作社|工作室|事务所|研究院)$')


def _clean_buyer(v):
    v = re.sub(r'^名称[:：]', '', v).strip('：:，,、;；。()（）「」 ')
    v = v.lstrip('·•◦')                   # OCR 噪声: 开头的间隔点
    # 发票标题等 OCR 噪声常粘连在名称后面: 从尾往回找第一个组织后缀
    for cut in range(0, min(20, len(v) - 3)):
        cand = v[:len(v) - cut]
        if _ORG_SUFFIX.search(cand):
            return cand
    for _ in range(4):
        if not v or _ORG_SUFFIX.search(v):
            break
        if v[-1] in _BUYER_NOISE:   # OCR 粘连的噪声尾字
            v = v[:-1]
        else:
            break
    return v


def extract_buyer(ocr_text):
    """从发票 OCR 全文里提取购买方主体名称(兜底用)"""
    if not ocr_text:
        return ''
    compact = re.sub(r'\s+', '', ocr_text)
    for rx in BUYER_RES:
        m = rx.search(compact)
        if m:
            v = _clean_buyer(m.group(1))
            if 2 <= len(v) <= 40 and re.search(r'[一-鿿A-Za-z]', v) \
                    and v not in ('信息', '名称', '购买方', '销售方'):
                return v
    return ''


def extract_buyer_from_lines(lines):
    """按位置提取购买方: 发票版式固定, 购买方在左上角区域"""
    if not lines:
        return ''
    W = max((p['x'] + p['w'] for p in lines), default=1) or 1
    H = max((p['y'] + p['h'] for p in lines), default=1) or 1
    cands = []
    for p in lines:
        tc = p['t'].replace(' ', '')       # OCR 常在汉字间插空格
        xc = (p['x'] + p['w'] / 2) / W
        yc = (p['y'] + p['h'] / 2) / H
        if yc <= 0.40 and xc <= 0.62:      # 购买方信息框(左上区域)
            cands.append((yc, xc, tc))
    # 阅读顺序: 先按行, 同一行先左后右。购买方在左、销售方在右, 同一行两行的高度
    # 只差一两个像素 —— 行高按 1.2% 分档后再比左右, 免得销售方被排到购买方前面
    cands.sort(key=lambda t: (int(t[0] / 0.012), t[1]))
    for i, (_yc, _xc, tc) in enumerate(cands):   # 只认“名称:xxx”行——
        if '名称' in tc:                    # 支付截图的收款方行没有“名称”标签
            m = re.search(r'名称[:：]?(.+)', tc)
            if m:
                v = _clean_buyer(m.group(1))
                if 4 <= len(v) <= 40 and re.search(r'[一-鿿]', v):
                    return v
            # 兜底1: 名称标签与值被 OCR 拆成两行 -> 取名称行的下一行
            if i + 1 < len(cands):
                v = _clean_buyer(cands[i + 1][2])
                if 4 <= len(v) <= 40 and _ORG_SUFFIX.search(v):
                    return v
    # 兜底2: 区域内任意以组织后缀结尾的行(排除标题/税号等噪声行)
    for _yc, _xc, tc in cands:
        if '名称' in tc or any(k in tc for k in _BUYER_VALUE_NOISE):
            continue
        m = re.search(r'[一-鿿()（）A-Za-z0-9]{4,30}'
                      r'(?:有限公司|股份有限公司|企业|集团|中心|商行|经营部|'
                      r'合作社|工作室|事务所|厂|店|部|所|馆|院)', tc)
        if m:
            v = _clean_buyer(m.group(0))
            if 4 <= len(v) <= 40:
                return v
    return ''


def ocr_extract_buyer(data, ext='.png'):
    """图片 -> 购买方名称: 先按位置, 再用全文正则兜底"""
    lines = ocr_image_lines(data, ext)
    if not lines:
        return ''
    return (extract_buyer_from_lines(lines)
            or extract_buyer(' '.join(p['t'] for p in lines)))


OCR_CACHE_FILE = os.path.join(app_data_dir(), 'ocr_cache.json')

OCR_FAIL = '开票主体读取失败'   # 有发票但识别不出开票主体时的占位提示


def load_ocr_cache():
    try:
        with open(OCR_CACHE_FILE, encoding='utf-8') as f:
            return json.load(f)
    except Exception:
        return {}


def save_ocr_cache(cache):
    try:
        with open(OCR_CACHE_FILE, 'w', encoding='utf-8') as f:
            json.dump(cache, f, ensure_ascii=False)
    except Exception:
        pass


def wrap_text(text, font, maxw, max_lines=3):
    """按像素宽度贪心折行, 超过 max_lines 行截断并加省略号"""
    lines = []
    cur = ''
    overflow = False
    for ch in text:
        if cur and font.getlength(cur + ch) > maxw:
            lines.append(cur)
            cur = ch
            if len(lines) == max_lines:
                overflow = True
                break
        else:
            cur += ch
    if not overflow and cur:
        lines.append(cur)
    if overflow:
        last = lines[-1]
        while last and font.getlength(last + '…') > maxw:
            last = last[:-1]
        lines[-1] = last + '…'
    return lines


def group_items(path, raw):
    """把提取到的图片按工作表排序并附上订单标签, 返回 ImageItem 列表"""
    by_sheet = {}
    for r in raw:
        by_sheet.setdefault(r['sheet'], []).append(r)
    wb = openpyxl.load_workbook(path, data_only=True) if HAS_OPENPYXL else None
    items = []
    for sheet, rows in by_sheet.items():
        ws = wb[sheet] if (wb and sheet in wb.sheetnames) else None
        mmap = build_merged_map(ws) if ws else {}
        ocol, orow = detect_order_col(ws) if ws else (None, 0)
        dcols, hmap = scan_headers(ws, orow) if ws else ({}, {})
        for r in sorted(rows, key=lambda x: (x['row'], x['col'], x['order'])):
            label = (find_label(ws, mmap, ocol, orow, r['row'])
                     if ws else None) or '第%d行' % r['row']
            # 图片粘在“发票详情”列内 = 这张图就是发票
            is_invoice = (dcols.get('发票详情') is not None
                          and r['col'] == dcols['发票详情'])
            detail = build_detail(ws, mmap, dcols, r['row'],
                                  is_invoice) if ws else ''
            items.append(ImageItem(sheet=sheet, row=r['row'], col=r['col'],
                                   filename=r['filename'], data=r['data'],
                                   label=label, detail=detail,
                                   col_header=hmap.get(r['col'], ''),
                                   is_invoice=is_invoice))
    return items


# ---------------------------------------------------------------- 图片对象

@dataclass
class ImageItem:
    sheet: str
    row: int
    col: int
    filename: str
    data: bytes
    label: str
    detail: str = ''        # 名称/用途/金额/发票详情 等关键信息(打印标签用)
    col_header: str = ''    # 图片所在列的表头(如“凭证”), 列表展示用
    buyer: str = ''         # 从发票图片识别出的购买方主体名称
    is_invoice: bool = False  # 图片是否位于“发票详情”列(即发票本身)
    pil: Image.Image = None
    selected: bool = False  # 导入后默认全不选, 由用户勾选
    user_rot: int = 0       # 用户在排版预览里手动旋转的角度(0/90/180/270, 顺时针)

    @property
    def width(self):
        return self.pil.width

    @property
    def height(self):
        return self.pil.height


_NON_IMAGE_EXTS = {'.pdf', '.ps', '.eps'}   # 文档类, 不作为图片导入


def _image_extensions():
    """动态收集当前环境支持的全部图片扩展名(以 Pillow 注册表为准)"""
    exts = set(Image.registered_extensions().keys())
    if HAS_HEIF:
        exts |= {'.heic', '.heics', '.heif', '.heifs'}
    return sorted(e.lower() for e in exts if e.lower() not in _NON_IMAGE_EXTS)


def _load_pdf_pages(path, max_pages=10):
    """PDF -> 按页渲染(约200dpi)为图片项。
    视为发票: is_invoice=True, data 存 PNG 字节供后台 OCR 购买方。"""
    import pypdfium2 as pdfium
    items = []
    stem = os.path.splitext(os.path.basename(path))[0]
    pdf = pdfium.PdfDocument(path)
    try:
        for i in range(min(len(pdf), max_pages)):
            pil = pdf[i].render(scale=200 / 72).to_pil().convert('RGB')
            png = io.BytesIO()
            pil.save(png, format='PNG')
            items.append(ImageItem(
                sheet='PDF', row=i + 1, col=0,
                filename='%s 第%d页.png' % (stem, i + 1),
                data=png.getvalue(), label=stem,
                is_invoice=True, pil=pil))
    finally:
        pdf.close()
    return items


def load_pil_image(data, filename):
    """bytes -> RGB PIL.Image, 透明底贴白底, 解析失败给占位图"""
    try:
        img = Image.open(io.BytesIO(data))
        img.load()
    except Exception:
        img = Image.new('RGB', (800, 500), (250, 245, 235))
        d = ImageDraw.Draw(img)
        d.text((20, 20), '无法解析: %s' % filename, fill=(180, 60, 60))
        return img
    if img.mode in ('RGBA', 'LA', 'P'):
        img = img.convert('RGBA')
        bg = Image.new('RGB', img.size, (255, 255, 255))
        bg.paste(img, mask=img.getchannel('A'))
        img = bg
    elif img.mode != 'RGB':
        img = img.convert('RGB')
    if max(img.size) > 4000:
        img.thumbnail((4000, 4000), Image.Resampling.LANCZOS)
    return img


# ---------------------------------------------------------------- 排版引擎

_font_cache = {}


def _font_files():
    """候选字体文件(按优先级)。
    Windows: 微软雅黑 → 黑体 → 宋体;
    macOS: 内置 Noto Sans SC → 系统自带的中文字体"""
    cands = []
    if IS_WIN:
        cands += ['C:/Windows/Fonts/msyh.ttc', 'C:/Windows/Fonts/simhei.ttf',
                  'C:/Windows/Fonts/simsun.ttc']
    else:
        bundled = _resource_path(BUNDLED_FONT)
        if bundled:
            cands.append(bundled)
        cands += ['/System/Library/Fonts/PingFang.ttc',
                  '/System/Library/Fonts/STHeiti Medium.ttc',
                  '/System/Library/Fonts/Hiragino Sans GB.ttc',
                  '/System/Library/Fonts/Supplemental/Songti.ttc',
                  '/Library/Fonts/Arial Unicode.ttf']
    return cands


def _glyph_bytes(f, ch):
    im = Image.new('L', (96, 96), 0)
    ImageDraw.Draw(im).text((12, 12), ch, font=f, fill=255)
    return im.tobytes()


def _font_ok(f):
    """字体画得出中文: “发”字非空白, 且与缺字时的占位框(.notdef)不同。
    PIL 默认字体不含汉字, 直接用的话打印出来的标签全是方框"""
    try:
        g = _glyph_bytes(f, '发')
        return any(g) and g != _glyph_bytes(f, '\u0378')
    except Exception:
        return False


def get_font(size):
    if size not in _font_cache:
        f = None
        for p in _font_files():
            try:
                cand = ImageFont.truetype(p, size)
            except Exception:
                continue
            if _font_ok(cand):
                f = cand
                break
        _font_cache[size] = f or ImageFont.load_default()
    return _font_cache[size]


def mm2px(mm, dpi):
    return int(round(mm / 25.4 * dpi))


def _best_half_grid(chunk, W, H, m, g):
    """自动排列: 在 上下堆(2,1) / 左右排(1,2) 里选让本页图片
    总显示面积更大的那种 —— 谁大图片就印得更大更清晰"""
    best, best_area = (2, 1), -1.0
    for r, c in ((2, 1), (1, 2)):
        cw = (W - 2 * m - (c - 1) * g) / c
        ch = (H - 2 * m - (r - 1) * g) / r
        area = 0.0
        for it in chunk:
            s = min(cw / it.width, ch / it.height)
            area += it.width * it.height * s * s
        if area > best_area:
            best, best_area = (r, c), area
    return best


def page_grid(layout, arrangement, chunk=None, W=0, H=0, m=0, g=0):
    """layout: full/half/quarter/eighth, 返回该页 (行, 列)"""
    if layout == 'full':
        return (1, 1)
    if layout == 'half':
        if arrangement == '上下':
            return (2, 1)
        if arrangement == '左右':
            return (1, 2)
        return _best_half_grid(chunk, W, H, m, g)
    if layout == 'eighth':
        return (4, 2)
    return (2, 2)  # quarter


_LAYOUT_SLOTS = {'full': 1, 'half': 2, 'quarter': 4, 'eighth': 8}


def _dzfp_filename_buyer(filename):
    """电子发票下载文件名自带购买方: dzfp_发票号_购买方名称_日期时间.pdf
    OCR 读不出时的兜底来源(仅识别 dzfp 命名规范, 避免误判)"""
    m = re.match(r'^dzfp_\d+_(.+?)_\d{14}', filename or '')
    return m.group(1) if m else ''


def plan_sheets(items, opts):
    """把图片分配到纸张(仅在“存在不同购买方的发票”的隔离模式下调用):
    - 发票(有购买方): 同购买方尽量同纸; 不同购买方严格不同纸
    - 其余图片: 作为填充分配到有空位的纸, 优先离原位置最近的纸,
      把隔离产生的空白吃掉, 节省纸张
    返回 [{'items': [ImageItem...], 'anchor': 原始起始序号}, ...]"""
    slots_page = _LAYOUT_SLOTS[opts['layout']]
    slots_sheet = slots_page * (2 if opts.get('side', '单面') == '双面' else 1)
    orig_idx = {id(it): k for k, it in enumerate(items)}
    sheets = []
    by_buyer = {}                       # 购买方 -> 当前所属纸张
    unknown_key = '（未识别购买方）'      # 伪分组键: 未识别的互相合并

    def group_key(it):
        return it.buyer or unknown_key

    def new_sheet(anchor):
        s = {'items': [], 'buyers': set(), 'anchor': anchor}
        sheets.append(s)
        return s

    for it in items:                    # 1) 发票先落位(保持原顺序)
        if not it.is_invoice:
            continue
        if not it.buyer:
            # OCR 未完成/失败: 先试文件名兜底; 仍读不出则归入"未识别"组
            # (同批未识别的发票互相合并排版, 不再各自独立成页浪费纸张;
            #  用户可双击列表行手动指定购买方)
            it.buyer = it.buyer or _dzfp_filename_buyer(it.filename)
        s = by_buyer.get(group_key(it))
        if s is not None and len(s['items']) >= slots_sheet:
            s = None                    # 该购买方的纸满了 → 另开一张
        key = group_key(it)
        if s is None:
            s = new_sheet(orig_idx[id(it)])
            by_buyer[key] = s
        s['items'].append(it)

    for it in items:                    # 2) 其余图片填空(优先就近)
        if it.is_invoice:
            continue
        k = orig_idx[id(it)]
        cands = [s for s in sheets if len(s['items']) < slots_sheet]
        if not cands:                   # 全满 → 开新填充纸
            cands = [new_sheet(k)]
        s = min(cands, key=lambda s: abs(s['anchor'] - k))
        s['items'].append(it)
    return sheets


def plan_pages(items, opts):
    """把图片列表按排版切成页: [(rows, cols, [ImageItem...]), ...]
    仅当选中图片中存在两种及以上不同购买方的发票时才启用隔离:
    不同购买方不进同一张纸(正反面算同一张), 双面不足整页补空白反面页;
    其他情况一律按常规排版, 不产生空白页。"""
    slots_page = _LAYOUT_SLOTS[opts['layout']]
    duplex = opts.get('side', '单面') == '双面'
    pw, ph = PAPERS_MM[opts['paper']]
    if opts.get('direction', '纵向') == '横向':
        pw, ph = ph, pw
    W, H = mm2px(pw, 72), mm2px(ph, 72)
    m = mm2px(opts['margin'], 72)
    g = mm2px(opts['gap'], 72)
    pages = []

    def pack(seq):
        i = 0
        while i < len(seq):
            chunk = seq[i:i + slots_page]
            r, c = page_grid(opts['layout'], opts['arrangement'],
                             chunk, W, H, m, g)
            pages.append((r, c, chunk))
            i += slots_page

    distinct = {it.buyer for it in items if it.buyer}
    if len(distinct) >= 2:                  # 有不一致的购买方 → 隔离
        for sheet in plan_sheets(items, opts):
            start = len(pages)
            pack(sheet['items'])
            if duplex and (len(pages) - start) % 2 == 1:
                pages.append((1, 1, []))    # 空白反面页, 保住隔离
    else:
        pack(items)                         # 常规排版
    return pages


def render_page(plan, opts, dpi):
    """渲染一页: 图片等比缩放居中放入各自格子, 可选分隔线和订单号标签。
    支持纸张方向(纵向/横向)与智能旋转(图片横竖两种放法取利用率高者)"""
    r, c, chunk = plan
    pw, ph = PAPERS_MM[opts['paper']]
    if opts.get('direction', '纵向') == '横向':
        pw, ph = ph, pw
    W, H = mm2px(pw, dpi), mm2px(ph, dpi)
    m = mm2px(opts['margin'], dpi)
    g = mm2px(opts['gap'], dpi)
    img = Image.new('RGB', (W, H), 'white')
    d = ImageDraw.Draw(img)
    cw = (W - 2 * m - (c - 1) * g) / c
    ch = (H - 2 * m - (r - 1) * g) / r
    rects = []
    caps = []
    f = get_font(mm2px(3.6, dpi)) if opts['label'] else None
    lh = int(mm2px(3.6, dpi) * 1.35) if opts['label'] else 0
    for idx, it in enumerate(chunk):
        rr, cc = divmod(idx, c)
        x0 = m + cc * (cw + g)
        y0 = m + rr * (ch + g)
        rects.append((x0, y0, x0 + cw, y0 + ch))
        # 备注条带: 独占格子顶部, 图片缩小让路, 两者绝不重叠
        lines = []
        if opts['label']:
            cap = it.label
            if it.detail:
                cap += ' ' + it.detail
            if it.buyer:
                cap += ' 购买方:' + it.buyer
            lines = wrap_text(cap, f, cw - mm2px(2, dpi), 3)
        cap_h = (len(lines) * lh + mm2px(1.4, dpi)) if lines else 0
        caps.append((x0, y0, lines))
        # 图片: 备注条带以下的剩余区域, 等比缩放居中
        iw, ih = cw, ch - cap_h
        if iw <= 2 or ih <= 2:
            continue
        im = it.pil
        rot = int(getattr(it, 'user_rot', 0) or 0) % 360
        if rot in (90, 180, 270):
            # 用户手动旋转优先(顺时针语义), 不再做智能旋转
            im = im.transpose({90: Image.ROTATE_270,
                               180: Image.ROTATE_180,
                               270: Image.ROTATE_90}[rot])
            scale = min(iw / im.width, ih / im.height)
        else:
            scale = min(iw / im.width, ih / im.height)
            # 智能旋转: 横竖两种放法各算一次利用率, 明显更高才转 90°
            if opts.get('autorotate', True) and im.width != im.height:
                s_rot = min(iw / im.height, ih / im.width)
                if s_rot > scale * 1.02:
                    im = im.transpose(Image.ROTATE_90)
                    scale = s_rot
        nw, nh = max(1, int(im.width * scale)), max(1, int(im.height * scale))
        im2 = im.resize((nw, nh), Image.Resampling.LANCZOS)
        px = int(x0 + (iw - nw) / 2)
        py = int(y0 + cap_h + (ih - nh) / 2)
        img.paste(im2, (px, py))

    # 备注文字画在各自预留条带内(图片已避开, 无需衬底)
    for x0, y0, lines in caps:
        tx = x0 + mm2px(1, dpi)
        ty = y0 + mm2px(0.6, dpi)
        for ln in lines:
            d.text((tx, ty), ln, fill=(70, 70, 70), font=f)
            ty += lh
    # 分隔框最后画在最上层: 保证四条边完整可见(修“左边线消失”)
    if opts['sep']:
        for (x0, y0, x1, y1) in rects:
            d.rectangle([x0, y0, x1, y1], outline=(150, 150, 150),
                        width=max(1, mm2px(0.25, dpi)))
    return img


def iter_pages(items, opts, dpi):
    for plan in plan_pages(items, opts):
        yield render_page(plan, opts, dpi)


# ---------------------------------------------------------------- 打印机

def _write_printer_diag(diag):
    """打印机枚举为空时写诊断日志, 便于远程排查"""
    try:
        with open(os.path.join(app_data_dir(), '打印机诊断日志.txt'), 'a',
                  encoding='utf-8') as f:
            f.write('\n'.join(diag) + '\n\n')
    except Exception:
        pass


def _no_printer_hint():
    """一台打印机都没找到时的提示(状态栏与弹窗共用)。

    Mac 上程序只能看到系统里已添加的打印机, 十有八九是还没添加, 所以先说这个"""
    if IS_MAC:
        return ('请先在系统设置的「打印机与扫描仪」里添加打印机, 再点「刷新」; '
                '已添加仍找不到, 请把《打印机诊断日志.txt》发给软件开发者排查')
    return '请把《打印机诊断日志.txt》发给软件开发者排查'


# ---------------- winspool/GDI 常量与结构(纯 ctypes, 取代 pywin32) ----------------
DMORIENT_PORTRAIT, DMORIENT_LANDSCAPE = 1, 2
DMDUP_SIMPLEX, DMDUP_VERTICAL = 1, 2
DMCOLOR_MONOCHROME, DMCOLOR_COLOR = 1, 2
DM_ORIENTATION, DM_DUPLEX, DM_COLOR = 0x0001, 0x1000, 0x0800
DM_IN_BUFFER, DM_OUT_BUFFER = 8, 2
PHYSICALWIDTH, PHYSICALHEIGHT = 110, 111
PHYSICALOFFSETX, PHYSICALOFFSETY = 112, 113
DIB_RGB_COLORS, SRCCOPY, COLORONCOLOR = 0, 0x00CC0020, 3
DC_DUPLEX = 17
PRINTER_ENUM_LOCAL_CONN, PRINTER_ENUM_NETWORK = 0x6, 0x20


class _DOCINFOW(ctypes.Structure):
    _fields_ = [('cbSize', ctypes.c_uint32), ('lpszDocName', ctypes.c_wchar_p),
                ('lpszOutput', ctypes.c_wchar_p),
                ('lpszDatatype', ctypes.c_wchar_p),
                ('fwType', ctypes.c_uint32)]


class _BMIH(ctypes.Structure):
    _fields_ = [('biSize', ctypes.c_uint32), ('biWidth', ctypes.c_int32),
                ('biHeight', ctypes.c_int32), ('biPlanes', ctypes.c_uint16),
                ('biBitCount', ctypes.c_uint16),
                ('biCompression', ctypes.c_uint32),
                ('biSizeImage', ctypes.c_uint32),
                ('biXPelsPerMeter', ctypes.c_int32),
                ('biYPelsPerMeter', ctypes.c_int32),
                ('biClrUsed', ctypes.c_uint32),
                ('biClrImportant', ctypes.c_uint32)]


class _PRINTER_INFO_4W(ctypes.Structure):
    _fields_ = [('pPrinterName', ctypes.c_wchar_p),
                ('pServerName', ctypes.c_wchar_p),
                ('Attributes', ctypes.c_uint32)]


class _PRINTER_INFO_2W(ctypes.Structure):
    _fields_ = [('pServerName', ctypes.c_wchar_p),
                ('pPrinterName', ctypes.c_wchar_p),
                ('pShareName', ctypes.c_wchar_p),
                ('pPortName', ctypes.c_wchar_p),
                ('pDriverName', ctypes.c_wchar_p),
                ('pComment', ctypes.c_wchar_p),
                ('pLocation', ctypes.c_wchar_p),
                ('pDevMode', ctypes.c_void_p),
                ('pSepFile', ctypes.c_wchar_p),
                ('pPrintProcessor', ctypes.c_wchar_p),
                ('pDatatype', ctypes.c_wchar_p),
                ('pParameters', ctypes.c_wchar_p),
                ('pSecurityDescriptor', ctypes.c_void_p),
                ('Attributes', ctypes.c_uint32),
                ('Priority', ctypes.c_uint32),
                ('DefaultPriority', ctypes.c_uint32),
                ('StartTime', ctypes.c_uint32),
                ('UntilTime', ctypes.c_uint32),
                ('Status', ctypes.c_uint32),
                ('cJobs', ctypes.c_uint32),
                ('AveragePPM', ctypes.c_uint32)]


def _winspool_enum_printers(diag, add):
    """ctypes 枚举本机/连接/网络打印机, 供诊断与兜底"""
    w = ctypes.WinDLL('winspool.drv')
    for flags, label in ((PRINTER_ENUM_LOCAL_CONN, 'LOCAL|CONNECTIONS'),
                         (PRINTER_ENUM_NETWORK, 'NETWORK')):
        try:
            need, got = ctypes.c_uint32(0), ctypes.c_uint32(0)
            w.EnumPrintersW(flags, None, 4, None, 0,
                            ctypes.byref(need), ctypes.byref(got))
            if not need.value:
                diag.append('EnumPrinters(%s): 0 台' % label)
                continue
            buf = ctypes.create_string_buffer(need.value)
            got2 = ctypes.c_uint32(0)
            if not w.EnumPrintersW(flags, None, 4, buf, need.value,
                                   ctypes.byref(need), ctypes.byref(got2)):
                diag.append('EnumPrinters(%s) 二次调用失败' % label)
                continue
            arr = ctypes.cast(buf, ctypes.POINTER(
                _PRINTER_INFO_4W * got2.value)).contents
            names = [x.pPrinterName or '' for x in arr]
            diag.append('EnumPrinters(%s): %d 台 %s' % (label, len(names),
                                                        names))
            for n in names:
                add(n)
        except Exception as e:
            diag.append('EnumPrinters(%s) 异常: %r' % (label, e))


def _mac_list_printers():
    """macOS: 列出「系统设置 › 打印机与扫描仪」里的打印机(即 CUPS 队列)。

    两条路取并集, 都不依赖系统界面语言:
      ① lpstat -e: 每行一个队列名, 没有提示文字(首选)
      ② lpstat -p: 行首是状态文字, 强制英文环境后再按 "printer " 解析(老系统没有 -e 时靠它)
    一台都没有时写《打印机诊断日志.txt》(与 Windows 版同一位置)"""
    diag = ['--- 打印机诊断(macOS) %s ---' % time.strftime('%Y-%m-%d %H:%M:%S')]
    try:
        u = os.uname()
        diag.append('系统: %s %s %s' % (u.sysname, u.release, u.machine))
    except Exception:
        pass
    out = []

    def add(name):
        name = (name or '').strip()
        if name and name not in out:
            out.append(name)
            diag.append('  发现: %s' % name)

    try:                                   # ① 只有队列名, 与界面语言无关
        r = _cups_run(['lpstat', '-e'])
        diag.append('$ lpstat -e 退出码 %s' % r.returncode)
        if r.returncode == 0:
            for ln in (r.stdout or '').splitlines():
                ln = ln.strip()
                if ln and ' ' not in ln:   # 队列名不含空格
                    add(ln)
        else:
            diag.append('  不支持: %s' % (r.stderr or '').strip()[:200])
    except Exception as e:
        diag.append('lpstat -e 异常: %r' % e)
    try:                                   # ② 强制英文后按 "printer " 解析
        r = _cups_run(['lpstat', '-p'])
        diag.append('$ lpstat -p 退出码 %s' % r.returncode)
        for ln in (r.stdout or '').splitlines():
            if not ln.startswith('printer '):
                continue
            # 行格式: printer <名称> is idle. ... / printer <名称> now printing x-1.
            # 名称可能带空格: 按状态词截断, 而不是取第一个词
            m = re.match(r'printer (.+?) (?:is|now|processing|disabled|'
                         r'rejecting|stopped|aborted|pending|idle)\b', ln)
            name = (m.group(1) if m else ln[8:].split()[0]).strip().rstrip(':')
            add(name)
        if not out:                       # 一台没认出来: 把原始输出留档, 看得出是什么语言/报错
            for ln in (r.stdout or '').splitlines()[:10]:
                diag.append('  原始输出: %s' % ln)
    except Exception as e:
        diag.append('lpstat -p 异常: %r' % e)
    if not out:
        diag.append('!! 未发现打印机 (「系统设置 › 打印机与扫描仪」里是否已添加?)')
        _write_printer_diag(diag)
    return out


def list_printers():
    """枚举打印机: Win=打印 API 优先, 注册表兜底(全空时写诊断日志); mac=CUPS(lpstat)"""
    if IS_MAC:
        return _mac_list_printers()
    diag = ['--- 打印机诊断 %s ---' % time.strftime('%Y-%m-%d %H:%M:%S')]
    out, seen = [], set()

    def add(name):
        name = (name or '').strip()
        if not name:
            return
        diag.append('  发现: %s' % name)
        if name not in seen:
            seen.add(name)
            out.append(name)

    # 注意: NETWORK 不能与 LOCAL 合并枚举(部分系统会返回空), 分开补齐
    _winspool_enum_printers(diag, add)
    try:
        dp = default_printer()
        diag.append('默认打印机: %r' % dp)
        add(dp)
    except Exception as e:
        diag.append('默认打印机读取异常: %r' % e)

    # 注册表兜底(不依赖打印 API, 安全软件/权限异常时仍能列出)
    try:
        import winreg
        for root, path, mode in (
                (winreg.HKEY_CURRENT_USER,
                 r'Software\Microsoft\Windows NT\CurrentVersion\PrinterPorts',
                 'values'),
                (winreg.HKEY_CURRENT_USER,
                 r'Software\Microsoft\Windows NT\CurrentVersion\Devices',
                 'values'),
                (winreg.HKEY_LOCAL_MACHINE,
                 r'SOFTWARE\Microsoft\Windows NT\CurrentVersion'
                 r'\Print\Printers',
                 'keys')):
            try:
                k = winreg.OpenKey(root, path)
            except OSError as e:
                diag.append('注册表 %s 打不开: %r' % (path, e))
                continue
            i, cnt = 0, 0
            while True:
                try:
                    if mode == 'keys':
                        name = winreg.EnumKey(k, i)
                    else:
                        name, _v, _t = winreg.EnumValue(k, i)
                except OSError:
                    break
                i += 1
                cnt += 1
                add(name)
            winreg.CloseKey(k)
            diag.append('注册表 %s: %d 项' % (path, cnt))
    except Exception as e:
        diag.append('注册表枚举异常: %r' % e)

    if not out:
        diag.append('!! 所有路径均未发现打印机')
        _write_printer_diag(diag)
    else:
        diag.append('共 %d 台' % len(out))
    return out


def default_printer():
    """读系统默认打印机 (Win=ctypes, mac=CUPS)"""
    if IS_MAC:
        try:
            r = _cups_run(['lpstat', '-d'])
            # 英文 "system default destination: X"。中文的标签各版本不同(macOS 15 上
            # 没有默认打印机时是「无系统默认目的位置」), 所以不看标签, 只取冒号后面那段;
            # 没有默认打印机时输出里没有冒号 -> 返回空
            m = re.search(r'[:：]\s*(\S+)\s*$', (r.stdout or '').strip())
            if m:
                return m.group(1)
        except Exception:
            pass
        return ''
    try:
        w = ctypes.WinDLL('winspool.drv')
        n = ctypes.c_uint32(0)
        w.GetDefaultPrinterW(None, ctypes.byref(n))
        buf = ctypes.create_unicode_buffer(n.value or 1)
        if w.GetDefaultPrinterW(buf, ctypes.byref(n)):
            return buf.value
    except Exception:
        pass
    return ''


def printer_supports_duplex(printer):
    """查询打印机是否支持双面; 查询失败时不阻止打印(返回 True)"""
    if IS_MAC:
        # CUPS: 看队列的选项表里有没有双面(sides)。查得到选项表但没有双面 = 不支持
        try:
            r = _cups_run(['lpoptions', '-p', printer, '-l'])
            listed = (r.stdout or '').strip()
            if listed:
                for ln in listed.splitlines():
                    key = ln.split(':', 1)[0].split('/')[0].strip()
                    if key == 'sides':
                        return 'two-sided' in ln
                    if key == 'Duplex':       # 老式 PPD 驱动用的选项名
                        return True
                return False
        except Exception:
            pass
        return True      # 查不到选项表: 不预检, 交给 CUPS 处理
    try:
        w = ctypes.WinDLL('winspool.drv')
        h = ctypes.c_void_p()
        if not w.OpenPrinterW(printer, ctypes.byref(h), None):
            return True
        try:
            need = ctypes.c_uint32(0)
            w.GetPrinterW(h, 2, None, 0, ctypes.byref(need))
            if not need.value:
                return True
            buf = ctypes.create_string_buffer(need.value)
            got = ctypes.c_uint32(0)
            if not w.GetPrinterW(h, 2, buf, need.value, ctypes.byref(got)):
                return True
            info = ctypes.cast(buf, ctypes.POINTER(_PRINTER_INFO_2W)).contents
            cap = w.DeviceCapabilitiesW(printer, info.pPortName or '',
                                        DC_DUPLEX, None, None)
            return bool(cap)
        finally:
            w.ClosePrinter(h)
    except Exception:
        return True  # 查询失败时不阻止打印


def convert_xls_to_xlsx(xls_path):
    """调用本机 Excel / WPS 把 .xls 另存为 .xlsx, 返回新文件路径(临时目录)"""
    if IS_MAC:
        raise RuntimeError(
            'mac 版暂不支持 .xls 自动转换。\n'
            '请先用 Excel/WPS 把文件另存为 .xlsx 再导入。')
    try:
        import pythoncom
        import win32com.client
    except Exception:
        raise RuntimeError(
            '本机 Python 组件(pywin32)加载失败, 无法自动转换 .xls。\n'
            '请先用 Excel/WPS 把文件另存为 .xlsx 再导入。')
    pythoncom.CoInitialize()
    app = None
    for progid in ('Excel.Application', 'KET.Application', 'ET.Application'):
        try:
            app = win32com.client.Dispatch(progid)
            break
        except Exception:
            continue
    if app is None:
        raise RuntimeError(
            '本机没有可用的 Excel 或 WPS, 无法自动转换 .xls。\n'
            '请先用 Excel/WPS 把文件另存为 .xlsx 再导入。')
    out = os.path.join(
        tempfile.gettempdir(),
        '发票打印助手_%s.xlsx' % time.strftime('%H%M%S'))
    try:
        app.Visible = False
        app.DisplayAlerts = False
        wb = app.Workbooks.Open(os.path.abspath(xls_path), 0, True)  # 只读打开
        try:
            wb.SaveAs(os.path.abspath(out), 51)  # 51 = xlsx
        finally:
            wb.Close(False)
    finally:
        app.Quit()
    return out


def extract_excel_attachments(path):
    """收集 xl/embeddings 里的 PDF 附件:
    直接的 .pdf, 或藏在 OLE 对象(.bin)里的 PDF(按 %PDF- 标记截取)"""
    out = []
    with zipfile.ZipFile(path) as zf:
        for name in zf.namelist():
            if not name.startswith('xl/embeddings/'):
                continue
            base = posixpath.basename(name)
            low = base.lower()
            try:
                data = zf.read(name)
            except Exception:
                continue
            if low.endswith('.pdf'):
                out.append((base, data))
            elif low.endswith('.bin'):
                i = data.find(b'%PDF-')
                if i >= 0:
                    j = data.rfind(b'%%EOF')
                    pdf = data[i:j + 5] if j > i else data[i:]
                    out.append((posixpath.splitext(base)[0] + '.pdf', pdf))
    return out


def render_pdf_pages(data, target_w=2200, max_pages=5):
    """把 PDF 逐页渲染为 PIL 图片(电子发票通常只有 1 页)"""
    import pypdfium2 as pdfium
    doc = pdfium.PdfDocument(data)
    try:
        imgs = []
        for i in range(min(len(doc), max_pages)):
            page = doc[i]
            scale = max(0.5, target_w / max(page.get_width(), 1.0))
            imgs.append(page.render(scale=scale).to_pil().convert('RGB'))
        return imgs
    finally:
        doc.close()


class _POINTL(ctypes.Structure):
    _fields_ = [('x', ctypes.c_long), ('y', ctypes.c_long)]


class _DEVMODE_U(ctypes.Union):
    """16 字节联合: 8 个 short(orientation..printquality) 与 POINTL/dword 重叠"""
    _fields_ = [('dmPosition', _POINTL),
                ('dmDisplayOrientation', ctypes.c_uint32),
                ('dmDisplayFixedOutput', ctypes.c_uint32),
                ('_shorts', ctypes.c_int16 * 8)]


class _DEVMODEW(ctypes.Structure):
    """DEVMODEW 完整布局(2 字节压缩对齐, 总 220 字节,
    偏移经驱动实际缓冲反向校验)"""
    _pack_ = 2
    _fields_ = [
        ('dmDeviceName', ctypes.c_wchar * 32),
        ('dmSpecVersion', ctypes.c_uint16),
        ('dmDriverVersion', ctypes.c_uint16),
        ('dmSize', ctypes.c_uint16),
        ('dmDriverExtra', ctypes.c_uint16),
        ('dmFields', ctypes.c_uint32),          # 72
        ('u', _DEVMODE_U),                      # 76..92
        ('dmColor', ctypes.c_int16),            # 92
        ('dmDuplex', ctypes.c_int16),           # 94
        ('dmYResolution', ctypes.c_int16),      # 96
        ('dmTTOption', ctypes.c_int16),         # 98
        ('dmCollate', ctypes.c_int16),          # 100
        ('dmFormName', ctypes.c_wchar * 32),    # 102
        ('dmLogPixels', ctypes.c_uint16),       # 134
        ('dmBitsPerPel', ctypes.c_uint32),
        ('dmPelsWidth', ctypes.c_uint32),
        ('dmPelsHeight', ctypes.c_uint32),
        ('dmDisplayFlags', ctypes.c_uint32),
        ('dmDisplayFrequency', ctypes.c_uint32),
        ('dmICMMethod', ctypes.c_uint32),
        ('dmICMIntent', ctypes.c_uint32),
        ('dmMediaType', ctypes.c_uint32),
        ('dmDitherType', ctypes.c_uint32),
        ('dmReserved1', ctypes.c_uint32),
        ('dmReserved2', ctypes.c_uint32),
        ('dmPanningWidth', ctypes.c_uint32),
        ('dmPanningHeight', ctypes.c_uint32),
    ]


def _devmode_buf(printer, hprinter):
    """取驱动默认 DEVMODE 完整缓冲(公共+私有), 校验布局并返回 (buf, dm)"""
    winspool = ctypes.WinDLL('winspool.drv')
    need = winspool.DocumentPropertiesW(None, hprinter, printer,
                                        None, None, 0)
    if not need:
        raise RuntimeError('读取打印机 [%s] 设置失败(驱动可能异常或未正确安装)'
                           % printer)
    buf = ctypes.create_string_buffer(need)
    winspool.DocumentPropertiesW(None, hprinter, printer, buf, None,
                                 DM_OUT_BUFFER)
    dm = ctypes.cast(buf, ctypes.POINTER(_DEVMODEW)).contents
    if dm.dmSize > ctypes.sizeof(_DEVMODEW):
        raise RuntimeError('DEVMODE 布局与驱动不匹配(dmSize=%d)'
                           % dm.dmSize)
    return buf, dm


def mac_print(plans, opts, printer, duplex, copies, progress=None, color='彩色'):
    """macOS 打印: 页面渲染成多页 PDF, 交给 CUPS(lp) 发送。
    双面: 打印机支持才发 -o sides=two-sided-long-edge(不支持则不发, 返回 False 提示用户);
    黑白: 软件灰度(任何打印机必然生效) + 驱动级单色选项双保险, 与 Windows 版一致。
    打印机拒收附加选项时, 去掉选项重发一次。返回 (双面是否生效, 黑白/彩色是否生效)。"""
    pages = []
    total = len(plans)
    for k, plan in enumerate(plans):
        page = render_page(plan, opts, PRINT_DPI)
        if color == '黑白':
            page = page.convert('L').convert('RGB')     # 软件灰度
        pages.append(page)
        if progress:
            progress(k + 1, total)
    pdf = os.path.join(tempfile.gettempdir(),
                       '发票打印助手_%s.pdf' % time.strftime('%H%M%S'))
    pages[0].save(pdf, save_all=True, append_images=pages[1:],
                  resolution=float(PRINT_DPI))
    want_duplex = bool(duplex and printer_supports_duplex(printer))
    base = [_cups_tool('lp'), '-d', printer, '-n', str(copies)]
    extras = ['-o', 'sides=' + ('two-sided-long-edge' if want_duplex
                                else 'one-sided')]
    if color == '黑白':
        extras += ['-o', 'print-color-mode=monochrome']
    try:
        r = None
        for extra in (extras, []):
            r = subprocess.run(base + extra + [pdf], capture_output=True,
                               text=True, encoding='utf-8', errors='replace',
                               timeout=180)
            if r.returncode == 0:
                break
    finally:
        try:
            os.remove(pdf)
        except Exception:
            pass
    if r is None or r.returncode != 0:
        raise RuntimeError('发送打印任务失败 [%s]\n%s'
                           % (printer, ((r.stderr or r.stdout or '').strip()
                                        if r else '')))
    return want_duplex, True


def gdi_print(plans, opts, printer, duplex, copies, progress=None, color=None,
              output=None):
    """纯 ctypes GDI 打印(不依赖 pywin32, 任何电脑打印按钮都可用)。
    双面/黑白/彩色写入 DEVMODE 并经驱动 DocumentProperties 校验合并;
    页面图像用 StretchDIBits 直绘。返回 (双面是否生效, 黑白/彩色是否生效)。"""
    winspool = ctypes.WinDLL('winspool.drv')
    gdi32 = ctypes.windll.gdi32
    gdi32.CreateDCW.restype = ctypes.c_void_p
    # 句柄/指针参数必须显式声明原型(c_int 会截断 64 位句柄)
    gdi32.StartDocW.restype = ctypes.c_int
    gdi32.StartDocW.argtypes = [ctypes.c_void_p, ctypes.c_void_p]
    for fn in ('StartPage', 'EndPage', 'EndDoc', 'DeleteDC'):
        f = getattr(gdi32, fn)
        f.restype = ctypes.c_int
        f.argtypes = [ctypes.c_void_p]
    gdi32.GetDeviceCaps.restype = ctypes.c_int
    gdi32.GetDeviceCaps.argtypes = [ctypes.c_void_p, ctypes.c_int]
    gdi32.SetStretchBltMode.restype = ctypes.c_int
    gdi32.SetStretchBltMode.argtypes = [ctypes.c_void_p, ctypes.c_int]
    gdi32.StretchDIBits.restype = ctypes.c_int
    gdi32.StretchDIBits.argtypes = [
        ctypes.c_void_p, ctypes.c_int, ctypes.c_int, ctypes.c_int,
        ctypes.c_int, ctypes.c_int, ctypes.c_int, ctypes.c_int,
        ctypes.c_int, ctypes.c_char_p, ctypes.c_void_p,
        ctypes.c_uint, ctypes.c_uint]

    hprinter = ctypes.c_void_p()
    if not winspool.OpenPrinterW(printer, ctypes.byref(hprinter), None):
        raise RuntimeError('无法连接打印机 [%s]\n请确认打印机已开机、'
                           '名称正确且本机有使用权限。' % printer)
    try:
        buf, dm = _devmode_buf(printer, hprinter)
        dm.u._shorts[0] = (DMORIENT_LANDSCAPE
                           if opts.get('direction', '纵向') == '横向'
                           else DMORIENT_PORTRAIT)   # dmOrientation 在联合体里
        dm.dmFields |= DM_ORIENTATION
        dm.dmDuplex = (DMDUP_VERTICAL if duplex else DMDUP_SIMPLEX)
        dm.dmFields |= DM_DUPLEX
        if color == '黑白':
            dm.dmColor = DMCOLOR_MONOCHROME
            dm.dmFields |= DM_COLOR
        elif color == '彩色':
            dm.dmColor = DMCOLOR_COLOR
            dm.dmFields |= DM_COLOR
        # 交给驱动校验合并(保留私有数据), 部分驱动需要两次合并
        winspool.DocumentPropertiesW(None, hprinter, printer, buf, buf,
                                     DM_IN_BUFFER | DM_OUT_BUFFER)
        winspool.DocumentPropertiesW(None, hprinter, printer, buf, buf,
                                     DM_IN_BUFFER | DM_OUT_BUFFER)
        want_duplex = DMDUP_VERTICAL if duplex else DMDUP_SIMPLEX
        want_color = (DMCOLOR_MONOCHROME if color == '黑白'
                      else DMCOLOR_COLOR)
        duplex_ok = dm.dmDuplex == want_duplex
        color_ok = (color == '黑白') or dm.dmColor == want_color
    finally:
        winspool.ClosePrinter(hprinter)

    hdc = gdi32.CreateDCW('WINSPOOL', printer, None, buf)
    if not hdc:
        raise RuntimeError('创建打印任务失败 [%s]\n'
                           '该打印机驱动可能不支持程序直接打印, '
                           '可尝试「导出 PDF」后手动打印。' % printer)
    total = len(plans)
    try:
        di = _DOCINFOW(ctypes.sizeof(_DOCINFOW),
                       '%s %s' % (APP_TITLE, time.strftime('%Y%m%d-%H%M%S')),
                       output, None, 0)
        if gdi32.StartDocW(hdc, ctypes.byref(di)) <= 0:
            raise RuntimeError('打印机 [%s] 拒绝了打印任务。' % printer)
        try:
            gdi32.SetStretchBltMode(hdc, COLORONCOLOR)
            pw = gdi32.GetDeviceCaps(hdc, PHYSICALWIDTH)
            ph = gdi32.GetDeviceCaps(hdc, PHYSICALHEIGHT)
            ox = gdi32.GetDeviceCaps(hdc, PHYSICALOFFSETX)
            oy = gdi32.GetDeviceCaps(hdc, PHYSICALOFFSETY)
            for copy in range(copies):
                for k, plan in enumerate(plans):
                    page = render_page(plan, opts, PRINT_DPI)
                    if color == '黑白':
                        # 软件灰度: 部分驱动(如爱普生)不接受驱动级黑白
                        page = page.convert('L').convert('RGB')
                    if gdi32.StartPage(hdc) <= 0:
                        raise RuntimeError('打印机 [%s] 开始新页失败。'
                                           % printer)
                    w, hgt = page.size
                    bmi = _BMIH(ctypes.sizeof(_BMIH), w, -hgt, 1, 32, 0,
                                0, 0, 0, 0, 0)     # 负高度 = 自上而下
                    bits = page.tobytes('raw', 'BGRX')
                    # GDI 坐标原点在"可打印区"左上角: 必须减去不可打印边距,
                    # 页面图像才能与纸张物理边缘对齐(否则内容整体右移/下移,
                    # 左侧留白翻倍、右侧被裁掉)
                    gdi32.StretchDIBits(hdc, -ox, -oy, pw, ph, 0, 0, w, hgt,
                                        bits, ctypes.byref(bmi),
                                        DIB_RGB_COLORS, SRCCOPY)
                    gdi32.EndPage(hdc)
                    page = None
                    if progress:
                        progress(copy * total + k + 1, total * copies)
        finally:
            gdi32.EndDoc(hdc)
    finally:
        try:
            gdi32.DeleteDC(hdc)
        except Exception:
            pass
    return duplex_ok, color_ok


# ---------------------------------------------------------------- 预览窗口

_ROT_ICON_B64 = (
    "iVBORw0KGgoAAAANSUhEUgAAABoAAAAaCAYAAACpSkzOAAAEVElEQVR42pVWwUsbTxh9O7sb"
    "NVGrqdCDh1aKGGwVEWMRDLSCV2/2oK0He+h/IBb04D/QQgwKgnrSix70XsqveGigtVUDUnpo"
    "Tw1oEMQSwd2deb+DziRr0qIfLCG7M9+bN/O97w1IJnktPM8jSW5sbDAej/P79+/8Wyil6Ps+"
    "lVIVn3Q6kp0OrkUQBHBdFzs7O3j16hXOzs6wvb2NyclJ/PjxA6enpwCAlpYW3L9/H/fu3YPj"
    "XKaRUsK2bVSNcka+75Mk9/b2eOfOHQKgZVmsr69nU1MTAYSehoYGplIpptNpnpyckCSllJpd"
    "iJEBklKSJH/+/MnW1lYCoG3bocS2bTMSiTASiVR8a21t5eLiotk3KWUlkAYpFApMJBIVIJZl"
    "VbDRTyQSoeu65v/o6CiLxeLV8akSkOd5SSklj46O2NPTQwCsqamhbdsUQhgQx3GYSCQ4NDTE"
    "oaEhdnR0UAgRYus4DgHw2bNnPD8/V0opSikvgU5PT5Mk+fnzZzY3N1ddtW3bbGpqYj6fN1sT"
    "BAFzuRynpqYYi8UIgEIIw+7Fixfqalz4jEjyz58/zGazzGQyfPnyJR8/fsyamhoDuLq6Sikl"
    "Ly4uQnWcy+XY3d1tFnUFpjY3N0nSy+fzJaAqOqBSir9+/eL29jZnZ2f57du3UGVJKY3mCoUC"
    "Ozo6CICu69KyLNXe3s6Li4sSoyAITGLP8+j7PvW7m4QG293dpeu6FELQtm0FgJubm6ViIFmx"
    "HRpYSskgCOj7vpFAtdAanJiY0AWlLMvi8+fPS4yWl5f54MED9vT0MJvNslxXN40gCKiU4ocP"
    "H/RZKQBsa2u7PKO5ublkbW2tOfC+vj7D5Dahz7hQKLCxsZEAFADW1tZ6IyMjnQCQFELQcRwK"
    "IZhIJKoWxk2BPM/jw4cPCUBd6cwD0Cnu3r0LIQSUUlBK6f4X+r1NKKUQBIGZL4RAPB6HGB8f"
    "RywWMyC/f//GycnJrQH0oo6Pj3F0dGTe1dfX4/Xr10CxWEw+evTItBkA3NraMj5z09CetL6+"
    "rrWkALCrq8sj2Smi0SgGBwdhWZbxkkwmA8uybs3KsiwsLCwAAIQQAICnT5+W/GhnZ8f0Kt21"
    "19bW+Dd9XQ89ZmVlxbQhIYQCwE+fPl3qqFgsJkkylUqZ7RNCMBaL8eN/H42mtGCVUqb8y0X8"
    "/v17RqNR6goGoIaHh0nSOzs7K3Xvr1+/Gka6/UejUS4tLf2TjZSSmUyGWos6h+M46uDgoARU"
    "3uvevn0bYqVF3N/fz/n5ee7u7jKfzzOfz/PLly989+4de3t7zbgyNpxPz6urIgnbhAabnp42"
    "Ex3HqbDsWCxm/Kea6QHgzMwMSaqrba30Iw2WTqdZ3pZc19WtP2Tv1208Go2ae4Pv+9UvJ9fB"
    "crkcR0dHQ8anAa7fIerq6jg2NsbDw8PyHP8GKgfTRfLmzRs+efKE8XicQggKIRiPxzkwMMCZ"
    "mRnu7+9XmxsC+h8Ml1wSFF6UMgAAAABJRU5ErkJggg=="
)


def _make_rotate_icon(size=26):
    """旋转按钮图标: 用户提供的回转箭头(嵌入 base64, 不依赖系统字体)"""
    img = Image.open(io.BytesIO(base64.b64decode(_ROT_ICON_B64)))
    if size != img.width:
        img = img.resize((size, size), Image.Resampling.LANCZOS)
    return ImageTk.PhotoImage(img)


class PagePreviewWindow(tk.Toplevel):
    def __init__(self, master, items, opts, side, on_confirm=None):
        super().__init__(master)
        self.title('排版预览')
        self.geometry('760x900')
        self._job = None            # 先初始化: 画布 Configure 事件早于其他属性
        self._pages = []          # 渲染好的 PIL 页面(渲染一次, 显示时缩放)
        self._labels = []
        self._plans = []
        self._opts = opts
        self._items = items
        self._on_confirm = on_confirm
        # 快照: 关闭未确认时回退到打开前的旋转状态
        self._snapshot = {id(it): int(getattr(it, 'user_rot', 0) or 0)
                          for it in items}
        self._confirmed = False
        self._rot_icon = _make_rotate_icon(22)   # 图标只建一次, 各按钮共用

        # 顶部工具条: 确认/撤销(虚拟控件, 不会被打印)
        bar = tk.Frame(self, bg='#3a3a3a')
        bar.pack(side='top', fill='x')
        tk.Label(bar, text='点发票右上角的旋转小按钮可手动旋转 (每次 90°)', bg='#3a3a3a',
                 fg='#ddd', font=('Microsoft YaHei UI', 10)).pack(
            side='left', padx=8, pady=4)
        tk.Button(bar, text='↺ 撤销全部', command=self._revert_all,
                  bg='#555', fg='white', relief='flat',
                  activebackground='#777', activeforeground='white',
                  font=('Microsoft YaHei UI', 10)).pack(side='right',
                                                        padx=6, pady=3)
        tk.Button(bar, text='✓ 确认调整', command=self._confirm_adjust,
                  bg='#1677ff', fg='white', relief='flat',
                  activebackground='#3d8bff', activeforeground='white',
                  font=('Microsoft YaHei UI', 10, 'bold')).pack(
            side='right', padx=6, pady=3)

        canvas = tk.Canvas(self, highlightthickness=0, bg='#6b6b6b')
        self._canvas = canvas
        vs = ttk.Scrollbar(self, orient='vertical', command=canvas.yview)
        frame = ttk.Frame(canvas)
        frame.bind('<Configure>',
                   lambda e: canvas.configure(scrollregion=canvas.bbox('all')))
        self._win = canvas.create_window((0, 0), window=frame, anchor='nw')
        canvas.bind('<Configure>', self._on_canvas_resize)
        canvas.configure(yscrollcommand=vs.set)
        canvas.pack(side='left', fill='both', expand=True)
        vs.pack(side='right', fill='y')
        # 滚轮: 用 bind_all 才能捕获子控件上的事件, 只响应本窗口
        self.bind_all('<MouseWheel>', self._on_wheel)

        loading = ttk.Label(frame, text='正在渲染页面 ...')
        loading.pack(pady=24)
        self._loading = loading
        self.update()

        plans = plan_pages(items, opts)
        self._plans = plans
        pw_full, ph_full = self._page_px()
        for k, plan in enumerate(plans):
            if side == '双面':
                cap = '第 %d 张纸 · %s' % (k // 2 + 1,
                                          '正面' if k % 2 == 0 else '反面')
            else:
                cap = '第 %d 页' % (k + 1)
            if not plan[2]:
                cap += '（空白）'        # 隔离产生的空白反面页
            tk.Label(frame, text=cap, bg='#5a5a5a', fg='white',
                     font=('Microsoft YaHei UI', 11, 'bold')).pack(
                fill='x', pady=(10, 2))
            page = render_page(plan, opts, 100)   # 高清渲染一次, 显示时再缩放
            self._pages.append(page)
            # 用 Canvas 而非 Label: 旋转图标作为画布元素永远置顶,
            # 不会出现 Label 换图后按钮需要鼠标悬停才重绘的丢失问题
            cv = tk.Canvas(frame, width=10, height=10,
                           highlightthickness=0, bg='#5a5a5a')
            cv.pack(pady=(0, 10))
            self._labels.append(cv)
        tk.Label(frame, text='共 %d 页' % len(plans), bg='#5a5a5a',
                 fg='white').pack(fill='x', pady=8)

    def _page_px(self):
        """预览渲染 dpi(100) 下的纸张像素尺寸(含方向)"""
        pw, ph = PAPERS_MM[self._opts['paper']]
        if self._opts.get('direction', '纵向') == '横向':
            pw, ph = ph, pw
        return mm2px(pw, 100), mm2px(ph, 100)

    def _rotate_item(self, item, page_idx):
        """点 ⟳: 该张图顺时针转 90°, 单页重渲染(手动旋转优先于智能旋转)"""
        item.user_rot = (int(getattr(item, 'user_rot', 0) or 0) + 90) % 360
        self._pages[page_idx] = render_page(self._plans[page_idx],
                                            self._opts, 100)
        self._display_pages()

    def _confirm_adjust(self):
        """确认调整: 保留当前旋转状态, 打印/导出按此预览执行"""
        self._confirmed = True
        if self._on_confirm:
            try:
                self._on_confirm()
            except Exception:
                pass
        self.destroy()

    def _revert_all(self):
        for it in self._items:
            it.user_rot = self._snapshot.get(id(it), 0)
        for k, plan in enumerate(self._plans):
            self._pages[k] = render_page(plan, self._opts, 100)
        self._display_pages()

    def _on_close(self):
        """未确认直接关闭: 回退全部手动旋转"""
        if not self._confirmed:
            for it in self._items:
                if id(it) in self._snapshot:
                    it.user_rot = self._snapshot[id(it)]
        self.destroy()

    def _display_pages(self):
        """页面按当前窗口宽度等比缩放并居中显示(四周留白)"""
        self._job = None
        try:
            if not self.winfo_exists():
                return
            if getattr(self, '_loading', None) is not None:
                self._loading.destroy()
                self._loading = None
            cw = max(self._canvas.winfo_width() - 40, 200)  # 两侧各留 20px
            for k, page in enumerate(self._pages):
                cv = self._labels[k]
                scale = min(cw / page.width, 1.0)
                nw = max(1, int(page.width * scale))
                nh = max(1, int(page.height * scale))
                cv.configure(width=nw, height=nh)
                cv.delete('all')
                ph = ImageTk.PhotoImage(
                    page.resize((nw, nh), Image.Resampling.LANCZOS))
                cv.image = ph                      # 防止 PhotoImage 被回收
                cv.create_image(nw // 2, nh // 2, image=ph)
                # 每格右上角旋转图标(画布元素, 永远置顶可见; 虚拟不打印)
                plan = self._plans[k]
                r, c, chunk = plan
                pw_full, ph_full = self._page_px()
                m = mm2px(self._opts['margin'], 100)
                g = mm2px(self._opts['gap'], 100)
                cwid = (pw_full - 2 * m - (c - 1) * g) / c
                chh = (ph_full - 2 * m - (r - 1) * g) / r
                for idx, it in enumerate(chunk):
                    rr, cc = divmod(idx, c)
                    x1 = m + cc * (cwid + g) + cwid
                    y0 = m + rr * (chh + g)
                    tag = 'rot_%d_%d' % (k, idx)
                    ic = cv.create_image(x1 * scale - 5, y0 * scale + 5,
                                         image=self._rot_icon, anchor='ne',
                                         tags=(tag,))
                    cv.tag_bind(ic, '<Button-1>',
                                lambda e, a=it, pi=k: self._rotate_item(a, pi))
                    cv.tag_bind(ic, '<Enter>',
                                lambda e: cv.configure(cursor='hand2'))
                    cv.tag_bind(ic, '<Leave>',
                                lambda e: cv.configure(cursor=''))
        except Exception:
            pass

    def _on_canvas_resize(self, e):
        """窗口宽度变化: 内容区跟随 + 防抖后重排页面"""
        try:
            self._canvas.itemconfigure(self._win, width=e.width)
        except Exception:
            pass
        if self._job:
            try:
                self.after_cancel(self._job)
            except Exception:
                pass
        self._job = self.after(150, self._display_pages)


# ---------------------------------------------------------------- 主界面

    def _on_wheel(self, e):
        """排版预览滚轮滚动"""
        try:
            if not self.winfo_exists() or \
                    e.widget.winfo_toplevel() is not self:
                return
            self._canvas.yview_scroll(-1 * (e.delta // 120 or 1), 'units')
        except Exception:
            pass


# ------------------------------------------------- 窗口落位(高分屏 / 小屏适配)

DEFAULT_WIN = (1360, 800)        # 100% 缩放下的默认客户区, 实际再乘 App.scale


class _RECT(ctypes.Structure):
    _fields_ = [('left', ctypes.c_long), ('top', ctypes.c_long),
                ('right', ctypes.c_long), ('bottom', ctypes.c_long)]


class _MONITORINFO(ctypes.Structure):
    _fields_ = [('cbSize', ctypes.c_ulong), ('rcMonitor', _RECT),
                ('rcWork', _RECT), ('dwFlags', ctypes.c_ulong)]


def _window_outer_rect(root):
    """窗口外框(含标题栏、边框)在屏幕上的矩形 (左, 上, 右, 下), 物理像素;
    窗口隐藏(withdraw)时也量得到; 非 Windows 或量不到返回 None"""
    if not IS_WIN:
        return None
    try:
        u32 = ctypes.windll.user32
        u32.GetParent.restype = ctypes.c_void_p
        u32.GetParent.argtypes = [ctypes.c_void_p]
        u32.GetWindowRect.argtypes = [ctypes.c_void_p, ctypes.POINTER(_RECT)]
        r = _RECT()
        if not u32.GetWindowRect(u32.GetParent(root.winfo_id()),
                                 ctypes.byref(r)):
            return None
        return (r.left, r.top, r.right, r.bottom)
    except Exception:
        return None


def _work_areas():
    """各显示器的工作区(物理像素, 已去掉任务栏) [(左, 上, 右, 下)], 主屏排最前。
    非 Windows 或取不到时返回 []"""
    if not IS_WIN:
        return []
    try:
        u32 = ctypes.windll.user32
        out = []

        def cb(hmon, _hdc, _rc, _data):
            mi = _MONITORINFO()
            mi.cbSize = ctypes.sizeof(_MONITORINFO)
            if u32.GetMonitorInfoW(hmon, ctypes.byref(mi)):
                w = mi.rcWork
                out.append((int(w.left), int(w.top), int(w.right),
                            int(w.bottom), int(mi.dwFlags) & 1))
            return 1

        enum_proc = ctypes.WINFUNCTYPE(ctypes.c_int, ctypes.c_void_p,
                                       ctypes.c_void_p, ctypes.c_void_p,
                                       ctypes.c_void_p)
        u32.EnumDisplayMonitors.restype = ctypes.c_int
        u32.EnumDisplayMonitors.argtypes = [ctypes.c_void_p, ctypes.c_void_p,
                                            enum_proc, ctypes.c_void_p]
        if not u32.EnumDisplayMonitors(None, None, enum_proc(cb), None):
            return []
        out.sort(key=lambda a: not a[4])           # 主屏(MONITORINFOF_PRIMARY)在前
        return [a[:4] for a in out]
    except Exception:
        return []


def _work_area_at(x, y):
    """点 (x, y) 所在显示器的工作区 (左, 上, 右, 下); 该点不在任何显示器上返回 None"""
    if not IS_WIN:
        return None
    try:
        u32 = ctypes.windll.user32
        u32.MonitorFromPoint.restype = ctypes.c_void_p
        u32.MonitorFromPoint.argtypes = [_POINTL, ctypes.c_ulong]
        u32.GetMonitorInfoW.restype = ctypes.c_int
        u32.GetMonitorInfoW.argtypes = [ctypes.c_void_p,
                                        ctypes.POINTER(_MONITORINFO)]
        hmon = u32.MonitorFromPoint(_POINTL(int(x), int(y)), 0)   # 不在任何屏上则 NULL
        if not hmon:
            return None
        mi = _MONITORINFO()
        mi.cbSize = ctypes.sizeof(_MONITORINFO)
        if not u32.GetMonitorInfoW(hmon, ctypes.byref(mi)):
            return None
        w = mi.rcWork
        return (int(w.left), int(w.top), int(w.right), int(w.bottom))
    except Exception:
        return None


def _display_info(tkwin):
    """显示缩放与屏幕信息(物理像素), 写进自检报告用: 高分屏显示不全时, 同事发回报告
    就知道那台电脑的缩放比例和可用区域"""
    dpi = tkwin.winfo_fpixels('1i')
    areas = _work_areas()
    return '显示缩放: %d%% (%d DPI), 主屏 %dx%d%s' % (
        round(dpi * 100.0 / 96.0), round(dpi),
        tkwin.winfo_screenwidth(), tkwin.winfo_screenheight(),
        (', 可用区域 %dx%d' % (areas[0][2] - areas[0][0],
                              areas[0][3] - areas[0][1]))
        if areas else '')


def _parse_geometry(g):
    """'宽x高+X+Y' -> (宽, 高, X, Y); 格式不对返回 None。
    注意负坐标时 Tk 写成 '+-36'(如最大化时的 '宽x高+-8+-8'), 要认得"""
    m = re.match(r'^\s*(\d+)x(\d+)(\+?-?\d+)(\+?-?\d+)\s*$', str(g or ''))
    if not m:
        return None

    def num(s):
        return int(s[1:] if s.startswith('+') else s)
    return (int(m.group(1)), int(m.group(2)),
            num(m.group(3)), num(m.group(4)))


class App:
    def __init__(self, root):
        self.root = root
        root.title('%s %s' % (APP_TITLE, APP_VERSION))
        # 高分屏缩放系数: 按 DPI 将所有像素尺寸等比放大(字体为磅值, Tk 自动缩放)
        try:
            self.scale = max(1.0, root.winfo_fpixels('1i') / 96.0)
        except Exception:
            self.scale = 1.0
        self._saved_geometry = None      # settings.json 里记住的窗口几何(落位时校验)
        # 建界面、量尺寸期间先不显示窗口: 否则会先按默认尺寸闪一下再挪到位
        self._hidden_for_layout = str(root.state()) != 'withdrawn'
        if self._hidden_for_layout:
            root.withdraw()
        root.geometry('%dx%d' % (int(DEFAULT_WIN[0] * self.scale),
                                 int(DEFAULT_WIN[1] * self.scale)))
        style = ttk.Style()
        try:
            style.theme_use('vista')
        except tk.TclError:
            pass
        style.configure('Treeview', rowheight=int(30 * self.scale),
                        font=('Microsoft YaHei UI', 10))

        # 全局字体统一调大 1 号(系统默认 9 -> 10): 未显式指定字体的控件走这些命名字体
        try:
            import tkinter.font as tkfont
            for fname in ('TkDefaultFont', 'TkTextFont', 'TkHeadingFont',
                          'TkMenuFont', 'TkTooltipFont'):
                f = tkfont.nametofont(fname)
                sz = f.actual('size')
                f.configure(size=sz + 1 if sz > 0 else sz - 1)
        except Exception:
            pass

        self.items = []          # ImageItem 有序列表(即打印顺序)
        self.iid_map = {}        # tree iid -> items 下标
        self.runs_map = {}       # 组 iid -> (起, 止) 下标区间
        self._preview_img = None
        self._preview_item = None    # 当前预览的图片
        self._preview_job = None     # 预览重绘防抖
        self._lightbox = None        # 大图查看弹窗
        self._col_resize = None      # 表头列宽拖动状态
        self._hover_after = None      # 悬停定时器
        self._hover_popup = None      # 悬停小图弹窗
        self._hover_shown_for = None  # 当前弹窗对应的图片 id()
        self._hover_cache = {}        # id(item) -> 缩略图 PhotoImage
        self._ocr_cache = load_ocr_cache()
        self._ocr_running = False
        self._dnd_stat = (0, 0)        # 拖放注册统计 (成功, 失败), 自检用

        # ---- 状态变量
        self.xlsx_path = tk.StringVar(value='(未导入)')
        self.side_var = tk.StringVar(value='单面')
        self.layout_var = tk.StringVar(value='half')
        self.arr_var = tk.StringVar(value='自动')
        self.paper_var = tk.StringVar(value='A4')
        self.direction_var = tk.StringVar(value='纵向')
        self.rotate_var = tk.BooleanVar(value=True)
        self.margin_var = tk.IntVar(value=5)
        self.gap_var = tk.IntVar(value=5)
        self.sep_var = tk.BooleanVar(value=True)
        self.label_var = tk.BooleanVar(value=True)
        self.copies_var = tk.IntVar(value=1)
        self.color_var = tk.StringVar(value='彩色')
        self.printer_var = tk.StringVar()

        self._load_settings()
        self._build_ui()
        self._register_drop()   # 必须在全部控件建好后注册, 否则子控件收不到拖放
        self.root.bind('<Control-v>', self.on_paste_files)   # 备用导入通道
        self.root.bind('<Control-V>', self.on_paste_files)
        self.refresh_printers()
        self.refresh_summary()
        root.protocol('WM_DELETE_WINDOW', self.on_close)
        # 布局真正算完之后才能量: 底部区内容需要多高、窗口边框+标题栏占多少
        root.update_idletasks()
        self._fit_bottom_height()
        self._place_window()
        if self._hidden_for_layout:
            root.deiconify()

    # ---------------- 界面搭建

    def _build_ui(self):
        top = ttk.Frame(self.root, padding=(8, 6))
        top.pack(fill='x')
        ttk.Button(top, text='📂 导入 Excel',
                   command=self.do_import).pack(side='left', padx=(0, 8))
        ttk.Button(top, text='🖼 添加图片文件',
                   command=self.add_image_files).pack(side='left', padx=(0, 8))
        ttk.Button(top, text='📥 备用金报销模版下载',
                   command=self.download_template).pack(side='left', padx=(0, 8))
        ttk.Label(top, textvariable=self.xlsx_path,
                  foreground='#555').pack(side='left', padx=8)

        # 中部: 左列表 | 竖线A(拖动控左宽) | 弹性空隙 | 竖线B(拖动控右宽) | 右预览
        # 两根竖线各自独立, 拖动互不影响另一侧的宽度
        body = ttk.Frame(self.root)
        self.body = body
        body.pack(fill='both', expand=True, padx=8, pady=(0, 4))

        # ---- 左侧: 图片列表 (宽度 = 窗口的 62%, 随窗口等比伸缩)
        # 中间不留任何可见分隔线: 两侧边框各自描述边界, 中间就是背景留白
        left = tk.Frame(body, highlightthickness=2,
                        highlightbackground='#a8a8a8')
        left.place(relx=0, rely=0, relwidth=0.62, relheight=1.0, width=-6)
        self.left_panel = left

        btns = ttk.Frame(left)
        btns.pack(fill='x', padx=3, pady=(3, 0))
        for text, cmd in (('全选', lambda: self.select_all(True)),
                          ('全不选', lambda: self.select_all(False)),
                          ('反选', self.invert_selection),
                          ('清空', self.clear_all)):
            ttk.Button(btns, text=text, width=8, command=cmd).pack(
                side='left', padx=(0, 4))
        # 汇总: 与按钮同一行, 顶着表格右侧显示
        self.summary_var = tk.StringVar(value='未导入数据')
        ttk.Label(btns, textvariable=self.summary_var, foreground='#0a6',
                  anchor='e').pack(side='right', fill='x', expand=True,
                                   padx=(0, 18))

        cols = ('info',)
        self.tree = ttk.Treeview(left, columns=cols, show='tree headings')
        self.tree.heading('#0', text='订单 / 图片 (点行勾选 · 点信息列预览)')
        self.tree.heading('info', text='信息')
        self.tree.column('#0', width=int(480 * self.scale), stretch=False)
        # 信息列是固定宽: 必须随缩放放大, 否则高 DPI 下购买方名称只显示得下七八个字
        self.tree.column('info', width=int(230 * self.scale), stretch=False)
        vs = ttk.Scrollbar(left, orient='vertical', command=self.tree.yview)
        self.tree.configure(yscrollcommand=vs.set)
        self.tree.pack(side='left', fill='both', expand=True,
                       padx=(3, 0), pady=3)
        vs.pack(side='left', fill='y', padx=(0, 3))

        self.tree.bind('<Button-1>', self.on_tree_click)
        self.tree.bind('<ButtonRelease-1>', self._on_tree_release)
        self.tree.bind('<Configure>', self._on_tree_configure)
        self.tree.bind('<space>', self.on_tree_space)
        self.tree.bind('<Motion>', self.on_tree_motion)
        self.tree.bind('<Leave>', self.on_tree_leave)
        self.tree.bind('<MouseWheel>', self.on_tree_wheel)
        self.tree.bind('<Double-1>', self._set_buyer_dbl)     # 双击行: 手动设置购买方
        self.tree.bind('<<TreeviewSelect>>', self.on_tree_select)


        # ---- 右侧: 预览 (宽度 = 窗口的 38%, 随窗口等比伸缩)
        right = tk.Frame(body, highlightthickness=2,
                         highlightbackground='#a8a8a8')
        right.place(relx=0.62, x=10, rely=0, relwidth=0.38, relheight=1.0,
                    width=-10)
        self.right_panel = right

        pf = ttk.Labelframe(right, text='图片预览 (点击左侧列表查看)')
        pf.pack(fill='both', expand=True, padx=3, pady=3)
        self.preview = tk.Canvas(pf, bg='white', highlightthickness=0)
        self.preview.pack(fill='both', expand=True, padx=4, pady=4)
        self.preview.bind('<Configure>', self._on_preview_resize)
        self.preview.bind('<Button-1>', self._on_preview_click)

        # ---- 底部通栏: 排版设置(宽度随左表) + 打印(宽度随右预览)
        bottom = ttk.Frame(self.root, height=128)
        bottom.pack(fill='x', padx=8, pady=(0, 4))
        bottom.pack_propagate(False)
        self.bottom = bottom

        self.bottom_left = ttk.Frame(bottom)
        self.bottom_left.place(relx=0, rely=0, relwidth=0.62, relheight=1.0,
                               width=-6)
        sf = ttk.Labelframe(self.bottom_left, text='排版设置')
        sf.pack(fill='both', expand=True)
        row1 = ttk.Frame(sf)
        row1.pack(fill='x', padx=6, pady=3)
        ttk.Label(row1, text='打印面:').pack(side='left')
        for v in ('单面', '双面'):
            ttk.Radiobutton(row1, text=v, value=v, variable=self.side_var,
                            command=self.refresh_summary).pack(
                side='left', padx=(6, 2))
        ttk.Label(row1, text='   每页张数:').pack(side='left')
        for text, v in (('整页', 'full'), ('1/2', 'half'),
                        ('1/4', 'quarter'), ('1/8', 'eighth')):
            ttk.Radiobutton(row1, text=text, value=v, variable=self.layout_var,
                            command=self.refresh_summary).pack(
                side='left', padx=(6, 2))
        ttk.Label(row1, text='   纸张方向:').pack(side='left')
        for v in ('纵向', '横向'):
            ttk.Radiobutton(row1, text=v, value=v, variable=self.direction_var,
                            command=self.refresh_summary).pack(
                side='left', padx=(6, 2))

        row2 = ttk.Frame(sf)
        row2.pack(fill='x', padx=6, pady=3)
        ttk.Label(row2, text='排列:').pack(side='left')
        for v in ('自动', '上下', '左右'):
            ttk.Radiobutton(row2, text=v, value=v, variable=self.arr_var,
                            command=self.refresh_summary).pack(
                side='left', padx=(6, 2))
        ttk.Label(row2, text='   纸张:').pack(side='left')
        ttk.Combobox(row2, textvariable=self.paper_var, width=7,
                     values=list(PAPERS_MM), state='readonly').pack(
            side='left', padx=(4, 12))
        ttk.Label(row2, text='页边距mm:').pack(side='left')
        ttk.Spinbox(row2, textvariable=self.margin_var, from_=0, to=30,
                    width=4, command=self.refresh_summary).pack(
            side='left', padx=(4, 12))
        ttk.Label(row2, text='间距mm:').pack(side='left')
        ttk.Spinbox(row2, textvariable=self.gap_var, from_=0, to=30,
                    width=4, command=self.refresh_summary).pack(side='left', padx=4)

        row3 = ttk.Frame(sf)
        row3.pack(fill='x', padx=6, pady=3)
        ttk.Checkbutton(row3, text='绘制分隔框线', variable=self.sep_var,
                        command=self.refresh_summary).pack(side='left')
        ttk.Checkbutton(row3, text='打印信息标签(名称/用途/金额/发票)',
                        variable=self.label_var,
                        command=self.refresh_summary).pack(side='left', padx=12)
        ttk.Checkbutton(row3, text='自动旋转图片(横放更省纸)',
                        variable=self.rotate_var,
                        command=self.refresh_summary).pack(side='left', padx=12)
        ttk.Label(row3, text='份数:').pack(side='left')
        ttk.Spinbox(row3, textvariable=self.copies_var, from_=1, to=99,
                    width=4).pack(side='left', padx=4)

        self.bottom_right = ttk.Frame(bottom)
        self.bottom_right.place(relx=0.62, x=10, rely=0, relwidth=0.38,
                                relheight=1.0)
        pf2 = ttk.Labelframe(self.bottom_right, text='打印')
        pf2.pack(fill='both', expand=True)
        # 底部区的高度由这两个面板的内容决定(见 _fit_bottom_height), 不能写死:
        # 字体随系统缩放变大而高度不变的话, 最后一行(开始打印等按钮)会被裁掉
        self._bottom_boxes = (sf, pf2)
        prow = ttk.Frame(pf2)
        prow.pack(fill='x', padx=6, pady=3)
        ttk.Label(prow, text='打印机:').pack(side='left')
        self.printer_cb = ttk.Combobox(prow, textvariable=self.printer_var,
                                       state='readonly')
        self.printer_cb.pack(side='left', fill='x', expand=True, padx=4)
        ttk.Button(prow, text='刷新', width=5,
                   command=self.refresh_printers).pack(side='left')

        crow = ttk.Frame(pf2)
        crow.pack(fill='x', padx=6, pady=(0, 3))
        ttk.Label(crow, text='打印色彩:').pack(side='left')
        for v in ('彩色', '黑白'):
            ttk.Radiobutton(crow, text=v, value=v,
                            variable=self.color_var).pack(side='left', padx=(6, 2))
        ttk.Label(crow, text='(黑白由打印机驱动转换)',
                  foreground='#888').pack(side='left', padx=(8, 0))

        brow = ttk.Frame(pf2)
        brow.pack(fill='x', padx=6, pady=(3, 6))
        ttk.Button(brow, text='👁 预览排版',
                   command=self.show_page_preview).pack(side='left')
        ttk.Button(brow, text='导出 PDF',
                   command=self.export_pdf).pack(side='left', padx=8)
        self.print_btn = ttk.Button(brow, text='🖨 开始打印',
                                    command=self.start_print)
        self.print_btn.pack(side='right')
        self.status_var = tk.StringVar(value='就绪 · %s%s' % (
            APP_VERSION, ' · 可拖入 Excel/图片导入' if HAS_DND else ''))
        ttk.Label(self.root, textvariable=self.status_var, anchor='w',
                  relief='sunken', padding=(6, 2)).pack(fill='x', side='bottom')

    # ---------------- 数据操作

    def _status(self, msg):
        self.status_var.set(msg)
        self.root.update_idletasks()

    def load_items(self, items, src_label):
        for it in items:
            if it.pil is None:
                it.pil = load_pil_image(it.data, it.filename)
            # 保留原始字节(it.data), 供后台 OCR 识别购买方使用
        self.items.extend(items)
        self.xlsx_path.set(src_label)
        self.rebuild_tree()
        self.refresh_summary()
        self._status('已加载 %d 张图片' % len(items))
        if self.items:
            first = [iid for iid in self.tree.get_children('')]
            if first:
                kids = self.tree.get_children(first[0])
                if kids:
                    self.tree.selection_set(kids[0])
        self.start_ocr_backfill()

    def do_import(self):
        path = filedialog.askopenfilename(
            title='选择报销 Excel',
            filetypes=[('Excel 工作簿', '*.xlsx *.xlsm *.xls'),
                       ('所有文件', '*.*')])
        if path:
            self._import_path(path)

    def _import_path(self, path):
        if not os.path.isfile(path):
            messagebox.showerror('导入失败', '文件不存在:\n%s' % path)
            return
        # 线路分工: 「导入 Excel」按钮只认 Excel/PDF, 图片请走添加按钮或拖入
        ext = os.path.splitext(path)[1].lower()
        if ext in _image_extensions():
            messagebox.showinfo(
                '提示', '这是图片文件。\n请用「🖼 添加图片文件」按钮添加, '
                        '或直接拖入窗口。')
            self._status('「导入 Excel」不支持图片, 已忽略')
            return
        if path.lower().endswith('.pdf'):
            self._import_pdf(path)
            return
        src_label = os.path.basename(path)
        try:
            self._status('正在解析 Excel ...')
            self.root.config(cursor='watch')
            self.root.update()
            if path.lower().endswith('.xls'):
                self._status('正在转换 .xls (需要本机装有 Excel 或 WPS) ...')
                self.root.update()
                path = convert_xls_to_xlsx(path)
            raw = extract_excel_images(path)
            items = group_items(path, raw) if raw else []
            n_att = self._load_attachments(path)
            if not items and not n_att:
                messagebox.showinfo(
                    '未找到内容', '该 Excel 里没有嵌入图片, 也没有 PDF 附件。\n'
                    '注意: 以“链接文件”方式插入的图片无法提取, 请直接嵌入。')
                self._status('未找到内容')
                return
            self.load_items(items, '📄 ' + src_label + ' (%d 张图片%s)'
                            % (len(items),
                               ', %d 页 PDF 附件' % n_att if n_att else ''))
        except Exception:
            messagebox.showerror('导入失败', traceback.format_exc())
            self._status('导入失败')
        finally:
            self.root.config(cursor='')

    def _load_attachments(self, path):
        """把 Excel 内嵌 PDF 附件渲染成图片追加到列表, 返回页数"""
        try:
            atts = extract_excel_attachments(path)
        except Exception:
            return 0
        if not atts:
            return 0
        if not HAS_PDFIUM:
            messagebox.showwarning(
                '发现 PDF 附件',
                'Excel 里有 %d 个 PDF 附件, 但未安装 pypdfium2, '
                '无法转成图片打印。\n可执行: pip install pypdfium2' % len(atts))
            return 0
        added = 0
        for name, data in atts:
            try:
                pages = render_pdf_pages(data)
            except Exception:
                continue
            label = 'PDF·%s' % os.path.splitext(name)[0][:30]
            for i, pil in enumerate(pages):
                self.items.append(ImageItem(
                    sheet='PDF附件', row=0, col=0,
                    filename='%s 第%d页' % (name, i + 1),
                    data=b'', pil=pil, label=label))
                added += 1
        return added

    def add_image_files(self):
        paths = filedialog.askopenfilenames(
            title='选择图片/PDF(可多选)',
            filetypes=[('图片/PDF 文件',
                        ' '.join('*' + e for e in _image_extensions()) + ' *.pdf'),
                       ('所有文件', '*.*')])
        self._append_image_files(paths)

    def _import_pdf(self, path):
        """PDF 发票: 按页渲染导入, 后台自动 OCR 购买方"""
        try:
            self._status('正在解析 PDF ...')
            self.root.config(cursor='watch')
            self.root.update()
            items = _load_pdf_pages(path)
            if not items:
                messagebox.showinfo('提示', '该 PDF 没有可显示的页面。')
                return
            self.load_items(items, '📄 ' + os.path.basename(path)
                            + ' (PDF %d 页)' % len(items))
            self._status('PDF 已导入: 发票图片将自动识别购买方')
        except Exception:
            messagebox.showerror('导入失败', traceback.format_exc())
            self._status('PDF 导入失败')
        finally:
            self.root.config(cursor='')

    def _append_image_files(self, paths):
        """兼容旧调用: 交由统一入口处理(PDF 会按页展开)"""
        # 线路分工: 「添加图片文件」不收 Excel, 给出明确指引
        excels = [p for p in paths
                  if os.path.splitext(p)[1].lower() in ('.xlsx', '.xlsm',
                                                        '.xls')]
        if excels:
            messagebox.showinfo(
                '提示', 'Excel 文件请用「📂 导入 Excel」按钮或直接拖入窗口,\n'
                        '已忽略 %d 个 Excel。' % len(excels))
            self._status('「添加图片文件」不支持 Excel, 已忽略')
        paths = [p for p in paths
                 if os.path.splitext(p)[1].lower() not in ('.xlsx', '.xlsm',
                                                           '.xls')]
        pdfs = [p for p in paths if os.path.splitext(p)[1].lower() == '.pdf']
        rest = [p for p in paths if os.path.splitext(p)[1].lower() != '.pdf']
        if pdfs:
            items = []
            for p in pdfs:
                items += _load_pdf_pages(p)
            if items:
                self.load_items(items, '📄 已导入 %d 个 PDF (%d 页)'
                                % (len(pdfs), len(items)))
        if rest:
            self._append_image_files_inner(rest)

    def _append_image_files_inner(self, paths):
        items = []
        for p in paths:
            try:
                with open(p, 'rb') as f:
                    data = f.read()
            except OSError:
                continue
            items.append(ImageItem(sheet='手动添加', row=0, col=0,
                                   filename=os.path.basename(p), data=data,
                                   label='手动添加'))
        if items:
            self.load_items(items, '已追加 %d 张本地图片' % len(items))

    def download_template(self):
        """导出内置的备用金报销模版"""
        src = embedded_template_path()
        if not src:
            messagebox.showerror(
                '模板缺失',
                '软件内未找到内置模板文件(%s)。\n请联系软件提供者重新打包。'
                % TEMPLATE_FILE)
            return
        dst = filedialog.asksaveasfilename(
            title='保存备用金报销模版',
            initialfile=TEMPLATE_FILE,
            defaultextension='.xlsx',
            filetypes=[('Excel 工作簿', '*.xlsx')])
        if not dst:
            return
        try:
            shutil.copyfile(src, dst)
        except Exception as e:
            messagebox.showerror('保存失败', str(e))
            return
        if messagebox.askyesno(
                '模板下载完成', '已保存到:\n%s\n\n是否立即打开所在文件夹?' % dst):
            try:
                os.startfile(os.path.dirname(dst))
            except Exception:
                pass

    # ---------------- 列表勾选/排序

    def rebuild_tree(self):
        self._hover_cancel()
        self._hide_hover()
        self.tree.delete(*self.tree.get_children())
        self.iid_map.clear()
        self.runs_map.clear()
        i = gi = 0
        n = len(self.items)
        while i < n:
            j = i
            label = self.items[i].label
            while j < n and self.items[j].label == label:
                j += 1
            chunk = self.items[i:j]
            gid = 'g%d' % gi
            gi += 1
            self.runs_map[gid] = (i, j)
            nsel = sum(1 for it in chunk if it.selected)
            glyph = '☑' if nsel == len(chunk) else ('▣' if nsel else '☐')
            self.tree.insert('', 'end', gid,
                             text=' %s  %s' % (glyph, group_display(chunk)),
                             values=('%d 张' % len(chunk),), open=True)
            for k in range(i, j):
                it = self.items[k]
                iid = 'i%d' % k
                self.iid_map[iid] = k
                g = '☑' if it.selected else '☐'
                fname = it.filename
                parts = []
                if it.col_header:
                    parts.append(it.col_header[:10])
                if it.buyer:
                    parts.append(it.buyer)      # 购买方显示在信息栏
                info = ' · '.join(parts)
                self.tree.insert(gid, 'end', iid,
                                 text='   %s %s' % (g, fname),
                                 values=(info,))
            i = j

    def toggle_iid(self, iid):
        if iid in self.runs_map:
            st, en = self.runs_map[iid]
            newv = not all(it.selected for it in self.items[st:en])
            for it in self.items[st:en]:
                it.selected = newv
        elif iid in self.iid_map:
            it = self.items[self.iid_map[iid]]
            it.selected = not it.selected
        else:
            return
        self.rebuild_tree()
        self.refresh_summary()

    def select_all(self, val):
        for it in self.items:
            it.selected = val
        self.rebuild_tree()
        self.refresh_summary()

    def invert_selection(self):
        for it in self.items:
            it.selected = not it.selected
        self.rebuild_tree()
        self.refresh_summary()

    def clear_all(self):
        """一键清空已加载的表格数据"""
        self.items.clear()
        self._preview_item = None
        self._preview_img = None
        self._hover_cache.clear()
        self.preview.delete('all')
        self.rebuild_tree()
        self.refresh_summary()
        self._status('已清空全部数据, 可重新导入')

    # ---------------- 事件

    def _near_col_boundary(self, x):
        """鼠标是否在表头“订单/图片 | 信息”列分隔线附近(±5px)"""
        edge = self.tree.winfo_width() - self.tree.column('info', 'width')
        return abs(x - edge) <= 5

    def _on_tree_release(self, _e):
        self._col_resize = None

    def _on_tree_configure(self, _e):
        """面板宽度变化时, 让“订单/图片”列自动填满(信息列固定)"""
        if getattr(self, '_col_resize', None):
            return
        w = self.tree.winfo_width() - self.tree.column('info', 'width') - 2
        if w > 150 and abs(self.tree.column('#0', 'width') - w) > 2:
            self.tree.column('#0', width=w)

    def on_tree_click(self, e):
        self._hover_cancel()
        self._hide_hover()
        # 表头分隔线: 进入列宽拖动模式(ttk 原生不支持, 手动实现)
        try:
            region = self.tree.identify_region(e.x, e.y)
        except Exception:
            region = ''
        if region == 'separator' or (
                region == 'heading' and self._near_col_boundary(e.x)):
            self._col_resize = '#0'
            return 'break'
        iid = self.tree.identify_row(e.y)
        col = self.tree.identify_column(e.x)
        if not iid:
            return
        if col == '#0':
            # 点标题列任意位置 = 勾选/取消 (组=整组切换, 子项=单选)
            self.toggle_iid(iid)
            if iid in self.iid_map:
                self.show_item_preview(self.items[self.iid_map[iid]])
            elif iid in self.runs_map:
                self.show_item_preview(self.items[self.runs_map[iid][0]])
            return 'break'
        # 点信息列 = 仅选中预览, 不改变勾选

    def on_tree_space(self, _e):
        self._hover_cancel()
        self._hide_hover()
        sel = self.tree.selection()
        if sel:
            self.toggle_iid(sel[0])

    def on_tree_select(self, _e=None):
        sel = self.tree.selection()
        if not sel:
            return
        iid = sel[0]
        if iid in self.iid_map:
            self.show_item_preview(self.items[self.iid_map[iid]])
        elif iid in self.runs_map:      # 选中组时预览第一张
            st, _en = self.runs_map[iid]
            self.show_item_preview(self.items[st])

    # ---------------- 拖放导入

    def _register_drop(self):
        """整个窗口(含所有子控件)注册为拖放目标; 必须在建完全部 UI 后调用"""
        n_ok = n_fail = 0
        first_err = None
        if HAS_DND:

            def walk(w):
                yield w
                for c in w.winfo_children():
                    yield from walk(c)

            for w in list(walk(self.root)):
                try:
                    w.drop_target_register(DND_FILES)
                    # 必须用 dnd_bind! tkdnd 事件带自定义 % 替换字段
                    # (见 _substitute_dnd), 标准 bind 的解析器会直接抛
                    # "expected integer but got %#" 导致回调永远不执行
                    w.dnd_bind('<<Drop>>', self.on_drop)
                    # 悬停反馈: 拖着文件进入窗口时状态栏提示, 便于确认事件到达
                    w.dnd_bind('<<DropEnter>>', self._on_drag_enter)
                    w.dnd_bind('<<DropLeave>>', self._on_drag_leave)
                    n_ok += 1
                except Exception as ex:
                    n_fail += 1
                    if first_err is None:
                        first_err = repr(ex)
        self._dnd_stat = (n_ok, n_fail)
        is_admin = False
        try:
            is_admin = bool(ctypes.windll.shell32.IsUserAnAdmin())
        except Exception:
            pass
        _dnd_log('启动 %s HAS_DND=%s 注册成功=%d 失败=%d %s管理员运行=%s'
                 % (APP_VERSION, HAS_DND, n_ok, n_fail,
                    ('首错:%s ' % first_err) if first_err else '', is_admin))
        if is_admin:
            # UIPI: 普通权限的资源管理器向管理员进程拖放会被 Windows 拦截,
            # 逐窗口放行 WM_DROPFILES(0x233)/WM_COPYGLOBALDATA(0x4A)
            allowed = 0
            try:
                u32 = ctypes.windll.user32

                def walk2(w):
                    yield w
                    for c in w.winfo_children():
                        yield from walk2(c)

                for w in walk2(self.root):
                    try:
                        hwnd = w.winfo_id()
                        if u32.ChangeWindowMessageFilterEx(hwnd, 0x0233, 1,
                                                           None):
                            allowed += 1
                        u32.ChangeWindowMessageFilterEx(hwnd, 0x004A, 1, None)
                    except Exception:
                        pass
            except Exception:
                pass
            _dnd_log('管理员模式: 对 %d 个窗口放行拖放消息(0x233/0x4A)' % allowed)
            self.root.after(
                1200, self._status,
                '管理员模式: 若拖入无效请改从文件夹拖放, 或用 Ctrl+V 粘贴导入')

    def _on_drag_enter(self, _e):
        self._status('松开鼠标即可导入')

    def _on_drag_leave(self, _e):
        self._status('就绪')

    def _parse_drop_paths(self, data):
        """解析 tkdnd 的文件列表: 带空格的路径是 {花括号} 组, 其余取无空白连续段.
        不能用 tk.splitlist —— 无空格路径里的反斜杠会被 Tcl 当转义序列吃掉
        (实测 D:\26 -> 0x16), 导致 os.path.isfile 全部失败而静默丢弃"""
        paths = []
        for m in re.finditer(r'\{([^{}]*)\}|(\S+)', data):
            p = m.group(1) if m.group(1) is not None else m.group(2)
            if p and p not in paths:
                paths.append(p)
        return paths

    def _collect_dir_files(self, folder, out):
        """递归收集文件夹内支持的文件(xlsx/pdf/图片), 追加到 out, 返回收集数"""
        n0 = len(out)
        for root, dirs, files in os.walk(folder):
            dirs[:] = [d for d in dirs if not d.startswith(('.', '$'))]
            for fn in sorted(files):
                if len(out) - n0 >= 500:   # 单次拖入上限, 防误拖整个盘
                    self._status('文件夹内容过多, 仅导入前 500 个文件')
                    return len(out) - n0
                ext = os.path.splitext(fn)[1].lower()
                if (ext in ('.xlsx', '.xlsm', '.xls', '.pdf')
                        or ext in _image_extensions()):
                    out.append(os.path.join(root, fn))
        return len(out) - n0

    def on_drop(self, e):
        """拖入文件或文件夹: Excel 走导入, PDF 按页展开, 图片走追加;
        拖入文件夹时递归展开里面全部支持文件(含子文件夹)"""
        _dnd_log('收到拖放事件: %r' % getattr(e, 'data', '<无data>'))
        try:
            paths = []
            for p in self._parse_drop_paths(e.data):
                if os.path.isfile(p):
                    paths.append(p)
                elif os.path.isdir(p):
                    n = self._collect_dir_files(p, paths)
                    _dnd_log('展开文件夹 %s: 收集 %d 个文件' % (p, n))
        except Exception as ex:
            self._status('拖入处理失败: %r' % ex)
            return
        if not paths:
            _dnd_log('拖放被丢弃: 无有效文件路径')
            self._status('拖入的内容不是有效文件')
            return
        self._route_import(paths)

    def _route_import(self, paths):
        """按类型分流导入: Excel / PDF / 图片 (拖放与 Ctrl+V 共用)"""
        excels = [p for p in paths
                  if os.path.splitext(p)[1].lower() in ('.xlsx', '.xlsm', '.xls')]
        pdfs = [p for p in paths if os.path.splitext(p)[1].lower() == '.pdf']
        images = [p for p in paths
                  if os.path.splitext(p)[1].lower() in _image_extensions()]
        _dnd_log('分流导入: excel=%d pdf=%d 图片=%d'
                 % (len(excels), len(pdfs), len(images)))
        try:
            # 三类各自独立处理: 混合拖入(如 PDF+图片)时全部导入, 不互斥
            if excels:
                for p in excels:
                    self._import_path(p)
            if pdfs:
                items = []
                for p in pdfs:
                    items += _load_pdf_pages(p)
                if items:
                    self.load_items(items, '📄 已导入 %d 个 PDF (%d 页)'
                                    % (len(pdfs), len(items)))
            if images:
                self._append_image_files(images)
            if not (excels or pdfs or images):
                messagebox.showwarning('不支持的文件',
                                       '请拖入 Excel(.xlsx/.xls)、PDF 或图片文件。')
        except Exception:
            messagebox.showerror('拖入处理失败', traceback.format_exc())

    def on_paste_files(self, _e=None):
        """Ctrl+V: 导入剪贴板中的文件 (拖放不可用时的备用通道)"""
        paths = _clipboard_files()
        if not paths:
            _dnd_log('Ctrl+V: 剪贴板无文件(未复制文件或读取失败)')
            return 'break'
        _dnd_log('Ctrl+V 导入: %r' % paths)
        self._route_import([p for p in paths if os.path.isfile(p)])
        return 'break'

    # ---------------- 发票购买方后台识别

    def _set_buyer_dbl(self, _e=None):
        """双击列表行: 手动设置/清除购买方(组行=整组, 子行=该张)。
        用于 OCR 识别失败时人工指定, 避免同公司发票被隔离拆页"""
        iid = self.tree.focus()
        if iid in self.runs_map:
            st, en = self.runs_map[iid]
            targets = self.items[st:en]
            kind = '整组'
        elif iid in self.iid_map:
            targets = [self.items[self.iid_map[iid]]]
            kind = '该张'
        else:
            return
        cur = targets[0].buyer
        if cur == OCR_FAIL:
            cur = ''
        v = simpledialog.askstring(
            '设置购买方',
            '输入%s发票的购买方名称(留空并确定 = 清除, 同名发票会排到同一张纸):'
            % kind, initialvalue=cur, parent=self.root)
        if v is None:
            return
        self._apply_buyer(targets, v.strip())

    def _apply_buyer(self, targets, buyer):
        """手动设置购买方并刷新列表"""
        for it in targets:
            it.buyer = buyer
        self.rebuild_tree()
        self.refresh_summary()
        if buyer:
            self._status('已设置购买方: %s (排版将按此分组)' % buyer[:16])
        else:
            self._status('已清除购买方')

    def start_ocr_backfill(self):
        """按统一模板规则后台识别购买方:
        发票粘在“发票详情”列内 -> 识别该发票图片;
        旧格式(发票混在凭证列) -> 兼容识别; 读不出则标记“开票主体读取失败”"""
        if not ocr_available():
            return    # 本机没有系统 OCR: 跳过购买方识别(不影响打印, 可手动指定)
        if self._ocr_running:
            return
        runs = []
        i, n = 0, len(self.items)
        while i < n:
            j = i
            while j < n and self.items[j].label == self.items[i].label:
                j += 1
            chunk = self.items[i:j]
            has_inv = any(it.is_invoice for it in chunk)
            if (has_inv or '发票详情:有' in chunk[0].detail) and \
                    not any(x.buyer for x in chunk):
                runs.append(chunk)
            i = j
        if not runs:
            return
        self._ocr_running = True
        threading.Thread(target=self._ocr_worker, args=(runs,),
                         daemon=True).start()

    def _ocr_worker(self, runs):
        total = len(runs)
        done = 0
        empty_streak = 0
        found_any = False
        disabled = False

        def status(msg):
            def _s():
                try:
                    self._status(msg)
                except Exception:
                    pass
            try:
                self.root.after(0, _s)
            except Exception:
                pass

        status('正在识别发票购买方 (0/%d) ...' % total)
        for chunk in runs:
            if disabled:
                break
            done += 1
            inv_items = [it for it in chunk if it.is_invoice]
            # 统一模板: 发票详情列内的图片就是发票; 旧格式兼容识别凭证列
            targets = (inv_items or chunk)[:4]
            buyer = None
            for it in targets:
                h = hashlib.md5(it.data).hexdigest()
                buyer = self._ocr_cache.get(h)
                if buyer is None:
                    lines = ocr_image_lines(
                        it.data, os.path.splitext(it.filename)[1] or '.png')
                    if not lines:
                        empty_streak += 1
                        if empty_streak >= 2 and not found_any:
                            disabled = True
                            status('未启用发票识别(系统缺少中文 OCR 语言包)'
                                   if IS_WIN
                                   else '未启用发票识别(系统 OCR 不可用)')
                            break
                    buyer = (extract_buyer_from_lines(lines)
                             or extract_buyer(' '.join(p['t'] for p in lines)))
                    self._ocr_cache[h] = buyer
                    save_ocr_cache(self._ocr_cache)
                if buyer:
                    found_any = True
                    break
            if disabled:
                break
            if not buyer:
                # 兜底: 电子发票下载文件名自带购买方(dzfp_号码_购买方_日期时间)
                for it in (inv_items or chunk[:1]):
                    buyer = _dzfp_filename_buyer(it.filename)
                    if buyer:
                        break
            if not buyer:
                buyer = OCR_FAIL       # 有发票但读不出开票主体
            for it in (inv_items or chunk[:1]):
                it.buyer = buyer
            if buyer != OCR_FAIL:
                status('识别到购买方: %s (%d/%d) ...' % (buyer[:16], done, total))
            else:
                status('开票主体读取失败 (%d/%d) ...' % (done, total))
        self._ocr_running = False
        if not disabled:
            left = sum(1 for x in self.items
                       if x.is_invoice and not x.buyer)
            tail = ('; %d 张未能识别, 可双击列表行手动指定' % left) if left else ''
            status('购买方识别完成' + tail if found_any
                   else '购买方识别完成(未在发票中找到购买方)' + tail)

        def refresh(again=False):
            try:
                self.rebuild_tree()
                self.refresh_summary()
                if again:
                    # 识别进行中又导入了新图片(如 Excel 和 PDF 一起拖入): 接着识别剩下的
                    self.start_ocr_backfill()
            except Exception:
                pass
        try:
            self.root.after(0, lambda: refresh(not disabled))
        except Exception:
            pass

    def show_item_preview(self, it):
        self._preview_item = it
        self._render_preview()

    def _render_preview(self):
        """预览图自适应完整显示: 竖图以上下为准(左右留白),
        宽图以左右为准(上下留白), 居中并跟随面板大小缩放"""
        self._preview_job = None
        it = getattr(self, '_preview_item', None)
        if it is None or it.pil is None:
            return
        try:
            cw = max(self.preview.winfo_width(), 50)
            ch = max(self.preview.winfo_height(), 50)
            im = it.pil
            scale = min(cw / im.width, ch / im.height)   # 完整显示
            nw = max(1, int(im.width * scale))
            nh = max(1, int(im.height * scale))
            im2 = im.resize((nw, nh), Image.Resampling.LANCZOS)
            self._preview_img = ImageTk.PhotoImage(im2)
            self.preview.delete('all')
            self.preview.create_image(cw // 2, ch // 2,
                                      image=self._preview_img,
                                      anchor='center')
        except Exception:
            pass

    def _on_preview_resize(self, _e):
        """预览面板尺寸变化 -> 防抖后重新铺满"""
        if self._preview_job:
            try:
                self.root.after_cancel(self._preview_job)
            except Exception:
                pass
        self._preview_job = self.root.after(120, self._render_preview)

    def _on_preview_click(self, _e):
        it = getattr(self, '_preview_item', None)
        if it is not None:
            self._open_lightbox(it)

    def _open_lightbox(self, it):
        """点击图片: 全屏深色背景 + 大图居中查看。
        点击图片以外的深色区域 / ✕ 按钮 / Esc 关闭; 点击图片本身不关闭。"""
        if getattr(self, '_lightbox', None) is not None:
            return
        try:
            sw, sh = self.root.winfo_screenwidth(), \
                self.root.winfo_screenheight()
            im = it.pil
            scale = min(sw * 0.92 / im.width, sh * 0.92 / im.height, 3.0)
            im2 = im.resize((max(1, int(im.width * scale)),
                             max(1, int(im.height * scale))),
                            Image.Resampling.LANCZOS)
            ph = ImageTk.PhotoImage(im2)

            mask = tk.Toplevel(self.root)
            mask.overrideredirect(True)
            mask.geometry('%dx%d+0+0' % (sw, sh))
            mask.configure(bg='#1a1a1a')
            try:
                mask.attributes('-topmost', True)
            except Exception:
                pass

            def close(_e=None):
                if _e is not None and \
                        getattr(_e, 'widget', None) is img_lbl:
                    return        # 点击图片本身: 不关闭, 便于查看
                try:
                    mask.destroy()
                except Exception:
                    pass
                self._lightbox = None

            # 大图(点击图片本身不关闭, 便于查看)
            box = tk.Frame(mask, bg='#1a1a1a')
            img_lbl = tk.Label(box, image=ph, bg='#111')
            img_lbl.pack(padx=4, pady=4)
            cap = (it.filename + (' · 购买方:' + it.buyer if it.buyer else ''))
            tk.Label(box, text=cap[:60], bg='#1a1a1a', fg='#ddd',
                     font=('Microsoft YaHei UI', 11)).pack(
                padx=10, pady=(0, 8))
            box.place(relx=0.5, rely=0.5, anchor='center')
            box._keep = ph                       # 防止图片被回收

            # 关闭按钮
            tk.Button(mask, text='✕ 关闭 (Esc)', command=close,
                      bg='#333', fg='white', relief='flat',
                      font=('Microsoft YaHei UI', 10),
                      activebackground='#555',
                      activeforeground='white').place(
                relx=1.0, x=-24, y=14, anchor='ne')

            # 点击图片以外的深色区域关闭; 点击图片本身不关闭
            mask.bind('<Button-1>', close)
            box.bind('<Button-1>', close)
            mask.bind('<Escape>', close)
            box.bind('<Escape>', close)
            mask.focus_set()
            self._lightbox = mask
            self._status('查看大图: 点击深色区域或按 Esc 关闭')
        except Exception:
            self._lightbox = None

    # ---------------- 悬停小图预览

    def on_tree_motion(self, e):
        if getattr(self, '_col_resize', None) == '#0':
            # 拖动表头分隔线: 调整“订单/图片”列宽(信息列跟随); 上下限随缩放放大
            self.tree.column('#0', width=max(int(280 * self.scale),
                                             min(int(1000 * self.scale),
                                                 int(e.x))))
            return
        # 悬停到列分隔线附近时提示可拖动
        try:
            if self.tree.identify_region(e.x, e.y) == 'heading' and \
                    self._near_col_boundary(e.x):
                self.tree.configure(cursor='sb_h_double_arrow')
            else:
                self.tree.configure(cursor='')
        except Exception:
            pass
        iid = self.tree.identify_row(e.y)
        if not iid or iid not in self.iid_map:
            self._hover_cancel()
            self._hide_hover()
            return
        it = self.items[self.iid_map[iid]]
        if self._hover_popup and self._hover_shown_for == id(it):
            return                      # 已在显示这一张
        # 立即弹出, 挪开即消失
        self._hover_cancel()
        self._hide_hover()
        self._show_hover(it, e.x_root, e.y_root)

    def on_tree_leave(self, _e):
        self._hover_cancel()
        self._hide_hover()

    def on_tree_wheel(self, _e):
        self._hover_cancel()
        self._hide_hover()              # 不拦截, 滚动照常

    def _hover_cancel(self):
        if self._hover_after:
            try:
                self.root.after_cancel(self._hover_after)
            except Exception:
                pass
            self._hover_after = None

    def _hide_hover(self):
        if self._hover_popup:
            try:
                self._hover_popup.destroy()
            except Exception:
                pass
            self._hover_popup = None
        self._hover_shown_for = None

    def _show_hover(self, it, x, y):
        """在光标附近弹出该行图片的小窗预览"""
        self._hover_after = None
        self._hide_hover()
        try:
            ph = self._hover_cache.get(id(it))
            if ph is None:
                im = it.pil.copy()
                im.thumbnail((300, 300), Image.Resampling.LANCZOS)
                ph = ImageTk.PhotoImage(im)
                self._hover_cache[id(it)] = ph
            pop = tk.Toplevel(self.root)
            pop.wm_overrideredirect(True)       # 无边框提示框样式
            try:
                pop.attributes('-topmost', True)
            except Exception:
                pass
            pop.wm_withdraw()
            box = tk.Frame(pop, bg='#444')
            tk.Label(box, image=ph, bg='white').pack(padx=3, pady=3)
            txt = it.filename
            if it.buyer:
                txt += ' · 购买方:' + it.buyer
            amt = _detail_amount(it.detail)
            if amt:
                txt = '%s · %s' % (amt, txt)
            tk.Label(box, text=txt[:44], bg='#444', fg='white',
                     font=('Microsoft YaHei UI', 10)).pack(padx=8, pady=(0, 5))
            box.pack()
            pop.update_idletasks()
            w, h = pop.winfo_reqwidth(), pop.winfo_reqheight()
            sw, sh = pop.winfo_screenwidth(), pop.winfo_screenheight()
            px = x + 18 if x + 18 + w < sw - 8 else x - w - 12
            py = y + 18 if y + 18 + h < sh - 8 else y - h - 12
            pop.wm_geometry('+%d+%d' % (max(4, px), max(4, py)))
            pop.wm_deiconify()
            self._hover_popup = pop
            self._hover_shown_for = id(it)
        except Exception:
            self._hide_hover()

    # ---------------- 汇总/打印/导出

    def current_opts(self):
        return dict(layout=self.layout_var.get(), arrangement=self.arr_var.get(),
                    paper=self.paper_var.get(), margin=int(self.margin_var.get()),
                    gap=int(self.gap_var.get()), sep=self.sep_var.get(),
                    label=self.label_var.get(), side=self.side_var.get(),
                    direction=self.direction_var.get(),
                    autorotate=bool(self.rotate_var.get()))

    # ---------------- 设置记忆

    def _load_settings(self):
        try:
            with open(SETTINGS_FILE, encoding='utf-8') as f:
                s = json.load(f)
        except Exception:
            return

        def put(var, key, cast=None):
            if key in s:
                try:
                    var.set(cast(s[key]) if cast else s[key])
                except Exception:
                    pass
        put(self.side_var, 'side')
        put(self.layout_var, 'layout')
        put(self.arr_var, 'arrangement')
        put(self.paper_var, 'paper')
        put(self.margin_var, 'margin', int)
        put(self.gap_var, 'gap', int)
        put(self.sep_var, 'sep', bool)
        put(self.label_var, 'caption', bool)
        put(self.copies_var, 'copies', int)
        put(self.color_var, 'color')
        put(self.printer_var, 'printer')
        put(self.direction_var, 'direction')
        put(self.rotate_var, 'autorotate', bool)
        g = s.get('geometry')
        if g and 'x' in g:
            self._saved_geometry = str(g)   # 怎么落位由 _place_window 统一决定(要校验)

    # ---------------- 界面自适应(高分屏 / 小屏)

    def _fit_bottom_height(self):
        """底部「排版设置 / 打印」通栏的高度 = 两个面板内容实际需要的最大值
        (不少于 128: 100% 缩放下和原来一模一样)。写死 128 时系统缩放一放大,
        字体和控件跟着变大而高度不变, 最后一行就被挤掉: 125% 起按钮下部被裁,
        175% 以上「预览排版 / 导出 PDF / 开始打印」整行看不见(窗口拉多大都没用)。"""
        try:
            need = 0
            for box in self._bottom_boxes:
                need = max(need, box.winfo_reqheight())
            self.bottom.configure(height=max(128, int(need)))
        except Exception:
            pass

    def _place_window(self):
        """决定窗口最终的位置和大小(界面建完、布局算完后调用)。
        - 记住的窗口几何, 标题栏还有一部分在显示器上 -> 沿用
        - 否则(首次运行 / 记的是已拔掉的显示器 / 旧版在最大化状态下记下的全屏尺寸)
          -> 1360x800 x 缩放, 在主屏工作区内居中
        两种情况都把整窗(含标题栏)夹进那台显示器的工作区, 右侧和底部不再跑出屏幕。"""
        root = self.root
        w = int(DEFAULT_WIN[0] * self.scale)
        h = int(DEFAULT_WIN[1] * self.scale)
        if not IS_WIN:
            # mac: 记住的窗口位置和大小照旧恢复(与 v4.3 一致);
            # 出屏 / 换了显示器的校验目前只做了 Windows
            g = _parse_geometry(self._saved_geometry)
            if g:
                root.geometry('%dx%d+%d+%d' % g)
            return
        try:
            # 窗口此刻是隐藏的: 先用一个小尺寸摆一次, 实测边框 + 标题栏占掉多少。
            # 用小尺寸是因为系统的窗口尺寸上限约等于屏幕大小, 默认窗口在小屏上会先被
            # 夹掉、量不准; 客户区就是刚请求的尺寸, 不读 winfo_width/height
            # (窗口显示过再隐藏时那两个值不刷新)
            root.geometry('200x150+0+0')
            root.update_idletasks()
            outer = _window_outer_rect(root)
            bw = (outer[2] - outer[0]) - 200 if outer else -1   # 左右边框合计
            bh = (outer[3] - outer[1]) - 150 if outer else -1   # 标题栏+上下边框
            if bw < 0 or bh < 0:
                root.geometry('%dx%d' % (w, h))      # 量不到: 维持原样
                return
            area = None
            g = _parse_geometry(self._saved_geometry)
            if g:
                gw, gh, gx, gy = g
                # 标题栏上取几个点, 哪个点落在显示器上就算那台屏的窗口
                for frac in (0.5, 0.02, 0.25, 0.75, 0.98):
                    a = _work_area_at(gx + int((gw + bw) * frac),
                                      gy + bh // 2)
                    if a:
                        break
                # 尺寸正好铺满工作区 = 旧版在最大化状态下记下的, 不沿用
                if a and not (gw >= (a[2] - a[0]) - bw - 4 and
                              gh >= (a[3] - a[1]) - bh - 4):
                    w, h, x, y, area = gw, gh, gx, gy, a
            if area is None:
                areas = _work_areas()
                area = areas[0] if areas else \
                    (0, 0, root.winfo_screenwidth(), root.winfo_screenheight())
                x = area[0] + max(0, ((area[2] - area[0]) - w - bw) // 2)
                y = area[1] + max(0, ((area[3] - area[1]) - h - bh) // 2)
            w = min(w, (area[2] - area[0]) - bw)
            h = min(h, (area[3] - area[1]) - bh)
            x = min(max(x, area[0]), area[2] - w - bw)
            y = min(max(y, area[1]), area[3] - h - bh)
            root.geometry('%dx%d+%d+%d' % (w, h, x, y))
        except Exception:
            root.geometry('%dx%d' % (w, h))

    def _geometry_to_save(self):
        """要记进 settings 的窗口几何。最大化时 winfo_geometry() 给的是铺满屏幕的
        尺寸, 记下来下次启动会变成一个'看着像最大化、点还原又没用'的普通窗口,
        所以最大化/最小化状态下不记, 沿用上次记下的"""
        if str(self.root.state()) in ('zoomed', 'iconic'):
            try:
                with open(SETTINGS_FILE, encoding='utf-8') as f:
                    return json.load(f).get('geometry') or ''
            except Exception:
                return ''
        return self.root.winfo_geometry()

    def on_close(self):
        try:
            s = dict(side=self.side_var.get(), layout=self.layout_var.get(),
                     arrangement=self.arr_var.get(), paper=self.paper_var.get(),
                     margin=int(self.margin_var.get()),
                     gap=int(self.gap_var.get()),
                     sep=bool(self.sep_var.get()),
                     caption=bool(self.label_var.get()),
                     copies=int(self.copies_var.get()),
                     color=self.color_var.get(),
                     printer=self.printer_var.get(),
                     direction=self.direction_var.get(),
                     autorotate=bool(self.rotate_var.get()),
                     geometry=self._geometry_to_save())
            with open(SETTINGS_FILE, 'w', encoding='utf-8') as f:
                json.dump(s, f, ensure_ascii=False, indent=1)
        except Exception:
            pass
        self.root.destroy()

    def selected_items(self):
        return [it for it in self.items if it.selected]

    def refresh_summary(self):
        items = self.selected_items()
        if not items:
            self.summary_var.set('未选择任何图片')
            return
        opts = self.current_opts()
        pages = len(plan_pages(items, opts))
        duplex = self.side_var.get() == '双面'
        sheets = (pages + 1) // 2 if duplex else pages
        per_sheet = _LAYOUT_SLOTS[opts['layout']] * (2 if duplex else 1)
        need = -(-len(items) // per_sheet)
        iso = ' · 已按购买方隔离' if sheets > need else ''
        if duplex:
            self.summary_var.set(
                '已选 %d/%d 张 · %d 页 → 双面 %d 张纸%s'
                % (len(items), len(self.items), pages, sheets, iso))
        else:
            self.summary_var.set(
                '已选 %d/%d 张 · 单面 %d 页 / %d 张纸%s'
                % (len(items), len(self.items), pages, pages, iso))

    def refresh_printers(self):
        ps = list_printers()
        self.printer_cb['values'] = ps
        if not ps:
            self._status('未发现打印机: ' + _no_printer_hint())
            return
        if self.printer_var.get() in ps:
            return  # 保留上次使用(设置里记忆)的打印机
        d = default_printer()
        self.printer_var.set(d if d in ps else ps[0])

    def _isolated(self, items):
        """当前选择是否触发了购买方隔离"""
        return len({it.buyer for it in items if it.buyer}) >= 2

    def _wait_ocr_done(self):
        """隔离依赖购买方识别结果, 识别未完成时给导出/打印一个等待机会"""
        if not self._ocr_running:
            return
        if not messagebox.askyesno(
                '购买方识别中',
                '发票购买方识别尚未完成, 现在继续可能无法完整隔离。\n'
                '是否等待识别完成后再继续?(通常几十秒)'):
            return
        t0 = time.time()
        self.root.config(cursor='watch')
        try:
            while self._ocr_running and time.time() - t0 < 180:
                self.root.update()
                time.sleep(0.05)
        finally:
            self.root.config(cursor='')

    def show_page_preview(self):
        items = self.selected_items()
        if not items:
            messagebox.showinfo('提示', '请先勾选要打印的图片。')
            return
        self._wait_ocr_done()
        try:
            self._status('正在渲染排版预览 ...')
            self.root.config(cursor='watch')
            self.root.update()
            PagePreviewWindow(
                self.root, items, self.current_opts(), self.side_var.get(),
                on_confirm=lambda: self._status(
                    '排版调整已确认: 打印/导出将按当前预览效果执行'))
            self._status('排版预览已打开')
        except Exception:
            messagebox.showerror('预览失败', traceback.format_exc())
            self._status('预览失败')
        finally:
            self.root.config(cursor='')

    def export_pdf(self):
        items = self.selected_items()
        if not items:
            messagebox.showinfo('提示', '请先勾选要打印的图片。')
            return
        self._wait_ocr_done()
        path = filedialog.asksaveasfilename(
            title='导出 PDF', defaultextension='.pdf',
            initialfile='报销凭证-%s.pdf' % time.strftime('%Y%m%d-%H%M%S'),
            filetypes=[('PDF', '*.pdf')])
        if not path:
            return
        opts = self.current_opts()
        try:
            self.root.config(cursor='watch')
            self._status('正在生成 PDF ...')
            self.root.update()
            pages = list(iter_pages(items, opts, PDF_DPI))
            pages[0].save(path, save_all=True, append_images=pages[1:],
                          resolution=float(PDF_DPI))
            self._status('已导出: %s (%d 页%s)' % (
                path, len(pages),
                ' · 已按购买方隔离' if self._isolated(items) else ''))
        except Exception:
            messagebox.showerror('导出失败', traceback.format_exc())
            self._status('导出失败')
        finally:
            self.root.config(cursor='')

    def start_print(self):
        items = self.selected_items()
        if not items:
            messagebox.showinfo('提示', '请先勾选要打印的图片。')
            return
        self._wait_ocr_done()
        printer = self.printer_var.get()
        if not printer:
            messagebox.showwarning('提示', '未找到可用打印机。' + (
                '\n\n' + _no_printer_hint() if IS_MAC else ''))
            return
        opts = self.current_opts()
        plans = plan_pages(items, opts)
        duplex = self.side_var.get() == '双面'
        copies = max(1, int(self.copies_var.get()))
        if duplex and not printer_supports_duplex(printer):
            if not messagebox.askyesno(
                    '打印机可能不支持双面',
                    '系统报告 [%s] 不支持自动双面打印。\n'
                    '继续则按打印机默认方式输出, 是否继续?' % printer):
                return
        sheets = (len(plans) + 1) // 2 if duplex else len(plans)
        per_sheet = _LAYOUT_SLOTS[opts['layout']] * (2 if duplex else 1)
        need = -(-len(items) // per_sheet)
        iso = ('\n已按购买方隔离: 不同购买方的发票不会印在同一张纸上'
               if sheets > need else '')
        msg = ('打印机: %s\n图片: %d 张 → %d 页\n'
               '方式: %s%s · %s\n纸张: %s · 份数: %d\n预计消耗: 约 %d 张纸%s\n\n确认打印?'
               % (printer, len(items), len(plans),
                  self.side_var.get(), '' if self.layout_var.get() == 'full'
                  else {'half': ' · 二分之一排版', 'quarter': ' · 四分之一排版',
                        'eighth': ' · 八分之一排版'}[self.layout_var.get()],
                  self.color_var.get(),
                  opts['paper'], copies, sheets * copies, iso))
        if not messagebox.askyesno('确认打印', msg):
            return

        self.print_btn.config(state='disabled')
        t = threading.Thread(target=self._print_worker,
                             args=(plans, opts, printer, duplex, copies,
                                   self.color_var.get()),
                             daemon=True)
        t.start()

    def _print_worker(self, plans, opts, printer, duplex, copies, color='彩色'):
        def progress(done, total):
            self.root.after(0, self._status,
                            '正在发送 %d/%d 页到 [%s] ...' % (done, total, printer))
        try:
            if IS_MAC:
                duplex_ok, color_ok = mac_print(plans, opts, printer, duplex,
                                                copies, progress, color)
            else:
                duplex_ok, color_ok = gdi_print(plans, opts, printer, duplex,
                                                copies, progress, color)
            notes = []
            if duplex and not duplex_ok:
                notes.append('打印机未接受双面设置, 实际单面输出')
            if not color_ok:
                notes.append('打印机未接受%s设置' %
                             ('黑白' if color == '黑白' else '彩色'))
            note = ('(注意: %s)' % '; '.join(notes)) if notes else ''
            self.root.after(0, self._status,
                            '打印完成: %d 页已发送至 %s %s'
                            % (len(plans) * copies, printer, note))
            if notes:
                self.root.after(0, lambda n='; '.join(notes):
                                messagebox.showwarning('打印设置未完全生效',
                                                       '注意: ' + n))
        except Exception:
            err = traceback.format_exc()
            self.root.after(0, lambda: messagebox.showerror('打印失败', err))
            self.root.after(0, self._status, '打印失败')
        finally:
            self.root.after(0, lambda: self.print_btn.config(state='normal'))


SELFTEST_BUYER = '橙子测试科技有限公司'      # 测试发票上的购买方(纯假数据)
SELFTEST_BUYER_B = '清风测试服务有限公司'    # 第二个购买方, 验证按购买方隔离
SELFTEST_SELLER = '蓝天白云数智科技发展股份有限公司'


def make_test_invoice(buyer=SELFTEST_BUYER, seller=SELFTEST_SELLER):
    """画一张仿数电票版式的测试发票(纯假数据, 仅用于自检/冒烟测试)。
    版式照着真实的电子发票画 —— 购买方在左上、销售方在右上、最底下有“开票人”一行。
    购买方识别是按“文字范围内的相对位置”找的, 版式不像就测不出真实效果"""
    W, H = 1054, 699
    red, ink = (156, 30, 30), (25, 25, 25)
    img = Image.new('RGB', (W, H), 'white')
    d = ImageDraw.Draw(img)

    def text(x, y, s, px=15, anchor='la', fill=ink):
        d.text((x, y), s, font=get_font(px), fill=fill, anchor=anchor)

    def hline(y, x0=20, x1=W - 20):
        d.line([(x0, y), (x1, y)], fill=red, width=1)

    def vline(x, y0, y1):
        d.line([(x, y0), (x, y1)], fill=red, width=1)

    def vtext(x, y, s, px=12):        # 竖排的“购买方信息 / 销售方信息”
        for i, ch in enumerate(s):
            text(x, y + i * (px + 3), ch, px, fill=red)

    # 左上角的二维码(随机小方块, 只求形似: OCR 会在这一带读到些无意义的碎片)
    rnd = random.Random(7)
    for gy in range(25):
        for gx in range(25):
            if rnd.random() < 0.45:
                x, y = 30 + gx * 4, 28 + gy * 4
                d.rectangle([x, y, x + 3, y + 3], fill=(20, 20, 20))
    text(W / 2, 42, '电子发票（增值税专用发票）', 34, anchor='ma', fill=red)
    text(W - 22, 52, '发票号码：26332000007720228741', 15, anchor='ra')
    text(W - 22, 82, '开票日期：2026年09月07日', 15, anchor='ra')
    hline(150)
    hline(258)
    hline(456)
    hline(483)
    hline(515)
    hline(622)
    vline(20, 150, 622)
    vline(W - 20, 150, 622)
    vline(50, 150, 258)                        # | 购买方信息 |  名称 …
    vline(520, 150, 258)                       # 购买方 | 销售方
    vline(548, 150, 258)
    vline(270, 483, 515)                       # 价税合计(大写) | (小写)
    vline(50, 515, 622)                        # | 备注 | …
    vtext(36, 166, '购买方信息')
    vtext(532, 166, '销售方信息')
    text(60, 166, '名称：' + buyer, 15)
    text(560, 166, '名称：' + seller, 15)
    text(60, 220, '统一社会信用代码/纳税人识别号：91430100TESTPE2G', 12)
    text(560, 220, '统一社会信用代码/纳税人识别号：91330110TESTUW2M5L', 12)
    for x, s in ((84, '项目名称'), (215, '规格型号'), (345, '单 位'), (465, '数 量'),
                 (594, '单 价'), (720, '金  额'), (796, '税率/征收率'), (980, '税  额')):
        text(x, 266, s, 14, fill=red)
    text(22, 283, '*生产生活服务*技术服务费', 14)
    for x, s in ((724, '7482.93'), (830, '1%'), (978, '74.83')):
        text(x, 283, s, 13)
    text(100, 464, '合    计', 14)
    for x, s in ((704, '¥7482.93'), (978, '¥74.83')):
        text(x, 464, s, 13)
    text(86, 494, '价税合计（大写）', 14)
    text(292, 494, '⊗柒仟伍佰伍拾柒圆柒角陆分', 13)
    text(728, 494, '（小写）¥7557.76', 13)
    text(28, 526, '备 注', 12, fill=red)
    text(58, 524, '销方开户银行：杭州银行股份有限公司艮山支行', 12)
    text(422, 524, '银行账号：3301041060008419081', 12)
    text(96, 652, '开票人：张三', 15)
    return img


def run_selftest():
    """--selftest: 验证依赖、字体、OCR 与打印机(打包后快速自检用)"""
    lines = ['平台: %s' % ('macOS (打印走 CUPS)' if IS_MAC else 'Windows')]
    for label, modname in (('Pillow', 'PIL'), ('openpyxl', 'openpyxl'),
                           ('pypdfium2', 'pypdfium2')):
        try:
            __import__(modname)
            lines.append('%s OK' % label)
        except Exception as e:
            lines.append('%s FAIL: %s' % (label, e))
    if IS_WIN:
        try:   # 打印管线: 纯 ctypes, 不再依赖 pywin32
            ctypes.WinDLL('winspool.drv')
            ctypes.windll.gdi32
            lines.append('打印管线(winspool+GDI) OK')
        except Exception as e:
            lines.append('打印管线 FAIL: %s' % e)
        try:   # .xls 老格式转换用的 COM 组件(可选, 缺失只影响 .xls)
            __import__('win32com.client')
            lines.append('XLS转换组件 OK')
        except Exception as e:
            lines.append('XLS转换组件 不可用(%s), 仅影响 .xls 自动转换' % e)
    else:
        lp = shutil.which('lp')
        lines.append('打印管线(CUPS lp) %s' % ('OK: ' + lp if lp
                                              else '未找到 lp 命令'))
        lines.append('XLS转换组件: mac 版不支持 .xls, 请另存为 .xlsx')
        try:   # 中文字体: 打印信息标签用
            f = get_font(24)
            lines.append('中文字体 %s: %s' % (
                'OK' if _font_ok(f) else 'FAIL',
                getattr(f, 'path', None) or 'PIL 默认字体(不含中文)'))
        except Exception as e:
            lines.append('中文字体 FAIL: %r' % e)
        try:   # 购买方识别: 系统自带 OCR(离线), 实测一张自动生成的测试发票
            if not ocr_available():
                lines.append('OCR(Vision) FAIL: 未找到内置 OCR 工具 %s'
                             % MAC_OCR_BIN)
            else:
                buf = io.BytesIO()
                make_test_invoice().save(buf, format='PNG')
                t0 = time.time()
                got = ocr_extract_buyer(buf.getvalue(), '.png')
                lines.append('OCR(Vision) %s: 测试发票识别为「%s」(期望「%s」) '
                             '耗时 %.1f 秒' % (
                                 'OK' if got == SELFTEST_BUYER else 'FAIL',
                                 got or '(空)', SELFTEST_BUYER,
                                 time.time() - t0))
        except Exception as e:
            lines.append('OCR(Vision) FAIL: %r' % e)
    try:   # 拖放支持: 需真正加载 tkdnd 扩展
        from tkinterdnd2 import TkinterDnD, DND_FILES
        r = TkinterDnD.Tk()
        r.withdraw()
        r.drop_target_register(DND_FILES)
        disp = ''
        if IS_WIN:   # 高分屏问题远程排查用: 同事发回自检结果就知道那台电脑的缩放和屏幕
            try:
                disp = _display_info(r)
            except Exception as e:
                disp = '显示缩放: 读取不到(%s)' % e
        r.destroy()
        lines.append('tkinterdnd2 OK')
        if disp:
            lines.append(disp)
    except Exception as e:
        lines.append('tkinterdnd2 FAIL: %s' % e)
    try:   # 内置备用金报销模版
        src = embedded_template_path()
        if src:
            lines.append('内置模板 OK (%d 字节)' % os.path.getsize(src))
        else:
            lines.append('内置模板 FAIL: 未找到 %s' % TEMPLATE_FILE)
    except Exception as e:
        lines.append('内置模板 FAIL: %s' % e)
    try:
        from pillow_heif import register_heif_opener  # noqa
        register_heif_opener()
        lines.append('pillow-heif OK (图片格式支持 %d 种)'
                     % len(_image_extensions()))
    except Exception as e:
        lines.append('pillow-heif FAIL: %s' % e)
    ps = list_printers()
    lines.append('打印机 %d 台: %s' % (len(ps), ', '.join(ps) or '(无)'))
    out = os.path.join(tempfile.gettempdir(), '发票打印助手_自检.txt')
    with open(out, 'w', encoding='utf-8') as f:
        f.write('\n'.join(lines) + '\n')
    print('\n'.join(lines))
    return 0 if not any('FAIL' in x for x in lines) else 1


def run_smoke():
    """--smoke: 图形界面冒烟测试(打包后在目标系统上验证整条链路)。
    真实启动界面, 依次走 导入 → 识别购买方 → 勾选 → 排版 → 预览/旋转 → 导出 PDF;
    过程中的弹窗只记录不显示(没人点也不会卡住)。结果写入临时目录的
    《发票打印助手_冒烟.txt》, 全部通过 exit 0, 否则 exit 1。
    可选环境变量: FP_SMOKE_FIXTURES=夹具目录   FP_SMOKE_PRINTER=测试打印队列名(macOS)"""
    out_path = os.path.join(tempfile.gettempdir(), '发票打印助手_冒烟.txt')
    lines = ['--- 发票打印助手 界面冒烟 %s ---' % time.strftime('%Y-%m-%d %H:%M:%S'),
             '平台: %s %s%s' % (sys.platform, APP_VERSION,
                                ' · 打包版' if getattr(sys, 'frozen', False)
                                else ' · 源码运行')]
    root = None
    dialogs = []                # 冒烟过程中出现的弹窗 (类型, 标题, 内容)

    def write_out():
        with open(out_path, 'w', encoding='utf-8') as f:
            f.write('\n'.join(lines) + '\n')

    def on_timeout():           # 兜底: 任何环节卡死都保证进程退出, 结果落盘
        lines.append('FAIL: 超时 300 秒未结束')
        write_out()
        os._exit(3)

    watchdog = threading.Timer(300, on_timeout)
    watchdog.daemon = True
    watchdog.start()

    def finish(code):
        watchdog.cancel()
        try:
            if root is not None and root.winfo_exists():
                root.destroy()
        except Exception:
            pass
        write_out()
        print('\n'.join(lines))
        return code

    def pump(sec):
        """泵 Tk 事件(含 after 回调)约 sec 秒"""
        t0 = time.time()
        while time.time() - t0 < sec:
            root.update()
            time.sleep(0.02)

    def step(name, fn):
        try:
            v = fn()
            lines.append('%s OK%s' % (name, (': ' + str(v)) if v else ''))
            return True
        except Exception:
            lines.append('%s FAIL: %s' % (
                name, traceback.format_exc().strip().splitlines()[-1]))
            return False

    def _dlg(kind):             # 弹窗一律只记录; 询问类一律回答“是”, 让流程走下去
        def show(title='', message='', *a, **k):
            dialogs.append((kind, title, message))
            return kind in ('askyesno', 'askokcancel', 'askquestion',
                            'askretrycancel')
        return show
    for kind in ('showinfo', 'showwarning', 'showerror', 'askyesno',
                 'askokcancel', 'askquestion', 'askretrycancel'):
        setattr(messagebox, kind, _dlg(kind))

    S = {}

    def start_app():
        S['app'] = App(root)
        pump(0.5)
        app = S['app']
        b, btn = app.bottom, app.print_btn
        shown = (btn.winfo_ismapped() and btn.winfo_height() > 1 and
                 btn.winfo_rooty() + btn.winfo_height() <=
                 b.winfo_rooty() + b.winfo_height())
        return '%s, 窗口 %sx%s, 拖放已注册到 %d 个控件%s, 缩放 %.0f%%, 底部设置区 %dpx(内容需要 %d), 开始打印按钮%s' % (
            '拖放组件已加载' if HAS_DND else '无拖放组件',
            root.winfo_width(), root.winfo_height(), S['app']._dnd_stat[0],
            '' if not S['app']._dnd_stat[1]
            else '(%d 个失败)' % S['app']._dnd_stat[1],
            app.scale * 100, b.winfo_height(),
            max(x.winfo_reqheight() for x in app._bottom_boxes),
            '完整可见' if shown else '被裁')

    def do_import():
        app = S['app']
        fx = os.environ.get('FP_SMOKE_FIXTURES', '')
        paths = [os.path.join(fx, n) for n in ('sample_wps_dispimg.xlsx',
                                               'invoice_clean.png',
                                               'invoice_clean.pdf')]
        paths = [p for p in paths if os.path.isfile(p)]
        S['expect'] = (sorted([SELFTEST_BUYER, SELFTEST_BUYER_B])
                       if paths else [SELFTEST_BUYER])
        if paths:
            app._route_import(paths)    # 与拖入窗口 / 粘贴导入走同一条路
        else:                           # 没有夹具: 现场生成一张发票直接载入
            p = os.path.join(tempfile.gettempdir(), '发票打印助手_测试发票.png')
            make_test_invoice().save(p)
            with open(p, 'rb') as f:
                blob = f.read()
            app.load_items([ImageItem(
                sheet='冒烟测试', row=2, col=7, filename=p, data=blob,
                label='冒烟测试订单', is_invoice=True)], '冒烟测试发票.png')
        t0 = time.time()
        idle = None
        while time.time() - t0 < 240:
            pump(0.05)
            if app._ocr_running:        # 两轮识别之间有个空档, 要等它稳定停下
                idle = None
            elif idle is None:
                idle = time.time()
            elif time.time() - idle >= 1.0:
                break
        pump(0.5)                       # 让识别线程排队的刷新回调跑完
        if app._ocr_running:
            raise AssertionError('购买方识别 240 秒未结束')
        if not app.items:
            raise AssertionError('没有导入任何图片')
        return '%s → %d 张图片' % (
            ('%d 个夹具文件' % len(paths)) if paths else '现场生成的测试发票',
            len(app.items))

    def check_ocr():
        app = S['app']
        inv = [it for it in app.items if it.is_invoice]
        if not inv:
            raise AssertionError('没有识别出“发票详情”里的发票图片')
        got = sorted(set(it.buyer for it in inv))
        if got != S['expect']:
            raise AssertionError('购买方识别为 %s, 期望 %s' % (got, S['expect']))
        return '发票 %d 张, 购买方: %s' % (len(inv), '、'.join(got))

    def do_layout():
        app = S['app']
        app.select_all(True)
        app.refresh_summary()
        sel = app.selected_items()
        opts = app.current_opts()
        plans = plan_pages(sel, opts)
        placed = [it for p in plans for it in p[2]]
        if len(placed) != len(sel) or set(map(id, placed)) != set(map(id, sel)):
            raise AssertionError('排版漏图/重复: 选中 %d 张, 排进 %d 个位置'
                                 % (len(sel), len(placed)))
        iso = False
        if len({it.buyer for it in sel if it.buyer}) >= 2:
            iso = True                   # 多个购买方: 任何一页都不能混入不同购买方
            for k, p in enumerate(plans):
                pb = {it.buyer for it in p[2] if it.buyer}
                if len(pb) > 1:
                    raise AssertionError('第 %d 页混排了不同购买方' % (k + 1))
        S['plans'], S['opts'] = plans, opts
        return '%s, 共 %d 页%s' % (app.summary_var.get(), len(plans),
                                   ', 已按购买方隔离' if iso else '')

    def do_render():
        page = render_page(S['plans'][0], S['opts'], 60)
        if page.convert('L').getextrema()[0] > 200:
            raise AssertionError('渲染出来的页面是空白的')
        return '首页 %dx%d 像素, 已排入 %d 张图' % (
            page.width, page.height, len(S['plans'][0][2]))

    def do_lightbox():
        app = S['app']
        it = app.items[0]
        app.show_item_preview(it)
        app._render_preview()
        if getattr(app, '_preview_img', None) is None:
            raise AssertionError('预览图没有生成')
        app._open_lightbox(it)
        pump(0.3)
        if getattr(app, '_lightbox', None) is None:
            raise AssertionError('大图窗口没有创建')
        app._lightbox.destroy()
        app._lightbox = None
        return '图片预览与大图窗口正常'

    def do_pagepreview():
        app = S['app']
        win = PagePreviewWindow(root, app.selected_items(),
                                app.current_opts(), '单面')
        pump(0.5)
        win._display_pages()
        if len(win._pages) != len(S['plans']):
            raise AssertionError('预览 %d 页, 排版 %d 页' % (len(win._pages),
                                                          len(S['plans'])))
        first = win._plans[0][2][0] if win._plans[0][2] else None
        note = ''
        if first is not None:            # 手动旋转: 点一次顺时针 90°
            r0 = int(first.user_rot or 0)
            win._rotate_item(first, 0)
            pump(0.2)
            if int(first.user_rot) != (r0 + 90) % 360:
                raise AssertionError('手动旋转未生效')
            first.user_rot = r0
            note = ', 手动旋转生效'
        win.destroy()
        return '%d 页预览正常%s' % (len(win._pages), note)

    def do_pdf():
        app = S['app']
        path = os.path.join(tempfile.gettempdir(), '发票打印助手_冒烟导出.pdf')
        pages = list(iter_pages(app.selected_items(), app.current_opts(), 60))
        pages[0].save(path, save_all=True, append_images=pages[1:],
                      resolution=60.0)
        size = os.path.getsize(path)
        if size < 1000:
            raise AssertionError('导出的 PDF 是空的')
        return '%d 页, %d 字节' % (len(pages), size)

    def do_geometry():
        """记住的窗口位置和大小要能恢复(v4.3 就有的行为, v4.4 改窗口落位时不能丢)。
        判定办法: 先直接把窗口摆到目标几何, 记下系统实际给成的样子作对照(窗口超出屏幕时
        系统会自己夹小、挪位置, 各平台不同——Apple 芯片的打包机屏幕很窄, 1360x800 的默认
        窗口都会被夹成 1004x633), 再看程序按「记住的几何」落位是否得到同样的结果"""
        app = S['app']
        orig = root.winfo_geometry()
        want = '800x500+40+60'
        root.geometry(want)
        pump(0.3)
        ref = root.winfo_geometry()            # 对照组
        root.geometry(orig)
        pump(0.3)
        app._saved_geometry = want
        app._place_window()
        pump(0.3)
        got = root.winfo_geometry()
        assert ref != orig, '对照几何与原窗口一样(%s), 这项检查分不出结果' % orig
        assert got == ref, '按记住的几何落位得到 %s, 直接摆同一几何是 %s' % (got, ref)
        root.geometry(orig)                    # 还原, 后面的步骤在正常窗口里跑
        pump(0.3)
        back = root.winfo_geometry()
        assert back == orig, '期望还原成 %s, 实际 %s' % (orig, back)
        return '记住 %s -> 落位为 %s; 还原后 %s' % (want, got, back)

    def do_printers():
        ps = list_printers()
        dp = default_printer()
        want = os.environ.get('FP_SMOKE_PRINTER') if IS_MAC else ''
        if want:
            # 指定了测试队列就必须列出来: 「中文系统下打印机列表为空」(v4.3 的 mac 版)靠这条守住
            assert want in ps, '打印机列表里没有测试队列 %s (列出的是 %s)' % (want, ps)
        return '%d 台%s' % (len(ps), ('; 默认: ' + dp) if dp else '')

    def do_print():
        pr = os.environ.get('FP_SMOKE_PRINTER')
        if not IS_MAC or not pr:
            return '跳过(仅 macOS, 且需指定测试打印队列)'
        out = []
        for duplex, color in ((False, '彩色'), (True, '黑白')):
            dup, _col = mac_print(S['plans'], S['opts'], pr, duplex, 1, None,
                                  color)
            out.append('%s%s' % (color, '双面' if dup else '单面'))
        return '已提交到测试队列 %s: %s' % (pr, ' + '.join(out))

    def run_all():
        try:
            if not step('界面初始化', start_app):
                S['code'] = 1
                return
            ok = True
            for name, fn in (('导入(Excel/图片/PDF)', do_import),
                             ('识别购买方', check_ocr),
                             ('勾选与排版', do_layout),
                             ('渲染页面', do_render),
                             ('图片预览/大图', do_lightbox),
                             ('排版预览/手动旋转', do_pagepreview),
                             ('导出 PDF', do_pdf),
                             ('窗口位置记忆', do_geometry),
                             ('打印机列表', do_printers),
                             ('打印(测试队列)', do_print)):
                ok = step(name, fn) and ok
            errs = [d for d in dialogs if d[0] == 'showerror']
            lines.append('弹窗记录: %s' % ('; '.join(
                '%s: %s' % (d[0], (d[2] or d[1] or '').splitlines()[0][:80])
                for d in dialogs) or '无'))
            if errs:
                lines.append('弹窗报错 FAIL: %s' % errs[0][2])
                ok = False
            lines.append('结果: %s' % ('全部通过' if ok else '存在失败项'))
            S['code'] = 0 if ok else 1
        finally:
            root.quit()                 # 结束 mainloop, 把控制权交回 run_smoke

    try:
        root = TkinterDnD.Tk() if HAS_DND else tk.Tk()
        root.update()
    except Exception:
        lines.append('界面初始化 FAIL: 无法创建窗口: %s'
                     % traceback.format_exc().strip().splitlines()[-1])
        return finish(1)
    # Tk 回调里的异常默认只打到 stderr, 这里改成记进报告
    root.report_callback_exception = lambda *a: lines.append(
        'FAIL: 界面回调异常: %r' % (a[1],))
    # 整个流程跑在 mainloop 里面, 和真实运行一致: 识别线程是靠 root.after 回到
    # 主线程刷新界面并接着识别下一批的, 主线程不在 mainloop 里时 Tkinter 会拒绝
    # 这种跨线程调用(被静默吞掉), 测出来的就不是真实行为
    root.after(60, run_all)
    root.mainloop()
    return finish(S.get('code', 1))


def run_ocr_debug(paths):
    """--ocr-debug <图片...>: 把系统 OCR 对每张图的逐行识别结果(文字+坐标)写成文本,
    存到图片旁边的《图片名.ocr.txt》。购买方识别不准时, 让同事运行这个命令、把结果
    发回来, 就能远程分清是 OCR 没读对, 还是提取规则没覆盖到"""
    if not paths:
        print('用法: 发票打印助手 --ocr-debug <图片路径> [更多图片...]')
        return 2
    for p in paths:
        try:
            with open(p, 'rb') as f:
                data = f.read()
            lines = ocr_image_lines(data, os.path.splitext(p)[1] or '.png',
                                    timeout=60)
            buyer = (extract_buyer_from_lines(lines)
                     or extract_buyer(' '.join(x['t'] for x in lines)))
            out = p + '.ocr.txt'
            with open(out, 'w', encoding='utf-8') as f:
                f.write('图片: %s\nOCR 可用: %s\n识别行数: %d\n提取到的购买方: %s\n\n'
                        % (p, ocr_available(), len(lines), buyer or '(空)'))
                for x in lines:
                    f.write(json.dumps(x, ensure_ascii=False) + '\n')
            print('已写出: %s (共 %d 行, 购买方=%s)'
                  % (out, len(lines), buyer or '(空)'))
        except Exception:
            print(traceback.format_exc())
            return 1
    return 0


def main():
    if '--selftest' in sys.argv:
        sys.exit(run_selftest())
    if '--smoke' in sys.argv:
        sys.exit(run_smoke())
    if '--ocr-debug' in sys.argv:
        sys.exit(run_ocr_debug(sys.argv[sys.argv.index('--ocr-debug') + 1:]))
    # 高分屏适配: 声明 DPI 感知(必须在创建任何窗口之前)
    try:
        import ctypes
        ctypes.windll.shcore.SetProcessDpiAwareness(2)   # per-monitor
    except Exception:
        try:
            ctypes.windll.user32.SetProcessDPIAware()
        except Exception:
            pass
    if HAS_DND:
        try:
            root = TkinterDnD.Tk()
        except Exception as ex:
            _dnd_log('TkinterDnD.Tk() 失败, 回退普通 Tk(拖放不可用): %r' % ex)
            root = tk.Tk()
    else:
        root = tk.Tk()
    App(root)
    root.mainloop()


if __name__ == '__main__':
    main()
