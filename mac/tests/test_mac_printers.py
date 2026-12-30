# -*- coding: utf-8 -*-
"""Mac 版打印机枚举测试 —— 在 Windows 上跑, 把 CUPS 工具的输出模拟出来(macOS 上同样能跑)。

背景(2026-12-30): 同事的 Intel Mac 装上 mac 版后"找不到打印机"。macOS 的 CUPS 工具
按系统语言输出, 中文系统下 `lpstat -p` 每行是(两种句式都见过, 措辞随系统版本变):
    打印机FPTestQueue闲置，启用时间始于Wed Dec 30 10:52:03 2026      <- macOS 15 实测
    打印机 EPSON_L6490 目前空闲。从 Thu 01 Jan 1970 … 开始启用          <- CUPS 简体中文语言包
而 v4.3 及以前只认 "printer " 开头的英文行 -> 一台都列不出来; 而且 Mac 版当时不写
诊断日志, 状态栏却让人去发《打印机诊断日志.txt》。打包机是英文系统, 所以一直没测出来。

这里验证: 列表与界面语言无关、老系统(没有 lpstat -e)也能列出、确实没有/工具异常时
会写诊断日志、默认打印机与双面判断仍正确、Windows 的提示文字没被改动。
真实 macOS 上的验证见 h5门户/.github/workflows/build-mac.yml。"""
import importlib.util
import os
import re
import subprocess
import sys
import tempfile

HERE = os.path.dirname(os.path.abspath(__file__))
SRC = os.path.join(HERE, 'invoice_printer.py')
if not os.path.isfile(SRC):                 # 放在 mac/tests/ 里时, 源码在 ../src/
    SRC = os.path.normpath(os.path.join(HERE, '..', 'src', 'invoice_printer.py'))
_spec = importlib.util.spec_from_file_location('invoice_printer', SRC)
ip = importlib.util.module_from_spec(_spec)
sys.modules['invoice_printer'] = ip
_spec.loader.exec_module(ip)

fails = []


def check(cond, msg):
    print(('  OK   ' if cond else '  FAIL ') + msg)
    if not cond:
        fails.append(msg)


class R:
    """假的 CompletedProcess"""

    def __init__(self, stdout='', stderr='', rc=0):
        self.stdout, self.stderr, self.returncode = stdout, stderr, rc


# 中文输出: 第一行照 macOS 15 实测的句式(名称前后连空格都没有), 第二行取 CUPS 自带的
# 简体中文语言包里的句式
ZH = ('打印机EPSON_L6490闲置，启用时间始于Wed Dec 30 10:52:03 2026\n'
      '打印机 Canon_MG3600 目前空闲。从 Thu 01 Jan 1970 08:00:00 AM CST 开始启用\n')
EN = ('printer EPSON_L6490 is idle.  enabled since Thu 01 Jan 1970 08:00:00 AM CST\n'
      'printer Canon_MG3600 now printing Canon_MG3600-12.  enabled since Thu 01 Jan '
      '1970 08:00:00 AM CST\n')


def lp_p(forced):
    """lpstat -p: 环境里带了 SOFTWARE + LANG=C 才是英文(与 CUPS 的判定一致)"""
    return R(EN if forced else ZH)


CALLS = []
SCEN = {}          # {(工具名, 第一个参数): R | 异常 | 函数(是否强制英文) -> R}


def fake_run(cmd, **kw):
    assert kw.get('capture_output') and kw.get('encoding') == 'utf-8', kw
    env = kw['env']
    forced = bool(env.get('SOFTWARE')) and env.get('LANG') == 'C'
    CALLS.append((tuple(cmd), env))
    s = SCEN.get((cmd[0], cmd[1] if len(cmd) > 1 else ''))
    if s is None:
        raise FileNotFoundError(2, 'No such file or directory', cmd[0])
    if isinstance(s, Exception):
        raise s
    return s(forced) if callable(s) else s


tmp = tempfile.mkdtemp(prefix='fp_macprinters_')
diag_file = os.path.join(tmp, '打印机诊断日志.txt')
orig = (ip.IS_MAC, ip._cups_tool, ip.app_data_dir, subprocess.run)
try:
    ip.IS_MAC = True
    ip._cups_tool = lambda name: name
    ip.app_data_dir = lambda: tmp
    subprocess.run = fake_run     # 模块里调用的是 subprocess.run(...)

    print('0. v4.3 的旧写法在中文输出下确实一台都认不出(复现同事的现象)')
    old = []
    for ln in ZH.splitlines():
        if not ln.startswith('printer '):
            continue
        old.append(ln)
    check(old == [], '中文输出里没有 "printer " 开头的行 -> 旧代码列表为空')
    po_style = re.match(r'打印机 (.+?) 目前空闲', ZH.splitlines()[1])
    check(bool(po_style) and not re.match(r'打印机 (.+?) 目前空闲', ZH.splitlines()[0]),
          '就算照着语言包写中文解析也不行: 实测句式里名称和「打印机」之间没有空格 -> '
          '所以修复不碰提示文字, 改用 lpstat -e + 强制英文')

    print('1. 中文系统的 Mac(同事的场景): 两台打印机都能列出, 不写诊断日志')
    SCEN.clear()
    SCEN[('lpstat', '-e')] = R('EPSON_L6490\nCanon_MG3600\n')
    SCEN[('lpstat', '-p')] = lp_p
    SCEN[('lpstat', '-d')] = R('系统默认目的位置：EPSON_L6490\n')
    check(ip.list_printers() == ['EPSON_L6490', 'Canon_MG3600'],
          'list_printers -> %s' % ip.list_printers())
    check(not os.path.exists(diag_file), '找到打印机时不写诊断日志')
    check(ip.default_printer() == 'EPSON_L6490',
          'default_printer 不看中文标签怎么写, 冒号后面就是名字 -> %r'
          % ip.default_printer())
    SCEN[('lpstat', '-d')] = R('系统默认目标：EPSON_L6490\n')
    check(ip.default_printer() == 'EPSON_L6490',
          '语言包里的另一种标签写法 -> %r' % ip.default_printer())

    print('2. 每次 CUPS 调用都强制英文环境(SOFTWARE + LANG=C), 其余环境变量保留')
    ok_env = True
    for cmd, env in CALLS:
        if not (env.get('SOFTWARE') and env.get('LANG') == 'C'
                and env.get('LC_ALL') == 'C'):
            ok_env = False
        if env.get('PATH') != os.environ.get('PATH'):
            ok_env = False
    check(ok_env, '%d 次调用都带 SOFTWARE+LANG=C+LC_ALL=C, PATH 原样保留' % len(CALLS))
    check(all(c[0][0] in ('lpstat', 'lpoptions') for c in CALLS),
          '工具路径由 _cups_tool 决定, 这里原样使用: %s' % sorted({c[0][0] for c in CALLS}))

    print('3. 老系统没有 lpstat -e: 靠强制英文后的 lpstat -p, 名称带空格也行')
    CALLS.clear()
    SCEN.clear()
    SCEN[('lpstat', '-e')] = R('', 'lpstat: Unknown option "e".\n'
                                  'Usage: lpstat [options]\n', rc=1)
    SCEN[('lpstat', '-p')] = lp_p
    SCEN[('lpstat', '-d')] = R('system default destination: EPSON_L6490\n')
    check(ip.list_printers() == ['EPSON_L6490', 'Canon_MG3600'],
          '-e 报错退出 -> 仍列出 %s' % ip.list_printers())
    SCEN[('lpstat', '-p')] = R('printer Front Desk Printer is idle.  '
                                  'enabled since Thu 01 Jan 1970 08:00:00 AM CST\n')
    check(ip.list_printers() == ['Front Desk Printer'],
          '带空格的名称 -> %s' % ip.list_printers())
    check(ip.default_printer() == 'EPSON_L6490',
          'default_printer 认英文 "system default destination: X"')

    print('4. 两台打印机名字有重叠时去重')
    CALLS.clear()
    SCEN.clear()
    SCEN[('lpstat', '-e')] = R('EPSON_L6490\nCanon_MG3600\n')
    SCEN[('lpstat', '-p')] = lp_p
    check(ip.list_printers() == ['EPSON_L6490', 'Canon_MG3600'],
          '-e 与 -p 结果取并集不重复 -> %s' % ip.list_printers())

    print('5. 极端情况: -e 不可用且英文环境也没生效 -> 写诊断日志, 留原始输出')
    if os.path.exists(diag_file):
        os.remove(diag_file)
    SCEN.clear()
    SCEN[('lpstat', '-e')] = R('', '', rc=1)
    SCEN[('lpstat', '-p')] = lambda forced: R(ZH)
    check(ip.list_printers() == [], '列不出 -> %s' % ip.list_printers())
    txt = open(diag_file, encoding='utf-8').read() if os.path.exists(diag_file) else ''
    check('原始输出: ' + ZH.splitlines()[0] in txt, '诊断日志里有 lpstat 的原始输出')
    check('未发现打印机' in txt and '打印机诊断(macOS)' in txt, '诊断日志有结论行')

    print('6. 这台 Mac 确实没添加打印机 -> 写诊断日志')
    if os.path.exists(diag_file):
        os.remove(diag_file)
    SCEN.clear()
    SCEN[('lpstat', '-e')] = R('')
    SCEN[('lpstat', '-p')] = R('')
    SCEN[('lpstat', '-d')] = R('no system default destination\n')
    check(ip.list_printers() == [], '列表为空')
    check(os.path.exists(diag_file), '写了诊断日志')
    check(ip.default_printer() == '', '没有默认打印机 -> %r' % ip.default_printer())
    SCEN[('lpstat', '-d')] = R('无系统默认目的位置\n')
    check(ip.default_printer() == '', '中文的「没有默认打印机」(macOS 15 实测原文) -> %r'
          % ip.default_printer())

    print('7. CUPS 工具缺失 / 超时: 不崩溃, 写诊断日志')
    if os.path.exists(diag_file):
        os.remove(diag_file)
    SCEN.clear()
    SCEN[('lpstat', '-e')] = FileNotFoundError(2, 'No such file or directory', 'lpstat')
    SCEN[('lpstat', '-p')] = subprocess.TimeoutExpired(['lpstat', '-p'], 15)
    check(ip.list_printers() == [], '列表为空')
    txt = open(diag_file, encoding='utf-8').read() if os.path.exists(diag_file) else ''
    check('lpstat -e 异常' in txt and 'lpstat -p 异常' in txt, '两次异常都记进了日志')

    print('8. 双面判断(选项名和取值是机器字, 本来就不随语言变)')
    SCEN.clear()
    SCEN[('lpoptions', '-p')] = R(
        'PageSize/Media Size: A4 A4.Borderless Letter\n'
        'sides/Duplex: *one-sided two-sided-long-edge two-sided-short-edge\n')
    check(ip.printer_supports_duplex('EPSON_L6490') is True, '有 two-sided -> 支持双面')
    SCEN[('lpoptions', '-p')] = R('PageSize/Media Size: A4 Letter\n')
    check(ip.printer_supports_duplex('X') is False, '选项表里没有 sides -> 不支持双面')
    SCEN[('lpoptions', '-p')] = R('')
    check(ip.printer_supports_duplex('X') is True, '查不到选项表 -> 不预检')
    SCEN[('lpoptions', '-p')] = OSError('boom')
    check(ip.printer_supports_duplex('X') is True, '查询异常 -> 不预检')
    check(CALLS[-1][0] == ('lpoptions', '-p', 'X', '-l'), '命令行: %s' % (CALLS[-1][0],))

    print('9. 一台打印机都没有时的提示')
    check('打印机与扫描仪' in ip._no_printer_hint() and '诊断日志' in ip._no_printer_hint(),
          'Mac: 先提示去系统设置添加 -> %s' % ip._no_printer_hint())
    ip.IS_MAC = False
    check(ip._no_printer_hint() == '请把《打印机诊断日志.txt》发给软件开发者排查',
          'Windows: 与改动前逐字相同')
finally:
    ip.IS_MAC, ip._cups_tool, ip.app_data_dir, subprocess.run = orig

print('10. 真实枚举没被动到(这里只测 Windows 本机; 真实 macOS 上的验证在打包流水线里)')
if sys.platform == 'win32':
    n = len(ip.list_printers())
    check(n > 0, '本机枚举到 %d 台打印机' % n)
else:
    print('  跳过(非 Windows)')

print('\n结果: %s' % ('全部通过' if not fails else '%d 项失败' % len(fails)))
sys.exit(1 if fails else 0)
