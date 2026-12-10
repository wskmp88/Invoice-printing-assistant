# -*- coding: utf-8 -*-
"""发票打印助手的逻辑自测(无界面, Windows / macOS / Linux 都能跑)。

用法:
  python mac/tests/test_headless.py                          只测纯逻辑
  python mac/tests/test_headless.py --ocr-bin <ocr_lines>    再实测 macOS 的 OCR 全链路
                                                            (--ocr-bin 为编译好的 ocr_lines 路径)

全部用程序画的假发票夹具(tests/fixtures/), 不含任何真实报销数据。"""
import importlib.util
import io
import os
import sys
import tempfile
import time

import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
SRC = os.path.normpath(os.path.join(HERE, '..', 'src', 'invoice_printer.py'))
FIX = os.path.join(HERE, 'fixtures')

RESULTS = []


def check(name, cond, detail='', required=True):
    """required=False 的项只作参考(打印结果但不决定通过与否)"""
    ok = bool(cond)
    RESULTS.append((ok, required, name, detail))
    tag = 'OK  ' if ok else ('FAIL' if required else '参考')
    print('  %s %s%s' % (tag, name, (': ' + str(detail)) if detail else ''))
    return ok


def load_app():
    spec = importlib.util.spec_from_file_location('invoice_printer', SRC)
    mod = importlib.util.module_from_spec(spec)
    sys.modules['invoice_printer'] = mod
    spec.loader.exec_module(mod)
    return mod


def read(name):
    with open(os.path.join(FIX, name), 'rb') as f:
        return f.read()


def test_buyer_from_lines(ip):
    """按位置提取购买方: 与 macOS Vision OCR 输出同构的行列表(坐标为像素, 左上原点)"""
    A, B, S = ip.SELFTEST_BUYER, ip.SELFTEST_BUYER_B, ip.SELFTEST_SELLER
    print('[购买方提取]')

    def lines(buyer, seller):
        return [
            {'t': '发票号码：24312000000123456789', 'x': 40, 'y': 26, 'w': 300, 'h': 22},
            {'t': '开票日期：2026年12月10日', 'x': 990, 'y': 26, 'w': 210, 'h': 22},
            {'t': '电子发票（普通发票）', 'x': 440, 'y': 72, 'w': 360, 'h': 44},
            {'t': '购买方信息', 'x': 50, 'y': 140, 'w': 108, 'h': 22},
            {'t': '销售方信息', 'x': 640, 'y': 140, 'w': 108, 'h': 22},
            {'t': '名称：' + buyer, 'x': 50, 'y': 174, 'w': 320, 'h': 24},
            {'t': '名称：' + seller, 'x': 640, 'y': 174, 'w': 280, 'h': 24},
            {'t': '统一社会信用代码/纳税人识别号：91430100TEST000001', 'x': 50, 'y': 208, 'w': 500, 'h': 18},
            {'t': '统一社会信用代码/纳税人识别号：91110100TEST000002', 'x': 640, 'y': 208, 'w': 500, 'h': 18},
            {'t': '项目名称', 'x': 50, 'y': 248, 'w': 64, 'h': 18},
            {'t': '开票人：张三', 'x': 50, 'y': 614, 'w': 112, 'h': 18},
        ]

    got = ip.extract_buyer_from_lines(lines(A, S))
    check('识别左上角购买方, 不误取右上角销售方', got == A, got or '(空)')
    got = ip.extract_buyer_from_lines(lines(B, S))
    check('第二个购买方', got == B, got or '(空)')

    # 购买方、销售方在同一行: 销售方名字短时会落进候选区, 且它的框还高 2 像素
    # (不同 OCR 引擎给出的框各有出入) —— 仍必须取左边那个
    tie = lines(A, S)
    tie[6] = {'t': '名称：' + S, 'x': 560, 'y': 172, 'w': 280, 'h': 24}
    got = ip.extract_buyer_from_lines(tie)
    check('同一行左右两框: 取左边的购买方(右边的框略高也一样)', got == A,
          got or '(空)')
    tie[5], tie[6] = tie[6], tie[5]       # 销售方排在输入列表前面(有的引擎这样给)
    tie[5]['y'], tie[6]['y'] = 174, 176   # 且销售方的框反而矮 2 像素
    got = ip.extract_buyer_from_lines(tie)
    check('同一行左右两框: 输入顺序和框高都变了, 仍取购买方', got == A,
          got or '(空)')

    def variant(buyer_lines):
        """保持整张发票的行不变, 只把“名称：购买方”这一行换成给定内容"""
        ls = lines(A, S)
        ls[5:6] = buyer_lines
        return ls

    # 位置是相对“全部文字的范围”算的, 所以用例都基于整张发票改, 不能只给一行
    spaced = variant([{'t': '名 称：橙 子 测 试 科 技 有 限 公 司',
                       'x': 50, 'y': 174, 'w': 420, 'h': 24}])
    got = ip.extract_buyer_from_lines(spaced)
    check('汉字间有空格', got == A, got or '(空)')
    split = variant([{'t': '名称', 'x': 50, 'y': 172, 'w': 44, 'h': 20},
                     {'t': A, 'x': 50, 'y': 198, 'w': 300, 'h': 20}])
    got = ip.extract_buyer_from_lines(split)
    check('名称标签与公司名被拆成两行', got == A, got or '(空)')
    noisy = variant([{'t': '购买方名称:' + A + '湖南电子发票之子',
                      'x': 50, 'y': 174, 'w': 520, 'h': 24}])
    got = ip.extract_buyer_from_lines(noisy)
    check('公司名后面粘连了噪声文字', got == A, got or '(空)')
    check('没有 OCR 结果时返回空', ip.extract_buyer_from_lines([]) == '')
    got = ip.extract_buyer('销售方名称:%s 购买方名称:%s 纳税人识别号:9143' % (S, A))
    check('全文正则兜底取的是购买方', got == A, got or '(空)')
    got = ip._dzfp_filename_buyer('dzfp_24312000000123456789_%s_20261210103000.pdf' % B)
    check('dzfp 文件名兜底', got == B, got or '(空)')


def test_excel(ip):
    print('[Excel 提取 / WPS 嵌入单元格图片]')
    path = os.path.join(FIX, 'sample_wps_dispimg.xlsx')
    raw = ip.extract_excel_images(path)
    check('提取到 3 张嵌入图片', len(raw) == 3, len(raw))
    pos = [(r['row'], r['col']) for r in raw]
    check('图片所在行列正确', pos == [(2, 6), (2, 7), (3, 7)], pos)
    items = ip.group_items(path, raw)
    check('分组标签取自订单号列', [it.label for it in items] ==
          ['SO202612100001', 'SO202612100001', 'SO202612100002'],
          [it.label for it in items])
    check('只有「发票详情」列的图算发票', [it.is_invoice for it in items] ==
          [False, True, True], [it.is_invoice for it in items])
    check('关键信息: 名称/用途/金额/发票详情',
          items[0].detail.startswith('名称:测试服务费 / 用途:项目测试 / 金额:¥106'),
          items[0].detail)
    tmp = os.path.join(tempfile.gettempdir(), '发票打印助手_自测_无图.xlsx')
    openpyxl.Workbook().save(tmp)                     # 只有文字、没有任何图片
    check('没有嵌入图片的 Excel 返回空列表', ip.extract_excel_images(tmp) == [])
    os.remove(tmp)


def test_layout(ip):
    print('[排版 / 购买方隔离]')
    img = ip.make_test_invoice()
    voucher = ip.Image.open(io.BytesIO(read('voucher.png')))

    def item(buyer, inv=True):
        return ip.ImageItem(sheet='s', row=2, col=7, filename='x.png', data=b'',
                            label='订单', detail='名称:测试 / 金额:¥106', buyer=buyer,
                            is_invoice=inv, pil=(img if inv else voucher))

    A, B = ip.SELFTEST_BUYER, ip.SELFTEST_BUYER_B
    seq = [item(A), item('', False), item(B), item(A), item('', False)]
    opts = dict(layout='quarter', arrangement='自动', paper='A4', margin=5, gap=5,
                sep=True, label=True, side='双面', direction='纵向', autorotate=True)
    pages = ip.plan_pages(seq, opts)
    flat = [it for p in pages for it in p[2]]
    check('每张图恰好排进一次(不漏不重)', len(flat) == len(seq) and
          sorted(map(id, flat)) == sorted(map(id, seq)), '%d 页' % len(pages))
    mixed = [(k + 1, {it.buyer for it in p[2] if it.buyer})
             for k, p in enumerate(pages) if len({it.buyer for it in p[2] if it.buyer}) > 1]
    check('不同购买方不混在同一页', not mixed, mixed or '已隔离')
    check('双面时补空白反面页, 页数为偶数', len(pages) % 2 == 0, len(pages))
    page = ip.render_page(pages[0], opts, 60)
    check('渲染页面非空白', page.convert('L').getextrema()[0] < 100,
          '%dx%d' % page.size)
    check('纸张方向: 横向页面宽大于高',
          ip.render_page(pages[0], dict(opts, direction='横向'), 36).size[0] >
          ip.render_page(pages[0], dict(opts, direction='横向'), 36).size[1])
    # 手动旋转只改方向, 图片仍完整排入
    seq[0].user_rot = 90
    page_rot = ip.render_page(pages[0], opts, 60)
    check('手动旋转 90° 后仍能渲染', page_rot.size == page.size)
    seq[0].user_rot = 0


def test_font(ip):
    print('[中文字体]')
    f = ip.get_font(20)
    check('字体含中文字形(不是方框)', ip._font_ok(f), getattr(f, 'path', '') or type(f).__name__)
    if sys.platform == 'darwin':
        bundled = ip._resource_path(ip.BUNDLED_FONT)
        check('找到内置字体 Noto Sans SC', bool(bundled), bundled)
        check('macOS 上优先使用内置字体',
              bool(bundled) and os.path.samefile(f.path, bundled), f.path)
    opts = dict(layout='half', arrangement='自动', paper='A4', margin=5, gap=5,
                sep=False, label=True, side='单面', direction='纵向', autorotate=True)
    img = ip.make_test_invoice()
    it = ip.ImageItem(sheet='s', row=2, col=7, filename='x.png', data=b'',
                      label='SO202612100001', detail='名称:测试服务费 / 用途:项目测试',
                      buyer=ip.SELFTEST_BUYER, is_invoice=True, pil=img)

    def dark(o):
        return sum(1 for v in ip.render_page((1, 1, [it]), o, 72).convert("L").tobytes()
                   if v < 128)

    with_label, without = dark(opts), dark(dict(opts, label=False))
    check('打开信息标签后页面上确实多出文字', with_label > without,
          '%d > %d 个深色像素' % (with_label, without))
    lines = ip.wrap_text('订单号【名称】【用途】【金额】购买方:' + ip.SELFTEST_BUYER,
                         ip.get_font(14), 300, 3)
    check('标签折行正常', 1 <= len(lines) <= 3, lines)


def test_ocr(ip, ocr_bin):
    """macOS 实测: ocr_lines(Vision) → 购买方提取全链路"""
    print('[macOS OCR 全链路: %s]' % ocr_bin)
    os.environ['INVOICE_OCR_BIN'] = ocr_bin
    check('OCR 工具可用(ip.ocr_available())', ip.ocr_available() and
          os.path.samefile(ip._mac_ocr_bin(), ocr_bin), ip._mac_ocr_bin())
    A, B = ip.SELFTEST_BUYER, ip.SELFTEST_BUYER_B
    # 拍照夹具(倾斜/噪点/压缩)只作参考: 照片的识别率取决于系统 OCR, 不作为发布门槛,
    # 但要把逐行结果打出来, 便于判断 Vision 在照片上的真实表现
    for name, want, required in (('invoice_clean.png', A, True),
                                 ('invoice_clean_b.png', B, True),
                                 ('invoice_photo.jpg', A, False)):
        data = read(name)
        t0 = time.time()
        lines = ip.ocr_image_lines(data, '.png', timeout=90)
        got = ip.extract_buyer_from_lines(lines) or \
            ip.extract_buyer(' '.join(p['t'] for p in lines))
        check('%s → 购买方' % name, got == want,
              '「%s」(期望「%s」), %d 行, %.1f 秒' % (got or '(空)', want, len(lines),
                                               time.time() - t0), required)
        if not lines:
            continue
        check('  行坐标为整数像素且在图内', all(
            isinstance(p[k], int) for p in lines for k in 'xywh') and
            all(0 <= p['x'] and 0 <= p['y'] and p['w'] > 0 and p['h'] > 0
                for p in lines), '%d~%d 行示例 %s' % (0, len(lines) - 1,
                                                   {k: lines[0][k] for k in 'xywh'}),
              required)
        # 没识别对就把逐行结果打出来(打包日志里直接能看到 OCR 读成了什么, 免得再跑一轮)
        if got != want:
            H = max(p['y'] + p['h'] for p in lines) or 1
            W = max(p['x'] + p['w'] for p in lines) or 1
            for p in sorted(lines, key=lambda p: p['y']):
                print('       yc=%.2f xc=%.2f  %s' % (
                    (p['y'] + p['h'] / 2) / H, (p['x'] + p['w'] / 2) / W, p['t']))
    buf = io.BytesIO()
    ip.make_test_invoice().save(buf, format='PNG')        # 用本机找到的字体现画
    got = ip.ocr_extract_buyer(buf.getvalue(), '.png')
    check('现画的测试发票(内置字体) → 购买方', got == A, got or '(空)')
    pdf = ip._load_pdf_pages(os.path.join(FIX, 'invoice_clean.pdf'))
    check('PDF 按页渲染出 1 页', len(pdf) == 1, len(pdf))
    if pdf:
        got = ip.ocr_extract_buyer(pdf[0].data, '.png')
        check('PDF 发票 → 购买方', got == A, got or '(空)')
    blob = ip._ocr_jpeg(read('voucher.png'))
    check('OCR 预处理: PNG → JPEG', bool(blob) and blob[:2] == b'\xff\xd8',
          len(blob) if blob else None)
    check('OCR 预处理: 超大图缩到长边 2400 以内', max(
        ip.Image.open(io.BytesIO(ip._ocr_jpeg(read('invoice_clean.png'), 300))).size) <= 300)
    check('OCR 预处理: 坏数据返回 None 而不抛异常', ip._ocr_jpeg(b'not an image') is None)


def main():
    ocr_bin = None
    if len(sys.argv) > 2 and sys.argv[1] == '--ocr-bin':
        ocr_bin = os.path.abspath(sys.argv[2])
    ip = load_app()
    print('模块: %s (%s %s)' % (SRC, ip.APP_VERSION, ip.sys.platform))
    test_buyer_from_lines(ip)
    test_excel(ip)
    test_layout(ip)
    test_font(ip)
    if ocr_bin:
        test_ocr(ip, ocr_bin)
    bad = [r for r in RESULTS if not r[0] and r[1]]
    refs = [r for r in RESULTS if not r[0] and not r[1]]
    print('\n共 %d 项, 通过 %d, 失败 %d, 仅供参考未达 %d 项'
          % (len(RESULTS), len(RESULTS) - len(bad) - len(refs), len(bad), len(refs)))
    for _ok, _req, name, detail in bad:
        print('  FAILED: %s %s' % (name, detail))
    sys.exit(1 if bad else 0)


if __name__ == '__main__':
    main()
