# -*- coding: utf-8 -*-
"""生成打包自检用的夹具 —— 全部由程序现画, 都是假数据, 不含任何真实发票或员工信息。

运行(任意系统):  python mac/tests/make_fixtures.py     → 写入 mac/tests/fixtures/

夹具清单:
  invoice_clean.png        横版数电票(购买方 A: 橙子测试科技有限公司)
  invoice_clean_b.png      同版式, 购买方 B(清风测试服务有限公司) —— 验证按购买方隔离
  invoice_photo.jpg        模拟手机拍照: 四周留边、轻微倾斜、噪点、JPEG 压缩
  invoice_clean.pdf        invoice_clean 转成的单页 PDF(电子发票的常见形态)
  voucher.png              竖版付款凭证截图(非发票)
  sample_wps_dispimg.xlsx  报销单, 图片是 WPS「嵌入单元格」方式存的(公司真实报销单的存图方式)
"""

import io
import os
import re
import sys
import zipfile

import openpyxl
from openpyxl.styles import Alignment, Font
from PIL import Image, ImageDraw, ImageFilter

HERE = os.path.dirname(os.path.abspath(__file__))
SRC_DIR = os.path.normpath(os.path.join(HERE, '..', 'src'))
OUT = os.path.join(HERE, 'fixtures')

sys.path.insert(0, SRC_DIR)
import invoice_printer as ip  # noqa: E402

A, B, S = ip.SELFTEST_BUYER, ip.SELFTEST_BUYER_B, ip.SELFTEST_SELLER


def make_voucher():
    """竖版付款凭证截图(非发票)"""
    img = Image.new('RGB', (440, 860), (247, 247, 247))
    d = ImageDraw.Draw(img)
    d.rectangle([0, 0, 439, 110], fill=(7, 193, 96))
    d.text((220, 60), '微信支付凭证(测试)', font=ip.get_font(28), fill='white',
           anchor='mm')
    for y, k, v in ((160, '付款方式', '零钱'), (260, '收款方', S),
                    (360, '商品说明', '转账-测试')):
        d.text((30, y), k, font=ip.get_font(18), fill=(90, 90, 90))
        d.text((30, y + 40), v, font=ip.get_font(20), fill=(20, 20, 20))
    d.text((220, 520), '-¥106.00', font=ip.get_font(44), fill=(20, 20, 20),
           anchor='mm')
    d.text((220, 600), '支付时间：2026-12-10 10:00:00', font=ip.get_font(14),
           fill=(120, 120, 120), anchor='mm')
    d.text((220, 820), '★ 测试用假凭证 ★', font=ip.get_font(16),
           fill=(170, 170, 170), anchor='mm')
    return img


def make_photo(base):
    """模拟手机拍照: 缩小后贴在深色桌面上, 轻微倾斜, 加噪点和轻微模糊, 再 JPEG 压缩"""
    inv = base.resize((1054, 595), Image.Resampling.LANCZOS)
    bg = (96, 92, 88)
    canvas = Image.new('RGB', (1400, 1050), bg)
    canvas.paste(inv, (173, 228))
    canvas = canvas.rotate(-1.6, resample=Image.Resampling.BICUBIC,
                           fillcolor=bg)
    noise = Image.effect_noise(canvas.size, 18).convert('L')
    canvas = Image.blend(canvas, Image.merge('RGB', (noise, noise, noise)), 0.06)
    canvas = canvas.filter(ImageFilter.GaussianBlur(0.6))
    buf = io.BytesIO()
    canvas.save(buf, 'JPEG', quality=70)
    return buf.getvalue()


def png_bytes(img):
    buf = io.BytesIO()
    img.save(buf, format='PNG')
    return buf.getvalue()


# WPS「嵌入单元格图片」: 图片清单 xl/cellimages.xml + 单元格里的 =DISPIMG("ID",1) 公式
CELLIMAGES = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
    '<etc:cellImages xmlns:etc="http://www.wps.cn/officeDocument/2017/etCustomData"'
    ' xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"'
    ' xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
    ' xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">\n'
    '%s</etc:cellImages>\n')
CELL_IMAGE = (
    ' <etc:cellImage><xdr:pic><xdr:nvPicPr><xdr:cNvPr id="%d" name="%s"/>'
    '<xdr:cNvPicPr/></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="%s"/>'
    '<a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr><a:xfrm>'
    '<a:off x="0" y="0"/><a:ext cx="0" cy="0"/></a:xfrm><a:prstGeom prst="rect">'
    '<a:avLst/></a:prstGeom></xdr:spPr></xdr:pic></etc:cellImage>\n')
RELS = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">\n'
    '%s</Relationships>\n')
REL = (' <Relationship Id="%s" Type="http://schemas.openxmlformats.org/'
       'officeDocument/2006/relationships/image" Target="media/%s"/>\n')


def make_wps_xlsx(path, images):
    """images: [(DISPIMG 的 ID, PNG 字节), ...] → WPS 嵌入单元格图片版式的报销单"""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = '报销明细'
    headers = ['序号', '订单号', '名称', '用途', '金额(元)', '凭证', '发票详情']
    for c, h in enumerate(headers, 1):
        cell = ws.cell(row=1, column=c, value=h)
        cell.font = Font(bold=True)
        cell.alignment = Alignment(horizontal='center')
    ws['A2'], ws['B2'] = 1, 'SO202612100001'
    ws['C2'], ws['D2'], ws['E2'] = '测试服务费', '项目测试', 106
    ws['F2'] = '_xlfn.DISPIMG("%s",1)' % images[0][0]       # 付款凭证(非发票)
    ws['G2'] = '_xlfn.DISPIMG("%s",1)' % images[1][0]       # 发票 A
    ws['A3'], ws['B3'] = 2, 'SO202612100002'
    ws['C3'], ws['D3'], ws['E3'] = '咨询服务费', '日常咨询', 88
    ws['F3'] = '无'
    ws['G3'] = '_xlfn.DISPIMG("%s",1)' % images[2][0]       # 发票 B

    raw = io.BytesIO()
    wb.save(raw)
    items_xml, rels_xml = '', ''
    for i, (img_id, _b) in enumerate(images, 1):
        items_xml += CELL_IMAGE % (i + 1, img_id, 'rId%d' % i)
        rels_xml += REL % ('rId%d' % i, 'image%d.png' % i)
    raw.seek(0)
    os.makedirs(os.path.dirname(path), exist_ok=True)
    # openpyxl 把 DISPIMG(...) 当普通文字存; 真实的 WPS 文件是公式单元格:
    #   <c r="G2" t="str"><f>_xlfn.DISPIMG("ID_A1",1)</f><v>_xlfn.DISPIMG("ID_A1",1)</v></c>
    # 这里按真实形态改写
    formulas = ['F2', 'G2', 'G3']
    with zipfile.ZipFile(raw) as zin, \
            zipfile.ZipFile(path, 'w', zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == '[Content_Types].xml':
                data = data.replace(
                    b'</Types>',
                    b'<Override PartName="/xl/cellimages.xml"'
                    b' ContentType="application/xml"/></Types>')
            elif item.filename.startswith('xl/worksheets/'):
                xml = data.decode('utf-8')
                for ref in formulas:
                    xml = re.sub(
                        r'<c r="%s"([^>]*)><is><t>([^<]*)</t></is></c>' % ref,
                        r'<c r="%s" t="str"><f>\2</f><v>\2</v></c>' % ref, xml)
                data = xml.encode('utf-8')
            zout.writestr(item, data)
        zout.writestr('xl/cellimages.xml', (CELLIMAGES % items_xml).encode('utf-8'))
        zout.writestr('xl/_rels/cellimages.xml.rels',
                      (RELS % rels_xml).encode('utf-8'))
        for i, (_img_id, blob) in enumerate(images, 1):
            zout.writestr('xl/media/image%d.png' % i, blob)


def main():
    os.makedirs(OUT, exist_ok=True)
    inv_a = ip.make_test_invoice(A, S)
    inv_b = ip.make_test_invoice(B, '阳光雨露科技有限公司')
    voucher = make_voucher()
    files = {
        'invoice_clean.png': png_bytes(inv_a),
        'invoice_clean_b.png': png_bytes(inv_b),
        'voucher.png': png_bytes(voucher),
        'invoice_photo.jpg': make_photo(inv_a),
    }
    for name, blob in files.items():
        with open(os.path.join(OUT, name), 'wb') as f:
            f.write(blob)
    inv_a.save(os.path.join(OUT, 'invoice_clean.pdf'), 'PDF', resolution=150.0)
    make_wps_xlsx(os.path.join(OUT, 'sample_wps_dispimg.xlsx'),
                  [('ID_V1', files['voucher.png']),
                   ('ID_A1', files['invoice_clean.png']),
                   ('ID_B1', files['invoice_clean_b.png'])])
    for name in sorted(os.listdir(OUT)):
        print('  %-26s %8d 字节' % (name, os.path.getsize(os.path.join(OUT, name))))
    print('夹具已生成:', OUT)


if __name__ == '__main__':
    main()
