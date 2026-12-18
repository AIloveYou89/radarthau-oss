#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
doc2txt.py — bóc CHỮ từ file .docx (Word) ra text thuần, giữ đúng ranh giới đoạn/bảng.

Vì sao viết lại (29/07/2026): bản cũ dùng regex `<w:t[^>]*>` — biểu thức này khớp
NHẦM cả `<w:tabs>`, `<w:tblPr>`, `<w:tcPr>` nên output còn dính XML thô, phải chữa
cháy bằng `| sed 's/<[^>]*>//g'` ở ngoài. Bản này dùng `xml.etree.ElementTree`
(thư viện chuẩn Python, không cài thêm gì) nên KHÔNG cần sed, không rơi chữ.

Giữ nguyên:
  - mỗi <w:p>            → 1 dòng
  - <w:tab/>             → ký tự tab
  - <w:br/> / <w:cr/>    → xuống dòng
  - ô trong bảng         → ngăn bằng ' | '
  - hàng trong bảng      → 1 dòng
  - bảng lồng trong ô    → xử lý đệ quy

Bỏ qua có chủ ý:
  - <w:delText>  = chữ ĐÃ XOÁ trong bản theo dõi sửa đổi (track changes).
                   Lấy vào là đọc nhầm điều khoản chủ đầu tư đã bỏ.

Dùng:
  python3 doc2txt.py "Chương V.docx" > chuongV.txt
  python3 doc2txt.py "Chương V.docx" -o chuongV.txt

Tự kiểm: python3 test_doc2txt.py
"""

import argparse
import sys
import zipfile
import xml.etree.ElementTree as ET

W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'


def _q(ten: str) -> str:
    """Tên thẻ đầy đủ kèm namespace, vd 'p' → '{...main}p'."""
    return f'{{{W}}}{ten}'


def _chu_trong_doan(node) -> str:
    """Gom chữ trong 1 <w:p> theo ĐÚNG thứ tự xuất hiện trong file."""
    ra = []
    for e in node.iter():
        tag = e.tag
        if tag == _q('t'):
            ra.append(e.text or '')
        elif tag == _q('tab'):
            ra.append('\t')
        elif tag in (_q('br'), _q('cr')):
            ra.append('\n')
        # _q('delText') → bỏ, xem docstring
    return ''.join(ra)


def _doc_khoi(cha, ra: list):
    """Duyệt các khối con (đoạn / bảng) của 1 phần tử, ghi dòng vào `ra`."""
    for con in cha:
        if con.tag == _q('p'):
            ra.append(_chu_trong_doan(con))
        elif con.tag == _q('tbl'):
            for hang in con.findall(_q('tr')):
                o_text = []
                for o in hang.findall(_q('tc')):
                    trong_o = []
                    _doc_khoi(o, trong_o)          # đệ quy: ô có thể chứa bảng con
                    o_text.append(' '.join(x.strip() for x in trong_o if x.strip()))
                ra.append(' | '.join(o_text))
        elif con.tag in (_q('sdt'), _q('sdtContent')):
            _doc_khoi(con, ra)                      # nội dung trong content-control


def doc_docx(duong_dan: str) -> str:
    """Trả về text thuần của file .docx. Ném ValueError nếu file không phải .docx."""
    if not zipfile.is_zipfile(duong_dan):
        raise ValueError(
            f'"{duong_dan}" không phải file .docx (file .docx thật là một gói ZIP). '
            'File .doc đời cũ hoặc .pdf phải mở bằng Word rồi lưu lại thành .docx.'
        )
    with zipfile.ZipFile(duong_dan) as z:
        if 'word/document.xml' not in z.namelist():
            raise ValueError(
                f'"{duong_dan}" là gói ZIP nhưng KHÔNG có "word/document.xml" — '
                'không phải tài liệu Word (có thể là .xlsx / .pptx / file nén thường).'
            )
        xml_tho = z.read('word/document.xml')

    goc = ET.fromstring(xml_tho)
    than = goc.find(_q('body'))
    if than is None:
        raise ValueError(f'"{duong_dan}": không thấy phần thân tài liệu (<w:body>).')

    dong = []
    _doc_khoi(than, dong)

    # gộp tối đa 1 dòng trống liên tiếp cho dễ đọc, không đụng vào nội dung
    ra, trong_truoc = [], False
    for d in dong:
        trong = not d.strip()
        if trong and trong_truoc:
            continue
        ra.append(d.rstrip())
        trong_truoc = trong
    return '\n'.join(ra).strip() + '\n'


def main():
    p = argparse.ArgumentParser(description='Bóc chữ từ file .docx ra text thuần.')
    p.add_argument('file', help='đường dẫn file .docx')
    p.add_argument('-o', '--out', help='ghi ra file (mặc định in ra màn hình)')
    a = p.parse_args()

    try:
        s = doc_docx(a.file)
    except (ValueError, FileNotFoundError, zipfile.BadZipFile) as e:
        print(f'LỖI: {e}', file=sys.stderr)
        return 2
    except ET.ParseError as e:
        print(f'LỖI: file .docx hỏng, không đọc được XML bên trong — {e}', file=sys.stderr)
        return 2

    if a.out:
        with open(a.out, 'w', encoding='utf-8') as f:
            f.write(s)
        print(f'Đã ghi {len(s)} ký tự vào {a.out}')
    else:
        sys.stdout.write(s)
    return 0


if __name__ == '__main__':
    sys.exit(main())
