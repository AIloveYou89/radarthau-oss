# RadarThau · Trích văn bản DOCX

Công cụ dòng lệnh đọc phần thân tài liệu Word bằng Python 3.10+ và thư viện chuẩn. Dùng để rà soát nội dung hồ sơ thầu theo đoạn và bảng. Các ô trong cùng hàng được phân cách bằng dấu ` | `. Công cụ bỏ qua chữ đã xoá trong thẻ `w:delText`.

```bash
python3 doc2txt.py "Chương V.docx" -o chuongV.txt
python3 -m unittest -v
```

Bài kiểm thử tự tạo dữ liệu trong thư mục tạm. Chỉ dùng tài liệu đáng tin cậy. Công cụ đọc XML vào RAM, không nhận dạng chữ từ ảnh, không trích đầu trang hay chân trang và không giữ nguyên bố cục. Đối chiếu bản Word gốc trước khi trích dẫn.

## English

Extract UTF-8 text from the body of a trusted Word document, including table rows, tabs and line breaks. Useful for searching Vietnamese tender documents locally. Python 3.10+ with no additional dependencies. Run `python3 doc2txt.py input.docx` to print to standard output. The `-o` option overwrites the destination file, so use a new file name.

For example, a two-column table yields one line per row:

```text
Mặt hàng | Số lượng
Bút chì | 20
```

The tool skips deleted text marked with `w:delText`. It does not perform OCR or extract headers and footers. Verify critical wording against the original document. The parser loads XML into memory.

## Contributing

Run `python3 -m unittest -v` before submitting changes. Use synthetic examples only. Please leave confidential documents, identifying details and extracted text out of issues and pull requests.

[MIT License](LICENSE)
