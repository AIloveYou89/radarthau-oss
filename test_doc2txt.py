import unittest
from tempfile import TemporaryDirectory
from pathlib import Path
from zipfile import ZipFile
from doc2txt import doc_docx

class Extract(unittest.TestCase):
    def setUp(self):
        folder = TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.path = Path(folder.name) / 'sample.docx'

    def extract(self, body):
        ns = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
        with ZipFile(self.path, 'w') as z:
            z.writestr('word/document.xml', f'<w:document xmlns:w="{ns}"><w:body>{body}</w:body></w:document>')
        return doc_docx(self.path)

    def test_revision(self):
        self.assertEqual(self.extract('<w:p><w:del><w:r><w:delText>Đã bỏ</w:delText></w:r></w:del><w:r><w:t>Yêu cầu</w:t></w:r></w:p>'), 'Yêu cầu\n')

    def test_table(self):
        cells = ''.join(f'<w:tc><w:p><w:r><w:t>{v}</w:t></w:r></w:p></w:tc>' for v in ['Mục', 'Số lượng'])
        self.assertEqual(self.extract(f'<w:tbl><w:tr>{cells}</w:tr></w:tbl>'), 'Mục | Số lượng\n')

    def test_breaks(self):
        self.assertEqual(self.extract('<w:p><w:r><w:t>A</w:t><w:tab/><w:t>B</w:t><w:br/><w:t>C</w:t></w:r></w:p>'), 'A\tB\nC\n')

    def test_non_word_zip(self):
        with ZipFile(self.path, 'w') as z:
            z.writestr('other.xml', '<other/>')
        with self.assertRaises(ValueError):
            doc_docx(self.path)

    def test_invalid(self):
        self.path.write_text('invalid')
        with self.assertRaises(ValueError):
            doc_docx(self.path)

if __name__ == '__main__':
    unittest.main()
