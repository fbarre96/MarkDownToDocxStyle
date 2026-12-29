import unittest
from io import BytesIO

from docx import Document
from docx.enum.style import WD_STYLE_TYPE

from markdowntodocx.markdownconverter import convertMarkdownInFile


class HyperlinkTest(unittest.TestCase):
    def test_url_split_across_runs(self):
        document = Document()
        document.styles.add_style("Code", WD_STYLE_TYPE.PARAGRAPH)
        document.styles.add_style("CodeStyle", WD_STYLE_TYPE.CHARACTER)
        url = "https://example.org/docs"
        suffixes = [" before signing.", ""]
        for suffix in suffixes:
            paragraph = document.add_paragraph("Read https://example.")
            paragraph.add_run("org/")
            paragraph.add_run("docs" + suffix)

        source, result = BytesIO(), BytesIO()
        document.save(source)
        success, message = convertMarkdownInFile(source, result)
        self.assertTrue(success, message)

        converted = Document(result)
        self.assertEqual(len(converted.paragraphs), len(suffixes))
        for paragraph, suffix in zip(converted.paragraphs, suffixes):
            with self.subTest(suffix=suffix):
                self.assertEqual(paragraph.text, "Read " + url + suffix)
                self.assertEqual([link.address for link in paragraph.hyperlinks], [url])
