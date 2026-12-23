import io, json, sys, tempfile, unittest, zipfile, zlib
from pathlib import Path
sys.path.insert(0,str(Path(__file__).resolve().parent.parent))
from convertcore.core import (convert_bytes, convert_file, batch_convert, md_table,
                              is_safe_zip_name, MAX_ZIP_ENTRIES)
from convertcore.cli import main as cli

def make_docx():
    buf=io.BytesIO()
    with zipfile.ZipFile(buf,"w") as z:
        z.writestr("word/_rels/document.xml.rels",
          '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
          '<Relationship Id="rId1" Target="https://example.com"/>'
          '<Relationship Id="rId2" Target="media/pic.png"/></Relationships>')
        z.writestr("word/document.xml",
          '<?xml version="1.0"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
          'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
          'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:body>'
          '<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>大标题</w:t></w:r></w:p>'
          '<w:p><w:r><w:t>普通 </w:t></w:r><w:r><w:rPr><w:b/></w:rPr><w:t>加粗</w:t></w:r>'
          '<w:r><w:rPr><w:i/></w:rPr><w:t>斜体</w:t></w:r>'
          '<w:hyperlink r:id="rId1"><w:r><w:t>链接</w:t></w:r></w:hyperlink>'
          '<w:r><w:drawing><a:blip r:embed="rId2"/></w:drawing></w:r></w:p>'
          '<w:tbl><w:tr><w:tc><w:p><w:r><w:t>列|一</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>列二</w:t></w:r></w:p></w:tc></w:tr>'
          '<w:tr><w:tc><w:p><w:r><w:t>甲</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>乙</w:t></w:r></w:p></w:tc></w:tr></w:tbl>'
          '</w:body></w:document>')
    return buf.getvalue()

def make_xlsx():
    buf=io.BytesIO()
    with zipfile.ZipFile(buf,"w") as z:
        z.writestr("xl/sharedStrings.xml",'<?xml version="1.0"?><sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
          '<si><t>名称</t></si><si><t>分数</t></si><si><t>小明</t></si></sst>')
        z.writestr("xl/workbook.xml",'<?xml version="1.0"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
          'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>'
          '<sheet name="成绩" r:id="rId1"/><sheet name="空表" r:id="rId2"/></sheets></workbook>')
        z.writestr("xl/_rels/workbook.xml.rels",'<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
          '<Relationship Id="rId1" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Target="worksheets/sheet2.xml"/></Relationships>')
        z.writestr("xl/worksheets/sheet1.xml",'<?xml version="1.0"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>'
          '<row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c></row>'
          '<row r="2"><c r="A2" t="s"><v>2</v></c><c r="B2"><v>95</v></c></row></sheetData></worksheet>')
        z.writestr("xl/worksheets/sheet2.xml",'<?xml version="1.0"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData/></worksheet>')
    return buf.getvalue()

def make_pptx():
    buf=io.BytesIO()
    ns=('xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" '
        'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"')
    with zipfile.ZipFile(buf,"w") as z:
        z.writestr("ppt/slides/slide1.xml",f'<?xml version="1.0"?><p:sld {ns}><p:cSld><p:spTree>'
          '<p:sp><p:nvSpPr><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr><p:txBody><a:p><a:r><a:t>演示标题</a:t></a:r></a:p></p:txBody></p:sp>'
          '<p:sp><p:txBody><a:p><a:r><a:t>要点一</a:t></a:r></a:p><a:p><a:pPr lvl="1"/><a:r><a:t>子要点</a:t></a:r></a:p></p:txBody></p:sp>'
          '</p:spTree></p:cSld></p:sld>')
        z.writestr("ppt/slides/_rels/slide1.xml.rels",'<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
          '<Relationship Id="rId1" Target="../notesSlides/notesSlide1.xml"/></Relationships>')
        z.writestr("ppt/notesSlides/notesSlide1.xml",f'<?xml version="1.0"?><p:notes {ns}><p:cSld><p:spTree>'
          '<p:sp><p:txBody><a:p><a:r><a:t>讲者备注内容</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld></p:notes>')
    return buf.getvalue()

def make_pdf():
    content=b"BT /F1 24 Tf (Hello PDF) Tj T* [(Second ) 10 (line)] TJ ET"
    comp=zlib.compress(content)
    return (b"%PDF-1.4\n1 0 obj<</Length "+str(len(comp)).encode()+b"/Filter/FlateDecode>>stream\n"+comp+b"\nendstream endobj\n%%EOF")

class T(unittest.TestCase):
    def test_txt(self): self.assertEqual(convert_bytes("a.txt","甲\r\n\r\n\r\n乙  \n".encode()),"甲\n\n乙\n")
    def test_html(self):
        md=convert_bytes("a.html","<h1>题</h1><p>你好 <strong>粗</strong> <a href='https://x.com'>链</a> <img alt='图' src='i.png'></p><ul><li>一</li></ul><table><tr><th>A|B</th><th>C</th></tr><tr><td>1</td><td>2</td></tr></table><pre>code\nline</pre><script>evil()</script>".encode())
        for s in ("# 题","**粗**","[链](https://x.com)","![图](i.png)","- 一","A\\|B","```","code"): self.assertIn(s,md)
        self.assertNotIn("evil",md)
    def test_csv_escape(self):
        md=convert_bytes("a.csv","名,值\n甲|乙,1\n".encode()); self.assertIn("甲\\|乙",md); self.assertIn("| --- | --- |",md)
    def test_tsv(self): self.assertIn("| a | b |",convert_bytes("a.tsv",b"a\tb\n1\t2\n"))
    def test_json_table(self):
        md=convert_bytes("a.json",json.dumps({"成员":[{"名":"甲","分":9},{"名":"乙","分":8,"注":"x"}]},ensure_ascii=False).encode())
        self.assertIn("## 成员",md); self.assertIn("| 名 | 分 | 注 |",md); self.assertIn("| 甲 | 9 |  |",md)
    def test_json_scalar(self): self.assertIn("项目",convert_bytes("a.json",'{"项目":"小狗","开":true}'.encode()))
    def test_xml(self):
        md=convert_bytes("a.xml",'<root ver="1"><item>内容</item></root>'.encode())
        self.assertIn("## root（ver=1）",md); self.assertIn("内容",md)
    def test_docx(self):
        md=convert_bytes("a.docx",make_docx())
        for s in ("# 大标题","**加粗**","*斜体*","[链接](https://example.com)","![图片](media/pic.png)","列\\|一","| 甲 | 乙 |"): self.assertIn(s,md)
    def test_xlsx(self):
        md=convert_bytes("a.xlsx",make_xlsx())
        for s in ("## 成绩","| 名称 | 分数 |","| 小明 | 95 |","## 空表","空工作表"): self.assertIn(s,md)
    def test_pptx(self):
        md=convert_bytes("a.pptx",make_pptx())
        for s in ("## 第 1 页：演示标题","- 要点一","  - 子要点","备注：讲者备注内容"): self.assertIn(s,md)
    def test_pdf(self):
        md=convert_bytes("a.pdf",make_pdf())
        self.assertIn("Hello PDF",md); self.assertIn("Second line",md); self.assertIn("粗提取",md)
    def test_pdf_no_text(self):
        md=convert_bytes("a.pdf",b"%PDF-1.4\n%%EOF"); self.assertIn("扫描件",md)
    def test_unsupported(self):
        with self.assertRaises(ValueError): convert_bytes("a.exe",b"x")
    def test_zip_traversal(self):
        self.assertFalse(is_safe_zip_name("../evil")); self.assertFalse(is_safe_zip_name("/abs")); self.assertTrue(is_safe_zip_name("word/document.xml"))
        buf=io.BytesIO()
        with zipfile.ZipFile(buf,"w") as z: z.writestr("../evil","x"); z.writestr("word/document.xml","<x/>")
        with self.assertRaises(ValueError): convert_bytes("a.docx",buf.getvalue())
    def test_table_pad(self): self.assertIn("| a |  |",md_table([["a"],["1","2"]]))
    def test_batch_and_no_overwrite(self):
        with tempfile.TemporaryDirectory() as td:
            src=Path(td)/"in"; (src/"sub").mkdir(parents=True)
            (src/"a.html").write_text("<h1>甲</h1>",encoding="utf-8")
            (src/"sub"/"b.csv").write_text("x,y\n1,2\n",encoding="utf-8")
            (src/"c.bin").write_bytes(b"\x00")
            (src/"bad.json").write_text("{bad",encoding="utf-8")
            out=Path(td)/"out"; (out).mkdir(); (out/"a.md").write_text("旧文件勿覆盖",encoding="utf-8")
            r=batch_convert(src,out)
            self.assertEqual(len(r["converted"]),2); self.assertEqual(len(r["skipped"]),1); self.assertEqual(len(r["failed"]),1)
            self.assertEqual((out/"a.md").read_text(encoding="utf-8"),"旧文件勿覆盖")
            self.assertTrue((out/"a-1.md").exists()); self.assertTrue((out/"sub"/"b.md").exists())
    def test_cli_formats_demo(self):
        self.assertEqual(cli(["formats"]),0)
        with tempfile.TemporaryDirectory() as td:
            self.assertEqual(cli(["demo","-o",str(Path(td)/"demo")]),0)
            self.assertTrue(list((Path(td)/"demo"/"markdown").glob("*.md")))

def make_epub():
    buf=io.BytesIO()
    with zipfile.ZipFile(buf,"w") as z:
        z.writestr("mimetype","application/epub+zip")
        z.writestr("META-INF/container.xml",
          '<?xml version="1.0"?><container xmlns="urn:oasis:names:tc:opendocument:xmlns:container">'
          '<rootfiles><rootfile full-path="OEBPS/content.opf"/></rootfiles></container>')
        z.writestr("OEBPS/content.opf",
          '<?xml version="1.0"?><package xmlns="http://www.idpf.org/2007/opf" '
          'xmlns:dc="http://purl.org/dc/elements/1.1/"><metadata>'
          '<dc:title>小狗之书</dc:title><dc:creator>主人</dc:creator></metadata>'
          '<manifest><item id="c2" href="ch2.xhtml" media-type="application/xhtml+xml"/>'
          '<item id="c1" href="ch1.xhtml" media-type="application/xhtml+xml"/>'
          '<item id="nav" href="nav.xhtml" media-type="application/xhtml+xml"/></manifest>'
          '<spine><itemref idref="c1"/><itemref idref="c2"/>'
          '<itemref idref="nav" linear="no"/></spine></package>')
        z.writestr("OEBPS/ch1.xhtml","<html><body><h1>第一章</h1><p>开头</p></body></html>")
        z.writestr("OEBPS/ch2.xhtml","<html><body><h1>第二章</h1><p>结尾</p></body></html>")
        z.writestr("OEBPS/nav.xhtml","<html><body><p>导航不应出现</p></body></html>")
    return buf.getvalue()

class TestV110(unittest.TestCase):
    def test_epub_spine_order_and_metadata(self):
        md=convert_bytes("book.epub",make_epub())
        self.assertIn("# 小狗之书",md); self.assertIn("作者：主人",md)
        self.assertLess(md.index("第一章"),md.index("第二章"))
        self.assertNotIn("导航不应出现",md)
    def test_zip_traversal_merge_and_nested(self):
        inner=io.BytesIO()
        with zipfile.ZipFile(inner,"w") as z: z.writestr("x.txt","内层")
        buf=io.BytesIO()
        with zipfile.ZipFile(buf,"w") as z:
            z.writestr("a/说明.txt","你好 zip")
            z.writestr("数据.csv","名,量\n苹果,3\n")
            z.writestr("pic.png",b"\x89PNG")
            z.writestr("nested.zip",inner.getvalue())
            z.writestr("bad.json","{bad")
        md=convert_bytes("pack.zip",buf.getvalue())
        self.assertIn("## a/说明.txt",md); self.assertIn("你好 zip",md)
        self.assertIn("| 苹果 | 3 |",md); self.assertIn("嵌套 zip 不递归",md)
        self.assertIn("转换失败",md); self.assertIn("成功 2",md)
    def test_zip_entry_limit(self):
        buf=io.BytesIO()
        with zipfile.ZipFile(buf,"w") as z:
            for i in range(MAX_ZIP_ENTRIES+1): z.writestr(f"f{i}.txt","x")
        with self.assertRaises(ValueError): convert_bytes("big.zip",buf.getvalue())
    def test_html_task_list_and_strike(self):
        md=convert_bytes("a.html",b"<ul><li><input type=checkbox checked>done</li>"
                         b"<li><input type=checkbox>todo</li></ul><p><del>old</del></p>")
        self.assertIn("- [x] done",md); self.assertIn("- [ ] todo",md); self.assertIn("~~old~~",md)

if __name__=="__main__": unittest.main()
