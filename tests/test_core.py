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


ODF_NS=('xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" '
 'xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" '
 'xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" '
 'xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" '
 'xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" '
 'xmlns:xlink="http://www.w3.org/1999/xlink" '
 'xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" '
 'xmlns:presentation="urn:oasis:names:tc:opendocument:xmlns:presentation:1.0"')

def make_odf(content, meta=""):
    buf=io.BytesIO()
    with zipfile.ZipFile(buf,"w") as z:
        if meta: z.writestr("meta.xml",meta)
        z.writestr("content.xml",f'<office:document-content {ODF_NS}>{content}</office:document-content>')
    return buf.getvalue()

class TestV120(unittest.TestCase):
    def test_odt_heading_bold_link_list_table_meta(self):
        data=make_odf(
          '<office:automatic-styles><style:style style:name="B1" style:family="text">'
          '<style:text-properties fo:font-weight="bold"/></style:style></office:automatic-styles>'
          '<office:body><office:text><text:h text:outline-level="2">章</text:h>'
          '<text:p>你好 <text:span text:style-name="B1">粗</text:span> '
          '<text:a xlink:href="https://x.com">链</text:a></text:p>'
          '<text:list><text:list-item><text:p>项</text:p>'
          '<text:list><text:list-item><text:p>子项</text:p></text:list-item></text:list>'
          '</text:list-item></text:list>'
          '<table:table><table:table-row><table:table-cell><text:p>A|B</text:p></table:table-cell>'
          '<table:table-cell><text:p>C</text:p></table:table-cell></table:table-row></table:table>'
          '</office:text></office:body>',
          meta='<office:document-meta xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" '
               'xmlns:dc="http://purl.org/dc/elements/1.1/"><office:meta><dc:title>书名</dc:title>'
               '<dc:creator>主人</dc:creator></office:meta></office:document-meta>')
        md=convert_bytes("a.odt",data)
        for x in ("# 书名","作者：主人","## 章","**粗**","[链](https://x.com)","- 项","  - 子项","A\\|B"):
            self.assertIn(x,md)
    def test_ods_sheets_and_repeated_empty(self):
        data=make_odf('<office:body><office:spreadsheet>'
          '<table:table table:name="成绩"><table:table-row>'
          '<table:table-cell><text:p>名</text:p></table:table-cell>'
          '<table:table-cell office:value="95"><text:p>95</text:p></table:table-cell>'
          '<table:table-cell table:number-columns-repeated="500"/></table:table-row>'
          '<table:table-row table:number-rows-repeated="9"><table:table-cell/></table:table-row>'
          '</table:table><table:table table:name="空表"><table:table-row><table:table-cell/>'
          '</table:table-row></table:table></office:spreadsheet></office:body>')
        md=convert_bytes("a.ods",data)
        self.assertIn("## 成绩",md); self.assertIn("| 名 | 95 |",md); self.assertIn("空工作表",md)
    def test_odp_pages_and_notes(self):
        data=make_odf('<office:body><office:presentation>'
          '<draw:page draw:name="封面"><draw:frame><draw:text-box><text:p>题</text:p>'
          '<text:p>要点</text:p></draw:text-box></draw:frame>'
          '<presentation:notes><draw:frame><draw:text-box><text:p>备注文</text:p>'
          '</draw:text-box></draw:frame></presentation:notes></draw:page>'
          '</office:presentation></office:body>')
        md=convert_bytes("a.odp",data)
        self.assertIn("## 第 1 页：封面",md); self.assertIn("- 要点",md); self.assertIn("备注：备注文",md)
    def test_odf_invalid(self):
        buf=io.BytesIO()
        with zipfile.ZipFile(buf,"w") as z: z.writestr("x.txt","x")
        with self.assertRaises(ValueError): convert_bytes("a.odt",buf.getvalue())
    def test_eml_html_headers_attachment_inline(self):
        eml=(b"From: Alice <a@example.com>\r\nTo: Bob <b@example.com>\r\n"
             b"Subject: =?utf-8?b?5L2g5aW9?=\r\nDate: Wed, 23 Dec 2026 10:00:00 +0800\r\n"
             b"MIME-Version: 1.0\r\nContent-Type: multipart/mixed; boundary=\"BB\"\r\n\r\n"
             b"--BB\r\nContent-Type: text/html; charset=utf-8\r\n\r\n<h1>Hi</h1><p>body</p>\r\n"
             b"--BB\r\nContent-Type: text/csv; name=\"data.csv\"\r\n"
             b"Content-Disposition: attachment; filename=\"data.csv\"\r\n\r\nname,val\r\napple,3\r\n--BB--\r\n")
        md=convert_bytes("a.eml",eml)
        for x in ("# 你好","发件人","Alice","# Hi","## 附件","data.csv","| apple | 3 |"):
            self.assertIn(x,md)
    def test_eml_plain_and_invalid(self):
        md=convert_bytes("a.eml",b"From: a@x.com\r\nSubject: Hi\r\nContent-Type: text/plain; charset=utf-8\r\n\r\nplain body\r\n")
        self.assertIn("# Hi",md); self.assertIn("plain body",md)
        with self.assertRaises(ValueError): convert_bytes("a.eml",b"not an email at all")
    def test_rtf_format_unicode_gbk_skip(self):
        rtf=(r"{\rtf1\ansi\ansicpg936{\fonttbl{\f0 Arial;}}\pard Hello \b bold\b0 and "
             r"\i italic\i0 \par Second \u23567? \'d6\'d0 \strike old\strike0}")
        md=convert_bytes("a.rtf",rtf.encode("latin-1"))
        for x in ("**bold**","*italic*","小","中","~~old~~"): self.assertIn(x,md)
        self.assertNotIn("Arial",md)
        self.assertIn("第二段",convert_bytes("a.rtf",r"{\rtf1 第二段}".encode("utf-8")))
    def test_rtf_invalid(self):
        with self.assertRaises(ValueError): convert_bytes("a.rtf",b"plain text")
    def test_docx_footnote_textbox_strike(self):
        buf=io.BytesIO()
        ns=('xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
            'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"')
        with zipfile.ZipFile(buf,"w") as z:
            z.writestr("word/document.xml",f'<?xml version="1.0"?><w:document {ns}><w:body>'
              '<w:p><w:r><w:t>正文</w:t></w:r><w:r><w:footnoteReference w:id="2"/></w:r>'
              '<w:r><w:rPr><w:strike/></w:rPr><w:t>删</w:t></w:r>'
              '<w:r><mc:AlternateContent><mc:Choice><w:drawing><w:txbxContent>'
              '<w:p><w:r><w:t>框文</w:t></w:r></w:p></w:txbxContent></w:drawing></mc:Choice>'
              '<mc:Fallback><w:pict><w:txbxContent><w:p><w:r><w:t>框文</w:t></w:r></w:p>'
              '</w:txbxContent></w:pict></mc:Fallback></mc:AlternateContent></w:r></w:p>'
              '</w:body></w:document>')
            z.writestr("word/footnotes.xml",f'<?xml version="1.0"?><w:footnotes {ns}>'
              '<w:footnote w:type="separator" w:id="0"><w:p><w:r><w:t>勿出现</w:t></w:r></w:p></w:footnote>'
              '<w:footnote w:id="2"><w:p><w:r><w:t>脚注文</w:t></w:r></w:p></w:footnote></w:footnotes>')
        md=convert_bytes("a.docx",buf.getvalue())
        self.assertIn("正文[^1]",md); self.assertIn("[^1]: 脚注文",md)
        self.assertIn("~~删~~",md); self.assertEqual(md.count("框文"),1); self.assertNotIn("勿出现",md)
    def test_zip_with_new_formats(self):
        buf=io.BytesIO()
        with zipfile.ZipFile(buf,"w") as z:
            z.writestr("mail.eml",b"From: a@x.com\r\nSubject: S\r\n\r\nbody\r\n")
            z.writestr("doc.rtf",rb"{\rtf1 hello}")
        md=convert_bytes("pack.zip",buf.getvalue())
        self.assertIn("成功 2",md); self.assertIn("# S",md); self.assertIn("hello",md)

def make_xlsx_hidden_merge():
    buf=io.BytesIO(); ns='xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"'
    def cell(ref,text): return f'<c r="{ref}" t="inlineStr"><is><t>{text}</t></is></c>'
    with zipfile.ZipFile(buf,"w") as z:
        z.writestr("xl/workbook.xml",f'<?xml version="1.0"?><workbook {ns} '
          'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>'
          '<sheet name="报表" r:id="rId1"/><sheet name="秘密" state="hidden" r:id="rId2"/>'
          '<sheet name="深藏" state="veryHidden" r:id="rId3"/></sheets></workbook>')
        z.writestr("xl/_rels/workbook.xml.rels",'<?xml version="1.0"?><Relationships '
          'xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
          '<Relationship Id="rId1" Target="worksheets/sheet1.xml"/>'
          '<Relationship Id="rId2" Target="worksheets/sheet2.xml"/>'
          '<Relationship Id="rId3" Target="worksheets/sheet3.xml"/></Relationships>')
        z.writestr("xl/worksheets/sheet1.xml",f'<?xml version="1.0"?><worksheet {ns}><sheetData>'
          f'<row r="1">{cell("A1","季度报表")}</row>'
          f'<row r="2">{cell("A2","甲组")}<c r="B2"><v>10</v></c><c r="C2"><v>20</v></c></row>'
          '<row r="3"><c r="B3"><v>30</v></c><c r="C3"><v>40</v></c></row>'
          '</sheetData><mergeCells count="2"><mergeCell ref="A1:C1"/>'
          '<mergeCell ref="A2:A3"/></mergeCells></worksheet>')
        z.writestr("xl/worksheets/sheet2.xml",f'<?xml version="1.0"?><worksheet {ns}><sheetData>'
          f'<row r="1">{cell("A1","隐藏秘密值")}</row></sheetData></worksheet>')
        z.writestr("xl/worksheets/sheet3.xml",f'<?xml version="1.0"?><worksheet {ns}><sheetData>'
          f'<row r="1">{cell("A1","深藏秘密值")}</row></sheetData></worksheet>')
    return buf.getvalue()

class TestHiddenMergeHeaderFooter(unittest.TestCase):
    def test_xlsx_hidden_default_warns_and_merge_fills(self):
        md=convert_bytes("a.xlsx",make_xlsx_hidden_merge())
        self.assertIn("## 秘密（⚠ 隐藏工作表）",md); self.assertIn("警告",md)
        self.assertIn("深度隐藏工作表（veryHidden）",md)
        self.assertIn("隐藏秘密值",md); self.assertIn("深藏秘密值",md)  # 默认包含但明示
        self.assertIn("| 季度报表 | 季度报表 | 季度报表 |",md)  # 横向合并填充表头
        self.assertIn("| 甲组 | 30 | 40 |",md)  # 纵向合并填充
    def test_xlsx_skip_hidden(self):
        md=convert_bytes("a.xlsx",make_xlsx_hidden_merge(),skip_hidden=True)
        self.assertNotIn("隐藏秘密值",md); self.assertNotIn("深藏秘密值",md)
        self.assertIn("跳过隐藏工作表「秘密」",md); self.assertIn("跳过隐藏工作表「深藏」",md)
        self.assertIn("| 季度报表 | 季度报表 | 季度报表 |",md)
    def test_cli_skip_hidden_convert_and_batch(self):
        with tempfile.TemporaryDirectory() as td:
            src=Path(td)/"in"; src.mkdir(); (src/"a.xlsx").write_bytes(make_xlsx_hidden_merge())
            out=Path(td)/"a.md"
            self.assertEqual(cli(["convert",str(src/"a.xlsx"),"-o",str(out),"--skip-hidden"]),0)
            self.assertNotIn("隐藏秘密值",out.read_text(encoding="utf-8"))
            self.assertEqual(cli(["batch",str(src),"-o",str(Path(td)/"md"),"--skip-hidden"]),0)
            batched=(Path(td)/"md"/"a.md").read_text(encoding="utf-8")
            self.assertNotIn("深藏秘密值",batched); self.assertIn("已跳过",batched)
    def test_docx_header_footer_dedupe(self):
        buf=io.BytesIO()
        ns='xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
        def part(text): return (f'<?xml version="1.0"?><w:hdr {ns}><w:p><w:r>'
                                f'<w:t>{text}</w:t></w:r></w:p></w:hdr>')
        with zipfile.ZipFile(buf,"w") as z:
            z.writestr("word/document.xml",f'<?xml version="1.0"?><w:document {ns}><w:body>'
              '<w:p><w:r><w:t>正文段落</w:t></w:r></w:p></w:body></w:document>')
            z.writestr("word/header1.xml",part("公司页眉"))
            z.writestr("word/header2.xml",part("公司页眉"))  # 相同页眉去重
            z.writestr("word/header3.xml",part("首页页眉"))
            z.writestr("word/header4.xml",part(""))  # 空页眉不输出
            z.writestr("word/footer1.xml",part("页脚文字").replace("w:hdr","w:ftr"))
        md=convert_bytes("a.docx",buf.getvalue())
        self.assertIn("## 页眉",md); self.assertIn("## 页脚",md); self.assertIn("页脚文字",md)
        self.assertEqual(md.count("公司页眉"),1); self.assertIn("首页页眉",md)
        self.assertLess(md.index("正文段落"),md.index("## 页眉"))  # 末尾分节
        self.assertLess(md.index("## 页眉"),md.index("## 页脚"))

def make_xlsx_formulas():
    buf=io.BytesIO(); ns='xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"'
    def cell(ref,text): return f'<c r="{ref}" t="inlineStr"><is><t>{text}</t></is></c>'
    with zipfile.ZipFile(buf,"w") as z:
        z.writestr("xl/workbook.xml",f'<?xml version="1.0"?><workbook {ns} '
          'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>'
          '<sheet name="计算" r:id="rId1"/><sheet name="纯值" r:id="rId2"/></sheets></workbook>')
        z.writestr("xl/_rels/workbook.xml.rels",'<?xml version="1.0"?><Relationships '
          'xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
          '<Relationship Id="rId1" Target="worksheets/sheet1.xml"/>'
          '<Relationship Id="rId2" Target="worksheets/sheet2.xml"/></Relationships>')
        z.writestr("xl/worksheets/sheet1.xml",f'<?xml version="1.0"?><worksheet {ns}><sheetData>'
          f'<row r="1">{cell("A1","项目")}{cell("B1","值")}</row>'
          '<row r="2"><c r="A2"><v>10</v></c><c r="B2"><f>A2*2</f><v>20</v></c></row>'
          '<row r="3"><c r="A3"><f>A2+5</f></c>'
          '<c r="B3" t="e"><f>A2/0</f><v>#DIV/0!</v></c></row>'
          '<row r="4"><c r="A4" t="str"><f>"你好"&amp;"世界"</f><v>你好世界</v></c>'
          '<c r="B4" t="e"><f>VLOOKUP(1,A:B,2)</f><v>#N/A</v></c>'
          '<c r="C4" t="b"><f>A2&gt;5</f><v>1</v></c></row>'
          '<row r="5"><c r="A5"><f t="shared" ref="A5:A6" si="0">A2+1</f><v>11</v></c>'
          '<c r="B5"><f t="array" ref="B5">SUM(A2:A3)</f><v>25</v></c></row>'
          '<row r="6"><c r="A6"><f t="shared" si="0"/><v>12</v></c></row>'
          '</sheetData></worksheet>')
        z.writestr("xl/worksheets/sheet2.xml",f'<?xml version="1.0"?><worksheet {ns}><sheetData>'
          f'<row r="1">{cell("A1","无公式")}</row></sheetData></worksheet>')
    return buf.getvalue()

class TestXlsxFormulas(unittest.TestCase):
    def test_value_default_cached_uncached_error_str(self):
        md=convert_bytes("a.xlsx",make_xlsx_formulas())  # 默认 value 兼容现行为
        for s in ("| 10 | 20 |","=A2+5","#DIV/0!","你好世界","#N/A","TRUE","| 12 |"):
            self.assertIn(s,md)
        self.assertNotIn("20（=A2*2）",md)
    def test_formula_mode(self):
        md=convert_bytes("a.xlsx",make_xlsx_formulas(),formulas="formula")
        for s in ("=A2*2","=A2+5","=A2/0",'="你好"&"世界"',"=VLOOKUP(1,A:B,2)",
                  "=SUM(A2:A3)","=（共享公式，公式文本见主公式格）"):
            self.assertIn(s,md)
        self.assertNotIn("| 10 | 20 |",md); self.assertNotIn("#DIV/0! |",md)
    def test_both_mode(self):
        md=convert_bytes("a.xlsx",make_xlsx_formulas(),formulas="both")
        for s in ("20（=A2*2）","#DIV/0!（=A2/0）","你好世界（=","TRUE（=A2>5）",
                  "25（=SUM(A2:A3)）","12（共享公式，公式文本见主公式格）"):
            self.assertIn(s,md)
        self.assertIn("| =A2+5 |",md)  # 无缓存只公式，不附空缓存
    def test_formula_stats_warning_once_and_no_noise_without_formulas(self):
        md=convert_bytes("a.xlsx",make_xlsx_formulas(),formulas="both")
        self.assertEqual(md.count("公式格 9 个"),1)  # 纯值表不加噪音
        for s in ("有缓存 8 个","无缓存 1 个","缓存为错误值 2 个","#DIV/0! ×1","#N/A ×1",
                  "公式文本缺失 1 个","可能已过期","不重算公式"):
            self.assertIn(s,md)
        plain=convert_bytes("a.xlsx",make_xlsx())
        self.assertNotIn("公式格",plain)
    def test_invalid_formulas_rejected(self):
        for bad in ("calc","",None):
            with self.assertRaises(ValueError):
                convert_bytes("a.xlsx",make_xlsx_formulas(),formulas=bad)
        with self.assertRaises(ValueError):  # 非 xlsx 也不静默吞非法参数
            convert_bytes("a.txt",b"hi",formulas="calc")
    def test_cli_formulas_convert_and_batch(self):
        with tempfile.TemporaryDirectory() as td:
            src=Path(td)/"in"; src.mkdir(); (src/"a.xlsx").write_bytes(make_xlsx_formulas())
            out=Path(td)/"a.md"
            self.assertEqual(cli(["convert",str(src/"a.xlsx"),"-o",str(out),"--formulas","both"]),0)
            self.assertIn("20（=A2*2）",out.read_text(encoding="utf-8"))
            self.assertEqual(cli(["batch",str(src),"-o",str(Path(td)/"md"),"--formulas","formula"]),0)
            self.assertIn("=A2*2",(Path(td)/"md"/"a.md").read_text(encoding="utf-8"))
            with self.assertRaises(SystemExit):  # CLI choices 拒绝非法口径
                cli(["convert",str(src/"a.xlsx"),"--formulas","calc"])
    def test_formulas_passthrough_zip_and_eml(self):
        buf=io.BytesIO()
        with zipfile.ZipFile(buf,"w") as z: z.writestr("a.xlsx",make_xlsx_formulas())
        self.assertIn("20（=A2*2）",convert_bytes("pack.zip",buf.getvalue(),formulas="both"))
        import base64
        eml=("From: a@example.com\r\nSubject: 表\r\nMIME-Version: 1.0\r\n"
             'Content-Type: multipart/mixed; boundary="B"\r\n\r\n--B\r\n'
             "Content-Type: text/plain; charset=utf-8\r\n\r\n见附件\r\n--B\r\n"
             'Content-Type: application/octet-stream; name="a.xlsx"\r\n'
             "Content-Transfer-Encoding: base64\r\n"
             'Content-Disposition: attachment; filename="a.xlsx"\r\n\r\n'
             +base64.b64encode(make_xlsx_formulas()).decode()+"\r\n--B--\r\n")
        self.assertIn("=A2*2",convert_bytes("m.eml",eml.encode(),formulas="formula"))

W_NS=('xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
      'xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"')

def make_docx_comments(body=None, comments="default", extended="default"):
    if body is None:
        body=('<w:p><w:r><w:t>前文</w:t></w:r><w:commentRangeStart w:id="0"/>'
              '<w:r><w:t>被批注的句子</w:t></w:r><w:commentRangeEnd w:id="0"/>'
              '<w:r><w:commentReference w:id="0"/></w:r><w:r><w:t>后文</w:t></w:r></w:p>')
    if comments=="default":
        comments=(f'<?xml version="1.0"?><w:comments {W_NS}>'
          '<w:comment w:id="0" w:author="Alice" w:date="2026-12-29T01:00:00Z">'
          '<w:p w14:paraId="AAAA0001"><w:r><w:t>这里需要改</w:t></w:r></w:p>'
          '<w:p><w:r><w:t>第二段说明</w:t></w:r></w:p></w:comment>'
          '<w:comment w:id="1" w:author="Bob" w:date="2026-12-29T02:00:00Z">'
          '<w:p w14:paraId="AAAA0002"><w:r><w:t>同意，已修改</w:t></w:r></w:p></w:comment>'
          '<w:comment w:id="2" w:author="Carol" w:date="2026-12-29T03:00:00Z">'
          '<w:p w14:paraId="AAAA0003"><w:r><w:t>孤儿批注内容</w:t></w:r></w:p></w:comment>'
          '</w:comments>')
    if extended=="default":
        extended=('<?xml version="1.0"?>'
          '<w15:commentsEx xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml" '
          f'{W_NS}><w15:commentEx w15:paraId="AAAA0001" w15:done="1"/>'
          '<w15:commentEx w15:paraId="AAAA0002" w15:paraIdParent="AAAA0001"/>'
          '<w15:commentEx w15:paraId="AAAA0003" w15:done="0"/></w15:commentsEx>')
    buf=io.BytesIO()
    with zipfile.ZipFile(buf,"w") as z:
        z.writestr("word/document.xml",f'<?xml version="1.0"?><w:document {W_NS}>'
                   f'<w:body>{body}</w:body></w:document>')
        if comments is not None: z.writestr("word/comments.xml",comments)
        if extended is not None: z.writestr("word/commentsExtended.xml",extended)
    return buf.getvalue()

class TestDocxComments(unittest.TestCase):
    def test_anchor_author_date_reply_resolved_orphan(self):
        md=convert_bytes("a.docx",make_docx_comments())
        self.assertIn("前文被批注的句子[批注1]后文",md)  # 标记紧跟锚定文本，只标一次
        self.assertEqual(md.count("[批注1]"),2)  # 正文标记 + 批注节标题
        self.assertIn("## 批注",md)
        for s in ("作者：Alice","日期：2026-12-29T01:00:00Z","状态：已解决",
                  "锚定文本：「被批注的句子」","批注：这里需要改","第二段说明",
                  "作者：Bob","同意，已修改","锚点：同上级批注",
                  "作者：Carol","孤儿批注内容","状态：未解决"):
            self.assertIn(s,md)
        self.assertLess(md.index("Alice"),md.index("Bob"))  # 回复紧跟上级
        self.assertLess(md.index("Bob"),md.index("Carol"))
        self.assertIn("  - **回复** 作者：Bob",md)  # 回复层级缩进
        self.assertEqual(md.count("无锚点"),1)  # 只有孤儿 Carol 明示无锚点，回复不算孤儿
        self.assertIn("[批注2]",md)  # 孤儿排在有锚点者之后编号
        self.assertLess(md.index("后文"),md.index("## 批注"))  # 批注节在文末
    def test_omit_and_invalid(self):
        md=convert_bytes("a.docx",make_docx_comments(),comments="omit")
        self.assertIn("被批注的句子",md)
        for s in ("[批注","## 批注","Alice","这里需要改","孤儿批注内容"):
            self.assertNotIn(s,md)
        for bad in ("drop","",None):
            with self.assertRaises(ValueError):
                convert_bytes("a.docx",make_docx_comments(),comments=bad)
        with self.assertRaises(ValueError):  # 非 docx 也不静默吞非法参数
            convert_bytes("a.txt",b"hi",comments="drop")
    def test_no_comments_no_noise(self):
        md=convert_bytes("a.docx",make_docx())
        self.assertNotIn("批注",md)
        md2=convert_bytes("a.docx",make_docx_comments(
            body='<w:p><w:r><w:t>纯正文</w:t></w:r></w:p>',comments=None,extended=None))
        self.assertIn("纯正文",md2); self.assertNotIn("批注",md2)
    def test_broken_comments_xml_warns_and_body_survives(self):
        md=convert_bytes("a.docx",make_docx_comments(comments="<w:comments><broken",extended=None))
        self.assertIn("被批注的句子[批注1]后文",md)  # 正文照常转换、锚点仍标记
        self.assertIn("批注解析失败",md); self.assertIn("comments.xml",md)
        self.assertIn("## 批注",md); self.assertIn("正文缺失",md)
        self.assertIn("锚定文本：「被批注的句子」",md)
    def test_broken_extended_warns_but_comments_kept(self):
        md=convert_bytes("a.docx",make_docx_comments(extended="<w15:commentsEx><broken"))
        self.assertIn("commentsExtended.xml 解析失败",md)
        self.assertIn("这里需要改",md); self.assertIn("同意，已修改",md)
        self.assertNotIn("状态：已解决",md); self.assertNotIn("状态：未解决",md)  # 状态提取失败不推断
    def test_point_anchor_and_unknown_id(self):
        body=('<w:p><w:r><w:t>正文</w:t></w:r>'
              '<w:r><w:commentReference w:id="0"/></w:r>'
              '<w:r><w:commentReference w:id="99"/></w:r></w:p>')
        md=convert_bytes("a.docx",make_docx_comments(body=body,extended=None))
        self.assertIn("正文[批注1][批注2]",md)
        self.assertIn("点锚点，无锚定文本",md)
        self.assertIn("正文缺失",md)  # id=99 在 comments.xml 中不存在，明示不丢
        self.assertIn("孤儿批注内容",md)  # Bob/Carol 无锚点也列出
    def test_tracked_changes_counted_not_silent(self):
        body=('<w:p><w:r><w:t>保留</w:t></w:r>'
              '<w:ins w:id="10" w:author="Alice" w:date="2026-12-29T01:00:00Z">'
              '<w:r><w:t>插入的文字</w:t></w:r></w:ins>'
              '<w:del w:id="11" w:author="Bob" w:date="2026-12-29T02:00:00Z">'
              '<w:r><w:delText>删除的文字</w:delText></w:r></w:del>'
              '<w:r><w:t>结尾</w:t></w:r></w:p>')
        md=convert_bytes("a.docx",make_docx_comments(body=body,comments=None,extended=None))
        self.assertIn("保留插入的文字结尾",md)  # 接受修订：插入纳入
        self.assertNotIn("删除的文字",md)  # 删除省略
        for s in ("修订痕迹","插入 1 处","删除 1 处","接受全部修订","未保留删除文本"):
            self.assertIn(s,md)
        plain=convert_bytes("a.docx",make_docx())
        self.assertNotIn("修订痕迹",plain)  # 无修订不加噪音
    def test_cli_comments_convert_batch_and_illegal(self):
        with tempfile.TemporaryDirectory() as td:
            src=Path(td)/"in"; src.mkdir(); (src/"a.docx").write_bytes(make_docx_comments())
            out=Path(td)/"a.md"
            self.assertEqual(cli(["convert",str(src/"a.docx"),"-o",str(out)]),0)
            self.assertIn("## 批注",out.read_text(encoding="utf-8"))  # 默认 include
            out2=Path(td)/"b.md"
            self.assertEqual(cli(["convert",str(src/"a.docx"),"-o",str(out2),
                                  "--comments","omit"]),0)
            self.assertNotIn("[批注",out2.read_text(encoding="utf-8"))
            self.assertNotIn("## 批注",out2.read_text(encoding="utf-8"))
            self.assertEqual(cli(["batch",str(src),"-o",str(Path(td)/"md"),
                                  "--comments","omit"]),0)
            self.assertNotIn("## 批注",(Path(td)/"md"/"a.md").read_text(encoding="utf-8"))
            with self.assertRaises(SystemExit):  # CLI choices 拒绝非法值
                cli(["convert",str(src/"a.docx"),"--comments","drop"])
    def test_comments_passthrough_zip_and_eml(self):
        buf=io.BytesIO()
        with zipfile.ZipFile(buf,"w") as z: z.writestr("a.docx",make_docx_comments())
        self.assertIn("## 批注",convert_bytes("pack.zip",buf.getvalue()))
        self.assertNotIn("## 批注",convert_bytes("pack.zip",buf.getvalue(),comments="omit"))
        import base64
        eml=("From: a@example.com\r\nSubject: 文档\r\nMIME-Version: 1.0\r\n"
             'Content-Type: multipart/mixed; boundary="B"\r\n\r\n--B\r\n'
             "Content-Type: text/plain; charset=utf-8\r\n\r\n见附件\r\n--B\r\n"
             'Content-Type: application/octet-stream; name="a.docx"\r\n'
             "Content-Transfer-Encoding: base64\r\n"
             'Content-Disposition: attachment; filename="a.docx"\r\n\r\n'
             +base64.b64encode(make_docx_comments()).decode()+"\r\n--B--\r\n")
        self.assertIn("这里需要改",convert_bytes("m.eml",eml.encode()))
        self.assertNotIn("这里需要改",convert_bytes("m.eml",eml.encode(),comments="omit"))


def make_docx_track(body, parts=None):
    buf=io.BytesIO()
    with zipfile.ZipFile(buf,"w") as z:
        z.writestr("word/document.xml",f'<?xml version="1.0"?><w:document {W_NS}>'
                   f'<w:body>{body}</w:body></w:document>')
        for name,xml in (parts or {}).items(): z.writestr(name,xml)
    return buf.getvalue()

TRACK_BODY=('<w:p><w:r><w:t>保留</w:t></w:r>'
  '<w:ins w:id="1" w:author="Alice" w:date="2026-12-29T01:00:00Z"><w:r><w:t>插入片段</w:t></w:r></w:ins>'
  '<w:del w:id="2" w:author="Bob" w:date="2026-12-29T02:00:00Z"><w:r><w:delText>删除片段</w:delText></w:r></w:del>'
  '<w:r><w:t>结尾</w:t></w:r></w:p>')

class TestDocxTrackChanges(unittest.TestCase):
    def test_accept_default_unchanged_and_reject_restores(self):
        data=make_docx_track(TRACK_BODY)
        md=convert_bytes("a.docx",data)
        self.assertEqual(md,convert_bytes("a.docx",data,track_changes="accept"))
        self.assertIn("保留插入片段结尾",md)
        self.assertNotIn("删除片段",md); self.assertNotIn("Alice",md)  # accept 不保留作者/删除片段本
        for s in ("插入 1 处","删除 1 处","接受全部修订","未保留删除文本"): self.assertIn(s,md)
        rej=convert_bytes("a.docx",data,track_changes="reject")
        self.assertIn("保留删除片段结尾",rej)  # delText 恢复
        self.assertNotIn("插入片段",rej); self.assertNotIn("Bob",rej)
        self.assertIn("拒绝全部修订",rej)
    def test_all_keeps_both_with_author_date_and_unknown(self):
        body=('<w:p><w:ins w:id="1" w:author="Alice" w:date="2026-12-29T01:00:00Z">'
              '<w:r><w:t>新文</w:t></w:r></w:ins>'
              '<w:del w:id="2"><w:r><w:delText>旧文</w:delText></w:r></w:del></w:p>')
        md=convert_bytes("a.docx",make_docx_track(body),track_changes="all")
        self.assertIn("【插入：Alice@2026-12-29T01:00:00Z】新文【/插入】",md)
        self.assertIn("【删除：作者未知@日期未知】旧文【/删除】",md)  # 缺失明示未知，不编造
        self.assertIn("保留全部修订",md)
    def test_move_from_to_three_modes_deltext_and_t(self):
        body=('<w:p><w:r><w:t>甲</w:t></w:r>'
              '<w:moveFrom w:id="3" w:author="Carol" w:date="2026-12-29T03:00:00Z">'
              '<w:r><w:t>移出甲</w:t></w:r><w:r><w:delText>移出乙</w:delText></w:r></w:moveFrom>'
              '<w:moveTo w:id="4" w:author="Dan"><w:r><w:t>移入片段</w:t></w:r></w:moveTo>'
              '<w:r><w:t>乙</w:t></w:r></w:p>')
        data=make_docx_track(body)
        acc=convert_bytes("a.docx",data)
        self.assertIn("甲移入片段乙",acc); self.assertNotIn("移出甲",acc)
        self.assertIn("插入 1 处（含移入 1 处）",acc); self.assertIn("删除 1 处（含移出 1 处）",acc)
        rej=convert_bytes("a.docx",data,track_changes="reject")
        self.assertIn("甲移出甲移出乙乙",rej)  # moveFrom 内 t 与 delText 都读
        self.assertNotIn("移入片段",rej)
        allm=convert_bytes("a.docx",data,track_changes="all")
        self.assertIn("【移出：Carol@2026-12-29T03:00:00Z】移出甲移出乙【/移出】",allm)
        self.assertIn("【移入：Dan@日期未知】移入片段【/移入】",allm)
    def test_nested_revisions_outer_semantics(self):
        # ins 内嵌 del：accept 去删除部分、reject 整段插入去掉、all 双标记
        body=('<w:p><w:r><w:t>甲</w:t></w:r>'
              '<w:ins w:id="1" w:author="A"><w:r><w:t>插入</w:t></w:r>'
              '<w:del w:id="2" w:author="B"><w:r><w:delText>后删</w:delText></w:r></w:del></w:ins>'
              '<w:r><w:t>乙</w:t></w:r></w:p>')
        data=make_docx_track(body)
        self.assertIn("甲插入乙",convert_bytes("a.docx",data))
        self.assertIn("甲乙",convert_bytes("a.docx",data,track_changes="reject"))
        allm=convert_bytes("a.docx",data,track_changes="all")
        self.assertIn("【插入：A@日期未知】插入【删除：B@日期未知】后删【/删除】【/插入】",allm)
        # del 内嵌 ins：accept 整段去掉、reject 恢复删除但去掉内嵌插入、all 双标记
        body2=('<w:p><w:r><w:t>甲</w:t></w:r>'
               '<w:del w:id="1" w:author="A"><w:r><w:delText>删除</w:delText></w:r>'
               '<w:ins w:id="2" w:author="B"><w:r><w:t>后插</w:t></w:r></w:ins></w:del>'
               '<w:r><w:t>乙</w:t></w:r></w:p>')
        data2=make_docx_track(body2)
        self.assertIn("甲乙",convert_bytes("a.docx",data2))
        rej=convert_bytes("a.docx",data2,track_changes="reject")
        self.assertIn("甲删除乙",rej); self.assertNotIn("后插",rej)
        self.assertIn("【删除：A@日期未知】删除【插入：B@日期未知】后插【/插入】【/删除】",
                      convert_bytes("a.docx",data2,track_changes="all"))
    def test_range_markers_three_modes_and_unmatched(self):
        body=('<w:p><w:r><w:t>甲</w:t></w:r>'
              '<w:moveFromRangeStart w:id="5" w:name="mv1" w:author="Eve" w:date="2026-12-29T04:00:00Z"/>'
              '<w:r><w:t>移出段</w:t></w:r><w:moveFromRangeEnd w:id="5"/>'
              '<w:moveToRangeStart w:id="6" w:name="mv1" w:author="Eve"/>'
              '<w:r><w:t>移入段</w:t></w:r><w:moveToRangeEnd w:id="6"/>'
              '<w:r><w:t>乙</w:t></w:r></w:p>')
        data=make_docx_track(body)
        acc=convert_bytes("a.docx",data)
        self.assertIn("甲移入段乙",acc); self.assertNotIn("移出段",acc)
        self.assertIn("范围标记修订 2 处",acc)
        rej=convert_bytes("a.docx",data,track_changes="reject")
        self.assertIn("甲移出段乙",rej); self.assertNotIn("移入段",rej)
        allm=convert_bytes("a.docx",data,track_changes="all")
        self.assertIn("【移出：Eve@2026-12-29T04:00:00Z name=mv1】移出段【/移出】",allm)
        self.assertIn("【移入：Eve@日期未知 name=mv1】移入段【/移入】",allm)
        # 未配对结束标记计数警告，不静默
        bad=make_docx_track('<w:p><w:r><w:t>甲</w:t></w:r><w:moveFromRangeEnd w:id="9"/></w:p>')
        self.assertIn("无对应开始的范围结束标记 1 处",convert_bytes("a.docx",bad))
    def test_paragraph_mark_row_cell_and_format_change(self):
        # 段落标记被删：accept 与下一段合并，reject 分段，all 分段+标记
        body=('<w:p><w:pPr><w:rPr><w:del w:id="1" w:author="A"/></w:rPr></w:pPr>'
              '<w:r><w:t>第一段</w:t></w:r></w:p><w:p><w:r><w:t>第二段</w:t></w:r></w:p>')
        data=make_docx_track(body)
        self.assertIn("第一段第二段",convert_bytes("a.docx",data))
        self.assertIn("第一段\n\n第二段",convert_bytes("a.docx",data,track_changes="reject"))
        allm=convert_bytes("a.docx",data,track_changes="all")
        self.assertIn("第一段【段落标记删除：A@日期未知】",allm)
        self.assertIn("段落标记修订 插入 0 处/删除 1 处",allm)
        # 段落标记被插入：reject 合并，accept 分段
        body2=('<w:p><w:pPr><w:rPr><w:ins w:id="1" w:author="A"/></w:rPr></w:pPr>'
               '<w:r><w:t>第一段</w:t></w:r></w:p><w:p><w:r><w:t>第二段</w:t></w:r></w:p>')
        data2=make_docx_track(body2)
        self.assertIn("第一段\n\n第二段",convert_bytes("a.docx",data2))
        self.assertIn("第一段第二段",convert_bytes("a.docx",data2,track_changes="reject"))
        # 行/单元格修订 + 格式变更计数
        tbl=('<w:tbl><w:tr><w:tc><w:p><w:r><w:t>表头</w:t></w:r></w:p></w:tc></w:tr>'
             '<w:tr><w:trPr><w:ins w:id="2" w:author="A"/></w:trPr>'
             '<w:tc><w:p><w:r><w:t>插入行</w:t></w:r></w:p></w:tc></w:tr>'
             '<w:tr><w:trPr><w:del w:id="3" w:author="B"/></w:trPr>'
             '<w:tc><w:p><w:r><w:t>删除行</w:t></w:r></w:p></w:tc></w:tr>'
             '<w:tr><w:tc><w:tcPr><w:cellDel w:id="4" w:author="C"/></w:tcPr>'
             '<w:p><w:r><w:t>删除格</w:t></w:r></w:p></w:tc>'
             '<w:tc><w:p><w:r><w:rPr><w:rPrChange w:id="5" w:author="D"><w:rPr/></w:rPrChange></w:rPr>'
             '<w:t>保留格</w:t></w:r></w:p></w:tc></w:tr></w:tbl>')
        tdata=make_docx_track(tbl)
        acc=convert_bytes("a.docx",tdata)
        self.assertIn("插入行",acc); self.assertNotIn("删除行",acc); self.assertNotIn("删除格",acc)
        self.assertIn("保留格",acc)
        rej=convert_bytes("a.docx",tdata,track_changes="reject")
        self.assertNotIn("插入行",rej); self.assertIn("删除行",rej); self.assertIn("删除格",rej)
        allm=convert_bytes("a.docx",tdata,track_changes="all")
        self.assertIn("【行插入：A@日期未知】插入行",allm)
        self.assertIn("【行删除：B@日期未知】删除行",allm)
        self.assertIn("【单元格删除：C@日期未知】删除格",allm)
        for s in ("表格行修订 插入 1 行/删除 1 行","单元格修订 插入 0 格/删除 1 格",
                  "格式变更 1 处","不还原旧格式"):
            self.assertIn(s,allm)
    def test_header_footer_footnote_same_mode(self):
        body=('<w:p><w:r><w:t>正文</w:t></w:r>'
              '<w:r><w:footnoteReference w:id="1"/></w:r></w:p>')
        parts={"word/header1.xml":(f'<?xml version="1.0"?><w:hdr {W_NS}><w:p>'
                 '<w:ins w:id="1" w:author="A"><w:r><w:t>页眉插入</w:t></w:r></w:ins>'
                 '<w:del w:id="2" w:author="B"><w:r><w:delText>页眉删除</w:delText></w:r></w:del>'
                 '</w:p></w:hdr>'),
               "word/footnotes.xml":(f'<?xml version="1.0"?><w:footnotes {W_NS}>'
                 '<w:footnote w:id="1"><w:p><w:r><w:t>注</w:t></w:r>'
                 '<w:ins w:id="3" w:author="C"><w:r><w:t>脚注插入</w:t></w:r></w:ins>'
                 '<w:del w:id="4" w:author="D"><w:r><w:delText>脚注删除</w:delText></w:r></w:del>'
                 '</w:p></w:footnote></w:footnotes>')}
        data=make_docx_track(body,parts)
        acc=convert_bytes("a.docx",data)
        self.assertIn("页眉插入",acc); self.assertNotIn("页眉删除",acc)
        self.assertIn("脚注插入",acc); self.assertNotIn("脚注删除",acc)
        self.assertIn("插入 2 处",acc); self.assertIn("删除 2 处",acc)  # 页眉+脚注计入警告
        rej=convert_bytes("a.docx",data,track_changes="reject")
        self.assertIn("页眉删除",rej); self.assertNotIn("页眉插入",rej)
        self.assertIn("脚注删除",rej); self.assertNotIn("脚注插入",rej)
        allm=convert_bytes("a.docx",data,track_changes="all")
        self.assertIn("【插入：A@日期未知】页眉插入【/插入】",allm)
        self.assertIn("【删除：D@日期未知】脚注删除【/删除】",allm)
    def test_comments_orthogonal_and_marker_escaping(self):
        # 批注与修订正交：reject 下批注默认仍保留；omit+all 无批注节
        md=convert_bytes("a.docx",make_docx_comments(),track_changes="reject")
        self.assertIn("## 批注",md); self.assertIn("这里需要改",md)
        md2=convert_bytes("a.docx",make_docx_comments(),comments="omit",track_changes="all")
        self.assertNotIn("## 批注",md2)
        # all 标记转义：内文冒充标记边界、作者含 ]/@/【 不破坏结构；表格竖线转义
        body=('<w:p><w:ins w:id="1" w:author="Eve]@x【y"><w:r><w:t>文【/插入】*_[a]|b</w:t></w:r></w:ins></w:p>'
              '<w:tbl><w:tr><w:tc><w:p><w:del w:id="2" w:author="F">'
              '<w:r><w:delText>格|文</w:delText></w:r></w:del></w:p></w:tc></w:tr></w:tbl>')
        allm=convert_bytes("a.docx",make_docx_track(body),track_changes="all")
        self.assertIn("【插入：Eve]＠x〔y@日期未知】文【 /插入】*_[a]|b【/插入】",allm)
        self.assertIn("格\\|文",allm)
    def test_invalid_and_cli_and_passthrough(self):
        data=make_docx_track(TRACK_BODY)
        for bad in ("keep","",None):
            with self.assertRaises(ValueError):
                convert_bytes("a.docx",data,track_changes=bad)
        with self.assertRaises(ValueError):  # 非 docx 也不静默吞非法参数
            convert_bytes("a.txt",b"hi",track_changes="keep")
        with tempfile.TemporaryDirectory() as td:
            src=Path(td)/"in"; src.mkdir(); (src/"a.docx").write_bytes(data)
            with self.assertRaises(ValueError):
                batch_convert(src,Path(td)/"o",track_changes="keep")
            out=Path(td)/"r.md"
            self.assertEqual(cli(["convert",str(src/"a.docx"),"-o",str(out),
                                  "--track-changes","reject"]),0)
            self.assertIn("保留删除片段结尾",out.read_text(encoding="utf-8"))
            self.assertEqual(cli(["batch",str(src),"-o",str(Path(td)/"md"),
                                  "--track-changes","all"]),0)
            self.assertIn("【插入：Alice@",(Path(td)/"md"/"a.md").read_text(encoding="utf-8"))
            with self.assertRaises(SystemExit):  # CLI choices 拒绝非法值
                cli(["convert",str(src/"a.docx"),"--track-changes","keep"])
        buf=io.BytesIO()
        with zipfile.ZipFile(buf,"w") as z: z.writestr("a.docx",data)
        self.assertIn("保留删除片段结尾",
                      convert_bytes("pack.zip",buf.getvalue(),track_changes="reject"))
        self.assertIn("【删除：Bob@",
                      convert_bytes("pack.zip",buf.getvalue(),track_changes="all"))

if __name__=="__main__": unittest.main()
