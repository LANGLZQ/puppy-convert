"""小狗文档转换核心：纯标准库，文档 -> Markdown。自写实现，不依赖第三方。"""
import csv, io, json, posixpath, re, zipfile, zlib
from urllib.parse import unquote
from html.parser import HTMLParser
from pathlib import Path, PurePosixPath
from xml.etree import ElementTree as ET

VERSION = "1.1.1"
MAX_INPUT_BYTES = 100 * 1024 * 1024
MAX_ZIP_ENTRIES = 2000
MAX_ZIP_UNCOMPRESSED = 200 * 1024 * 1024
MAX_ZIP_FILES_CONVERTED = 500
SUPPORTED = {".txt",".md",".markdown",".html",".htm",".csv",".tsv",".json",".xml",".docx",".xlsx",".pptx",".pdf",".epub",".zip"}
FORMATS = [
 (".txt/.md","纯文本/Markdown 直通整理"),(".html/.htm","标题/链接/图片/表格/代码/列表"),
 (".csv/.tsv","Markdown 表格"),(".json","标题层级+表格/列表"),(".xml","标题层级+属性"),
 (".docx","段落/标题样式/加粗斜体/表格/图片引用/超链接"),
 (".xlsx","多工作表->Markdown 表（共享字符串）"),(".pptx","每页标题+正文+表格+备注"),
 (".pdf","粗提取文本流（扫描件不支持）"),
 (".epub","按 OPF spine 顺序转章节（书名/作者）"),
 (".zip","遍历包内支持文档合并（不递归嵌套 zip，带资源上限）"),
]

def decode(data: bytes) -> str:
    for enc in ("utf-8-sig","utf-8","gb18030"):
        try: return data.decode(enc)
        except UnicodeDecodeError: pass
    return data.decode("utf-8","replace")

def clean_md(s: str) -> str:
    s = s.replace("\r\n","\n").replace("\r","\n")
    s = "\n".join(line.rstrip() for line in s.split("\n"))
    s = re.sub(r"\n{3,}","\n\n",s)
    return s.strip() + ("\n" if s.strip() else "")

def escape_cell(v) -> str:
    return str(v if v is not None else "").replace("\\","\\\\").replace("|","\\|").replace("\r\n","<br>").replace("\n","<br>").strip()

def md_table(rows):
    rows = [[escape_cell(c) for c in r] for r in rows if any(str(c).strip() for c in r)]
    if not rows: return ""
    width = max(len(r) for r in rows)
    rows = [r + [""]*(width-len(r)) for r in rows]
    out = ["| " + " | ".join(rows[0]) + " |", "| " + " | ".join(["---"]*width) + " |"]
    out += ["| " + " | ".join(r) + " |" for r in rows[1:]]
    return "\n".join(out)

# ---------- txt / csv / json / xml ----------
def convert_text(data): return clean_md(decode(data))

def convert_csv(data, ext=".csv"):
    text = decode(data)
    delim = "\t" if ext == ".tsv" else ","
    if ext == ".csv":
        try: delim = csv.Sniffer().sniff(text[:4096], delimiters=",;\t|").delimiter
        except Exception: pass
    rows = list(csv.reader(io.StringIO(text), delimiter=delim))
    return clean_md(md_table(rows)) if rows else ""

def _json_md(v, level=2):
    lines=[]
    if isinstance(v, dict):
        if not v: return "（空对象）"
        for k,val in v.items():
            if isinstance(val,(dict,list)) and val:
                lines += ["#"*min(level,6)+" "+str(k), "", _json_md(val, level+1), ""]
            else:
                lines.append(f"- **{k}**：{_scalar(val)}")
        return "\n".join(lines)
    if isinstance(v, list):
        if not v: return "（空列表）"
        if all(isinstance(x,dict) for x in v):
            keys=[]
            for x in v:
                for k in x:
                    if k not in keys: keys.append(k)
            if keys and all(not isinstance(x.get(k),(dict,list)) for x in v for k in keys):
                return md_table([keys]+[[_scalar(x.get(k,"")) for k in keys] for x in v])
        out=[]
        for i,x in enumerate(v,1):
            if isinstance(x,(dict,list)):
                out += [f"### 第 {i} 项" if level<=3 else f"**第 {i} 项**","",_json_md(x,level+1),""]
            else: out.append(f"- {_scalar(x)}")
        return "\n".join(out)
    return _scalar(v)

def _scalar(v):
    if v is None: return "null"
    if isinstance(v,bool): return "true" if v else "false"
    if isinstance(v,(dict,list)): return "`"+json.dumps(v,ensure_ascii=False)+"`"
    return str(v)

def convert_json(data):
    obj=json.loads(decode(data))
    if isinstance(obj,(dict,list)): return clean_md(_json_md(obj))
    return clean_md(f"```json\n{json.dumps(obj,ensure_ascii=False,indent=2)}\n```")

def _local(tag): return tag.rsplit("}",1)[-1]
def _xml_md(el, level=2):
    lines=[]
    title=_local(el.tag)
    attrs=", ".join(f"{_local(k)}={v}" for k,v in el.attrib.items())
    lines.append("#"*min(level,6)+" "+title+(f"（{attrs}）" if attrs else ""))
    text=(el.text or "").strip()
    if text: lines += ["",text]
    for child in el:
        lines += ["",_xml_md(child,level+1)]
        tail=(child.tail or "").strip()
        if tail: lines += ["",tail]
    return "\n".join(lines)

def convert_xml(data):
    root=ET.fromstring(data)
    return clean_md(_xml_md(root))

# ---------- HTML ----------
class _HTML(HTMLParser):
    def __init__(self):
        super().__init__(convert_charrefs=True)
        self.out=[]; self.skip=0; self.list_stack=[]; self.link=None; self.link_text=[]
        self.in_pre=False; self.pre=[]; self.table=None; self.row=None; self.cell=None
        self.bold=0; self.italic=0; self.code=0; self.quote=0
    def _add(self,s):
        if self.cell is not None: self.cell.append(s)
        elif self.link is not None: self.link_text.append(s)
        elif self.in_pre: self.pre.append(s)
        else: self.out.append(s)
    def handle_starttag(self,tag,attrs):
        a=dict(attrs)
        if tag in ("script","style","head"): self.skip+=1; return
        if self.skip: return
        if tag in ("h1","h2","h3","h4","h5","h6"): self._add("\n\n"+"#"*int(tag[1])+" ")
        elif tag=="p": self._add("\n\n")
        elif tag=="br": self._add("\n")
        elif tag=="hr": self._add("\n\n---\n\n")
        elif tag in ("strong","b"): self.bold+=1; self._add("**")
        elif tag in ("em","i"): self.italic+=1; self._add("*")
        elif tag=="code" and not self.in_pre: self.code+=1; self._add("`")
        elif tag in ("del","s","strike"): self._add("~~")
        elif tag=="input" and a.get("type","").lower()=="checkbox":
            self._add("[x] " if "checked" in a else "[ ] ")
        elif tag=="pre": self.in_pre=True; self.pre=[]
        elif tag=="blockquote": self.quote+=1; self._add("\n\n> ")
        elif tag in ("ul","ol"): self.list_stack.append([tag,0]); self._add("\n")
        elif tag=="li":
            indent="  "*max(0,len(self.list_stack)-1)
            if self.list_stack and self.list_stack[-1][0]=="ol":
                self.list_stack[-1][1]+=1; marker=f"{self.list_stack[-1][1]}. "
            else: marker="- "
            self._add(f"\n{indent}{marker}")
        elif tag=="a": self.link=a.get("href",""); self.link_text=[]
        elif tag=="img":
            alt=a.get("alt","图片"); src=a.get("src","")
            if src: self._add(f"![{alt}]({src})")
        elif tag=="table": self.table=[]
        elif tag=="tr" and self.table is not None: self.row=[]
        elif tag in ("th","td") and self.row is not None: self.cell=[]
    def handle_endtag(self,tag):
        if tag in ("script","style","head"):
            if self.skip: self.skip-=1
            return
        if self.skip: return
        if tag in ("h1","h2","h3","h4","h5","h6","p"): self._add("\n\n")
        elif tag in ("strong","b"): self._add("**")
        elif tag in ("em","i"): self._add("*")
        elif tag=="code" and not self.in_pre: self._add("`")
        elif tag in ("del","s","strike"): self._add("~~")
        elif tag=="pre":
            self.in_pre=False
            self.out.append("\n\n```\n"+"".join(self.pre).strip("\n")+"\n```\n\n")
        elif tag=="blockquote": self.quote=max(0,self.quote-1); self._add("\n\n")
        elif tag in ("ul","ol"):
            if self.list_stack: self.list_stack.pop()
            self._add("\n")
        elif tag=="a":
            text="".join(self.link_text).strip() or self.link
            href=self.link; self.link=None; self.link_text=[]
            self._add(f"[{text}]({href})" if href else text)
        elif tag in ("th","td") and self.cell is not None:
            self.row.append("".join(self.cell).strip()); self.cell=None
        elif tag=="tr" and self.table is not None and self.row is not None:
            if self.row: self.table.append(self.row)
            self.row=None
        elif tag=="table" and self.table is not None:
            self.out.append("\n\n"+md_table(self.table)+"\n\n"); self.table=None
    def handle_data(self,data):
        if self.skip: return
        if self.in_pre or self.cell is not None or self.link is not None: self._add(data)
        else: self._add(re.sub(r"[ \t]+"," ",data))

def convert_html(data):
    p=_HTML(); p.feed(decode(data)); p.close()
    return clean_md("".join(p.out))

# ---------- OOXML helpers ----------
def is_safe_zip_name(name):
    return bool(name) and not name.startswith(("/","\\")) and ".." not in Path(name).parts and ":" not in name.split("/")[0]

def _zip(data):
    z=zipfile.ZipFile(io.BytesIO(data))
    infos=z.infolist()
    if len(infos)>MAX_ZIP_ENTRIES:
        raise ValueError(f"zip 条目过多（{len(infos)} > {MAX_ZIP_ENTRIES}），已拒绝（防解压炸弹）")
    total=sum(i.file_size for i in infos)
    if total>MAX_ZIP_UNCOMPRESSED:
        raise ValueError(f"zip 解压后过大（{total} > {MAX_ZIP_UNCOMPRESSED} 字节），已拒绝（防解压炸弹）")
    for n in z.namelist():
        if not is_safe_zip_name(n): raise ValueError(f"zip 内含不安全路径，已拒绝：{n}")
    return z

def _rels(z, path):
    out={}
    if path not in z.namelist(): return out
    root=ET.fromstring(z.read(path))
    for el in root:
        out[el.get("Id","")] = el.get("Target","")
    return out

def _attr(el, name):
    for k,v in el.attrib.items():
        if _local(k)==name: return v
    return ""

# ---------- DOCX ----------
def _docx_run(r, rels):
    parts=[]; bold=italic=False
    for el in r.iter():
        ln=_local(el.tag)
        if ln=="b" and _attr(el,"val") not in ("0","false"): bold=True
        elif ln=="i" and _attr(el,"val") not in ("0","false"): italic=True
    for el in r:
        ln=_local(el.tag)
        if ln=="t": parts.append(el.text or "")
        elif ln=="tab": parts.append("\t")
        elif ln in ("br","cr"): parts.append("\n")
        elif ln=="drawing" or ln=="pict":
            for sub in el.iter():
                if _local(sub.tag)=="blip":
                    rid=_attr(sub,"embed"); target=rels.get(rid,"图片")
                    parts.append(f"![图片]({target})")
    text="".join(parts)
    if text.strip() and not text.startswith("!["):
        core=text.strip()
        if bold and italic: core=f"***{core}***"
        elif bold: core=f"**{core}**"
        elif italic: core=f"*{core}*"
        # preserve surrounding spaces roughly
        text=(" " if text[:1].isspace() else "")+core+(" " if text[-1:].isspace() else "")
    return text

def _docx_para(p, rels):
    style=""; ilvl=None; is_list=False
    for el in p.iter():
        ln=_local(el.tag)
        if ln=="pStyle": style=_attr(el,"val")
        elif ln=="numPr": is_list=True
        elif ln=="ilvl":
            try: ilvl=int(_attr(el,"val"))
            except Exception: ilvl=0
    parts=[]
    for child in p:
        ln=_local(child.tag)
        if ln=="r": parts.append(_docx_run(child,rels))
        elif ln=="hyperlink":
            rid=_attr(child,"id"); target=rels.get(rid,"")
            inner="".join(_docx_run(r,rels) for r in child if _local(r.tag)=="r").strip()
            parts.append(f"[{inner}]({target})" if target and inner else inner)
        elif ln=="smartTag":
            for r in child.iter():
                if _local(r.tag)=="r": parts.append(_docx_run(r,rels))
    text="".join(parts).strip()
    if not text: return ""
    m=re.match(r"(?:Heading|标题)\s*([1-6])",style,re.I)
    if m: return "#"*int(m.group(1))+" "+re.sub(r"\*+","",text)
    if style.lower() in ("title","标题"): return "# "+re.sub(r"\*+","",text)
    if is_list: return "  "*(ilvl or 0)+"- "+text
    return text

def convert_docx(data):
    z=_zip(data)
    if "word/document.xml" not in z.namelist(): raise ValueError("不是有效的 docx（缺 word/document.xml）")
    rels=_rels(z,"word/_rels/document.xml.rels")
    root=ET.fromstring(z.read("word/document.xml"))
    body=next((e for e in root if _local(e.tag)=="body"),root)
    blocks=[]
    for child in body:
        ln=_local(child.tag)
        if ln=="p":
            t=_docx_para(child,rels)
            if t: blocks.append(t)
        elif ln=="tbl":
            rows=[]
            for tr in child:
                if _local(tr.tag)!="tr": continue
                row=[]
                for tc in tr:
                    if _local(tc.tag)!="tc": continue
                    cell=" ".join(filter(None,(_docx_para(p,rels) for p in tc if _local(p.tag)=="p")))
                    row.append(cell)
                if row: rows.append(row)
            if rows: blocks.append(md_table(rows))
    return clean_md("\n\n".join(blocks))

# ---------- XLSX ----------
def _col_index(ref):
    m=re.match(r"([A-Z]+)",ref or "")
    if not m: return 0
    n=0
    for ch in m.group(1): n=n*26+(ord(ch)-64)
    return n-1

def convert_xlsx(data):
    z=_zip(data); names=set(z.namelist())
    shared=[]
    if "xl/sharedStrings.xml" in names:
        root=ET.fromstring(z.read("xl/sharedStrings.xml"))
        for si in root:
            shared.append("".join(t.text or "" for t in si.iter() if _local(t.tag)=="t"))
    if "xl/workbook.xml" not in names: raise ValueError("不是有效的 xlsx（缺 xl/workbook.xml）")
    wb=ET.fromstring(z.read("xl/workbook.xml"))
    rels=_rels(z,"xl/_rels/workbook.xml.rels")
    sheets=[]
    for el in wb.iter():
        if _local(el.tag)=="sheet":
            rid=_attr(el,"id"); target=rels.get(rid,"")
            if target.startswith("/"): path=target.lstrip("/")
            elif target.startswith("xl/"): path=target
            else: path="xl/"+target.lstrip("./")
            sheets.append((el.get("name","工作表"),path))
    if not sheets:  # fallback sorted sheet files
        sheets=[(Path(n).stem,n) for n in sorted(names) if re.match(r"xl/worksheets/sheet\d+\.xml$",n)]
    blocks=[]
    for name,path in sheets:
        blocks.append(f"## {name}")
        if path not in names:
            blocks.append("（工作表文件缺失）"); continue
        root=ET.fromstring(z.read(path)); rows=[]
        for row_el in root.iter():
            if _local(row_el.tag)!="row": continue
            cells={}
            for c in row_el:
                if _local(c.tag)!="c": continue
                idx=_col_index(c.get("r","")); t=c.get("t","")
                v=""; formula=""
                for sub in c:
                    ln=_local(sub.tag)
                    if ln=="v": v=sub.text or ""
                    elif ln=="f": formula=sub.text or ""
                    elif ln=="is": v="".join(x.text or "" for x in sub.iter() if _local(x.tag)=="t")
                if t=="s" and v!="":
                    try: v=shared[int(v)]
                    except Exception: pass
                elif t=="b": v="TRUE" if v=="1" else "FALSE"
                elif not v and formula: v="="+formula
                cells[idx]=v
            if cells:
                rows.append([cells.get(i,"") for i in range(max(cells)+1)])
        blocks.append(md_table(rows) if rows else "（空工作表）")
    return clean_md("\n\n".join(blocks))

# ---------- PPTX ----------
def _pptx_texts(root):
    """return list of (is_title, level, text) and tables/images handled by caller via rels"""
    paras=[]
    for sp in root.iter():
        if _local(sp.tag) not in ("sp","graphicFrame"): continue
        # tables
        for tbl in sp.iter():
            if _local(tbl.tag)=="tbl":
                rows=[]
                for tr in tbl:
                    if _local(tr.tag)!="tr": continue
                    row=[]
                    for tc in tr:
                        if _local(tc.tag)!="tc": continue
                        row.append(" ".join(t.text or "" for t in tc.iter() if _local(t.tag)=="t").strip())
                    if row: rows.append(row)
                if rows: paras.append(("table",0,md_table(rows)))
        is_title=False
        for ph in sp.iter():
            if _local(ph.tag)=="ph" and ph.get("type") in ("title","ctrTitle"): is_title=True
        for p in sp.iter():
            if _local(p.tag)!="p": continue
            # only paragraphs directly under txBody (avoid table cells double)
            text="".join(t.text or "" for t in p.iter() if _local(t.tag)=="t").strip()
            if not text: continue
            # skip if inside a table cell: check ancestors not available; table text already captured,
            # detect by seeing if this p is within tc via identity set built below
            paras.append(("title" if is_title else "body",0,text))
    return paras

def _pptx_slide(z, path):
    root=ET.fromstring(z.read(path))
    rels=_rels(z, str(PurePosixPath(path).parent/"_rels"/(PurePosixPath(path).name+".rels")))
    # table-cell paragraph ids to skip
    tc_para_ids=set()
    for tc in root.iter():
        if _local(tc.tag)=="tc":
            for p in tc.iter():
                if _local(p.tag)=="p": tc_para_ids.add(id(p))
    title=""; body=[]; tables=[]
    for sp in root.iter():
        if _local(sp.tag)=="graphicFrame":
            for tbl in sp.iter():
                if _local(tbl.tag)=="tbl":
                    rows=[]
                    for tr in tbl:
                        if _local(tr.tag)!="tr": continue
                        row=[" ".join(t.text or "" for t in tc.iter() if _local(t.tag)=="t").strip()
                             for tc in tr if _local(tc.tag)=="tc"]
                        if row: rows.append(row)
                    if rows: tables.append(md_table(rows))
            continue
        if _local(sp.tag)!="sp": continue
        is_title=any(_local(ph.tag)=="ph" and ph.get("type") in ("title","ctrTitle") for ph in sp.iter())
        for p in sp.iter():
            if _local(p.tag)!="p" or id(p) in tc_para_ids: continue
            text="".join(t.text or "" for t in p.iter() if _local(t.tag)=="t").strip()
            if not text: continue
            lvl=0
            for pPr in p:
                if _local(pPr.tag)=="pPr":
                    try: lvl=int(pPr.get("lvl","0"))
                    except Exception: lvl=0
            if is_title and not title: title=text
            elif is_title: body.append(text)
            else: body.append("  "*lvl+"- "+text)
    images=[]
    for blip in root.iter():
        if _local(blip.tag)=="blip":
            target=rels.get(_attr(blip,"embed"),"")
            if target: images.append(f"![图片]({target})")
    notes=""
    for rid,target in rels.items():
        if "notesSlide" in target:
            npath=str(PurePosixPath(path).parent.parent/"notesSlides"/PurePosixPath(target).name)  # zip 条目恒用 /，Windows Path 会拼出反斜杠查不到备注
            if npath in z.namelist():
                nroot=ET.fromstring(z.read(npath))
                texts=[]
                for sp in nroot.iter():
                    if _local(sp.tag)!="sp": continue
                    if any(_local(ph.tag)=="ph" and ph.get("type")=="sldNum" for ph in sp.iter()): continue
                    for p in sp.iter():
                        if _local(p.tag)=="p":
                            t="".join(x.text or "" for x in p.iter() if _local(x.tag)=="t").strip()
                            if t: texts.append(t)
                notes="\n".join(texts)
    return title,body,tables,images,notes

def convert_pptx(data):
    z=_zip(data)
    slides=sorted([n for n in z.namelist() if re.match(r"ppt/slides/slide\d+\.xml$",n)],
                  key=lambda n:int(re.search(r"(\d+)",Path(n).stem).group(1)))
    if not slides: raise ValueError("不是有效的 pptx（缺 ppt/slides/）")
    blocks=[]
    for i,path in enumerate(slides,1):
        title,body,tables,images,notes=_pptx_slide(z,path)
        blocks.append(f"## 第 {i} 页" + (f"：{title}" if title else ""))
        if body: blocks.append("\n".join(body))
        blocks += tables + images
        if notes: blocks.append(f"> 备注：{notes}")
    return clean_md("\n\n".join(blocks))

# ---------- PDF 粗提取 ----------
def _pdf_literal(s: bytes) -> str:
    out=bytearray(); i=0
    while i < len(s):
        c=s[i]
        if c==0x5c and i+1<len(s):
            n=s[i+1]
            mapping={ord('n'):10,ord('r'):13,ord('t'):9,ord('b'):8,ord('f'):12,ord('('):40,ord(')'):41,ord('\\'):92}
            if n in mapping: out.append(mapping[n]); i+=2
            elif 48<=n<=55:
                j=i+1; oct_digits=b""
                while j<len(s) and j<i+4 and 48<=s[j]<=55: oct_digits+=bytes([s[j]]); j+=1
                out.append(int(oct_digits,8)&0xff); i=j
            elif n in (10,13):
                i+=2
                if n==13 and i<len(s) and s[i]==10: i+=1
            else: out.append(n); i+=2
        else: out.append(c); i+=1
    raw=bytes(out)
    if raw.startswith(b"\xfe\xff"):
        try: return raw[2:].decode("utf-16-be")
        except Exception: pass
    if raw.count(b"\x00")>len(raw)//4 and len(raw)>2:
        try: return raw.decode("utf-16-be")
        except Exception: pass
    return decode(raw)

def _pdf_hex(s: bytes) -> str:
    s=re.sub(rb"\s+",b"",s)
    if len(s)%2: s+=b"0"
    try: raw=bytes.fromhex(s.decode())
    except Exception: return ""
    if raw.startswith(b"\xfe\xff"):
        try: return raw[2:].decode("utf-16-be")
        except Exception: pass
    if raw.count(b"\x00")>len(raw)//4 and len(raw)>2:
        try: return raw.decode("utf-16-be")
        except Exception: pass
    return decode(raw)

def convert_pdf(data):
    if not data.startswith(b"%PDF"): raise ValueError("不是有效的 PDF（缺 %PDF 头）")
    lines=[]
    for m in re.finditer(rb"stream\r?\n(.*?)\r?\nendstream",data,re.S):
        raw=m.group(1)
        try: content=zlib.decompress(raw)
        except Exception: content=raw
        # scan tokens in order: literal/hex strings followed by Tj/'/"/TJ, and T*/Td/TD newlines
        pos=0; cur=""
        token_re=re.compile(rb"\((?:\\.|[^\\()])*\)\s*(?:Tj|'|\")|\[(?:[^\]])*\]\s*TJ|<([0-9A-Fa-f\s]+)>\s*Tj|\bT\*|\bTd\b|\bTD\b",re.S)
        for tm in token_re.finditer(content):
            tok=tm.group(0)
            if tok in (b"T*",b"Td",b"TD"):
                if cur.strip(): lines.append(cur.strip()); cur=""
                continue
            texts=[]
            for lm in re.finditer(rb"\((?:\\.|[^\\()])*\)",tok,re.S):
                texts.append(_pdf_literal(lm.group(0)[1:-1]))
            if not texts and tm.group(1):
                texts.append(_pdf_hex(tm.group(1)))
            cur+="".join(texts)
            if tok.rstrip().endswith((b"'",b'"')):
                if cur.strip(): lines.append(cur.strip()); cur=""
        if cur.strip(): lines.append(cur.strip())
    header="> 注：PDF 为标准库粗提取（文本流/Tj 操作符），版式/表格/多栏顺序不保证；扫描件（无文本层）不支持，需 OCR。\n"
    if not lines:
        return clean_md(header+"\n（未提取到文本：可能是扫描件或加密/特殊编码 PDF。）")
    return clean_md(header+"\n"+"\n\n".join(lines))

# ---------- EPUB / ZIP ----------
def convert_epub(data):
    """EPUB：container.xml -> OPF，按 spine 顺序转 XHTML 章节；只读内存。"""
    z=_zip(data); names=set(z.namelist())
    opf_path=None
    if "META-INF/container.xml" in names:
        root=ET.fromstring(z.read("META-INF/container.xml"))
        for el in root.iter():
            if _local(el.tag)=="rootfile" and el.get("full-path"):
                opf_path=el.get("full-path"); break
    if not opf_path:
        opfs=[n for n in names if n.lower().endswith(".opf")]
        opf_path=sorted(opfs)[0] if opfs else None
    blocks=[]
    if opf_path and opf_path in names:
        root=ET.fromstring(z.read(opf_path))
        base=posixpath.dirname(opf_path)
        title=creator=""
        manifest={}
        for el in root.iter():
            ln=_local(el.tag)
            if ln=="title" and not title: title=(el.text or "").strip()
            elif ln=="creator" and not creator: creator=(el.text or "").strip()
            elif ln=="item" and el.get("id"):
                manifest[el.get("id")]=(el.get("href",""),el.get("media-type",""))
        if title: blocks.append("# "+title)
        if creator: blocks.append(f"作者：{creator}")
        spine=[]
        for el in root.iter():
            if _local(el.tag)=="itemref" and el.get("linear","yes")!="no":
                href,media=manifest.get(el.get("idref",""),("",""))
                if href and ("html" in media or href.lower().endswith((".xhtml",".html",".htm"))):
                    spine.append(href)
        for href in spine:
            path=posixpath.normpath(posixpath.join(base,unquote(href.split("#")[0]))) if base else unquote(href.split("#")[0])
            if path in names:
                md=convert_html(z.read(path))
                if md.strip(): blocks.append(md.strip())
    if not blocks:  # 无 OPF/spine 时按文件名顺序转包内网页章节
        for n in sorted(names):
            if n.lower().endswith((".xhtml",".html",".htm")):
                md=convert_html(z.read(n))
                if md.strip(): blocks.append(md.strip())
    if not blocks: raise ValueError("不是有效的 EPUB（未找到可读章节）")
    return clean_md("\n\n".join(blocks))

def convert_zip(data):
    """ZIP：遍历包内支持格式合并为一篇 Markdown；不递归嵌套 zip，逐文件失败只标注。"""
    z=_zip(data)
    blocks=[]; converted=skipped=failed=0
    for info in sorted(z.infolist(),key=lambda i:i.filename):
        name=info.filename
        if info.is_dir() or name.startswith("__MACOSX/"): continue
        ext=Path(name).suffix.lower()
        if ext==".zip":
            blocks.append(f"## {name}\n\n（嵌套 zip 不递归展开，请单独转换）"); skipped+=1; continue
        if ext not in SUPPORTED:
            skipped+=1; continue
        if converted>=MAX_ZIP_FILES_CONVERTED:
            blocks.append(f"（包内文档超过 {MAX_ZIP_FILES_CONVERTED} 个，后续已跳过）"); break
        try:
            md=convert_bytes(name,z.read(name))
            blocks.append(f"## {name}\n\n{md.strip()}" if md.strip() else f"## {name}\n\n（空）")
            converted+=1
        except Exception as e:
            blocks.append(f"## {name}\n\n（转换失败：{e}）"); failed+=1
    if not blocks: raise ValueError("zip 内没有可转换的文档")
    head=f"> zip 遍历转换：成功 {converted}，跳过 {skipped}，失败 {failed}。\n"
    return clean_md(head+"\n"+"\n\n".join(blocks))

# ---------- dispatch / files / batch ----------
def convert_bytes(name, data: bytes) -> str:
    if len(data)>MAX_INPUT_BYTES:
        raise ValueError(f"文件过大（{len(data)} > {MAX_INPUT_BYTES} 字节），已拒绝（资源上限）")
    ext=Path(name).suffix.lower()
    if ext not in SUPPORTED: raise ValueError(f"不支持的格式：{ext or name}（支持 {', '.join(sorted(SUPPORTED))}）")
    if ext in (".txt",".md",".markdown"): return convert_text(data)
    if ext in (".html",".htm"): return convert_html(data)
    if ext in (".csv",".tsv"): return convert_csv(data,ext)
    if ext==".json": return convert_json(data)
    if ext==".xml": return convert_xml(data)
    if ext==".docx": return convert_docx(data)
    if ext==".xlsx": return convert_xlsx(data)
    if ext==".pptx": return convert_pptx(data)
    if ext==".pdf": return convert_pdf(data)
    if ext==".epub": return convert_epub(data)
    if ext==".zip": return convert_zip(data)
    raise ValueError(ext)

def unique_path(path: Path) -> Path:
    if not path.exists(): return path
    for i in range(1,10000):
        cand=path.with_name(f"{path.stem}-{i}{path.suffix}")
        if not cand.exists(): return cand
    raise RuntimeError("无法生成不覆盖的输出名")

def convert_file(src, out=None, overwrite=False):
    src=Path(src)
    if not src.is_file(): raise FileNotFoundError(f"文件不存在：{src}")
    md=convert_bytes(src.name, src.read_bytes())
    if out is None: out=src.with_suffix(".md")
    out=Path(out)
    if out.is_dir(): out=out/(src.stem+".md")
    if out.exists() and not overwrite: out=unique_path(out)
    out.parent.mkdir(parents=True,exist_ok=True)
    out.write_text(md,encoding="utf-8")
    return {"src":str(src),"out":str(out),"chars":len(md),"markdown":md}

def batch_convert(src_dir, out_dir, recursive=True):
    src_dir, out_dir = Path(src_dir), Path(out_dir)
    if not src_dir.is_dir(): raise FileNotFoundError(f"目录不存在：{src_dir}")
    out_dir.mkdir(parents=True,exist_ok=True)
    files=sorted(src_dir.rglob("*") if recursive else src_dir.glob("*"))
    converted,skipped,failed=[],[],[]
    for f in files:
        if not f.is_file(): continue
        if f.suffix.lower() not in SUPPORTED:
            skipped.append({"src":str(f),"reason":"不支持的格式"}); continue
        rel=f.relative_to(src_dir)
        target=out_dir/rel.with_suffix(".md")
        try:
            r=convert_file(f,target,overwrite=False)
            converted.append({"src":str(f),"out":r["out"],"chars":r["chars"]})
        except Exception as e:
            failed.append({"src":str(f),"error":str(e)})
    return {"converted":converted,"skipped":skipped,"failed":failed,
            "summary":f"转换 {len(converted)}，跳过 {len(skipped)}，失败 {len(failed)}"}
