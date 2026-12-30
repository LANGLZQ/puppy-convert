import argparse, io, json, sys, zipfile
from pathlib import Path
from .core import VERSION, FORMATS, convert_file, batch_convert

def _demo(out_dir):
    d=Path(out_dir); d.mkdir(parents=True,exist_ok=True)
    (d/"示例.html").write_text("<h1>标题</h1><p>你好 <strong>世界</strong> <a href='https://example.com'>链接</a></p><ul><li>一</li><li>二</li></ul>",encoding="utf-8")
    (d/"数据.csv").write_text("名称,数量\n苹果,3\n香蕉|梨,2\n",encoding="utf-8")
    (d/"配置.json").write_text(json.dumps({"项目":"小狗","成员":[{"名":"甲","分":9},{"名":"乙","分":8}]},ensure_ascii=False),encoding="utf-8")
    (d/"说明.txt").write_text("第一行\n\n\n第二段  \n",encoding="utf-8")
    (d/"富文本.rtf").write_text(r"{\rtf1\ansi Hello \b bold\b0\par 第二段}",encoding="utf-8")
    (d/"邮件.eml").write_text("From: a@example.com\r\nSubject: 示例邮件\r\nContent-Type: text/plain; charset=utf-8\r\n\r\n邮件正文\r\n",encoding="utf-8")
    report=batch_convert(d, d/"markdown")
    print(report["summary"])
    for c in report["converted"]: print("✓",c["src"],"->",c["out"])
    return 0

def main(argv=None):
    p=argparse.ArgumentParser(prog="puppy-convert",description="小狗文档转换：文档转 Markdown（无广告）")
    p.add_argument("--version",action="version",version=f"puppy-convert {VERSION}")
    sub=p.add_subparsers(dest="cmd")
    c=sub.add_parser("convert",help="转换单个文件"); c.add_argument("src"); c.add_argument("-o","--out"); c.add_argument("--overwrite",action="store_true"); c.add_argument("--stdout",action="store_true"); c.add_argument("--skip-hidden",action="store_true",help="跳过 xlsx 隐藏工作表（输出中注明跳过哪几张）"); c.add_argument("--formulas",choices=("value","formula","both"),default="value",help="xlsx 公式格口径：value=缓存值（默认）/formula=公式/both=缓存值后附公式（不重算，缓存可能过期）"); c.add_argument("--comments",choices=("include","omit"),default="include",help="docx 批注：include=保留锚点标记+文末批注节（默认）/omit=省略批注"); c.add_argument("--track-changes",choices=("accept","reject","all"),default="accept",help="docx 修订痕迹：accept=接受全部修订（默认）/reject=拒绝全部修订（恢复删除）/all=双保留并标记作者日期")
    b=sub.add_parser("batch",help="批量转换目录"); b.add_argument("src"); b.add_argument("-o","--out",required=True); b.add_argument("--no-recursive",action="store_true"); b.add_argument("--skip-hidden",action="store_true",help="跳过 xlsx 隐藏工作表（输出中注明跳过哪几张）"); b.add_argument("--formulas",choices=("value","formula","both"),default="value",help="xlsx 公式格口径：value=缓存值（默认）/formula=公式/both=缓存值后附公式（不重算，缓存可能过期）"); b.add_argument("--comments",choices=("include","omit"),default="include",help="docx 批注：include=保留锚点标记+文末批注节（默认）/omit=省略批注"); b.add_argument("--track-changes",choices=("accept","reject","all"),default="accept",help="docx 修订痕迹：accept=接受全部修订（默认）/reject=拒绝全部修订（恢复删除）/all=双保留并标记作者日期")
    sub.add_parser("formats",help="列出支持格式")
    dm=sub.add_parser("demo",help="生成样例并转换"); dm.add_argument("-o","--out",default="puppy-convert-demo")
    args=p.parse_args(argv)
    try:
        if args.cmd=="convert":
            r=convert_file(args.src,args.out,overwrite=args.overwrite,skip_hidden=args.skip_hidden,formulas=args.formulas,comments=args.comments,track_changes=args.track_changes)
            if args.stdout: print(r["markdown"])
            print(f"✓ {r['src']} -> {r['out']}（{r['chars']} 字符）",file=sys.stderr if args.stdout else sys.stdout)
        elif args.cmd=="batch":
            r=batch_convert(args.src,args.out,recursive=not args.no_recursive,skip_hidden=args.skip_hidden,formulas=args.formulas,comments=args.comments,track_changes=args.track_changes)
            print(r["summary"])
            for x in r["converted"]: print("✓",x["src"],"->",x["out"])
            for x in r["skipped"]: print("跳过",x["src"],x["reason"])
            for x in r["failed"]: print("失败",x["src"],x["error"])
            return 1 if r["failed"] else 0
        elif args.cmd=="formats":
            for ext,desc in FORMATS: print(f"{ext:14} {desc}")
        elif args.cmd=="demo":
            return _demo(args.out)
        else:
            p.print_help(); return 2
    except Exception as e:
        print(f"错误：{e}",file=sys.stderr); return 1
    return 0

if __name__=="__main__": raise SystemExit(main())
