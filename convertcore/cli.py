import argparse, io, json, sys, zipfile
from pathlib import Path
from .core import VERSION, FORMATS, convert_file, batch_convert

def _demo(out_dir):
    d=Path(out_dir); d.mkdir(parents=True,exist_ok=True)
    (d/"示例.html").write_text("<h1>标题</h1><p>你好 <strong>世界</strong> <a href='https://example.com'>链接</a></p><ul><li>一</li><li>二</li></ul>",encoding="utf-8")
    (d/"数据.csv").write_text("名称,数量\n苹果,3\n香蕉|梨,2\n",encoding="utf-8")
    (d/"配置.json").write_text(json.dumps({"项目":"小狗","成员":[{"名":"甲","分":9},{"名":"乙","分":8}]},ensure_ascii=False),encoding="utf-8")
    (d/"说明.txt").write_text("第一行\n\n\n第二段  \n",encoding="utf-8")
    report=batch_convert(d, d/"markdown")
    print(report["summary"])
    for c in report["converted"]: print("✓",c["src"],"->",c["out"])
    return 0

def main(argv=None):
    p=argparse.ArgumentParser(prog="puppy-convert",description="小狗文档转换：文档转 Markdown（无广告）")
    p.add_argument("--version",action="version",version=f"puppy-convert {VERSION}")
    sub=p.add_subparsers(dest="cmd")
    c=sub.add_parser("convert",help="转换单个文件"); c.add_argument("src"); c.add_argument("-o","--out"); c.add_argument("--overwrite",action="store_true"); c.add_argument("--stdout",action="store_true")
    b=sub.add_parser("batch",help="批量转换目录"); b.add_argument("src"); b.add_argument("-o","--out",required=True); b.add_argument("--no-recursive",action="store_true")
    sub.add_parser("formats",help="列出支持格式")
    dm=sub.add_parser("demo",help="生成样例并转换"); dm.add_argument("-o","--out",default="puppy-convert-demo")
    args=p.parse_args(argv)
    try:
        if args.cmd=="convert":
            r=convert_file(args.src,args.out,overwrite=args.overwrite)
            if args.stdout: print(r["markdown"])
            print(f"✓ {r['src']} -> {r['out']}（{r['chars']} 字符）",file=sys.stderr if args.stdout else sys.stdout)
        elif args.cmd=="batch":
            r=batch_convert(args.src,args.out,recursive=not args.no_recursive)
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
