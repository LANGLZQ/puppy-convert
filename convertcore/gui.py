"""tkinter GUI：分组清楚，深/浅主题一致。"""
import threading
from pathlib import Path
try:
    import tkinter as tk
    from tkinter import filedialog, messagebox, ttk
except Exception:  # pragma: no cover
    tk=None
from .core import VERSION, FORMATS, SUPPORTED, convert_file, batch_convert

THEMES={
 "light":{"bg":"#f6f7f9","surface":"#ffffff","text":"#1c2333","muted":"#5b6577","accent":"#2563eb"},
 "dark":{"bg":"#171b24","surface":"#222836","text":"#eef1f7","muted":"#a7b0c2","accent":"#6ea8fe"},
}

class App:
    def __init__(self, root):
        self.root=root; self.theme="light"
        root.title(f"小狗文档转换 v{VERSION}"); root.geometry("860x620"); root.minsize(720,520)
        self.src=tk.StringVar(); self.out=tk.StringVar(); self.track_changes=tk.StringVar(value="accept"); self.status=tk.StringVar(value="选文件或目录，点转换。输出不覆盖已有文件。")
        self._build(); self._apply()
    def _build(self):
        pad={"padx":10,"pady":6}
        top=ttk.Frame(self.root); top.pack(fill="x",**pad)
        ttk.Label(top,text="🐶 小狗文档转换",font=("",16,"bold")).pack(side="left")
        ttk.Label(top,text="  文档 → Markdown · 无广告 · 本地转换").pack(side="left")
        ttk.Button(top,text="深/浅主题",command=self._toggle).pack(side="right")

        g1=ttk.LabelFrame(self.root,text="① 输入（单文件或整个目录）"); g1.pack(fill="x",**pad)
        ttk.Entry(g1,textvariable=self.src).pack(side="left",fill="x",expand=True,padx=6,pady=6)
        ttk.Button(g1,text="选文件",command=self._pick_file).pack(side="left",padx=3)
        ttk.Button(g1,text="选目录（批量）",command=self._pick_dir).pack(side="left",padx=3)

        g2=ttk.LabelFrame(self.root,text="② 输出目录（留空=与源文件同目录；重名自动加 -1，不覆盖）"); g2.pack(fill="x",**pad)
        ttk.Entry(g2,textvariable=self.out).pack(side="left",fill="x",expand=True,padx=6,pady=6)
        ttk.Button(g2,text="选输出目录",command=self._pick_out).pack(side="left",padx=3)

        g_opt=ttk.LabelFrame(self.root,text="③ 选项"); g_opt.pack(fill="x",**pad)
        ttk.Label(g_opt,text="docx 修订痕迹：").pack(side="left",padx=6,pady=6)
        ttk.Combobox(g_opt,textvariable=self.track_changes,state="readonly",width=10,
                     values=("accept","reject","all")).pack(side="left",padx=3)
        ttk.Label(g_opt,text="accept=接受全部修订（默认） · reject=拒绝全部修订（恢复删除） · all=双保留并标记作者/日期").pack(side="left",padx=6)

        g3=ttk.LabelFrame(self.root,text="④ 转换"); g3.pack(fill="x",**pad)
        ttk.Button(g3,text="▶ 开始转换",command=self._run).pack(side="left",padx=6,pady=6)
        ttk.Label(g3,text="支持："+" ".join(sorted(SUPPORTED))).pack(side="left",padx=6)

        g4=ttk.LabelFrame(self.root,text="⑤ 结果预览 / 日志"); g4.pack(fill="both",expand=True,**pad)
        self.text=tk.Text(g4,wrap="word",height=14); self.text.pack(fill="both",expand=True,padx=6,pady=6)
        ttk.Label(self.root,textvariable=self.status).pack(fill="x",**pad)
        self._log("支持格式：\n"+"\n".join(f"{e}  {d}" for e,d in FORMATS)+"\n\n注：PDF 为粗提取，扫描件不支持。")
    def _apply(self):
        t=THEMES[self.theme]; style=ttk.Style()
        try: style.theme_use("clam")
        except Exception: pass
        style.configure(".",background=t["bg"],foreground=t["text"],fieldbackground=t["surface"])
        style.configure("TFrame",background=t["bg"]); style.configure("TLabelframe",background=t["bg"],foreground=t["text"])
        style.configure("TLabelframe.Label",background=t["bg"],foreground=t["accent"])
        style.configure("TLabel",background=t["bg"],foreground=t["text"])
        style.configure("TButton",background=t["surface"],foreground=t["text"])
        style.configure("TEntry",fieldbackground=t["surface"],foreground=t["text"])
        self.root.configure(bg=t["bg"])
        self.text.configure(bg=t["surface"],fg=t["text"],insertbackground=t["text"])
    def _toggle(self):
        self.theme="dark" if self.theme=="light" else "light"; self._apply()
    def _pick_file(self):
        f=filedialog.askopenfilename(title="选文档")
        if f: self.src.set(f)
    def _pick_dir(self):
        d=filedialog.askdirectory(title="选目录（递归批量）")
        if d: self.src.set(d)
    def _pick_out(self):
        d=filedialog.askdirectory(title="选输出目录")
        if d: self.out.set(d)
    def _log(self,s):
        self.text.delete("1.0","end"); self.text.insert("end",s)
    def _run(self):
        src=self.src.get().strip()
        if not src: messagebox.showwarning("小狗文档转换","先选文件或目录"); return
        self.status.set("转换中…")
        threading.Thread(target=self._work,args=(src,self.out.get().strip()),daemon=True).start()
    def _work(self,src,out):
        try:
            p=Path(src)
            if p.is_dir():
                target=out or str(p/"markdown")
                r=batch_convert(p,target,track_changes=self.track_changes.get())
                msg=r["summary"]+"\n"+"\n".join(f"✓ {c['src']} -> {c['out']}" for c in r["converted"])
                msg+="\n"+"\n".join(f"跳过 {s['src']}（{s['reason']}）" for s in r["skipped"])
                msg+="\n"+"\n".join(f"失败 {s['src']}：{s['error']}" for s in r["failed"])
                self.root.after(0,lambda:(self._log(msg),self.status.set(r["summary"])))
            else:
                r=convert_file(p, out or None, track_changes=self.track_changes.get())
                self.root.after(0,lambda:(self._log(r["markdown"]),self.status.set(f"✓ 已保存 {r['out']}（{r['chars']} 字符）")))
        except Exception as e:
            self.root.after(0,lambda e=e:(self._log(f"错误：{e}"),self.status.set("转换失败")))

def main():
    if tk is None: raise RuntimeError("tkinter 不可用，请用 CLI")
    root=tk.Tk(); App(root); root.mainloop()
if __name__=="__main__": main()
