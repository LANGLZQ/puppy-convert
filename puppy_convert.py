#!/usr/bin/env python3
"""小狗文档转换入口：有参数走 CLI，无参数开 GUI。"""
import sys
from convertcore.cli import main as cli_main
if __name__=="__main__":
    if len(sys.argv)>1: raise SystemExit(cli_main())
    from convertcore.gui import main as gui_main
    gui_main()
