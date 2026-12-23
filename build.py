#!/usr/bin/env python3
import subprocess, sys
cmd=[sys.executable,"-m","PyInstaller","--noconfirm","--onefile","--windowed",
     "--name","puppy-convert","--collect-all","convertcore","puppy_convert.py"]
print("Running:"," ".join(cmd)); raise SystemExit(subprocess.call(cmd))
