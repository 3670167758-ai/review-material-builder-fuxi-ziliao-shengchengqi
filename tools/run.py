# -*- coding: utf-8 -*-
"""一键生成：python tools/run.py [--skip-validate]。先阅读 README.md 并安装 requirements.txt。"""
import os,sys,subprocess,time
from pathlib import Path
HERE=Path(__file__).resolve().parent; ROOT=HERE.parent
env=os.environ.copy(); env['PYTHONUTF8']='1'; env['PYTHONIOENCODING']='utf-8'
steps=['build_docx.py','render_html.py','export_pdf.py']
if '--skip-validate' not in sys.argv: steps.append('validate.py')
for s in steps:
    print('\n==>',s,flush=True); t=time.time(); subprocess.run([sys.executable,str(HERE/s)],check=True,env=env)
    print('OK %.1fs'%(time.time()-t),flush=True)
print('\n全部完成。最终PDF在 output/ 文件夹。')