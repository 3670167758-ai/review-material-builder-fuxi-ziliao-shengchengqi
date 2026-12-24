# -*- coding: utf-8 -*-
"""用本机 Edge 打印 HTML，自动回填目录页码，并把最终 PDF 写到 output/。
依赖：playwright、pypdf、reportlab。可用 RMB_PY_LIBS 指定额外依赖目录；RMB_EDGE 指定 msedge.exe。
"""
import os, sys, re, json, io, time, shutil
from pathlib import Path
HERE=Path(__file__).resolve().parent
ROOT=HERE.parent
BUILD=ROOT/'build'
for _p in (os.environ.get('RMB_PY_LIBS'), ROOT/'vendor'):
    if _p and Path(_p).is_dir(): sys.path.insert(0,str(_p))
from playwright.sync_api import sync_playwright
from pypdf import PdfReader,PdfWriter
from reportlab.pdfgen import canvas
import render_html as B
CFG=B.CFG
BUILD.mkdir(exist_ok=True)
(ROOT/'output').mkdir(exist_ok=True)

def find_edge():
    env=os.environ.get('RMB_EDGE')
    if env and Path(env).is_file(): return env
    cand=[]
    for base in (os.environ.get('ProgramFiles(x86)',''),os.environ.get('ProgramFiles',''),os.environ.get('LOCALAPPDATA','')):
        if not base: continue
        cand += [Path(base)/'Microsoft/Edge/Application/msedge.exe', Path(base)/'Microsoft/EdgeCore']
    for base in list(cand):
        if base.name=='EdgeCore' and base.is_dir():
            cand += sorted(base.glob('*/msedge.exe'), reverse=True)
    for exe in ('msedge','microsoft-edge'):
        w=shutil.which(exe)
        if w: cand.append(Path(w))
    for c in cand:
        if c.is_file(): return str(c)
    raise RuntimeError('未找到 Microsoft Edge。请设置环境变量 RMB_EDGE 指向 msedge.exe。')

EDGE=find_edge()
PASS1=BUILD/'pass1.pdf'
FINAL_RAW=BUILD/'book_raw.pdf'
FINAL=ROOT/'output'/(CFG['output_stem']+'.pdf')
RENDERLOG=BUILD/'render_log.txt'
HEADER='''<div style="width:166mm;margin:0 auto;font-family:'SimSun','宋体',serif;font-size:8.4pt;line-height:1.2;color:#595959;text-align:right;padding:0 0 2pt 0;border-bottom:0.65pt solid #A9C1DB;-webkit-print-color-adjust:exact;">__HEADER__</div>'''.replace('__HEADER__',CFG['header'])
FOOTER='''<div style="width:100%;font-family:'SimSun','宋体',serif;font-size:9pt;color:#666;text-align:center;-webkit-print-color-adjust:exact;">—&nbsp;&nbsp;<span class="pageNumber"></span>&nbsp;&nbsp;—</div>'''

def norm(s):
    return re.sub(r'[^\u4e00-\u9fffA-Za-z0-9]','',s)

def render(page,html_path,pdf_path):
    page.goto(html_path.as_uri(),wait_until='load')
    page.evaluate('document.fonts.ready.then(()=>true)')
    page.wait_for_timeout(250)
    page.pdf(path=str(pdf_path),format='A4',print_background=True,display_header_footer=True,
             header_template=HEADER,footer_template=FOOTER,prefer_css_page_size=False,
             margin={'top':'2.4cm','bottom':'2.2cm','left':'2.2cm','right':'2.2cm'},tagged=True)

def locate(pdf_path):
    r=PdfReader(str(pdf_path)); txt=[p.extract_text() or '' for p in r.pages]; ns=[norm(t) for t in txt]
    if not B.entries: raise RuntimeError('没有可定位的目录项')
    first=norm(B.entries[0]['title'])
    tocmark=norm(CFG['overview_title'])
    after_toc=next((i+1 for i,t in enumerate(ns) if tocmark in t),None)
    if after_toc is None: raise RuntimeError('未找到目录末尾的总览标题：'+CFG['overview_title'])
    start=next((i for i in range(after_toc,len(ns)) if first in ns[i]),None)
    if start is None: raise RuntimeError('目录之后的正文首标题未找到：'+B.entries[0]['title'])
    cursor=start; pages=[]
    for e in B.entries:
        n=norm(e['title']); j=cursor
        while j<len(ns) and n not in ns[j]: j+=1
        if j==len(ns): raise RuntimeError('Heading not found: '+e['title']+' after page '+str(cursor+1))
        pages.append(j+1); cursor=j
    return pages,txt

with sync_playwright() as pw:
    browser=pw.chromium.launch(executable_path=EDGE,headless=True,args=['--no-sandbox','--disable-gpu'])
    page=browser.new_page(viewport={'width':1000,'height':1400})
    (BUILD/'book_print.html').write_text(B.document_html(),encoding='utf-8')
    render(page,BUILD/'book_print.html',PASS1)
    pages,txt=locate(PASS1); count1=len(txt)
    for it in range(3):
        (BUILD/'book.html').write_text(B.document_html(pages),encoding='utf-8')
        render(page,BUILD/'book.html',FINAL_RAW)
        pages2,txt2=locate(FINAL_RAW)
        if pages2==pages and len(txt2)==count1: break
        pages=pages2; count1=len(txt2)
    else:
        raise RuntimeError('TOC pagination did not stabilize')
    browser.close()
(BUILD/'toc_pages.json').write_text(json.dumps({'pages':pages,'total':count1},ensure_ascii=False,indent=2),encoding='utf-8')

# 擦除封面上的页眉页脚；正文沿用打印时生成的页码。
r=PdfReader(str(FINAL_RAW)); w,h=float(r.pages[0].mediabox.width),float(r.pages[0].mediabox.height)
buf=io.BytesIO(); c=canvas.Canvas(buf,pagesize=(w,h)); c.setFillColorRGB(1,1,1)
c.rect(0,h-77,w,78,stroke=0,fill=1); c.rect(0,0,w,59,stroke=0,fill=1); c.save(); buf.seek(0)
ov=PdfReader(buf).pages[0]
wr=PdfWriter(clone_from=r); wr.pages[0].merge_page(ov)
md=CFG['metadata']; wr.add_metadata({'/Title':md['title'],'/Subject':md['subject'],'/Author':md['author'],'/Keywords':md['keywords']})
with open(FINAL,'wb') as f: wr.write(f)
log=['finished '+time.strftime('%Y-%m-%d %H:%M:%S'),'pages '+str(count1),'bytes '+str(FINAL.stat().st_size),'first body p'+str(pages[0]),'last '+str(pages[-1])]
RENDERLOG.write_text('\n'.join(log)+'\n',encoding='utf-8')
print('\n'.join(log)); print('saved',FINAL)
