# -*- coding: utf-8 -*-
"""把 tools/build_docx.py 生成的白底 Word 式 DOCX 转成供 Edge 打印的 HTML；版式由配置与CSS控制。"""
from pathlib import Path
import re, json, html
from docx import Document
from docx.text.paragraph import Paragraph
from docx.table import Table
from docx.oxml.ns import qn

HERE=Path(__file__).resolve().parent
ROOT=HERE.parent
BUILD=ROOT/'build'
BUILD.mkdir(exist_ok=True)
CFG=json.loads((ROOT/'project.json').read_text(encoding='utf-8'))
DOC=BUILD/'book.docx'
OUT=BUILD/'book.html'

NAVY='163F66'; ACC='1560B8'; GREY='595959'; INK='1A1A1A'; DARK='1E3A5F'
GREEN='1E7B34'; ORANGE='B45309'; PURPLE='6A1B9A'; RED='C00000'; NOTE='F3F7FC'

doc=Document(str(DOC))
seq=[]
for el in doc.element.body.iterchildren():
    if el.tag==qn('w:p'):
        seq.append(('p',Paragraph(el,doc)))
    elif el.tag==qn('w:tbl'):
        seq.append(('t',Table(el,doc)))

overview_tbl=None
first_idx=None
for i,(kind,o) in enumerate(seq):
    if kind=='t' and overview_tbl is None:
        if o.rows and o.rows[0].cells[0].text.strip()=='部分':
            overview_tbl=o
    if kind=='p' and o.style.name=='Heading 1':
        first_idx=i
        break
if overview_tbl is None or first_idx is None:
    raise RuntimeError('Missing structure overview or first heading')

def esc(s):
    return html.escape(s,quote=False)

def run_fill(r):
    rPr=r._r.rPr
    if rPr is None: return None
    e=rPr.find(qn('w:shd'))
    if e is None: return None
    v=e.get(qn('w:fill'))
    return v.upper() if v and v.lower() not in ('auto','ffffff') else None

def render_runs(p):
    out=[]
    for r in p.runs:
        t=r.text
        if not t: continue
        css=[]
        col=None
        try:
            if r.font.color is not None and r.font.color.rgb is not None:
                col=str(r.font.color.rgb).upper()
        except Exception:
            col=None
        if col and col not in ('AUTO','000000'):
            css.append('color:#'+col)
        fill=run_fill(r)
        if fill:
            css.append('background-color:#'+fill)
        txt=esc(t).replace(' ','&#160;').replace('\t','&#160;&#160;&#160;&#160;').replace('\n','<br>')
        if r.font.subscript: txt='<sub>'+txt+'</sub>'
        if r.font.superscript: txt='<sup>'+txt+'</sup>'
        if r.italic: txt='<em>'+txt+'</em>'
        if r.bold: txt='<strong>'+txt+'</strong>'
        if css:
            txt='<span class="mk" style="'+';'.join(css)+'">'+txt+'</span>'
        out.append(txt)
    return ''.join(out)

def render_table(tbl, overview=False):
    grid=tbl._tbl.tblGrid
    ws=[]
    if grid is not None:
        for g in grid.findall(qn('w:gridCol')):
            try: ws.append(float(g.get(qn('w:w'))))
            except Exception: pass
    if not ws or sum(ws)<=0:
        ws=[1]*max(1,len(tbl.columns))
    total=sum(ws)
    cols=''.join('<col style="width:%.3f%%">' % (100*w/total) for w in ws)
    pieces=['<table class="%s"><colgroup>%s</colgroup>' % ('overview' if overview else 'datatable',cols)]
    for ri,row in enumerate(tbl.rows):
        if ri==0: pieces.append('<thead>')
        if ri==1: pieces.append('<tbody>')
        pieces.append('<tr>')
        for cell in row.cells:
            tag='th' if ri==0 else 'td'
            ps=[]
            for p in cell.paragraphs:
                ps.append(render_runs(p) or '')
            content='<br>'.join(ps) if len(ps)>1 else (ps[0] if ps else '')
            pieces.append('<%s>%s</%s>' % (tag,content,tag))
        pieces.append('</tr>')
        if ri==0: pieces.append('</thead>')
    if len(tbl.rows)>1: pieces.append('</tbody>')
    pieces.append('</table>')
    return ''.join(pieces)

def emphasize_bibei_markup(inner):
    pos=inner.find('【必背】')
    if pos<0: return inner
    start=inner.rfind('<span',0,pos)
    if '<strong>' in inner[start:pos]:
        return inner
    j=pos
    while j<len(inner):
        if inner[j]=='<':
            if inner.startswith('</span>',j):
                return inner
            j=inner.find('>',j)+1
            continue
        if inner[j] in '：:':
            return inner[:pos]+'<strong class="concept">'+inner[pos:j+1]+'</strong>'+inner[j+1:]
        j+=1
    return inner

def p_class(p):
    pf=p.paragraph_format
    left=round(pf.left_indent.pt,1) if pf.left_indent is not None else None
    first=round(pf.first_line_indent.pt,1) if pf.first_line_indent is not None else None
    pp=p._p.pPr
    shd=pp.find(qn('w:shd')) if pp is not None else None
    if shd is not None and shd.get(qn('w:fill')):
        return 'note'
    if first is not None and first<0:
        if p.text.strip().startswith('·'):
            return 'bullet'
        return 'qhead'
    if left is not None:
        if abs(left-32.6)<0.4: return 'option'
        if abs(left-26.95)<0.4: return 'bullet'
        if abs(left-21.55)<0.4: return 'step'
        if abs(left-21.25)<0.4: return 'anslead'
        if abs(left-10.75)<0.4: return 'note'
    if p.style.name=='Heading 2': return 'h2'
    if p.style.name=='Heading 3': return 'h3'
    if p.style.name=='Heading 1': return 'h1'
    return 'para'

entries=[]
body=[]
all_blocks=[]
h3_seq=0
blk_seq=0
in_terms=False
for i in range(first_idx,len(seq)):
    kind,o=seq[i]
    if kind=='t':
        body.append(render_table(o))
        continue
    p=o; name=p.style.name; txt=p.text.strip()
    if not txt:
        body.append('<div class="gap" aria-hidden="true"></div>')
        continue
    if name=='Heading 1':
        in_terms=txt.startswith('第二部分')
        hid='sec-%03d'%(len(entries)+1)
        cls='h1'+(' nobreak' if txt.startswith('第一章') else '')
        entries.append({'level':1,'title':txt,'id':hid})
        body.append('<h1 id="%s" class="%s">%s</h1>' % (hid,cls,esc(txt)))
        all_blocks.append({'id':hid,'tag':'h1','cls':cls,'text':txt})
        continue
    if name=='Heading 2':
        hid='sec-%03d'%(len(entries)+1)
        entries.append({'level':2,'title':txt,'id':hid})
        body.append('<h2 id="%s">%s</h2>' % (hid,esc(txt)))
        all_blocks.append({'id':hid,'tag':'h2','cls':'h2','text':txt})
        continue
    if name=='Heading 3':
        h3_seq+=1; hid='h3-%03d'%h3_seq
        body.append('<h3 id="%s">%s</h3>' % (hid,esc(txt)))
        all_blocks.append({'id':hid,'tag':'h3','cls':'h3','text':txt})
        continue
    cls=p_class(p)
    if in_terms and cls=='para' and txt.startswith(('【答案】','【辨析】')):
        cls='termtext'
    inner=render_runs(p)
    if cls=='qhead':
        # Give the question number a fixed-width column so wrapped text lines up under the first character.
        inner,nnum=re.subn(r'^(<span class="mk"[^>]*><strong>)(\d+)\.(?:&#160;|&nbsp;| )', r'\1<span class="qnum">\2.</span>', inner, count=1)
    blk_seq+=1; bid='blk-%04d'%blk_seq
    all_blocks.append({'id':bid,'tag':'div','cls':cls,'text':txt})
    if cls=='bullet':
        # Bold the concept name after 【必背】 up to its colon; keep the explanation regular.
        inner=emphasize_bibei_markup(inner)
        # Keep the literal blue middle dot as a hanging marker.
        body.append('<div id="%s" class="bullet">%s</div>' % (bid,inner))
    elif cls=='note':
        body.append('<div id="%s" class="note">%s</div>' % (bid,inner))
    else:
        body.append('<div id="%s" class="%s">%s</div>' % (bid,cls,inner))

def group_for_pagination(blocks):
    def kind(b):
        m=re.match(r'<(div|h[123]|table)\b',b)
        if not m: return 'other'
        tag=m.group(1)
        if tag=='table': return 'table'
        c=re.search(r'class="([^"]+)"',b)
        return c.group(1) if c else tag
    # 1) Keep every numbered question together with all of its options, answer, explanation and tip.
    g=[]; i=0
    while i<len(blocks):
        if kind(blocks[i])=='qhead':
            j=i+1
            while j<len(blocks) and kind(blocks[j]) not in ('qhead','h1','h2','h3','table'):
                j+=1
            g.append('<div class="qgroup">'+''.join(blocks[i:j])+'</div>'); i=j
        else:
            g.append(blocks[i]); i+=1
    # 2) A section heading never stays alone: bind it with the following subheading/paragraph/table.
    out=[]; i=0
    while i<len(g):
        k=kind(g[i])
        if k in ('h2','h3'):
            j=i+1
            if k=='h2' and j<len(g) and kind(g[j])=='h3': j+=1
            if j<len(g) and kind(g[j]) not in ('h1','h2','h3'): j+=1
            out.append('<div class="keephead">'+''.join(g[i:j])+'</div>'); i=j
        else:
            out.append(g[i]); i+=1
    return out

body=group_for_pagination(body)
css='''
* { box-sizing: border-box; }
html, body { margin:0; padding:0; }
body { font-family:"Times New Roman","SimSun","宋体",serif; font-size:10.5pt; line-height:1.5; color:#1A1A1A; -webkit-print-color-adjust:exact; print-color-adjust:exact; }
strong { font-weight:700; }
.concept { color:#7D1425 !important; }
em { font-style:italic; }
.mk { -webkit-box-decoration-break:clone; box-decoration-break:clone; padding-top:.7pt; padding-bottom:.7pt; }
sub { font-size:73%; line-height:0; vertical-align:-0.22em; }
sup { font-size:73%; line-height:0; vertical-align:0.45em; }

/* cover — white ground, navy SimHei, single azure rule, grey details */
.cover { height:250mm; position:relative; page-break-after:always; break-after:page; text-align:center; overflow:hidden; }
.cover .top { margin-top:24pt; font-family:"KaiTi","楷体",serif; font-size:11.5pt; color:#595959; letter-spacing:.05pt; }
.cover h1 { border:none; padding:0; margin:11pt 0 0; font-family:"SimHei","黑体",sans-serif; font-size:40pt; line-height:1.16; letter-spacing:1.5pt; color:#163F66; break-before:auto; }
.cover .sub { font-family:"SimHei","黑体",sans-serif; color:#1560B8; font-size:19pt; line-height:1.4; font-weight:700; margin-top:8pt; }
.cover .rule { border-top:1.7pt solid #1560B8; height:0; margin:24pt 0 15pt; }
.cover .types { font-family:"SimHei","黑体",sans-serif; font-size:12pt; line-height:1.9; font-weight:400; color:#1E3A5F; white-space:normal; letter-spacing:0; padding:0 6pt; }
.cover .coverage { margin-top:32pt; font-size:10.5pt; line-height:1.65; color:#595959; }
.cover .basis { margin-top:11pt; font-size:10.5pt; line-height:1.65; color:#595959; }
.cover .baseline { position:absolute; bottom:307pt; left:0; right:0; border-top:.75pt solid #A9C1DB; }
.cover .footer-line { position:absolute; bottom:282pt; left:0; right:0; text-align:center; font-family:"KaiTi","楷体",serif; font-size:10pt; line-height:1.3; color:#595959; }

/* contents: faithful Word-TOC look, with quiet dotted leaders */
.toc-title { text-align:center; font-family:"SimHei","黑体",sans-serif; font-size:21pt; line-height:1.3; font-weight:700; color:#163F66; letter-spacing:19pt; padding:2pt 0 12pt 19pt; border-bottom:1.25pt solid #1560B8; margin:0; break-after:avoid; }
.toc-list { margin-top:11pt; }
.toc-row { display:flex; align-items:baseline; font-family:"SimSun","宋体",serif; font-size:10.5pt; line-height:1.55; margin:0 0 10pt; color:#1A1A1A; break-inside:avoid; }
.toc-row.lv2 { padding-left:21pt; }
.toc-title-text { white-space:nowrap; }
.toc-leader { flex:1 1 auto; border-bottom:1.15px dotted #555; margin:0 3pt 1.8pt 4pt; min-width:12pt; }
.toc-page { flex:0 0 auto; text-align:right; min-width:17pt; white-space:nowrap; }
.overview-title { font-family:"SimHei","黑体",sans-serif; font-size:13.5pt; font-weight:700; color:#163F66; line-height:1.3; margin:21pt 0 7pt; break-after:avoid; }

/* headings on the white page */
h1 { font-family:"SimHei","黑体",sans-serif; font-size:17.5pt; line-height:1.3; color:#163F66; font-weight:700; margin:0 0 10pt; padding:0 0 3pt; border-bottom:1.25pt solid #1560B8; break-before:page; }
h1.nobreak { break-before:auto; }
h2 { font-family:"SimHei","黑体",sans-serif; font-size:13.5pt; line-height:1.3; color:#163F66; font-weight:700; margin:13pt 0 6pt; }
h3 { font-family:"SimHei","黑体",sans-serif; font-size:11.5pt; line-height:1.28; color:#1E3A5F; font-weight:700; margin:9pt 0 3pt; }

/* flowing question text: no cards; only labels/lines that matter carry tint */
.para { margin:0 0 1.5pt; text-indent:21pt; line-height:1.45; text-align:left; orphans:2; widows:2; }
.termtext { margin:0 0 1.5pt 15.5pt; text-indent:0; line-height:1.45; text-align:left; orphans:2; widows:2; }
.bullet { margin:0 0 2pt 28pt; text-indent:-28pt; line-height:1.4; text-align:left; orphans:2; widows:2; }
.bullet > .mk:first-child { display:inline-block; width:21pt; text-indent:0; }
.qhead { margin:3pt 0 2pt 15.5pt; text-indent:-15.5pt; line-height:1.45; text-align:left; }
.qgroup, .keephead { break-inside:avoid; page-break-inside:avoid; }
.qnum { display:inline-block; width:15.5pt; text-indent:0; }
.option { margin:0 0 1.5pt 32.6pt; text-indent:0; line-height:1.42; text-align:left; }
.step { margin:0 0 1.5pt 21.55pt; text-indent:0; line-height:1.44; text-align:left; }
.anslead { margin:1pt 0 3pt 21.25pt; text-indent:0; line-height:1.458; text-align:left; break-after:avoid; }
.note { background:#F3F7FC; border-left:2pt solid #1560B8; color:#595959; font-family:"KaiTi","楷体",serif; font-size:9.5pt; line-height:1.35; margin:2pt 0 8pt 10.75pt; padding:5pt 8pt 5pt 11pt; text-align:justify; break-inside:avoid; }
.gap { display:none; }

/* restrained black-grid tables */
table { width:100%; border-collapse:collapse; table-layout:fixed; margin:3pt 0 8pt; font-size:10pt; line-height:1.38; }
th,td { border:.75pt solid #1A1A1A; padding:3pt 5pt; vertical-align:middle; text-align:left; overflow-wrap:normal; word-break:normal; }
th { font-weight:700; text-align:center; color:#163F66; background:transparent; }
tr { break-inside:avoid; }
thead { display:table-header-group; }
.datatable th strong { font-weight:700; }
.overview { margin-top:2pt; }
.overview th { text-align:center; }
'''

# 封面由 project.json 的 cover 字段生成；换课程不改 CSS。
c=CFG['cover']
cover='<section class="cover">'
cover+='<div class="top">'+esc(c['top'])+'</div>'
cover+='<h1>'+esc(c['title'])+'</h1>'
cover+='<div class="sub">'+esc(c['subtitle'])+'</div>'
cover+='<div class="rule"></div>'
cover+='<div class="types">'+'<br>'.join(esc(x) for x in c['types'])+'</div>'
cover+='<div class="coverage">'+'<br>'.join(esc(x) for x in c['coverage'])+'</div>'
cover+='<div class="basis">'+esc(c['basis'])+'</div>'
cover+='<div class="baseline"></div>'
cover+='<div class="footer-line">'+esc(c['footer'])+'</div>'
cover+='</section>'

toc_rows=[]
for idx,e in enumerate(entries):
    toc_rows.append('<div class="toc-row lv%d"><span class="toc-title-text">%s</span><span class="toc-leader"></span><span class="toc-page" data-entry="%d">00</span></div>' % (e['level'],esc(e['title']),idx))
toc='<section class="toc-wrap"><h1 class="toc-title">目　录</h1><div class="toc-list">'+''.join(toc_rows)+'</div><div class="overview-title">本资料结构总览</div>'+render_table(overview_tbl,overview=True)+'</section>'

# Two passes: emit 00 placeholders first; export_edge.py runs and then injects real page numbers.
def document_html(pages=None):
    trs=''.join(toc_rows)
    if pages is not None:
        for i,e in enumerate(entries):
            trs=trs.replace('data-entry="%d">00<'%i,'data-entry="%d">%d<'%(i,pages[i]))
    extra=''
    fx=BUILD/'orphans.css'
    if fx.exists(): extra='\n/* measured orphan guards */\n'+fx.read_text(encoding='utf-8')
    return '<!DOCTYPE html>\n<html lang="zh-CN"><head><meta charset="utf-8"><title>'+esc(CFG['html_title'])+'</title><style>'+css+extra+'</style></head><body>'+cover+'<section class="toc-wrap"><h1 class="toc-title">目　录</h1><div class="toc-list">'+trs+'</div><div class="overview-title">本资料结构总览</div>'+render_table(overview_tbl,overview=True)+'</section>'+''.join(body)+'</body></html>'

if __name__=='__main__':
    OUT.write_text(document_html(),encoding='utf-8')
    (BUILD/'toc_entries.json').write_text(json.dumps(entries,ensure_ascii=False,indent=2),encoding='utf-8')
    print('html',OUT.stat().st_size,'entries',len(entries),'H1',sum(e['level']==1 for e in entries),'H2',sum(e['level']==2 for e in entries),'tables',len(doc.tables))
