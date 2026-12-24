# -*- coding: utf-8 -*-
# 通用综述讲义＋分题型题库排版：所有课程专用文字来自 project.json。
import json, re, sys
from pathlib import Path
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import layout as R

ROOT = Path(__file__).resolve().parent.parent
CONTENT = ROOT / 'content'
BUILD = ROOT / 'build'
BUILD.mkdir(exist_ok=True)
CFG = json.loads((ROOT / 'project.json').read_text(encoding='utf-8'))
C = CFG['cover']
P = CFG['parts']

# Semantic roles shared by the built-in question renderers.
R.LABELS[:0] = [
    ('【参考答案】', R.GREEN, 'green'),
    ('【解题思路】', R.ACC, None),
    ('【通用答题模板】', R.ACC, None),
    ('【画图步骤】', R.GREY, None),
    ('【判分点】', R.ORANGE, 'orange'),
]

def J(name):
    return json.loads((CONTENT / name).read_text(encoding='utf-8'))

class ReviewBook(R.Book):
    def __init__(self):
        self.header_text=CFG['metadata']['docx_header']
        super().__init__()

    def inline(self, p, text, size=10.5, ea=R.BODY_EA, color=None, bold=False, bold_ea=R.HEAD_EA, bold_color=None):
        runs=[]
        for i,seg in enumerate(re.split(r'\*\*', text or '')):
            if not seg: continue
            parts=re.split(r'(?<!_)_([A-Za-z][A-Za-z0-9]*)', seg)
            for j,ss in enumerate(parts):
                if not ss: continue
                r=p.add_run(ss)
                if i % 2 == 1:
                    R.set_font(r, ea=bold_ea, size=size, bold=True, color=bold_color if bold_color is not None else R.NAVY)
                else:
                    R.set_font(r, ea=ea, size=size, bold=bold, color=color)
                if j % 2 == 1: r.font.subscript=True
                runs.append(r)
        return runs

    def para(self, text, first=0.74, left=0.0, line=1.5, after=3, before=0, align=WD_ALIGN_PARAGRAPH.JUSTIFY, color=None, size=10.5, tint=None):
        p=self.d.add_paragraph()
        R.spacing(p, align=align, left=left, first=first, line=line, after=after, before=before)
        role=R.role_of(text) if color is None else None
        runs=self.inline(p,text,color=(role[1] if role else color),size=size)
        tk=tint if tint else (role[2] if role else None)
        if tk:
            for rr in runs: R.run_shade(rr,R.TINT[tk])
        self.stats['par']+=1
        return p

    def bullet(self, text, left=0.95, after=2):
        p=self.d.add_paragraph()
        R.spacing(p,align=WD_ALIGN_PARAGRAPH.JUSTIFY,left=left,hanging=0.42,line=1.4,after=after)
        r=p.add_run('· '); R.set_font(r,ea=R.HEAD_EA,size=10.5,bold=True,color=R.ACC)
        role=R.role_of(text)
        runs=self.inline(p,text,color=(role[1] if role else None))
        if role and role[2]:
            for rr in runs: R.run_shade(rr,R.TINT[role[2]])
        self.stats['par']+=1
        return p

    def qhead(self, n, text):
        p=self.d.add_paragraph()
        R.spacing(p,align=WD_ALIGN_PARAGRAPH.JUSTIFY,left=0.75,hanging=0.75,line=1.45,after=2,before=3,keep=True)
        self.inline(p,f'{n}. {text}',size=10.5,ea=R.HEAD_EA,color=R.NAVY,bold=True)
        self.stats['par']+=1
        return p

    def opt(self, letter, text):
        p=self.d.add_paragraph()
        R.spacing(p,align=WD_ALIGN_PARAGRAPH.LEFT,left=1.15,first=0,line=1.42,after=1.5,keep=False)
        self.inline(p,f'{letter}. {text}')
        self.stats['par']+=1
        return p

    def step(self, text):
        p=self.d.add_paragraph()
        R.spacing(p,align=WD_ALIGN_PARAGRAPH.JUSTIFY,left=0.76,first=0,line=1.46,after=1.5)
        self.inline(p,text)
        self.stats['par']+=1
        return p

    def tinted(self,text,color=None,tint=None,keep=False,left=0.0):
        p=self.d.add_paragraph()
        R.spacing(p,align=WD_ALIGN_PARAGRAPH.JUSTIFY,left=left,first=0.74 if left==0 else 0,line=1.46,after=3,before=1,keep=keep)
        runs=self.inline(p,text,color=color)
        if tint:
            for rr in runs: R.run_shade(rr,R.TINT[tint])
        self.stats['par']+=1
        return p

def cover(bk):
    d=bk.d; c=C
    for _ in range(3):
        p=d.add_paragraph(); R.spacing(p,after=0,line=1.1); R.set_font(p.add_run(' '),size=12)
    p=d.add_paragraph(); R.spacing(p,align=WD_ALIGN_PARAGRAPH.CENTER,after=12,line=1.2)
    R.set_font(p.add_run(c['top']),ea=R.NOTE_EA,size=11.5,color=R.GREY)
    p=d.add_paragraph(); R.spacing(p,align=WD_ALIGN_PARAGRAPH.CENTER,after=6,line=1.15)
    R.set_font(p.add_run(c['title']),ea=R.HEAD_EA,size=40,bold=True,color=R.NAVY)
    p=d.add_paragraph(); R.spacing(p,align=WD_ALIGN_PARAGRAPH.CENTER,after=14,line=1.2)
    R.set_font(p.add_run(c['subtitle']),ea=R.HEAD_EA,size=19,bold=True,color=R.ACC)
    p=d.add_paragraph(); R.spacing(p,align=WD_ALIGN_PARAGRAPH.CENTER,before=8,after=16,line=1.0); R.p_border(p,'bottom','1560B8',14,6)
    p=d.add_paragraph(); R.spacing(p,align=WD_ALIGN_PARAGRAPH.CENTER,after=30,line=1.5)
    R.set_font(p.add_run('　　'.join(c['types'])),ea=R.HEAD_EA,size=12,color=R.DARK)
    for txt in c['coverage']+[c['basis']]:
        p=d.add_paragraph(); R.spacing(p,align=WD_ALIGN_PARAGRAPH.CENTER,after=8,line=1.45); R.set_font(p.add_run(txt),ea=R.BODY_EA,size=10.5,color=R.GREY)
    for _ in range(3):
        p=d.add_paragraph(); R.spacing(p,after=0,line=1.2); R.set_font(p.add_run(' '),size=12)
    p=d.add_paragraph(); R.spacing(p,align=WD_ALIGN_PARAGRAPH.CENTER,after=8,line=1.3); R.p_border(p,'bottom','C9D6E4',6,8)
    p=d.add_paragraph(); R.spacing(p,align=WD_ALIGN_PARAGRAPH.CENTER,after=0,line=1.4)
    R.set_font(p.add_run(c['footer']),ea=R.NOTE_EA,size=10,color=R.GREY)
    bk.page_break()

def toc(bk):
    d=bk.d; p=d.add_paragraph(); R.spacing(p,align=WD_ALIGN_PARAGRAPH.CENTER,before=0,after=8,line=1.3)
    R.set_font(p.add_run('目　　录'),ea=R.HEAD_EA,size=21,bold=True,color=R.NAVY)
    p=d.add_paragraph(); R.spacing(p,line=1.0,after=12); R.p_border(p,'bottom','1560B8',10,4)
    p=d.add_paragraph(); R.spacing(p,line=1.5,after=10); R.add_toc_field(p)
    p=d.add_paragraph(); R.spacing(p,before=8,after=6,line=1.3,keep=True)
    R.set_font(p.add_run(CFG['overview_title']),ea=R.HEAD_EA,size=11,bold=True,color=R.NAVY)
    rows=CFG['overview_rows']
    bk.table(rows,widths=[2.4,10.6,3.6])

def part_terms(bk,d):
    bk.h1(P["terms"]['title'])
    bk.note(P["terms"]['note'])
    groups=P["terms"]['groups']
    for i,x in enumerate(d,1):
        for a,b,t in groups:
            if i==a: bk.h2(t)
        bk.qhead(i,x['term'])
        p=bk.para('【答案】'+x['a']); p.paragraph_format.keep_with_next=True
        bk.para('【辨析】'+x['tip'])

def part_choice(bk,single,multi):
    bk.h1(P["choice"]['title'])
    bk.note(P["choice"]['note'])
    bk.h2(P['choice']['single_title'])
    for i,x in enumerate(single,1):
        bk.qhead(i,x['q'])
        for j,o in enumerate(x['opts']): bk.opt('ABCD'[j],o)
        p=bk.para('【答案】'+x['ans']); p.paragraph_format.keep_with_next=True
        bk.para('【解析】'+x['exp'])
    bk.h2(P['choice']['multi_title'])
    for i,x in enumerate(multi,1):
        bk.qhead(i,x['q'])
        for j,o in enumerate(x['opts']): bk.opt('ABCD'[j],o)
        p=bk.para('【答案】'+x['ans']); p.paragraph_format.keep_with_next=True
        bk.para('【解析】'+x['exp'])

def part_fill(bk,d):
    bk.h1(P["fill"]['title'])
    bk.note(P["fill"]['note'])
    for i,x in enumerate(d,1):
        bk.qhead(i,x['q'])
        p=bk.para('【答案】'+x['ans']); p.paragraph_format.keep_with_next=True
        bk.para('【解析】'+x['exp'])

def part_short(bk,d):
    bk.h1(P["short"]['title'])
    bk.note(P["short"]['note'])
    groups=P["short"]['groups']
    for i,x in enumerate(d,1):
        for a,b,t in groups:
            if i==a: bk.h2(t)
        bk.qhead(i,x['q'])
        p=bk.tinted('【参考答案】',color=R.GREEN,tint='green',keep=True,left=0.75)
        for a in x['a']: bk.para(a)
        bk.tinted('【答题提示】'+x['tip'],color=R.ORANGE,tint='orange')

def part_essay(bk,d):
    bk.h1(P["essay"]['title'])
    bk.note(P["essay"]['note'])
    for i,x in enumerate(d,1):
        bk.qhead(i,x['q'])
        p=bk.tinted('【参考答案】',color=R.GREEN,tint='green',keep=True,left=0.75)
        for a in x['a']: bk.para(a)
        bk.tinted('【论述提示】'+x['tip'],color=R.ORANGE,tint='orange')

def part_calc(bk,d):
    bk.h1(P["calc"]['title'])
    bk.note(P["calc"]['note'])
    for i,x in enumerate(d,1):
        bk.qhead(i,x['q'])
        for f in x['formula']: bk.para('公式：'+f)
        p=bk.para('【解题步骤】',color=R.ACC); p.paragraph_format.keep_with_next=True
        for s in x['steps']: bk.step(s)
        p=bk.para('结果：'+x['answer']); p.paragraph_format.keep_with_next=True
        bk.para('【易错】'+x['tip'])

def part_synth(bk,d):
    bk.h1(P["synth"]['title'])
    bk.note(P["synth"]['note'])
    for i,x in enumerate(d,1):
        bk.qhead(i,x['q'])
        p=bk.para('【解题思路】',color=R.ACC); p.paragraph_format.keep_with_next=True
        for t in x['template']: bk.bullet(t)
        p=bk.tinted('【参考答案】',color=R.GREEN,tint='green',keep=True,left=0.75)
        for a in x['answer']: bk.para(a)
        bk.tinted('【易错提醒】'+x['tip'],color=R.ORANGE,tint='orange')

def part_tf(bk,d):
    bk.h1(P["tf"]['title'])
    bk.note(P["tf"]['note'])
    for i,(stmt,ok,why) in enumerate(d,1):
        bk.qhead(i,stmt)
        p=bk.para('【答案】'+('√　正确' if ok else '×　错误')); p.paragraph_format.keep_with_next=True
        bk.para('【解析】'+why)

def part_draw(bk,d):
    bk.h1(P["draw"]['title'])
    bk.note(P["draw"]['note'])
    for i,x in enumerate(d,1):
        bk.qhead(i,x['q'])
        p=bk.para('【画法】',color=R.ACC); p.paragraph_format.keep_with_next=True
        for t in x['draw']: bk.bullet(t)
        bk.para('结论：'+x['conclusion'])
        bk.para('【易错】'+x['tip'])

def strip_table_fills(doc):
    for t in doc.tables:
        for row in t.rows:
            for cell in row.cells:
                tcPr=cell._tc.get_or_add_tcPr()
                for old in tcPr.findall(qn('w:shd')): tcPr.remove(old)

def main():
    bk=ReviewBook(); cover(bk); toc(bk)
    for name in CFG['front_matter']:
        R.parse_generic(bk,R.read(str(CONTENT/name)))
    bk.h1(CFG['part_one_title'])
    bk.skip_break=True
    for name in CFG['chapters']:
        R.parse_generic(bk,R.read(str(CONTENT/(name+'.md'))))
    for name in CFG.get('topics',[]):
        R.parse_generic(bk,R.read(str(CONTENT/name)))
    part_terms(bk,J('q_terms.json'))
    part_choice(bk,J('q_single.json'),J('q_multi.json'))
    part_fill(bk,J('q_fill.json'))
    part_short(bk,J('q_short.json'))
    part_essay(bk,J('q_essay.json'))
    part_calc(bk,J('q_calc.json'))
    part_synth(bk,J('q_synth.json'))
    part_tf(bk,J('q_tf.json'))
    part_draw(bk,J('q_draw.json'))
    for name in CFG.get('appendix',[]):
        R.parse_generic(bk,R.read(str(CONTENT/name)))
    strip_table_fills(bk.d)
    md=CFG['metadata']; cp=bk.d.core_properties
    cp.title=md['docx_title']; cp.subject=md['docx_subject']; cp.author=md.get('docx_author','review-material-builder contributors'); cp.comments=md['docx_comments']
    st=bk.d.settings.element; uf=OxmlElement('w:updateFields'); uf.set(qn('w:val'),'true'); st.append(uf)
    compat=st.find(qn('w:compat'))
    if compat is None:
        compat=OxmlElement('w:compat'); st.append(compat)
    for cs_old in compat.findall(qn('w:compatSetting')): compat.remove(cs_old)
    cs=OxmlElement('w:compatSetting'); cs.set(qn('w:name'),'compatibilityMode'); cs.set(qn('w:uri'),'http://schemas.microsoft.com/office/word'); cs.set(qn('w:val'),'15'); compat.append(cs)
    out=BUILD/'book.docx'; bk.d.save(str(out))
    print('saved',out,'paragraphs',len(bk.d.paragraphs),'tables',len(bk.d.tables),'stats',bk.stats)

if __name__=='__main__': main()
