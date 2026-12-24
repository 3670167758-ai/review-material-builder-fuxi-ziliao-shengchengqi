# -*- coding: utf-8 -*-
"""发布前自动校验：目录、整题不拆、题型数据完整、PDF可提取。退出码0=通过。"""
import os,sys,re,json,hashlib,unicodedata
from pathlib import Path
HERE=Path(__file__).resolve().parent; ROOT=HERE.parent; BUILD=ROOT/'build'; CONTENT=ROOT/'content'
for _p in (os.environ.get('RMB_PY_LIBS'), ROOT/'vendor'):
    if _p and Path(_p).is_dir(): sys.path.insert(0,str(_p))
from pypdf import PdfReader
import render_html as B
CFG=B.CFG
pdf=ROOT/'output'/(CFG['output_stem']+'.pdf')
assert pdf.exists(), '先运行 run_all.py 生成 PDF：'+str(pdf)
r=PdfReader(str(pdf)); raw=[p.extract_text() or '' for p in r.pages]
norm=lambda s: re.sub(r'[^\u4e00-\u9fffA-Za-z0-9]','',unicodedata.normalize('NFKD',s or ''))
texts=[norm(s) for s in raw]
ent=json.loads((BUILD/'toc_entries.json').read_text(encoding='utf-8'))
toc_meta=json.loads((BUILD/'toc_pages.json').read_text(encoding='utf-8'))
pages=toc_meta['pages']
assert len(r.pages)==toc_meta['total'], '页数与导出版本不一致'
bad=[(p,e['title']) for e,p in zip(ent,pages) if norm(e['title']) not in texts[p-1]]
assert not bad, ('目录页码错位',bad[:3])
qhs=[b for b in B.all_blocks if b['cls']=='qhead' and re.match(r'^\d+\.',b['text'])]
miss=[b['text'][:35] for b in qhs if not any(norm(b['text']) in s for s in texts)]
assert not miss, ('题干跨页或不完整',miss[:5])
J=lambda f: json.loads((CONTENT/f).read_text(encoding='utf-8'))
counts={k:len(J('q_'+k+'.json')) for k in ['terms','single','multi','fill','short','essay','calc','synth','tf','draw']}
if (CONTENT/'q_tf.json').exists(): pass
assert len(qhs)==sum(counts.values()), ('题数不符',len(qhs),counts)
# 客观题：选项必须全部在答案与解析之前。
bounds=[i for i,b in enumerate(B.all_blocks) if b['tag']=='h1']
checked=0
for bidx,start in enumerate(bounds):
    title=B.all_blocks[start]['text']
    if not title.startswith('第三部分'): continue
    end=bounds[bidx+1] if bidx+1<len(bounds) else len(B.all_blocks)
    sub=B.all_blocks[start:end]; buf=[]
    for b in sub+[{'cls':'qhead','text':'999. __END__','tag':'div'}]:  # trailing sentinel flushes the final question
        if b['cls']=='qhead' and re.match(r'^\d+\.',b['text']):
            if buf:
                kinds=[x['cls'] for x in buf]; a=next((k for k,x in enumerate(buf) if x['text'].startswith('【答案】')),None)
                assert buf[0]['cls']=='qhead' and sum(k=='option' for k in kinds)==4 and a is not None and all(k=='option' for k in kinds[1:a]) and a==5 and len(kinds)>6, ('选项/答案顺序错误',buf[0]['text'][:25],kinds)
                checked+=1
            buf=[b]
        elif buf: buf.append(b)
assert checked==counts['single']+counts['multi'], ('客观题核对数量',checked)
repl=sum(t.count('\ufffd') for t in raw); assert repl==0
assert r.metadata.title==CFG['metadata']['title'], 'PDF元数据标题不符'
sha=hashlib.sha256(pdf.read_bytes()).hexdigest()
print('PAGES',len(r.pages)); print('TOC_OK',len(ent)); print('QUESTIONS_OK',len(qhs),counts); print('CHOICE_ORDER_OK',checked); print('REPLACEMENT_CHARS',repl); print('TITLE',r.metadata.title); print('SHA256',sha); print('VALIDATION_PASS')