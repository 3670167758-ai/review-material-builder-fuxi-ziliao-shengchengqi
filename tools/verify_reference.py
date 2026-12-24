# -*- coding: utf-8 -*-
"""可选：核对独立生成的示例PDF与reference/参考成品是否逐页文本完全一致。"""
import os,sys
from pathlib import Path
HERE=Path(__file__).resolve().parent; ROOT=HERE.parent
for _p in (os.environ.get('RMB_PY_LIBS'), ROOT/'vendor'):
    if _p and Path(_p).is_dir(): sys.path.insert(0,str(_p))
from pypdf import PdfReader
import json
cfg=json.loads((ROOT/'project.json').read_text(encoding='utf-8'))
refs=list((ROOT/'reference').glob('reference-output.pdf'))
assert refs, 'reference/下没有参考成品PDF'
a=PdfReader(str(refs[0])); b=PdfReader(str(ROOT/'output'/(cfg['output_stem']+'.pdf')))
assert len(a.pages)==len(b.pages)
ta=[p.extract_text() or '' for p in a.pages]; tb=[p.extract_text() or '' for p in b.pages]
print('REFERENCE_PAGES',len(a.pages),'OUTPUT_PAGES',len(b.pages),'EXTRACTED_CHARS',sum(len(x) for x in tb))
if ta!=tb:
    first=next(i for i,(x,y) in enumerate(zip(ta,tb)) if x!=y)
    raise AssertionError('第%d页可提取文字与参考成品不同'%(first+1))
print('TEXT_IDENTICAL_TO_REFERENCE')