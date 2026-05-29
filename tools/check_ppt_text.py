from pathlib import Path
from pptx import Presentation
p = Path.home() / 'Desktop' / '基于Django的大学智能排课算法与系统开发_本科答辩PPT.pptx'
prs = Presentation(p)
for i, slide in enumerate(prs.slides, start=1):
    if i > 3: break
    texts=[]
    for shape in slide.shapes:
        if hasattr(shape, 'text') and shape.text.strip():
            texts.append(shape.text.strip().replace('\n',' | '))
    print('SLIDE', i)
    for t in texts[:5]: print(t)
