from copy import deepcopy
from docx import Document
from docx.oxml import OxmlElement

src = Document('Scripts.docx')
paras = src.paragraphs
def txt(p): return ' '.join(p.text.split())
end = next(i for i,p in enumerate(paras) if txt(p).startswith('II. Market Analysis'))
def clone(p, text=None):
    q=deepcopy(p._p)
    if text is not None:
        for c in list(q):
            if c.tag.endswith('}r') or c.tag.endswith('}hyperlink'): q.remove(c)
        r=OxmlElement('w:r'); t=OxmlElement('w:t'); t.text=text; r.append(t); q.append(r)
    return q
def image(p): return 'graphic' in p._p.xml or 'pict' in p._p.xml
def level(t):
    if t.startswith(('1.1.1','1.2.1.1','1.2.1.2','1.2.2.1','1.2.2.2','1.4.1','1.4.2','1.4.3')): return 3
    if t.startswith(('1.1 ','1.2 ','1.3 ','1.4 ')): return 2
    return 0
groups=[(1,6,'1.1 PROJECT BACKGROUND — GLOBAL CONTEXT'),(7,12,'1.1.1 GLOBAL MARKET VOLATILITY'),(13,24,'1.1.1 PRODUCT STRUCTURE AND SUSTAINABILITY TRANSITION'),(25,42,'1.1.2 VIETNAM FERTILIZER MARKET'),(43,52,'1.2.1.1 AGRICULTURAL EXPORT COMPLIANCE CHALLENGE'),(53,65,'1.2.1.2 ENVIRONMENTAL ISSUES FROM CHEMICAL FERTILIZERS'),(66,81,'1.2.2.1 TRENDS IN VIETNAM ORGANIC FERTILIZER MARKET'),(82,90,'1.2.2.2 GOVERNMENT POLICIES AND DEVELOPMENT STRATEGIES'),(91,95,'1.3 BUSINESS MOTIVATION AND PROJECT RATIONALE'),(96,110,'1.4 COMPANY INTRODUCTION AND BRAND IDENTITY'),(111,131,'1.4.3 VISION, MISSION, VALUES AND LEGAL REQUIREMENTS')]
body=src._body._element
for c in list(body):
    if c.tag.endswith('}p') or c.tag.endswith('}tbl'): body.remove(c)
out=[clone(paras[0],'CHAPTER I — INTRODUCTION'),clone(paras[0],'SLIDE 1 — COVER'),clone(paras[0],'GREENROOTS — Nurturing from the Roots Creating a Greener Future'),clone(paras[0],'GreenRoots Organic Agriculture Joint Stock Company'),clone(paras[0],'Organic Fertilizer & Sustainable Agriculture Solutions')]
for n,(a,b,title) in enumerate(groups,2):
    out.append(clone(paras[0],f'SLIDE {n} — {title}'))
    for i in range(a,b+1):
        p=paras[i]; t=txt(p)
        if not t and not image(p): continue
        if level(t) in (2,3): out.append(clone(p,t.upper() if level(t)==2 else t))
        elif image(p): out.extend([clone(paras[0],'VISUAL FROM SCRIPTS.DOCX — place near the related content'),deepcopy(p._p)])
        else: out.append(deepcopy(p._p))
for p in out: body.insert(len(body)-1,p)
src.save('Slide_Content_Chapter1_From_Scripts.docx')
print('created',len(out),'blocks')
