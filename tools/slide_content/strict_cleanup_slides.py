from io import BytesIO
import re
from docx import Document
from docx.shared import Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH

doc=Document('Slide_Content_Chapter1_Chapter2_Consolidated.docx')

def slide_heads():
    out={}
    for p in doc.paragraphs:
        if p.text.startswith('Slide '):
            try: out[int(p.text.split(' — ',1)[0].split()[1])]=p
            except (ValueError,IndexError): pass
    return out
heads=slide_heads()
renames={
 32:'2.7.1.1 B2C: willingness to try and first impression',
 33:'2.7.1.1 B2C: packaging attractiveness and product interest',
 34:'2.7.1.1 B2C: GreenRoots purchase intention',
 35:'2.7.1.1 B2C: GreenRoots price preference',
 36:'2.7.1.2 B2B: operating region and farm scale',
 37:'2.7.1.2 B2B: dealer scale and crop segments',
 38:'2.7.1.2 B2B: fertilizer portfolio and organic adoption',
 39:'2.7.1.2 B2B: brand information and supply sources',
 40:'2.7.1.2 B2B: monthly spend and organic-fertilizer benefits',
 41:'2.7.1.2 B2B: usage barriers and supplier selection',
 42:'2.7.1.2 B2B: cooperation criteria and technical support',
 43:'2.7.1.2 B2B: product trial and purchase quantity',
 44:'2.7.1.2 B2B: price and discount preferences',
 45:'2.7.1.2 B2B: after-sales support and first impression',
 46:'2.7.1.2 B2B: need fit and future purchase intention',
 47:'2.7.1.2 B2B: GreenRoots price preference',
}
for n,title in renames.items():
    heads[n].text=f'Slide {n} — {title}'

# Insert the missing B2B transition ahead of Figure 2.27, preventing B2C price
# data and B2B organization data from sharing a heading.
target=next(p for p in doc.paragraphs if p.text.startswith('Figure 2.27.'))
new=doc.add_paragraph('Slide 35 — 2.7.1.2 B2B: organization type','Heading 1')
target._p.addprevious(new._p)

# Insert the customer value matrix that was inadvertently left out by the prior grouping.
matrix_target=next(p for p in doc.paragraphs if p.text.startswith('Slide 48 '))
matrix_head=doc.add_paragraph('Slide 48 — 2.7.3 Customer Value Matrix','Heading 1')
matrix_caption=doc.add_paragraph('Figure 2.52. GreenRoots Customer Value Matrix (Compiled by the Research Team, 2026)','Heading 3')
matrix_pic=doc.add_paragraph(); matrix_pic.alignment=WD_ALIGN_PARAGRAPH.CENTER
src=Document('Scripts.docx'); sp=src.paragraphs[402]
rid=re.search(r'r:embed="(rId\d+)"',sp._p.xml).group(1)
matrix_pic.add_run().add_picture(BytesIO(src.part.related_parts[rid].blob),width=Inches(5.55))
matrix_note=doc.add_paragraph('Priority: focus near-term resources on B2C customers aged 25–44 and B2B farms, agents and cooperatives; build youth awareness through social media for long-term growth.')
for p in [matrix_head,matrix_caption,matrix_pic,matrix_note]: matrix_target._p.addprevious(p._p)

# Remove numeric source headings that merely repeat the hierarchy already encoded in the slide titles.
for p in list(doc.paragraphs):
    t=' '.join(p.text.split())
    if p.style.name=='Heading 2' and re.match(r'^[12]\.',t):
        p._element.getparent().remove(p._element)
    elif t in {'2.1.3. Market Opportunity','GreenRoots Project Summary'}:
        p._element.getparent().remove(p._element)

# Re-number after the newly inserted transition and matrix slides.
n=1
for p in doc.paragraphs:
    if p.text.startswith('Slide '):
        title=p.text.split(' — ',1)[1]
        p.text=f'Slide {n} — {title}'
        n+=1
doc.save('Slide_Content_Chapter1_Chapter2_Clean.docx')
