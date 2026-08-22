from docx import Document

doc=Document('Slide_Content_Chapter1_Chapter2.docx')

# The first number in each group remains as the slide heading; all later slide
# headings are removed so their figures and insights continue on the same slide.
groups={
 3:([4],'1.1.1 Global fertilizer market overview'),
 5:([6],'1.1.1 Global market volatility'),
 7:([8],'1.1.1 Product structure and sustainability transition'),
 9:([10],'1.1.1 Global organic fertilizer opportunity'),
 11:([12],'1.1.2 Vietnam fertilizer market overview'),
 13:([14],'1.1.2 Vietnam market structure and exports'),
 15:([16],'1.2.1 Agricultural export compliance challenge'),
 18:([19],'1.2.2 Vietnam organic fertilizer opportunity and demand drivers'),
 22:([23],'1.4 Company overview and brand identity'),
 24:([25],'1.4.3 Vision, mission, values and legal foundation'),
 29:([30],'2.2–2.3 Market trends and opportunity for GreenRoots'),
 31:([32],'2.4–2.5 Value proposition and customer segmentation'),
 36:([37],'2.7.1.1 B2C profile: gender and age'),
 38:([39],'2.7.1.1 B2C profile: occupation and location'),
 40:([41],'2.7.1.1 B2C usage: crops and organic-fertilizer use'),
 42:([43],'2.7.1.1 B2C buying journey: information and purchase channels'),
 44:([45],'2.7.1.1 B2C spending and perceived benefits'),
 46:([47],'2.7.1.1 B2C barriers and purchase factors'),
 48:([49],'2.7.1.1 B2C price and promotion preferences'),
 50:([51],'2.7.1.1 B2C support and willingness to try'),
 52:([53],'2.7.1.1 B2C GreenRoots evaluation: first impression and packaging'),
 54:([55],'2.7.1.1 B2C GreenRoots evaluation: interest and purchase intent'),
 57:([58],'2.7.1.2 B2B profile: organization type and region'),
 59:([60],'2.7.1.2 B2B profile: farm and dealer scale'),
 61:([62],'2.7.1.2 B2B usage: crop segment and fertilizer mix'),
 63:([64],'2.7.1.2 B2B usage: organic adoption and information sources'),
 65:([66],'2.7.1.2 B2B purchasing: supply source and monthly spend'),
 67:([68],'2.7.1.2 B2B evaluation: benefits and barriers'),
 69:([70],'2.7.1.2 B2B supplier selection and cooperation criteria'),
 71:([72],'2.7.1.2 B2B technical support and product trial'),
 73:([74],'2.7.1.2 B2B purchase quantity and price preference'),
 75:([76],'2.7.1.2 B2B incentives and after-sales support'),
 77:([78],'2.7.1.2 B2B GreenRoots evaluation: first impression and need fit'),
 79:([80],'2.7.1.2 B2B GreenRoots evaluation: future intention and price'),
 82:([83],'2.7.2–2.8 Customer segmentation strategy and value proposition'),
}

paras=list(doc.paragraphs)
heads={}
for p in paras:
    if p.text.startswith('Slide '):
        try: heads[int(p.text.split(' — ',1)[0].split()[1])]=p
        except (ValueError,IndexError): pass
for keep,(remove,title) in groups.items():
    heads[keep].text=f'Slide {keep} — {title}'
    for n in remove:
        p=heads[n]
        p._element.getparent().remove(p._element)

# Correct the matrix title and renumber the consolidated sequence without gaps.
for p in doc.paragraphs:
    if p.text.startswith('Slide 81 —'):
        p.text='Slide 81 — 2.7.3 Customer Value Matrix'
number=1
for p in doc.paragraphs:
    if p.text.startswith('Slide '):
        title=p.text.split(' — ',1)[1]
        p.text=f'Slide {number} — {title}'
        number+=1

doc.save('Slide_Content_Chapter1_Chapter2_Consolidated.docx')
