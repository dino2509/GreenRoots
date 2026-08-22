from copy import deepcopy
from io import BytesIO
import re
from docx import Document
from docx.shared import Pt, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn

source=Document('Scripts.docx')
src=source.paragraphs
imgparas={1:src[4],2:src[9],3:src[20],4:src[28],5:src[35],6:src[107]}
def get_image_bytes(paragraph):
    match=re.search(r'r:embed="(rId\d+)"', paragraph._p.xml)
    return source.part.related_parts[match.group(1)].blob
imgs={k:get_image_bytes(v) for k,v in imgparas.items()}
doc=Document()
body=doc._body._element
for c in list(body):
    if c.tag.endswith('}p') or c.tag.endswith('}tbl'): body.remove(c)

for section in doc.sections:
    section.top_margin=Inches(.7); section.bottom_margin=Inches(.7); section.left_margin=Inches(.8); section.right_margin=Inches(.8)
styles=doc.styles
for name,size,color in [('Normal',11,'222222'),('Title',22,'1B5E20'),('Heading 1',16,'1B5E20'),('Heading 2',13,'2E7D32'),('Heading 3',11,'4E342E')]:
    s=styles[name]; s.font.name='Aptos'; s._element.rPr.rFonts.set(qn('w:ascii'),'Aptos'); s._element.rPr.rFonts.set(qn('w:hAnsi'),'Aptos'); s.font.size=Pt(size); s.font.color.rgb=__import__('docx').shared.RGBColor.from_string(color)
    s.paragraph_format.space_before=Pt(7); s.paragraph_format.space_after=Pt(5); s.paragraph_format.line_spacing=1.12
styles['Title'].font.bold=True; styles['Heading 1'].font.bold=True; styles['Heading 2'].font.bold=True; styles['Heading 3'].font.bold=True

def p(text='',style='Normal',bullet=False):
    x=doc.add_paragraph(style='Heading 3' if bullet else style)
    if bullet:
        x.paragraph_format.left_indent=Inches(.22)
        x.paragraph_format.first_line_indent=Inches(0)
    x.add_run(text)
    return x
def slide(n,title,section=None):
    p(f'Slide {n} — {title}','Heading 1')
    if section: p(section,'Heading 2')
def image(n,caption):
    p(caption,'Heading 3')
    pic=doc.add_paragraph(); pic.alignment=WD_ALIGN_PARAGRAPH.CENTER
    pic.add_run().add_picture(BytesIO(imgs[n]), width=Inches(5.8))

p('Chapter I — Introduction','Title')
slide(1,'Cover')
p('GREENROOTS','Title').alignment=WD_ALIGN_PARAGRAPH.CENTER
p('Nurturing from the Roots – Creating a Greener Future').alignment=WD_ALIGN_PARAGRAPH.CENTER
p('GreenRoots Organic Agriculture Joint Stock Company').alignment=WD_ALIGN_PARAGRAPH.CENTER

slide(2,'Project background','1.1 Project Background')
p('Fertilizers are essential to food security and agricultural productivity.')
p('The market is growing, but its dependence on energy, raw materials and global supply chains creates volatility.')
p('This context strengthens the need for resilient and sustainable fertilizer solutions.')

slide(3,'Global fertilizer market overview','1.1.1 Global Fertilizer Market Overview')
p('Global fertilizer market: USD 227.0 billion in 2025 → USD 283.6 billion in 2033.')
p('Projected CAGR: approximately 2.7% during 2026–2033.')
p('Key growth drivers:', 'Heading 3')
for t in ['Global population growth','Increasing demand for food and protein-rich diets','Need to raise output from limited arable land']: p(t,bullet=True)

slide(4,'Global market size by type','1.1.1 Global Fertilizer Market Overview')
image(1,'Figure 1.1. Global Fertilizers Market Size by Type, 2023–2033 (USD Billion)')
p('Asia-Pacific accounted for approximately 48.1% of global fertilizer revenue in 2025.')
p('The region is supported by commercial agriculture, high cropping intensity, and large markets such as China and India.')

slide(5,'Global market volatility','1.1.1 Global Fertilizer Market Overview')
p('Fertilizer markets are exposed to raw-material costs, energy prices and supply-chain disruptions.')
p('The World Bank fertilizer price index rose by more than 12% in Q1 2026 and reached its highest level since October 2022 in April 2026.')
p('Shipping disruptions around the Strait of Hormuz affected urea, sulfur and ammonia flows.')

slide(6,'Fertilizer price outlook','1.1.1 Global Fertilizer Market Overview')
image(2,'Figure 1.2. Fertilizer price index, historical and forecasts')
p('2026 forecast: energy prices +24%; fertilizer prices +31%; urea prices +60%.')
p('Natural gas is a key feedstock for nitrogen fertilizers, linking fertilizer costs directly to energy markets.')

slide(7,'Conventional fertilizers','1.1.1 Global Fertilizer Market: Product Structure and Sustainability Transition')
p('Conventional mineral fertilizers remain dominant: nitrogen, phosphate and potash supply the core nutrients N, P and K.')
p('Nitrogen fertilizers accounted for more than 38% of global fertilizer revenue in 2025.')
p('Their advantage is cost-effectiveness and rapid support for staple-crop productivity.')

slide(8,'Why the market is transitioning','1.1.1 Global Fertilizer Market: Product Structure and Sustainability Transition')
p('Long-term excessive synthetic-fertilizer use is linked to soil degradation, water pollution, biodiversity loss and greenhouse-gas emissions.')
p('Farmers, agribusinesses and governments are seeking to improve soil health and reduce chemical dependency.')
p('Organic and bio-based fertilizers are an important part of this transition.')

slide(9,'Global organic fertilizer opportunity','1.1.1 Global Fertilizer Market: Product Structure and Sustainability Transition')
image(3,'Figure 1.3. Global Organic Fertilizers Market Size by Product, 2023–2033 (USD Billion)')
p('Global organic fertilizer market: USD 13.2 billion in 2025 → USD 29.3 billion in 2033; CAGR 10.6%.')
p('Organic fertilizers support soil structure, microbial activity and nutrient availability.')

slide(10,'Organic product segments','1.1.1 Global Fertilizer Market: Product Structure and Sustainability Transition')
p('Animal-based fertilizers were the largest segment, representing approximately 54.0% of organic fertilizer revenue in 2025.')
p('Examples: manure, bone meal and blood meal.')
p('Micronutrient fertilizers are also growing quickly, with projected CAGR of approximately 6.6% from 2026 to 2033.')

slide(11,'Vietnam fertilizer market overview','1.1.2 Overview of Vietnam’s Fertilizer Market')
p('Vietnam fertilizer market: USD 3.85 billion in 2026 → USD 4.57 billion in 2031; CAGR 3.50%.')
p('Growth is supported by agricultural modernization, specialty fertilizers, precision fertigation and high-value crops.')
p('The market is gradually shifting toward organic, microbial and specialty fertilizer solutions.')

slide(12,'Vietnam fertilizer market size','1.1.2 Overview of Vietnam’s Fertilizer Market')
image(4,'Figure 1.4. Vietnam Fertilizers Market Size and Share')
p('Domestic fertilizer consumption is approximately 11 million tonnes per year.')
p('Inorganic fertilizers account for around 90% of consumption.')

slide(13,'Vietnam market structure','1.1.2 Overview of Vietnam’s Fertilizer Market')
p('Chemical fertilizers remain dominant, especially NPK, urea and DAP.')
p('Vietnam has approximately 1,000 producers and annual production capacity above 11 million tonnes in earlier estimates.')
p('Major companies include PVFCCo – Phu My Fertilizer, PVCFC – Ca Mau Fertilizer and Binh Dien Fertilizer.')
p('Urea is relatively concentrated; NPK and organic fertilizers are more competitive.')

slide(14,'Fertilizer exports','1.1.2 Overview of Vietnam’s Fertilizer Market')
image(5,'Figure 1.5. Fertilizer export figures for 2025')
p('Vietnam exported more than 1.97 million tonnes of fertilizer in 2025, worth approximately USD 844.97 million.')
p('Main destinations included Cambodia, the Philippines, Malaysia, South Korea and Myanmar.')

slide(15,'Problem identification','1.2 Market Opportunities and Problem Identification')
p('Vietnamese agricultural exports face stricter requirements for pesticide residues, food safety and traceability.')
p('2024 monitoring data: 15/47 Vietnamese passion-fruit samples were non-compliant with EU MRLs; 1/9 dragon-fruit samples were non-compliant.')
p('Non-compliance can result in rejected shipments, higher testing costs, delays and reduced buyer confidence.')

slide(16,'Export compliance: implication for GreenRoots','1.2.1.1 Challenges in Agricultural Exports')
p('More sustainable production systems can reduce unnecessary reliance on synthetic chemical inputs.')
p('Organic fertilizers, biofertilizers and biological crop-protection solutions can support soil health, safer production and better traceability.')
p('This is a strategic opportunity for GreenRoots in export-oriented agriculture.')

slide(17,'Environmental issues from chemical fertilizers','1.2.1.2 Environmental Issues from Chemical Fertilizers')
p('Around 200 million tonnes of reactive nitrogen are lost to the environment each year.')
p('About 50% of nitrogen fertilizer applied to farmland ultimately becomes pollution.')
for t in ['Soil degradation and acidification','Water pollution and eutrophication','Biodiversity loss','N₂O emissions: approximately 300× more potent than CO₂','Economic losses estimated at about USD 200 billion annually']: p(t,bullet=True)

slide(18,'Organic fertilizer market opportunity','1.2.2 Market Opportunities')
p('Vietnam organic fertilizer market: USD 43.9 million in 2025 → USD 102.7 million in 2034; CAGR 9.90%.')
p('This growth is substantially higher than the 3.50% projected annual growth of Vietnam’s overall fertilizer market.')
p('By January 2026, organic fertilizer products represented approximately 27% of fertilizer products authorized for circulation.')

slide(19,'Circular agriculture and demand drivers','1.2.2.1 Trends in Vietnam’s Organic Fertilizer Market')
p('Vietnam generates more than 280 million tonnes of organic waste annually from crop production, livestock and aquaculture.')
for t in ['Certified organic agriculture','Demand for clean and sustainably produced food','Residue-control and traceability requirements','High-value crops, greenhouse farming and precision agriculture','Soil-health awareness and long-term farm productivity']: p(t,bullet=True)

slide(20,'Government policies and development strategies','1.2.2.2 Government Policies and Development Strategies')
for t in ['Expand authorized organic fertilizer products','Develop qualified organic fertilizer capacity toward approximately 5 million tonnes/year','Reuse agricultural organic waste as feedstock','Support microbial fertilizers and biotechnology','Promote low-emission agriculture and sustainable export value chains']: p(t,bullet=True)
p('By mid-2025, Vietnam had about 161 specialized organic-fertilizer factories with total capacity around 4.7 million tonnes/year.')

slide(21,'Business motivation and rationale','1.3 Business Motivation and Project Rationale')
p('Challenge: export-quality pressure, chemical residues, soil and water impacts, and volatile fertilizer/energy prices.')
p('Opportunity: rising demand for clean food, organic products and environmentally responsible production.')
p('GreenRoots offers organic and microbial fertilizer solutions to improve soil quality and support safer agriculture.')

slide(22,'Company overview','1.4 Company Introduction and Brand Identity')
p('Company: GreenRoots Organic Agriculture Joint Stock Company.')
p('Activities: organic and microbial fertilizer production and distribution; green-agriculture solutions; technical consulting; urban-agriculture R&D.')
p('Industry code: 20120 – Manufacture of fertilizers and nitrogen compounds.')
p('Production facility: Thang Long II Industrial Park, Hung Yen. Head office: Hanoi.')

slide(23,'Brand identity','1.4.1 Company Overview')
image(6,'GreenRoots logo — visual from Scripts.docx (not numbered as a figure in Report_ENG)')
p('“Green” represents nature, safety and sustainable agriculture. “Roots” represents soil health, natural nourishment and long-term growth.')
p('Brand message: “Nurturing from the Roots Creating a Greener Future.”')

slide(24,'Vision, mission and core values','1.4.3 Vision, Mission, Core Values and Legal Requirements')
p('Vision: become a trusted organic fertilizer brand in Vietnam within 5 years and one of the leading brands within 10 years.')
p('Mission: improve productivity while protecting soil quality, human health and the environment.')
for t in ['Sustainable Development','Quality','Transparency','Innovation','Dedication','Social Responsibility','Collaboration']: p(t,bullet=True)

slide(25,'Legal foundation and Chapter I conclusion','1.4.3 Vision, Mission, Core Values and Legal Requirements')
for t in ['Enterprise registration certificate','Tax and electronic-invoice registration','Environmental license','Intellectual-property registration','Fire prevention and fighting certification']: p(t,bullet=True)
p('GreenRoots is positioned at the intersection of sustainable agriculture, international food-safety requirements and Vietnam’s growing organic fertilizer market.')

# Chapter II: keep every survey/chart visual together with the insight that follows it.
report=Document('Report_ENG.docx')
fig2=[x.text.strip() for x in report.paragraphs if x.text.strip().startswith('Figure 2.')]
survey_start=next(i for i,x in enumerate(fig2) if 'Survey Sample Structure' in x)
survey_caps=[x for x in fig2[survey_start:] if not x.startswith('Figure 2.26.')]
def source_image(index,caption):
    match=re.search(r'r:embed="(rId\d+)"', source.paragraphs[index]._p.xml)
    blob=source.part.related_parts[match.group(1)].blob
    p(caption,'Heading 3')
    pic=doc.add_paragraph(); pic.alignment=WD_ALIGN_PARAGRAPH.CENTER
    pic.add_run().add_picture(BytesIO(blob), width=Inches(5.55))
def source_insight(index):
    for q in source.paragraphs[index+1:index+4]:
        t=' '.join(q.text.split())
        if t and 'graphic' not in q._p.xml:
            p(t); return

p('Chapter II — Market Analysis and Value Proposition','Title')
slide(26,'Market analysis overview','2.1 Current Situation of the Organic Fertilizer Market in Vietnam')
p('Chapter II analyses organic fertilizer supply and demand, customer needs, market opportunity, segmentation, survey results and GreenRoots’ value proposition.')

slide(27,'Organic fertilizer supply','2.1.1 Organic Fertilizer Supply')
source_image(143,fig2[0])
for t in ['More stable global raw-material conditions','Domestic feedstock from agricultural by-products and livestock waste','Government support through VAT policy','Expansion and product diversification by major producers']: p(t,bullet=True)

slide(28,'Organic fertilizer demand','2.1.2 Organic Fertilizer Demand')
source_image(153,fig2[1]); source_insight(153)
source_image(154,fig2[2]); source_insight(154)

slide(29,'Market trends and customer needs','2.2 Market Trends and Customer Needs')
for t in ['Sustainable agriculture and organic farming','Clean, safe food and soil health','Precision agriculture and greenhouse farming','High-value crops and stricter international standards']: p(t,bullet=True)
p('Implication: GreenRoots should be positioned as a sustainable, premium organic-fertilizer brand rather than competing mainly on price.')

slide(30,'Market opportunity for GreenRoots','2.3 Market Opportunity for GreenRoots')
p('Market problems: chemical dependency, soil degradation, pollution, fertilizer-price volatility, food-safety requirements and continued conventional-fertilizer habits.')
p('GreenRoots response: organic and microbial solutions that improve soil health, nutrient efficiency and sustainable production.')

slide(31,'Value proposition','2.4 Value Proposition')
p('“Providing safe, convenient, and sustainable organic fertilizer solutions that improve soil health and crop quality while reducing dependence on chemical inputs.”')
for t in ['Functional: soil fertility, nutrients and healthy crop growth','Environmental: less chemical dependency, organic-resource use and soil regeneration','Economic: productivity, compact logistics and premium-market opportunity']: p(t,bullet=True)

slide(32,'Customer segmentation','2.5 Customer Segmentation')
p('B2C: farmers, gardeners, households, urban-farming customers and small-scale growers.')
p('B2B: agricultural enterprises, cooperatives, organic farms, input stores, distributors and large-scale users.')
p('B2B offers larger-volume purchases and long-term partnership potential; B2C supports adoption and brand building.')

slide(33,'SWOT analysis','2.6 SWOT Analysis')
for t in ['Strengths: safe products, compact pellet design, green brand, technology and flexible workforce','Weaknesses: new brand, limited distribution, start-up financial pressure and limited historic data','Opportunities: organic-demand growth, policy support, digital channels and agricultural partnerships','Threats: established competitors, chemical-fertilizer habits, volatile inputs and climate/crop risks']: p(t,bullet=True)

slide(34,'Survey methodology','2.7 Customer Segmentation and Survey')
p('Survey period: 1–11 June 2026. Platform: Google Forms. Question type: closed-ended questions and a 5-point Likert scale.')
p('301 valid responses provide evidence on customer needs, purchasing behaviour, switching willingness and strategic direction.')
p('Survey content: demographic characteristics, organic-fertilizer awareness, usage behaviour, perceived benefits, willingness to switch, acceptable prices and supplier-selection criteria.')

# One visual + its interpretation per survey slide gives a continuous narrative without a text-only/image-only split.
survey_images=[273,280,282,284,286,289,291,293,295,297,301,303,306,308,310,312,314,325,327,329,331,334,340,342,344,346,348,351,353,355,358,360,363,365,368,370,372,374,376,379,381,383,385,387,389,391,402]
labels=['2.7 Survey sample','2.7.1.1 B2C — Personal information','2.7.1.1 B2C — Personal information','2.7.1.1 B2C — Personal information','2.7.1.1 B2C — Personal information','2.7.1.1 B2C — Usage behaviour','2.7.1.1 B2C — Usage behaviour','2.7.1.1 B2C — Usage behaviour','2.7.1.1 B2C — Usage behaviour','2.7.1.1 B2C — Usage behaviour','2.7.1.1 B2C — Organic-fertilizer evaluation','2.7.1.1 B2C — Organic-fertilizer evaluation','2.7.1.1 B2C — Future demand','2.7.1.1 B2C — Future demand','2.7.1.1 B2C — Future demand','2.7.1.1 B2C — Future demand','2.7.1.1 B2C — Future demand','2.7.1.1 B2C — GreenRoots evaluation','2.7.1.1 B2C — GreenRoots evaluation','2.7.1.1 B2C — GreenRoots evaluation','2.7.1.1 B2C — GreenRoots evaluation','2.7.1.1 B2C — GreenRoots evaluation','2.7.1.2 B2B — Organization profile','2.7.1.2 B2B — Organization profile','2.7.1.2 B2B — Organization profile','2.7.1.2 B2B — Organization profile','2.7.1.2 B2B — Organization profile','2.7.1.2 B2B — Usage behaviour','2.7.1.2 B2B — Usage behaviour','2.7.1.2 B2B — Usage behaviour','2.7.1.2 B2B — Usage behaviour','2.7.1.2 B2B — Usage behaviour','2.7.1.2 B2B — Organic-fertilizer evaluation','2.7.1.2 B2B — Organic-fertilizer evaluation','2.7.1.2 B2B — Supplier requirements','2.7.1.2 B2B — Supplier requirements','2.7.1.2 B2B — Supplier requirements','2.7.1.2 B2B — Supplier requirements','2.7.1.2 B2B — Supplier requirements','2.7.1.2 B2B — Supplier requirements','2.7.1.2 B2B — Supplier requirements','2.7.1.2 B2B — Supplier requirements','2.7.1.2 B2B — GreenRoots evaluation','2.7.1.2 B2B — GreenRoots evaluation','2.7.1.2 B2B — GreenRoots evaluation','2.7.1.2 B2B — GreenRoots evaluation','2.7.1.2 B2B — GreenRoots evaluation','2.7.3 Customer Value Matrix']
for i,(image_index,label) in enumerate(zip(survey_images,labels),35):
    slide(i,label,label)
    source_image(image_index,survey_caps[i-35])
    source_insight(image_index)

slide(82,'Customer segmentation strategy','2.7.2 Customer Segmentation')
p('Primary B2C target: adults aged 25–44 with practical gardening needs and stable incomes.')
p('B2B target: agents, farms and cooperatives with high purchase value but stricter quality, certification and supply expectations.')
p('Strategy: prioritize B2C middle-aged customers and B2B for near-term revenue; build youth awareness through social media for long-term growth.')

slide(83,'GreenRoots value proposition in practice','2.8 Value Proposition')
for t in ['Support root development, flowering, fruit setting and export-value improvement','Improve soil porosity, moisture retention and beneficial microorganisms','Apply microbial technology, fermentation and slow-release solutions','Use data and AI concepts to support precise crop, soil and climate decisions']: p(t,bullet=True)

doc.save('Slide_Content_Chapter1_Chapter2.docx')
