from io import BytesIO
import re
from docx import Document
from docx.shared import Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH

doc=Document('Slide_Content.docx')
src=Document('Scripts.docx')
report=Document('Report_ENG.docx')

def add(text, style='Normal', item=False):
    p=doc.add_paragraph(style='Heading 3' if item else style)
    if item: p.paragraph_format.left_indent=Inches(.22)
    p.add_run(text)
    return p
def slide(title, section=None):
    n=sum(p.text.startswith('Slide ') for p in doc.paragraphs)+1
    add(f'Slide {n} — {title}','Heading 1')
    if section: add(section,'Heading 2')
def source_image(index, caption, width=5.45):
    para=src.paragraphs[index]
    match=re.search(r'r:embed="(rId\d+)"',para._p.xml)
    if not match: return
    blob=src.part.related_parts[match.group(1)].blob
    pic=doc.add_paragraph(); pic.alignment=WD_ALIGN_PARAGRAPH.CENTER
    pic.add_run().add_picture(BytesIO(blob),width=Inches(width))
    add(caption,'Heading 3')
def bullets(items):
    for x in items: add(x,item=True)

add('Chapter III — Management and Marketing','Title')
slide('Management and marketing overview','3.1–3.2 Business model and key activities')
add('GreenRoots operates through an integrated model: production, R&D, supply chain, sales, customer care, human resources and inventory management.')
bullets(['Factory management: production planning, quality control and equipment maintenance','R&D: improve formulas, test products and apply biotechnology','Supply chain: secure organic feedstock, packaging and logistics','Sales and customer care: technical advice, relationship management and after-sales support'])

slide('Key partners','3.3 Key Partners')
bullets(['Raw-material and factory partners secure feedstock, production technology and circular-agriculture capability','Media partners build credibility with farmers, farms and cooperatives','Insurance partners manage property, product-liability, cargo and employee risks','Pancake supports omnichannel sales, customer service, orders and data analysis','Best Express and GHTK provide nationwide delivery and COD services'])

slide('Organizational structure','3.4 Company Structure')
add('GreenRoots uses a flat structure in the first year to support quick decisions, direct communication and adaptability.')
source_image(578,'Figure 3.1. Organizational Structure of GreenRoots Company')
add('CEO → Production / Finance / Business divisions; Human Resources supports organization-wide capability building.')

slide('Main departments','3.4.2 Main Departments at GreenRoots')
bullets(['Production: procurement, machinery, R&D, production and quality control','Finance & Accounting: financial reporting, budgeting, tax and cost control','Trading: marketing, sales, logistics, market development and customer service','Human Resources: recruitment, training, compensation and benefits'])

slide('Human resource orientation','3.5 Human Resource Orientation')
bullets(['Recruit agriculture, biotechnology, marketing and supply-chain talent','Apply transparent, merit-based recruitment and clear employment contracts','Provide technical, sales, customer-service and management training','Use KPIs, fair compensation, insurance and welfare to retain talent'])

slide('Marketing mix — product','3.7.1 Product')
add('GreenRoots offers organic microbial fertilizer made from natural materials through treatment, fermentation and blending.')
bullets(['Core benefit: healthier soil and stable crop productivity','Actual product: compact, convenient fertilizer format','Augmented value: technical guidance, after-sales support and transparent information'])
source_image(716,'GreenRoots product and packaging visual from Scripts.docx (not numbered as a figure in Report_ENG)')

slide('Marketing mix — price','3.7.2 Price')
add('Pricing balances accessible entry for B2C customers with volume incentives and partnership terms for B2B buyers.')
source_image(744,'GreenRoots pricing visual from Scripts.docx (not numbered as a figure in Report_ENG)')
source_image(745,'GreenRoots pricing strategy visual from Scripts.docx (not numbered as a figure in Report_ENG)')

slide('Marketing mix — online distribution','3.7.3.1 Online Distribution Channels')
add('Online channels make product discovery, consultation and repeat purchase convenient for B2C customers.')
source_image(773,'Online distribution-channel visual from Scripts.docx (not numbered as a figure in Report_ENG)')
source_image(783,'Digital commerce visual from Scripts.docx (not numbered as a figure in Report_ENG)')

slide('Marketing mix — digital channel execution','3.7.3.1 Online Distribution Channels')
source_image(793,'Digital sales-channel visual from Scripts.docx (not numbered as a figure in Report_ENG)')
source_image(802,'Social-commerce visual from Scripts.docx (not numbered as a figure in Report_ENG)')
bullets(['Use e-commerce, social media and direct messaging to educate users and convert interest into purchase','Connect customer data, inventory and customer service across channels'])

slide('Marketing mix — direct distribution','3.7.3.2 Direct Distribution Channels')
source_image(844,'Direct distribution visual from Scripts.docx (not numbered as a figure in Report_ENG)')
source_image(851,'GreenRoots store visual from Scripts.docx (not numbered as a figure in Report_ENG)')
add('Direct channels include stores, dealers, farms, cooperatives and agricultural businesses requiring technical support.')

slide('Promotion and integrated communication','3.7.4 Promotion and 3.8 IMC Plan')
bullets(['Build awareness through educational content about soil, organic farming and crop quality','Use Facebook, TikTok, community activities, workshops and product demonstrations','Apply sales promotions, trial programs, bundles and seasonal incentives','Use PR to build trust with farmers, cooperatives and agricultural enterprises'])
source_image(895,'GreenRoots promotional visual from Scripts.docx (not numbered as a figure in Report_ENG)')
source_image(906,'GreenRoots communication visual from Scripts.docx (not numbered as a figure in Report_ENG)')

slide('People and service standards','3.7.5 People')
bullets(['Train staff in product knowledge and technical consultation','Use customer-service standards across hotline, website and social media','Measure performance through service quality, response speed and customer satisfaction'])

slide('R&D and production process','3.7.6.1–3.7.6.2 Process')
source_image(1070,'GreenRoots R&D process visual from Scripts.docx (not numbered as a figure in Report_ENG)')
source_image(1093,'GreenRoots production process visual from Scripts.docx (not numbered as a figure in Report_ENG)')
add('The process links product research, formula testing, production control and continuous improvement.')

slide('Quality control and sales process','3.7.6.3–3.7.6.4 Process')
source_image(1123,'GreenRoots quality-control process visual from Scripts.docx (not numbered as a figure in Report_ENG)')
source_image(1147,'GreenRoots B2C sales process visual from Scripts.docx (not numbered as a figure in Report_ENG)')
add('Dual-channel sales combines B2C convenience with B2B relationship selling and technical consultation.')

slide('Customer care, delivery and payment','3.7.6.5–3.7.6.7 Process')
source_image(1202,'GreenRoots customer-care process visual from Scripts.docx (not numbered as a figure in Report_ENG)')
source_image(1226,'GreenRoots delivery process visual from Scripts.docx (not numbered as a figure in Report_ENG)')
source_image(1243,'GreenRoots payment process visual from Scripts.docx (not numbered as a figure in Report_ENG)')

slide('Complaint handling and service commitment','3.7.6.8 Process')
source_image(1260,'GreenRoots complaint-handling process visual from Scripts.docx (not numbered as a figure in Report_ENG)')
bullets(['Respond quickly, verify issues, provide a solution and follow up','Use feedback to improve product quality, communication and customer trust'])

slide('Physical evidence — brand identity','3.7.7 Physical Evidence')
source_image(1288,'GreenRoots brand-identity visual from Scripts.docx (not numbered as a figure in Report_ENG)')
source_image(1310,'GreenRoots logo and brand-meaning visual from Scripts.docx (not numbered as a figure in Report_ENG)')

slide('Physical evidence — employee and product materials','3.7.7 Physical Evidence')
source_image(1340,'GreenRoots business-card visual from Scripts.docx (not numbered as a figure in Report_ENG)')
source_image(1350,'GreenRoots employee-ID visual from Scripts.docx (not numbered as a figure in Report_ENG)')
source_image(1357,'GreenRoots packaging visual from Scripts.docx (not numbered as a figure in Report_ENG)')

slide('Physical evidence — office and showroom','3.7.7 Physical Evidence')
source_image(1367,'GreenRoots office-space visual from Scripts.docx (not numbered as a figure in Report_ENG)')
source_image(1376,'GreenRoots showroom visual from Scripts.docx (not numbered as a figure in Report_ENG)')
source_image(1387,'GreenRoots office-layout visual from Scripts.docx (not numbered as a figure in Report_ENG)')

slide('Physical evidence — executive and meeting spaces','3.7.7 Physical Evidence')
source_image(1397,'GreenRoots executive-office visual from Scripts.docx (not numbered as a figure in Report_ENG)')
source_image(1404,'GreenRoots meeting-room visual from Scripts.docx (not numbered as a figure in Report_ENG)')
source_image(1413,'GreenRoots brochure visual from Scripts.docx (not numbered as a figure in Report_ENG)')

add('Chapter IV — Financial Analysis','Title')
slide('Initial investment','4.1 Initial Investment')
add('Total initial capital: VND 11 billion across production capacity, logistics, working capital, rent, showroom, office equipment, legal procedures and business platforms.')
bullets(['Production equipment: VND 5.56 billion','Transportation vehicles: VND 2.165 billion','Working capital: VND 1.619 billion','Prepaid rent: VND 1.08 billion'])

slide('Fixed-cost structure','4.2 Fixed Cost')
bullets(['Main components: rent, internet, depreciation and amortization, sanitation, maintenance, salaries and insurance','Fixed costs rise as the company moves from a four-month start-up period in 2026 to full operations','Salary and insurance are the largest fixed-cost component'])

slide('Facility and operating infrastructure','4.2.1–4.2.4 Fixed Costs')
bullets(['3,000 m² integrated factory and office site','Rent: VND 90 million/month in the initial period; annual escalation after lease renewal','Internet supports production control, sales platforms and internal management','Sanitation and maintenance protect product quality, safety and operational continuity'])

slide('Human-resource cost','4.2.6 Salary and Insurance Expense')
add('Salary and insurance expense rises with full-year operations and expansion of production and business teams.')
bullets(['2026: VND 2.666 billion for four months','2027: VND 8.335 billion','2030: VND 11.514 billion','Drivers: scale-up, annual salary increases, insurance and performance bonuses'])

slide('Variable costs','4.4 Variable Cost')
bullets(['Cost of goods sold: organic and microbial materials, biochemicals, packaging and auxiliary materials','Marketing investment supports brand awareness and market penetration','Electricity and water scale with manufacturing capacity and infrastructure use'])

slide('Revenue trajectory','4.6 Revenue')
bullets(['2026: VND 4.966 billion — market-entry phase','2027: VND 25.399 billion — full-year expansion','2028: VND 26.156 billion','2029: VND 29.393 billion','2030: VND 29.887 billion — mature phase'])

slide('Revenue mix','4.6 Revenue')
bullets(['B2B contributes approximately 61.8%–62.3% of revenue; B2C contributes 37.7%–38.2%','Distribution agents are the largest overall channel','Shopee leads B2C e-commerce','25 kg bags are the largest revenue SKU, followed by 5 kg and 1 kg formats'])

slide('Income statement and profitability','4.7.1 Financial Analysis')
bullets(['Revenue grows more than sixfold from 2026 to 2030','Gross margin remains approximately 33%–38%','EBITDA turns positive from 2027 and exceeds VND 8.7 billion annually','Net profit margin improves from –22.32% in 2026 to approximately 24%–25% from 2027 onward'])

slide('Free cash flow','4.7.2 Financial Analysis')
bullets(['Initial investment: VND 10 billion','Year 1 free cash flow: –VND 8.36 million','2027–2030: positive free cash flow above VND 7.5 billion per year','Cumulative discounted cash flow becomes positive in Year 3'])

slide('Financial viability','4.7.3 Financial Ratios Analysis')
bullets(['NPV: VND 10.41 billion at a 15% cost of capital','IRR: 43.75%','Nominal payback period: 2.20 years','Discounted payback period: 2.73 years'])

add('Chapter V — Risk Management and Future Plans','Title')
slide('Risk-management framework','5.1 Risk Management')
add('Six risks are grouped into three practical clusters for management and presentation.')
bullets(['Operational risks: product and production; supply chain','Market risks: competition and customers','Financial and compliance risks: finance, legal, environmental and fire safety'])

slide('Operational risks','5.1.1 and 5.1.3 Risk Management')
bullets(['Raw-material variability, product-consistency issues and equipment failure','Input shortages, fuel-price increases and delivery disruption','Response: quality control, approved suppliers, preventive maintenance, safety stock and contingency logistics'])

slide('Market risks','5.1.2 and 5.1.4 Risk Management')
bullets(['Established competitors, price competition and substitute products','Demand below forecast, B2B credit exposure and reputation damage from complaints','Response: differentiated quality, technical support, customer-service standards and disciplined credit management'])

slide('Financial and compliance risks','5.1.5 and 5.1.6 Risk Management')
bullets(['Cash-flow pressure, fixed-asset and working-capital imbalance, margin decline','Regulatory change, product recall, environmental compliance and fire-prevention requirements','Response: financial monitoring, compliance systems, insurance and documented emergency plans'])

slide('Competitive strategy, 2026–2030','5.2.1 Current Period')
bullets(['Do not compete primarily on low price','Build trust through consistent product quality and technical evidence','Prioritize dealers, cooperatives, farms and agricultural production facilities','Expand step by step: stabilize in 2026; broaden channels in 2027–2028; expand coverage and capacity use in 2029–2030'])

slide('Long-term development after 2030','5.2.2 Long-term')
bullets(['Evolve from fertilizer manufacturer to sustainable-agriculture solution provider','Diversify into specialized organic fertilizers, microbial preparations and soil-improvement products','Invest in automation, circular agriculture and R&D partnerships','Build an ecosystem around farms, cooperatives, universities and research institutions'])

slide('Project limitations and final conclusion','5.3 Conclusion')
bullets(['Survey sample does not represent the whole national market','Financial projections rely on stated assumptions about price, volume and capacity utilization','GreenRoots remains a new brand with limited operating history and distribution reach','Conclusion: the project is commercially promising, subject to product performance, market development and cost control'])

doc.save('Slide_Content.docx')
