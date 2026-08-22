from docx import Document

INPUT = 'Slide_Content.docx'

TRANSLATIONS = {
    'Figure 2.1. Doanh thu ước tính một số doanh nghiệp phân bón lớn trên thị trường chứng khoán Việt Nam chứng kiến sự tăng trưởng trong năm 2026 (Petrovietnam, 2025).':
        'Figure 2.1. Estimated Revenue Growth of Major Listed Fertilizer Companies in Vietnam in 2026 (Petrovietnam, 2025).',
    'Figure 2.2. Tỷ trọng xuất khẩu phân bón Việt Nam (MBS Research, 2026)':
        'Figure 2.2. Vietnam’s Fertilizer Export Share (MBS Research, 2026).',
    'Figure 2.3. Các thị trường chính yếu xuất khẩu phân bón Việt Nam (MBS Research, 2026)':
        'Figure 2.3. Main Markets for Vietnam’s Fertilizer Exports (MBS Research, 2026).',
}

doc = Document(INPUT)

for p in doc.paragraphs:
    if p.text in TRANSLATIONS:
        p.text = TRANSLATIONS[p.text]

# Captions are intentionally moved after the immediately following inline figure.
# This keeps the figure title where a PowerPoint caption belongs.
for p in list(doc.paragraphs):
    if not p.text.startswith('Figure '):
        continue
    following = p._p.getnext()
    if following is not None and ('graphic' in following.xml or 'pict' in following.xml):
        following.addnext(p._p)

doc.save(INPUT)
