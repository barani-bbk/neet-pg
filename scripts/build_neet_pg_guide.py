from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

from pathlib import Path
OUT = Path(__file__).resolve().parents[1] / 'docs' / 'NEET-PG-2016-2025-topicwise-research-guide.docx'

BLUE = '1F4D78'; LIGHT_BLUE = 'E8EEF5'; GRAY = 'F2F4F7'; INK = '1F2937'; MUTED = '5B6573'

def shade(cell, fill):
    tcPr = cell._tc.get_or_add_tcPr(); shd = OxmlElement('w:shd'); shd.set(qn('w:fill'), fill); tcPr.append(shd)

def cell_margins(cell, top=80, start=120, bottom=80, end=120):
    tc = cell._tc; tcPr = tc.get_or_add_tcPr(); tcMar = tcPr.first_child_found_in('w:tcMar')
    if tcMar is None:
        tcMar = OxmlElement('w:tcMar'); tcPr.append(tcMar)
    for name, value in [('top',top),('start',start),('bottom',bottom),('end',end)]:
        node = tcMar.find(qn(f'w:{name}'))
        if node is None: node = OxmlElement(f'w:{name}'); tcMar.append(node)
        node.set(qn('w:w'), str(value)); node.set(qn('w:type'), 'dxa')

def set_cell_text(cell, text, bold=False, color=INK, size=8.6):
    cell.text = ''
    p = cell.paragraphs[0]; p.paragraph_format.space_after = Pt(0); p.paragraph_format.line_spacing = 1.05
    r = p.add_run(text); r.bold = bold; r.font.name = 'Calibri'; r._element.rPr.rFonts.set(qn('w:ascii'), 'Calibri'); r._element.rPr.rFonts.set(qn('w:hAnsi'), 'Calibri'); r.font.size = Pt(size); r.font.color.rgb = RGBColor.from_string(color)
    cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER; cell_margins(cell)

def fixed_table(doc, headers, rows, widths):
    table = doc.add_table(rows=1, cols=len(headers)); table.alignment = WD_TABLE_ALIGNMENT.CENTER; table.autofit = False
    table.style = 'Table Grid'
    for i, h in enumerate(headers):
        cell = table.rows[0].cells[i]; cell.width = Inches(widths[i]); shade(cell, LIGHT_BLUE); set_cell_text(cell, h, True, BLUE, 8.5)
    for row in rows:
        cells = table.add_row().cells
        for i, val in enumerate(row):
            cells[i].width = Inches(widths[i]); set_cell_text(cells[i], val)
    for row in table.rows:
        for i, cell in enumerate(row.cells):
            cell.width = Inches(widths[i])
    doc.add_paragraph().paragraph_format.space_after = Pt(3)
    return table

def para(doc, text='', size=10.5, bold=False, color=INK, after=6, before=0, italic=False, style=None):
    p = doc.add_paragraph(style=style) if style else doc.add_paragraph()
    p.paragraph_format.space_before = Pt(before); p.paragraph_format.space_after = Pt(after); p.paragraph_format.line_spacing = 1.12
    r = p.add_run(text); r.bold = bold; r.italic = italic; r.font.name = 'Calibri'; r._element.rPr.rFonts.set(qn('w:ascii'), 'Calibri'); r._element.rPr.rFonts.set(qn('w:hAnsi'), 'Calibri'); r.font.size = Pt(size); r.font.color.rgb = RGBColor.from_string(color)
    return p

def heading(doc, text, level=1):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(14 if level == 1 else 9); p.paragraph_format.space_after = Pt(5)
    r = p.add_run(text); r.bold = True; r.font.name = 'Calibri'; r._element.rPr.rFonts.set(qn('w:ascii'), 'Calibri'); r._element.rPr.rFonts.set(qn('w:hAnsi'), 'Calibri'); r.font.size = Pt(15 if level == 1 else 11.7); r.font.color.rgb = RGBColor.from_string(BLUE)
    return p

def bullet(doc, text):
    p = doc.add_paragraph(style='List Bullet'); p.paragraph_format.space_after = Pt(3); p.paragraph_format.line_spacing = 1.08
    r = p.add_run(text); r.font.name = 'Calibri'; r.font.size = Pt(10.2); r.font.color.rgb = RGBColor.from_string(INK)

doc = Document()
sec = doc.sections[0]; sec.top_margin = Inches(0.78); sec.bottom_margin = Inches(0.72); sec.left_margin = Inches(0.75); sec.right_margin = Inches(0.75); sec.header_distance = Inches(.3); sec.footer_distance = Inches(.3)
styles = doc.styles
styles['Normal'].font.name = 'Calibri'; styles['Normal']._element.rPr.rFonts.set(qn('w:ascii'), 'Calibri'); styles['Normal']._element.rPr.rFonts.set(qn('w:hAnsi'), 'Calibri'); styles['Normal'].font.size = Pt(10.5)

# header / footer
hp = sec.header.paragraphs[0]; hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT; hr = hp.add_run('NEET-PG RESEARCH GUIDE | 2016–2025'); hr.font.name='Calibri'; hr.font.size=Pt(8); hr.font.color.rgb=RGBColor.from_string(MUTED)
fp = sec.footer.paragraphs[0]; fp.alignment = WD_ALIGN_PARAGRAPH.CENTER; fr = fp.add_run('Evidence-labelled study guide • Prepared 18 July 2026'); fr.font.name='Calibri'; fr.font.size=Pt(8); fr.font.color.rgb=RGBColor.from_string(MUTED)

p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER; p.paragraph_format.space_before = Pt(18); p.paragraph_format.space_after = Pt(4)
r = p.add_run('NEET-PG 2016–2025'); r.bold=True; r.font.name='Calibri'; r.font.size=Pt(25); r.font.color.rgb=RGBColor.from_string(BLUE)
p = doc.add_paragraph(); p.alignment=WD_ALIGN_PARAGRAPH.CENTER; p.paragraph_format.space_after=Pt(15)
r=p.add_run('Topic-wise research guide, paper catalogue, and recall-question index'); r.font.name='Calibri'; r.font.size=Pt(13); r.font.color.rgb=RGBColor.from_string(MUTED)

fixed_table(doc, ['What this is', 'What it is not'], [[
    'A research-led map of the last ten exam years: reliable access links, subject/topic priorities, and a short source-traceable index of paraphrased recall questions.',
    'Not a reproduced 2,000-question bank. Full-paper text is not included; third-party papers are usually recall reconstructions and should not be treated as official master sets.'
]], [3.25,3.25])

heading(doc, 'Bottom line', 1)
para(doc, 'Use PYQs for concept recurrence, not as a promise of exact repetition. The strongest study return comes from the major clinical subjects, then from high-yield para-clinical recall, while the smaller subjects remain essential for direct marks.', 10.7)
bullet(doc, 'Treat 2024 onward as the best simulation material for the current timed-section format; use older papers to build breadth and detect recurring concepts.')
bullet(doc, 'Do every paper first in timed conditions; log every error by topic, not only by subject.')
bullet(doc, 'Where a source says “memory based” or “recall,” preserve that label. Different students may recall different question/order variants.')

heading(doc, '1. Source reliability and the ten-year paper catalogue', 1)
para(doc, 'NBEMS’ 2025 notice says answers and marked responses are shown through the candidate login and that question/option order is shuffled. This is why the publicly circulating sets cannot be assumed to be a complete official archive. The links below are a practical access catalogue, not an endorsement of every answer/explanation.', 9.8)
catalogue=[]
base='https://collegedunia.com/exams/neet-pg/question-paper'
for year in range(2016, 2026):
    note = 'Memory-based / third-party compilation; verify disputed answers.' if year >= 2024 else 'Third-party solved-paper listing; verify against standard references.'
    catalogue.append((str(year), 'NEET-PG question-paper catalogue', base, note))
fixed_table(doc, ['Year', 'Access route', 'Link', 'Evidence note'], catalogue, [.45,1.75,2.15,2.15])
para(doc, 'Primary official reference: NBEMS notice on NEET-PG 2025 answer-key access and shuffled master-set display: https://natboard.edu.in/viewNotice.php?NBE=MFpvSS9RZzZmSk5ZM0RWVlRwaGVHdz09', 8.6, color=MUTED, after=8)

heading(doc, '2. How to prioritise the syllabus', 1)
para(doc, 'The table is a preparation-priority map, not official weightage. The approximate question bands are third-party trend estimates and should only help you allocate revision time.', 9.7)
priority = [
('Medicine + allied','40–45','Cardiology/ECG, respiratory, endocrine, neurology, infections, emergency care'),
('Surgery + allied','28–32','Trauma, GI, thyroid/breast, wound/grafts, urology, instruments'),
('OBGYN','28–30','Labour/operative obstetrics, contraception/MTP, oncology, infertility, menstrual disorders'),
('Pharmacology','14–16','MOA, adverse effects, antidotes, antimicrobials, CNS, cardiovascular drugs'),
('Pathology','13–15','Hematology, neoplasia, renal, systemic pathology, slides/tumour markers'),
('PSM','13–15','Biostatistics, screening, national programmes, epidemiology, demography'),
('Microbiology / Anatomy / Physiology','Direct-mark cluster','Organisms/tests, neuroanatomy, embryology, acid–base, endocrine'),
('Smaller clinical subjects','Do not postpone','ENT, Ophthal, Ortho, Derm, Radiology, Anaesthesia, Psychiatry, FMT, Pediatrics')]
fixed_table(doc, ['Study block', 'Approx. per paper / role', 'First revision topics'], priority, [1.35,1.3,3.85])

heading(doc, '3. Topic-wise revision lists', 1)
para(doc, 'These are deliberate “must-revise” lists. They combine the publicly available trend taxonomy with the 2024–25 recall examples below. Only Anatomy has a visible long-run chapter count on the cited trend page; do not read these lists as measured frequency for every subject.', 9.6)
topics = [
('Anatomy','Lower limb; head & neck; thorax; histology; upper limb; neuroanatomy; embryology; abdomen/pelvis'),
('Physiology','Acid–base; cardiovascular graphs; renal clearance; respiratory physiology; endocrine axes; neurophysiology'),
('Biochemistry','Inborn errors; metabolism; molecular genetics; vitamins; enzyme inhibition; nutrition'),
('Pathology','Anemias; leukemias/lymphomas; inflammation; neoplasia; renal pathology; systemic pathology'),
('Pharmacology','Antimicrobials; autonomic drugs; CNS; cardiovascular; anticancer; adverse effects/antidotes'),
('Microbiology','Bacteriology; TB; virology; parasitology; immunology; culture/tests; infection control'),
('PSM','Study design; bias; screening; biostatistics; vaccines; national programmes; indicators'),
('Forensic medicine','Postmortem changes; poisoning; age estimation; sexual offences; medicolegal documents'),
('Medicine','Cardiology/ECG; endocrine; neurology; respiratory; GI/hepatology; renal; rheumatology; emergency'),
('Surgery','Trauma; GI; thyroid/breast; wounds/grafts; urology; vascular; instruments; burns'),
('OBGYN','Antenatal care; labour; operative obstetrics; PPH; contraception/MTP; gyn-oncology; infertility'),
('Pediatrics','Neonatology; growth/milestones; immunization; nutrition; congenital heart disease; IMNCI'),
('ENT / Ophthalmology','Audiology/vertigo; larynx; epistaxis; glaucoma; retina; optic nerve; pediatric eye'),
('Ortho / Radiology / Anaesthesia','Fracture patterns; bone tumours; imaging signs; contrast/radiation; airway; regional blocks'),
('Derm / Psychiatry','Leprosy/STIs; psoriasis/bullous disease; drug reactions; mood/psychosis; substance use; laws')]
fixed_table(doc, ['Subject', 'Topic list to revise'], topics, [1.35,5.15])

heading(doc, '4. Paraphrased question index — with year', 1)
para(doc, 'This is an illustrative, source-traceable index, not a complete transcription. It is organised by topic and uses short paraphrases rather than copying questions/options. 2024 is Shift 1 recall; 2025 is memory-based recall. Source references are in Section 5.', 9.6)
index = [
('Forensic medicine','Postmortem changes','Direction of rigor mortis progression','2024'),
('Forensic medicine','Poisoning','Anticholinergic toxidrome after “railway-station” presentation','2024'),
('Forensic medicine','Age estimation','Appropriate joint radiograph for a claimed minor in a rape case','2024'),
('Surgery','Wounds / grafts','How a skin graft is nourished on postoperative day 3','2024'),
('Surgery','Emergency / testis','Diagnosis in acute scrotal pain with operative image','2024'),
('Surgery','VAC therapy','Typical negative pressure used in vacuum-assisted closure','2024'),
('Surgery','Thyroid','Next investigation for a neck swelling','2024'),
('OBGYN','MTP law','Which professional is not required in late-gestation MTP for anomaly','2024'),
('OBGYN','Operative obstetrics','Location of the ventouse flexion point','2024'),
('Dermatology','STI','Clinical/image recognition of secondary syphilis','2024'),
('Dermatology','Leprosy','Classification and antigen-test correlation in a patient with anesthetic lesions','2024'),
('ENT','Larynx','Muscle associated with inability to raise vocal pitch','2024'),
('ENT','Vestibular','Head-impulse findings in vestibular neuritis','2024'),
('Ophthalmology','Retina','Fundus-based recognition of retinitis pigmentosa','2024'),
('Orthopaedics','Trauma','Recognition of a spinal fracture pattern after road traffic injury','2024'),
('Radiology / Ortho','Bone imaging','Radiographic pattern identification in a bone lesion','2024'),
('Medicine','Neurology','Brainstem syndrome localisation from crossed deficits','2024'),
('Medicine','Metabolic','Definitive diagnostic test for Wilson disease presentation','2024'),
('Medicine','Lipidology','Defect underlying tendon xanthomas with high LDL','2024'),
('Pathology','Hematology','Genetic abnormality in a marked leukocytosis presentation','2024'),
('Biochemistry','ETC','Respiratory-chain complex inhibited by rotenone','2024'),
('Biochemistry','Metabolic disorders','Enzyme-level cause of non-glucose reducing substance in infant urine','2024'),
('Pediatrics','Metabolic bone','Rickets differential from calcium/PTH/phosphate/ALP profile','2024'),
('Anatomy','Neuroanatomy','Cranial nerve supplying muscles of mastication','2025'),
('Anatomy','Neuroanatomy','Structure forming the roof of the third ventricle','2025'),
('Physiology','Acid–base','Normal arterial blood pH range','2025'),
('Pathology','Lysosomal storage','Enzyme deficiency in Gaucher disease','2025'),
('Pathology','Hematology','Most common anaemia worldwide','2025'),
('Pharmacology','Diuretics','Identification of a loop diuretic','2025'),
('Pharmacology','Antimicrobials','First-line anti-tubercular drug recall','2025'),
('Medicine','Neurology','Core clinical feature of Parkinson disease','2025'),
('Medicine','Endocrine','Hallmark biochemical feature of DKA','2025'),
('Microbiology','STIs','Causative organism of syphilis','2025'),
('Microbiology','CNS infection','Most common adult bacterial meningitis organism','2025'),
('OBGYN','Ectopic pregnancy','Most common anatomical site','2025'),
('OBGYN','Lactation','Hormone responsible for milk ejection','2025'),
('Surgery','Pancreas','Laboratory hallmark of acute pancreatitis','2025'),
('Dermatology','Skin cancer','Most common skin malignancy','2025'),
('Psychiatry / Medicine','Nutrition neurology','Vitamin deficiency associated with Wernicke encephalopathy','2025')]
index_2024 = [row for row in index if row[3] == '2024']
index_2025 = [row for row in index if row[3] == '2025']
doc.add_page_break()
fixed_table(doc, ['Subject', 'Topic', 'Question theme (paraphrased)', 'Year'], index_2024[:-3], [1.15,1.18,3.7,.47])
heading(doc, 'Paraphrased question index — 2024 recall set (continued)', 2)
fixed_table(doc, ['Subject', 'Topic', 'Question theme (paraphrased)', 'Year'], index_2024[-3:], [1.15,1.18,3.7,.47])
heading(doc, 'Paraphrased question index — 2025 recall set', 2)
fixed_table(doc, ['Subject', 'Topic', 'Question theme (paraphrased)', 'Year'], index_2025, [1.15,1.18,3.7,.47])

heading(doc, '5. Source notes and reproducible workflow', 1)
sources = [
('Official NBEMS notice (2025)', 'Answer-key / candidate-response access and the shuffled master-set caveat.', 'https://natboard.edu.in/viewNotice.php?NBE=MFpvSS9RZzZmSk5ZM0RWVlRwaGVHdz09'),
('Question-paper catalogue', '2010–2025 access page; used here for the 2016–2025 catalogue and approximate subject-priority claims.', 'https://collegedunia.com/exams/neet-pg/question-paper'),
('2024 Shift 1 recall PDF', 'Direct source for the 2024 question themes in the index; 142-question third-party recall/solution set.', 'https://image-static.collegedunia.com/public/image/neet-pg-2024-question-paper-shift-1questions-1782119242.pdf'),
('2025 memory-based PDF', 'Direct source for the 2025 index themes; clearly labelled memory-based.', 'https://image-static.collegedunia.com/public/image/NEET_PG_2025_Question_Paper_886678516337d30b4b692e892fd5518e.pdf'),
('14-year trend explorer', 'Topic taxonomy and visible Anatomy counts: 10 chapters, 1,066 questions in its 2012–2025 corpus.', 'https://www.theneetpg.com/trends')]
fixed_table(doc, ['Source', 'Used for', 'URL'], sources, [1.35,2.5,2.65])
para(doc, 'Recommended personal workflow: solve one paper → label every incorrect/guessed item by the Section 3 topic → write one correction line → revisit at day 7 and day 21. Do not create a “repeated questions” list without retaining the source year and uncertainty label.', 10.2, after=5)
para(doc, 'Method note: page/question counts, topic tags and answer keys from coaching/aggregator sources may conflict. Use a standard reference text or faculty explanation to resolve medical-content disputes.', 8.6, color=MUTED, italic=True)

doc.save(OUT)
print(OUT)
