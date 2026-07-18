from pathlib import Path
import csv, re, collections
from pypdf import PdfReader
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

ROOT=Path(__file__).resolve().parents[1]
SRC=ROOT / 'source-papers'
CSV_OUT=ROOT / 'data' / 'NEET-PG-2016-2025-complete-topicwise-question-index.csv'
DOC_OUT=ROOT / 'docs' / 'NEET-PG-2016-2025-detailed-analysis-and-complete-index-guide.docx'

# High-precision topic cues. Rows without a reliable signal stay explicitly Uncertain;
# this prevents a weak automated label being presented as fact.
RULES=[
('Anatomy','Neuroanatomy',r'cranial|nerve|brainstem|cerebell|ventricle|spinal cord|neuroanatom'),
('Anatomy','Gross anatomy / embryology',r'ligament|artery|vein|muscle|pharyngeal|branchial|embryo|anatomy|histology|epithelium|fossa|foramen|plexus'),
('Physiology','Cardiorespiratory / renal / endocrine',r'acid.?base|arterial blood|cardiac output|baroreceptor|gfr|clearance|ventilation|endocrine axis|action potential'),
('Biochemistry','Metabolism / molecular biology',r'enzyme|metabolism|glycogen|ketone|urea cycle|vitamin|electron transport|krebs|glycolysis|amino acid|dna replication'),
('Pathology','Hematology / neoplasia / systemic pathology',r'histopath|biopsy|tumou?r|carcinoma|lymphoma|leukemia|anaemia|anemia|necrosis|inflammation|metastasis|immunohist'),
('Pharmacology','Drugs / mechanisms / adverse effects',r'drug|antibiotic|antimicrobial|antidote|adverse effect|side effect|receptor|agonist|diuretic|dose|pharmacokinetic|chemotherapy'),
('Microbiology','Organisms / infection / immunology',r'bacteri|virus|fung|parasite|organism|culture|stain|tuberculosis|malaria|syphilis|dengue|meningitis|vaccine|infection'),
('PSM','Epidemiology / programmes / biostatistics',r'incidence|prevalence|screening|sensitivity|specificity|bias|odds ratio|relative risk|national program|community health|epidemiolog|biostat'),
('Forensic medicine','Toxicology / medicolegal',r'rigor mortis|postmortem|poison|forensic|medicolegal|rape|age estimation|autopsy|death certificate'),
('Medicine','Cardiology / neurology / endocrine / systemic medicine',r'ecg|hypertension|diabetes|parkinson|stroke|seizure|heart failure|asthma|copd|liver|renal failure|wilson|rheumatoid|thyroid'),
('Surgery','General surgery / trauma / GI / urology',r'laparoscop|hernia|wound|graft|trauma|fracture|pancreatitis|thyroid surgery|breast|appendic|varicose|catheter|stoma|surgical'),
('OBGYN','Obstetrics',r'pregnan|labou?r|fetal|foetal|antenatal|postpartum|pph|placenta|ventouse|caesarean|ectopic'),
('OBGYN','Gynaecology / contraception',r'gynaec|gynec|menstrual|contracept|infertility|ovarian|cervical|uterus|mpt|menopause'),
('Pediatrics','Neonatology / child health',r'neonat|infant|child|paediatric|pediatric|immunization|growth|milestone|rickets|breastfeeding'),
('Ophthalmology','Retina / glaucoma / cataract',r'ophthalm|retina|fundus|cataract|glaucoma|cornea|squint|vision|optic nerve'),
('ENT','Ear / nose / throat',r'vestibular|larynx|vocal cord|otitis|hearing|audiogram|tonsil|epistaxis|nasal|sinus'),
('Orthopaedics','Bone / joint / trauma',r'orthop|bone|joint|osteoporosis|osteomyelitis|scoliosis|dislocation|tibia|femur|fracture'),
('Dermatology','Skin / STI',r'leprosy|psoriasis|skin|dermat|alopecia|pemphigus|syphilis|vesicle|rash|ulcer'),
('Radiology','Imaging / radiation',r'x.?ray|ct scan|mri|ultrasound|radiolog|contrast|imaging|radiation'),
('Anaesthesia','Airway / regional / critical care',r'anaesth|anesth|intubat|airway|bupivacaine|spinal block|epidural|vapori[sz]er'),
('Psychiatry','Mental health / substance use',r'psychiatr|depression|schizophren|bipolar|psychosis|alcohol withdrawal|suicide|delirium'),
]
STOP=set('which following patient presents presentation most likely diagnosis condition correct true false statement option question given image shown choose identify find what when where who whom this that with from into about after before during among below above have has had does does not will would should could were was are is all each any more less than then also only except according following patient woman male female child year old years history clinical examination treatment management best next appropriate likely correct answer'.split())

def pages_text(pdf):
    reader=PdfReader(str(pdf)); parts=[]; offsets=[]; n=0
    for ix,page in enumerate(reader.pages,1):
        t=(page.extract_text() or '').replace('\x00',' ')
        offsets.append((n,ix)); parts.append(t); n+=len(t)+1
    return '\n'.join(parts), offsets, len(reader.pages)

def page_for(pos, offsets):
    p=1
    for off,page in offsets:
        if off>pos: break
        p=page
    return p

def starts_for(text, year):
    if year==2025:
        raw=[(int(m.group(1)),m.start()) for m in re.finditer(r'(?im)^\s*Q\.?\s*(\d{1,3})\s*[.:]',text)]
    else:
        raw=[(int(m.group(1)),m.start()) for m in re.finditer(r'(?m)^\s*(\d{1,3})(?:[.)]\s+|\s+)(?=[A-Z])',text)]
    # Select the first monotonic occurrence of every number. This discards option lines
    # and duplicate number mentions in explanations, while retaining source numbering.
    selected=[]; last=-1
    for expected in range(1, max((x[0] for x in raw), default=0)+1):
        found=next((pos for num,pos in raw if num==expected and pos>last), None)
        if found is not None:
            selected.append((expected,found)); last=found
    return selected

def classify(text):
    low=' '.join(text.lower().split())
    scores=[]
    for subject,topic,pattern in RULES:
        hits=len(re.findall(pattern, low))
        if hits: scores.append((hits,subject,topic))
    if not scores: return 'Uncertain','Needs manual subject tagging'
    scores.sort(key=lambda x:(x[0], x[1] not in ('Anatomy','Medicine')), reverse=True)
    return scores[0][1],scores[0][2]

def cue(text):
    t=re.sub(r'\s+',' ',text)
    t=re.sub(r'\b(?:A|B|C|D|a|b|c|d)\)', ' ', t)
    t=re.sub(r'\bCorrect Answer\b.*', ' ',t, flags=re.I)
    words=re.findall(r"[A-Za-z][A-Za-z'-]{2,}",t)
    keep=[]
    for w in words:
        l=w.lower()
        if l not in STOP and l not in keep: keep.append(l)
        if len(keep)==6: break
    return 'Concept cue: ' + (', '.join(keep) if keep else 'manual review required')

rows=[]; source_summary=[]
for year in range(2016,2026):
    pdf=SRC/f'neetpg_{year}.pdf'
    text,offsets,pages=pages_text(pdf)
    starts=starts_for(text,year)
    for i,(qno,pos) in enumerate(starts):
        end=starts[i+1][1] if i+1<len(starts) else min(len(text),pos+900)
        snippet=text[pos:end][:900]
        subject,topic=classify(snippet)
        rows.append({'year':year,'question_no':qno,'source_page':page_for(pos,offsets),'subject':subject,'topic':topic,'question_cue':cue(snippet),'source_set':pdf.name,'confidence':'Third-party / recall or solved-paper source'})
    source_summary.append((year,pages,len(starts)))

with CSV_OUT.open('w',newline='',encoding='utf-8') as f:
    w=csv.DictWriter(f,fieldnames=['year','question_no','source_page','subject','topic','question_cue','source_set','confidence'])
    w.writeheader(); w.writerows(sorted(rows,key=lambda r:(r['subject'],r['topic'],r['year'],r['question_no'])))

def set_cell(cell,text,bold=False,color='1F2937',size=8.5,fill=None):
    cell.text=''; p=cell.paragraphs[0]; p.paragraph_format.space_after=Pt(0); p.paragraph_format.line_spacing=1.05
    r=p.add_run(str(text)); r.bold=bold; r.font.name='Calibri'; r._element.rPr.rFonts.set(qn('w:ascii'),'Calibri'); r._element.rPr.rFonts.set(qn('w:hAnsi'),'Calibri'); r.font.size=Pt(size); r.font.color.rgb=RGBColor.from_string(color)
    cell.vertical_alignment=WD_CELL_VERTICAL_ALIGNMENT.CENTER
    if fill:
        tcPr=cell._tc.get_or_add_tcPr(); shd=OxmlElement('w:shd'); shd.set(qn('w:fill'),fill); tcPr.append(shd)

def table(doc,headers,data,widths):
    tbl=doc.add_table(rows=1,cols=len(headers)); tbl.style='Table Grid'; tbl.alignment=WD_TABLE_ALIGNMENT.CENTER; tbl.autofit=False
    for i,h in enumerate(headers): tbl.rows[0].cells[i].width=Inches(widths[i]); set_cell(tbl.rows[0].cells[i],h,True,'1F4D78',8.5,'E8EEF5')
    for row in data:
        cells=tbl.add_row().cells
        for i,x in enumerate(row): cells[i].width=Inches(widths[i]); set_cell(cells[i],x)
    return tbl

doc=Document(); sec=doc.sections[0]; sec.top_margin=Inches(.75); sec.bottom_margin=Inches(.7); sec.left_margin=Inches(.75); sec.right_margin=Inches(.75)
for s in ['Normal']:
    doc.styles[s].font.name='Calibri'; doc.styles[s]._element.rPr.rFonts.set(qn('w:ascii'),'Calibri'); doc.styles[s]._element.rPr.rFonts.set(qn('w:hAnsi'),'Calibri'); doc.styles[s].font.size=Pt(10)
hp=sec.header.paragraphs[0]; hp.alignment=WD_ALIGN_PARAGRAPH.RIGHT; hr=hp.add_run('NEET-PG 2016–2025 | COMPLETE INDEX'); hr.font.size=Pt(8); hr.font.color.rgb=RGBColor.from_string('5B6573')
fp=sec.footer.paragraphs[0]; fp.alignment=WD_ALIGN_PARAGRAPH.CENTER; fr=fp.add_run('Source-linked, automatically tagged research index • 18 July 2026'); fr.font.size=Pt(8); fr.font.color.rgb=RGBColor.from_string('5B6573')

def h(text,sz=15):
    p=doc.add_paragraph(); p.paragraph_format.space_before=Pt(13); p.paragraph_format.space_after=Pt(5); r=p.add_run(text); r.bold=True; r.font.name='Calibri'; r.font.size=Pt(sz); r.font.color.rgb=RGBColor.from_string('1F4D78')
def p(text,sz=10,italic=False):
    x=doc.add_paragraph(); x.paragraph_format.space_after=Pt(6); x.paragraph_format.line_spacing=1.1; r=x.add_run(text); r.font.name='Calibri'; r.font.size=Pt(sz); r.italic=italic; r.font.color.rgb=RGBColor.from_string('1F2937'); return x

x=doc.add_paragraph(); x.alignment=WD_ALIGN_PARAGRAPH.CENTER; x.paragraph_format.space_before=Pt(18); x.paragraph_format.space_after=Pt(5); r=x.add_run('NEET-PG 2016–2025'); r.bold=True; r.font.name='Calibri'; r.font.size=Pt(25); r.font.color.rgb=RGBColor.from_string('1F4D78')
x=doc.add_paragraph(); x.alignment=WD_ALIGN_PARAGRAPH.CENTER; x.paragraph_format.space_after=Pt(14); r=x.add_run('Detailed analysis + complete source-question locator'); r.font.size=Pt(13); r.font.color.rgb=RGBColor.from_string('5B6573')
p(f'This package indexes {len(rows):,} recoverable numbered items across ten downloaded third-party/recalled or solved-paper sources. The companion CSV contains every row, grouped and sortable by subject, topic and year.',10.5)
h('What is complete here')
p('The CSV is the complete list for the recovered source sets: each row includes year, source question number, PDF page, automated subject/topic tag and a short concept cue. It is deliberately not a verbatim reproduction of the question stems/options. Open the source PDF at the supplied year/page when you need the original wording or answer rationale.')
p('Caution: these are not an NBEMS-certified archive. Individual source sets contain different counts and some include answer explanations or reconstructed additions. “Uncertain” tags are retained rather than guessed.',9,True)
h('Source-set inventory')
table(doc,['Year','PDF pages','Recovered numbered items','Reliability'],[(y,pg,c,'Third-party/recalled or solved-paper set') for y,pg,c in source_summary],[.55,.8,1.3,3.85])
h('Detailed subject analysis')
counts=collections.Counter(r['subject'] for r in rows)
topic_counts=collections.Counter((r['subject'],r['topic']) for r in rows)
summary=[]
for subject,n in counts.most_common():
    tops=[f'{topic} ({count})' for (s,topic),count in topic_counts.most_common() if s==subject][:3]
    years=sorted({r['year'] for r in rows if r['subject']==subject})
    summary.append((subject,n,', '.join(tops),'-'.join(map(str,(min(years),max(years))))))
table(doc,['Automated subject tag','Items','Dominant topic tags','Years represented'],summary,[1.25,.55,3.75,.95])
h('How to use the complete list')
p('1. Open the companion CSV. 2. Filter Subject and Topic. 3. Sort Year descending to see newer recall patterns first. 4. Use source page + question number to open the exact source paper. 5. Correct any “Uncertain” tag as you review; the CSV is designed for that iterative process.')
h('Files and source boundary')
p('Companion index: NEET-PG-2016-2025-complete-topicwise-question-index.csv. The downloaded source PDFs are retained in source_papers_2016_2025 within this workspace for traceability. The source access catalogue is https://collegedunia.com/exams/neet-pg/question-paper; the 2016 source was obtained from its linked PDF page.')
doc.save(DOC_OUT)
print(f'rows={len(rows)} csv={CSV_OUT} doc={DOC_OUT}')
