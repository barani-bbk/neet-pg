from pathlib import Path
import re
from pypdf import PdfReader

ROOT=Path(__file__).resolve().parents[1]
SRC=ROOT / 'source-papers'; OUT=ROOT / 'extracted_text'
OUT.mkdir(exist_ok=True)
for pdf in sorted(SRC.glob('*.pdf')):
    reader=PdfReader(str(pdf))
    text='\n'.join(page.extract_text() or '' for page in reader.pages)
    (OUT/(pdf.stem+'.txt')).write_text(text, encoding='utf-8')
    starts=re.findall(r'(?m)^\s*(\d{1,3})[.)]\s+(?=[A-Z])', text)
    print(pdf.stem, len(reader.pages), len(text), len(starts), starts[:8], starts[-8:])
