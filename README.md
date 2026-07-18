# NEET-PG 2016–2025 Topicwise Research Index

A reproducible research project for exploring ten downloaded NEET-PG past-paper/recalled-paper source sets. It provides a detailed analysis report and a sortable question-level locator organised by year, subject and topic.

> **Important:** These are third-party, recall-based, or solved-paper sources—not an official NBEMS master archive. Source counts differ by year and some PDFs include explanatory or reconstructed material. Use this project for revision and pattern discovery; independently verify medical answers.

## What is included

| Path | Purpose |
| --- | --- |
| `data/NEET-PG-2016-2025-complete-topicwise-question-index.csv` | Complete sortable index of 2,246 recovered numbered items. |
| `docs/NEET-PG-2016-2025-detailed-analysis-and-complete-index-guide.docx` | Source inventory, detailed subject analysis, and index usage guide. |
| `docs/NEET-PG-2016-2025-topicwise-research-guide.docx` | Compact study guide and curated recent recall-question examples. |
| `source-papers/` | Downloaded 2016–2025 third-party PDF source sets. |
| `scripts/` | Reproducible extraction and index-generation scripts. |
| `docs/METHODOLOGY.md` | Extraction, tagging, and data-quality notes. |

## Data flow

```mermaid
flowchart LR
    A[Source PDFs 2016-2025] --> B[Extract text]
    B --> C[Detect numbered items]
    C --> D[Assign subject/topic cue]
    D --> E[CSV question locator]
    D --> F[DOCX analysis guide]
    E --> G[Filter by year, subject, topic]
```

## Using the index

Open the CSV in Excel, Google Sheets, LibreOffice, or a code editor.

1. Filter `subject` and `topic` for a revision block.
2. Sort `year` descending to focus on newer recall patterns.
3. Use `source_set`, `source_page`, and `question_no` to locate the original item in `source-papers/`.
4. Review `Uncertain` rows manually instead of assuming their automatic tag is correct.

### CSV columns

| Column | Meaning |
| --- | --- |
| `year` | Source-set label (2016–2025). |
| `question_no` | Number recovered from the source set. |
| `source_page` | PDF page where the item starts. |
| `subject`, `topic` | Automated high-precision tag; may be `Uncertain`. |
| `question_cue` | Concise, non-verbatim concept cue for revision. |
| `source_set`, `confidence` | Provenance and reliability context. |

## Rebuilding

Use the bundled workspace Python runtime, or install the dependencies in `requirements.txt` in an isolated environment.

```bash
python scripts/extract_neetpg_corpus.py
python scripts/build_full_neetpg_index.py
python scripts/build_neet_pg_guide.py
```

The first two commands regenerate the extracted text and the complete CSV/DOCX guide. The compact research guide is independent of the automated index.

## Sources and limitations

The source access catalogue used for the downloaded material is [Collegedunia’s NEET-PG question-paper page](https://collegedunia.com/exams/neet-pg/question-paper). NBEMS has stated that 2025 candidate answers and keys were accessed through applicant login and that question and option order were shuffled, so publicly circulated sets should not be treated as a definitive master paper. See [the NBEMS notice](https://natboard.edu.in/viewNotice.php?NBE=MFpvSS9RZzZmSk5ZM0RWVlRwaGVHdz09) and [the methodology notes](docs/METHODOLOGY.md).

## Repository hygiene

Generated render previews and extracted plain text are ignored by Git. The CSV, reports, scripts, and source PDFs are versioned so the study package remains self-contained.
