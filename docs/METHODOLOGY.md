# Methodology and data caveats

## Scope

The project indexes ten downloaded third-party or memory-based NEET-PG source sets, labelled 2016 through 2025. It is a research and revision aid, not an official NBEMS archive.

## Extraction

`scripts/extract_neetpg_corpus.py` extracts searchable text from each source PDF. `scripts/build_full_neetpg_index.py` identifies monotonically numbered question starts, stores the source page and builds a complete CSV index.

## Topic tags

Subject and topic tags are generated from high-precision medical keyword rules. The pipeline deliberately preserves the `Uncertain` category when no robust rule applies. Do not interpret topic counts as official question weightage or as fully manual classification.

## Source integrity

The PDFs differ substantially: some include coaching explanations, reconstructed questions, or more numbered items than a standard exam paper. The `source_set`, `source_page`, and `confidence` columns let every row be traced back to the corresponding downloaded file.

## Responsible use

The complete CSV stores concise concept cues, rather than copying all question stems/options. Consult the relevant source PDF for original wording and independently verify medical answers with standard references.
