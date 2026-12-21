# Source files

This folder contains the Markdown sources and the Python script used to build the two editions of the paper.

## Files

- `paper_front.md`, `paper_body_1.md`–`paper_body_3.md`, `paper_refs.md`: Chinese edition sources.
- `en_front.md`, `en_body_1.md`–`en_body_3.md`, `en_refs.md`: English edition sources.
- `build_paper.py`: builds both Word documents, with bookmarks and internal hyperlinks generated from textual references such as `Section 2.5`, `Table 3`, `P1` and `H4`.

## Build

Requirements: Python 3 and `python-docx` (see `requirements.txt`). The script uses the fonts SimSun, SimHei and Times New Roman; install them or adjust the font names in `build_paper.py` if needed.

From this directory:

```bash
python build_paper.py
```

This writes the two Word documents into this folder. Convert them to PDF with LibreOffice (or Word) if needed; pagination may differ slightly with fonts or software versions.

The PDFs in the repository root were converted from the Word files with LibreOffice. The paper text is licensed under CC BY 4.0; the scripts in this folder are licensed under the MIT License (see `LICENSE` here).
