# Medical Word Analyzer

A Python tool for finding likely spelling errors in diagnosis and medication fields in Excel workbooks. It compares distinct words against medical and general English dictionaries, using edit distance to suggest close matches.

## Try it with invented data

With Python 3 in a virtual environment, run these commands from the repository root:

```sh
python -m pip install -r requirements.txt
python examples/create_demo.py
```

Set `EXCEL_PATH = "demo.xlsx"` near the top of both scripts. By default they read columns Q and R starting at row 2. If the medical dictionary is missing, the scripts download it from the linked upstream word list.

1. Run `python extract_words.py` to write `matches.txt` without editing the workbook.
2. Review the suggestions. If you want a corrected copy, run `python apply_corrections.py`. It writes `demo_corrected.xlsx` plus `correction_matches.txt`, `changes.txt`, and `word_changes.txt`. The original stays intact.

The correction script applies fuzzy matches automatically and leaves frequent nearest-word suggestions off by default. A close spelling match can still be the wrong medical term. Review the cell change log before using the corrected copy. Use synthetic data in public examples because the reports can contain original workbook text.
