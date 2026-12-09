![Medical Word Analyzer](assets/banner.svg)

![Python: workbook tooling](https://img.shields.io/badge/Python-workbook%20tooling-3776AB?style=flat-square&logo=python&logoColor=white) ![Data: Excel](https://img.shields.io/badge/Data-Excel-237b4b?style=flat-square) ![Matching: RapidFuzz + SymSpell](https://img.shields.io/badge/Matching-RapidFuzz%20%2B%20SymSpell-318b8f?style=flat-square)

**[Demo](#try-it-with-invented-data)** · **[Workflow](#workflow)** · **[Outputs](#outputs)** · **[Review](#review-before-use)**

---

A Python tool for finding likely spelling errors in diagnosis and medication fields in Excel workbooks. It compares distinct words against medical and general English dictionaries, using edit distance to suggest close matches.

## Workflow

| Step | Script | Result |
| --- | --- | --- |
| **Create a demo** | `create_demo.py` | Synthetic workbook with diagnosis and medication fields |
| **Inspect candidates** | `extract_words.py` | Word-match report without editing the workbook |
| **Create a corrected copy** | `apply_corrections.py` | A separate workbook and change reports for review |

## Try it with invented data

From the repository root, use Python 3 in a virtual environment:

```sh
python -m venv .venv
# Activate .venv using the command for your shell.
python -m pip install -r requirements.txt
python create_demo.py
```

Set `EXCEL_PATH = "demo.xlsx"` near the top of **both** analyzer scripts. By default, they read columns **Q and R**, starting at row **2**.

If the medical dictionary is missing, the scripts download it from the upstream word list referenced in their source.

Inspect candidates first:

```sh
python extract_words.py
```

Review `matches.txt`. To generate a corrected copy:

```sh
python apply_corrections.py
```

## Outputs

| File | Purpose |
| --- | --- |
| `matches.txt` | Candidate matches from word extraction |
| `demo_corrected.xlsx` | Corrected copy when the input is `demo.xlsx` |
| `correction_matches.txt` | Matching results from correction |
| `changes.txt` | Replacement log for review |
| `word_changes.txt` | Word change report |

The original workbook stays intact.

## Review before use

The correction script applies fuzzy matches automatically and leaves frequent nearest-word suggestions off by default. A close spelling match can still be the wrong medical term. **Review the cell change log before using the corrected copy.**

Use synthetic data in public examples. Workbooks and reports may contain original diagnosis or medication text and should not be committed to a public repository.
