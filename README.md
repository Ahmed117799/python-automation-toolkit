# Python Automation Utilities

A collection of standalone Python scripts for everyday workflow automation: JSON localization, safe bulk file renaming, and programmatic DOCX resume generation.

## Scripts Overview

| Script | Purpose | Dependencies |
| :--- | :--- | :--- |
| `bulk_rename.py` | Safely bulk-rename files using a text list with natural sorting and dry-run preview | Python stdlib (`re`, `pathlib`) |
| `translation_script.py` | Batch-translate an English JSON localization file into 18 target languages | `googletrans` |
| `CV_generator.py` | Generate clean, ATS-friendly 1-page `.docx` resumes with configurable variants | `python-docx` |

---

## Setup

Clone the repository and install the required packages:

```bash
git clone https://github.com/Ahmed117799/python-automation-toolkit.git
cd python-automation-toolkit
pip install -r requirements.txt
```

---

## Usage

### 1. `bulk_rename.py` — Safe Bulk File Renaming

Renames all files inside a target folder sequentially using names read line-by-line from a plain-text file (`filesNames.txt`).

**Features:**
- **Natural sorting:** Sorts `file_2.jpg` before `file_10.jpg` so numeric sequences match human expectations.
- **Dry-run safety:** Enabled by default (`DRY_RUN = True`) so you can preview every rename before modifying files on disk.
- **Extension preservation:** Automatically keeps each file's original extension if the line in your text file omits one.
- **Collision & count checks:** Raises an error if the number of files doesn't match the number of lines, or if a target filename already exists.

**Steps:**
1. Open `bulk_rename.py` and set `folder_path` and `names_file` to your local paths.
2. Run a preview pass:
   ```bash
   python bulk_rename.py
   ```
3. Once the mapping looks right, set `DRY_RUN = False` and run the script again to apply the changes.

---

### 2. `translation_script.py` — Batch JSON Localization

Translates string values in an English source file (`en.json`) into 18 target languages and outputs one UTF-8 JSON file per language (`<code>.json`).

**Supported Languages:**
Arabic (`ar`), Spanish (`es`), French (`fr`), Turkish (`tr`), Chinese (`zh-cn`), Hindi (`hi`), German (`de`), Portuguese — Portugal (`pt-pt`), Portuguese — Brazil (`pt`), Russian (`ru`), Italian (`it`), Japanese (`ja`), Indonesian (`id`), Korean (`ko`), Finnish (`fi`), Danish (`da`), Norwegian (`no`), and Swedish (`sv`).

**Features:**
- Writes UTF-8 output with `ensure_ascii=False` so non-Latin scripts remain human-readable.
- Preserves empty strings and non-string values untouched.

**Steps:**
1. Place your source `en.json` file in the same directory as the script.
2. Run:
   ```bash
   python translation_script.py
   ```
3. Generated files (`ar.json`, `fr.json`, etc.) will be saved in the same directory.

---

### 3. `CV_generator.py` — Programmatic DOCX Resume Builder

Generates a formatted, ATS-friendly 1-page `.docx` resume using `python-docx` with support for layout/content variants (`variant="var"` or alternate).

**Features:**
- Clean navy section headings with bottom borders and balanced margins (`0.45 in` top/bottom, `0.55 in` left/right).
- Borderless two-column tables for crisp left/right alignment of project titles and tech stacks/dates.
- Generic placeholders ready to customize without fighting Word formatting.

**Steps:**
1. Replace the placeholder strings inside `build_cv()` with your own details, projects, and experience.
2. Run:
   ```bash
   python CV_generator.py
   ```
3. The generated file (`name_CV.docx`) will be saved in the working directory.

---

## License

This project is open source and available for personal and educational use.
