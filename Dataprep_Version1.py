import json
import re
import shutil
from pathlib import Path
from docx import Document
from docx.text.paragraph import Paragraph
from docx.oxml import OxmlElement


# ---------------------------
# INPUT FOLDER
# ---------------------------
def get_working_folder() -> Path:
    folder = input("Enter working folder path: ").strip().strip('"').strip("'")
    path = Path(folder)

    if not path.exists():
        raise FileNotFoundError(f"Folder does not exist: {path}")
    if not path.is_dir():
        raise NotADirectoryError("Invalid folder")

    return path


WORKING_FOLDER = get_working_folder()
OUTPUT_FOLDER = WORKING_FOLDER / "output_tagged"
OUTPUT_FOLDER.mkdir(exist_ok=True)

FAILED_JSON_PATH = OUTPUT_FOLDER / "failed.json"
RECHECK_JSON_PATH = OUTPUT_FOLDER / "recheck.json"


# ---------------------------
# DOCX HELPERS
# ---------------------------
def insert_paragraph_after(paragraph, text=""):
    new_p = OxmlElement("w:p")
    paragraph._element.addnext(new_p)
    para = Paragraph(new_p, paragraph._parent)
    para.add_run(text)
    return para


def insert_paragraph_before(paragraph, text=""):
    new_p = OxmlElement("w:p")
    paragraph._element.addprevious(new_p)
    para = Paragraph(new_p, paragraph._parent)
    para.add_run(text)
    return para


# ---------------------------
# TEXT NORMALIZATION
# ---------------------------
def norm(text):
    if text is None:
        return ""

    text = str(text)

    replacements = {
        "\u00a0": " ",
        "\u2018": "'",
        "\u2019": "'",
        "\u201c": '"',
        "\u201d": '"',
        "\u2013": "-",
        "\u2014": "-",
        "\u200b": "",
    }

    for k, v in replacements.items():
        text = text.replace(k, v)

    return " ".join(text.split()).lower()


def contains_anchor(p_text, anchor):
    return anchor and norm(anchor) in norm(p_text)


def find_paragraph_index(doc, anchor, start=0):
    for i in range(start, len(doc.paragraphs)):
        if contains_anchor(doc.paragraphs[i].text, anchor):
            return i

    for i in range(0, start):
        if contains_anchor(doc.paragraphs[i].text, anchor):
            return i

    return -1


# ---------------------------
# UTILITIES
# ---------------------------
def clean_readme_tag(readme):
    text = str(readme or "").strip()

    while True:
        new_text = re.sub(
            r"^\s*<readme>\s*(.*?)\s*</readme>\s*$",
            r"\1",
            text,
            flags=re.IGNORECASE | re.DOTALL,
        ).strip()

        if new_text == text:
            break
        text = new_text

    return f"<readme>{text}</readme>"


def paragraph_has_existing_input_before(doc, idx, lookback=3):
    for i in range(max(0, idx - lookback), idx):
        if doc.paragraphs[i].text.strip().lower() == "<input>":
            return True
    return False


def save_failed(data):
    with open(FAILED_JSON_PATH, "w", encoding="utf-8") as f:
        json.dump(data, f, indent=2, ensure_ascii=False)


def save_recheck(data):
    with open(RECHECK_JSON_PATH, "w", encoding="utf-8") as f:
        json.dump(data, f, indent=2, ensure_ascii=False)


# ---------------------------
# CORE LOGIC
# ---------------------------
def apply_tags(docx_path, json_path, out_path):
    shutil.copy2(docx_path, out_path)
    doc = Document(out_path)

    with open(json_path, "r", encoding="utf-8") as f:
        records = json.load(f)["records"]

    failures = []
    recheck_records = []

    for i, rec in enumerate(records, 1):
        try:
            if rec.get("action") == "instruction_only_no_input":
                continue

            instr = rec.get("author_instruction")
            readme = rec.get("readme")
            first = rec.get("first_content")

            if not readme:
                raise ValueError("Missing readme")

            # ---------------------------
            # FIND INDEXES (SAFE)
            # ---------------------------
            instr_idx = find_paragraph_index(doc, instr, 0) if instr else -1
            first_idx = find_paragraph_index(doc, first, 0) if first else -1

            recheck_flag = False

            # ---------------------------
            # DECIDE PLACEMENT
            # ---------------------------
            if instr_idx != -1 and first_idx != -1:
                anchor_idx = first_idx
                insert_mode = "before"
                status = "OK (author + first)"

            elif instr_idx != -1:
                anchor_idx = instr_idx
                insert_mode = "after"
                status = "tag added (author only)"
                recheck_flag = True

            elif first_idx != -1:
                anchor_idx = first_idx
                insert_mode = "before"
                status = "tag added (first only)"

            else:
                raise ValueError("No anchor found")

            # ---------------------------
            # INSERT TAGS (SAFE INDEX)
            # ---------------------------
            if insert_mode == "before":
                if not paragraph_has_existing_input_before(doc, anchor_idx):
                    r_para = insert_paragraph_before(
                        doc.paragraphs[anchor_idx],
                        clean_readme_tag(readme)
                    )
                    insert_paragraph_before(r_para, "<input>")

            else:  # AFTER
                input_para = insert_paragraph_after(
                    doc.paragraphs[anchor_idx],
                    "<input>"
                )
                insert_paragraph_after(
                    input_para,
                    clean_readme_tag(readme)
                )

            # ---------------------------
            # STORE RECHECK
            # ---------------------------
            if recheck_flag:
                recheck_records.append({
                    "file": docx_path.name,
                    "record": i,
                    "reason": "author found but first missing",
                    "data": rec
                })

            print(f"Record {i}: ✅ {status}")

        except Exception as e:
            print(f"Record {i}: FAILED → {e}")

            failures.append({
                "file": docx_path.name,
                "record": i,
                "error": str(e),
                "data": rec
            })

    doc.save(out_path)

    save_recheck(recheck_records)

    return failures


# ---------------------------
# TXT EXPORT
# ---------------------------
def save_txt(docx_path, txt_path):
    doc = Document(docx_path)
    content = "\n".join(p.text for p in doc.paragraphs)

    with open(txt_path, "w", encoding="utf-8") as f:
        f.write(content)


# ---------------------------
# RUNNER
# ---------------------------
def process_all():
    failed_all = []

    for docx in WORKING_FOLDER.glob("*.docx"):
        if docx.name.endswith("_tagged.docx"):
            continue

        json_file = WORKING_FOLDER / f"{docx.stem}.json"

        if not json_file.exists():
            print(f"Skipping {docx.name} (no JSON)")
            continue

        out_docx = OUTPUT_FOLDER / f"{docx.stem}_tagged.docx"
        out_txt = OUTPUT_FOLDER / f"{docx.stem}_tagged.txt"

        print("\n" + "=" * 60)
        print(f"Processing: {docx.name}")

        failures = apply_tags(docx, json_file, out_docx)
        save_txt(out_docx, out_txt)

        failed_all.extend(failures)
        save_failed(failed_all)

    if failed_all:
        print(f"\nFailures saved to: {FAILED_JSON_PATH}")
    else:
        print("\nAll records processed ✅")


# ---------------------------
if __name__ == "__main__":
    process_all()