"""Excel / CSV / README.md / notebook / .gitignore writers.

Everything here depends only on records.json + config.yaml, so
`python src/pipeline.py --only excel` regenerates all links after editing the config.
"""
from __future__ import annotations

import csv
import json
import re
from datetime import date
from pathlib import Path
from urllib.parse import quote

from openpyxl import Workbook
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

COLUMNS = [
    # first five: fixed by the supervisor - do not reorder
    "File_Name", "Format", "Sentiment", "Dataset", "Type",
    "Content_Category", "Binary_Label", "Original_Label", "Target",
    "OCR_Text", "OCR_Confidence", "Original_Text", "OCR_Match",
    "Readability", "Low_Readability", "Upscaled", "Duplicate_Of",
    "Original_File_Name", "Original_Width", "Original_Height",
    "GitHub_URL", "Raw_URL",
    # transform parameters (Step 3) so the resize can be reversed
    "Scale", "Pad_Left", "Pad_Top",
    # analysis helpers
    "Split", "Dup_Group", "Text_Script", "PHash",
]

SENTIMENT_CHOICES = ["positive", "negative", "neutral"]
CATEGORY_CHOICES = ["religious", "political", "gender", "other"]


def column_docs(cfg: dict) -> dict[str, str]:
    p = cfg["processing"]
    n = p["size"]
    return {
        "File_Name": f"New file name, <CODE>_<5-digit number>.png. Numbers follow the natural sort order of the original file names. The cell links to the image on GitHub.",
        "Format": "File format of the processed image (PNG).",
        "Sentiment": "Left blank, to be filled in by hand. Choices: " + ", ".join(SENTIMENT_CHOICES) + ".",
        "Dataset": "Short name of the source dataset. It is also the folder name under images/.",
        "Type": "The dataset's own label in lower case (see Label mapping).",
        "Content_Category": "Left blank, to be filled in by hand. Choices: " + ", ".join(CATEGORY_CHOICES) + ".",
        "Binary_Label": "1 = offensive, 0 = not offensive, from label_map in config.yaml. Blank if the meme has no label, or if the dataset's labels are not about offence (MemoSen labels sentiment).",
        "Original_Label": "The label exactly as written in the dataset's annotation file.",
        "Target": "Who the meme is aimed at, as given by the dataset (HarMeme only: individual, organization, community or society). If the authors list more than one target, only the first is kept. Blank if none.",
        "OCR_Text": "Text read by EasyOCR from the original full-size image. Paragraphs are in reading order, one per line.",
        "OCR_Confidence": "Mean EasyOCR confidence over all detected text boxes, from 0 to 1. Blank if no text was found.",
        "Original_Text": "Meme text supplied with the dataset (MUTE: Captions, HarMeme: text). Blank if the dataset gives none.",
        "OCR_Match": "Similarity from 0 to 1 between OCR_Text and Original_Text (normalised Levenshtein, rapidfuzz). Both texts are normalised first: Unicode NFC, case folding, punctuation and symbols replaced by spaces, repeated spaces collapsed. Blank if there is no Original_Text.",
        "Readability": f"Similarity (same measure) between the OCR of the {n}x{n} image and the OCR of the original. It shows how much text is still readable after resizing. Blank if no text was found in the original.",
        "Low_Readability": f"TRUE when Readability is below {p['readability_threshold']}. This is only a flag. No meme is removed.",
        "Upscaled": f"TRUE when the image had to be enlarged (longest side under {n} px, pad mode).",
        "Duplicate_Of": f"Earlier images, in any dataset, whose perceptual hash (imagehash.phash) differs by at most {p['phash_max_distance']} bits (Hamming distance). Datasets count in config order. Closest first. Blank if there is no earlier duplicate. Duplicates are kept.",
        "Original_File_Name": "Original file path, relative to the dataset folder.",
        "Original_Width": "Width of the original image in pixels, after fixing the EXIF rotation.",
        "Original_Height": "Height of the original image in pixels, after fixing the EXIF rotation.",
        "GitHub_URL": "Link to the image page on GitHub (the same link as File_Name).",
        "Raw_URL": "Direct link to the image file (raw.githubusercontent.com), for loading it from code.",
        "Scale": "Resize factor applied to the original. Pad mode: size / max(width, height). Crop mode: size / min(width, height). Blank in stretch mode.",
        "Pad_Left": "Padding added on the left, in pixels (pad mode). A negative value is the number of pixels cut off (crop mode). Original x = (x - Pad_Left) / Scale.",
        "Pad_Top": "Padding added on top, in pixels (pad mode). A negative value is the number of pixels cut off (crop mode). Original y = (y - Pad_Top) / Scale.",
        "Split": "The dataset's own split (train, val/valid or test), from the annotation file that gave the label. Blank if the meme has no label or the dataset has no official split (MemoSen).",
        "Dup_Group": "Group of near-duplicate memes, named after its earliest File_Name. Every member, the earliest one included, has the same value. Blank if the meme has no duplicates. Keep a whole group in the same split.",
        "Text_Script": "Script of the meme text (Original_Text if there is one, else OCR_Text). bengali or english when at least 80% of the letters are in that script, mixed otherwise, none when there are fewer than 3 letters.",
        "PHash": "64-bit perceptual hash (hex) of the cleaned original image. Used to find duplicates across datasets and across team members' sheets.",
    }


WIDTHS = {
    "File_Name": 16, "Format": 8, "Sentiment": 11, "Dataset": 10, "Type": 17,
    "Content_Category": 16, "Binary_Label": 12, "Original_Label": 17, "Target": 13,
    "OCR_Text": 50, "OCR_Confidence": 14, "Original_Text": 50, "OCR_Match": 11,
    "Readability": 11, "Low_Readability": 15, "Upscaled": 10, "Duplicate_Of": 18,
    "Original_File_Name": 34, "Original_Width": 14, "Original_Height": 15,
    "GitHub_URL": 40, "Raw_URL": 40, "Scale": 9, "Pad_Left": 9, "Pad_Top": 9,
    "Split": 8, "Dup_Group": 16, "Text_Script": 12, "PHash": 18,
}
WRAP_COLS = {"OCR_Text", "Original_Text"}


def github_parts(cfg: dict) -> tuple[str, str, str]:
    g = cfg["github"]
    return str(g["github_user"]).strip(), str(g["github_repo"]).strip(), str(g["branch"]).strip()


def build_urls(cfg: dict, dataset: str, file_name: str) -> tuple[str, str]:
    user, repo, branch = github_parts(cfg)
    rel = f"images/{quote(dataset)}/{quote(file_name)}"
    u, r, b = quote(user), quote(repo), quote(branch, safe="/")
    return (f"https://github.com/{u}/{r}/blob/{b}/{rel}",
            f"https://raw.githubusercontent.com/{u}/{r}/{b}/{rel}")


def placeholders_left(cfg: dict) -> list[str]:
    user, repo, branch = github_parts(cfg)
    out = []
    if not user or user.upper().startswith("YOUR_"):
        out.append("github.github_user")
    if not repo or repo.upper().startswith("YOUR_"):
        out.append("github.github_repo")
    if not branch:
        out.append("github.branch")
    return out


_DUP_NAME_RE = re.compile(r"[A-Z0-9]+_\d{5}\.[A-Za-z]+")
_BN_RE = re.compile(r"[ঀ-৿]")
_LATIN_RE = re.compile(r"[A-Za-z]")


def text_script(text: str | None) -> str:
    """bengali / english / mixed / none, from the share of Bengali vs Latin letters."""
    if not text:
        return "none"
    bn, la = len(_BN_RE.findall(text)), len(_LATIN_RE.findall(text))
    if bn + la < 3:
        return "none"
    if bn >= 0.8 * (bn + la):
        return "bengali"
    if la >= 0.8 * (bn + la):
        return "english"
    return "mixed"


def dup_groups(rows: list[dict]) -> dict[str, str]:
    """Union-find over Duplicate_Of links -> {File_Name: earliest member of its group}.
    Names not in rows (e.g. memes from a teammate's reference list) count as earliest."""
    order = {r["File_Name"]: i for i, r in enumerate(rows)}
    parent: dict[str, str] = {}

    def find(x):
        parent.setdefault(x, x)
        while parent[x] != x:
            parent[x] = parent[parent[x]]
            x = parent[x]
        return x

    def rank(x):
        return (order.get(x, -1), x)

    for r in rows:
        for other in _DUP_NAME_RE.findall(str(r.get("Duplicate_Of") or "")):
            a, b = find(r["File_Name"]), find(other)
            if a != b:
                lo, hi = sorted((a, b), key=rank)
                parent[hi] = lo
    members: dict[str, list[str]] = {}
    for name in list(parent):
        members.setdefault(find(name), []).append(name)
    return {n: root for root, ns in members.items() if len(ns) > 1 for n in ns}


def finalize_rows(cfg: dict, records: list[dict]) -> list[dict]:
    rows = []
    for r in records:
        row = {c: r.get(c) for c in COLUMNS}
        row["GitHub_URL"], row["Raw_URL"] = build_urls(cfg, r["Dataset"], r["File_Name"])
        row["Split"] = (r.get("_split") or "") if r.get("Type") else ""
        row["PHash"] = r.get("_phash")
        row["Text_Script"] = text_script(r.get("Original_Text") or r.get("OCR_Text"))
        rows.append(row)
    groups = dup_groups(rows)
    for row in rows:
        row["Dup_Group"] = groups.get(row["File_Name"], "")
    return rows


def _clean_str(v: str) -> str:
    return ILLEGAL_CHARACTERS_RE.sub("", v)


# --------------------------------------------------------------------------- Excel
def write_excel(cfg: dict, rows: list[dict], run_info: dict, path: Path) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "Memes"
    hdr_font = Font(bold=True)
    hdr_fill = PatternFill("solid", fgColor="DDEBF7")
    ws.append(COLUMNS)
    for c in ws[1]:
        c.font = hdr_font
        c.fill = hdr_fill
        c.alignment = Alignment(vertical="center")
    wrap = Alignment(wrap_text=True, vertical="top")
    top = Alignment(vertical="top")
    col_idx = {c: i + 1 for i, c in enumerate(COLUMNS)}
    for ri, row in enumerate(rows, start=2):
        for c in COLUMNS:
            v = row[c]
            if isinstance(v, str):
                v = _clean_str(v)
            cell = ws.cell(row=ri, column=col_idx[c], value=v if v != "" else None)
            if isinstance(v, str) and v.startswith("="):
                cell.data_type = "s"  # never let OCR text become a formula
            cell.alignment = wrap if c in WRAP_COLS else top
        fcell = ws.cell(row=ri, column=col_idx["File_Name"])
        fcell.hyperlink = row["GitHub_URL"]
        fcell.style = "Hyperlink"
        fcell.alignment = top
    last = len(rows) + 1
    for c, w in WIDTHS.items():
        ws.column_dimensions[get_column_letter(col_idx[c])].width = w
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(COLUMNS))}{last}"
    if rows:
        for col, choices in (("Sentiment", SENTIMENT_CHOICES), ("Content_Category", CATEGORY_CHOICES)):
            dv = DataValidation(type="list", formula1='"' + ",".join(choices) + '"', allow_blank=True,
                                showErrorMessage=True, errorTitle="Invalid value",
                                error="Choose: " + ", ".join(choices))
            letter = get_column_letter(col_idx[col])
            dv.add(f"{letter}2:{letter}{last}")
            ws.add_data_validation(dv)
    _write_readme_sheet(wb.create_sheet("README"), cfg, run_info, rows)
    path.parent.mkdir(parents=True, exist_ok=True)
    tmp = path.with_name(path.name + ".tmp")
    wb.save(tmp)
    tmp.replace(path)


def _processing_lines(cfg: dict, run_info: dict) -> list[tuple[str, str]]:
    p = cfg["processing"]
    n = p["size"]
    sh = p["sharpen"]
    mode = run_info.get("mode", p["mode"])
    sharpen_on = run_info.get("sharpen", sh["enabled"])
    return [
        ("1. Load and clean", "Opened with Pillow. EXIF rotation is fixed (ImageOps.exif_transpose). Transparent images are placed on white. Palette, CMYK and grayscale images are converted to RGB. Animated GIFs keep only the first frame. Files that cannot be read are logged and skipped."),
        ("   Duplicates", f"A 64-bit perceptual hash (imagehash.phash) is taken of each cleaned original. Two images count as duplicates when their hashes differ by {p['phash_max_distance']} bits or fewer, in the same dataset or across datasets. They are listed in Duplicate_Of and never deleted."),
        ("2. OCR (original)", f"EasyOCR on the original full-size image, with the languages set for each dataset. Text boxes are grouped into paragraphs (x_ths={p['ocr']['paragraph_x_ths']}, y_ths={p['ocr']['paragraph_y_ths']}) in reading order. Device: {run_info.get('ocr_device', '?')}. Results are cached in cache/ocr_<dataset>.jsonl."),
        ("3. Resize", f"Mode: {mode}. In pad mode the image is scaled by {n}/max(w, h) with Lanczos resampling (also when it is enlarged, then Upscaled = TRUE), centred, and padded to {n}x{n}. The padding is one solid colour: the median colour of the outer {p['pad_border_px']}-px border of the original, with white as a fallback. Nothing is stretched or cropped."),
        ("   Sharpen", f"{'On' if sharpen_on else 'Off'}. UnsharpMask with radius={sh['radius']}, percent={sh['percent']}, threshold={sh['threshold']}, applied to the resized image before padding."),
        ("4. Readability", f"EasyOCR is run again on the {n}x{n} image. Readability is its similarity to the OCR of the original. Low_Readability is TRUE below {p['readability_threshold']}."),
        ("5. Format and naming", f"{p['image_format'].upper()}" + (" (lossless, optimize=True)." if p["image_format"] == "png" else f", quality {p['jpeg_quality']}.") + " Files are named <CODE>_<00001>, numbered in natural sort order of the original file names, so the names are the same on every run."),
        ("6. Labels", "Type is the dataset's label in lower case. Binary_Label comes from label_map in config.yaml. Target is copied from the dataset where it exists. Sentiment and Content_Category are left blank, with dropdowns."),
        ("Similarity measure", "rapidfuzz.distance.Levenshtein.normalized_similarity, after this normalisation: Unicode NFC, case folding, punctuation and symbols replaced by spaces, repeated spaces collapsed."),
    ]


def _write_readme_sheet(ws, cfg: dict, run_info: dict, rows: list[dict]) -> None:
    bold = Font(bold=True)
    h = Font(bold=True, size=13)
    wrap = Alignment(wrap_text=True, vertical="top")
    ws.column_dimensions["A"].width = 26
    ws.column_dimensions["B"].width = 34
    ws.column_dimensions["C"].width = 22
    ws.column_dimensions["D"].width = 90

    def put(*vals, font=None):
        ws.append(list(vals))
        for c in ws[ws.max_row]:
            c.alignment = wrap
            if font:
                c.font = font

    put("HAMLET master sheet", font=Font(bold=True, size=15))
    put("Generated", run_info.get("generated", date.today().isoformat()))
    put("Rows", len(rows))
    put("About", "One row per processed meme. The first five columns (File_Name, Format, Sentiment, Dataset, Type) "
                 "were set by our supervisor and stay in this order. The other columns come from the datasets or the pipeline.")
    ws.merge_cells(start_row=ws.max_row, start_column=2, end_row=ws.max_row, end_column=4)
    ws.row_dimensions[ws.max_row].height = 30
    put()
    put("Columns", font=h)
    put("Column", "Description", font=bold)
    for c, d in column_docs(cfg).items():
        ws.append([c, d])
        ws.merge_cells(start_row=ws.max_row, start_column=2, end_row=ws.max_row, end_column=4)
        for cell in ws[ws.max_row]:
            cell.alignment = wrap
        ws.row_dimensions[ws.max_row].height = 30 if len(d) > 110 else 15
    put()
    put("Label mapping (label_map in config.yaml)", font=h)
    put("Dataset", "Raw label (Original_Label)", "Type", "Binary_Label (1 = offensive)", font=bold)
    for ds in cfg["datasets"]:
        for raw, m in ds["label_map"].items():
            put(ds["name"], raw, m["type"], m.get("binary"))
    put()
    put("Processing steps", font=h)
    for k, v in _processing_lines(cfg, run_info):
        ws.append([k, v])
        ws.merge_cells(start_row=ws.max_row, start_column=2, end_row=ws.max_row, end_column=4)
        for cell in ws[ws.max_row]:
            cell.alignment = wrap
        ws.row_dimensions[ws.max_row].height = 45
    put()
    put("Datasets and citations", font=h)
    put("Dataset", "Full name", "OCR languages", "Citation", font=bold)
    for ds in cfg["datasets"]:
        put(ds["name"], ds["full_name"], ", ".join(ds["ocr_languages"]), ds["citation"])
        ws.row_dimensions[ws.max_row].height = 48
    put()
    put("Links", font=h)
    user, repo, branch = github_parts(cfg)
    put("GitHub repo", f"https://github.com/{user}/{repo} (branch {branch})")
    put("Rebuild links", "After changing github_user, github_repo or branch in src/config.yaml, run: python src/pipeline.py --only excel")


# --------------------------------------------------------------------------- CSV
def _csv_val(v):
    if v is None:
        return ""
    if isinstance(v, bool):
        return "True" if v else "False"
    return v


def write_csv(rows: list[dict], path: Path) -> None:
    tmp = path.with_name(path.name + ".tmp")
    with open(tmp, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f)
        w.writerow(COLUMNS)
        for r in rows:
            w.writerow([_csv_val(r[c]) for c in COLUMNS])
    tmp.replace(path)


# --------------------------------------------------------------------------- README.md
def write_readme_md(cfg: dict, run_info: dict, rows: list[dict], path: Path) -> None:
    user, repo, branch = github_parts(cfg)
    n = cfg["processing"]["size"]
    counts, labelled = {}, {}
    for r in rows:
        counts[r["Dataset"]] = counts.get(r["Dataset"], 0) + 1
        if r.get("Type"):
            labelled[r["Dataset"]] = labelled.get(r["Dataset"], 0) + 1
    L = []
    L.append("# HAMLET: Human vs AI Meme Labelling Evaluation Test\n")
    L.append("*To offend or not to offend.*\n")
    L.append("This repo holds the memes for our thesis, which compares how humans and AI models judge whether a meme is offensive. "
             f"Every meme is resized to {n}x{n} {cfg['processing']['image_format'].upper()}. "
             "The master sheet (`memes_master.xlsx`, with the same data in `memes_master.csv`) has one row per meme "
             "and links each row to its image on GitHub.\n")
    L.append(f"_Generated {run_info.get('generated', date.today().isoformat())}._\n")
    L.append("## Contents\n")
    L.append("| Dataset | Full name | Images | With a label | OCR languages |\n|---|---|---|---|---|")
    for ds in cfg["datasets"]:
        L.append(f"| {ds['name']} | {ds['full_name']} | {counts.get(ds['name'], 0):,} | "
                 f"{labelled.get(ds['name'], 0):,} | {', '.join(ds['ocr_languages'])} |")
    L.append("")
    L.append("```\nimages/<Dataset>/<CODE>_00001.png   processed images\nmemes_master.xlsx                    master sheet (Memes and README sheets)\n"
             "memes_master.csv                     same data as CSV, UTF-8 with BOM\nnotebooks/load_dataset.ipynb         loads the data in Colab or Kaggle\n"
             "src/                                 pipeline code, config.yaml, requirements.txt\nqa/                                  contact sheets, sharpen test, check results\n```\n")
    L.append("## Sources and citations\n")
    L.append("Please cite the original datasets when you use this data. The images and labels belong to their authors and are shared here only for research.\n")
    for ds in cfg["datasets"]:
        L.append(f"- **{ds['name']}**: {ds['citation']}")
    L.append("")
    L.append("## Label mapping\n")
    L.append("`Type` is the dataset's own label in lower case. `Binary_Label`: 1 = offensive, 0 = not offensive. "
             "Memes without a label in the dataset files have both columns blank. "
             "MemoSen labels sentiment, not offence, so its Binary_Label is blank.\n")
    L.append("| Dataset | Raw label | Type | Binary_Label |\n|---|---|---|---|")
    for ds in cfg["datasets"]:
        for raw, m in ds["label_map"].items():
            L.append(f"| {ds['name']} | `{raw}` | {m['type']} | {'' if m.get('binary') is None else m['binary']} |")
    L.append("")
    L.append("## Processing steps\n")
    for k, v in _processing_lines(cfg, run_info):
        L.append(f"- **{k.strip()}**: {v}")
    L.append("")
    L.append("## Columns\n")
    L.append("The first five columns (`File_Name`, `Format`, `Sentiment`, `Dataset`, `Type`) were set by our supervisor and stay in this order.\n")
    L.append("| Column | Description |\n|---|---|")
    for c, d in column_docs(cfg).items():
        L.append(f"| `{c}` | {d} |")
    L.append("")
    L.append("## Loading in Google Colab or Kaggle\n")
    L.append("Open `notebooks/load_dataset.ipynb`. While the repo is private, the notebook needs a GitHub token, "
             "which it reads from Colab or Kaggle secrets. The token is never written into the notebook.\n")
    L.append("1. Create a fine-grained GitHub personal access token with **read-only Contents** access to this repo.")
    L.append("2. **Colab:** open Secrets (key icon), add `GITHUB_TOKEN` and turn on notebook access. "
             "**Kaggle:** Add-ons > Secrets, add `GITHUB_TOKEN`, attach it to the notebook, and turn Internet on.")
    L.append("3. Run the notebook. It clones the repo and loads the CSV:\n")
    L.append("```python\nimport pandas as pd\n"
             f"df = pd.read_csv('{repo}/memes_master.csv', encoding='utf-8-sig')\n"
             "offensive_mute = df[(df.Dataset == 'MUTE') & (df.Binary_Label == 1)]\n```\n")
    L.append("## Reproducing\n")
    L.append("The raw datasets are not in this repo. Extract them next to this folder (the paths are set in `src/config.yaml`), then run:\n")
    L.append("```bash\npython -m venv .venv\n.venv\\Scripts\\pip install -r src/requirements.txt\n"
             "python src/pipeline.py --limit 20     # quick test on 20 memes per dataset\npython src/pipeline.py                # full run (cached, can be resumed)\n"
             "python src/pipeline.py --only excel   # rebuild the sheet and links from the cache\n```\n")
    L.append("Both the full run and `--only excel` read the annotation files and `label_map` again, "
             "so a changed label file or label mapping only needs `--only excel`.\n")
    L.append("Options: `--mode pad|stretch|crop` (default pad), `--sharpen` (mild UnsharpMask, off by default), "
             "`--datasets HARM MUTE`, `--no-sharpen-qa` (skip the sharpen test image, which needs OCR).\n")
    L.append(f"Repo: https://github.com/{user}/{repo} (branch `{branch}`)\n")
    path.write_text("\n".join(L), encoding="utf-8")


# --------------------------------------------------------------------------- notebook
def _md(src: str) -> dict:
    return {"cell_type": "markdown", "metadata": {}, "source": src.strip("\n").splitlines(keepends=True)}


def _code(src: str) -> dict:
    return {"cell_type": "code", "metadata": {}, "execution_count": None, "outputs": [],
            "source": src.strip("\n").splitlines(keepends=True)}


def write_notebook(cfg: dict, path: Path) -> None:
    user, repo, branch = github_parts(cfg)
    cells = [
        _md(f"""
# Load the meme datasets (Colab / Kaggle)

Clones the **private** repo `{user}/{repo}` using a token stored in **Colab Secrets** or **Kaggle Secrets**
(name: `GITHUB_TOKEN`, read-only access to the repo). The token is never printed or saved in the notebook.

* Colab: key icon in the left bar -> *Add new secret* `GITHUB_TOKEN` -> enable *Notebook access*.
* Kaggle: *Add-ons -> Secrets* -> add `GITHUB_TOKEN` and attach it; also switch **Internet on** in the settings panel.
"""),
        _code(f"""
GITHUB_USER = "{user}"
GITHUB_REPO = "{repo}"
BRANCH      = "{branch}"
import os
# On Kaggle, /kaggle/working is saved as the notebook's output; clone into /kaggle/temp
# instead so the private images are never stored with a notebook version.
REPO_DIR = f"/kaggle/temp/{{GITHUB_REPO}}" if os.path.isdir("/kaggle") else GITHUB_REPO
"""),
        _code("""
import os

def get_github_token():
    # 1) Google Colab secrets
    try:
        from google.colab import userdata
        tok = userdata.get("GITHUB_TOKEN")
        if tok:
            return tok
    except Exception:
        pass
    # 2) Kaggle secrets
    try:
        from kaggle_secrets import UserSecretsClient
        tok = UserSecretsClient().get_secret("GITHUB_TOKEN")
        if tok:
            return tok
    except Exception:
        pass
    # 3) environment variable (local Jupyter)
    tok = os.environ.get("GITHUB_TOKEN")
    if tok:
        return tok
    raise RuntimeError("No GITHUB_TOKEN found in Colab/Kaggle secrets or environment.")

token = get_github_token()
print("Token loaded:", "yes" if token else "no")
"""),
        _code("""
import subprocess

if not os.path.isdir(REPO_DIR):
    url = f"https://x-access-token:{token}@github.com/{GITHUB_USER}/{GITHUB_REPO}.git"
    res = subprocess.run(["git", "clone", "--depth", "1", "--branch", BRANCH, url, REPO_DIR],
                         capture_output=True, text=True)
    if res.returncode != 0:
        raise RuntimeError("git clone failed:\\n" + res.stderr.replace(token, "***"))
    # remove the token from the saved remote URL
    subprocess.run(["git", "-C", REPO_DIR, "remote", "set-url", "origin",
                    f"https://github.com/{GITHUB_USER}/{GITHUB_REPO}.git"], check=True)
    print("Cloned into", REPO_DIR)
else:
    print(REPO_DIR, "already exists - skipping clone")
del token
"""),
        _code("""
import pandas as pd

df = pd.read_csv(os.path.join(REPO_DIR, "memes_master.csv"), encoding="utf-8-sig")
df["path"] = [os.path.join(REPO_DIR, "images", d, f) for d, f in zip(df["Dataset"], df["File_Name"])]
print(df.shape)
df.head()
"""),
        _md("## Filtering examples"),
        _code("""
print(df["Dataset"].value_counts(), "\\n")
print(df.groupby("Dataset")["Type"].value_counts(dropna=False), "\\n")
print(df.groupby("Dataset")["Binary_Label"].value_counts(dropna=False))
"""),
        _code("""
mute        = df[df["Dataset"] == "MUTE"]
very_harm   = df[df["Type"] == "very harmful"]
offensive   = df[df["Binary_Label"] == 1]
clean_ocr   = df[~df["Low_Readability"].astype(bool)]
mute_hate   = df[(df["Dataset"] == "MUTE") & (df["Binary_Label"] == 1)]
print(len(mute), len(very_harm), len(offensive), len(clean_ocr), len(mute_hate))
"""),
        _md("## Show 8 images"),
        _code("""
import matplotlib.pyplot as plt
from PIL import Image

sample = df.sample(8, random_state=0)
fig, axes = plt.subplots(2, 4, figsize=(14, 7.5))
for ax, (_, row) in zip(axes.flat, sample.iterrows()):
    ax.imshow(Image.open(row["path"]))
    ax.set_title(f"{row['File_Name']}\\n{row['Type'] if isinstance(row['Type'], str) else 'unlabelled'}", fontsize=10)
    ax.axis("off")
plt.tight_layout()
plt.show()
"""),
    ]
    nb = {
        "nbformat": 4, "nbformat_minor": 5,
        "metadata": {"kernelspec": {"display_name": "Python 3", "language": "python", "name": "python3"},
                     "language_info": {"name": "python"}},
        "cells": cells,
    }
    for i, c in enumerate(nb["cells"]):
        c["id"] = f"cell-{i:02d}"
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(nb, indent=1, ensure_ascii=False), encoding="utf-8")


# --------------------------------------------------------------------------- .gitignore
def write_gitignore(cfg: dict, path: Path) -> None:
    lines = [
        "# caches, logs, secrets",
        "cache/", "logs/", ".env", "*.env", "*.tmp",
        "__pycache__/", "*.pyc", ".venv/", "venv/", ".ipynb_checkpoints/",
        "",
        "# editor settings (PyCharm / VS Code)",
        ".idea/", ".vscode/",
        "",
        "# thesis study files, kept on this PC only",
        "src/thesis/", "src/thesis_pipeline.py", "src/study.yaml", "study/", "docs/",
        "",
        "# reports written by src/inspect_datasets.py",
        "inspect_report.txt", "config_suggested.yaml",
        "",
        "# original (raw) dataset folders - never commit them",
        "# (anchored with a leading / so images/<Dataset>/ is NOT ignored)",
    ]
    for ds in cfg["datasets"]:
        top = Path(ds["path"]).parts[0]
        lines.append(f"/{top}/")
    path.write_text("\n".join(lines) + "\n", encoding="utf-8")
