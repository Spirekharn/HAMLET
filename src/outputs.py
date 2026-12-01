"""Excel / CSV / README.md / notebook / .gitignore writers.

Everything here depends only on records.json + config.yaml, so
`python src/pipeline.py --only excel` regenerates all links after editing the config.
"""
from __future__ import annotations

import csv
import json
import re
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


def _readme_parts(cfg: dict, run_info: dict, rows: list[dict]) -> dict:
    """Text shared by README.md and the README sheet of the Excel file."""
    p = cfg["processing"]
    n = p["size"]
    mode = run_info.get("mode", p["mode"])
    sharpen_on = run_info.get("sharpen", p["sharpen"]["enabled"])
    languages = {"en": "English", "bn": "Bengali"}
    numbers = {1: "one", 2: "two", 3: "three", 4: "four", 5: "five", 6: "six"}
    counts, labelled = {}, {}
    for r in rows:
        counts[r["Dataset"]] = counts.get(r["Dataset"], 0) + 1
        if r.get("Type"):
            labelled[r["Dataset"]] = labelled.get(r["Dataset"], 0) + 1
    k = len(cfg["datasets"])

    datasets = []
    for ds in cfg["datasets"]:
        desc = ds["full_name"].split(" - ", 1)[-1]
        datasets.append((ds["name"], desc[:1].upper() + desc[1:], counts.get(ds["name"], 0),
                         labelled.get(ds["name"], 0), ", ".join(languages.get(c, c) for c in ds["ocr_languages"])))
    names = {ds["name"] for ds in cfg["datasets"]}

    if mode == "pad":
        resize = (f"Each image was scaled to fit {n}x{n} with Lanczos resampling and padded with the median "
                  "colour of its border, so no image was stretched or cropped.")
    else:
        resize = f"Each image was resized to {n}x{n} ({mode} mode, Lanczos resampling)."
    if sharpen_on:
        resize += " A mild unsharp mask was applied after resizing."

    return {
        "title": "HAMLET: Human vs AI Meme Labelling Evaluation Test",
        "tagline": "To offend or not to offend.",
        "intro": ("This repository contains the meme data for our thesis, which compares how humans and AI models "
                  f"judge offensive content in memes. It brings together {numbers.get(k, k)} public "
                  f"dataset{'s' if k != 1 else ''}. Every image has been standardised to {n}x{n} "
                  f"{p['image_format'].upper()}, and every meme is described in one master sheet "
                  "(memes_master.xlsx, also provided as memes_master.csv)."),
        "datasets": datasets,
        "same_images": ("MemoSen uses the same images as MUTE, annotated for sentiment instead of hate. "
                        "The two copies of each meme share a value in Dup_Group.")
                       if {"MUTE", "MemoSen"} <= names else None,
        "labels": ("Each dataset keeps its original label in the Type column. Binary_Label gives a common label "
                   "across datasets: 1 for offensive and 0 for not offensive. MemoSen is annotated for sentiment "
                   "only, so it has no binary label. Memes without an annotation in the source files are left "
                   "unlabelled."),
        "label_rows": [(ds["name"], raw, m["type"], m.get("binary"))
                       for ds in cfg["datasets"] for raw, m in ds["label_map"].items()],
        "steps": [
            "Images were loaded with Pillow, corrected for EXIF orientation and converted to RGB. "
            "Only the first frame of animated GIFs was kept.",
            resize,
            "Text was extracted with EasyOCR from both the original and the resized image. The similarity between "
            f"the two is recorded as Readability, and memes below {p['readability_threshold']} are flagged in "
            "Low_Readability.",
            "Near-duplicates were found with a perceptual hash (Hamming distance of "
            f"{p['phash_max_distance']} or less), within and across datasets. They are marked in the sheet, "
            "not removed.",
            "Files were renamed to <CODE>_<number> in the natural order of the original file names.",
        ],
        "citation": ("The images and annotations belong to their original authors and are shared here for research "
                     "purposes only. If you use this data, please cite the original papers:"),
        "citations": [(ds["name"], ds["citation"]) for ds in cfg["datasets"]],
    }


def _write_readme_sheet(ws, cfg: dict, run_info: dict, rows: list[dict]) -> None:
    t = _readme_parts(cfg, run_info, rows)
    bold = Font(bold=True)
    head = Font(bold=True, size=13)
    wrap = Alignment(wrap_text=True, vertical="top")
    for col, width in zip("ABCDE", (16, 62, 12, 12, 20)):
        ws.column_dimensions[col].width = width

    def put(*vals, font=None):
        ws.append(list(vals))
        for c in ws[ws.max_row]:
            c.alignment = wrap
            if font:
                c.font = font

    def para(text, first_col=1, height=30, label=None):
        vals = [label] if first_col == 2 else []
        ws.append(vals + [text])
        ws.merge_cells(start_row=ws.max_row, start_column=first_col, end_row=ws.max_row, end_column=5)
        for c in ws[ws.max_row]:
            c.alignment = wrap
        ws.row_dimensions[ws.max_row].height = height

    put(t["title"], font=Font(bold=True, size=15))
    put(t["tagline"], font=Font(italic=True))
    para(t["intro"], height=45)
    put()
    put("Datasets", font=head)
    put("Dataset", "Description", "Memes", "Labelled", "Text languages", font=bold)
    for row in t["datasets"]:
        put(*row)
        for col in (3, 4):
            ws.cell(ws.max_row, col).number_format = "#,##0"
    if t["same_images"]:
        para(t["same_images"])
    put()
    put("Labels", font=head)
    para(t["labels"], height=45)
    put("Dataset", "Original label", "Type", "Binary_Label", font=bold)
    for row in t["label_rows"]:
        put(*row)
    put()
    put("Processing", font=head)
    for i, s in enumerate(t["steps"], 1):
        para(s, first_col=2, height=30, label=f"{i}.")
    put()
    put("Citation", font=head)
    para(t["citation"])
    for name, cite in t["citations"]:
        para(cite, first_col=2, height=48, label=name)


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
    t = _readme_parts(cfg, run_info, rows)
    code = lambda s: s.replace("memes_master.xlsx", "`memes_master.xlsx`").replace("memes_master.csv", "`memes_master.csv`")
    L = [f"# {t['title']}\n", f"*{t['tagline']}*\n", code(t["intro"]) + "\n"]
    L.append("## Datasets\n")
    L.append("| Dataset | Description | Memes | Labelled | Text languages |\n|---|---|---|---|---|")
    for name, desc, n, lab, langs in t["datasets"]:
        L.append(f"| {name} | {desc} | {n:,} | {lab:,} | {langs} |")
    L.append("")
    if t["same_images"]:
        L.append(t["same_images"].replace("Dup_Group", "`Dup_Group`") + "\n")
    L.append("## Repository structure\n")
    L.append("```\nimages/<Dataset>/   processed images, named <CODE>_00001.png\n"
             "memes_master.xlsx   master sheet\n"
             "memes_master.csv    master sheet in CSV format (UTF-8)\n"
             "notebooks/          notebook for loading the data\n"
             "src/                processing code and configuration\n"
             "qa/                 quality-check outputs\n```\n")
    L.append("## Labels\n")
    L.append(t["labels"].replace("Type column", "`Type` column").replace("Binary_Label gives", "`Binary_Label` gives") + "\n")
    L.append("| Dataset | Original label | Type | Binary_Label |\n|---|---|---|---|")
    for name, raw, typ, binary in t["label_rows"]:
        L.append(f"| {name} | {raw} | {typ} | {'' if binary is None else binary} |")
    L.append("")
    L.append("## Processing\n")
    for i, s in enumerate(t["steps"], 1):
        s = (s.replace("as Readability", "as `Readability`").replace("in Low_Readability", "in `Low_Readability`")
              .replace("<CODE>_<number>", "`<CODE>_<number>`"))
        L.append(f"{i}. {s}")
    L.append("")
    L.append("## Citation\n")
    L.append(t["citation"] + "\n")
    for name, cite in t["citations"]:
        L.append(f"- **{name}**: {cite}")
    L.append("")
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
