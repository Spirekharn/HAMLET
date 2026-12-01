# HAMLET: Human vs AI Meme Labelling Evaluation Test

*To offend or not to offend.*

This repo holds the memes for our thesis, which compares how humans and AI models judge whether a meme is offensive. Every meme is resized to 240x240 PNG. The master sheet (`memes_master.xlsx`, with the same data in `memes_master.csv`) has one row per meme and links each row to its image on GitHub.

_Generated 2026-12-02 03:43._

## Contents

| Dataset | Full name | Images | With a label | OCR languages |
|---|---|---|---|---|
| HarMeme | HarMeme - harmful memes (Harm-C: COVID-19, Harm-P: US politics) | 7,096 | 7,013 | en |
| MUTE | MUTE - multimodal Bengali / code-mixed hateful memes | 4,369 | 4,156 | bn, en |
| MemoSen | MemoSen - Bengali / code-mixed memes with sentiment labels | 4,369 | 4,368 | bn, en |

```
images/<Dataset>/<CODE>_00001.png   processed images
memes_master.xlsx                    master sheet (Memes and README sheets)
memes_master.csv                     same data as CSV, UTF-8 with BOM
notebooks/load_dataset.ipynb         loads the data in Colab or Kaggle
src/                                 pipeline code, config.yaml, requirements.txt
qa/                                  contact sheets, sharpen test, check results
```

## Sources and citations

Please cite the original datasets when you use this data. The images and labels belong to their authors and are shared here only for research.

- **HarMeme**: Shraman Pramanick, Dimitar Dimitrov, Rituparna Mukherjee, Shivam Sharma, Md. Shad Akhtar, Preslav Nakov and Tanmoy Chakraborty. 2021. Detecting Harmful Memes and Their Targets. In Findings of the Association for Computational Linguistics: ACL-IJCNLP 2021.
- **MUTE**: Eftekhar Hossain, Omar Sharif and Mohammed Moshiul Hoque. 2022. MUTE: A Multimodal Dataset for Detecting Hateful Memes. In Proceedings of the 2nd Conference of the Asia-Pacific Chapter of the ACL and the 12th International Joint Conference on NLP: Student Research Workshop (AACL-IJCNLP 2022).
- **MemoSen**: Eftekhar Hossain, Omar Sharif and Mohammed Moshiul Hoque. 2022. MemoSen: A Multimodal Dataset for Sentiment Analysis of Memes. In Proceedings of the Thirteenth Language Resources and Evaluation Conference (LREC 2022).

## Label mapping

`Type` is the dataset's own label in lower case. `Binary_Label`: 1 = offensive, 0 = not offensive. Memes without a label in the dataset files have both columns blank. MemoSen labels sentiment, not offence, so its Binary_Label is blank.

| Dataset | Raw label | Type | Binary_Label |
|---|---|---|---|
| HarMeme | `not harmful` | harmless | 0 |
| HarMeme | `somewhat harmful` | partially harmful | 1 |
| HarMeme | `very harmful` | very harmful | 1 |
| MUTE | `hate` | hate | 1 |
| MUTE | `not-hate` | not-hate | 0 |
| MemoSen | `positive` | positive |  |
| MemoSen | `negative` | negative |  |
| MemoSen | `neutral` | neutral |  |

## Processing steps

- **1. Load and clean**: Opened with Pillow. EXIF rotation is fixed (ImageOps.exif_transpose). Transparent images are placed on white. Palette, CMYK and grayscale images are converted to RGB. Animated GIFs keep only the first frame. Files that cannot be read are logged and skipped.
- **Duplicates**: A 64-bit perceptual hash (imagehash.phash) is taken of each cleaned original. Two images count as duplicates when their hashes differ by 5 bits or fewer, in the same dataset or across datasets. They are listed in Duplicate_Of and never deleted.
- **2. OCR (original)**: EasyOCR on the original full-size image, with the languages set for each dataset. Text boxes are grouped into paragraphs (x_ths=1.0, y_ths=0.5) in reading order. Device: cpu. Results are cached in cache/ocr_<dataset>.jsonl.
- **3. Resize**: Mode: pad. In pad mode the image is scaled by 240/max(w, h) with Lanczos resampling (also when it is enlarged, then Upscaled = TRUE), centred, and padded to 240x240. The padding is one solid colour: the median colour of the outer 2-px border of the original, with white as a fallback. Nothing is stretched or cropped.
- **Sharpen**: Off. UnsharpMask with radius=1.0, percent=60, threshold=2, applied to the resized image before padding.
- **4. Readability**: EasyOCR is run again on the 240x240 image. Readability is its similarity to the OCR of the original. Low_Readability is TRUE below 0.6.
- **5. Format and naming**: PNG (lossless, optimize=True). Files are named <CODE>_<00001>, numbered in natural sort order of the original file names, so the names are the same on every run.
- **6. Labels**: Type is the dataset's label in lower case. Binary_Label comes from label_map in config.yaml. Target is copied from the dataset where it exists. Sentiment and Content_Category are left blank, with dropdowns.
- **Similarity measure**: rapidfuzz.distance.Levenshtein.normalized_similarity, after this normalisation: Unicode NFC, case folding, punctuation and symbols replaced by spaces, repeated spaces collapsed.

## Columns

The first five columns (`File_Name`, `Format`, `Sentiment`, `Dataset`, `Type`) were set by our supervisor and stay in this order.

| Column | Description |
|---|---|
| `File_Name` | New file name, <CODE>_<5-digit number>.png. Numbers follow the natural sort order of the original file names. The cell links to the image on GitHub. |
| `Format` | File format of the processed image (PNG). |
| `Sentiment` | Left blank, to be filled in by hand. Choices: positive, negative, neutral. |
| `Dataset` | Short name of the source dataset. It is also the folder name under images/. |
| `Type` | The dataset's own label in lower case (see Label mapping). |
| `Content_Category` | Left blank, to be filled in by hand. Choices: religious, political, gender, other. |
| `Binary_Label` | 1 = offensive, 0 = not offensive, from label_map in config.yaml. Blank if the meme has no label, or if the dataset's labels are not about offence (MemoSen labels sentiment). |
| `Original_Label` | The label exactly as written in the dataset's annotation file. |
| `Target` | Who the meme is aimed at, as given by the dataset (HarMeme only: individual, organization, community or society). If the authors list more than one target, only the first is kept. Blank if none. |
| `OCR_Text` | Text read by EasyOCR from the original full-size image. Paragraphs are in reading order, one per line. |
| `OCR_Confidence` | Mean EasyOCR confidence over all detected text boxes, from 0 to 1. Blank if no text was found. |
| `Original_Text` | Meme text supplied with the dataset (MUTE: Captions, HarMeme: text). Blank if the dataset gives none. |
| `OCR_Match` | Similarity from 0 to 1 between OCR_Text and Original_Text (normalised Levenshtein, rapidfuzz). Both texts are normalised first: Unicode NFC, case folding, punctuation and symbols replaced by spaces, repeated spaces collapsed. Blank if there is no Original_Text. |
| `Readability` | Similarity (same measure) between the OCR of the 240x240 image and the OCR of the original. It shows how much text is still readable after resizing. Blank if no text was found in the original. |
| `Low_Readability` | TRUE when Readability is below 0.6. This is only a flag. No meme is removed. |
| `Upscaled` | TRUE when the image had to be enlarged (longest side under 240 px, pad mode). |
| `Duplicate_Of` | Earlier images, in any dataset, whose perceptual hash (imagehash.phash) differs by at most 5 bits (Hamming distance). Datasets count in config order. Closest first. Blank if there is no earlier duplicate. Duplicates are kept. |
| `Original_File_Name` | Original file path, relative to the dataset folder. |
| `Original_Width` | Width of the original image in pixels, after fixing the EXIF rotation. |
| `Original_Height` | Height of the original image in pixels, after fixing the EXIF rotation. |
| `GitHub_URL` | Link to the image page on GitHub (the same link as File_Name). |
| `Raw_URL` | Direct link to the image file (raw.githubusercontent.com), for loading it from code. |
| `Scale` | Resize factor applied to the original. Pad mode: size / max(width, height). Crop mode: size / min(width, height). Blank in stretch mode. |
| `Pad_Left` | Padding added on the left, in pixels (pad mode). A negative value is the number of pixels cut off (crop mode). Original x = (x - Pad_Left) / Scale. |
| `Pad_Top` | Padding added on top, in pixels (pad mode). A negative value is the number of pixels cut off (crop mode). Original y = (y - Pad_Top) / Scale. |
| `Split` | The dataset's own split (train, val/valid or test), from the annotation file that gave the label. Blank if the meme has no label or the dataset has no official split (MemoSen). |
| `Dup_Group` | Group of near-duplicate memes, named after its earliest File_Name. Every member, the earliest one included, has the same value. Blank if the meme has no duplicates. Keep a whole group in the same split. |
| `Text_Script` | Script of the meme text (Original_Text if there is one, else OCR_Text). bengali or english when at least 80% of the letters are in that script, mixed otherwise, none when there are fewer than 3 letters. |
| `PHash` | 64-bit perceptual hash (hex) of the cleaned original image. Used to find duplicates across datasets and across team members' sheets. |

## Loading in Google Colab or Kaggle

Open `notebooks/load_dataset.ipynb`. While the repo is private, the notebook needs a GitHub token, which it reads from Colab or Kaggle secrets. The token is never written into the notebook.

1. Create a fine-grained GitHub personal access token with **read-only Contents** access to this repo.
2. **Colab:** open Secrets (key icon), add `GITHUB_TOKEN` and turn on notebook access. **Kaggle:** Add-ons > Secrets, add `GITHUB_TOKEN`, attach it to the notebook, and turn Internet on.
3. Run the notebook. It clones the repo and loads the CSV:

```python
import pandas as pd
df = pd.read_csv('HAMLET/memes_master.csv', encoding='utf-8-sig')
offensive_mute = df[(df.Dataset == 'MUTE') & (df.Binary_Label == 1)]
```

## Reproducing

The raw datasets are not in this repo. Extract them next to this folder (the paths are set in `src/config.yaml`), then run:

```bash
python -m venv .venv
.venv\Scripts\pip install -r src/requirements.txt
python src/pipeline.py --limit 20     # quick test on 20 memes per dataset
python src/pipeline.py                # full run (cached, can be resumed)
python src/pipeline.py --only excel   # rebuild the sheet and links from the cache
```

Both the full run and `--only excel` read the annotation files and `label_map` again, so a changed label file or label mapping only needs `--only excel`.

Options: `--mode pad|stretch|crop` (default pad), `--sharpen` (mild UnsharpMask, off by default), `--datasets HARM MUTE`, `--no-sharpen-qa` (skip the sharpen test image, which needs OCR).

Repo: https://github.com/Spirekharn/HAMLET (branch `main`)
