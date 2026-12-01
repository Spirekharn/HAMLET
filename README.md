# HAMLET: Human vs AI Meme Labelling Evaluation Test

*To offend or not to offend.*

This repository contains the meme data for our thesis, which compares how humans and AI models judge offensive content in memes. It brings together three public datasets. Every image has been standardised to 240x240 PNG, and every meme is described in one master sheet (`memes_master.xlsx`, also provided as `memes_master.csv`).

## Datasets

| Dataset | Description | Memes | Labelled | Text languages |
|---|---|---|---|---|
| HarMeme | Harmful memes on COVID-19 (Harm-C) and US politics (Harm-P) | 7,096 | 7,013 | English |
| MUTE | Hateful memes in Bengali and code-mixed Bengali-English | 4,369 | 4,156 | Bengali, English |
| MemoSen | Sentiment of memes in Bengali and code-mixed Bengali-English | 4,369 | 4,368 | Bengali, English |

MemoSen uses the same images as MUTE, annotated for sentiment instead of hate. The two copies of each meme share a value in `Dup_Group`.

## Repository structure

```
images/<Dataset>/   processed images, named <CODE>_00001.png
memes_master.xlsx   master sheet
memes_master.csv    master sheet in CSV format (UTF-8)
notebooks/          notebook for loading the data
src/                processing code and configuration
qa/                 quality-check outputs
```

## Labels

Each dataset keeps its original label in the `Type` column. `Binary_Label` gives a common label across datasets: 1 for offensive and 0 for not offensive. MemoSen is annotated for sentiment only, so it has no binary label. Memes without an annotation in the source files are left unlabelled.

| Dataset | Original label | Type | Binary_Label |
|---|---|---|---|
| HarMeme | not harmful | harmless | 0 |
| HarMeme | somewhat harmful | partially harmful | 1 |
| HarMeme | very harmful | very harmful | 1 |
| MUTE | hate | hate | 1 |
| MUTE | not-hate | not-hate | 0 |
| MemoSen | positive | positive |  |
| MemoSen | negative | negative |  |
| MemoSen | neutral | neutral |  |

## Processing

1. Images were loaded with Pillow, corrected for EXIF orientation and converted to RGB. Only the first frame of animated GIFs was kept.
2. Each image was scaled to fit 240x240 with Lanczos resampling and padded with the median colour of its border, so no image was stretched or cropped.
3. Text was extracted with EasyOCR from both the original and the resized image. The similarity between the two is recorded as `Readability`, and memes below 0.6 are flagged in `Low_Readability`.
4. Near-duplicates were found with a perceptual hash (Hamming distance of 5 or less), within and across datasets. They are marked in the sheet, not removed.
5. Files were renamed to `<CODE>_<number>` in the natural order of the original file names.

## Citation

The images and annotations belong to their original authors and are shared here for research purposes only. If you use this data, please cite the original papers:

- **HarMeme**: Shraman Pramanick, Dimitar Dimitrov, Rituparna Mukherjee, Shivam Sharma, Md. Shad Akhtar, Preslav Nakov and Tanmoy Chakraborty. 2021. Detecting Harmful Memes and Their Targets. In Findings of the Association for Computational Linguistics: ACL-IJCNLP 2021.
- **MUTE**: Eftekhar Hossain, Omar Sharif and Mohammed Moshiul Hoque. 2022. MUTE: A Multimodal Dataset for Detecting Hateful Memes. In Proceedings of the 2nd Conference of the Asia-Pacific Chapter of the ACL and the 12th International Joint Conference on NLP: Student Research Workshop (AACL-IJCNLP 2022).
- **MemoSen**: Eftekhar Hossain, Omar Sharif and Mohammed Moshiul Hoque. 2022. MemoSen: A Multimodal Dataset for Sentiment Analysis of Memes. In Proceedings of the Thirteenth Language Resources and Evaluation Conference (LREC 2022).
