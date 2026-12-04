# HAMLET: Human vs AI Meme Labelling Evaluation Test

*To offend or not to offend.*

This repository contains the meme data for our thesis, which compares how humans and AI models judge offensive content in memes. It brings together available datasets. Every image has been standardised to 240x240 PNG, and every meme is described in one master sheet (`memes_master.xlsx`, also provided as `memes_master.csv`).

## Datasets

| Dataset | Description | Memes | Labelled | Text languages |
|---|---|---|---|---|
| HarMeme | Harmful memes on COVID-19 (Harm-C) and US politics (Harm-P) | 7,096 | 7,013 | English |
| MUTE | Hateful memes in Bengali and code-mixed Bengali-English | 4,369 | 4,156 | Bengali, English |
| MemoSen | Sentiment of memes in Bengali and code-mixed Bengali-English | 4,369 | 4,368 | Bengali, English |
| MIMOSA | Aggression memes in Bengali, labelled by aggression target | 4,848 | 4,848 | Bengali, English |

## Repository structure

Images are on Hugging Face: [NirvanaPrimarch/HAMLET](https://huggingface.co/datasets/NirvanaPrimarch/HAMLET).

```
images/<Dataset>/   processed images, named <CODE>_00001.png
memes_master.xlsx   master sheet
memes_master.csv    master sheet in CSV format (UTF-8)
notebooks/          notebook for loading the data
src/                processing code and configuration
qa/                 quality-check outputs
```

## Labels

Each dataset keeps its original label in the `Type` column. `Binary_Label` puts every dataset on the same 0/1 scale: 1 means offensive, or negative for MemoSen.

| Dataset | Original label | Type | Binary_Label |
|---|---|---|---|
| HarMeme | not harmful | harmless | 0 |
| HarMeme | somewhat harmful | partially harmful | 1 |
| HarMeme | very harmful | very harmful | 1 |
| MUTE | hate | hate | 1 |
| MUTE | not-hate | not-hate | 0 |
| MemoSen | positive | positive | 0 |
| MemoSen | negative | negative | 1 |
| MemoSen | neutral | neutral | 0 |
| MIMOSA | political aggression | political aggression | 1 |
| MIMOSA | gendered aggression | gendered aggression | 1 |
| MIMOSA | religious aggression | religious aggression | 1 |
| MIMOSA | others | others | 1 |
| MIMOSA | non-aggressive | non-aggressive | 0 |

## Citation

The images and annotations belong to their original authors and are shared here for research purposes only. If you use this data, please cite the original papers:

- **HarMeme**: Shraman Pramanick, Dimitar Dimitrov, Rituparna Mukherjee, Shivam Sharma, Md. Shad Akhtar, Preslav Nakov and Tanmoy Chakraborty. 2021. Detecting Harmful Memes and Their Targets. In Findings of the Association for Computational Linguistics: ACL-IJCNLP 2021.
- **MUTE**: Eftekhar Hossain, Omar Sharif and Mohammed Moshiul Hoque. 2022. MUTE: A Multimodal Dataset for Detecting Hateful Memes. In Proceedings of the 2nd Conference of the Asia-Pacific Chapter of the ACL and the 12th International Joint Conference on NLP: Student Research Workshop (AACL-IJCNLP 2022).
- **MemoSen**: Eftekhar Hossain, Omar Sharif and Mohammed Moshiul Hoque. 2022. MemoSen: A Multimodal Dataset for Sentiment Analysis of Memes. In Proceedings of the Thirteenth Language Resources and Evaluation Conference (LREC 2022).
- **MIMOSA**: Shawly Ahsan, Eftekhar Hossain, Omar Sharif, Avishek Das, Mohammed Moshiul Hoque and M. Ali Akber Dewan. 2024. A Multimodal Framework to Detect Target Aware Aggression in Memes. In Proceedings of the 18th Conference of the European Chapter of the Association for Computational Linguistics (EACL 2024), pages 2487-2500.
