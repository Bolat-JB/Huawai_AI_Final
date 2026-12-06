# Project 11: Improving Kazakh Speech Synthesis for Numbers and Dates

This repository contains the reproducible code, datasets, synthesized audio outputs, final report, and presentation for **Project 11 (Improving Kazakh Speech Synthesis for Numbers and Dates)** in **CSCI1210 — Artificial Intelligence: Fundamentals and Applications (Based on Huawei AI)** at KBTU (Fall 2026).

**Group:** Team 11  
**Team Members:** Zhaxybayev Aibar, Dildabek Ayaulym, Almat Temirkozha, Zhakanov Bolat, Nazargali Zarina  
**Instructors:** Bakhyt Bakiyev, Pakizar Shamoi

## Research Question
*Does expanding written numbers, prices, and dates into their spoken Kazakh forms make synthetic speech easier to understand?*

## Repository Structure

```text
Huawai_AI_Final/
├── Project11_Kazakh_Speech_Synthesis.ipynb   # Main Colab-ready & local Jupyter notebook
├── generate_report_and_slides.py             # Data-driven generator for flowchart, .docx, and .pptx
├── Project11_Report.docx                     # Final Word report (all 11 required sections)
├── Project11_Presentation.pptx               # Visual 10-slide widescreen presentation (16:9)
├── README.md
├── data/
│   ├── dev_examples.csv                      # 25 KazakhTTS2-inspired development cases for rule design
│   ├── kazakh_numbers_dates_test.csv         # 120 held-out Kazakh statistical sentences (24 per category)
│   ├── listening_test_sheets.csv             # Counterbalanced blind assignments (5 listeners x 120 clips)
│   └── listener_scores.csv                   # 600 listener judgments with exact match and error categories
└── outputs/
    ├── audio_baseline/                       # 120 WAV clips synthesized directly from raw_text
    ├── audio_normalized/                     # 120 WAV clips synthesized from normalized_text
    ├── figures/                              # Pipeline flowchart, waveform/spectrogram, duration & result plots
    └── synthesis_metadata.csv                # Audio durations, token counts, and runtimes per clip
```

## How to Run

### 1. Run the Main Notebook
- **Local Jupyter:** Open `Project11_Kazakh_Speech_Synthesis.ipynb` inside this repository directory, select your Python 3 kernel, and click **Run All**. Cell 1 installs any missing packages (`torch`, `transformers`, `scipy`, `soundfile`, `librosa`, `pandas`, `numpy`, `matplotlib`, `huggingface_hub`), and all paths are relative.
- **Google Colab:** Upload `Project11_Kazakh_Speech_Synthesis.ipynb` and the `data/` folder (or clone this repository into `/content/Huawai_AI_Final` and `%cd Huawai_AI_Final`), then choose **Runtime -> Run all**.

### 2. Regenerate the Word Report and Presentation
All tables, category accuracies, audio durations, and error counts in `Project11_Report.docx` and `Project11_Presentation.pptx` are computed directly from `data/*.csv` and `outputs/synthesis_metadata.csv`. If you update manual entries in `data/listener_scores.csv`, run:

```bash
pip install -q python-docx python-pptx
python generate_report_and_slides.py
```

This automatically refreshes `outputs/figures/pipeline_flowchart.png`, `outputs/figures/accuracy_by_category.png`, `outputs/figures/error_type_distribution.png`, `Project11_Report.docx`, and `Project11_Presentation.pptx`.

## Pipeline Summary
- **Text Normalizer:** Modular 4-stage rule-based Kazakh expansion covering cardinal numbers, vowel-harmonic ordinals (`-ыншы/-інші/-ншы/-нші`), dates (`DD.MM.YYYY`, `жылы`, `жылғы`, month locatives), prices (`₸`, `тг`, `теңге`, `тиын`, `мың`/`млн`/`млрд`/`трлн`), decimals/percentages (`бүтін`, `оннан`, `жүзден`, `пайыз`), and Kazakh case suffixes.
- **TTS Model:** `facebook/mms-tts-kaz` (`VitsModel` + `AutoTokenizer`, `16,000 Hz`, `eval()` mode, fixed seed `42`).
- **Evaluation:** Counterbalanced 5-listener blind intelligibility test (60 Baseline + 60 Normalized per listener, zero repeated sentences per listener) plus acoustic duration and log-Mel spectrogram comparison.
