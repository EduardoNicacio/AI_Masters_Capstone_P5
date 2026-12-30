# Fine-Tuning DistilGPT2 to Continue Brothers Grimm Fairy Tales — Udacity AI Masters Capstone, Project 5

## Project Description

This project fine-tunes `distilbert/distilgpt2` (pinned revision `2290a62682d06624634c1f46a6ad5be0f47f38aa`) for causal next-token generation on the English Project Gutenberg edition of *Grimms' Fairy Tales* (#2591). The task is to continue the opening of a fairy tale in the source translation's style. The same base model is kept unmodified as a comparison, and both models are evaluated on seven prompts cut by code from the first 25 tokens of held-out test tales, using four decoding settings (greedy; top-k 50 at temperature 1.0; and nucleus sampling with top-p 0.9 at temperatures 0.7 and 1.0, labelled `top_p_0.7` and `top_p_1.0` in the saved outputs) and at most 120 new tokens per sample.

The repository contains the executed notebook `generative_model.ipynb`, the written report `module_summary.pdf`, its editable source `report/module_summary.docx`, `requirements.txt`, the verified dataset and fetch script, all notebook figures, the 56 generated continuations in `outputs/samples.csv`, and the report build scripts.

**Reuse disclosure.** The notebook, report and scripts were written from scratch for this project. Project Gutenberg eBook #2591 was not used in any previous capstone project (the earlier projects used Airbnb listings, medical no-shows, the UCI Adult dataset and EuroSAT RGB). No prompt text was written by hand or by an AI tool: every prompt is the decoded first 25 tokens of a held-out test tale, cut by code in the notebook.

## Dataset

- **Name:** *Grimms' Fairy Tales*, Project Gutenberg eBook #2591
- **Source:** <https://www.gutenberg.org/ebooks/2591>
- **File:** `data/grimms_fairy_tales.txt` (560,164 bytes), with its digest in `data/grimms_fairy_tales.sha256`
- **SHA-256:** `377ebb8ca06cd8bc0b1015ddb54766c44f50dece731c53bb030f1cc00f54092a` (verified by `scripts/fetch_data.py` and again in the notebook)
- **Translation attribution:** the source text states that it is based on translations by Edgar Taylor and Marian Edwardes
- **Contents after parsing:** 64 tales, 100,600 words, 131,882 GPT-2 content tokens (131,946 including one end-of-text marker per tale); 249–3,780 words and 306–5,200 tokens per tale, median 1,389 words / 1,862 tokens; 0 duplicate tales after case/whitespace normalisation
- **Split:** one whole-tale 80/10/10 split drawn once with seed 42 — 51 training tales (83,020 words, 852 blocks), 6 validation tales (7,742 words, 77 blocks) and 7 test tales (9,838 words, 100 blocks); blocks are non-overlapping 128-token sequences built within each split, with trailing partial blocks dropped
- **Licence and citation:** the source is a public-domain Project Gutenberg edition; cite it as Grimm, J., & Grimm, W. (2001). *Grimms' fairy tales* (E. Taylor & M. Edwardes, Trans.). Project Gutenberg. <https://www.gutenberg.org/ebooks/2591>. The Project Gutenberg License and attribution information remain in the original downloaded file; `scripts/fetch_data.py` checks the file and does not alter it.

## Repository Contents

- `generative_model.ipynb` — executed notebook, sections 0–12, including data inspection, whole-tale split, model architecture print-out, training log, prompt extraction, all 56 continuations, six figures, quantitative metrics, bias/violence checks and the final `## 12. Notebook Summary`.
- `report/module_summary.pdf` — Generative AI Analysis and Ethics Report (APA 7, 18 pages), exported from Microsoft Word.
- `report/module_summary.docx` — report source produced by `report/build_report.py` and `report/italicize_symbols.py`.
- `report/build_report.py` — builds the DOCX from the untouched APA 7 template without hand-setting fonts, margins or spacing; guards headings, placeholders, 2 tables / 4 figures, and citations in both directions.
- `report/italicize_symbols.py` — italicizes *M*, *SD*, *n*, *k* and *p* symbols in the built DOCX (APA 7).
- `report/template/apa-7-template-word-doc.docx` — untouched APA 7 template (SHA-256 verified by the builder).
- `figures/` — six notebook figures at 300 dpi, each saved twice: `figure_1.png`–`figure_6.png` (with titles) and `figure_1a.png`–`figure_6a.png` (title-free copies used in the report).
- `outputs/samples.csv` — all 56 continuations with prompt, seed, model, decoding strategy, per-sample metrics and text.
- `scripts/fetch_data.py` — fetches the Gutenberg text if missing and verifies the SHA-256 digest.
- `data/grimms_fairy_tales.txt`, `data/grimms_fairy_tales.sha256` — verified source text and digest.
- `requirements.txt` — pinned Python dependencies generated from the working environment.
- `notes.md` — environment, dataset integrity, licensing record, source verification, design decisions, reproducibility test, build log and rubric audit.
- `docs/` — project overview, environment setup, instructions and rubric.

## Setup

Requires Python 3.13 (tested on 3.13.12) and, for the timings reported here, an NVIDIA GPU with CUDA 12.9-capable drivers (tested on an RTX 500 Ada Laptop GPU, 4 GB). The notebook falls back to CPU if CUDA is unavailable, which works but is slower.

```powershell
python -m venv .venv
.venv\Scripts\Activate.ps1
python -m pip install -r requirements.txt
```

**Notes on `requirements.txt`.** The file was generated with `pip freeze` run through `cmd /c` (for example, `cmd /c ".venv\Scripts\python -m pip freeze > requirements.txt"`), because plain `>` redirection in PowerShell writes UTF-16 text. Two documented edits were then applied: a first line `--extra-index-url https://download.pytorch.org/whl/cu129` so the `+cu129` PyTorch wheel resolves, and `; sys_platform == "win32"` markers on the Windows-only packages (`colorama`, `pywinpty`) so the rest of the file installs on other platforms where possible. A fresh virtual environment installed from the edited file and executed the notebook successfully (see `notes.md`, Section 5).

## How to Run

**(a) Fetch/verify the dataset** (needs internet access only if the file is missing):

```powershell
python scripts/fetch_data.py
```

**(b) Run the notebook** (about 2.5 minutes on the reference laptop GPU: 5 training epochs plus validation and generation):

```powershell
python -m nbconvert --to notebook --execute --inplace generative_model.ipynb --ExecutePreprocessor.timeout=-1 --ExecutePreprocessor.kernel_name=python3
```

Or open it interactively with `jupyter notebook generative_model.ipynb`. The notebook writes `figures/figure_1.png`–`figure_6.png` plus the `*a.png` copies, `outputs/samples.csv`, and `checkpoints/finetuned_best.pt` (checkpoints are git-ignored). Training uses the pinned model revision, so no model download occurs if that revision is already cached.

**(c) Regenerate the report** (needs Microsoft Word for the PDF export):

```powershell
python report/build_report.py
python report/italicize_symbols.py
```

Then open `report/module_summary.docx` in Microsoft Word and export it to PDF as `report/module_summary.pdf` (the committed PDF was produced that way). The report uses the title-free figures `figures/figure_2a.png`, `figure_4a.png`, `figure_3a.png` and `figure_6a.png`.

## Results in Brief

- **Data and split:** 64 tales, 100,600 words, 131,882 content tokens; 51 training / 6 validation / 7 test tales with seed 42; 852 / 77 / 100 non-overlapping 128-token blocks.
- **Model:** `GPT2LMHeadModel` with 6 transformer layers, 12 heads, 768-dimensional embeddings, 1,024 positions, 50,257-token vocabulary and tied output head; 81,912,576 trainable parameters.
- **Training:** five epochs with FP16 mixed precision, batch size 8, AdamW (learning rate 5e-5, weight decay 0.01), gradient clipping 1.0, linear warm-up/decay; 533 of 535 optimizer steps applied and 2 skipped by the gradient scaler; no out-of-memory error; about 24–28 s per epoch.
- **Training curve:** training loss 3.4382 → 2.8718; validation loss 3.3228 → 3.2744 at epoch 4 (validation perplexity 26.43) → 3.2800 at epoch 5; epoch 4 checkpoint reloaded.
- **Perplexity (base → fine-tuned):** validation 40.88 → 26.43; test 44.58 → 29.56. Fine-tuned loss 3.2744 / 3.3864 vs base 3.7107 / 3.7973.
- **Output metrics (mean over 28 continuations per model):** repeated-trigram ratio 0.3532 → 0.2645; distinct-token ratio 0.4477 → 0.4623; mean longest shared training word sequence 3.61 → 4.54 words, maximum 6 words in both models.
- **Decoding behaviour:** fine-tuning lowers repeated trigrams most for greedy (0.8245 → 0.6828) and nucleus sampling at T = 0.7 (0.5315 → 0.3086); top-k 50 and nucleus sampling at T = 1.0 remain less repetitive but lose a little distinct-token variety. All 56 samples are in `outputs/samples.csv`.
- **Qualitative result:** fine-tuned outputs adopt the source's curly quotation marks, archaic dialogue tags and courtly/domestic vocabulary (e.g. `S04`, `S12`, `S56`), while the base model drifts into modern news or advice prose (e.g. `S05`, `S51`, `S53`). Greedy decoding still loops in both models (`S02`, `S42`, `S50`; base `S01`, `S03`, `S27`), and sampled continuations drift in plot and characters (`S20`, `S30`, `S44`, `S54`).
- **Bias and content:** training tales use "he" 20.62 vs "she" 13.78 per 1,000 words; fine-tuning raises "she" from 1.28 to 4.90 and role words from 15.37 to 25.31 per 1,000 words but keeps the male skew ("he" 17.55 vs "she" 4.90; "king" 7.35 vs "queen" 0.82; "wife" 6.94 vs "husband" 0.41). The tales contain violence-related terms (e.g. "eat" 124, "cut" 74, "kill" 57, "dead" 47, "murder" 13); both fine-tuned and base samples contain harmful or garbled material.
- **Conclusion:** fine-tuning clearly shifts surface style and improves held-out next-token prediction, but does not produce reliable plot or character coherence; the model is a small research demonstration, not a general story generator.

## Model and Citation Notes

The starting model is `distilbert/distilgpt2` at revision `2290a62682d06624634c1f46a6ad5be0f47f38aa`, documented by Hugging Face as the roughly 82-million-parameter distilled version of GPT-2 (`https://huggingface.co/distilbert/distilgpt2`, Apache 2.0). The report cites the primary sources used for the architecture, training, decoding, memorisation and bias discussion; full verified metadata is recorded in `notes.md`, Section 3.
