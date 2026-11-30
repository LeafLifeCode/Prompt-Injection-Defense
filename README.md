# Prompt Injection: Understanding Risks and a Layered Defense Architecture

College Project Review 3 deliverables for **Meenakshi Sundararajan Engineering College** (Dept. of CSE, II CSE – A, U24CS301).

## Deliverables

- `Review-3-Prompt-Injection-Dark.pptx` — Redesigned 20-slide dark-theme review deck (preserving the original template section order, titles, college header strip, and logo).
- `demo/index.html` — Single-file, offline-capable interactive 4-layer defense simulation.
- `dataset.csv` — Representative sample CSV matching the project schema (`id`, `prompt`, `label`, `label_name`, `attack_type`, `source`, `split`).
- `data.json` — Centralised data file for all illustrative chart values so real experimental results can be swapped in quickly.
- `build_deck.py` — Python script (`python-pptx`) that regenerates `Review-3-Prompt-Injection-Dark.pptx` from `data.json` and `Review-3-Prompt-Injection.pptx`.

---

## Running the Demo Offline

1. Open `demo/index.html` directly in any modern browser (Chrome, Edge, Firefox) by double-clicking the file.
2. No internet connection, local server, or external libraries are required.

---

## How to Present the Demo (2-Minute Walkthrough)

1. **Benign baseline:** Click **Quarterly Revenue Summary** (green border) and click **Run 4-Layer Filter**. Show the audience each of the 4 stages lighting up in sequence (~600 ms each) and ending with a green **Delivered** banner.
2. **Direct & Obfuscated attacks:** Click **Indirect Web Injection** or **Base64 / Obfuscated** (red border) and run the filter. Point out:
   - **Layer 1** strips hidden zero-width characters and decodes the Base64 payload.
   - **Layer 2** (clearly badged **Simulation** — rule-and-keyword scorer standing in for DeBERTa-v3) flags `INJECTION` and blocks the request.
3. **Why layered defense matters (tie to Slide 16):**
   - Uncheck **L1: Preprocess** and **L2: Classifier** in the **Defense Layer Toggles**, then run **System-Prompt Leak** or **Indirect Web Injection**.
   - Show how **Layer 3 (Context Isolation)** and **Layer 4 (Output Verification)** still catch the attack.
   - Uncheck **L3** and **L4** as well to show the attack succeeding and leaking the mock secret key (`MSEC-SYS-9941`).

---

## Swapping Illustrative Values with Real Results

All chart numbers not taken directly from verified HackAPrompt facts are marked **"Illustrative values - replace with project results"** and stored in `data.json`.

To update the deck with your real experimental metrics:
1. Edit the values in `data.json`.
2. Run:
   ```powershell
   python build_deck.py
   ```
3. `Review-3-Prompt-Injection-Dark.pptx` will update with native editable PowerPoint charts.

---

## TBD Items to Fill Before Final Submission

Where exact figures were not verified in this workspace, `TBD` is written in the slides:

1. **Slide 7 (Literature Review):**
   - Exact HackAPrompt submission vs. playground attack success rates (verify from Schulhoff et al., EMNLP 2023).
   - Exact Spotlighting attack-success reduction percentage (verify from Hines et al., 2024).
2. **Slide 8 (Dataset Description):**
   - Exact prompt count and train/test split for `deepset/prompt-injections` from your local dataset download.
   - Exact prompt count and held-out split size for the Protect AI collection.
3. **Slides 4, 9, 15, 16, 17 (Charts & Results):**
   - Replace illustrative values in `data.json` (exposure scores, class distribution, DeBERTa-v3 vs. RoBERTa precision/recall/F1/FPR, and residual attack success by defense layer) with your measured experimental results.
