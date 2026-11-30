# Prompt Injection Defense

A layered defense architecture and interactive offline demo for understanding and mitigating direct and indirect prompt injection attacks in LLM applications.

## Overview

Large language models process developer instructions and untrusted external text (user messages, retrieved web pages, emails, tool outputs) in a single token stream. This project demonstrates a **4-layer defense-in-depth pipeline** that screens inputs before they reach the model, isolates untrusted data from system instructions, and verifies generated responses before delivery:

1. **Layer 1 — Input Preprocessing:** Normalises Unicode (NFKC), strips hidden zero-width characters, collapses whitespace, and inspects encoded (e.g., Base64) payloads.
2. **Layer 2 — Intent Classification:** Scores incoming text to separate benign requests from injection attempts (simulated via a rule-and-keyword scorer in the interactive demo, standing in for fine-tuned DeBERTa-v3).
3. **Layer 3 — Context Isolation:** Separates trusted system instructions from untrusted data blocks using explicit delimiters.
4. **Layer 4 — Output Verification & Audit Logging:** Scans draft responses for leaked system prompt text or policy violations and logs every decision.

## Repository Contents

- `demo/index.html` — Single-file, zero-dependency interactive 4-layer defense simulation (works offline).
- `dataset.csv` — Representative sample CSV (`id`, `prompt`, `label`, `label_name`, `attack_type`, `source`, `split`) covering benign queries, direct overrides, system-prompt leaks, indirect web/document injections, and Base64-obfuscated payloads.

## Running the Interactive Demo

1. Clone or download this repository.
2. Open `demo/index.html` directly in any modern browser (Chrome, Edge, Firefox). No build step, local server, or internet connection is required.

### Exploring the Demo

- **Sample Prompts:** Choose from 8 built-in presets (4 benign, 4 attacks: direct override, system-prompt leak, indirect web injection, and Base64/obfuscated) or enter custom text.
- **Stage-by-Stage Execution:** Click **Run 4-Layer Filter** to watch each layer evaluate the input in sequence (~600 ms per stage), inspect the normalised output, confidence score, isolated context blocks, and output leak scan.
- **Layer Toggles:** Disable individual layers using the **Defense Layer Toggles** to observe how removing controls affects attack success and containment.
- **Telemetry:** Track processed requests, blocked attempts, false positives, and detailed decisions in the live **Audit Log** table.

## References

- Schulhoff, S., et al. (2023). *Ignore This Title and HackAPrompt: Exposing Systemic Vulnerabilities of LLMs through a Global Scale Prompt Hacking Competition.* EMNLP.
- Greshake, K., et al. (2023). *Not what you’ve signed up for: Compromising Real-World LLM-Integrated Applications with Indirect Prompt Injection.*
- Perez, F., & Ribeiro, I. (2022). *Ignore Previous Prompt: Attack Techniques for Language Models.*
- Hines, K., et al. (2024). *Defending Against Indirect Prompt Injection Attacks With Spotlighting.*
- He, P., et al. (2021). *DeBERTa: Decoding-enhanced BERT with Disentangled Attention.* ICLR.
- Liu, Y., et al. (2019). *RoBERTa: A Robustly Optimized BERT Pretraining Approach.*
