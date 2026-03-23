# 🤖 COGS Variance Commentary Generator
> AI-powered Python tool that auto-generates boardroom-ready COGS variance commentary from Excel data using the **Claude API**.

---

## What It Does

Traditional COGS variance commentary takes a financial analyst 30–60 minutes per period — reading the data, identifying top drivers, and writing structured narrative. This tool does it in **under 10 seconds**.

You provide a standard Excel COGS variance file (Actual vs. Budget vs. Prior Period). The tool reads it, computes variances, and sends structured JSON to Claude, which returns a concise, professional 3-paragraph commentary ready for the CFO deck.

**Sample Output:**

```
COGS VARIANCE COMMENTARY — Q1 FY2025
============================================================

AI-GENERATED COMMENTARY (Claude API)
------------------------------------------------------------
Total COGS for Q1 FY2025 came in at ₹884.35 Lakhs, representing an adverse
variance of ₹56.35 Lakhs (+6.8%) against the budget of ₹828.00 Lakhs. On a
year-on-year basis, COGS increased by ₹78.35 Lakhs (+9.7%) versus the prior
quarter actuals of ₹806.00 Lakhs...

Cost Category                    Budget     Actual   Var (₹L)   Var %
--------------------------------------------------------------------
Raw Materials                   480.00    512.40     32.40   6.7% ▲
Direct Labour                   120.00    115.60     -4.40  -3.7% ▼
Manufacturing Overhead           95.00    108.75     13.75  14.5% ▲
Packaging & Logistics            60.00     72.30     12.30  20.5% ▲
...
```

---

## Architecture

```
Excel File (.xlsx)
      │
      ▼
┌─────────────────────┐
│   pandas reader     │  ← Reads Actual, Budget, Prior Q
│   variance engine   │  ← Computes variances & % in Python
└─────────────────────┘
      │  structured JSON
      ▼
┌─────────────────────┐
│   Claude API        │  ← claude-opus-4-5
│   (Anthropic)       │  ← Senior Financial Controller persona
└─────────────────────┘
      │  prose commentary
      ▼
┌─────────────────────┐
│   output/           │  ← .txt file with commentary + table
│   commentary.txt    │
└─────────────────────┘
```

---

## Quickstart

### 1. Clone & install

```bash
git clone https://github.com/YOUR_USERNAME/cogs-commentary-ai.git
cd cogs-commentary-ai
pip install -r requirements.txt
```

### 2. Set your Anthropic API key

```bash
export ANTHROPIC_API_KEY="sk-ant-..."
```

Get your API key from [console.anthropic.com](https://console.anthropic.com).

### 3. Generate the sample Excel file

```bash
python create_sample_data.py
```

This creates `sample_data/COGS_Variance_Q1FY25.xlsx` with realistic Q1 FY2025 COGS data.

### 4. Run the tool

```bash
python cogs_commentary.py \
  --file sample_data/COGS_Variance_Q1FY25.xlsx \
  --period "Q1 FY2025" \
  --output output/commentary.txt
```

Commentary is printed to the terminal and saved to `output/commentary.txt`.

---

## CLI Reference

```
python cogs_commentary.py [OPTIONS]

Options:
  -f, --file      Path to COGS variance Excel file  [default: sample_data/COGS_Variance_Q1FY25.xlsx]
  -p, --period    Reporting period label             [default: Q1 FY2025]
  -o, --output    Output file path                   [default: output/commentary.txt]
  --api-key       Anthropic API key (or set ANTHROPIC_API_KEY env var)
```

---

## Excel Format Expected

The tool reads row 2 as the header and expects **columns A–H**:

| Column | Field             | Example         |
|--------|-------------------|-----------------|
| A      | Cost Category     | Raw Materials   |
| B      | Budget (₹L)      | 480.00          |
| C      | Actual (₹L)      | 512.40          |
| D      | Variance (₹L)    | *(computed)*    |
| E      | Var %             | *(computed)*    |
| F      | Prior Q (₹L)     | 465.20          |
| G      | YoY Var (₹L)     | *(computed)*    |
| H      | YoY Var %         | *(computed)*    |

Columns D, E, G, H can be Excel formulas or left blank — the tool computes them from B, C, F.

---

## Claude Prompt Design

The system prompt instructs Claude to act as a **Senior Financial Controller** and return commentary in exactly 3 paragraphs:

1. **Executive Summary** — headline total COGS vs budget and prior period
2. **Key Drivers** — top 2–3 variances with business reasoning
3. **Forward Observation** — risk flags and recommended actions

The model receives a structured JSON payload (not raw cell values), making the prompt deterministic and easy to audit.

---

## Extending the Tool

| Use Case | What to change |
|---|---|
| Monthly P&L commentary | Add Revenue and GP rows, adjust system prompt |
| PowerPoint output | Replace `save_output()` with `python-pptx` writer |
| Email delivery | Add `smtplib` or SendGrid call at the end |
| Multi-entity | Loop over files in a directory, batch to Claude API |
| Different currency | Change `₹ Lakhs` to `$M` or `€K` in the prompt |

---

## Project Structure

```
cogs-commentary-ai/
├── cogs_commentary.py       ← Main script (reader + Claude caller + output)
├── create_sample_data.py    ← Generates demo Excel file
├── requirements.txt
├── sample_data/
│   └── COGS_Variance_Q1FY25.xlsx
└── output/
    └── commentary.txt       ← Sample generated commentary
```

---

## Requirements

- Python 3.10+
- Anthropic API key ([get one here](https://console.anthropic.com))
- Dependencies: `anthropic`, `pandas`, `openpyxl`

---

## Author

**Ayan** — Financial Analyst | AI Automation Enthusiast  
Building AI-first finance tooling at the intersection of LLMs and FP&A.

[![LinkedIn](https://img.shields.io/badge/LinkedIn-Connect-blue)](https://linkedin.com/in/YOUR_PROFILE)

---

## License

MIT — use freely, attribution appreciated.
