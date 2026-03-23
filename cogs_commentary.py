"""
COGS Variance Commentary Generator
====================================
Reads an Excel COGS variance file, extracts structured data,
and uses the Claude API to produce a professional finance commentary.

Usage:
    python cogs_commentary.py --file sample_data/COGS_Variance_Q1FY25.xlsx \
                               --period "Q1 FY2025" \
                               --output output/commentary.txt
"""

import argparse
import json
import os
import sys
from pathlib import Path

import anthropic
import pandas as pd


# ── Config ────────────────────────────────────────────────────────────────────

DEFAULT_MODEL  = "claude-opus-4-5"
MAX_TOKENS     = 1500
SYSTEM_PROMPT  = """You are a Senior Financial Controller at a manufacturing company.
Your task is to write concise, boardroom-ready COGS variance commentary based on 
structured financial data provided in JSON format.

Guidelines:
- Lead with the headline number (total COGS vs budget and prior period).
- Explain the top 2-3 drivers of variance in plain business language.
- Call out favourable variances explicitly.
- Flag any items that warrant management attention.
- Use ₹ Lakhs as the unit throughout.
- Keep the commentary to 200–250 words, structured in 3 paragraphs:
  1. Executive summary (total variance)
  2. Key drivers (line-by-line analysis)
  3. Forward-looking observation / risk flag

Respond ONLY with the commentary text — no headers, no markdown, no preamble."""


# ── Excel Reader ──────────────────────────────────────────────────────────────

def read_cogs_excel(filepath: str) -> dict:
    """
    Reads the COGS variance Excel sheet and returns a structured dict.
    Expects columns: Cost Category, Budget (₹L), Actual (₹L),
                     Variance (₹L), Var %, Prior Q (₹L), YoY Var (₹L), YoY Var %
    """
    df = pd.read_excel(
        filepath,
        sheet_name=0,
        header=1,        # Row 2 is the header (0-indexed = 1)
        usecols="A:H",
    )

    # Rename columns defensively
    df.columns = [
        "category", "budget", "actual",
        "variance", "var_pct",
        "prior_q", "yoy_var", "yoy_var_pct",
    ]

    # Drop empty / total rows — keep only data rows
    df = df[df["category"].notna()].copy()
    df = df[~df["category"].str.upper().str.contains("TOTAL", na=False)]

    # Convert to numeric safely
    for col in ["budget", "actual", "variance", "var_pct", "prior_q", "yoy_var", "yoy_var_pct"]:
        df[col] = pd.to_numeric(df[col], errors="coerce")

    # Build structured payload — calculate variances from raw values
    line_items = []
    for _, row in df.iterrows():
        budget  = round(float(row["budget"]),  2) if pd.notna(row["budget"])  else None
        actual  = round(float(row["actual"]),  2) if pd.notna(row["actual"])  else None
        prior_q = round(float(row["prior_q"]), 2) if pd.notna(row["prior_q"]) else None

        variance    = round(actual - budget,  2)         if (actual is not None and budget  is not None) else None
        var_pct     = round((variance / budget) * 100, 1) if (variance is not None and budget  and budget != 0) else None
        yoy_var     = round(actual - prior_q, 2)         if (actual is not None and prior_q is not None) else None
        yoy_var_pct = round((yoy_var / prior_q) * 100, 1) if (yoy_var is not None and prior_q and prior_q != 0) else None

        line_items.append({
            "category":    row["category"],
            "budget":      budget,
            "actual":      actual,
            "variance":    variance,
            "var_pct":     var_pct,
            "prior_q":     prior_q,
            "yoy_var":     yoy_var,
            "yoy_var_pct": yoy_var_pct,
        })

    t_budget = round(df["budget"].sum(), 2)
    t_actual = round(df["actual"].sum(), 2)
    t_prior  = round(df["prior_q"].sum(), 2)
    totals = {
        "budget":      t_budget,
        "actual":      t_actual,
        "variance":    round(t_actual - t_budget, 2),
        "prior_q":     t_prior,
        "yoy_var":     round(t_actual - t_prior, 2),
        "var_pct":     round(((t_actual - t_budget) / t_budget) * 100, 1) if t_budget else 0,
        "yoy_var_pct": round(((t_actual - t_prior) / t_prior) * 100, 1) if t_prior else 0,
    }

    return {"line_items": line_items, "totals": totals}


# ── Claude Commentary Generator ───────────────────────────────────────────────

def generate_commentary(cogs_data: dict, period: str, api_key: str | None = None) -> str:
    """
    Sends COGS data to Claude and returns the generated commentary.
    Uses ANTHROPIC_API_KEY env var if api_key not provided.
    """
    client = anthropic.Anthropic(api_key=api_key or os.environ.get("ANTHROPIC_API_KEY"))

    user_message = f"""
Period: {period}
Unit: ₹ Lakhs

COGS Variance Data (JSON):
{json.dumps(cogs_data, indent=2)}

Please write the boardroom-ready COGS variance commentary for {period}.
"""

    message = client.messages.create(
        model=DEFAULT_MODEL,
        max_tokens=MAX_TOKENS,
        system=SYSTEM_PROMPT,
        messages=[{"role": "user", "content": user_message}],
    )

    return message.content[0].text.strip()


# ── Output Writer ─────────────────────────────────────────────────────────────

def save_output(commentary: str, cogs_data: dict, period: str, output_path: str):
    """Saves commentary + summary table to a text file."""
    totals = cogs_data["totals"]
    lines  = cogs_data["line_items"]

    header = f"COGS VARIANCE COMMENTARY — {period}\n{'=' * 60}\n"

    table_header = f"\n{'Cost Category':<28} {'Budget':>10} {'Actual':>10} {'Var (₹L)':>10} {'Var %':>7}\n"
    divider      = "-" * 68 + "\n"

    table_rows = ""
    for item in lines:
        flag = " ▲" if (item["variance"] or 0) > 0 else (" ▼" if (item["variance"] or 0) < 0 else "")
        table_rows += (
            f"{item['category']:<28}"
            f"{item['budget']:>10.2f}"
            f"{item['actual']:>10.2f}"
            f"{item['variance']:>10.2f}"
            f"{item['var_pct']:>6.1f}%"
            f"{flag}\n"
        )

    total_row = (
        f"\n{'TOTAL COGS':<28}"
        f"{totals['budget']:>10.2f}"
        f"{totals['actual']:>10.2f}"
        f"{totals['variance']:>10.2f}"
        f"{totals['var_pct']:>6.1f}%\n"
    )

    content = (
        header
        + "\nAI-GENERATED COMMENTARY (Claude API)\n"
        + "-" * 60 + "\n"
        + commentary + "\n"
        + table_header
        + divider
        + table_rows
        + divider
        + total_row
        + "\n▲ = Adverse (Actual > Budget)   ▼ = Favourable\n"
    )

    Path(output_path).parent.mkdir(parents=True, exist_ok=True)
    with open(output_path, "w", encoding="utf-8") as f:
        f.write(content)

    print(content)
    print(f"\n✅  Commentary saved to: {output_path}")


# ── CLI ───────────────────────────────────────────────────────────────────────

def main():
    parser = argparse.ArgumentParser(
        description="AI-powered COGS Variance Commentary Generator (Claude API + Python)"
    )
    parser.add_argument(
        "--file", "-f",
        default="sample_data/COGS_Variance_Q1FY25.xlsx",
        help="Path to the COGS variance Excel file",
    )
    parser.add_argument(
        "--period", "-p",
        default="Q1 FY2025",
        help="Reporting period label (e.g. 'Q1 FY2025')",
    )
    parser.add_argument(
        "--output", "-o",
        default="output/commentary.txt",
        help="Path to save the output commentary",
    )
    parser.add_argument(
        "--api-key",
        default=None,
        help="Anthropic API key (falls back to ANTHROPIC_API_KEY env var)",
    )
    args = parser.parse_args()

    # Validate file
    if not Path(args.file).exists():
        print(f"❌  File not found: {args.file}")
        sys.exit(1)

    # Read Excel
    print(f"📊  Reading: {args.file}")
    cogs_data = read_cogs_excel(args.file)

    # Generate commentary
    print(f"🤖  Calling Claude API ({DEFAULT_MODEL}) …")
    commentary = generate_commentary(cogs_data, args.period, args.api_key)

    # Save & print
    save_output(commentary, cogs_data, args.period, args.output)


if __name__ == "__main__":
    main()
