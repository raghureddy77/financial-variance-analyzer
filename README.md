# Financial Variance Analyzer

A Streamlit app that ingests Budget vs Actuals Excel data, highlights variances with
color coding, generates AI-written CFO commentary via the Claude API, and exports
stakeholder-ready PowerPoint and PDF reports.

---

## Quick Start

```bash
# 1. clone / unzip the project
cd financial-variance-analyzer

# 2. create & activate virtual environment
python -m venv venv
source venv/bin/activate        # Windows: venv\Scripts\activate

# 3. install dependencies
pip install -r requirements.txt

# 4. add your Anthropic API key
echo "ANTHROPIC_API_KEY=sk-ant-..." > .env

# 5. generate the sample data file
python create_sample_data.py

# 6. run the app
streamlit run app.py
```

The app opens at **http://localhost:8501**.

---

## Project Structure

```
financial-variance-analyzer/
├── app.py                  # Streamlit UI
├── variance_engine.py      # Business logic — loading, validation, variance calc
├── ai_commentary.py        # Claude API integration — CFO narrative generation
├── report_exporter.py      # PowerPoint (python-pptx) + PDF (fpdf2) export
├── create_sample_data.py   # One-time script to generate sample Excel file
├── sample_data/
│   └── budget_vs_actuals.xlsx
├── exports/                # (auto-created) downloaded report cache
├── requirements.txt
├── .env                    # API key — never commit
└── .gitignore
```

---

## Expected Excel Format

| Column        | Type   | Notes                          |
|---------------|--------|--------------------------------|
| Category      | string | e.g. Revenue, COGS, OpEx       |
| Sub-Category  | string | e.g. Product Sales             |
| Budget ($)    | number | Budget amount                  |
| Actuals ($)   | number | Actual amount                  |

Variance columns are computed automatically.

---

## Features

| Feature | Detail |
|---|---|
| Variance engine | Auto-computes variance $, %, status (Favorable / Adverse / On Track) |
| Color-coded table | Green / Red / Blue row highlighting |
| Interactive charts | Horizontal bar + grouped bar via Plotly |
| AI commentary | Claude writes 3-4 paragraph CFO narrative |
| PowerPoint export | 5-slide deck — cover, KPIs, table, movers, commentary |
| PDF export | Single-page stakeholder report |
| Fallback mode | Works without API key (rule-based commentary) |

---

## Environment Variables

| Variable | Required | Description |
|---|---|---|
| `ANTHROPIC_API_KEY` | Optional | Enables AI commentary; app falls back gracefully if absent |

---

## Stack

- **Streamlit** — UI framework
- **Pandas** — data wrangling
- **OpenPyXL** — Excel ingestion
- **Plotly** — interactive charts
- **python-pptx** — PowerPoint generation
- **fpdf2** — PDF generation
- **Anthropic Python SDK** — Claude API
