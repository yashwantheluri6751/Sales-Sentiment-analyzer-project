# Sales-Sentiment-analyzer-project
# Sales Sentiment Analyzer

Automatically analyzes customer reviews using dual-model NLP (TextBlob + VADER) and generates a professional 3-sheet Excel report with sentiment breakdown, product insights, and reviews flagged for human attention.

No API key needed. Fully open-source.

---

## What It Does

- Reads customer reviews from a CSV file (or uses built-in sample data)
- Runs dual-model sentiment analysis for higher accuracy than single-model approaches
- Generates AI-style business insights per review automatically
- Flags borderline and mixed-sentiment reviews for human attention
- Outputs a color-coded 3-sheet Excel report with charts

---

## Output Report Sheets

| Sheet | Contents |
|---|---|
| Raw Analysis | Every review with sentiment scores, label, and AI insight |
| Summary | KPI metrics and per-product sentiment breakdown |
| Dashboard | Bar chart and flagged reviews needing human review |

---

## Setup and Run (Windows)

Step 1 - Install dependencies

    pip install -r requirements.txt

Step 2 - Download TextBlob language data (one time only)

    python -m textblob.download_corpora

Step 3 - Run the analyzer

    python sentiment_analyzer.py

Uses sample_reviews.csv by default. Replace with your own CSV that has a review_text column.

---

## Tech Stack

| Tool | Purpose |
|---|---|
| Python + Pandas | Data loading and processing |
| TextBlob | Polarity-based sentiment scoring |
| VADER | Compound scoring that handles slang and punctuation |
| OpenPyXL | Excel report generation with charts |

---

## Sample Console Output

    Loading reviews...
    Analyzing sentiment...

    RESULTS SUMMARY
    Positive     XXXXXXXXXXXXXXX    6 (60.0%)
    Negative     XXXX               2 (20.0%)
    Neutral      XXXX               2 (20.0%)

    Flagged for review : 3
    Avg sentiment score: 0.187

    Report saved: sentiment_report.xlsx

---

## Business Use Case

Customer support teams manually tag thousands of reviews every week.
This tool automates that entirely - processing any volume of reviews in
seconds and surfacing only the ones that need a human eye.

---

Author: Yashwanth Eluri
LinkedIn: https://www.linkedin.com/in/yashwanth-eluri--analyst/
GitHub: https://github.com/yashwantheluri6751
