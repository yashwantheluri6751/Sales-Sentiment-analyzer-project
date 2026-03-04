"""
Sales Sentiment Analyzer
========================
Analyzes customer reviews using NLP (TextBlob + VADER) and generates
an automated Excel report with sentiment breakdown and insights.

Author : Yashwanth Eluri
GitHub : https://github.com/yashwantheluri6751
"""

import pandas as pd
from textblob import TextBlob
from vaderSentiment.vaderSentiment import SentimentIntensityAnalyzer
from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.chart import BarChart, Reference
from openpyxl.utils import get_column_letter
import os
from datetime import datetime

# ── CONFIG ────────────────────────────────────────────────────────────────────

INPUT_FILE  = "sample_reviews.csv"   # Input CSV with customer reviews
OUTPUT_FILE = "sentiment_report.xlsx" # Generated Excel report

# ── SENTIMENT ANALYSIS ────────────────────────────────────────────────────────

def analyze_sentiment(text: str) -> dict:
    """
    Dual-model sentiment analysis:
    - TextBlob  → polarity score (-1 to +1)
    - VADER     → compound score (handles slang, punctuation, emojis better)
    Final label is decided by averaging both scores.
    """
    blob      = TextBlob(str(text))
    vader     = SentimentIntensityAnalyzer()
    vader_scores = vader.polarity_scores(str(text))

    polarity  = blob.sentiment.polarity
    compound  = vader_scores["compound"]
    avg_score = (polarity + compound) / 2

    if avg_score >= 0.05:
        label = "Positive"
    elif avg_score <= -0.05:
        label = "Negative"
    else:
        label = "Neutral"

    # AI-style insight: flag reviews that need human attention
    needs_review = (
        abs(avg_score) < 0.15 or          # borderline
        len(str(text).split()) < 5 or     # too short to be confident
        "but" in str(text).lower()        # mixed sentiment signal
    )

    return {
        "textblob_score" : round(polarity, 3),
        "vader_score"    : round(compound, 3),
        "avg_score"      : round(avg_score, 3),
        "sentiment"      : label,
        "needs_review"   : "Yes" if needs_review else "No",
        "insight"        : _generate_insight(label, avg_score, text)
    }


def _generate_insight(label: str, score: float, text: str) -> str:
    """Rule-based AI insight generator — mimics what an LLM would summarise."""
    text_lower = str(text).lower()

    if label == "Positive":
        if score > 0.6:
            return "Highly satisfied — potential brand advocate"
        elif "price" in text_lower or "value" in text_lower:
            return "Positive — values pricing / affordability"
        elif "service" in text_lower or "support" in text_lower:
            return "Positive — appreciates customer service"
        else:
            return "Generally satisfied customer"

    elif label == "Negative":
        if score < -0.6:
            return "Highly dissatisfied — urgent follow-up needed"
        elif "delay" in text_lower or "late" in text_lower or "slow" in text_lower:
            return "Negative — delivery / speed issue"
        elif "quality" in text_lower or "broken" in text_lower or "damage" in text_lower:
            return "Negative — product quality concern"
        else:
            return "Dissatisfied — review required"

    else:
        return "Mixed or neutral — borderline, human review suggested"


# ── DATA LOADING ──────────────────────────────────────────────────────────────

def load_reviews(filepath: str) -> pd.DataFrame:
    """Load reviews CSV. Falls back to built-in sample data if file not found."""
    if os.path.exists(filepath):
        df = pd.read_csv(filepath)
        print(f"Loaded {len(df)} reviews from {filepath}")
    else:
        print(f"'{filepath}' not found — using built-in sample data.")
        df = _get_sample_data()
    return df


def _get_sample_data() -> pd.DataFrame:
    """20 realistic sample reviews across product categories."""
    return pd.DataFrame({
        "review_id": range(1, 21),
        "product":   ["Laptop", "Headphones", "Smartwatch", "Keyboard", "Mouse",
                      "Monitor", "Webcam", "Speaker", "Tablet", "Charger",
                      "Laptop", "Headphones", "Smartwatch", "Keyboard", "Mouse",
                      "Monitor", "Webcam", "Speaker", "Tablet", "Charger"],
        "review_text": [
            "Absolutely love this laptop! Super fast and the battery life is amazing.",
            "Sound quality is decent but the ear cushions are uncomfortable after an hour.",
            "Stopped working after 2 weeks. Very disappointed with the build quality.",
            "Great keyboard, tactile feel is satisfying. Worth every rupee.",
            "It works but nothing special. Average product for the price.",
            "Stunning display! Colors are vivid and the brightness is perfect.",
            "The webcam is blurry in low light. Not happy with the purchase.",
            "Bass is incredible. Neighbours complained which means it's doing its job!",
            "Delivery was late by 5 days and the box was damaged when it arrived.",
            "Fast charging works exactly as advertised. No complaints at all.",
            "Good laptop but the fan noise is a bit loud under heavy load.",
            "Exceptional sound quality, noise cancellation is top notch.",
            "Watch is stylish and the fitness tracking is accurate. Love it!",
            "Keys are mushy and the backlight flickers sometimes. Bit annoying.",
            "Smooth scrolling, ergonomic design. My wrist pain is gone!",
            "Monitor has a dead pixel near the corner. Hoping for a replacement.",
            "Crystal clear video, plug and play setup. Perfect for remote work.",
            "Sound cuts out randomly via Bluetooth. Very frustrating experience.",
            "iPad alternative that actually delivers. Great display and speed.",
            "Charges my laptop in 45 minutes. Compact and powerful.",
        ],
        "rating": [5, 3, 1, 5, 3, 5, 2, 5, 1, 5, 4, 5, 5, 2, 5, 2, 5, 2, 4, 5],
        "date":   pd.date_range("2024-01-01", periods=20, freq="7D").strftime("%Y-%m-%d").tolist()
    })


# ── EXCEL REPORT ──────────────────────────────────────────────────────────────

def generate_excel_report(df: pd.DataFrame, output_path: str):
    """Creates a professional Excel report with 3 sheets."""
    wb = Workbook()

    _sheet_raw_data(wb, df)
    _sheet_summary(wb, df)
    _sheet_dashboard(wb, df)

    # Remove default empty sheet
    if "Sheet" in wb.sheetnames:
        del wb["Sheet"]

    wb.save(output_path)
    print(f"\nReport saved: {output_path}")


def _style_header_row(ws, row, bg_color, font_color="FFFFFF"):
    fill   = PatternFill("solid", fgColor=bg_color)
    font   = Font(bold=True, color=font_color, size=11)
    border = Border(
        bottom=Side(style="medium", color="CCCCCC"),
        top=Side(style="thin", color="CCCCCC")
    )
    for cell in ws[row]:
        cell.fill      = fill
        cell.font      = font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border    = border


def _sheet_raw_data(wb, df):
    ws = wb.create_sheet("Raw Analysis")
    headers = ["Review ID", "Product", "Review Text", "Rating",
               "Date", "TextBlob Score", "VADER Score",
               "Avg Score", "Sentiment", "Needs Review", "AI Insight"]
    ws.append(headers)
    _style_header_row(ws, 1, "1A237E")

    sentiment_colors = {"Positive": "E8F5E9", "Negative": "FFEBEE", "Neutral": "FFF8E1"}

    for _, row in df.iterrows():
        ws.append([
            row["review_id"], row["product"], row["review_text"],
            row["rating"], row["date"],
            row["textblob_score"], row["vader_score"], row["avg_score"],
            row["sentiment"], row["needs_review"], row["insight"]
        ])
        color = sentiment_colors.get(row["sentiment"], "FFFFFF")
        fill  = PatternFill("solid", fgColor=color)
        for cell in ws[ws.max_row]:
            cell.fill      = fill
            cell.alignment = Alignment(vertical="center", wrap_text=True)

    # Column widths
    widths = [10, 14, 50, 8, 12, 14, 12, 10, 12, 13, 40]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.row_dimensions[1].height = 30
    ws.freeze_panes = "A2"


def _sheet_summary(wb, df):
    ws = wb.create_sheet("Summary")

    total     = len(df)
    pos_count = len(df[df["sentiment"] == "Positive"])
    neg_count = len(df[df["sentiment"] == "Negative"])
    neu_count = len(df[df["sentiment"] == "Neutral"])
    flag_count= len(df[df["needs_review"] == "Yes"])
    avg_score = df["avg_score"].mean()
    avg_rating= df["rating"].mean() if "rating" in df.columns else "N/A"

    # Title
    ws.merge_cells("A1:D1")
    ws["A1"] = "SENTIMENT ANALYSIS REPORT"
    ws["A1"].font      = Font(bold=True, size=16, color="1A237E")
    ws["A1"].alignment = Alignment(horizontal="center")
    ws["A2"] = f"Generated: {datetime.now().strftime('%d %b %Y, %I:%M %p')}"
    ws["A2"].font = Font(italic=True, color="888888", size=10)

    # Summary table
    summary_data = [
        ("", ""),
        ("METRIC", "VALUE"),
        ("Total Reviews Analyzed", total),
        ("Positive Reviews", f"{pos_count}  ({pos_count/total*100:.1f}%)"),
        ("Negative Reviews", f"{neg_count}  ({neg_count/total*100:.1f}%)"),
        ("Neutral Reviews",  f"{neu_count}  ({neu_count/total*100:.1f}%)"),
        ("Flagged for Human Review", flag_count),
        ("Average Sentiment Score", f"{avg_score:.3f}"),
        ("Average Customer Rating", f"{avg_rating:.1f} / 5" if isinstance(avg_rating, float) else avg_rating),
        ("", ""),
        ("OVERALL HEALTH", "Positive" if avg_score > 0.1 else ("Negative" if avg_score < -0.1 else "Mixed")),
    ]
    for r, (label, value) in enumerate(summary_data, 3):
        ws.cell(r, 1, label)
        ws.cell(r, 2, value)
        if label == "METRIC":
            _style_header_row(ws, r, "1A237E")
        elif label == "OVERALL HEALTH":
            color = "4CAF50" if "Positive" in str(value) else ("F44336" if "Negative" in str(value) else "FF9800")
            ws.cell(r, 2).font = Font(bold=True, color=color, size=12)

    # Per-product breakdown
    ws["D3"] = "PRODUCT BREAKDOWN"
    ws["D3"].font = Font(bold=True, color="1A237E", size=12)
    ws["D4"] = "Product"
    ws["E4"] = "Reviews"
    ws["F4"] = "Avg Score"
    ws["G4"] = "Dominant Sentiment"
    _style_header_row(ws, 4, "37474F")

    product_summary = df.groupby("product").agg(
        count=("sentiment", "count"),
        avg_score=("avg_score", "mean"),
        dominant=("sentiment", lambda x: x.value_counts().index[0])
    ).reset_index()

    for r, row in enumerate(product_summary.itertuples(), 5):
        ws.cell(r, 4, row.product)
        ws.cell(r, 5, row.count)
        ws.cell(r, 6, round(row.avg_score, 3))
        ws.cell(r, 7, row.dominant)
        color = "E8F5E9" if row.dominant == "Positive" else ("FFEBEE" if row.dominant == "Negative" else "FFF8E1")
        for col in range(4, 8):
            ws.cell(r, col).fill = PatternFill("solid", fgColor=color)

    for col, w in zip(["A","B","D","E","F","G"], [30, 22, 20, 10, 12, 20]):
        ws.column_dimensions[col].width = w


def _sheet_dashboard(wb, df):
    ws = wb.create_sheet("Dashboard")

    ws.merge_cells("A1:F1")
    ws["A1"] = "SENTIMENT DASHBOARD"
    ws["A1"].font      = Font(bold=True, size=18, color="1A237E")
    ws["A1"].alignment = Alignment(horizontal="center")

    # Sentiment counts for chart
    counts = df["sentiment"].value_counts()
    ws["A3"] = "Sentiment"
    ws["B3"] = "Count"
    for i, (sent, cnt) in enumerate(counts.items(), 4):
        ws.cell(i, 1, sent)
        ws.cell(i, 2, cnt)

    chart = BarChart()
    chart.type    = "col"
    chart.title   = "Sentiment Distribution"
    chart.y_axis.title = "Number of Reviews"
    chart.x_axis.title = "Sentiment"
    chart.style   = 10
    chart.width   = 15
    chart.height  = 12

    data   = Reference(ws, min_col=2, min_row=3, max_row=3 + len(counts))
    cats   = Reference(ws, min_col=1, min_row=4, max_row=3 + len(counts))
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(cats)
    ws.add_chart(chart, "D3")

    # Flagged reviews section
    flagged = df[df["needs_review"] == "Yes"][["review_id", "product", "review_text", "sentiment", "insight"]]
    start_row = 20
    ws.cell(start_row, 1, "REVIEWS FLAGGED FOR HUMAN ATTENTION")
    ws.cell(start_row, 1).font = Font(bold=True, color="E53935", size=12)

    headers = ["ID", "Product", "Review", "Sentiment", "AI Insight"]
    for col, h in enumerate(headers, 1):
        ws.cell(start_row + 1, col, h)
    _style_header_row(ws, start_row + 1, "B71C1C")

    for r, row in enumerate(flagged.itertuples(), start_row + 2):
        ws.cell(r, 1, row.review_id)
        ws.cell(r, 2, row.product)
        ws.cell(r, 3, row.review_text)
        ws.cell(r, 4, row.sentiment)
        ws.cell(r, 5, row.insight)
        for col in range(1, 6):
            ws.cell(r, col).fill      = PatternFill("solid", fgColor="FFF3E0")
            ws.cell(r, col).alignment = Alignment(wrap_text=True)

    for col, w in zip(["A","B","C","D","E"], [6, 14, 50, 12, 35]):
        ws.column_dimensions[get_column_letter(col if isinstance(col,int) else ord(col)-64)].width = w


# ── MAIN ──────────────────────────────────────────────────────────────────────

def main():
    print("=" * 55)
    print("   SALES SENTIMENT ANALYZER")
    print("   By Yashwanth Eluri")
    print("=" * 55)

    df = load_reviews(INPUT_FILE)

    print("\nAnalyzing sentiment...")
    results = df["review_text"].apply(analyze_sentiment)
    results_df = pd.DataFrame(results.tolist())
    df = pd.concat([df, results_df], axis=1)

    # Console summary
    print("\nRESULTS SUMMARY")
    print("-" * 35)
    counts = df["sentiment"].value_counts()
    for sent, cnt in counts.items():
        pct = cnt / len(df) * 100
        bar = "█" * int(pct / 5)
        print(f"  {sent:<12} {bar:<20} {cnt:>3} ({pct:.1f}%)")

    flagged = len(df[df["needs_review"] == "Yes"])
    print(f"\n  Flagged for review : {flagged}")
    print(f"  Avg sentiment score: {df['avg_score'].mean():.3f}")

    generate_excel_report(df, OUTPUT_FILE)
    print(f"\nDone! Open '{OUTPUT_FILE}' to see the full report.")
    print("=" * 55)


if __name__ == "__main__":
    main()
