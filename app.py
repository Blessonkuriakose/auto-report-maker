"""Auto Report Maker - free web app (everything in one file).

Upload an Excel/CSV file -> report with charts -> download PDF or Word.
Free hosting: Streamlit Community Cloud (share.streamlit.io), main file: app.py
"""
import io
import os
import re
from datetime import date
from typing import List, Literal, Optional

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt
import pandas as pd
import streamlit as st
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from pydantic import BaseModel
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import cm
from reportlab.platypus import Image, ListFlowable, ListItem, Paragraph, SimpleDocTemplate, Spacer

# ===== 1. REPORT SHAPE =====
class ChartSpec(BaseModel):
    type: Literal["bar", "line", "pie"]
    title: str
    sheet: str
    x_column: str
    y_column: Optional[str]  # None -> count rows per x value
    aggregate: Literal["sum", "mean", "count", "none"]
    why: str


class Finding(BaseModel):
    headline: str
    detail: str


class ReportContent(BaseModel):
    title: str
    executive_summary: str
    key_metrics: List[str]
    findings: List[Finding]
    charts: List[ChartSpec]
    recommendations: List[str]
    data_notes: List[str]


# ===== 2. FREE REPORT (no AI) =====
MONEY_WORDS = ("revenue", "sales", "amount", "total", "profit", "income", "value",
               "price", "cost", "expense", "turnover", "net", "gross", "paid", "balance")
MONTHS = ["jan", "feb", "mar", "apr", "may", "jun", "jul", "aug", "sep", "oct", "nov", "dec"]
PERIOD_COL = "Period"


# ---------- small helpers ----------
def money_like(col: str) -> bool:
    return any(w in col.lower() for w in MONEY_WORDS)


def fmt(x: float, money: bool = False) -> str:
    sign = "-" if x < 0 else ""
    a = abs(x)
    if a >= 1e9:
        s = f"{a / 1e9:.2f}B"
    elif a >= 1e6:
        s = f"{a / 1e6:.2f}M"
    elif a >= 1e4:
        s = f"{a / 1e3:.1f}K"
    elif a == int(a):
        s = f"{int(a):,}"
    else:
        s = f"{a:,.2f}"
    return f"{sign}{s}"  # no currency sign: the file may be in any currency


def pct(a: float, b: float) -> float:
    return (a - b) / abs(b) * 100 if b else 0.0


# ---------- cleaning the sheet ----------
def col_name(c) -> str:
    if isinstance(c, (pd.Timestamp,)) or hasattr(c, "strftime"):
        return c.strftime("%Y-%m-%d") if (c.hour, c.minute) == (0, 0) else str(c)
    if isinstance(c, float) and c.is_integer():
        return str(int(c))
    return str(c).strip()


def fix_header(df: pd.DataFrame) -> pd.DataFrame:
    """If the real headers are lower down (title rows on top), use that row as the header."""
    if not any(str(c).startswith("Unnamed") for c in df.columns):
        return df
    raw = pd.concat([pd.DataFrame([list(df.columns)], columns=df.columns), df], ignore_index=True)
    raw = raw.map(lambda v: None if isinstance(v, str) and v.startswith("Unnamed") else v)
    widest = raw.head(30).notna().sum(axis=1).max()
    for i in range(min(15, len(raw) - 1)):
        row = raw.iloc[i]
        filled = row.dropna()
        if len(filled) >= max(2, 0.8 * widest) and all(isinstance(v, str) for v in filled):
            body = raw.iloc[i + 1:].reset_index(drop=True)
            body.columns = [v if pd.notna(v) else f"Column {j + 1}" for j, v in enumerate(row)]
            return body.dropna(how="all").dropna(axis=1, how="all")
    return df


def to_number(s: pd.Series) -> pd.Series:
    """'1,200', '$500', '12%' -> numbers, if most of the column looks like numbers."""
    if pd.api.types.is_numeric_dtype(s) or pd.api.types.is_datetime64_any_dtype(s):
        return s
    txt = s.dropna().astype(str).str.strip()
    if txt.empty:
        return s
    cleaned = txt.str.replace(r"[,\s$€£₹¥%]|^Rs\.?|AED|USD|INR", "", regex=True)
    cleaned = cleaned.str.replace(r"^\((.*)\)$", r"-\1", regex=True)  # (500) -> -500
    nums = pd.to_numeric(cleaned, errors="coerce")
    if nums.notna().mean() >= 0.8:
        out = pd.to_numeric(
            s.astype(str).str.strip().str.replace(r"[,\s$€£₹¥%]|^Rs\.?|AED|USD|INR", "", regex=True)
            .str.replace(r"^\((.*)\)$", r"-\1", regex=True), errors="coerce")
        return out.where(s.notna())
    return s


def prepare(df: pd.DataFrame) -> pd.DataFrame:
    df = fix_header(df.copy())
    df.columns = [col_name(c) or f"Column {i + 1}" for i, c in enumerate(df.columns)]
    # make duplicate names unique
    seen = {}
    cols = []
    for c in df.columns:
        seen[c] = seen.get(c, 0) + 1
        cols.append(c if seen[c] == 1 else f"{c} ({seen[c]})")
    df.columns = cols
    for c in df.columns:
        df[c] = to_number(df[c])
    return df.dropna(how="all").reset_index(drop=True)


# ---------- understanding the sheet ----------
def numeric_columns(df: pd.DataFrame) -> list[str]:
    out = []
    for c in df.columns:
        if c == PERIOD_COL:
            continue
        s = pd.to_numeric(df[c], errors="coerce")
        if s.notna().sum() >= max(1, 0.8 * df[c].notna().sum()) and s.notna().any():
            if not re.search(r"\b(id|code|zip|phone|year)\b", str(c).lower()):
                out.append(c)
    return out


def main_metric(df: pd.DataFrame, nums: list[str]) -> str | None:
    if not nums:
        return None
    money = [c for c in nums if money_like(str(c))]
    pool = money or nums
    return max(pool, key=lambda c: abs(pd.to_numeric(df[c], errors="coerce").sum()))


def time_column(df: pd.DataFrame) -> tuple[pd.DataFrame, str | None]:
    """Find a date or month column. Adds an ordered 'Period' column if it finds dates."""
    for c in df.columns:
        if pd.api.types.is_datetime64_any_dtype(df[c]):
            d = df[c]
        else:
            name = str(c).lower()
            vals = df[c].dropna().astype(str).str.lower().str[:3]
            if len(vals) and vals.isin(MONTHS).mean() > 0.9:
                return df, c  # month names: keep the sheet's order
            if not any(w in name for w in ("date", "month", "period", "day", "time", "week")):
                continue
            d = pd.to_datetime(df[c], errors="coerce")
            if d.notna().mean() < 0.8:
                continue
        df = df.copy()
        span_days = (d.max() - d.min()).days if d.notna().any() else 0
        freq = "D" if span_days <= 62 else "M" if span_days <= 1100 else "Y"
        df[PERIOD_COL] = d.dt.to_period(freq).astype(str)
        df = df.sort_values(PERIOD_COL, kind="stable")
        return df, PERIOD_COL
    return df, None


def category_columns(df: pd.DataFrame, skip: set) -> list[str]:
    out = []
    for c in df.columns:
        if c in skip or c == PERIOD_COL:
            continue
        s = df[c].dropna()
        if s.empty or pd.api.types.is_numeric_dtype(s) or pd.api.types.is_datetime64_any_dtype(s):
            continue
        n = s.nunique()
        if 2 <= n <= 40 and (n < len(s) or len(s) <= 40):
            out.append(c)
    return out


# ---------- the report ----------
def make_report(tables: dict[str, pd.DataFrame], style: str = "boss") -> tuple[ReportContent, dict]:
    """Returns the report and the (possibly changed) tables used for charts."""
    tables = {str(n): prepare(df) for n, df in tables.items()}
    tables = {n: df for n, df in tables.items() if not df.empty}
    if not tables:
        raise ValueError("The file has no data.")
    sheet = max(tables, key=lambda n: len(tables[n]))  # the biggest sheet is the main one
    df, tcol = time_column(tables[sheet].copy())
    tables = {**tables, sheet: df}
    nums = numeric_columns(df)
    metric = main_metric(df, nums)
    money = bool(metric and money_like(str(metric)))
    cats = category_columns(df, {tcol} if tcol else set())

    metrics, findings, charts, recs, notes, summary = [], [], [], [], [], []
    metrics.append(f"Rows of data: {len(df):,}")

    if metric:
        y = pd.to_numeric(df[metric], errors="coerce")
        metrics.append(f"Total {metric}: {fmt(y.sum(), money)}")
        metrics.append(f"Average {metric} per row: {fmt(y.mean(), money)}")
        summary.append(f"This report covers {len(df):,} row{'s' if len(df) != 1 else ''}. Total {metric} is {fmt(y.sum(), money)}.")
    else:
        summary.append(f"This report covers {len(df):,} row{'s' if len(df) != 1 else ''} of data.")

    # --- trend over time ---
    if tcol and metric:
        y = pd.to_numeric(df[metric], errors="coerce")
        by_t = y.groupby(df[tcol], sort=False).sum()
        if len(by_t) >= 2:
            best, worst = by_t.idxmax(), by_t.idxmin()
            change = pct(by_t.iloc[-1], by_t.iloc[0])
            diffs = (by_t.pct_change() * 100).replace([float("inf"), float("-inf")], float("nan")).dropna()
            drop_at = diffs.idxmin() if len(diffs) else None
            metrics.append(f"Best {str(tcol).lower()}: {best} ({fmt(by_t[best], money)})")
            direction = "grew" if change > 3 else "fell" if change < -3 else "stayed about the same"
            summary.append(
                f"From {by_t.index[0]} to {by_t.index[-1]}, {metric} {direction}"
                + (f" by {abs(change):.0f}%." if direction != "stayed about the same" else ".")
            )
            findings.append(Finding(
                headline=f"{best} was the strongest {str(tcol).lower()}",
                detail=f"{metric} reached {fmt(by_t[best], money)}, compared with {fmt(by_t[worst], money)} "
                       f"in {worst}, the weakest.",
            ))
            if drop_at is not None and diffs[drop_at] < -10:
                prev = by_t.index[by_t.index.get_loc(drop_at) - 1]
                findings.append(Finding(
                    headline=f"Big drop in {drop_at}",
                    detail=f"{metric} fell {abs(diffs[drop_at]):.0f}% from {prev} to {drop_at}.",
                ))
                recs.append(f"Find out what happened in {drop_at}: {metric} dropped {abs(diffs[drop_at]):.0f}%.")
            charts.append(ChartSpec(type="line", title=f"{metric} by {str(tcol).lower()}", sheet=sheet,
                                    x_column=tcol, y_column=metric, aggregate="sum",
                                    why=f"How {metric} changed over time."))

    # --- groups (product, region, customer...) ---
    for c in cats[:3]:
        cl = str(c).lower()
        if metric:
            g = pd.to_numeric(df[metric], errors="coerce").groupby(df[c]).sum().sort_values(ascending=False)
        else:
            g = df[c].value_counts()
        if len(g) < 2:
            continue
        total = g.sum() or 1
        top, bottom = g.index[0], g.index[-1]
        share = g.iloc[0] / total * 100 if (g >= 0).all() and total > 0 else None
        what = metric or "rows"
        findings.append(Finding(
            headline=f"{top} leads by {cl}",
            detail=f"{top} has {fmt(g.iloc[0], money and bool(metric))} of {what}"
                   + (f" ({share:.0f}% of the total). " if share is not None else ". ")
                   + 
                   f"{bottom} is lowest with {fmt(g.iloc[-1], money and bool(metric))}.",
        ))
        if len(charts) < 4:
            small = len(g) <= 6 and (g > 0).all()
            charts.append(ChartSpec(type="pie" if small and len(charts) >= 2 else "bar",
                                    title=f"{what} by {cl}", sheet=sheet, x_column=c,
                                    y_column=metric, aggregate="sum" if metric else "count",
                                    why=f"{top} is the largest; {bottom} is the smallest."))
        if share is not None and share > 50:
            recs.append(f"{top} brings {share:.0f}% of {what}. Depending this much on one {cl} is a risk.")
        else:
            recs.append(f"Keep supporting {top}, the top {cl}.")
        recs.append(f"Review {bottom}: it is the lowest {cl}. Improve it or decide if it is worth the effort.")
        if c == cats[0]:
            summary.append(f"By {cl}, {top} is the biggest"
                           + (f" ({share:.0f}% of the total)." if share is not None else "."))

    # --- other numbers ---
    for c in [n for n in nums if n != metric][:2]:
        s = pd.to_numeric(df[c], errors="coerce")
        metrics.append(f"Total {c}: {fmt(s.sum(), money_like(str(c)))}")

    # --- data quality ---
    for c in df.columns:
        miss = df[c].isna().sum()
        if c != PERIOD_COL and miss:
            notes.append(f"{c}: {miss} empty cells ({miss / len(df) * 100:.0f}%).")
    dups = df.duplicated().sum()
    if dups:
        notes.append(f"{dups} rows are exact duplicates. Check if they were entered twice.")
    if len(tables) > 1:
        notes.append(f"This report uses the sheet '{sheet}'. The file has {len(tables)} sheets.")

    if not recs:
        recs.append("Add a date column and a category column (like product or region) for a richer report.")
    if style == "simple":
        findings = findings[:3]
        recs = recs[:3]

    titles = {"boss": "Performance report", "client": "Data review", "investor": "Business update",
              "simple": "Summary report"}
    title = f"{titles.get(style, 'Report')}: {metric}" if metric else titles.get(style, "Report")
    report = ReportContent(
        title=title,
        executive_summary=" ".join(summary),
        key_metrics=metrics[:6],
        findings=findings[:6],
        charts=charts[:4],
        recommendations=recs[:5],
        data_notes=notes[:6],
    )
    return report, tables


# ===== 3. CHARTS =====
COLORS = ["#2563eb", "#16a34a", "#f59e0b", "#dc2626", "#7c3aed", "#0891b2", "#db2777", "#65a30d"]


def make_chart(spec: ChartSpec, tables: dict[str, pd.DataFrame]) -> bytes | None:
    """Return a PNG image, or None if the chart can't be drawn from the data."""
    df = tables.get(spec.sheet)
    if df is None:
        df = next(iter(tables.values()))
    if spec.x_column not in df.columns:
        return None
    if spec.y_column and spec.y_column not in df.columns:
        return None

    try:
        if spec.aggregate == "count" or not spec.y_column:
            series = df[spec.x_column].value_counts()
        elif spec.aggregate == "none":
            series = df.set_index(spec.x_column)[spec.y_column]
        else:
            y = pd.to_numeric(df[spec.y_column], errors="coerce")
            series = y.groupby(df[spec.x_column], sort=False).agg(spec.aggregate)
        series = series.dropna()
        if spec.type != "line":
            series = series.sort_values(ascending=False)
        series = series.head(15)  # keep charts readable
        if series.empty:
            return None

        fig, ax = plt.subplots(figsize=(8, 4.5), dpi=150)
        labels = [str(i)[:20] for i in series.index]
        if spec.type == "pie":
            ax.pie(series.values, labels=labels, autopct="%1.0f%%", colors=COLORS, startangle=90)
            ax.axis("equal")
        elif spec.type == "line":
            ax.plot(labels, series.values, marker="o", color=COLORS[0], linewidth=2)
            ax.grid(axis="y", alpha=0.3)
        else:
            ax.bar(labels, series.values, color=COLORS[0])
            ax.grid(axis="y", alpha=0.3)
        if spec.type != "pie":
            ax.spines[["top", "right"]].set_visible(False)
            plt.xticks(rotation=35, ha="right")
            ax.set_ylabel(spec.y_column or "Count")
        ax.set_title(spec.title, fontsize=13, fontweight="bold")
        fig.tight_layout()

        buf = io.BytesIO()
        fig.savefig(buf, format="png")
        plt.close(fig)
        return buf.getvalue()
    except Exception:
        plt.close("all")
        return None


# ===== 4. PDF AND WORD =====
BLUE = "#1e3a8a"


def _esc(text: str) -> str:
    return text.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


def build_pdf(report: ReportContent, charts: list[tuple[str, str, bytes]], logo: bytes | None = None) -> bytes:
    buf = io.BytesIO()
    doc = SimpleDocTemplate(buf, pagesize=A4, leftMargin=2 * cm, rightMargin=2 * cm,
                            topMargin=2 * cm, bottomMargin=2 * cm, title=report.title)
    ss = getSampleStyleSheet()
    h1 = ParagraphStyle("h1", parent=ss["Title"], textColor=colors.HexColor(BLUE), alignment=0)
    h2 = ParagraphStyle("h2", parent=ss["Heading2"], textColor=colors.HexColor(BLUE), spaceBefore=14)
    body = ParagraphStyle("body", parent=ss["BodyText"], fontSize=10.5, leading=15)
    small = ParagraphStyle("small", parent=body, fontSize=9, textColor=colors.grey)

    def bullets(items):
        return ListFlowable([ListItem(Paragraph(_esc(i), body)) for i in items], bulletType="bullet")

    s = []
    if logo:
        s += [Image(io.BytesIO(logo), width=3 * cm, height=1.5 * cm, kind="proportional"), Spacer(1, 6)]
    s += [Paragraph(_esc(report.title), h1), Paragraph(date.today().strftime("%d %B %Y"), small)]
    s += [Paragraph("Executive Summary", h2), Paragraph(_esc(report.executive_summary), body)]
    if report.key_metrics:
        s += [Paragraph("Key Metrics", h2), bullets(report.key_metrics)]
    if report.findings:
        s += [Paragraph("Key Findings", h2)]
        for f in report.findings:
            s += [Paragraph(f"<b>{_esc(f.headline)}</b>", body), Paragraph(_esc(f.detail), body), Spacer(1, 6)]
    if charts:
        s += [Paragraph("Charts", h2)]
        for title, why, png in charts:
            s += [Image(io.BytesIO(png), width=16 * cm, height=9 * cm), Paragraph(_esc(why), small), Spacer(1, 10)]
    if report.recommendations:
        s += [Paragraph("Recommendations", h2), bullets(report.recommendations)]
    if report.data_notes:
        s += [Paragraph("Notes on the Data", h2), bullets(report.data_notes)]
    s += [Spacer(1, 20), Paragraph("Generated with Auto Report Maker (AI). Please check key numbers.", small)]
    doc.build(s)
    return buf.getvalue()


def build_docx(report: ReportContent, charts: list[tuple[str, str, bytes]], logo: bytes | None = None) -> bytes:
    d = Document()
    d.styles["Normal"].font.size = Pt(11)
    if logo:
        d.add_picture(io.BytesIO(logo), width=Inches(1.3))
    title = d.add_heading(report.title, 0)
    for run in title.runs:
        run.font.color.rgb = RGBColor(0x1E, 0x3A, 0x8A)
    d.add_paragraph(date.today().strftime("%d %B %Y"))

    d.add_heading("Executive Summary", 1)
    d.add_paragraph(report.executive_summary)
    if report.key_metrics:
        d.add_heading("Key Metrics", 1)
        for m in report.key_metrics:
            d.add_paragraph(m, style="List Bullet")
    if report.findings:
        d.add_heading("Key Findings", 1)
        for f in report.findings:
            p = d.add_paragraph()
            p.add_run(f.headline).bold = True
            d.add_paragraph(f.detail)
    if charts:
        d.add_heading("Charts", 1)
        for title_, why, png in charts:
            d.add_picture(io.BytesIO(png), width=Inches(6))
            d.add_paragraph(why).runs[0].italic = True
    if report.recommendations:
        d.add_heading("Recommendations", 1)
        for r in report.recommendations:
            d.add_paragraph(r, style="List Bullet")
    if report.data_notes:
        d.add_heading("Notes on the Data", 1)
        for n in report.data_notes:
            d.add_paragraph(n, style="List Bullet")

    buf = io.BytesIO()
    d.save(buf)
    return buf.getvalue()


# ===== 5. OPTIONAL AI (Claude) =====
MODEL = "claude-opus-5-5"

STYLES = {
    "boss": "an internal report for a manager: direct, focused on performance and problems",
    "client": "a polished report for an external client: professional, positive but honest",
    "investor": "an investor update: growth, trends, risks, outlook",
    "simple": "a very simple report anyone can understand: short sentences, no jargon",
}


def _client(api_key: str):
    import anthropic  # imported here so the free mode never needs it

    return anthropic.Anthropic(api_key=api_key)


def describe_for_claude(tables: dict[str, pd.DataFrame], max_chars: int = 400_000) -> str:
    parts = []
    for sheet, df in tables.items():
        cols = ", ".join(f"{c} ({df[c].dtype})" for c in df.columns)
        parts.append(f"## Sheet: {sheet}\nRows: {len(df)}\nColumns: {cols}")
        csv = df.to_csv(index=False)
        if len(csv) <= max_chars:
            parts.append("Full data (CSV):\n" + csv)
        else:
            parts.append("Statistics:\n" + df.describe(include="all").to_csv())
            parts.append("First 200 rows (CSV):\n" + df.head(200).to_csv(index=False))
    return "\n\n".join(parts)


def analyze(api_key: str, tables, style: str, language: str, extra: str = "") -> ReportContent:
    prompt = (
        f"Write {STYLES.get(style, STYLES['boss'])}.\n"
        f"Write all text in: {language}.\n"
        + (f"Extra instructions from the user: {extra}\n" if extra else "")
        + "\nHere is the data:\n\n" + describe_for_claude(tables)
    )
    response = _client(api_key).messages.parse(
        model=MODEL,
        max_tokens=16000,
        output_config={"effort": "medium"},
        system=(
            "You are a senior business data analyst. You turn spreadsheets into clear, accurate "
            "reports. Only state numbers that come from the data; calculate carefully. Suggest 2-4 "
            "charts that best explain the data, using exact column and sheet names from the data."
        ),
        messages=[{"role": "user", "content": prompt}],
        output_format=ReportContent,
    )
    if response.stop_reason == "refusal":
        raise RuntimeError("The AI declined to analyze this file.")
    return response.parsed_output


def chat(api_key: str, tables, report: dict, history: list[dict], question: str, language: str) -> str:
    system = [
        {"type": "text", "text": (
            "You are a friendly data analyst. Answer questions using ONLY this spreadsheet data. "
            "Calculate carefully and give the key numbers. If the data cannot answer, say so. "
            f"Keep answers short. Reply in {language} unless the user writes in another language.")},
        {"type": "text", "text": "THE DATA:\n\n" + describe_for_claude(tables)
            + "\n\nTHE REPORT:\n" + str(report), "cache_control": {"type": "ephemeral"}},
    ]
    messages = [m for m in history[-10:] if m["role"] in ("user", "assistant")]
    while messages and messages[0]["role"] != "user":
        messages.pop(0)
    messages.append({"role": "user", "content": question})
    response = _client(api_key).messages.create(
        model=MODEL, max_tokens=16000, output_config={"effort": "medium"},
        system=system, messages=messages,
    )
    if response.stop_reason == "refusal":
        return "Sorry, I can't answer that question."
    return "".join(b.text for b in response.content if b.type == "text")


# ===== 6. THE WEB PAGE =====
st.set_page_config(page_title="Auto Report Maker", page_icon="📊", layout="wide")

MAX_MB = 25
STYLES = {"For my boss": "boss", "For a client": "client", "For investors": "investor", "Simple": "simple"}


def api_key() -> str:
    """The Claude key, if the owner added one in the app's Secrets. Empty = free mode only."""
    try:
        return st.secrets.get("ANTHROPIC_API_KEY", "") or os.getenv("ANTHROPIC_API_KEY", "")
    except Exception:
        return os.getenv("ANTHROPIC_API_KEY", "")


def read_tables(name: str, data: bytes) -> dict[str, pd.DataFrame]:
    if name.lower().endswith(".csv"):
        return {"Sheet1": pd.read_csv(io.BytesIO(data))}
    sheets = pd.read_excel(io.BytesIO(data), sheet_name=None)
    sheets = {n: df.dropna(how="all").dropna(axis=1, how="all") for n, df in sheets.items()}
    return {n: df for n, df in sheets.items() if not df.empty}


def sample_tables() -> dict[str, pd.DataFrame]:
    import random

    random.seed(1)
    rows = []
    prices = {"Laptop": 900, "Phone": 600, "Tablet": 400, "Headphones": 120}
    for i, m in enumerate(["Jan", "Feb", "Mar", "Apr", "May", "Jun"]):
        for p, price in prices.items():
            for r in ["North", "South", "East"]:
                q = round(random.randint(10, 55) * (0.65 if i == 3 else 1))
                rows.append({"Month": m, "Product": p, "Region": r, "Units": q, "Revenue": q * price})
    return {"Sales": pd.DataFrame(rows)}


# ---------------- page ----------------
st.title("📊 Auto Report Maker")
st.write("Upload an Excel or CSV file. Get a report with charts and findings. Download it as PDF or Word.")

KEY = api_key()

with st.container(border=True):
    left, right = st.columns([3, 2])
    with left:
        up = st.file_uploader("Your spreadsheet", type=["xlsx", "xls", "csv"])
        use_sample = st.checkbox("No file? Use sample sales data (made-up numbers)")
    with right:
        style = STYLES[st.radio("Report style", list(STYLES), horizontal=True)]
        logo = st.file_uploader("Company logo (optional)", type=["png", "jpg", "jpeg"])

    use_ai = False
    if KEY:
        use_ai = st.toggle("✨ Use AI writing (Claude)", value=False,
                           help="Better writing, any language, and chat. Each AI report costs the app owner a little.")
    language, extra = "English", ""
    if use_ai:
        c1, c2 = st.columns(2)
        language = c1.text_input("Report language", "English")
        extra = c2.text_input("Anything special? (optional)", placeholder="e.g. Focus on the North region")
    else:
        st.caption("🆓 Free mode: calculated automatically, unlimited, and your data stays in this app.")

    go = st.button("Make my report", type="primary", use_container_width=True)

if go:
    tables, fname = None, "data"
    try:
        if up is not None:
            if up.size > MAX_MB * 1024 * 1024:
                st.error(f"File is too big (max {MAX_MB} MB).")
                st.stop()
            tables, fname = read_tables(up.name, up.getvalue()), up.name
        elif use_sample:
            tables, fname = sample_tables(), "sample-sales.xlsx"
    except Exception as e:
        st.error("Could not read this file. Is it a normal Excel (.xlsx) or CSV file? "
                 "If it has a password, remove it and try again.")
        with st.expander("Error details (send this to get help)"):
            st.code(f"{type(e).__name__}: {e}")
        st.stop()
    if not tables:
        st.warning("Please upload a file (or tick the sample data box).")
        st.stop()

    with st.spinner("Making your report…" + (" (AI: about 30–90 seconds)" if use_ai else "")):
        try:
            if use_ai:
                report = analyze(KEY, tables, style, language, extra[:800])
            else:
                report, tables = make_report(tables, style)
        except Exception as e:
            st.error("Sorry, this file could not be turned into a report. Tips: put the column "
                     "names in the first row, and keep one table per sheet.")
            with st.expander("Error details (send this to get help)"):
                st.code(f"{type(e).__name__}: {e}")
            st.stop()
        if use_ai:
            tables = {k: prepare(v) for k, v in tables.items()}
        charts = []
        for spec in report.charts:
            png = make_chart(spec, tables)
            if png:
                charts.append((spec.title, spec.why, png))
    st.session_state.update(report=report, charts=charts, tables=tables, fname=fname,
                            logo=logo.getvalue() if logo else None, ai=use_ai, lang=language, chat=[])

# ---------------- report ----------------
if "report" in st.session_state:
    r = st.session_state.report
    charts = st.session_state.charts
    base = st.session_state.fname.rsplit(".", 1)[0]

    st.divider()
    st.header(r.title)
    d1, d2, _ = st.columns([1, 1, 3])
    d1.download_button("⬇ Download PDF", build_pdf(r, charts, st.session_state.logo),
                       f"{base}-report.pdf", "application/pdf", use_container_width=True)
    d2.download_button("⬇ Download Word", build_docx(r, charts, st.session_state.logo), f"{base}-report.docx",
                       "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                       use_container_width=True)

    st.subheader("Summary")
    st.write(r.executive_summary)
    if r.key_metrics:
        cols = st.columns(min(3, len(r.key_metrics)))
        for i, m in enumerate(r.key_metrics):
            cols[i % len(cols)].info(m)
    if r.findings:
        st.subheader("Key findings")
        for f in r.findings:
            st.markdown(f"**{f.headline}**  \n{f.detail}")
    if charts:
        st.subheader("Charts")
        cc = st.columns(2)
        for i, (title, why, png) in enumerate(charts):
            cc[i % 2].image(png, caption=why, use_container_width=True)
    if r.recommendations:
        st.subheader("Recommendations")
        st.markdown("\n".join(f"- {x}" for x in r.recommendations))
    if r.data_notes:
        with st.expander("Notes on the data"):
            st.markdown("\n".join(f"- {x}" for x in r.data_notes))

    if st.session_state.ai and KEY:
        st.subheader("💬 Ask about your data")
        for m in st.session_state.chat:
            st.chat_message(m["role"]).write(m["content"])
        q = st.chat_input("Type a question about the data")
        if q:
            st.chat_message("user").write(q)
            with st.spinner("Thinking…"):
                try:
                    ans = chat(KEY, st.session_state.tables, r.model_dump(),
                                         st.session_state.chat, q, st.session_state.lang)
                except Exception as e:
                    ans = f"Sorry, something went wrong: {e}"
            st.chat_message("assistant").write(ans)
            st.session_state.chat += [{"role": "user", "content": q}, {"role": "assistant", "content": ans}]
    else:
        st.caption("Made in free mode. Please check key numbers before sharing.")
