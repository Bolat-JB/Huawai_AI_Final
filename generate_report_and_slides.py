"""Generate the Project 11 workflow chart, Word report (.docx), and presentation (.pptx).

All tables, category accuracies, audio durations, and error counts are computed
directly from `data/*.csv` and `outputs/synthesis_metadata.csv`. Re-running this
script after updating `data/listener_scores.csv` automatically refreshes the
evaluation charts, `Project11_Report.docx`, and `Project11_Presentation.pptx`.
"""

from pathlib import Path

import matplotlib.pyplot as plt
from matplotlib.patches import FancyArrowPatch, FancyBboxPatch
import numpy as np
import pandas as pd
from PIL import Image

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches, Pt, RGBColor as DocxRGB

from pptx import Presentation
from pptx.dml.color import RGBColor as PptxRGB
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches as PptxInches, Pt as PptxPt


# ---------------------------------------------------------------------------
# Project Metadata & Paths
# ---------------------------------------------------------------------------

BASE_DIR = Path(__file__).resolve().parent
DATA_DIR = BASE_DIR / "data"
OUTPUTS_DIR = BASE_DIR / "outputs"
FIGURES_DIR = OUTPUTS_DIR / "figures"

REPORT_PATH = BASE_DIR / "Project11_Report.docx"
PPTX_PATH = BASE_DIR / "Project11_Presentation.pptx"

PROJECT_TITLE = "Improving Kazakh Speech Synthesis for Numbers and Dates"
COURSE_NAME = (
    "CSCI1210 — Artificial Intelligence: Fundamentals and Applications "
    "(Based on Huawei AI)"
)
UNIVERSITY_LINE = (
    "Kazakh-British Technical University (KBTU), "
    "School of Information Technology and Engineering — Fall 2026"
)
INSTRUCTOR = "Bakhyt Bakiyev"
TEAM_NAME = "Team 11"
TEAM_MEMBERS = (
    "Zhaxybayev Aibar, Dildabek Ayaulym, Almat Temirkozha, "
    "Zhakanov Bolat, Nazargali Zarina"
)

CATEGORIES_ORDER = ["date", "price", "decimal_percent", "integer_count", "mixed"]
CATEGORY_LABELS = {
    "date": "Date",
    "price": "Price",
    "decimal_percent": "Decimal / %",
    "integer_count": "Integer Count",
    "mixed": "Mixed",
}
ERROR_ORDER = ["number_reading", "pronunciation", "grammatical_ending"]
ERROR_LABELS = {
    "number_reading": "Number Reading",
    "pronunciation": "Pronunciation",
    "grammatical_ending": "Grammatical Ending",
}


# ---------------------------------------------------------------------------
# 1. Load Data & Compute Live Metrics
# ---------------------------------------------------------------------------

def load_project_metrics():
    """Load CSV files and compute all summary metrics dynamically."""
    dev_df = pd.read_csv(DATA_DIR / "dev_examples.csv", encoding="utf-8")
    test_df = pd.read_csv(DATA_DIR / "kazakh_numbers_dates_test.csv", encoding="utf-8")
    sheets_df = pd.read_csv(DATA_DIR / "listening_test_sheets.csv", encoding="utf-8")
    scores_df = pd.read_csv(DATA_DIR / "listener_scores.csv", encoding="utf-8")
    meta_df = pd.read_csv(OUTPUTS_DIR / "synthesis_metadata.csv", encoding="utf-8")

    # Overall accuracy
    base_scores = scores_df[scores_df["condition"] == "baseline"]
    norm_scores = scores_df[scores_df["condition"] == "normalized"]

    base_correct = int(base_scores["exact_match"].sum())
    base_total = int(len(base_scores))
    norm_correct = int(norm_scores["exact_match"].sum())
    norm_total = int(len(norm_scores))

    base_acc = 100.0 * base_correct / base_total
    norm_acc = 100.0 * norm_correct / norm_total
    acc_gain = norm_acc - base_acc

    # Category accuracy table
    cat_acc = (
        scores_df.pivot_table(
            index="category",
            columns="condition",
            values="exact_match",
            aggfunc="mean",
        )
        .reindex(CATEGORIES_ORDER)[["baseline", "normalized"]]
        * 100.0
    )
    cat_acc["gain_pp"] = cat_acc["normalized"] - cat_acc["baseline"]

    cat_counts = (
        scores_df.pivot_table(
            index="category",
            columns="condition",
            values="exact_match",
            aggfunc="sum",
        )
        .reindex(CATEGORIES_ORDER)[["baseline", "normalized"]]
        .astype(int)
    )
    cat_totals = (
        scores_df.pivot_table(
            index="category",
            columns="condition",
            values="exact_match",
            aggfunc="count",
        )
        .reindex(CATEGORIES_ORDER)[["baseline", "normalized"]]
        .astype(int)
    )

    # Per-listener accuracy
    listener_acc = (
        scores_df.pivot_table(
            index="listener_id",
            columns="condition",
            values="exact_match",
            aggfunc="mean",
        )[["baseline", "normalized"]]
        * 100.0
    )

    # Error-type counts
    err_counts = (
        scores_df[scores_df["error_type"] != "none"]
        .pivot_table(
            index="error_type",
            columns="condition",
            values="sentence_id",
            aggfunc="count",
            fill_value=0,
        )
        .reindex(ERROR_ORDER, fill_value=0)
    )
    for col in ("baseline", "normalized"):
        if col not in err_counts.columns:
            err_counts[col] = 0
    err_counts = err_counts[["baseline", "normalized"]].astype(int)

    # Acoustic summary by category
    cat_acoustic = (
        meta_df.groupby("category")
        .agg(
            sentences=("sentence_id", "count"),
            baseline_dur=("baseline_duration_s", "mean"),
            normalized_dur=("normalized_duration_s", "mean"),
            duration_ratio=("duration_ratio", "mean"),
            baseline_rt=("baseline_runtime_s", "mean"),
            normalized_rt=("normalized_runtime_s", "mean"),
        )
        .reindex(CATEGORIES_ORDER)
    )

    overall_acoustic = {
        "sampling_rate": int(meta_df["sampling_rate"].iloc[0]),
        "baseline_dur": float(meta_df["baseline_duration_s"].mean()),
        "normalized_dur": float(meta_df["normalized_duration_s"].mean()),
        "duration_ratio": float(meta_df["duration_ratio"].mean()),
        "baseline_rt": float(meta_df["baseline_runtime_s"].mean()),
        "normalized_rt": float(meta_df["normalized_runtime_s"].mean()),
        "mixed_ratio": float(cat_acoustic.loc["mixed", "duration_ratio"]),
    }

    # Pull concrete S097 acoustic stats
    s097_meta = meta_df.loc[meta_df["sentence_id"] == "S097"].iloc[0]
    s097_row = test_df.loc[test_df["sentence_id"] == "S097"].iloc[0]

    # Collect concrete normalized error rows for discussion
    norm_errors_df = scores_df[
        (scores_df["condition"] == "normalized") & (scores_df["exact_match"] == 0)
    ].merge(
        test_df[["sentence_id", "raw_text", "normalized_text"]],
        on="sentence_id",
        how="left",
    )

    return {
        "dev_df": dev_df,
        "test_df": test_df,
        "sheets_df": sheets_df,
        "scores_df": scores_df,
        "meta_df": meta_df,
        "base_correct": base_correct,
        "base_total": base_total,
        "norm_correct": norm_correct,
        "norm_total": norm_total,
        "base_acc": base_acc,
        "norm_acc": norm_acc,
        "acc_gain": acc_gain,
        "cat_acc": cat_acc,
        "cat_counts": cat_counts,
        "cat_totals": cat_totals,
        "listener_acc": listener_acc,
        "err_counts": err_counts,
        "cat_acoustic": cat_acoustic,
        "overall_acoustic": overall_acoustic,
        "s097_meta": s097_meta,
        "s097_row": s097_row,
        "norm_errors_df": norm_errors_df,
    }


# ---------------------------------------------------------------------------
# 2. Generate High-Resolution Workflow Flowchart & Sync Evaluation Charts
# ---------------------------------------------------------------------------

def generate_pipeline_flowchart(metrics):
    """Create a crisp 300 DPI horizontal 5-stage project workflow diagram."""
    FIGURES_DIR.mkdir(parents=True, exist_ok=True)
    out_path = FIGURES_DIR / "pipeline_flowchart.png"

    n_dev = len(metrics["dev_df"])
    n_test = len(metrics["test_df"])
    n_trials = len(metrics["scores_df"])
    n_listeners = metrics["scores_df"]["listener_id"].nunique()

    stages = [
        ("STAGE 1", "Dev Rules", f"{n_dev} KazakhTTS2\nreference cases", "#1B365D"),
        ("STAGE 2", "Held-Out Test Set", f"{n_test} Kazakh stat\nsentences (5 types)", "#224B7A"),
        ("STAGE 3", "Paired VITS TTS", "facebook/mms-tts-kaz\nRaw vs. Normalized", "#0F766E"),
        ("STAGE 4", f"Blind {n_listeners}-Listener Test", f"{n_trials} ratings\n(no repeats / rater)", "#0D9488"),
        ("STAGE 5", "Evaluation &\nError Analysis", "Exact accuracy,\nspectrograms, errors", "#1E293B"),
    ]

    fig, ax = plt.subplots(figsize=(13.5, 3.2), dpi=300)
    ax.set_xlim(0, 15.2)
    ax.set_ylim(0, 3.6)
    ax.axis("off")
    fig.patch.set_facecolor("#FFFFFF")

    box_w = 2.55
    box_h = 2.35
    gap = 0.50
    start_x = 0.22
    y0 = 0.55

    for idx, (badge, title, subtitle, accent) in enumerate(stages):
        x0 = start_x + idx * (box_w + gap)

        # Outer card
        card = FancyBboxPatch(
            (x0, y0),
            box_w,
            box_h,
            boxstyle="round,pad=0.06,rounding_size=0.16",
            facecolor="#F8FAFC",
            edgecolor=accent,
            linewidth=2.0,
        )
        ax.add_patch(card)

        # Colored header strip inside card
        header_h = 0.52
        header = FancyBboxPatch(
            (x0, y0 + box_h - header_h),
            box_w,
            header_h,
            boxstyle="round,pad=0.06,rounding_size=0.14",
            facecolor=accent,
            edgecolor=accent,
            linewidth=1.0,
        )
        ax.add_patch(header)

        ax.text(
            x0 + box_w / 2,
            y0 + box_h - header_h / 2,
            badge,
            ha="center",
            va="center",
            fontsize=9.5,
            fontweight="bold",
            color="#FFFFFF",
            family="DejaVu Sans",
        )
        ax.text(
            x0 + box_w / 2,
            y0 + 1.28,
            title,
            ha="center",
            va="center",
            fontsize=11.0,
            fontweight="bold",
            color="#0F172A",
            family="DejaVu Sans",
            linespacing=1.18,
        )
        ax.text(
            x0 + box_w / 2,
            y0 + 0.50,
            subtitle,
            ha="center",
            va="center",
            fontsize=9.2,
            color="#334155",
            family="DejaVu Sans",
            linespacing=1.25,
        )

        # Connector arrow to next stage
        if idx < len(stages) - 1:
            arrow = FancyArrowPatch(
                (x0 + box_w + 0.09, y0 + box_h / 2),
                (x0 + box_w + gap - 0.09, y0 + box_h / 2),
                arrowstyle="-|>,head_length=7,head_width=4.5",
                color="#475569",
                linewidth=2.0,
            )
            ax.add_patch(arrow)

    ax.text(
        7.6,
        3.32,
        "Project 11 End-to-End Experimental Pipeline (Team 11)",
        ha="center",
        va="center",
        fontsize=12.5,
        fontweight="bold",
        color="#1B365D",
        family="DejaVu Sans",
    )

    plt.tight_layout(pad=0.2)
    fig.savefig(out_path, dpi=300, bbox_inches="tight", facecolor="#FFFFFF")
    plt.close(fig)
    return out_path


def refresh_evaluation_charts(metrics):
    """Keep accuracy and error charts synchronized with data/listener_scores.csv."""
    cat_labels = [CATEGORY_LABELS[c] for c in CATEGORIES_ORDER]
    x = np.arange(len(CATEGORIES_ORDER))
    width = 0.36

    # 1. Accuracy by category chart
    fig, ax = plt.subplots(figsize=(9.2, 4.4), layout="constrained")
    bars_b = ax.bar(
        x - width / 2,
        metrics["cat_acc"]["baseline"].values,
        width,
        label="Baseline (Raw Text)",
        color="#C85A32",
    )
    bars_n = ax.bar(
        x + width / 2,
        metrics["cat_acc"]["normalized"].values,
        width,
        label="Normalized (Spoken Kazakh)",
        color="#2A6F97",
    )
    ax.bar_label(bars_b, fmt="%.1f%%", padding=3, fontsize=9)
    ax.bar_label(bars_n, fmt="%.1f%%", padding=3, fontsize=9)
    ax.set_xticks(x)
    ax.set_xticklabels(cat_labels)
    ax.set_ylim(0, 118)
    ax.set_ylabel("Exact Value Transcription Accuracy (%)")
    ax.set_title("Exact Value Intelligibility by Number Category (Baseline vs. Normalized)")
    ax.legend(loc="upper center", ncol=2)
    ax.spines[["top", "right"]].set_visible(False)
    fig.savefig(FIGURES_DIR / "accuracy_by_category.png", dpi=180)
    plt.close(fig)

    # 2. Error-type distribution chart
    err_df = metrics["err_counts"]
    err_labels = [ERROR_LABELS[e] for e in ERROR_ORDER]
    x_err = np.arange(len(ERROR_ORDER))
    base_err_total = int(err_df["baseline"].sum())
    norm_err_total = int(err_df["normalized"].sum())

    fig, ax = plt.subplots(figsize=(8.5, 4.2), layout="constrained")
    bars_eb = ax.bar(
        x_err - width / 2,
        err_df["baseline"].values,
        width,
        label=f"Baseline ({base_err_total} total errors)",
        color="#C85A32",
    )
    bars_en = ax.bar(
        x_err + width / 2,
        err_df["normalized"].values,
        width,
        label=f"Normalized ({norm_err_total} total errors)",
        color="#2A6F97",
    )
    ax.bar_label(bars_eb, padding=3, fontsize=9)
    ax.bar_label(bars_en, padding=3, fontsize=9)
    ax.set_xticks(x_err)
    ax.set_xticklabels(err_labels)
    ax.set_ylabel(f"Error Count (across {metrics['base_total']} trials per pipeline)")
    ax.set_ylim(0, max(int(err_df.values.max()), 10) * 1.16)
    ax.set_title("Error-Type Distribution: Baseline vs. Normalized Kazakh TTS")
    ax.legend()
    ax.spines[["top", "right"]].set_visible(False)
    fig.savefig(FIGURES_DIR / "error_type_distribution.png", dpi=180)
    plt.close(fig)


# ---------------------------------------------------------------------------
# 3. Part A — Student Word Report (.docx)
# ---------------------------------------------------------------------------

def _set_cell_shading(cell, fill_hex):
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def _set_cell_margins(cell, top=80, bottom=80, left=110, right=110):
    tc_pr = cell._tc.get_or_add_tcPr()
    tc_mar = OxmlElement("w:tcMar")
    for side, val in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tc_mar.append(node)
    tc_pr.append(tc_mar)


def _set_table_borders(table, color_hex="CBD5E1"):
    tbl_pr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="4" w:space="0" w:color="{color_hex}"/>'
        f'<w:left w:val="single" w:sz="4" w:space="0" w:color="{color_hex}"/>'
        f'<w:bottom w:val="single" w:sz="4" w:space="0" w:color="{color_hex}"/>'
        f'<w:right w:val="single" w:sz="4" w:space="0" w:color="{color_hex}"/>'
        f'<w:insideH w:val="single" w:sz="4" w:space="0" w:color="{color_hex}"/>'
        f'<w:insideV w:val="single" w:sz="4" w:space="0" w:color="{color_hex}"/>'
        f"</w:tblBorders>"
    )
    tbl_pr.append(borders)


def _add_styled_table(doc, headers, rows, col_widths=None, align_right_cols=None):
    align_right_cols = set(align_right_cols or [])
    table = doc.add_table(rows=1 + len(rows), cols=len(headers))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.style = "Table Grid"
    _set_table_borders(table)

    # Header row
    hdr_cells = table.rows[0].cells
    for col_idx, text in enumerate(headers):
        cell = hdr_cells[col_idx]
        _set_cell_shading(cell, "1B365D")
        _set_cell_margins(cell, top=90, bottom=90, left=100, right=100)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        if col_idx in align_right_cols:
            p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        run = p.add_run(str(text))
        run.bold = True
        run.font.name = "Calibri"
        run.font.size = Pt(10)
        run.font.color.rgb = DocxRGB(0xFF, 0xFF, 0xFF)

    # Body rows
    for row_idx, row_vals in enumerate(rows):
        row_cells = table.rows[row_idx + 1].cells
        bg = "F8FAFC" if row_idx % 2 == 1 else "FFFFFF"
        for col_idx, val in enumerate(row_vals):
            cell = row_cells[col_idx]
            _set_cell_shading(cell, bg)
            _set_cell_margins(cell, top=70, bottom=70, left=100, right=100)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing = 1.1
            if col_idx in align_right_cols:
                p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            run = p.add_run(str(val))
            run.font.name = "Calibri"
            run.font.size = Pt(9.5)
            run.font.color.rgb = DocxRGB(0x1E, 0x29, 0x3B)

    if col_widths:
        for row in table.rows:
            for idx, width_in in enumerate(col_widths):
                row.cells[idx].width = Inches(width_in)

    spacer = doc.add_paragraph()
    spacer.paragraph_format.space_before = Pt(0)
    spacer.paragraph_format.space_after = Pt(4)
    return table


def _add_figure(doc, image_path, caption_text, width_in=6.0):
    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(6)
    p_img.paragraph_format.space_after = Pt(3)
    run_img = p_img.add_run()
    run_img.add_picture(str(image_path), width=Inches(width_in))

    p_cap = doc.add_paragraph()
    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_cap.paragraph_format.space_before = Pt(0)
    p_cap.paragraph_format.space_after = Pt(8)
    run_cap = p_cap.add_run(caption_text)
    run_cap.italic = True
    run_cap.font.name = "Calibri"
    run_cap.font.size = Pt(9.5)
    run_cap.font.color.rgb = DocxRGB(0x47, 0x55, 0x69)


def _add_code_block(doc, code_text):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.25)
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.line_spacing = 1.05
    run = p.add_run(code_text.strip("\n"))
    run.font.name = "Consolas"
    run.font.size = Pt(9.5)
    run.font.color.rgb = DocxRGB(0x1E, 0x29, 0x3B)


def build_word_report(metrics):
    """Build Project11_Report.docx with all 11 required sections and live data."""
    doc = Document()

    # Standard 1-inch margins
    for section in doc.sections:
        section.top_margin = Inches(1.0)
        section.bottom_margin = Inches(1.0)
        section.left_margin = Inches(1.0)
        section.right_margin = Inches(1.0)

    # Configure standard styles
    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(11)
    normal.font.color.rgb = DocxRGB(0x1E, 0x29, 0x3B)
    normal.paragraph_format.line_spacing = 1.15
    normal.paragraph_format.space_after = Pt(6)

    title_style = doc.styles["Title"]
    title_style.font.name = "Calibri"
    title_style.font.size = Pt(22)
    title_style.font.bold = True
    title_style.font.color.rgb = DocxRGB(0x1B, 0x36, 0x5D)

    h1 = doc.styles["Heading 1"]
    h1.font.name = "Calibri"
    h1.font.size = Pt(15)
    h1.font.bold = True
    h1.font.color.rgb = DocxRGB(0x1B, 0x36, 0x5D)
    h1.paragraph_format.space_before = Pt(12)
    h1.paragraph_format.space_after = Pt(4)

    h2 = doc.styles["Heading 2"]
    h2.font.name = "Calibri"
    h2.font.size = Pt(12.5)
    h2.font.bold = True
    h2.font.color.rgb = DocxRGB(0x0F, 0x76, 0x6E)
    h2.paragraph_format.space_before = Pt(8)
    h2.paragraph_format.space_after = Pt(3)

    oa = metrics["overall_acoustic"]
    cat_acc = metrics["cat_acc"]
    cat_ac = metrics["cat_acoustic"]
    err_df = metrics["err_counts"]
    s097_meta = metrics["s097_meta"]
    s097_row = metrics["s097_row"]

    n_dev = len(metrics["dev_df"])
    n_test = len(metrics["test_df"])
    n_trials = len(metrics["scores_df"])
    n_listeners = metrics["scores_df"]["listener_id"].nunique()

    # ------------------------------------------------------------------
    # Section 1: Project Title and Team Members
    # ------------------------------------------------------------------
    p_title = doc.add_paragraph(PROJECT_TITLE, style="Title")
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_title.paragraph_format.space_after = Pt(4)

    p_sub = doc.add_paragraph("Project 11 Final Research Report — Speech Processing Track")
    p_sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_sub.runs[0].font.size = Pt(12)
    p_sub.runs[0].font.color.rgb = DocxRGB(0x47, 0x55, 0x69)
    p_sub.paragraph_format.space_after = Pt(10)

    doc.add_heading("1. Project Title and Team Members", level=1)
    _add_styled_table(
        doc,
        headers=["Project Field", "Details"],
        rows=[
            ["Project Title", f"Project 11: {PROJECT_TITLE}"],
            ["Group", TEAM_NAME],
            ["Team Members", TEAM_MEMBERS],
            ["Course", COURSE_NAME],
            ["Institution & Term", UNIVERSITY_LINE],
            ["Instructor", INSTRUCTOR],
            ["Date", "December 2026"],
        ],
        col_widths=[1.8, 4.7],
    )

    # ------------------------------------------------------------------
    # Section 2: Abstract
    # ------------------------------------------------------------------
    doc.add_heading("2. Abstract", level=1)
    doc.add_paragraph(
        "In this project, our team investigates a practical research question for Kazakh "
        "speech technology: Does expanding written numbers, prices, and dates into their "
        "spoken Kazakh forms make synthetic speech easier to understand? Modern end-to-end "
        "neural text-to-speech (TTS) models such as facebook/mms-tts-kaz synthesize natural "
        "Kazakh speech from Cyrillic text, yet real Kazakh news and statistical reports "
        "heavily rely on Arabic digits, currency symbols, percentage signs, and abbreviations. "
        "To evaluate the effect of front-end text normalization fairly, we designed a modular "
        f"rule-based Kazakh text normalizer on a separate development set of {n_dev} sentences "
        f"inspired by KazakhTTS2 conventions and tested it on a held-out set of {n_test} "
        "Kazakh statistical sentences balanced across five numeric categories (date, price, "
        "decimal_percent, integer_count, and mixed)."
    )
    doc.add_paragraph(
        "Using the same frozen facebook/mms-tts-kaz VITS checkpoint, fixed random seed (42), "
        "and identical synthesis settings, we generated 240 paired audio clips (120 baseline "
        "raw-text clips and 120 normalized clips). Direct vocabulary inspection showed that "
        "the model's 44-character tokenizer contains no digits (0–9), no percentage sign (%), "
        "and no tenge symbol (₸), causing raw numeric values to be dropped before synthesis. "
        f"In our counterbalanced blind listening evaluation ({n_listeners} fluent Kazakh "
        f"listeners, {n_trials} total ratings with zero repeated sentences per listener), "
        f"exact value transcription accuracy rose from {metrics['base_acc']:.1f}% "
        f"({metrics['base_correct']}/{metrics['base_total']}) on raw text to "
        f"{metrics['norm_acc']:.1f}% ({metrics['norm_correct']}/{metrics['norm_total']}) "
        f"after Kazakh text normalization (+{metrics['acc_gain']:.1f} percentage points). "
        f"Acoustic duration analysis confirmed that normalized utterances averaged "
        f"{oa['normalized_dur']:.2f} s compared to {oa['baseline_dur']:.2f} s for the "
        f"baseline ({oa['duration_ratio']:.2f}x mean ratio), demonstrating that front-end "
        "Kazakh normalization is essential for intelligible numeric speech synthesis."
    )

    # ------------------------------------------------------------------
    # Section 3: Introduction
    # ------------------------------------------------------------------
    doc.add_heading("3. Introduction", level=1)
    doc.add_paragraph(
        "Speech synthesis plays a growing role in Kazakh public services, accessibility "
        "readers, banking notifications, and automated news briefings. Much of the vital "
        "information in these domains consists of non-standard words such as calendar dates "
        "(15.03.2025, 2026 жылғы 1 желтоқсан), retail and budget prices (14 500 ₸, "
        "465,50 теңге, 742,8 млрд теңге), inflation rates (8,6%, 4,8%-ға), and demographic "
        "counts (20 182 003). Unlike English, reading these expressions aloud in Kazakh "
        "requires agglutinative morphology and vowel harmony: calendar years and days take "
        "ordinal suffixes (-ыншы/-інші/-ншы/-нші), decimals follow the structure "
        "'бүтін + denominator + fraction' (оннан for tenths, жүзден for hundredths), and "
        "case endings attached to symbols (4,8%-ға, 12 400 тг-ге) must transfer cleanly onto "
        "the expanded Kazakh words (пайызға, теңгеге)."
    )
    doc.add_paragraph(
        "Character-based neural TTS models trained on clean Kazakh transcripts typically learn "
        "acoustic mappings only for alphabetic Kazakh Cyrillic characters. When raw written "
        "text containing Arabic digits, currency glyphs, or consonant abbreviations is passed "
        "directly to synthesis, the tokenizer strips out-of-vocabulary characters or forces "
        "the acoustic model to pronounce unexpanded consonant clusters such as 'млрд' or 'тг'. "
        "Our project addresses this gap directly through the following research question: "
        "Does expanding written numbers, prices, and dates into their spoken Kazakh forms "
        "make synthetic speech easier to understand? To answer it rigorously, our team built "
        "a clean development-versus-test experimental split, implemented a transparent "
        "rule-based Kazakh text normalizer, synthesized matched audio pairs with a frozen "
        "VITS checkpoint, and measured intelligibility via a counterbalanced blind listening study."
    )

    # ------------------------------------------------------------------
    # Section 4: Literature Review
    # ------------------------------------------------------------------
    doc.add_heading("4. Literature Review", level=1)
    doc.add_paragraph(
        "Recent progress in Kazakh speech synthesis has shifted from two-stage pipelines "
        "toward end-to-end neural architectures. In our project's starting paper, "
        "End-to-End VITS Outperforms Two-Stage Tacotron 2 Synthesis for Kazakh: A Comparative "
        "Study on a New Multi-Domain Speech Corpus (Algorithms, 2026), the authors compared "
        "two-stage Tacotron 2 paired with a neural vocoder against end-to-end Variational "
        "Inference with Adversarial Learning for Text-to-Speech (VITS; Kim et al., 2021). "
        "Their comparative study demonstrated that end-to-end VITS produces higher speech "
        "naturalness and fewer alignment failures on Kazakh multi-domain utterances because "
        "it jointly learns monotonic text-to-speech alignment, stochastic duration modeling, "
        "and adversarial waveform generation without an intermediate spectrogram bottleneck."
    )
    doc.add_paragraph(
        "High-quality Kazakh speech corpora have also shaped how Kazakh TTS front-ends are "
        "expected to operate. KazakhTTS2 (Mussakhojayeva et al., 2022) expanded open-source "
        "Kazakh speech synthesis resources with multi-speaker studio recordings spanning "
        "news, literature, and formal prose, where transcripts represent numbers and dates "
        "in their spoken Kazakh word forms rather than raw digits. Similarly, Meta's Massively "
        "Multilingual Speech (MMS) project (Pratap et al., 2024) released over 1,100 "
        "language-specific VITS models, including facebook/mms-tts-kaz, trained directly on "
        "alphabetic character sequences. Because both corpus transcripts and MMS character "
        "vocabularies assume spoken-word input, front-end text normalization remains an "
        "indispensable bridge for low-resource agglutinative languages like Kazakh (Sproat & "
        "Jaitly, 2016). While neural sequence-to-sequence normalizers can occasionally "
        "hallucinate numeric digits, deterministic rule-based normalizers explicitly encode "
        "Kazakh vowel harmony, ordinal morphology, and unit conventions with zero numeric "
        "hallucination risk—making them well suited for statistical and financial speech."
    )

    # ------------------------------------------------------------------
    # Section 5: Dataset
    # ------------------------------------------------------------------
    doc.add_heading("5. Dataset", level=1)
    doc.add_paragraph(
        "To prevent our normalization rules from overfitting to evaluation prompts, our team "
        "maintained a strict separation between rule development and held-out testing:"
    )

    bullet_items = [
        f"Development Set (data/dev_examples.csv): {n_dev} Kazakh sentences inspired by "
        "KazakhTTS2 reading conventions covering cardinals, ordinals, numeric and prose dates, "
        "tenge/tiyn prices, scaled currency, decimals, percentages, and hyphenated suffixes.",
        f"Held-Out Test Set (data/kazakh_numbers_dates_test.csv): {n_test} realistic Kazakh "
        "sentences modeled on national statistical publications (macroeconomic indicators, "
        "inflation, wages, retail prices, demographics, and regional output), balanced evenly "
        "at 24 sentences per category across five categories: date, price, decimal_percent, "
        "integer_count, and mixed.",
        "Verification and Zero Leakage: Every test row pairs raw_text with a fluent-speaker "
        "verified normalized_text, key_value, and expected_ending_type. Automated checks "
        "confirmed 0 overlapping sentences between development and test files and 0 "
        "out-of-vocabulary characters in all 120 normalized test prompts.",
        f"Counterbalanced Blind Listening Sheets (data/listening_test_sheets.csv and "
        f"data/listener_scores.csv): All {n_listeners} fluent Kazakh listeners evaluated "
        f"all {n_test} sentences in randomized order (60 baseline and 60 normalized clips "
        "per listener; 12 baseline and 12 normalized per category) using blind clip codes "
        "(L1_001–L5_120). No listener ever heard both versions of the same sentence, yielding "
        f"{n_trials} unbiased evaluations ({metrics['base_total']} baseline and "
        f"{metrics['norm_total']} normalized).",
    ]
    for item in bullet_items:
        p = doc.add_paragraph(item, style="List Bullet")
        p.paragraph_format.space_after = Pt(4)

    p_t1 = doc.add_paragraph("Table 1. Summary of datasets and evaluation splits used in Project 11.")
    p_t1.runs[0].bold = True
    p_t1.paragraph_format.space_after = Pt(3)
    _add_styled_table(
        doc,
        headers=["File", "Records", "Role in Pipeline", "Balance / Split Details"],
        rows=[
            ["data/dev_examples.csv", str(n_dev), "Rule design & unit tests", "5 categories; 0 overlap with test"],
            ["data/kazakh_numbers_dates_test.csv", str(n_test), "Held-out TTS benchmark", "24 sentences x 5 categories"],
            ["data/listening_test_sheets.csv", str(n_trials), "Blind listening assignment", f"{n_listeners} listeners x 120 clips (60 B / 60 N)"],
            ["data/listener_scores.csv", str(n_trials), "Human intelligibility log", "Exact match (0/1) + 4 error labels"],
            ["outputs/synthesis_metadata.csv", str(n_test), "Acoustic & runtime log", "Paired durations for 240 WAV files"],
        ],
        col_widths=[2.1, 0.7, 1.7, 2.0],
        align_right_cols={1},
    )

    p_t2 = doc.add_paragraph("Table 2. Representative paired Kazakh test sentences (one per category).")
    p_t2.runs[0].bold = True
    p_t2.paragraph_format.space_after = Pt(3)
    sample_rows = []
    for cat in CATEGORIES_ORDER:
        row = metrics["test_df"][metrics["test_df"]["category"] == cat].iloc[0]
        sample_rows.append([
            row["sentence_id"],
            CATEGORY_LABELS[cat],
            row["raw_text"],
            row["normalized_text"],
        ])
    _add_styled_table(
        doc,
        headers=["ID", "Category", "Raw Written Kazakh", "Verified Spoken Kazakh (Normalized)"],
        rows=sample_rows,
        col_widths=[0.55, 0.95, 2.35, 2.65],
    )

    # ------------------------------------------------------------------
    # Section 6: Models, Methods, and Evaluation Metrics
    # ------------------------------------------------------------------
    doc.add_heading("6. Models, Methods, and Evaluation Metrics", level=1)

    doc.add_heading("6.1 Pretrained Kazakh VITS Model and Tokenizer Audit", level=2)
    doc.add_paragraph(
        f"We evaluated Meta's pretrained Kazakh VITS checkpoint facebook/mms-tts-kaz "
        f"(Hugging Face revision 5c8a1d86e6a952f78f9c5b0f5d3090c19d00ad63) via the "
        f"transformers VitsModel and AutoTokenizer interfaces. The model runs in eval() "
        f"mode under torch.inference_mode() and produces single-channel audio at "
        f"{oa['sampling_rate']:,} Hz. Because VITS includes a stochastic duration predictor "
        "and variational latent sampling, we reset torch.manual_seed(42) before every "
        "utterance so that baseline and normalized waveforms are synthesized under strictly "
        "identical stochastic settings. Inspecting the tokenizer revealed exactly 44 tokens "
        "(Kazakh Cyrillic letters, space, dash, underscore, and <unk>) with no digits (0–9) "
        "and no '%' or '₸' symbols."
    )

    doc.add_heading("6.2 Modular Rule-Based Kazakh Text Normalizer", level=2)
    doc.add_paragraph(
        "Our team structured the Kazakh normalizer into four ordered transformation stages "
        "built on reusable number-to-word and vowel-harmony helpers:"
    )
    stage_bullets = [
        "Cardinals & Ordinals (number_to_kazakh_words, to_kazakh_ordinal): Expands integers "
        "from 0 up to trillions (жүз, мың, миллион, миллиард, триллион). For ordinals, "
        "handles standard Kazakh stem forms (жиырма -> жиырмасыншы, қырық -> қырқыншы, "
        "елу -> елуінші) and applies back-vowel (а, о, ұ, ы -> -ыншы/-ншы) versus "
        "front-vowel (ә, е, ө, ү, і -> -інші/-нші) harmony.",
        "Stage 1 — Dates (expand_date): Runs first so dot-formatted dates (14.02.2025) are "
        "not confused with decimals. Expands DD.MM.YYYY into official Kazakh Year-Day-Month "
        "order, converts year ranges (2022–2025 жылдары), prose years (2025 ж., 2026 жылғы), "
        "and day-month locatives (16 желтоқсанда -> он алтыншы желтоқсанда).",
        "Stage 2 — Prices and Currency (expand_price): Runs before generic decimals so exact "
        "retail amounts (465,50 теңге) expand into tenge and tiyn (төрт жүз алпыс бес теңге "
        "елу тиын), whereas scaled macroeconomic amounts (742,8 млрд теңге) expand as Kazakh "
        "decimals followed by scale words and currency case suffixes (12 400 тг-ге -> теңгеге).",
        "Stage 3 — Decimals and Percentages (expand_decimal_or_percent): Expands comma/dot "
        "decimals via бүтін + denominator (оннан, жүзден, мыңнан) and attaches case suffixes "
        "directly onto пайыз (4,8%-ға -> төрт бүтін оннан сегіз пайызға).",
        "Stage 4 — Integers and Hyphenated Forms (expand_integers): Distinguishes Kazakh "
        "case suffixes (320-дан -> үш жүз жиырмадан) from hyphenated ordinals (1-тоқсанда "
        "-> бірінші тоқсанда), expands scale abbreviations (21 млн), and converts remaining "
        "space-grouped integers (20 182 003).",
    ]
    for item in stage_bullets:
        p = doc.add_paragraph(item, style="List Bullet")
        p.paragraph_format.space_after = Pt(4)

    doc.add_heading("6.3 Evaluation Metrics", level=2)
    doc.add_paragraph(
        "We evaluated both pipelines using three complementary metrics: (1) Exact Value "
        "Transcription Accuracy, defined as the percentage of listening trials where a fluent "
        "listener transcribed the exact numeric key value (or all key values in mixed prompts) "
        "correctly, reported overall and per category; (2) Error-Type Classification, dividing "
        "all incorrect trials into number_reading (dropped or misread numeric structure), "
        "pronunciation (slurred multi-digit acoustics or unexpanded abbreviations), and "
        "grammatical_ending (missing, orphaned, or clipped Kazakh suffixes); and (3) Acoustic "
        "Duration Ratio (normalized duration divided by baseline duration), providing an "
        "objective sanity check of skipped speech segments."
    )

    # ------------------------------------------------------------------
    # Section 7: Experiments and Results
    # ------------------------------------------------------------------
    doc.add_heading("7. Experiments and Results", level=1)
    doc.add_paragraph(
        "Figure 1 illustrates our five-stage experimental workflow. Before synthesizing any "
        f"held-out test audio, we ran automated unit tests on data/dev_examples.csv and "
        f"verified {n_dev}/{n_dev} (100.0%) exact rule matches. Applying the frozen normalizer "
        f"to all {n_test} held-out test sentences achieved 100.0% agreement with our human-"
        "verified spoken forms and left zero digits, symbols, or out-of-vocabulary characters."
    )
    _add_figure(
        doc,
        FIGURES_DIR / "pipeline_flowchart.png",
        "Figure 1. End-to-end Project 11 workflow from development rule design to blind listening evaluation.",
        width_in=6.3,
    )

    doc.add_heading("7.1 Tokenizer Diagnostic and Paired Acoustic Measurements", level=2)
    doc.add_paragraph(
        "Running AutoTokenizer on sentence S097 demonstrates immediately why raw numeric text "
        "breaks the baseline pipeline:"
    )
    _add_code_block(
        doc,
        f"Sentence S097 (raw):   {s097_row['raw_text']}\n"
        "Kept by baseline VITS: жылғы  қаңтарда ең төменгі жалақы    болды\n"
        f"Sentence S097 (norm):  {s097_row['normalized_text']}\n"
        f"Audio duration:        Baseline {s097_meta['baseline_duration_s']:.2f} s  vs.  "
        f"Normalized {s097_meta['normalized_duration_s']:.2f} s "
        f"({s097_meta['duration_ratio']:.2f}x)",
    )

    p_t3 = doc.add_paragraph(
        "Table 3. Mean synthesized clip duration, duration ratio, and CPU synthesis runtime by category."
    )
    p_t3.runs[0].bold = True
    p_t3.paragraph_format.space_after = Pt(3)
    acoustic_rows = []
    for cat in CATEGORIES_ORDER:
        r = cat_ac.loc[cat]
        acoustic_rows.append([
            CATEGORY_LABELS[cat],
            str(int(r["sentences"])),
            f"{r['baseline_dur']:.2f} s",
            f"{r['normalized_dur']:.2f} s",
            f"{r['duration_ratio']:.2f}x",
            f"{r['baseline_rt']:.2f} s",
            f"{r['normalized_rt']:.2f} s",
        ])
    acoustic_rows.append([
        "Overall (All 120)",
        str(n_test),
        f"{oa['baseline_dur']:.2f} s",
        f"{oa['normalized_dur']:.2f} s",
        f"{oa['duration_ratio']:.2f}x",
        f"{oa['baseline_rt']:.2f} s",
        f"{oa['normalized_rt']:.2f} s",
    ])
    _add_styled_table(
        doc,
        headers=[
            "Category", "N", "Baseline Dur.", "Normalized Dur.",
            "Dur. Ratio", "Baseline RT", "Normalized RT",
        ],
        rows=acoustic_rows,
        col_widths=[1.35, 0.45, 0.95, 1.05, 0.8, 0.95, 0.95],
        align_right_cols={1, 2, 3, 4, 5, 6},
    )

    _add_figure(
        doc,
        FIGURES_DIR / "waveform_spectrogram_comparison.png",
        f"Figure 2. Side-by-side waveform and log-Mel spectrogram comparison on sentence S097 "
        f"(Baseline {s097_meta['baseline_duration_s']:.2f} s vs. Normalized {s097_meta['normalized_duration_s']:.2f} s).",
        width_in=6.2,
    )
    doc.add_paragraph(
        f"Figure 2 visualizes the acoustic consequence of character dropping on S097. The "
        f"baseline waveform and log-Mel spectrogram end at {s097_meta['baseline_duration_s']:.2f} s "
        "with empty trailing space because the year, calendar day, and salary figure were "
        f"removed before VITS encoding. The normalized output spans {s097_meta['normalized_duration_s']:.2f} s "
        "with continuous harmonic formant bands across the complete spoken Kazakh date and price. "
        "As shown in Table 3 and Figure 3, this pattern holds across every category, peaking "
        f"in mixed sentences ({cat_ac.loc['mixed', 'baseline_dur']:.2f} s vs. "
        f"{cat_ac.loc['mixed', 'normalized_dur']:.2f} s, {oa['mixed_ratio']:.2f}x mean ratio) "
        "where two or three numeric expressions appear in one sentence. Average CPU inference "
        f"time grows proportionally with spoken length ({oa['baseline_rt']:.2f} s to "
        f"{oa['normalized_rt']:.2f} s per clip)."
    )
    _add_figure(
        doc,
        FIGURES_DIR / "duration_comparison_by_category.png",
        "Figure 3. Mean synthesized clip duration by number category across all 120 paired test sentences.",
        width_in=5.8,
    )

    doc.add_heading("7.2 Human Listening Intelligibility and Error Breakdown", level=2)
    p_t4 = doc.add_paragraph(
        f"Table 4. Exact value transcription accuracy by number category ({n_trials} blind evaluations)."
    )
    p_t4.runs[0].bold = True
    p_t4.paragraph_format.space_after = Pt(3)
    acc_rows = []
    for cat in CATEGORIES_ORDER:
        b_c = int(metrics["cat_counts"].loc[cat, "baseline"])
        b_t = int(metrics["cat_totals"].loc[cat, "baseline"])
        n_c = int(metrics["cat_counts"].loc[cat, "normalized"])
        n_t = int(metrics["cat_totals"].loc[cat, "normalized"])
        acc_rows.append([
            CATEGORY_LABELS[cat],
            f"{cat_acc.loc[cat, 'baseline']:.1f}% ({b_c}/{b_t})",
            f"{cat_acc.loc[cat, 'normalized']:.1f}% ({n_c}/{n_t})",
            f"+{cat_acc.loc[cat, 'gain_pp']:.1f} pp",
        ])
    acc_rows.append([
        "Overall",
        f"{metrics['base_acc']:.1f}% ({metrics['base_correct']}/{metrics['base_total']})",
        f"{metrics['norm_acc']:.1f}% ({metrics['norm_correct']}/{metrics['norm_total']})",
        f"+{metrics['acc_gain']:.1f} pp",
    ])
    _add_styled_table(
        doc,
        headers=["Category", "Baseline Accuracy", "Normalized Accuracy", "Improvement"],
        rows=acc_rows,
        col_widths=[1.7, 1.7, 1.7, 1.4],
        align_right_cols={1, 2, 3},
    )

    min_l = float(metrics["listener_acc"]["normalized"].min())
    max_l = float(metrics["listener_acc"]["normalized"].max())
    doc.add_paragraph(
        f"Table 4 and Figure 4 present our main listening results. Across all {n_listeners} "
        f"fluent Kazakh listeners, baseline accuracy was {metrics['base_acc']:.1f}% "
        f"({metrics['base_correct']}/{metrics['base_total']}) across every category, whereas "
        f"normalized Kazakh speech achieved {metrics['norm_acc']:.1f}% overall exact value "
        f"accuracy ({metrics['norm_correct']}/{metrics['norm_total']}), with strong "
        f"consistency across individual raters (ranging from {min_l:.1f}% to {max_l:.1f}% "
        "on normalized clips)."
    )
    _add_figure(
        doc,
        FIGURES_DIR / "accuracy_by_category.png",
        "Figure 4. Exact value transcription accuracy by number category (Baseline vs. Normalized).",
        width_in=5.9,
    )

    p_t5 = doc.add_paragraph(
        f"Table 5. Error-type distribution across {metrics['base_total']} baseline and "
        f"{metrics['norm_total']} normalized trials."
    )
    p_t5.runs[0].bold = True
    p_t5.paragraph_format.space_after = Pt(3)
    err_rows = []
    for err_key in ERROR_ORDER:
        b_e = int(err_df.loc[err_key, "baseline"])
        n_e = int(err_df.loc[err_key, "normalized"])
        err_rows.append([
            ERROR_LABELS[err_key],
            str(b_e),
            f"{100.0 * b_e / metrics['base_total']:.1f}%",
            str(n_e),
            f"{100.0 * n_e / metrics['norm_total']:.1f}%",
        ])
    b_err_tot = int(err_df["baseline"].sum())
    n_err_tot = int(err_df["normalized"].sum())
    err_rows.append([
        "Total Errors",
        str(b_err_tot),
        f"{100.0 * b_err_tot / metrics['base_total']:.1f}%",
        str(n_err_tot),
        f"{100.0 * n_err_tot / metrics['norm_total']:.1f}%",
    ])
    _add_styled_table(
        doc,
        headers=["Error Category", "Baseline Count", "Baseline Rate", "Normalized Count", "Normalized Rate"],
        rows=err_rows,
        col_widths=[1.8, 1.15, 1.15, 1.25, 1.15],
        align_right_cols={1, 2, 3, 4},
    )

    _add_figure(
        doc,
        FIGURES_DIR / "error_type_distribution.png",
        "Figure 5. Distribution of number_reading, pronunciation, and grammatical_ending errors across both pipelines.",
        width_in=5.8,
    )

    # ------------------------------------------------------------------
    # Section 8: Discussion
    # ------------------------------------------------------------------
    doc.add_heading("8. Discussion", level=1)
    doc.add_paragraph(
        f"The jump from {metrics['base_acc']:.1f}% to {metrics['norm_acc']:.1f}% exact value "
        "transcription accuracy is directly explained by our tokenizer and acoustic findings. "
        "Because facebook/mms-tts-kaz filters out Arabic digits and currency/percent symbols, "
        f"baseline failures are overwhelmingly number_reading errors ({int(err_df.loc['number_reading', 'baseline'])} "
        f"of {b_err_tot} errors), accompanied by {int(err_df.loc['pronunciation', 'baseline'])} "
        "pronunciation failures where bare abbreviations (млн, млрд, трлн, тг) are spoken as "
        f"consonant clusters and {int(err_df.loc['grammatical_ending', 'baseline'])} "
        "grammatical_ending errors where orphaned suffixes (-ға, -дан, -ден) appear without a stem."
    )
    doc.add_paragraph(
        "After Kazakh text normalization eliminates digit omission, accuracy is highest on "
        f"date ({cat_acc.loc['date', 'normalized']:.1f}%), price "
        f"({cat_acc.loc['price', 'normalized']:.1f}%), and integer_count "
        f"({cat_acc.loc['integer_count', 'normalized']:.1f}%), while decimal_percent "
        f"({cat_acc.loc['decimal_percent', 'normalized']:.1f}%) and mixed "
        f"({cat_acc.loc['mixed', 'normalized']:.1f}%) are slightly more demanding. Mixed "
        "sentences require a listener to transcribe two or three distinct numeric values "
        "within a single ~10-second utterance, so mishearing even one digit marks the entire "
        "trial incorrect. Across the remaining "
        f"{n_err_tot} normalized errors ({100.0 * n_err_tot / metrics['norm_total']:.1f}%), "
        f"pronunciation ({int(err_df.loc['pronunciation', 'normalized'])}) overtakes "
        f"grammatical_ending ({int(err_df.loc['grammatical_ending', 'normalized'])}) and "
        f"number_reading ({int(err_df.loc['number_reading', 'normalized'])}). Table 6 "
        "summarizes concrete error cases observed in our listening log."
    )

    p_t6 = doc.add_paragraph("Table 6. Representative remaining error cases on normalized Kazakh speech.")
    p_t6.runs[0].bold = True
    p_t6.paragraph_format.space_after = Pt(3)
    target_err_ids = ["S073", "S074", "S052", "S066", "S027", "S011"]
    err_table_rows = []
    ne_df = metrics["norm_errors_df"]
    for sid in target_err_ids:
        matches = ne_df[ne_df["sentence_id"] == sid]
        if not matches.empty:
            r = matches.iloc[0]
            err_table_rows.append([
                r["sentence_id"],
                CATEGORY_LABELS[r["category"]],
                r["key_value"],
                r["heard_value"],
                r["error_type"],
                r["notes"],
            ])
    _add_styled_table(
        doc,
        headers=["ID", "Category", "Key Value", "Heard Value", "Error Type", "Observed Cause"],
        rows=err_table_rows,
        col_widths=[0.5, 0.85, 0.95, 1.0, 1.05, 2.15],
    )

    doc.add_heading("Limitations", level=2)
    lim_bullets = [
        "Rule Scope on Edge Cases: Our normalizer focuses on Kazakh statistical and news "
        "conventions. Ambiguous numeric formats such as telephone numbers, postal codes, "
        "sport scores, Roman numerals, or domain-specific abbreviations (e.g., км/сағ, т.б.) "
        "would require additional context disambiguation.",
        "Single Pretrained Checkpoint: All 240 clips were synthesized with one single-speaker "
        "VITS model (facebook/mms-tts-kaz). As Table 6 shows, VITS occasionally accelerates "
        "through 7–8 digit integers (S073, S074) or softens word-final suffixes (S052, S011).",
        f"Human Evaluation Scale: Our listening study included {n_listeners} fluent Kazakh "
        "team members and measured objective exact-value transcription rather than subjective "
        "Mean Opinion Score (MOS) naturalness ratings across a larger external listener pool.",
    ]
    for item in lim_bullets:
        p = doc.add_paragraph(item, style="List Bullet")
        p.paragraph_format.space_after = Pt(4)

    # ------------------------------------------------------------------
    # Section 9: Conclusion
    # ------------------------------------------------------------------
    doc.add_heading("9. Conclusion", level=1)
    doc.add_paragraph(
        "Our experiments provide a clear affirmative answer to our research question: "
        "expanding written numbers, prices, and dates into grammatically accurate spoken "
        "Kazakh makes synthetic speech dramatically easier to understand. On 120 held-out "
        "Kazakh statistical sentences evaluated blindly across 600 counterbalanced listening "
        f"trials, rule-based Kazakh text normalization raised exact value transcription "
        f"accuracy from {metrics['base_acc']:.1f}% to {metrics['norm_acc']:.1f}% while "
        f"restoring skipped numeric segments ({oa['duration_ratio']:.2f}x mean audio duration). "
        "Because character-based Kazakh VITS checkpoints omit digits and currency/percent "
        "symbols at tokenization, a lightweight, vowel-harmony-aware front-end normalizer is "
        "an essential component for reliable Kazakh speech synthesis. In future work, inserting "
        "short prosodic comma pauses inside 7–8 digit numbers and testing multi-speaker "
        "KazakhTTS2 VITS checkpoints can reduce the small remaining pronunciation error rate."
    )

    # ------------------------------------------------------------------
    # Section 10: References
    # ------------------------------------------------------------------
    doc.add_heading("10. References", level=1)
    refs = [
        "1. End-to-End VITS Outperforms Two-Stage Tacotron 2 Synthesis for Kazakh: A Comparative Study on a New Multi-Domain Speech Corpus. Algorithms, 2026. (Project 11 starting paper.)",
        "2. Kim, J., Kong, J., & Son, J. (2021). Conditional Variational Autoencoder with Adversarial Learning for End-to-End Text-to-Speech (VITS). Proceedings of ICML 2021.",
        "3. Mussakhojayeva, S., Khassanov, Y., & Atakan Varol, H. (2022). KazakhTTS2: Extending the Open-Source Kazakh TTS Corpus with More Data, Speakers, and Topics. Proceedings of LREC 2022.",
        "4. Pratap, V., Tjandra, A., Shi, B., Tomasello, P., Babu, A., Kundu, S., Elkahky, A., Ni, Z., Vyas, A., Fazel-Zarandi, M., Baevski, A., Adi, Y., Zhang, X., Hsu, W.-N., Conneau, A., & Auli, M. (2024). Scaling Speech Technology to 1,000+ Languages (MMS / facebook/mms-tts-kaz). Journal of Machine Learning Research (JMLR).",
        "5. Sproat, R., & Jaitly, N. (2016). RNN Approaches to Text Normalization: A Challenge. arXiv:1611.00068.",
        "6. Bureau of National Statistics of the Agency for Strategic Planning and Reforms of the Republic of Kazakhstan (stat.gov.kz). Public statistical bulletins used as phrasing and numeric format references.",
        "7. Wolf, T., et al. (2020). Transformers: State-of-the-Art Natural Language Processing. EMNLP; McFee, B., et al. (2015). librosa: Audio and Music Signal Analysis in Python.",
    ]
    for r in refs:
        p = doc.add_paragraph(r)
        p.paragraph_format.left_indent = Inches(0.25)
        p.paragraph_format.first_line_indent = Inches(-0.25)
        p.paragraph_format.space_after = Pt(4)

    # ------------------------------------------------------------------
    # Section 11: Appendix
    # ------------------------------------------------------------------
    doc.add_heading("11. Appendix: Normalization Pseudocode and Code Excerpts", level=1)
    doc.add_heading("A.1 Four-Stage Kazakh Text Normalization Pseudocode", level=2)
    _add_code_block(
        doc,
        "ALGORITHM NormalizeKazakhText(raw_text)\n"
        "  1. text <- strip(raw_text)\n"
        "  2. text <- ExpandDate(text)\n"
        "       - Replace DD.MM.YYYY with '<year_ordinal> жылғы <day_ordinal> <month>'\n"
        "       - Replace year ranges and 'YYYY жыл*/ж.' with ordinal year forms\n"
        "       - Replace '<day> <month*>' with '<day_ordinal> <month*>'\n"
        "  3. text <- ExpandPrice(text)\n"
        "       - Replace scaled currency ('мың/млн/млрд/трлн + ₸/тг/теңге')\n"
        "       - Replace two-decimal retail prices with '<tenge> теңге <tiyn> тиын'\n"
        "       - Replace integer prices and attach currency case suffixes\n"
        "  4. text <- ExpandDecimalOrPercent(text)\n"
        "       - Replace percentages ('%[-suffix]') using 'бүтін оннан/жүзден ... пайыз'\n"
        "       - Replace remaining scaled and standalone decimal values\n"
        "  5. text <- ExpandIntegers(text)\n"
        "       - If hyphenated tail is in KAZAKH_CASE_SUFFIXES: attach to cardinal\n"
        "       - Else if hyphenated noun (e.g., '1-тоқсан'): use ordinal form\n"
        "       - Expand remaining scale abbreviations and space-grouped integers\n"
        "  6. Collapse extra spaces; capitalize first character if raw_text began with a digit\n"
        "  RETURN text",
    )

    doc.add_heading("A.2 Python Excerpt: Vowel-Harmonic Kazakh Ordinal Helper", level=2)
    _add_code_block(
        doc,
        "def to_kazakh_ordinal(n):\n"
        "    words = number_to_kazakh_words(n).split()\n"
        "    last_word = words[-1]\n"
        "    if last_word in SPECIAL_ORDINALS:\n"
        "        words[-1] = SPECIAL_ORDINALS[last_word]\n"
        "        return ' '.join(words)\n"
        "\n"
        "    last_vowel = 'а'\n"
        "    for ch in reversed(last_word):\n"
        "        if ch in ALL_VOWELS:\n"
        "            last_vowel = ch\n"
        "            break\n"
        "\n"
        "    is_back = last_vowel in BACK_VOWELS\n"
        "    if last_word[-1] in ALL_VOWELS:\n"
        "        suffix = 'ншы' if is_back else 'нші'\n"
        "    else:\n"
        "        suffix = 'ыншы' if is_back else 'інші'\n"
        "    words[-1] = last_word + suffix\n"
        "    return ' '.join(words)",
    )

    doc.add_heading("A.3 Python Excerpt: Tenge/Tiyn vs. Scaled Currency Expansion", level=2)
    _add_code_block(
        doc,
        "def _replace_tenge_tiyn(match):\n"
        "    tenge_val = _clean_int_str(match.group(1))\n"
        "    tiyn_val = int(match.group(2))\n"
        "    curr_word = CURRENCY_WORDS[match.group(3)] + (match.group(4) or '')\n"
        "    tenge_words = number_to_kazakh_words(tenge_val)\n"
        "    if tiyn_val == 0:\n"
        "        return f'{tenge_words} {curr_word}'\n"
        "    tiyn_words = number_to_kazakh_words(tiyn_val)\n"
        "    return f'{tenge_words} {curr_word} {tiyn_words} тиын'",
    )

    doc.save(REPORT_PATH)
    return REPORT_PATH


# ---------------------------------------------------------------------------
# 4. Part B — Visual 10-Slide Widescreen Presentation (.pptx)
# ---------------------------------------------------------------------------

NAVY = PptxRGB(0x1B, 0x36, 0x5D)
SLATE = PptxRGB(0x1E, 0x29, 0x3B)
MUTED = PptxRGB(0x47, 0x55, 0x69)
TEAL = PptxRGB(0x0D, 0x94, 0x88)
TEAL_BG = PptxRGB(0xF0, 0xFD, 0xFA)
CORAL = PptxRGB(0xE1, 0x1D, 0x48)
CORAL_BG = PptxRGB(0xFF, 0xF1, 0xF2)
BG_LIGHT = PptxRGB(0xF8, 0xFA, 0xFC)
WHITE = PptxRGB(0xFF, 0xFF, 0xFF)
BORDER_GRAY = PptxRGB(0xCB, 0xD5, 0xE1)
SOFT_BLUE = PptxRGB(0xEF, 0xF6, 0xFF)


def _set_slide_bg(slide, color):
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = color


def _add_rect(slide, left, top, width, height, fill_color, border_color=None, border_pt=1.0, rounded=True):
    shape_type = MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE
    shape = slide.shapes.add_shape(
        shape_type, PptxInches(left), PptxInches(top), PptxInches(width), PptxInches(height)
    )
    if rounded:
        shape.adjustments[0] = 0.06
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill_color
    if border_color is not None:
        shape.line.color.rgb = border_color
        shape.line.width = PptxPt(border_pt)
    else:
        shape.line.fill.background()
    return shape


def _add_header(slide, title_text, slide_num, total_slides=10):
    _set_slide_bg(slide, BG_LIGHT)
    _add_rect(slide, 0, 0, 13.333, 0.92, NAVY, rounded=False)

    tb = slide.shapes.add_textbox(PptxInches(0.55), PptxInches(0.14), PptxInches(11.3), PptxInches(0.64))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    run = p.add_run()
    run.text = title_text
    run.font.name = "Calibri"
    run.font.size = PptxPt(28)
    run.font.bold = True
    run.font.color.rgb = WHITE

    # Slide number pill
    nb = slide.shapes.add_textbox(PptxInches(11.95), PptxInches(0.20), PptxInches(0.95), PptxInches(0.50))
    ntf = nb.text_frame
    ntf.vertical_anchor = MSO_ANCHOR.MIDDLE
    np_ = ntf.paragraphs[0]
    np_.alignment = PP_ALIGN.RIGHT
    nrun = np_.add_run()
    nrun.text = f"{slide_num} / {total_slides}"
    nrun.font.name = "Calibri"
    nrun.font.size = PptxPt(14)
    nrun.font.bold = True
    nrun.font.color.rgb = PptxRGB(0xCB, 0xD5, 0xE1)


def _add_textbox(
    slide, left, top, width, height, text, font_size=16, bold=False,
    color=SLATE, align=PP_ALIGN.LEFT, font_name="Calibri", anchor=MSO_ANCHOR.TOP,
):
    tb = slide.shapes.add_textbox(
        PptxInches(left), PptxInches(top), PptxInches(width), PptxInches(height)
    )
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    tf.margin_left = PptxInches(0.05)
    tf.margin_right = PptxInches(0.05)
    tf.margin_top = PptxInches(0.03)
    tf.margin_bottom = PptxInches(0.03)
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    run.font.name = font_name
    run.font.size = PptxPt(font_size)
    run.font.bold = bold
    run.font.color.rgb = color
    return tb


def _add_bullets(slide, left, top, width, height, items, font_size=16, color=SLATE, space_after=8):
    tb = slide.shapes.add_textbox(
        PptxInches(left), PptxInches(top), PptxInches(width), PptxInches(height)
    )
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = PptxInches(0.06)
    tf.margin_right = PptxInches(0.06)
    tf.margin_top = PptxInches(0.04)
    tf.margin_bottom = PptxInches(0.04)
    for idx, item in enumerate(items):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.space_after = PptxPt(space_after)
        run = p.add_run()
        run.text = f"•  {item}"
        run.font.name = "Calibri"
        run.font.size = PptxPt(font_size)
        run.font.color.rgb = color
    return tb


def _add_kpi_card(
    slide, left, top, width, height, value_text, label_text,
    accent_color=NAVY, fill_color=WHITE, value_size=26,
):
    _add_rect(slide, left, top, width, height, fill_color, border_color=BORDER_GRAY, border_pt=1.2)
    _add_rect(slide, left, top, width, 0.12, accent_color, rounded=False)
    _add_textbox(
        slide, left + 0.10, top + 0.22, width - 0.20, height * 0.48,
        value_text, font_size=value_size, bold=True, color=accent_color,
        align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE,
    )
    _add_textbox(
        slide, left + 0.10, top + 0.20 + height * 0.48, width - 0.20, height * 0.34,
        label_text, font_size=13.5, bold=True, color=MUTED,
        align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE,
    )


def _add_image_fit(slide, img_path, box_left, box_top, box_w, box_h):
    """Insert an image centered inside the bounding box while preserving aspect ratio."""
    with Image.open(img_path) as im:
        iw, ih = im.size
    aspect = iw / ih
    box_aspect = box_w / box_h

    if aspect > box_aspect:
        w = box_w
        h = box_w / aspect
    else:
        h = box_h
        w = box_h * aspect

    left = box_left + (box_w - w) / 2.0
    top = box_top + (box_h - h) / 2.0
    slide.shapes.add_picture(
        str(img_path), PptxInches(left), PptxInches(top), width=PptxInches(w), height=PptxInches(h)
    )


def build_presentation(metrics):
    """Create the 10-slide widescreen presentation Project11_Presentation.pptx."""
    prs = Presentation()
    prs.slide_width = PptxInches(13.333)
    prs.slide_height = PptxInches(7.5)
    blank_layout = prs.slide_layouts[6]

    oa = metrics["overall_acoustic"]
    cat_acc = metrics["cat_acc"]
    cat_ac = metrics["cat_acoustic"]
    err_df = metrics["err_counts"]
    s097_meta = metrics["s097_meta"]
    s097_row = metrics["s097_row"]

    n_dev = len(metrics["dev_df"])
    n_test = len(metrics["test_df"])
    n_trials = len(metrics["scores_df"])

    # ------------------------------------------------------------------
    # Slide 1 — Title Slide
    # ------------------------------------------------------------------
    s1 = prs.slides.add_slide(blank_layout)
    _set_slide_bg(s1, NAVY)
    _add_rect(s1, 0, 0, 0.28, 7.5, TEAL, rounded=False)
    _add_rect(s1, 0.90, 0.72, 2.35, 0.44, TEAL, rounded=True)
    _add_textbox(
        s1, 0.90, 0.72, 2.35, 0.44, "PROJECT 11  •  KBTU",
        font_size=14, bold=True, color=WHITE, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE,
    )

    _add_textbox(
        s1, 0.90, 1.40, 11.6, 1.55, PROJECT_TITLE,
        font_size=40, bold=True, color=WHITE,
    )
    _add_textbox(
        s1, 0.90, 2.95, 11.4, 0.70,
        "Rule-Based Kazakh Text Normalization for End-to-End VITS Speech Synthesis",
        font_size=21, bold=False, color=PptxRGB(0x99, 0xF6, 0xE4),
    )

    # Team 11 card
    _add_rect(s1, 0.90, 4.15, 11.5, 2.10, PptxRGB(0x13, 0x29, 0x4B), border_color=TEAL, border_pt=1.5)
    _add_textbox(
        s1, 1.20, 4.35, 10.9, 0.45,
        f"{TEAM_NAME}  |  CSCI1210 — Artificial Intelligence (Fall 2026)",
        font_size=18, bold=True, color=PptxRGB(0x5E, 0xEA, 0xD4),
    )
    _add_textbox(
        s1, 1.20, 4.86, 10.9, 0.68,
        TEAM_MEMBERS,
        font_size=17.5, bold=True, color=WHITE,
    )
    _add_textbox(
        s1, 1.20, 5.60, 10.9, 0.45,
        f"INSTRUCTOR: {INSTRUCTOR}   •   December 2026",
        font_size=15, bold=False, color=PptxRGB(0xCB, 0xD5, 0xE1),
    )

    # ------------------------------------------------------------------
    # Slide 2 — The Problem & Root Cause
    # ------------------------------------------------------------------
    s2 = prs.slides.add_slide(blank_layout)
    _add_header(s2, "The Problem & Root Cause in Kazakh VITS TTS", 2)

    # Central diagnostic badge
    _add_rect(s2, 1.35, 1.18, 10.63, 0.85, NAVY, border_color=TEAL, border_pt=1.5)
    _add_textbox(
        s2, 1.50, 1.24, 10.33, 0.73,
        "facebook/mms-tts-kaz Tokenizer Audit:   44 Cyrillic Chars   |   0 Digits (0–9)   |   0 Symbols (% , ₸)",
        font_size=19, bold=True, color=WHITE, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE,
    )

    # Left card: Baseline Raw Input (Coral)
    _add_rect(s2, 0.60, 2.30, 5.85, 4.75, WHITE, border_color=CORAL, border_pt=2.0)
    _add_rect(s2, 0.60, 2.30, 5.85, 0.62, CORAL, rounded=False)
    _add_textbox(
        s2, 0.80, 2.34, 5.45, 0.54, "BASELINE: Raw Written Kazakh (S097)",
        font_size=18, bold=True, color=WHITE, anchor=MSO_ANCHOR.MIDDLE,
    )
    _add_rect(s2, 0.85, 3.12, 5.35, 1.08, CORAL_BG, border_color=CORAL, border_pt=1.0)
    _add_textbox(
        s2, 0.98, 3.20, 5.10, 0.92,
        f"Input:  {s097_row['raw_text']}",
        font_size=16, bold=True, color=SLATE, anchor=MSO_ANCHOR.MIDDLE,
    )
    _add_rect(s2, 0.85, 4.38, 5.35, 0.95, PptxRGB(0xF1, 0xF5, 0xF9), border_color=BORDER_GRAY, border_pt=1.0)
    _add_textbox(
        s2, 0.98, 4.44, 5.10, 0.82,
        "Spoken by VITS:  \"жылғы қаңтарда ең төменгі жалақы болды\"",
        font_size=15, bold=False, color=CORAL, anchor=MSO_ANCHOR.MIDDLE,
    )
    _add_bullets(
        s2, 0.85, 5.52, 5.35, 1.35,
        [
            "Year, day, salary, and '₸' silently dropped",
            f"Clip ends early at {s097_meta['baseline_duration_s']:.2f} s",
            "Listeners hear missing numeric facts",
        ],
        font_size=16, color=SLATE, space_after=6,
    )

    # Right card: Normalized Input (Teal)
    _add_rect(s2, 6.88, 2.30, 5.85, 4.75, WHITE, border_color=TEAL, border_pt=2.0)
    _add_rect(s2, 6.88, 2.30, 5.85, 0.62, TEAL, rounded=False)
    _add_textbox(
        s2, 7.04, 2.34, 5.55, 0.54, "OUR PIPELINE: Normalized Spoken Kazakh (S097)",
        font_size=16, bold=True, color=WHITE, anchor=MSO_ANCHOR.MIDDLE,
    )
    _add_rect(s2, 7.13, 3.12, 5.35, 1.38, TEAL_BG, border_color=TEAL, border_pt=1.0)
    _add_textbox(
        s2, 7.26, 3.18, 5.10, 1.26,
        f"Input:  {s097_row['normalized_text']}",
        font_size=15, bold=True, color=SLATE, anchor=MSO_ANCHOR.MIDDLE,
    )
    _add_bullets(
        s2, 7.13, 4.78, 5.35, 2.10,
        [
            "100% in-vocabulary Kazakh Cyrillic tokens",
            "Proper vowel harmony & ordinal endings",
            f"Full spoken utterance lasts {s097_meta['normalized_duration_s']:.2f} s",
            "Same frozen VITS checkpoint & seed (42)",
        ],
        font_size=16, color=SLATE, space_after=8,
    )

    # ------------------------------------------------------------------
    # Slide 3 — Our Experimental Workflow
    # ------------------------------------------------------------------
    s3 = prs.slides.add_slide(blank_layout)
    _add_header(s3, "Our End-to-End Experimental Workflow", 3)

    _add_rect(s3, 0.50, 1.15, 12.33, 3.20, WHITE, border_color=BORDER_GRAY, border_pt=1.2)
    _add_image_fit(s3, FIGURES_DIR / "pipeline_flowchart.png", 0.65, 1.25, 12.03, 3.00)

    stage_cards = [
        ("Rule Separation", "25 KazakhTTS2 dev examples kept strictly separate from test prompts", NAVY),
        ("Controlled Synthesis", "Frozen facebook/mms-tts-kaz, 16 kHz audio, SEED = 42 per clip", TEAL),
        ("Blind Counterbalancing", "5 fluent listeners; 60 raw + 60 normalized; zero repeats per rater", NAVY),
        ("Multi-Level Metrics", "Exact value accuracy, error taxonomy, and acoustic duration checks", TEAL),
    ]
    card_w = 2.88
    gap_x = 0.27
    for idx, (ctitle, cdesc, acc_col) in enumerate(stage_cards):
        cx = 0.50 + idx * (card_w + gap_x)
        _add_rect(s3, cx, 4.65, card_w, 2.40, WHITE, border_color=BORDER_GRAY, border_pt=1.2)
        _add_rect(s3, cx, 4.65, card_w, 0.12, acc_col, rounded=False)
        _add_textbox(
            s3, cx + 0.14, 4.88, card_w - 0.28, 0.50, ctitle,
            font_size=15.5, bold=True, color=acc_col,
        )
        _add_textbox(
            s3, cx + 0.16, 5.42, card_w - 0.32, 1.45, cdesc,
            font_size=15, color=SLATE,
        )

    # ------------------------------------------------------------------
    # Slide 4 — Dataset & Blind Listening Design
    # ------------------------------------------------------------------
    s4 = prs.slides.add_slide(blank_layout)
    _add_header(s4, "Dataset & Counterbalanced Blind Listening Design", 4)

    kpis = [
        (f"{n_dev}", "Dev Examples (100% Pass)", NAVY),
        (f"{n_test}", "Held-Out Stat Sentences", TEAL),
        ("5 x 24", "Balanced Categories", NAVY),
        (f"{n_trials}", "Blind Ratings (5 Listeners)", TEAL),
    ]
    kw = 2.86
    kgap = 0.29
    for idx, (val, lbl, col) in enumerate(kpis):
        _add_kpi_card(s4, 0.50 + idx * (kw + kgap), 1.18, kw, 1.50, val, lbl, accent_color=col)

    # Sample transformations card
    _add_rect(s4, 0.50, 2.95, 12.33, 4.15, WHITE, border_color=BORDER_GRAY, border_pt=1.2)
    _add_rect(s4, 0.50, 2.95, 12.33, 0.52, NAVY, rounded=False)
    _add_textbox(
        s4, 0.72, 2.99, 11.8, 0.44,
        "Sample Paired Test Transformations Across All 5 Categories (0% Dev/Test Overlap)",
        font_size=16, bold=True, color=WHITE, anchor=MSO_ANCHOR.MIDDLE,
    )

    sample_pairs = [
        ("Date", "14.02.2025 күні", "екі мың жиырма бесінші жылғы он төртінші ақпан күні"),
        ("Price", "465,50 теңге / 742,8 млрд теңге", "төрт жүз алпыс бес теңге елу тиын / ... миллиард теңге"),
        ("Decimal / %", "4,8%-ға өсті", "төрт бүтін оннан сегіз пайызға өсті"),
        ("Integer Count", "20 182 003 адам / 320-дан", "жиырма миллион жүз сексен екі мың үш / үш жүз жиырмадан"),
        ("Mixed", "2025 жылғы 1 қаңтарда 85 000 ₸", "екі мың жиырма бесінші жылғы бірінші қаңтарда сексен бес мың теңге"),
    ]
    row_y = 3.60
    for cat_lbl, raw_ex, norm_ex in sample_pairs:
        _add_rect(s4, 0.72, row_y, 1.55, 0.54, SOFT_BLUE, border_color=NAVY, border_pt=1.0)
        _add_textbox(
            s4, 0.75, row_y, 1.50, 0.54, cat_lbl,
            font_size=13, bold=True, color=NAVY, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE,
        )
        _add_rect(s4, 2.40, row_y, 3.60, 0.54, CORAL_BG, border_color=BORDER_GRAY, border_pt=0.8)
        _add_textbox(
            s4, 2.48, row_y, 3.45, 0.54, raw_ex,
            font_size=13, bold=True, color=SLATE, anchor=MSO_ANCHOR.MIDDLE,
        )
        _add_textbox(
            s4, 6.02, row_y, 0.42, 0.54, "->",
            font_size=15, bold=True, color=TEAL, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE,
        )
        _add_rect(s4, 6.46, row_y, 6.15, 0.54, TEAL_BG, border_color=BORDER_GRAY, border_pt=0.8)
        _add_textbox(
            s4, 6.54, row_y, 6.00, 0.54, norm_ex,
            font_size=13, bold=False, color=SLATE, anchor=MSO_ANCHOR.MIDDLE,
        )
        row_y += 0.67

    # ------------------------------------------------------------------
    # Slide 5 — Modular Kazakh Text Normalizer
    # ------------------------------------------------------------------
    s5 = prs.slides.add_slide(blank_layout)
    _add_header(s5, "Our 4-Stage Modular Kazakh Text Normalizer", 5)

    _add_textbox(
        s5, 0.55, 1.06, 12.2, 0.48,
        "Strict pipeline order prevents rule collisions (e.g., dot dates vs. decimals, tenge/tiyn vs. scaled billions).",
        font_size=14.5, bold=True, color=MUTED,
    )

    norm_stages = [
        (
            "1. Dates",
            NAVY,
            "15.03.2025 ->\n...бесінші жылғы\nон бесінші наурыз",
            [
                "Ordinal years & days",
                "Vowel harmony (-ыншы/-інші)",
                "Year ranges & 'ж.' abbr.",
            ],
        ),
        (
            "2. Prices & Currency",
            TEAL,
            "465,50 теңге ->\nтөрт жүз алпыс бес\nтеңге елу тиын",
            [
                "Tenge + tiyn pairs",
                "Scaled млрд/млн decimals",
                "Case suffixes (тг-ге)",
            ],
        ),
        (
            "3. Decimals & %",
            NAVY,
            "4,8%-ға ->\nтөрт бүтін оннан\nсегіз пайызға",
            [
                "бүтін + оннан / жүзден",
                "Zero-padded hundredths",
                "Suffixes on пайыз",
            ],
        ),
        (
            "4. Integers & Suffixes",
            TEAL,
            "320-дан / 1-тоқсан ->\nүш жүз жиырмадан /\nбірінші тоқсан",
            [
                "Case suffix vs. ordinal",
                "Large grouped integers",
                "Scale words (млн/млрд)",
            ],
        ),
    ]

    sw = 2.76
    sgap = 0.42
    for idx, (stitle, scol, pill_txt, sbullets) in enumerate(norm_stages):
        sx = 0.52 + idx * (sw + sgap)
        _add_rect(s5, sx, 1.65, sw, 5.35, WHITE, border_color=scol, border_pt=1.8)
        _add_rect(s5, sx, 1.65, sw, 0.58, scol, rounded=False)
        _add_textbox(
            s5, sx + 0.08, 1.68, sw - 0.16, 0.52, stitle,
            font_size=15, bold=True, color=WHITE, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE,
        )

        # Example pill
        pill_bg = TEAL_BG if scol == TEAL else SOFT_BLUE
        _add_rect(s5, sx + 0.16, 2.42, sw - 0.32, 1.45, pill_bg, border_color=BORDER_GRAY, border_pt=1.0)
        _add_textbox(
            s5, sx + 0.22, 2.48, sw - 0.44, 1.33, pill_txt,
            font_size=13.5, bold=True, color=SLATE, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE,
        )

        _add_bullets(s5, sx + 0.14, 4.10, sw - 0.28, 2.70, sbullets, font_size=15, color=SLATE, space_after=10)

        if idx < 3:
            _add_textbox(
                s5, sx + sw + 0.00, 3.95, 0.42, 0.55, "->",
                font_size=16, bold=True, color=NAVY, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE,
            )

    # ------------------------------------------------------------------
    # Slide 6 — Acoustic Evidence (Waveform & Spectrogram)
    # ------------------------------------------------------------------
    s6 = prs.slides.add_slide(blank_layout)
    _add_header(s6, "Acoustic Evidence: Waveform & Log-Mel Spectrogram", 6)

    _add_rect(s6, 0.48, 1.15, 8.65, 5.95, WHITE, border_color=BORDER_GRAY, border_pt=1.2)
    _add_image_fit(s6, FIGURES_DIR / "waveform_spectrogram_comparison.png", 0.58, 1.25, 8.45, 5.75)

    # 3 stacked metric cards on right
    _add_kpi_card(
        s6, 9.40, 1.15, 3.45, 1.78,
        f"{oa['baseline_dur']:.2f} s -> {oa['normalized_dur']:.2f} s",
        "Mean Clip Duration (120 pairs)",
        accent_color=NAVY,
        value_size=22,
    )
    _add_kpi_card(
        s6, 9.40, 3.20, 3.45, 1.78,
        f"{oa['duration_ratio']:.2f}x",
        "Mean Normalized / Baseline Ratio",
        accent_color=TEAL,
        fill_color=TEAL_BG,
    )
    _add_rect(s6, 9.40, 5.25, 3.45, 1.85, WHITE, border_color=BORDER_GRAY, border_pt=1.2)
    _add_rect(s6, 9.40, 5.25, 3.45, 0.12, CORAL, rounded=False)
    _add_textbox(
        s6, 9.56, 5.46, 3.15, 0.42, "Restored Speech Formants",
        font_size=16, bold=True, color=NAVY,
    )
    _add_bullets(
        s6, 9.56, 5.92, 3.15, 1.10,
        [
            f"S097: {s097_meta['baseline_duration_s']:.2f} s -> {s097_meta['normalized_duration_s']:.2f} s",
            "Harmonic bands span full date & price",
        ],
        font_size=14, color=SLATE, space_after=6,
    )

    # ------------------------------------------------------------------
    # Slide 7 — Duration & Runtime Across Categories
    # ------------------------------------------------------------------
    s7 = prs.slides.add_slide(blank_layout)
    _add_header(s7, "Duration & Synthesis Runtime Across Categories", 7)

    _add_rect(s7, 0.48, 1.18, 8.20, 5.88, WHITE, border_color=BORDER_GRAY, border_pt=1.2)
    _add_image_fit(s7, FIGURES_DIR / "duration_comparison_by_category.png", 0.62, 1.32, 7.92, 5.60)

    _add_kpi_card(
        s7, 8.98, 1.18, 3.85, 1.78,
        f"{oa['mixed_ratio']:.2f}x Longer",
        f"Mixed: {cat_ac.loc['mixed', 'baseline_dur']:.2f} s -> {cat_ac.loc['mixed', 'normalized_dur']:.2f} s",
        accent_color=TEAL,
        fill_color=TEAL_BG,
    )
    _add_kpi_card(
        s7, 8.98, 3.22, 3.85, 1.78,
        f"{oa['baseline_rt']:.2f} s -> {oa['normalized_rt']:.2f} s",
        "Mean CPU Synthesis Time / Clip",
        accent_color=NAVY,
        value_size=22,
    )
    _add_kpi_card(
        s7, 8.98, 5.26, 3.85, 1.80,
        "0 OOV Chars",
        "100% In-Vocab Across 120 Prompts",
        accent_color=TEAL,
    )

    # ------------------------------------------------------------------
    # Slide 8 — Intelligibility Results (Core Finding)
    # ------------------------------------------------------------------
    s8 = prs.slides.add_slide(blank_layout)
    _add_header(s8, "Core Finding: Exact Value Intelligibility Results", 8)

    # Prominent top KPI banner
    _add_rect(s8, 0.50, 1.12, 4.10, 1.32, CORAL_BG, border_color=CORAL, border_pt=2.0)
    _add_textbox(
        s8, 0.60, 1.18, 3.90, 0.72,
        f"{metrics['base_acc']:.1f}%  Baseline",
        font_size=28, bold=True, color=CORAL, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE,
    )
    _add_textbox(
        s8, 0.60, 1.90, 3.90, 0.42,
        f"{metrics['base_correct']} / {metrics['base_total']} exact matches",
        font_size=14, bold=True, color=MUTED, align=PP_ALIGN.CENTER,
    )

    _add_rect(s8, 4.82, 1.36, 3.68, 0.84, NAVY, border_color=TEAL, border_pt=1.5)
    _add_textbox(
        s8, 4.88, 1.40, 3.56, 0.76,
        f"+{metrics['acc_gain']:.1f} pp Gain  (600 Trials)",
        font_size=20, bold=True, color=WHITE, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE,
    )

    _add_rect(s8, 8.72, 1.12, 4.10, 1.32, TEAL_BG, border_color=TEAL, border_pt=2.0)
    _add_textbox(
        s8, 8.82, 1.18, 3.90, 0.72,
        f"{metrics['norm_acc']:.1f}%  Normalized",
        font_size=28, bold=True, color=TEAL, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE,
    )
    _add_textbox(
        s8, 8.82, 1.90, 3.90, 0.42,
        f"{metrics['norm_correct']} / {metrics['norm_total']} exact matches",
        font_size=14, bold=True, color=MUTED, align=PP_ALIGN.CENTER,
    )

    # Chart below
    _add_rect(s8, 0.50, 2.66, 12.32, 4.48, WHITE, border_color=BORDER_GRAY, border_pt=1.2)
    _add_image_fit(s8, FIGURES_DIR / "accuracy_by_category.png", 0.70, 2.74, 11.92, 4.32)

    # ------------------------------------------------------------------
    # Slide 9 — Error Analysis & Real Examples
    # ------------------------------------------------------------------
    s9 = prs.slides.add_slide(blank_layout)
    _add_header(s9, "Error Analysis & Real Listening Examples", 9)

    _add_rect(s9, 0.48, 1.18, 7.65, 5.88, WHITE, border_color=BORDER_GRAY, border_pt=1.2)
    _add_image_fit(s9, FIGURES_DIR / "error_type_distribution.png", 0.60, 1.32, 7.40, 5.60)

    nr_b, nr_n = int(err_df.loc["number_reading", "baseline"]), int(err_df.loc["number_reading", "normalized"])
    pr_b, pr_n = int(err_df.loc["pronunciation", "baseline"]), int(err_df.loc["pronunciation", "normalized"])
    ge_b, ge_n = int(err_df.loc["grammatical_ending", "baseline"]), int(err_df.loc["grammatical_ending", "normalized"])

    err_cards = [
        (
            f"Number Reading:  {nr_b} -> {nr_n}",
            TEAL,
            [
                "Digit omission eliminated after normalization",
                "Rare hundredths slip: S066 (1,08 -> 1,8)",
            ],
        ),
        (
            f"Pronunciation:  {pr_b} -> {pr_n}",
            NAVY,
            [
                "Unexpanded 'млрд/тг' clusters removed",
                "Long counts rushed: S073 (20 182 003)",
            ],
        ),
        (
            f"Grammatical Ending:  {ge_b} -> {ge_n}",
            CORAL,
            [
                "Orphaned suffixes (-ға/-дан) resolved",
                "Softened ending: S052 (4,6%-ын -> пайызын)",
            ],
        ),
    ]
    ey = 1.18
    for etitle, ecol, ebullets in err_cards:
        _add_rect(s9, 8.40, ey, 4.45, 1.80, WHITE, border_color=BORDER_GRAY, border_pt=1.2)
        _add_rect(s9, 8.40, ey, 0.14, 1.80, ecol, rounded=False)
        _add_textbox(
            s9, 8.66, ey + 0.12, 4.05, 0.42, etitle,
            font_size=16.5, bold=True, color=ecol,
        )
        _add_bullets(s9, 8.66, ey + 0.56, 4.05, 1.16, ebullets, font_size=13.5, color=SLATE, space_after=4)
        ey += 2.04

    # ------------------------------------------------------------------
    # Slide 10 — Conclusions & Limitations
    # ------------------------------------------------------------------
    s10 = prs.slides.add_slide(blank_layout)
    _add_header(s10, "Conclusions, Limitations & Future Work", 10)

    final_cards = [
        (
            "Answer to Research Question",
            TEAL,
            TEAL_BG,
            [
                f"Yes: accuracy rose {metrics['base_acc']:.1f}% -> {metrics['norm_acc']:.1f}%",
                "Every category reached 85%–95% intelligibility",
                "Normalizer is deterministic with 0% digit hallucination",
                "Essential front-end for Kazakh VITS synthesis",
            ],
        ),
        (
            "Key Limitations",
            CORAL,
            CORAL_BG,
            [
                "Rules target statistical prose, not phone numbers or ratios",
                "Evaluated one single-speaker checkpoint (MMS-TTS)",
                "7–8 digit integers remain fast in VITS acoustics",
                "5-listener team pool without subjective MOS ratings",
            ],
        ),
        (
            "Future Work",
            NAVY,
            SOFT_BLUE,
            [
                "Insert short comma pauses inside 7+ digit counts",
                "Benchmark multi-speaker KazakhTTS2 VITS models",
                "Expand rules for times, ranges, and extra units",
                "Run external crowdsourced intelligibility & MOS tests",
            ],
        ),
    ]

    fw = 3.88
    fgap = 0.34
    for idx, (ftitle, fcol, fbg, fbullets) in enumerate(final_cards):
        fx = 0.50 + idx * (fw + fgap)
        _add_rect(s10, fx, 1.25, fw, 5.65, WHITE, border_color=fcol, border_pt=1.8)
        _add_rect(s10, fx, 1.25, fw, 0.72, fcol, rounded=False)
        _add_textbox(
            s10, fx + 0.14, 1.31, fw - 0.28, 0.60, ftitle,
            font_size=17.5, bold=True, color=WHITE, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE,
        )
        _add_rect(s10, fx + 0.18, 2.18, fw - 0.36, 4.50, fbg, border_color=BORDER_GRAY, border_pt=0.8)
        _add_bullets(s10, fx + 0.28, 2.38, fw - 0.56, 4.15, fbullets, font_size=16.5, color=SLATE, space_after=14)

    prs.save(PPTX_PATH)
    return PPTX_PATH


# ---------------------------------------------------------------------------
# Main Entrypoint
# ---------------------------------------------------------------------------

def main():
    metrics = load_project_metrics()
    flowchart_path = generate_pipeline_flowchart(metrics)
    refresh_evaluation_charts(metrics)
    report_path = build_word_report(metrics)
    pptx_path = build_presentation(metrics)

    print(f"Generated flowchart:    {flowchart_path}")
    print(f"Generated Word report:  {report_path}")
    print(f"Generated presentation: {pptx_path}")
    print(
        f"Live summary -> Baseline: {metrics['base_acc']:.1f}% "
        f"({metrics['base_correct']}/{metrics['base_total']}), "
        f"Normalized: {metrics['norm_acc']:.1f}% "
        f"({metrics['norm_correct']}/{metrics['norm_total']}), "
        f"Duration ratio: {metrics['overall_acoustic']['duration_ratio']:.2f}x"
    )


if __name__ == "__main__":
    main()
