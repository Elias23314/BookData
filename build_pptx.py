"""
build_pptx.py
Generates presentation.pptx from the BookData project.
Run from the BookData directory:  python build_pptx.py
"""

from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt
import os

# ── Colours ──────────────────────────────────────────────────────────────────
BG      = RGBColor(0x16, 0x21, 0x3e)   # dark navy
BLUE    = RGBColor(0x4C, 0x72, 0xB0)
ORANGE  = RGBColor(0xDD, 0x84, 0x52)
GREEN   = RGBColor(0x55, 0xA8, 0x68)
RED     = RGBColor(0xC0, 0x39, 0x2B)
YELLOW  = RGBColor(0xF0, 0xA5, 0x00)
WHITE   = RGBColor(0xFF, 0xFF, 0xFF)
LGREY   = RGBColor(0xCC, 0xCC, 0xDD)
DGREY   = RGBColor(0x88, 0x88, 0x99)
CARD    = RGBColor(0x1E, 0x2A, 0x4A)

# ── Slide size (widescreen 16:9) ──────────────────────────────────────────────
W = Inches(13.33)
H = Inches(7.5)

FIGS = "outputs/figures"

# ─────────────────────────────────────────────────────────────────────────────
# Helper utilities
# ─────────────────────────────────────────────────────────────────────────────

def new_prs():
    prs = Presentation()
    prs.slide_width  = W
    prs.slide_height = H
    return prs


def blank_slide(prs):
    """Add a completely blank slide."""
    layout = prs.slide_layouts[6]   # blank
    slide  = prs.slides.add_slide(layout)
    fill_bg(slide)
    return slide


def fill_bg(slide, color=BG):
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = color


def add_rect(slide, x, y, w, h, fill_color, border_color=None, border_pt=0):
    shape = slide.shapes.add_shape(
        1,  # MSO_SHAPE_TYPE.RECTANGLE
        x, y, w, h
    )
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill_color
    if border_color:
        shape.line.color.rgb = border_color
        shape.line.width = Pt(border_pt)
    else:
        shape.line.fill.background()
    return shape


def add_text(slide, text, x, y, w, h,
             size=18, bold=False, color=WHITE, align=PP_ALIGN.LEFT,
             wrap=True):
    txBox = slide.shapes.add_textbox(x, y, w, h)
    tf    = txBox.text_frame
    tf.word_wrap = wrap
    p  = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    run.font.size  = Pt(size)
    run.font.bold  = bold
    run.font.color.rgb = color
    return txBox


def add_heading(slide, text, color=BLUE, size=28, y=Inches(0.25)):
    """Full-width slide heading with coloured underline accent."""
    add_text(slide, text,
             x=Inches(0.5), y=y,
             w=Inches(12.3), h=Inches(0.6),
             size=size, bold=True, color=WHITE)
    # underline bar
    add_rect(slide,
             x=Inches(0.5), y=y + Inches(0.62),
             w=Inches(12.3), h=Pt(3),
             fill_color=color)


def add_image(slide, path, x, y, w, h):
    if os.path.exists(path):
        slide.shapes.add_picture(path, x, y, w, h)
    else:
        # placeholder box if image missing
        add_rect(slide, x, y, w, h, CARD, BLUE, 1)
        add_text(slide, f"[image: {os.path.basename(path)}]",
                 x, y, w, h, size=11, color=DGREY, align=PP_ALIGN.CENTER)


def card_box(slide, x, y, w, h, accent=BLUE, fill=CARD):
    """Rounded-ish card with left accent bar."""
    add_rect(slide, x, y, w, h, fill)
    add_rect(slide, x, y, Pt(5), h, accent)


def bullet_block(slide, items, x, y, w, h, title=None, accent=BLUE,
                 title_size=13, body_size=11.5):
    card_box(slide, x, y, w, h, accent)
    cur_y = y + Inches(0.1)
    if title:
        add_text(slide, title, x + Pt(10), cur_y, w - Pt(14), Inches(0.3),
                 size=title_size, bold=True, color=LGREY)
        cur_y += Inches(0.3)
    for item in items:
        add_text(slide, f"  • {item}", x + Pt(10), cur_y, w - Pt(14), Inches(0.28),
                 size=body_size, color=LGREY)
        cur_y += Inches(0.25)


def table_on_slide(slide, headers, rows,
                   x, y, w, h,
                   header_fill=BLUE, row_fill=CARD, alt_fill=None,
                   header_text_color=WHITE, body_text_color=LGREY,
                   col_widths=None, font_size=10):
    n_cols = len(headers)
    n_rows = len(rows)
    tbl = slide.shapes.add_table(n_rows + 1, n_cols, x, y, w, h).table

    if col_widths:
        total = sum(col_widths)
        for i, cw in enumerate(col_widths):
            tbl.columns[i].width = int(w * cw / total)

    def set_cell(cell, text, bold=False, fill=None, color=WHITE, align=PP_ALIGN.LEFT):
        cell.text = text
        p = cell.text_frame.paragraphs[0]
        p.alignment = align
        run = p.runs[0] if p.runs else p.add_run()
        run.font.size  = Pt(font_size)
        run.font.bold  = bold
        run.font.color.rgb = color
        if fill:
            cell.fill.solid()
            cell.fill.fore_color.rgb = fill
        cell.margin_left   = Pt(4)
        cell.margin_right  = Pt(4)
        cell.margin_top    = Pt(2)
        cell.margin_bottom = Pt(2)

    for ci, h_text in enumerate(headers):
        set_cell(tbl.cell(0, ci), h_text, bold=True,
                 fill=header_fill, color=header_text_color)

    for ri, row in enumerate(rows):
        f = alt_fill if (alt_fill and ri % 2 == 1) else row_fill
        for ci, val in enumerate(row):
            set_cell(tbl.cell(ri + 1, ci), str(val), fill=f, color=body_text_color)

    return tbl


# ─────────────────────────────────────────────────────────────────────────────
# SLIDE BUILDERS
# ─────────────────────────────────────────────────────────────────────────────

def slide_title(prs):
    slide = blank_slide(prs)
    # Gradient feel via two overlapping rects
    add_rect(slide, 0, 0, W, H, RGBColor(0x0f, 0x34, 0x60))
    add_rect(slide, 0, Inches(4.5), W, Inches(3), BG)

    add_text(slide, "MACHINE LEARNING PROJECT",
             Inches(0.7), Inches(1.0), Inches(11), Inches(0.4),
             size=11, color=ORANGE)

    add_text(slide, "Book Recommendation System",
             Inches(0.7), Inches(1.5), Inches(11), Inches(1.4),
             size=40, bold=True, color=WHITE)

    # accent bar
    add_rect(slide, Inches(0.7), Inches(3.0), Inches(1.0), Pt(4), ORANGE)

    add_text(slide, "Collaborative Filtering  ·  Content-Based  ·  Hybrid Model",
             Inches(0.7), Inches(3.2), Inches(11), Inches(0.4),
             size=16, color=LGREY)

    add_text(slide, "Book-Crossings Dataset   |   1.15M Ratings   |   271K Books",
             Inches(0.7), Inches(3.7), Inches(11), Inches(0.35),
             size=13, color=DGREY)


def slide_outline(prs):
    slide = blank_slide(prs)
    add_heading(slide, "Project Overview")

    items = [
        (BLUE,   "Week 1",
         "Data Exploration & Preprocessing",
         "EDA, cleaning, train / val / test split"),
        (ORANGE, "Week 2",
         "Baseline Models & Collaborative Filtering",
         "ALS matrix factorisation, TF-IDF content-based component"),
        (GREEN,  "Week 3",
         "Hybrid Model, Tuning & Final Evaluation",
         "α tuning, test-set evaluation, significance tests, cold-start fallback"),
    ]

    y = Inches(1.1)
    for color, week, title, desc in items:
        add_rect(slide, Inches(0.5), y, Inches(12.3), Inches(0.9), CARD)
        add_rect(slide, Inches(0.5), y, Pt(5), Inches(0.9), color)
        # week badge
        add_rect(slide, Inches(0.65), y + Inches(0.22), Inches(0.9), Inches(0.42), color)
        add_text(slide, week,
                 Inches(0.65), y + Inches(0.22), Inches(0.9), Inches(0.42),
                 size=11, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
        add_text(slide, title,
                 Inches(1.65), y + Inches(0.08), Inches(10.8), Inches(0.35),
                 size=13, bold=True, color=WHITE)
        add_text(slide, desc,
                 Inches(1.65), y + Inches(0.44), Inches(10.8), Inches(0.35),
                 size=11, color=LGREY)
        y += Inches(1.05)

    # Metrics row
    y += Inches(0.1)
    add_rect(slide, Inches(0.5), y, Inches(12.3), Inches(0.85), CARD)
    add_rect(slide, Inches(0.5), y, Pt(5), Inches(0.85), BLUE)
    add_text(slide, "Evaluation Metrics:",
             Inches(0.7), y + Inches(0.06), Inches(2), Inches(0.35),
             size=12, bold=True, color=LGREY)
    metrics = ["Precision@10", "NDCG@10", "Catalog Coverage", "RMSE (CF only)"]
    mx = Inches(2.8)
    for m in metrics:
        add_rect(slide, mx, y + Inches(0.18), Inches(2.1), Inches(0.45),
                 RGBColor(0x25, 0x3a, 0x5e))
        add_text(slide, m, mx + Inches(0.1), y + Inches(0.18),
                 Inches(1.9), Inches(0.45), size=11, color=WHITE, align=PP_ALIGN.CENTER)
        mx += Inches(2.3)


def slide_dataset(prs):
    slide = blank_slide(prs)
    add_heading(slide, "Week 1 — Dataset Overview")

    # Stat pills row
    stats = [
        ("1.15 M", "Total Ratings",         BLUE),
        ("271 K",  "Books",                 BLUE),
        ("278 K",  "Users",                 BLUE),
        ("433 K",  "Explicit Ratings (1–10)", ORANGE),
        ("146 K",  "After Filtering",       GREEN),
        ("99.92%", "Matrix Sparsity",       RED),
    ]
    sx = Inches(0.5)
    for val, lbl, col in stats:
        add_rect(slide, sx, Inches(1.05), Inches(1.95), Inches(0.85), CARD)
        add_rect(slide, sx, Inches(1.05), Inches(1.95), Pt(3), col)
        add_text(slide, val, sx, Inches(1.12), Inches(1.95), Inches(0.45),
                 size=18, bold=True, color=col, align=PP_ALIGN.CENTER)
        add_text(slide, lbl, sx, Inches(1.57), Inches(1.95), Inches(0.3),
                 size=9, color=DGREY, align=PP_ALIGN.CENTER)
        sx += Inches(2.06)

    # Left column - filtering + split
    bx = Inches(0.5)
    card_box(slide, bx, Inches(2.1), Inches(5.5), Inches(1.55), ORANGE)
    add_text(slide, "Filtering Criteria", bx + Pt(10), Inches(2.15), Inches(5.2), Inches(0.3),
             size=12, bold=True, color=LGREY)
    for i, txt in enumerate([
        "Keep only explicit ratings (1–10); drop implicit zeros",
        "Minimum 5 ratings per user AND per book",
        "Drop records missing title or author metadata",
        "Drop records with invalid publication year (<1900 or >2025)",
    ]):
        add_text(slide, f"  • {txt}", bx + Pt(10),
                 Inches(2.47) + i * Inches(0.26), Inches(5.2), Inches(0.26),
                 size=10, color=LGREY)

    card_box(slide, bx, Inches(3.75), Inches(5.5), Inches(1.35), GREEN)
    add_text(slide, "Train / Val / Test Split", bx + Pt(10), Inches(3.8), Inches(5.2), Inches(0.3),
             size=12, bold=True, color=LGREY)
    for i, txt in enumerate([
        "70%  Train  —  102,207 ratings",
        "15%  Validation  —  21,902 ratings",
        "15%  Test  —  21,902 ratings   (zero pair overlap across splits ✓)",
    ]):
        add_text(slide, f"  • {txt}", bx + Pt(10),
                 Inches(4.14) + i * Inches(0.3), Inches(5.2), Inches(0.28),
                 size=10, color=LGREY)

    card_box(slide, bx, Inches(5.2), Inches(5.5), Inches(2.0), BLUE)
    add_text(slide, "Filtering Summary", bx + Pt(10), Inches(5.25), Inches(5.2), Inches(0.3),
             size=12, bold=True, color=LGREY)
    add_text(slide, "1,149,780  →  433,671  →  152,280  →  146,011 ratings",
             bx + Pt(10), Inches(5.6), Inches(5.2), Inches(0.3),
             size=11, color=LGREY)
    add_text(slide, "      All ratings   Explicit only   After activity filter   After metadata clean",
             bx + Pt(10), Inches(5.92), Inches(5.2), Inches(0.25),
             size=9, color=DGREY)

    # Right column - top books table
    tx = Inches(6.2)
    card_box(slide, tx, Inches(2.1), Inches(6.6), Inches(5.1), BLUE)
    add_text(slide, "Top 10 Most-Rated Books (training set)",
             tx + Pt(10), Inches(2.15), Inches(6.3), Inches(0.3),
             size=12, bold=True, color=LGREY)
    table_on_slide(
        slide,
        headers=["Title", "Ratings", "Avg Rating"],
        rows=[
            ["The Lovely Bones",                    "438", "8.24"],
            ["The Da Vinci Code",                   "339", "8.53"],
            ["The Secret Life of Bees",             "281", "8.52"],
            ["Bridget Jones's Diary",               "280", "7.65"],
            ["Harry Potter & Chamber of Secrets",   "271", "8.88"],
            ["Wild Animus",                         "270", "4.05"],
            ["The Nanny Diaries",                   "262", "7.39"],
            ["The Red Tent",                        "246", "8.33"],
            ["Life of Pi",                          "242", "8.12"],
            ["Harry Potter & Prisoner of Azkaban",  "232", "9.06"],
        ],
        x=tx + Pt(8), y=Inches(2.5), w=Inches(6.3), h=Inches(4.65),
        col_widths=[6, 2, 2], font_size=9.5,
    )


def slide_eda(prs):
    slide = blank_slide(prs)
    add_heading(slide, "Week 1 — Exploratory Data Analysis")

    iw = Inches(4.0)
    ih = Inches(3.5)
    iy = Inches(1.1)

    add_image(slide, f"{FIGS}/rating_distribution.png", Inches(0.3), iy, iw, ih)
    add_image(slide, f"{FIGS}/ratings_per_user.png",    Inches(4.65), iy, iw, ih)
    add_image(slide, f"{FIGS}/ratings_per_book.png",    Inches(9.0),  iy, iw, ih)

    captions = [
        "Distribution of explicit ratings (1–10)",
        "Ratings per user — heavy-tailed, median ≈ 7",
        "Ratings per book — most books rated very few times",
    ]
    for i, cap in enumerate(captions):
        cx = [Inches(0.3), Inches(4.65), Inches(9.0)][i]
        add_text(slide, cap, cx, Inches(4.65), iw, Inches(0.3),
                 size=9, color=DGREY, align=PP_ALIGN.CENTER)

    card_box(slide, Inches(0.3), Inches(5.05), Inches(12.73), Inches(1.05), BLUE)
    add_text(slide, "Key Observations",
             Inches(0.45), Inches(5.1), Inches(12.4), Inches(0.3),
             size=12, bold=True, color=LGREY)
    add_text(slide,
             "Ratings cluster at the high end (8–10) once implicit zeros are removed. "
             "Both user and book distributions are strongly right-skewed — a small number of power users "
             "and popular books dominate the data. The 99.92% sparsity makes collaborative filtering challenging.",
             Inches(0.45), Inches(5.42), Inches(12.4), Inches(0.55),
             size=10.5, color=LGREY)


def slide_week2_arch(prs):
    slide = blank_slide(prs)
    add_heading(slide, "Week 2 — Model Architecture")

    # Pipeline boxes
    steps = [
        (DGREY,  "BASELINE 1", "Random",         "Randomly samples from catalogue"),
        (DGREY,  "BASELINE 2", "Popularity",     "Ranks by global rating count"),
        (BLUE,   "CF",         "ALS / SVD",      "Matrix factorisation, 50 latent factors"),
        (ORANGE, "STRETCH",    "TF-IDF CB",      "Author + title cosine similarity profile"),
    ]
    bw = Inches(2.85)
    bh = Inches(1.0)
    bx = Inches(0.4)
    by = Inches(1.1)
    for color, tag, name, desc in steps:
        add_rect(slide, bx, by, bw, bh, CARD)
        add_rect(slide, bx, by, bw, Pt(3), color)
        add_text(slide, tag, bx, by + Pt(5), bw, Inches(0.22),
                 size=8, bold=True, color=color, align=PP_ALIGN.CENTER)
        add_text(slide, name, bx, by + Inches(0.28), bw, Inches(0.3),
                 size=13, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
        add_text(slide, desc, bx + Inches(0.1), by + Inches(0.62), bw - Inches(0.2), Inches(0.3),
                 size=9.5, color=LGREY, align=PP_ALIGN.CENTER)
        bx += bw + Inches(0.35)

    # Two info cards
    lx = Inches(0.4)
    card_box(slide, lx, Inches(2.3), Inches(5.9), Inches(2.3), BLUE)
    add_text(slide, "ALS Collaborative Filter",
             lx + Pt(10), Inches(2.35), Inches(5.6), Inches(0.3),
             size=12, bold=True, color=LGREY)
    for i, txt in enumerate([
        "Surprise SVD — ALS-style matrix factorisation",
        "50 latent factors, 20 epochs",
        "Learning rate 0.005, regularisation 0.02",
        "Training time: ~1.7 s on 102K ratings",
    ]):
        add_text(slide, f"  • {txt}", lx + Pt(10),
                 Inches(2.7) + i * Inches(0.4), Inches(5.6), Inches(0.38),
                 size=11, color=LGREY)

    rx = Inches(6.7)
    card_box(slide, rx, Inches(2.3), Inches(6.2), Inches(2.3), ORANGE)
    add_text(slide, "Content-Based (Stretch Goal)",
             rx + Pt(10), Inches(2.35), Inches(5.9), Inches(0.3),
             size=12, bold=True, color=LGREY)
    for i, txt in enumerate([
        "TF-IDF vectoriser on author + title text",
        "20,000 features, unigram + bigram (ngram_range=(1,2))",
        "User profile = rating-weighted average of rated-book vectors",
        "Candidate ranking by cosine similarity to user profile",
        "13,476 books × 20,000 features matrix — built in ~0.7 s",
    ]):
        add_text(slide, f"  • {txt}", rx + Pt(10),
                 Inches(2.7) + i * Inches(0.32), Inches(5.9), Inches(0.3),
                 size=10.5, color=LGREY)

    card_box(slide, lx, Inches(4.75), Inches(5.9), Inches(1.8), GREEN)
    add_text(slide, "RMSE — Validation Set",
             lx + Pt(10), Inches(4.8), Inches(5.6), Inches(0.3),
             size=12, bold=True, color=LGREY)
    table_on_slide(
        slide,
        headers=["Model", "RMSE"],
        rows=[
            ["Naive mean baseline",    "1.7783"],
            ["Standalone CF (ALS)",    "1.5973  (↓ 0.181 improvement)"],
        ],
        x=lx + Pt(8), y=Inches(5.15), w=Inches(5.7), h=Inches(1.25),
        col_widths=[3, 4], font_size=10.5,
    )


def slide_week2_results(prs):
    slide = blank_slide(prs)
    add_heading(slide, "Week 2 — Validation Set Results")

    add_image(slide, f"{FIGS}/week2_val_metrics.png",
              Inches(0.3), Inches(1.1), Inches(8.0), Inches(4.2))

    add_text(slide, "Precision@10, NDCG@10, Catalog Coverage — 300 sampled users",
             Inches(0.3), Inches(5.35), Inches(8.0), Inches(0.3),
             size=9, color=DGREY, align=PP_ALIGN.CENTER)

    rx = Inches(8.6)
    table_on_slide(
        slide,
        headers=["Model", "P@10", "NDCG@10", "Coverage"],
        rows=[
            ["Random",        "0.0000", "0.0000", "19.82%"],
            ["Popularity",    "0.0053", "0.0145",  "0.11%"],
            ["Standalone CF", "0.0007", "0.0004",  "0.78%"],
            ["Content-Based", "0.0113", "0.0360", "16.00%"],
        ],
        x=rx, y=Inches(1.1), w=Inches(4.4), h=Inches(2.0),
        col_widths=[3, 2, 2, 2], font_size=10,
    )

    card_box(slide, rx, Inches(3.25), Inches(4.4), Inches(3.15), ORANGE)
    add_text(slide, "Key Takeaways",
             rx + Pt(10), Inches(3.3), Inches(4.1), Inches(0.3),
             size=12, bold=True, color=LGREY)
    for i, txt in enumerate([
        "Content-Based tops Precision & NDCG at this stage",
        "Popularity beats CF on ranking despite being non-personalised",
        "Random achieves highest catalog coverage (uniform sampling)",
        "CF alone under-performs — high sparsity hurts cold users",
    ]):
        add_text(slide, f"  • {txt}", rx + Pt(10),
                 Inches(3.65) + i * Inches(0.57), Inches(4.1), Inches(0.55),
                 size=10.5, color=LGREY)


def slide_week3_pipeline(prs):
    slide = blank_slide(prs)
    add_heading(slide, "Week 3 — Hybrid Model Pipeline")

    steps = [
        (BLUE,   "STAGE 1", "CF Candidate Retrieval",
         "ALS → top-100 candidates\nby predicted rating"),
        (ORANGE, "STAGE 2", "CB Re-scoring",
         "TF-IDF cosine similarity\nto user's taste profile"),
        (GREEN,  "STAGE 3", "Hybrid Score",
         "α·norm(CF) + (1-α)·norm(CB)"),
        (YELLOW, "FALLBACK", "Cold-Start CB",
         "<5 training ratings\n→ pure content-based"),
    ]
    bw = Inches(2.8)
    bh = Inches(1.3)
    bx = Inches(0.35)
    by = Inches(1.15)
    for color, tag, name, desc in steps:
        add_rect(slide, bx, by, bw, bh, CARD)
        add_rect(slide, bx, by, bw, Pt(4), color)
        add_text(slide, tag, bx, by + Pt(6), bw, Inches(0.25),
                 size=8, bold=True, color=color, align=PP_ALIGN.CENTER)
        add_text(slide, name, bx, by + Inches(0.32), bw, Inches(0.38),
                 size=13, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
        add_text(slide, desc, bx + Inches(0.1), by + Inches(0.76), bw - Inches(0.2), Inches(0.5),
                 size=10, color=LGREY, align=PP_ALIGN.CENTER)
        bx += bw + Inches(0.37)

    # Left card
    lx = Inches(0.35)
    card_box(slide, lx, Inches(2.65), Inches(6.0), Inches(4.3), BLUE)
    add_text(slide, "Design Decisions",
             lx + Pt(10), Inches(2.7), Inches(5.7), Inches(0.3),
             size=12, bold=True, color=LGREY)
    for i, txt in enumerate([
        "Two-stage pipeline: CF for retrieval, CB for re-ranking — balances personalisation and diversity",
        "Min-max normalisation of both scores before blending — prevents scale dominance",
        "α parameter is tuned on the validation set (not held-out test data)",
        "Cold-start threshold = 5 training ratings; users below receive pure CB recommendations",
    ]):
        add_text(slide, f"  • {txt}", lx + Pt(10),
                 Inches(3.08) + i * Inches(0.72), Inches(5.7), Inches(0.7),
                 size=10.5, color=LGREY)

    # Right card
    rx = Inches(6.65)
    card_box(slide, rx, Inches(2.65), Inches(6.3), Inches(4.3), GREEN)
    add_text(slide, "Hybrid Parameters",
             rx + Pt(10), Inches(2.7), Inches(6.0), Inches(0.3),
             size=12, bold=True, color=LGREY)
    table_on_slide(
        slide,
        headers=["Parameter", "Value"],
        rows=[
            ["Best α (CF weight)",         "0.4"],
            ["Candidate pool size",         "100"],
            ["Cold-start threshold",        "5 ratings"],
            ["k (recommendation list)",     "10"],
            ["TF-IDF features",            "20,000"],
        ],
        x=rx + Pt(8), y=Inches(3.1), w=Inches(6.1), h=Inches(3.7),
        col_widths=[3, 2], font_size=11,
    )


def slide_alpha_tuning(prs):
    slide = blank_slide(prs)
    add_heading(slide, "Week 3 — Alpha Tuning on Validation Set")

    add_image(slide, f"{FIGS}/week3_alpha_tuning.png",
              Inches(0.3), Inches(1.1), Inches(8.0), Inches(4.3))
    add_text(slide, "Grid search over α ∈ {0.0, 0.1, …, 1.0} — 200 validation users",
             Inches(0.3), Inches(5.45), Inches(8.0), Inches(0.3),
             size=9, color=DGREY, align=PP_ALIGN.CENTER)

    rx = Inches(8.6)
    table_on_slide(
        slide,
        headers=["α", "NDCG@10", "P@10", "Coverage"],
        rows=[
            ["0.0 (pure CB)", "0.0130", "0.0050", "6.04%"],
            ["0.3",           "0.0127", "0.0050", "5.86%"],
            ["0.4  ★ best",   "0.0139", "0.0050", "5.78%"],
            ["0.5",           "0.0137", "0.0050", "5.70%"],
            ["1.0 (pure CF)", "0.0121", "0.0040", "5.42%"],
        ],
        x=rx, y=Inches(1.1), w=Inches(4.4), h=Inches(2.2),
        col_widths=[3, 2, 2, 2], font_size=10,
    )

    card_box(slide, rx, Inches(3.5), Inches(4.4), Inches(2.85), ORANGE)
    add_text(slide, "Interpretation",
             rx + Pt(10), Inches(3.55), Inches(4.1), Inches(0.3),
             size=12, bold=True, color=LGREY)
    for i, txt in enumerate([
        "Best NDCG@10 at α = 0.4 — slight CF bias in a mostly content-driven blend",
        "Pure CB (α=0) and pure CF (α=1) both underperform the hybrid",
        "Coverage decreases as α increases — CF is less diverse than CB",
    ]):
        add_text(slide, f"  • {txt}", rx + Pt(10),
                 Inches(3.92) + i * Inches(0.72), Inches(4.1), Inches(0.7),
                 size=10.5, color=LGREY)


def slide_test_results(prs):
    slide = blank_slide(prs)
    add_heading(slide, "Week 3 — Test Set Evaluation")

    add_image(slide, f"{FIGS}/week3_test_metrics.png",
              Inches(0.3), Inches(1.1), Inches(8.0), Inches(4.3))
    add_text(slide, "All five models on 300 held-out test users",
             Inches(0.3), Inches(5.45), Inches(8.0), Inches(0.3),
             size=9, color=DGREY, align=PP_ALIGN.CENTER)

    rx = Inches(8.6)
    table_on_slide(
        slide,
        headers=["Model", "P@10", "NDCG@10", "Coverage"],
        rows=[
            ["Random",           "0.0000", "0.0000", "20.02%"],
            ["Popularity",       "0.0050", "0.0091",  "0.11%"],
            ["Standalone CF",    "0.0007", "0.0017",  "0.75%"],
            ["Content-Based",    "0.0117", "0.0356", "16.48%"],
            ["Hybrid (α=0.4)",   "0.0043", "0.0190",  "9.55%"],
        ],
        x=rx, y=Inches(1.1), w=Inches(4.4), h=Inches(2.3),
        col_widths=[3.5, 2, 2, 2], font_size=10,
    )

    card_box(slide, rx, Inches(3.6), Inches(4.4), Inches(1.7), GREEN)
    add_text(slide, "RMSE — Test Set",
             rx + Pt(10), Inches(3.65), Inches(4.1), Inches(0.3),
             size=12, bold=True, color=LGREY)
    table_on_slide(
        slide,
        headers=["Model", "RMSE"],
        rows=[
            ["Naive mean",      "1.7916"],
            ["Standalone CF",   "1.5920"],
            ["Hybrid (α=0.4)", "1.5920"],
        ],
        x=rx + Pt(8), y=Inches(4.05), w=Inches(4.2), h=Inches(1.15),
        col_widths=[3, 2], font_size=10,
    )

    card_box(slide, rx, Inches(5.45), Inches(4.4), Inches(1.15), BLUE)
    add_text(slide,
             "CF improves RMSE by 0.20 over the naive mean baseline.",
             rx + Pt(10), Inches(5.55), Inches(4.1), Inches(0.65),
             size=10.5, color=LGREY)


def slide_boxplot(prs):
    slide = blank_slide(prs)
    add_heading(slide, "Week 3 — Per-User NDCG@10 Distribution")

    add_image(slide, f"{FIGS}/week3_ndcg_boxplots.png",
              Inches(0.3), Inches(1.1), Inches(8.2), Inches(4.3))
    add_text(slide, "Box plots of per-user NDCG@10 — test set, 300 users per model",
             Inches(0.3), Inches(5.45), Inches(8.2), Inches(0.3),
             size=9, color=DGREY, align=PP_ALIGN.CENTER)

    rx = Inches(8.7)
    card_box(slide, rx, Inches(1.1), Inches(4.3), Inches(1.5), BLUE)
    add_text(slide, "Reading the Plot",
             rx + Pt(10), Inches(1.15), Inches(4.0), Inches(0.3),
             size=12, bold=True, color=LGREY)
    for i, txt in enumerate([
        "Median (middle line) — typical user experience",
        "IQR (box height) — variance across users",
        "Whiskers & outliers — tail behaviour",
    ]):
        add_text(slide, f"  • {txt}", rx + Pt(10),
                 Inches(1.5) + i * Inches(0.35), Inches(4.0), Inches(0.33),
                 size=10.5, color=LGREY)

    card_box(slide, rx, Inches(2.75), Inches(4.3), Inches(3.8), ORANGE)
    add_text(slide, "Key Observations",
             rx + Pt(10), Inches(2.8), Inches(4.0), Inches(0.3),
             size=12, bold=True, color=LGREY)
    for i, txt in enumerate([
        "Most users score 0 across all models — recommendation is hard on this sparse dataset",
        "Content-Based and Hybrid show the highest upper tails — some users are served very well",
        "Pure CF produces almost no positive NDCG — confirms sparsity problem",
        "Popularity achieves modest but consistent non-zero scores for a subset of users",
    ]):
        add_text(slide, f"  • {txt}", rx + Pt(10),
                 Inches(3.18) + i * Inches(0.8), Inches(4.0), Inches(0.78),
                 size=10.5, color=LGREY)


def slide_significance(prs):
    slide = blank_slide(prs)
    add_heading(slide, "Week 3 — Statistical Significance Tests")
    add_text(slide,
             "Wilcoxon signed-rank test (one-tailed, α = 0.05)  —  Hybrid (α=0.4) vs each baseline",
             Inches(0.5), Inches(0.92), Inches(12.3), Inches(0.28),
             size=10.5, color=DGREY)

    add_image(slide, f"{FIGS}/week3_delta_heatmap.png",
              Inches(0.3), Inches(1.3), Inches(5.5), Inches(4.5))
    add_text(slide, "Mean NDCG/Precision delta: Hybrid minus Baseline (green = Hybrid wins)",
             Inches(0.3), Inches(5.85), Inches(5.5), Inches(0.3),
             size=9, color=DGREY, align=PP_ALIGN.CENTER)

    table_on_slide(
        slide,
        headers=["Baseline", "Metric", "Delta", "p-value", "Sig?"],
        rows=[
            ["Random",        "NDCG@10",    "+0.0190", "0.0007", "Yes ✓"],
            ["Random",        "P@10",       "+0.0043", "0.0002", "Yes ✓"],
            ["Popularity",    "NDCG@10",    "+0.0099", "0.125",  "No"],
            ["Popularity",    "P@10",       "−0.0007", "0.647",  "No"],
            ["Standalone CF", "NDCG@10",    "+0.0173", "0.0026", "Yes ✓"],
            ["Standalone CF", "P@10",       "+0.0037", "0.0011", "Yes ✓"],
            ["Content-Based", "NDCG@10",    "−0.0167", "0.9999", "No"],
            ["Content-Based", "P@10",       "−0.0073", "0.9999", "No"],
        ],
        x=Inches(6.0), y=Inches(1.3), w=Inches(7.0), h=Inches(4.8),
        col_widths=[3, 3, 2, 2, 1.5], font_size=10,
    )


def slide_coldstart(prs):
    slide = blank_slide(prs)
    add_heading(slide, "Week 3 — Cold-Start Handling")

    add_text(slide,
             "Users with fewer than 5 training ratings fall back to pure Content-Based recommendations.  "
             "2,476 cold-start users were identified in the test set.",
             Inches(0.5), Inches(0.95), Inches(12.3), Inches(0.35),
             size=11, color=LGREY)

    lx = Inches(0.4)
    card_box(slide, lx, Inches(1.45), Inches(6.0), Inches(2.5), BLUE)
    add_text(slide, "Cold-Start User Evaluation",
             lx + Pt(10), Inches(1.5), Inches(5.7), Inches(0.3),
             size=12, bold=True, color=LGREY)
    table_on_slide(
        slide,
        headers=["Model", "P@10", "NDCG@10", "Coverage"],
        rows=[
            ["Standalone CF",            "0.0005", "0.0021",  "0.65%"],
            ["Content-Based",            "0.0077", "0.0298", "60.80%"],
            ["Hybrid (CB fallback)",     "0.0077", "0.0298", "60.80%"],
        ],
        x=lx + Pt(8), y=Inches(1.85), w=Inches(5.8), h=Inches(1.8),
        col_widths=[4, 2, 2, 2], font_size=10,
    )

    card_box(slide, lx, Inches(4.1), Inches(6.0), Inches(2.15), ORANGE)
    add_text(slide, "Why CF Fails for Cold Users",
             lx + Pt(10), Inches(4.15), Inches(5.7), Inches(0.3),
             size=12, bold=True, color=LGREY)
    for i, txt in enumerate([
        "ALS factorisation needs sufficient interactions to learn latent factors",
        "With <5 ratings, user embedding is poorly constrained",
        "CF NDCG@10 = 0.0021 vs CB = 0.0298  →  14× improvement from fallback",
    ]):
        add_text(slide, f"  • {txt}", lx + Pt(10),
                 Inches(4.52) + i * Inches(0.55), Inches(5.7), Inches(0.53),
                 size=10.5, color=LGREY)

    rx = Inches(6.65)
    card_box(slide, rx, Inches(1.45), Inches(6.3), Inches(4.8), GREEN)
    add_text(slide, "Example: Cold-Start User (4 books read)",
             rx + Pt(10), Inches(1.5), Inches(6.0), Inches(0.3),
             size=12, bold=True, color=LGREY)
    add_text(slide, "User history:",
             rx + Pt(10), Inches(1.85), Inches(6.0), Inches(0.25),
             size=10, color=DGREY)
    history = [
        "Prehistory of the Far Side — Gary Larson  (★ 10)",
        "Jonathan Livingston Seagull — Richard Bach  (★ 10)",
        "The Power of Myth — Joseph Campbell  (★ 10)",
        "Ishmael — Daniel Quinn  (★ 10)",
    ]
    for i, txt in enumerate(history):
        add_text(slide, f"  • {txt}", rx + Pt(10),
                 Inches(2.12) + i * Inches(0.3), Inches(6.0), Inches(0.28),
                 size=10, color=LGREY)
    add_text(slide, "Hybrid (CB fallback) recommends:",
             rx + Pt(10), Inches(3.42), Inches(6.0), Inches(0.25),
             size=10, color=DGREY)
    recs = [
        "Bride / Valley / Observer of the Far Side",
        "The Power of Myth (adjacent work by same author)",
        "The Far Side Gallery series",
    ]
    for i, txt in enumerate(recs):
        add_text(slide, f"  • {txt}", rx + Pt(10),
                 Inches(3.7) + i * Inches(0.36), Inches(6.0), Inches(0.34),
                 size=10, color=LGREY)
    add_text(slide, "Recommendations are coherent with the user's evident taste ✓",
             rx + Pt(10), Inches(4.9), Inches(6.0), Inches(0.3),
             size=10, color=DGREY)


def slide_summary(prs):
    slide = blank_slide(prs)
    add_heading(slide, "Summary & Next Steps")

    lx = Inches(0.4)
    card_box(slide, lx, Inches(1.15), Inches(6.0), Inches(2.6), BLUE)
    add_text(slide, "What Was Built",
             lx + Pt(10), Inches(1.2), Inches(5.7), Inches(0.3),
             size=12, bold=True, color=LGREY)
    for i, txt in enumerate([
        "End-to-end recommendation pipeline on 146K filtered interactions",
        "ALS collaborative filter + TF-IDF content-based ranker",
        "Two-stage hybrid with α-tuned blending and cold-start fallback",
        "Rigorous evaluation: Precision, NDCG, Coverage, RMSE, Wilcoxon tests",
    ]):
        add_text(slide, f"  • {txt}", lx + Pt(10),
                 Inches(1.58) + i * Inches(0.5), Inches(5.7), Inches(0.48),
                 size=10.5, color=LGREY)

    rx = Inches(6.7)
    card_box(slide, rx, Inches(1.15), Inches(6.2), Inches(2.6), GREEN)
    add_text(slide, "Key Findings",
             rx + Pt(10), Inches(1.2), Inches(5.9), Inches(0.3),
             size=12, bold=True, color=LGREY)
    for i, txt in enumerate([
        "Content-Based outperforms CF on raw ranking in this sparse setting",
        "Hybrid significantly beats Random and Standalone CF (p < 0.05)",
        "Cold-start fallback delivers 14× NDCG improvement for sparse users",
        "Sparsity (99.9%) is the primary challenge for CF-based approaches",
    ]):
        add_text(slide, f"  • {txt}", rx + Pt(10),
                 Inches(1.58) + i * Inches(0.5), Inches(5.9), Inches(0.48),
                 size=10.5, color=LGREY)

    card_box(slide, lx, Inches(3.95), Inches(12.5), Inches(2.2), ORANGE)
    add_text(slide, "Week 4 — Planned Next Steps",
             lx + Pt(10), Inches(4.0), Inches(12.2), Inches(0.3),
             size=12, bold=True, color=LGREY)
    next_steps = [
        "Compile and compare results across all three weeks",
        "Deeper error analysis — which users and books benefit most",
        "Investigate implicit feedback integration",
        "Write the final evaluation paper",
    ]
    for i, txt in enumerate(next_steps):
        cx = lx + Pt(10) + (Inches(6.2) if i >= 2 else 0)
        add_text(slide, f"  • {txt}", cx,
                 Inches(4.38) + (i % 2) * Inches(0.55), Inches(5.9), Inches(0.5),
                 size=10.5, color=LGREY)


# ─────────────────────────────────────────────────────────────────────────────
# MAIN
# ─────────────────────────────────────────────────────────────────────────────

def main():
    prs = new_prs()

    print("Building slides...")
    slide_title(prs)            ; print("  1/13  Title")
    slide_outline(prs)          ; print("  2/13  Outline")
    slide_dataset(prs)          ; print("  3/13  Dataset Overview")
    slide_eda(prs)              ; print("  4/13  EDA Figures")
    slide_week2_arch(prs)       ; print("  5/13  Week 2 Architecture")
    slide_week2_results(prs)    ; print("  6/13  Week 2 Validation Results")
    slide_week3_pipeline(prs)   ; print("  7/13  Week 3 Hybrid Pipeline")
    slide_alpha_tuning(prs)     ; print("  8/13  Alpha Tuning")
    slide_test_results(prs)     ; print("  9/13  Test Set Results")
    slide_boxplot(prs)          ; print(" 10/13  NDCG Boxplots")
    slide_significance(prs)     ; print(" 11/13  Significance Tests")
    slide_coldstart(prs)        ; print(" 12/13  Cold-Start")
    slide_summary(prs)          ; print(" 13/13  Summary")

    out = "presentation.pptx"
    prs.save(out)
    print(f"\nSaved: {os.path.abspath(out)}")


if __name__ == "__main__":
    main()
