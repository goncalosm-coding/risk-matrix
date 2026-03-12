import streamlit as st
import pandas as pd
import matplotlib.pyplot as plt
import matplotlib.patches as mpatches
from matplotlib.patches import Circle
from io import BytesIO
import openpyxl

st.set_page_config(page_title="Risk Matrix Tool", layout="wide")

CELL_COLORS_5x5 = {
    (5, 1): "#f6c90e",
    (5, 2): "#f39c12",
    (5, 3): "#f39c12",
    (5, 4): "#c0392b",
    (5, 5): "#922b21",

    (4, 1): "#f6c90e",
    (4, 2): "#f39c12",
    (4, 3): "#f39c12",
    (4, 4): "#c0392b",
    (4, 5): "#c0392b",

    (3, 1): "#f6c90e",
    (3, 2): "#f6c90e",
    (3, 3): "#f39c12",
    (3, 4): "#f39c12",
    (3, 5): "#f39c12",

    (2, 1): "#57bb57",
    (2, 2): "#f6c90e",
    (2, 3): "#f6c90e",
    (2, 4): "#f39c12",
    (2, 5): "#f39c12",

    (1, 1): "#2ecc71",
    (1, 2): "#57bb57",
    (1, 3): "#f6c90e",
    (1, 4): "#f6c90e",
    (1, 5): "#f6c90e",
}


def load_risks(file):
    file.seek(0)
    wb = openpyxl.load_workbook(file, data_only=True)
    ws = wb.active

    headers = []
    for cell in ws[1]:
        val = str(cell.value).strip() if cell.value is not None else ""
        headers.append(val)

    seen = {}
    deduped = []
    for h in headers:
        if h == "":
            deduped.append(f"_unnamed_{len(deduped)}")
        elif h in seen:
            seen[h] += 1
            deduped.append(f"{h}_{seen[h]}")
        else:
            seen[h] = 0
            deduped.append(h)

    rows = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        rows.append(list(row))

    df = pd.DataFrame(rows, columns=deduped)
    df = df.dropna(axis=1, how="all")
    df = df[[c for c in df.columns if not c.startswith("_unnamed_")]]
    df = df.dropna(how="all")
    return df


def get_topN(df, prob_col, impact_col, n=15):
    df = df.copy()
    df[prob_col]   = pd.to_numeric(df[prob_col],   errors="coerce")
    df[impact_col] = pd.to_numeric(df[impact_col], errors="coerce")
    df = df.dropna(subset=[prob_col, impact_col])
    df["Risk Score"] = (df[prob_col] * df[impact_col]).round(2)
    df = df.sort_values("Risk Score", ascending=False).head(n).reset_index(drop=True)
    df["#"] = df.index + 1
    return df


def get_grid_config(grid_size):
    if grid_size == 5:
        x_levels = [1, 2, 3, 4, 5]
        y_levels = [1.5, 2.5, 3.5, 4.5, 5.5]
        cell_w   = 1.0
        cell_h   = 1.0
    else:
        levels   = [1, 1.5, 2, 2.5, 3, 3.5, 4, 4.5, 5]
        x_levels = levels
        y_levels = levels
        cell_w   = 0.5
        cell_h   = 0.5
    return x_levels, y_levels, cell_w, cell_h


def score_to_color(score, max_score):
    ratio = score / max_score
    if ratio >= 0.72:
        return "#922b21"
    elif ratio >= 0.55:
        return "#c0392b"
    elif ratio >= 0.32:
        return "#f39c12"
    elif ratio >= 0.14:
        return "#f6c90e"
    elif ratio >= 0.06:
        return "#57bb57"
    else:
        return "#2ecc71"


def color_score_column(series, max_score):
    styles = []
    for val in series:
        bg = score_to_color(val, max_score)
        fg = "#000000" if bg in ("#f6c90e", "#57bb57", "#2ecc71") else "#ffffff"
        styles.append(f"background-color: {bg}; color: {fg}; font-weight: bold")
    return styles


def draw_matrix(current_df, prev_df, prob_col, impact_col, label_col, grid_size):
    x_levels, y_levels, cell_w, cell_h = get_grid_config(grid_size)
    max_score = max(x_levels) * max(y_levels)

    fig, ax = plt.subplots(figsize=(7, 7))
    fig.patch.set_facecolor("#ffffff")
    ax.set_facecolor("#ffffff")

    # Equal aspect ratio — this is what makes circles look like circles
    ax.set_aspect("equal")

    # ── Background cells ──────────────────────────────────────────
    for ri, p in enumerate(y_levels):
        for ci, i in enumerate(x_levels):
            row_idx = ri + 1
            col_idx = ci + 1
            if grid_size == 5:
                color = CELL_COLORS_5x5.get((row_idx, col_idx), "#f5f5f5")
            else:
                ratio = (row_idx * col_idx) / (len(x_levels) ** 2)
                color = score_to_color(ratio * max_score, max_score)

            rect = plt.Rectangle(
                (i - cell_w / 2, p - cell_h / 2),
                cell_w, cell_h,
                color=color, alpha=0.80, zorder=0,
                linewidth=0.8, edgecolor="#dddddd"
            )
            ax.add_patch(rect)

    # ── Bubble radius ──────────────────────────────────────────────
    bubble_r = min(cell_w, cell_h) * 0.22

    # ── Previous quarter bubbles ───────────────────────────────────
    if prev_df is not None:
        prev_positions = {}
        for _, row in prev_df.iterrows():
            key = (float(row[prob_col]), float(row[impact_col]))
            prev_positions[key] = prev_positions.get(key, 0) + 1

        prev_counts = {}
        for _, row in prev_df.iterrows():
            p     = float(row[prob_col])
            i_val = float(row[impact_col])
            key   = (p, i_val)
            n     = prev_counts.get(key, 0)
            prev_counts[key] = n + 1

            jitter   = bubble_r * 2.2
            offset_x = (n % 3) * jitter - jitter if prev_positions[key] > 1 else 0
            offset_y = (n // 3) * jitter          if prev_positions[key] > 1 else 0
            cx, cy   = i_val + offset_x, p + offset_y

            ax.add_patch(Circle((cx, cy), bubble_r,
                                facecolor="#cccccc", edgecolor="#888888",
                                linewidth=1.0, alpha=0.7, zorder=2))
            ax.text(cx, cy, str(int(row["#"])),
                    ha="center", va="center",
                    fontsize=6, color="#333333", zorder=3, fontweight="bold")

    # ── Current quarter bubbles ────────────────────────────────────
    positions = {}
    for _, row in current_df.iterrows():
        key = (float(row[prob_col]), float(row[impact_col]))
        positions[key] = positions.get(key, 0) + 1

    counts = {}
    for _, row in current_df.iterrows():
        p     = float(row[prob_col])
        i_val = float(row[impact_col])
        key   = (p, i_val)
        n     = counts.get(key, 0)
        counts[key] = n + 1

        jitter   = bubble_r * 2.2
        offset_x = (n % 3) * jitter - jitter if positions[key] > 1 else 0
        offset_y = (n // 3) * jitter          if positions[key] > 1 else 0
        cx, cy   = i_val + offset_x, p + offset_y

        ax.add_patch(Circle((cx, cy), bubble_r,
                            facecolor="#d0d0d0", edgecolor="#444444",
                            linewidth=1.2, alpha=0.95, zorder=4))
        ax.text(cx, cy, str(int(row["#"])),
                ha="center", va="center",
                fontsize=6, color="#111111", zorder=5, fontweight="bold")

    # ── Axes ───────────────────────────────────────────────────────
    x_min = x_levels[0]  - cell_w / 2
    x_max = x_levels[-1] + cell_w / 2
    y_min = y_levels[0]  - cell_h / 2
    y_max = y_levels[-1] + cell_h / 2

    ax.set_xlim(x_min, x_max)
    ax.set_ylim(y_min, y_max)
    ax.set_xticks(x_levels)
    ax.set_yticks(y_levels)
    ax.tick_params(colors="#333333", labelsize=10)
    for spine in ax.spines.values():
        spine.set_edgecolor("#aaaaaa")
    ax.set_xlabel("Impact (I)",  fontsize=11, fontweight="bold", color="#333333")
    ax.set_ylabel("Probability", fontsize=11, fontweight="bold", color="#333333")
    ax.set_title("Risk Matrix — Top 15 Risks", fontsize=13, fontweight="bold",
                 color="#222222", pad=12)

    # ── Legend ─────────────────────────────────────────────────────
    legend_handles = [
        mpatches.Patch(color="#922b21", alpha=0.9, label="Critical"),
        mpatches.Patch(color="#c0392b", alpha=0.9, label="High"),
        mpatches.Patch(color="#f39c12", alpha=0.9, label="Medium"),
        mpatches.Patch(color="#f6c90e", alpha=0.9, label="Low"),
        mpatches.Patch(color="#57bb57", alpha=0.9, label="Very Low"),
        mpatches.Patch(color="#2ecc71", alpha=0.9, label="Negligible"),
    ]
    if prev_df is not None:
        legend_handles.append(
            mpatches.Patch(facecolor="#cccccc", edgecolor="#888888",
                           linewidth=1.0, label="Previous quarter")
        )
    ax.legend(
        handles=legend_handles,
        loc="lower right", fontsize=7,
        facecolor="white", edgecolor="#cccccc", labelcolor="#333333"
    )

    plt.tight_layout()
    return fig, max_score


# ─────────────────────────────────────────────
# SIDEBAR
# ─────────────────────────────────────────────

with st.sidebar:
    st.header("📂 Data Upload")
    current_file = st.file_uploader("Current Quarter Excel",             type=["xlsx", "xls"])
    prev_file    = st.file_uploader("Previous Quarter Excel (optional)", type=["xlsx", "xls"])

    st.markdown("---")
    st.header("⚙️ Column Mapping")
    st.caption("Must match your Excel headers exactly")

    prob_col   = st.text_input("Probability column", value="Probability level")
    impact_col = st.text_input("Impact column",      value="Impact level")
    label_col  = st.text_input("Risk label column",  value="Risk factor")

    st.markdown("---")
    st.header("🔲 Matrix Settings")
    grid_size = st.radio(
        "Grid size",
        options=[5, 10],
        index=0,
        format_func=lambda x: f"{x}×{x}",
        horizontal=True
    )


# ─────────────────────────────────────────────
# MAIN
# ─────────────────────────────────────────────

if current_file:
    raw = load_risks(current_file)

    missing = [c for c in [prob_col, impact_col, label_col] if c not in raw.columns]
    if missing:
        st.error(f"❌ Columns not found: {missing}")
        st.write("Available columns:", list(raw.columns))
        st.stop()

    top15 = get_topN(raw, prob_col, impact_col)

    if top15.empty:
        st.error("No valid rows found. Check that Probability and Impact columns contain numbers.")
        st.stop()

    prev_top15 = None
    if prev_file:
        prev_raw   = load_risks(prev_file)
        prev_top15 = get_topN(prev_raw, prob_col, impact_col)

    x_levels, y_levels, _, _ = get_grid_config(grid_size)
    max_possible = max(x_levels) * max(y_levels)

    st.markdown("## 🎯 Risk Matrix Tool")
    m1, m2, m3, m4 = st.columns(4)
    m1.metric("Total Risks",        len(raw))
    m2.metric("Max Score",          f"{top15['Risk Score'].max():.1f}")
    m3.metric("Avg Score (Top 15)", f"{top15['Risk Score'].mean():.1f}")
    m4.metric("Critical",           len(top15[top15["Risk Score"] >= max_possible * 0.64]))

    st.markdown("---")

    col1, col2 = st.columns([3, 2])

    with col1:
        st.subheader("📊 Risk Matrix")
        fig, max_score = draw_matrix(
            top15, prev_top15, prob_col, impact_col, label_col, grid_size
        )
        st.pyplot(fig)

        buf = BytesIO()
        fig.savefig(buf, format="png", dpi=180, facecolor=fig.get_facecolor())
        st.download_button("⬇️ Download Matrix (PNG)", buf.getvalue(),
                           file_name="risk_matrix.png", mime="image/png")

    with col2:
        st.subheader("📋 Top 15 Risks")
        display_cols = ["#", label_col, prob_col, impact_col, "Risk Score"]
        table_height = min(38 + len(top15) * 36, 460)
        styled = (
            top15[display_cols]
            .style
            .apply(lambda s: color_score_column(s, max_score), subset=["Risk Score"])
        )
        st.dataframe(styled, use_container_width=True, hide_index=True,
                     height=table_height)

    st.markdown("---")
    with st.expander("🔍 Full Risk Register"):
        st.dataframe(raw, use_container_width=True)

else:
    st.markdown("## 🎯 Risk Matrix Tool")
    st.info("👈 Upload your current quarter Excel file in the sidebar to get started.")

    st.subheader("Expected Excel format:")
    sample = pd.DataFrame({
        "Risk Nature":              ["Operational", "Financial"],
        "Risk":                     ["Project Execution", "Financial"],
        "Risk factor":              ["Reservoir deliverability", "Regulatory Tax changes"],
        "Area (just for projects)": ["Venus", "Brazil"],
        "Probability level":        [3.5, 3.5],
        "Impact level":             [5.0, 4.0],
    })
    st.dataframe(sample, use_container_width=True)