import re
import numpy as np
import pandas as pd
import streamlit as st
import plotly.express as px
import plotly.graph_objects as go
from io import BytesIO

# -------------------------------------------------
# Page config
# -------------------------------------------------
st.set_page_config(page_title="דשבורד תרומות", layout="wide")

# -------------------------------------------------
# RTL (Right-to-Left) styling
# -------------------------------------------------
st.markdown(
    """
    <style>
    html, body, [class*="css"]  {
        direction: rtl;
        text-align: right;
        font-family: Arial, sans-serif;
    }
    h1, h2, h3, h4, h5, h6 { text-align: right; }
    table { direction: rtl; }
    .stMarkdown, .stText, .stMetric { text-align: right; }
    div[data-testid="metric-container"] { text-align: right; }
    </style>
    """,
    unsafe_allow_html=True
)

st.title("📊 דשבורד תרומות – ניתוח תורמים ומקורות הגעה")

# -------------------------------------------------
# Helpers
# -------------------------------------------------
def normalize_email(x):
    if pd.isna(x):
        return np.nan
    x = str(x).strip().lower()
    return x if x else np.nan

def parse_amount(x):
    if pd.isna(x):
        return np.nan
    s = str(x)
    s = s.replace("₪", "").replace(",", "").strip()
    s = re.sub(r"[^0-9\.\-]", "", s)
    try:
        return float(s) if s != "" else np.nan
    except:
        return np.nan

def load_and_clean(file) -> pd.DataFrame:
    # אם יוצא ג'יבריש בעברית, החלף ל: encoding="cp1255"
    df = pd.read_csv(file, dtype=str, encoding="utf-8-sig")
    df.columns = df.columns.str.strip()

    expected = ["תאריך חיוב", "שם פרטי", "שם משפחה", "כתובת מייל", "טלפון", "סכום",
                "שם עמוד מכירה", "תיאור עסקה", "הערות"]
    for col in expected:
        if col not in df.columns:
            df[col] = np.nan

    df["כתובת מייל"] = df["כתובת מייל"].apply(normalize_email)

    df["טלפון"] = df["טלפון"].astype(str).str.strip()
    df.loc[df["טלפון"].isin(["", "nan", "None"]), "טלפון"] = np.nan

    df["סכום_num"] = df["סכום"].apply(parse_amount)
    df = df[~df["סכום_num"].isna()].copy()

    df["תאריך חיוב"] = pd.to_datetime(df["תאריך חיוב"], errors="coerce", dayfirst=True)

    df["שם עמוד מכירה"] = df["שם עמוד מכירה"].fillna("לא ידוע").astype(str).str.strip()
    df.loc[df["שם עמוד מכירה"].eq(""), "שם עמוד מכירה"] = "לא ידוע"

    # Donor key: email preferred, fallback to phone
    df["donor_key"] = df["כתובת מייל"]
    df.loc[df["donor_key"].isna(), "donor_key"] = df["טלפון"]
    df = df[~df["donor_key"].isna()].copy()

    return df

def to_excel_bytes(sheets: dict) -> bytes:
    bio = BytesIO()
    with pd.ExcelWriter(bio, engine="openpyxl") as writer:
        for name, d in sheets.items():
            d.to_excel(writer, index=False, sheet_name=name[:31])
    bio.seek(0)
    return bio.read()

def nice_dtick(max_val: float, target_ticks: int = 10) -> float:
    """
    מחזיר dtick 'יפה' (1/2/5 * 10^n) כך שיהיו בערך target_ticks חלוקות בציר.
    מונע מצב של אלפי טיקים שמייצרים פס שחור.
    """
    if max_val <= 0 or np.isnan(max_val):
        return 50.0
    raw = max_val / target_ticks
    base = 10 ** np.floor(np.log10(raw))
    for m in [1, 2, 5, 10]:
        step = m * base
        if step >= raw:
            return float(step)
    return float(10 * base)

# -------------------------------------------------
# Upload
# -------------------------------------------------
uploaded = st.file_uploader("⬆️ העלה קובץ CSV", type=["csv"])
if not uploaded:
    st.info("העלה קובץ כדי להתחיל.")
    st.stop()

df = load_and_clean(uploaded)

# -------------------------------------------------
# Sidebar controls
# -------------------------------------------------
with st.sidebar:
    st.header("הגדרות")
    threshold = st.number_input("סף עסקה כבדה (₪)", min_value=0, value=500, step=50)
    min_tx_per_source = st.number_input("מינימום עסקאות להצגה לפי מקור", min_value=1, value=5, step=1)
    top_n = st.number_input("כמה מקורות להציג", min_value=5, value=15, step=1)

# -------------------------------------------------
# Donors table (ללא כפולים) - לתובנות/עוגה
# -------------------------------------------------
donors = (
    df.groupby("donor_key", as_index=False)
    .agg(
        סך_תרומות=("סכום_num", "sum"),
        מספר_תרומות=("סכום_num", "size"),
        תרומה_ממוצעת=("סכום_num", "mean"),
        מייל=("כתובת מייל", lambda s: next((x for x in s if pd.notna(x) and x != ""), np.nan)),
        טלפון=("טלפון", lambda s: next((x for x in s if pd.notna(x) and x != ""), np.nan)),
        שם_פרטי=("שם פרטי", lambda s: next((x for x in s if pd.notna(x) and x != ""), np.nan)),
        שם_משפחה=("שם משפחה", lambda s: next((x for x in s if pd.notna(x) and x != ""), np.nan)),
    )
)
donors["קטגוריית תורם"] = np.where(donors["סך_תרומות"] >= 500, "תורם כבד", "תורם קטן")

# -------------------------------------------------
# KPIs
# -------------------------------------------------
total_donors = donors["donor_key"].nunique()
total_amount = df["סכום_num"].sum()
avg_tx = df["סכום_num"].mean()

heavy_donors = int((donors["קטגוריית תורם"] == "תורם כבד").sum())
heavy_share = heavy_donors / total_donors if total_donors else 0

heavy_amount = donors.loc[donors["קטגוריית תורם"] == "תורם כבד", "סך_תרומות"].sum()
heavy_amount_share = heavy_amount / donors["סך_תרומות"].sum() if donors["סך_תרומות"].sum() else 0

c1, c2, c3, c4 = st.columns(4)
c1.metric("מספר תורמים ייחודיים", f"{total_donors:,}")
c2.metric("סך תרומות", f"₪{total_amount:,.0f}")
c3.metric("תרומה ממוצעת לעסקה", f"₪{avg_tx:,.0f}")
c4.metric("% תורמים כבדים", f"{heavy_share*100:.1f}%")

st.divider()

# -------------------------------------------------
# Pie + Quick insights
# -------------------------------------------------
left, right = st.columns([1.1, 0.9])

with left:
    st.subheader("חלוקת תורמים: כבד/קטן (לפי סך תרומות לתורם)")
    pie_df = donors["קטגוריית תורם"].value_counts().reset_index()
    pie_df.columns = ["קטגוריה", "כמות"]
    fig_pie = px.pie(pie_df, names="קטגוריה", values="כמות")
    st.plotly_chart(fig_pie, use_container_width=True)

with right:
    st.subheader("תובנות מהירות")
    st.markdown(
        f"""
- **{heavy_share*100:.1f}%** מהתורמים הם **כבדים** (סך תרומות ≥ ₪500).
- התורמים הכבדים אחראים ל־**{heavy_amount_share*100:.1f}%** מסך ההכנסות.
- **{(1-heavy_share)*100:.1f}%** מהתורמים הם **קטנים** (סך תרומות < ₪500).
"""
    )

st.divider()

# -------------------------------------------------
# Sources: ONLY Stacked Columns (no average line) + smart dtick
# -------------------------------------------------
st.subheader("מקורות הגעה – סך כסף ( עסקאות קטנות/כבדות )")

# קטגוריה לכל עסקה לפי סכום העסקה
df["קטגוריית_עסקה"] = np.where(df["סכום_num"] >= threshold, "עסקה כבדה", "עסקה קטנה")

# סכום כסף לפי מקור + קטגוריה (לסטאק)
src_stack = (
    df.groupby(["שם עמוד מכירה", "קטגוריית_עסקה"], as_index=False)
      .agg(סכום=("סכום_num", "sum"))
)

# סכום כולל + ספירה לפי מקור (למיון ולפילטר)
src_totals = (
    df.groupby("שם עמוד מכירה", as_index=False)
      .agg(
          מספר_עסקאות=("סכום_num", "size"),
          סכום_כולל=("סכום_num", "sum"),
      )
)

# פילטר מינימום עסקאות + טופ N לפי סכום כולל
src_totals = src_totals[src_totals["מספר_עסקאות"] >= min_tx_per_source].copy()
src_totals = src_totals.sort_values("סכום_כולל", ascending=False).head(int(top_n)).copy()

# להשאיר בסטאק רק מקורות שנשארו
src_stack = src_stack[src_stack["שם עמוד מכירה"].isin(src_totals["שם עמוד מכירה"])].copy()

# Pivot לעמודות (עסקה קטנה/כבדה)
pivot = (
    src_stack.pivot_table(
        index="שם עמוד מכירה",
        columns="קטגוריית_עסקה",
        values="סכום",
        aggfunc="sum",
        fill_value=0
    )
    .reset_index()
)

# להבטיח ששתי עמודות קיימות גם אם אין נתונים
if "עסקה קטנה" not in pivot.columns:
    pivot["עסקה קטנה"] = 0
if "עסקה כבדה" not in pivot.columns:
    pivot["עסקה כבדה"] = 0

# לשלב totals לטבלה/מיון
src_plot = pivot.merge(src_totals, on="שם עמוד מכירה", how="left")

# RTL בציר X: הופכים סדר קטגוריות לפי המיון
rtl_categories = list(src_totals["שם עמוד מכירה"])[::-1]

# dtick חכם לציר הכסף (מונע פס שחור)
y_max = float((src_plot["עסקה קטנה"] + src_plot["עסקה כבדה"]).max())
dtick_money = nice_dtick(y_max, target_ticks=10)

# ----- Plotly: Stacked Bars (only)
fig = go.Figure()

fig.add_trace(go.Bar(
    x=src_plot["שם עמוד מכירה"],
    y=src_plot["עסקה קטנה"],
    name="סכום מעסקאות קטנות",
    marker=dict(color="rgba(30,144,255,0.55)")
))
fig.add_trace(go.Bar(
    x=src_plot["שם עמוד מכירה"],
    y=src_plot["עסקה כבדה"],
    name="סכום מעסקאות כבדות",
    marker=dict(color="rgba(30,144,255,0.85)")
))

fig.update_layout(
    title="סך כסף לפי מקור ( קטנות/כבדות )",
    barmode="stack",
    xaxis=dict(categoryorder="array", categoryarray=rtl_categories),
    yaxis=dict(
        title="₪ סך כסף",
        gridcolor="rgba(0,0,0,0.06)",
        tickmode="linear",
        tick0=0,
        dtick=dtick_money
    ),
    plot_bgcolor="white",
    legend_title_text=""
)

st.plotly_chart(fig, use_container_width=True)

# טבלה מסכמת מתחת לגרף
st.dataframe(
    src_plot[["שם עמוד מכירה", "מספר_עסקאות", "סכום_כולל", "עסקה קטנה", "עסקה כבדה"]]
      .rename(columns={"עסקה קטנה": "סכום_קטנות", "עסקה כבדה": "סכום_כבדות"}),
    use_container_width=True,
    hide_index=True,
    height=380
)

st.divider()

# -------------------------------------------------
# Donors table
# -------------------------------------------------
st.subheader("טבלת תורמים (ללא כפולים) – לפי סך תרומות לתורם")
st.dataframe(
    donors.sort_values("סך_תרומות", ascending=False),
    use_container_width=True,
    height=420,
    hide_index=True
)

# -------------------------------------------------
# Download Excel
# -------------------------------------------------
st.subheader("הורדות")
excel_bytes = to_excel_bytes({
    "Donors_ללא_כפולים": donors.sort_values("סך_תרומות", ascending=False),
    "Sources_Stacked": src_plot.rename(columns={"עסקה קטנה": "סכום_קטנות", "עסקה כבדה": "סכום_כבדות"}),
    "Transactions_Clean": df
})

st.download_button(
    "⬇️ הורד Excel מסכם",
    data=excel_bytes,
    file_name="donations_summary.xlsx",
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
)
