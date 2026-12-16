# =====================================================================
#  RETAIL PRICING + REVIEW INTELLIGENCE DASHBOARD  (one-file Streamlit)
#  Only change EXCEL_PATH below (a local path, or a http(s) URL such as a
#  Google-Sheet export link) and run:  streamlit run app.py
# =====================================================================
import io
import re
from collections import Counter
from pathlib import Path

import numpy as np
import pandas as pd
import plotly.express as px
import streamlit as st

try:
    from wordcloud import WordCloud
    HAS_WC = True
except Exception:
    HAS_WC = False
try:
    from vaderSentiment.vaderSentiment import SentimentIntensityAnalyzer
    _vader = SentimentIntensityAnalyzer()
except Exception:
    _vader = None

# ============================ CONFIG ================================
EXCEL_PATH = r"C:\Users\MIHIR\Downloads\combined_export.xlsx"
SHEET_NAME = 0
DASHBOARD_TITLE = "Retail Pricing & Review Intelligence"
CLIENT_NAME = "Prepared for: Abhishek Singh"
PLATFORM_COLUMN = "Website"       # or "Source" (e.g. Blinkit / Zepto / Amazon)
SHOW_UPLOADER = True              # False = hide upload box for clients
PASSWORD = "Tech_Infinix"                     # "" = no password (or set APP_PASSWORD in st.secrets)
# ====================================================================

EXPECTED = ["Sr No", "Product Name", "Product Id", "Catalog Name", "Brand", "Source", "Selling Price",
            "Scrape Date-Time", "Images Url", "Category Hierarchy", "MRP", "Discount", "Stock Availability",
            "Reviews", "Rating", "Week", "Month", "Year", "Tags", "Arrival Date", "Shipping Cost",
            "Product Url", "Country Code", "Other", "Colour", "Currency", "Website", "Zipcode", "Seller Name",
            "Product Variants", "review_id", "review_author", "review_rating", "review_title", "review_text",
            "review_date", "review_certified_buyer", "review_helpful_count"]
NUM_COLS = ["Selling Price", "MRP", "Discount", "Reviews", "Rating", "Shipping Cost",
            "review_rating", "review_helpful_count"]
CUR_SYMBOL = {"INR": "₹", "USD": "$", "EUR": "€", "GBP": "£", "AED": "AED "}

STOP = set("""a an the and or but if so of to in on at for with this that it its is was were are be been am i me
my we you your he she they them their our as by from not yes very too just also have has had do does did can could
would will than then there here what which who when how all any more most some such only own same into out up down
over under again once product item one get got use used using bought buy buying like really much been being""".split())
NEG = {"not", "never", "don't", "didn't", "doesn't", "isn't", "wasn't"}
ASPECTS = {
    "Quality": ["quality", "material", "durable", "defect", "broken", "damage", "worst", "poor"],
    "Delivery": ["deliver", "late", "delay", "courier", "shipping"],
    "Packaging": ["packag", "box", "leak", "sealed", "seal", "spill"],
    "Price / Value": ["price", "value", "worth", "costly", "expensive", "cheap", "money"],
    "Size / Fit": ["size", "fit", "small", "large", "tight", "loose"],
    "Taste / Freshness": ["taste", "fresh", "expired", "expiry", "stale", "smell"],
    "Service / Returns": ["service", "support", "refund", "return", "replace"],
}


# ============================ DESIGN ================================
THEME = "blue"      # "blue" = pricing-intelligence look (image 1) | "red" = review-analytics look (image 2)

PAL = {
    "blue": dict(main="#0a84e0", dark="#0b2a6f", bg="#f3f7fc", scale="Blues",
                 grad="linear-gradient(120deg,#0b2a6f 0%,#0a84e0 100%)",
                 seq=["#0b2a6f", "#0a84e0", "#18c3f5", "#7fd6f7", "#f59e0b", "#10b981", "#8b5cf6", "#ef4444"],
                 sent={"Positive": "#0a84e0", "Neutral": "#b6c8e0", "Negative": "#0b2a6f"},
                 pos={"Below Market": "#0b2a6f", "At Market": "#0a84e0", "Above Market": "#18c3f5"}),
    "red": dict(main="#f43f3f", dark="#1c1c28", bg="#f7f6fb", scale="Reds",
                grad="linear-gradient(120deg,#d62828 0%,#ff6b5e 100%)",
                seq=["#f43f3f", "#1c1c28", "#ff8f8f", "#ffb4a8", "#6b7280", "#f59e0b", "#0a84e0", "#10b981"],
                sent={"Positive": "#f43f3f", "Neutral": "#d9d6e4", "Negative": "#1c1c28"},
                pos={"Below Market": "#1c1c28", "At Market": "#f43f3f", "Above Market": "#ff8f8f"}),
}[THEME]
MAIN, DARK, SCALE = PAL["main"], PAL["dark"], PAL["scale"]
BLUES, SENT_COLORS, POS_COLORS = PAL["seq"], PAL["sent"], PAL["pos"]

px.defaults.template = "plotly_white"
px.defaults.color_discrete_sequence = BLUES
px.defaults.color_continuous_scale = SCALE

st.set_page_config(page_title=DASHBOARD_TITLE, page_icon="📊", layout="wide")

_CSS = """
<style>
.stApp{background:__BG__;color:__DARK__}
[data-testid="stHeader"]{background:transparent}
[data-testid="stToolbar"],[data-testid="stDecoration"],footer,#MainMenu{display:none !important}
.block-container{padding-top:1rem;max-width:1500px}
[data-testid="stSidebar"]{background:#fff;border-right:1px solid #e3ebf6}
h1,h2,h3,h4{color:__DARK__ !important;font-weight:700}

/* hero banner */
.hero{background:__GRAD__;border-radius:18px;padding:22px 28px;margin-bottom:18px;display:flex;
justify-content:space-between;align-items:center;box-shadow:0 8px 24px rgba(10,60,140,.18)}
.hero-title{color:#fff;font-size:1.9rem;font-weight:800;line-height:1.2}
.hero-sub{color:rgba(255,255,255,.88);font-size:.95rem;margin-top:4px}
.hero-badge{background:rgba(255,255,255,.2);color:#fff;border-radius:999px;padding:6px 14px;font-size:.85rem}

/* KPI cards */
[data-testid="stMetric"]{background:#fff;border:1px solid #e3ebf6;border-left:5px solid __MAIN__;
border-radius:14px;padding:14px 16px;box-shadow:0 2px 10px rgba(20,60,120,.07)}
[data-testid="stMetricLabel"] *{color:#5b6b8c !important;font-weight:600;font-size:.85rem}
[data-testid="stMetricValue"] *{color:__DARK__ !important;font-weight:800}

/* insights */
.insight{background:#fff;color:__DARK__;border-left:5px solid __MAIN__;border-radius:10px;padding:11px 16px;
margin-bottom:8px;box-shadow:0 1px 6px rgba(20,60,120,.07);font-size:.95rem}
.insight b{color:__MAIN__}

/* tabs as pills */
div[data-baseweb="tab-list"]{gap:8px;flex-wrap:wrap}
button[data-baseweb="tab"]{background:#fff;border:1px solid #e3ebf6;border-radius:999px;padding:6px 16px;height:auto}
button[data-baseweb="tab"] p{color:__DARK__ !important;font-weight:600}
button[data-baseweb="tab"][aria-selected="true"]{background:__MAIN__;border-color:__MAIN__}
button[data-baseweb="tab"][aria-selected="true"] p{color:#fff !important}
div[data-baseweb="tab-highlight"],div[data-baseweb="tab-border"]{display:none}

/* chart + table cards */
div[data-testid="stPlotlyChart"]{background:#fff;border:1px solid #e3ebf6;border-radius:14px;padding:6px;
box-shadow:0 2px 10px rgba(20,60,120,.06)}
div[data-testid="stDataFrame"]{border:1px solid #e3ebf6;border-radius:12px;overflow:hidden}
</style>
"""
for _k, _v in {"__BG__": PAL["bg"], "__DARK__": DARK, "__MAIN__": MAIN, "__GRAD__": PAL["grad"]}.items():
    _CSS = _CSS.replace(_k, _v)
st.markdown(_CSS, unsafe_allow_html=True)

# ============================ PASSWORD ==============================
def _get_password():
    try:
        return st.secrets["APP_PASSWORD"]
    except Exception:
        return PASSWORD


pw = _get_password()
if pw and not st.session_state.get("auth"):
    st.title("🔒 " + DASHBOARD_TITLE)
    entered = st.text_input("Enter access password", type="password")
    if entered:
        if entered == pw:
            st.session_state["auth"] = True
            st.rerun()
        else:
            st.error("Wrong password")
    st.stop()


# ============================ DATA LOADING ==========================
def to_num(s):
    if pd.api.types.is_numeric_dtype(s):
        return s.astype(float)
    return pd.to_numeric(
        s.astype(str).str.replace(",", "", regex=False).str.extract(r"(-?\d+\.?\d*)")[0], errors="coerce")


def to_dt(s):
    try:
        out = pd.to_datetime(s, errors="coerce", utc=True, format="mixed")   # pandas >= 2.0
    except (TypeError, ValueError):
        out = pd.to_datetime(s, errors="coerce", utc=True)
    return out.dt.tz_localize(None)


def parse_stock(v):
    if pd.isna(v):
        return np.nan
    s = str(v).strip().lower()
    if any(k in s for k in ["out of", "unavailable", "not available", "sold out", "false", "no stock", "oos"]) \
            or s in {"0", "no", "n"}:
        return 0.0
    if any(k in s for k in ["in stock", "available", "true", "yes"]) or s in {"1", "y"}:
        return 1.0
    return np.nan


def split_cat(v):
    if pd.isna(v):
        return ["Unknown"]
    parts = [p.strip() for p in re.split(r"\s*(?:>|›|»|/|\||,)\s*", str(v)) if p.strip()]
    parts = [p for p in parts if p.lower() not in {"home", "all", "all categories", "nan"}]
    return parts or ["Unknown"]


def label_sentiment(rating, text):
    if pd.notna(rating):
        return "Positive" if rating >= 4 else ("Neutral" if rating >= 3 else "Negative")
    if _vader and isinstance(text, str) and text.strip():
        c = _vader.polarity_scores(text)["compound"]
        return "Positive" if c >= 0.05 else ("Negative" if c <= -0.05 else "Neutral")
    return np.nan

PLATFORM_RENAME = {"Zeptonow": "Zepto", "Bigbasket": "BigBasket", "Swiggy": "Swiggy Instamart"}  # optional

def pretty_platform(v):
    s = str(v).strip()
    if s == "Unknown":
        return s
    s = re.sub(r"^https?://(www\.)?", "", s, flags=re.I).split("/")[0]
    s = s.split(".")[0].title()
    return PLATFORM_RENAME.get(s, s)

def clean(df):
    df = df.copy()
    norm = lambda s: re.sub(r"[^a-z0-9]", "", str(s).lower())
    lookup = {norm(c): c for c in EXPECTED}
    df.columns = [lookup.get(norm(c), str(c).strip()) for c in df.columns]
    df = df.loc[:, ~df.columns.duplicated()]
    for c in EXPECTED:
        if c not in df.columns:
            df[c] = np.nan
    for c in NUM_COLS:
        df[c] = to_num(df[c])
    df["Scrape Date-Time"] = to_dt(df["Scrape Date-Time"])
    df["scrape_date"] = df["Scrape Date-Time"].dt.normalize().fillna(pd.Timestamp.today().normalize())
    df["review_date"] = to_dt(df["review_date"])
    other = "Source" if PLATFORM_COLUMN == "Website" else "Website"
    df["Platform"] = pd.Series(
        np.where(df[PLATFORM_COLUMN] != "Unknown", df[PLATFORM_COLUMN], df[other]), index=df.index
    ).map(pretty_platform)
    df["pid"] = df["Product Id"].where(df["Product Id"].notna(), df["Product Name"]).astype(str)
    parts = df["Category Hierarchy"].map(split_cat)
    df["Category"] = parts.str[0]
    df["Sub Category"] = parts.str[1].fillna(parts.str[0])
    calc = (df["MRP"] - df["Selling Price"]) / df["MRP"] * 100
    calc = calc.where((df["MRP"] > 0) & (df["Selling Price"] > 0))
    df["Discount %"] = calc.clip(0, 100).fillna(df["Discount"].clip(0, 100))
    df["In Stock"] = df["Stock Availability"].map(parse_stock).astype(float)
    df["In Stock %"] = df["In Stock"] * 100
    df["img"] = df["Images Url"].astype(str).str.extract(r"(https?://[^\s|;,\"']+)")[0]
    df["sentiment"] = np.nan
    df["sentiment"] = df["sentiment"].astype(object)
    m = df["review_rating"].notna() | df["review_text"].notna()
    df.loc[m, "sentiment"] = [label_sentiment(r, t) for r, t in zip(df.loc[m, "review_rating"],
                                                                     df.loc[m, "review_text"])]
    return df


@st.cache_data(show_spinner="Loading data...", ttl=3600)
def load_data(file_bytes, name, mtime):
    src = io.BytesIO(file_bytes) if file_bytes is not None else name
    if str(name).lower().endswith(".csv"):
        raw = pd.read_csv(src)
    else:
        raw = pd.read_excel(src, sheet_name=SHEET_NAME)
    return clean(raw)


def split_frames(df):
    prod_cols = [c for c in df.columns if not c.startswith("review_") and c != "sentiment"]
    key = ["Platform", "pid", "Zipcode"]
    hist = (df.sort_values("Scrape Date-Time")
              .drop_duplicates(key + ["scrape_date"], keep="last")[prod_cols].copy())
    latest = hist.sort_values("scrape_date").drop_duplicates(key, keep="last").copy()
    r = df[df["review_text"].notna() | df["review_rating"].notna()].copy()
    fallback = (r["review_author"].astype(str) + r["review_text"].astype(str).str[:50]
                + r["review_date"].astype(str))
    r["_rk"] = r["review_id"].astype(str).where(r["review_id"].notna(), fallback)
    r = r.drop_duplicates(["Platform", "pid", "_rk"])
    r["_txt"] = (r["review_title"].fillna("").astype(str) + " " + r["review_text"].fillna("").astype(str)).str.lower()
    r["rdate"] = r["review_date"].fillna(r["scrape_date"])
    r["_neg"] = (r["sentiment"] == "Negative").astype(float) * 100
    return hist, latest, r


def add_match_key(frame, col):
    base = frame[col].fillna(frame["Product Name"]) if col != "Product Name" else frame["Product Name"]
    frame["match_key"] = base.astype(str).str.lower().str.replace(r"[^a-z0-9]", "", regex=True)
    return frame


def build_comparison(latest):
    p = latest.dropna(subset=["Selling Price"])
    p = p[p["Selling Price"] > 0]
    if p.empty:
        return pd.DataFrame(), pd.DataFrame()
    pv = p.groupby(["match_key", "Platform"])["Selling Price"].min().unstack()
    multi = pv[pv.notna().sum(axis=1) >= 2]
    meta = p.groupby("match_key").agg(Product=("Product Name", "first"), Brand=("Brand", "first"),
                                      Image=("img", "first"))
    return multi, meta


# ============================ TEXT HELPERS ==========================
def tokens(t):
    return re.findall(r"[a-z][a-z']{2,}", t)


def top_terms(texts, n=15, bigram=False):
    c = Counter()
    for t in texts:
        tk = tokens(t)
        if bigram:
            c.update(f"{a} {b}" for a, b in zip(tk, tk[1:])
                     if (a in NEG and b not in STOP) or (a not in STOP and b not in STOP))
        else:
            c.update(w for w in tk if w not in STOP)
    return pd.DataFrame(c.most_common(n), columns=["term", "count"])


def aspect_table(rev):
    rows = []
    for a, kws in ASPECTS.items():
        sub = rev[rev["_txt"].str.contains("|".join(kws), regex=True)]
        if len(sub):
            rows.append({"Aspect": a, "Mentions": len(sub), "Negative %": (sub["sentiment"] == "Negative").mean() * 100})
    return pd.DataFrame(rows)


def show(fig, h=380):
    fig.update_layout(
        height=h, margin=dict(l=10, r=10, t=55, b=10),
        paper_bgcolor="#ffffff", plot_bgcolor="#ffffff", colorway=BLUES,
        font=dict(family="Segoe UI, Inter, sans-serif", color=DARK, size=13),
        title=dict(font=dict(size=16, color=DARK), x=0.02),
        legend=dict(orientation="h", y=-0.18, x=0, title_text=""),
        hoverlabel=dict(bgcolor="white"))
    fig.update_xaxes(showgrid=False, linecolor="#d5deec")
    fig.update_yaxes(gridcolor="#eef2f8", zeroline=False)
    fig.update_traces(textinfo="percent", textfont_color="#ffffff",
                      marker=dict(line=dict(color="#ffffff", width=2)), selector=dict(type="pie"))
    for t in fig.data:
        if t.type == "scatter" and t.mode and "lines" in t.mode:
            t.update(line=dict(width=3))
    st.plotly_chart(fig, use_container_width=True, theme=None)   # theme=None keeps OUR colours



# ============================ LOAD ==================================
uploaded = None
if SHOW_UPLOADER:
    uploaded = st.sidebar.file_uploader("Upload data (xlsx / csv)", type=["xlsx", "xls", "csv"])

if uploaded:                                              # client uploaded a file
    df_all = load_data(uploaded.getvalue(), uploaded.name, 0)
else:                                                     # file path or URL from EXCEL_PATH
    is_url = str(EXCEL_PATH).lower().startswith("http")
    if not is_url and not Path(EXCEL_PATH).exists():
        st.info(f"Put your file at **{EXCEL_PATH}** or upload one from the sidebar.")
        st.stop()
    df_all = load_data(None, EXCEL_PATH, 0 if is_url else Path(EXCEL_PATH).stat().st_mtime)

# hero banner (from the design step)
st.markdown(
    f"<div class='hero'><div><div class='hero-title'>📊 {DASHBOARD_TITLE}</div>"
    f"<div class='hero-sub'>{CLIENT_NAME} &nbsp;•&nbsp; Data up to "
    f"{df_all['scrape_date'].max().strftime('%d %b %Y')} &nbsp;•&nbsp; "
    f"{len(df_all):,} records</div></div><div class='hero-badge'>● Live dashboard</div></div>",
    unsafe_allow_html=True)


# ============================ FILTERS ===============================

st.sidebar.header("Filters")
dmin, dmax = df_all["scrape_date"].min().date(), df_all["scrape_date"].max().date()
rng = st.sidebar.date_input("Scrape date", (dmin, dmax), min_value=dmin, max_value=dmax)
df = df_all
if isinstance(rng, (tuple, list)) and len(rng) == 2:
    df = df[(df["scrape_date"] >= pd.Timestamp(rng[0])) & (df["scrape_date"] <= pd.Timestamp(rng[1]))]
for label, col in [("Platform", "Platform"), ("Brand", "Brand"), ("Category", "Category"),
                   ("Sub category", "Sub Category"), ("Seller", "Seller Name"),
                   ("Pincode / Zipcode", "Zipcode"), ("Country", "Country Code")]:
    sel = st.sidebar.multiselect(label, sorted(df[col].unique()))
    if sel:
        df = df[df[col].isin(sel)]
q = st.sidebar.text_input("Search product name")
if q:
    df = df[df["Product Name"].str.contains(q, case=False, na=False)]
if df.empty:
    st.warning("No data for the selected filters.")
    st.stop()

hist, latest, rev = split_frames(df)
default_key = "Catalog Name" if df["Catalog Name"].notna().mean() > 0.5 else "Product Name"
key_opts = ["Catalog Name", "Product Name", "Product Id"]
key_choice = st.sidebar.selectbox("Match same product across platforms by", key_opts,
                                  index=key_opts.index(default_key))
hist = add_match_key(hist, key_choice)
latest = add_match_key(latest, key_choice)
multi, meta = build_comparison(latest)

cur_mode = latest["Currency"].mode()
CUR = CUR_SYMBOL.get(cur_mode.iloc[0], "") if len(cur_mode) and cur_mode.iloc[0] != "Unknown" else ""
money = lambda v: "-" if pd.isna(v) else f"{CUR}{v:,.0f}"

tabs = st.tabs(["🏠 Overview", "💰 Price Competition", "🏷️ Brands", "🎯 Promotions",
                "📦 Availability", "⭐ Reviews & Sentiment", "🏪 Sellers & Shipping", "🗂️ Data"])
t_over, t_price, t_brand, t_promo, t_avail, t_rev, t_sell, t_data = tabs

# ============================ OVERVIEW ==============================
with t_over:
    c = st.columns(6)
    c[0].metric("Products tracked", f"{latest['pid'].nunique():,}")
    c[1].metric("Platforms", latest["Platform"].nunique())
    c[2].metric("Brands", latest["Brand"].nunique())
    c[3].metric("Avg selling price", money(latest["Selling Price"].mean()))
    c[4].metric("Avg discount", f"{latest['Discount %'].mean():.1f}%" if latest["Discount %"].notna().any() else "-")
    c[5].metric("In-stock rate", f"{latest['In Stock %'].mean():.1f}%" if latest["In Stock %"].notna().any() else "-")
    c = st.columns(4)
    c[0].metric("Avg product rating", f"{latest['Rating'].mean():.2f} ★" if latest["Rating"].notna().any() else "-")
    c[1].metric("Reviews scraped", f"{len(rev):,}")
    c[2].metric("Negative reviews", f"{(rev['sentiment'] == 'Negative').mean() * 100:.1f}%" if len(rev) else "-")
    c[3].metric("Cross-platform products", f"{len(multi):,}")

    # ---- auto insights ----
    st.subheader("💡 Auto insights")
    ins = []
    if len(multi):
        ch = multi.idxmin(axis=1).value_counts()
        ins.append(f"**{ch.index[0]}** is the cheapest platform for **{ch.iloc[0] / len(multi):.0%}** of "
                   f"{len(multi):,} products listed on 2+ platforms.")
    d = latest.groupby("Platform")["Discount %"].mean().dropna()
    if len(d):
        ins.append(f"**{d.idxmax()}** gives the deepest average discount (**{d.max():.1f}%**); "
                   f"**{d.idxmin()}** the lowest ({d.min():.1f}%).")
    s = latest.groupby("Platform")["In Stock"].mean().dropna()
    if len(s):
        ins.append(f"**{s.idxmin()}** has the worst availability: **{(1 - s.min()) * 100:.1f}%** of listings are out of stock.")
    if len(rev):
        at = aspect_table(rev)
        if len(at):
            w = at.sort_values("Negative %", ascending=False).iloc[0]
            ins.append(f"Customers complain most about **{w['Aspect']}** ({w['Negative %']:.0f}% of reviews mentioning it are negative).")
    for i in ins:
        html = re.sub(r"\*\*(.+?)\*\*", r"<b>\1</b>", i)
        st.markdown(f"<div class='insight'>{html}</div>", unsafe_allow_html=True)
    if not ins:
        st.caption("Not enough data for insights yet.")

    c1, c2 = st.columns([3, 2])
    with c1:
        metric = st.selectbox("Trend metric", ["Selling Price", "Discount %", "In Stock %"], key="ov_metric")
        tr = hist.groupby(["scrape_date", "Platform"])[metric].mean().reset_index()
        show(px.line(tr, x="scrape_date", y=metric, color="Platform", markers=True,
                     title=f"{metric} trend by platform"))
    with c2:
        sk = latest.groupby("Platform")["pid"].nunique().reset_index(name="Products")
        show(px.pie(sk, names="Platform", values="Products", hole=.6, title="Catalogue share by platform"))
    c1, c2 = st.columns(2)
    with c1:
        show(px.histogram(latest.dropna(subset=["Discount %"]), x="Discount %", nbins=25, color="Platform",
                          title="Discount distribution"))
    with c2:
        cat = latest.groupby("Category")["pid"].nunique().nlargest(15).reset_index(name="Products")
        show(px.bar(cat, x="Products", y="Category", orientation="h", title="Top categories by SKUs")
             .update_yaxes(autorange="reversed"))

# ============================ PRICE COMPETITION =====================
with t_price:
    if multi.empty:
        st.info("Cross-platform comparison needs the same product (see 'Match same product by' in the sidebar) "
                "on at least two platforms.")
    else:
        platforms = list(multi.columns)
        c1, c2, c3 = st.columns(3)
        ref = c1.selectbox("Our platform (reference)", platforms)
        tol = c2.slider("'At market' tolerance ± %", 0, 10, 2)
        opp = c3.slider("Opportunity threshold %", 3, 30, 5)
        others = [p for p in platforms if p != ref]
        sub = multi[multi[ref].notna()].copy()
        sub["Competitor Min"] = sub[others].min(axis=1)
        sub["Competitor Avg"] = sub[others].mean(axis=1)
        sub = sub[sub["Competitor Avg"].notna()]
        sub["Index %"] = (sub[ref] / sub["Competitor Avg"] - 1) * 100
        sub["Gap vs Cheapest %"] = (sub[ref] / sub["Competitor Min"] - 1) * 100
        sub["Position"] = np.select([sub["Index %"] < -tol, sub["Index %"] > tol],
                                    ["Below Market", "Above Market"], "At Market")
        sub = sub.join(meta)

        k = st.columns(4)
        k[0].metric("Products compared", f"{len(sub):,}")
        k[1].metric("Competitors monitored", len(others))
        k[2].metric("⚠️ Overpriced (losing sales)", int((sub["Index %"] > opp).sum()))
        k[3].metric("💡 Room to raise price", int((sub["Index %"] < -opp).sum()))

        c1, c2, c3 = st.columns(3)
        with c1:
            pc = sub["Position"].value_counts().reset_index()
            pc.columns = ["Position", "Products"]
            show(px.pie(pc, names="Position", values="Products", hole=.6, color="Position",
                        color_discrete_map=POS_COLORS, title=f"Price position of {ref}"))
        with c2:
            cm = multi.idxmin(axis=1).value_counts().reset_index()
            cm.columns = ["Platform", "Times cheapest"]
            show(px.bar(cm, x="Platform", y="Times cheapest", title="Who is cheapest most often"))
        with c3:
            prem = ((multi.div(multi.min(axis=1), axis=0) - 1) * 100).mean().reset_index()
            prem.columns = ["Platform", "Avg premium over cheapest %"]
            show(px.bar(prem, x="Platform", y="Avg premium over cheapest %", title="Avg premium vs cheapest price"))

        st.subheader("Retail price comparison")
        view = st.radio("Show", ["All", "Above Market", "At Market", "Below Market"], horizontal=True)
        tbl = sub if view == "All" else sub[sub["Position"] == view]
        tbl = tbl.sort_values("Index %", ascending=False).reset_index(drop=True)
        cols = ["Image", "Product", "Brand", ref] + others + ["Competitor Min", "Gap vs Cheapest %", "Index %", "Position"]
        cfg = {"Image": st.column_config.ImageColumn("Image", width="small"),
               "Gap vs Cheapest %": st.column_config.NumberColumn(format="%.1f%%"),
               "Index %": st.column_config.NumberColumn("Index vs avg", format="%.1f%%")}
        st.dataframe(tbl[cols], column_config=cfg, hide_index=True, use_container_width=True, height=420)
        st.download_button("⬇️ Download comparison (CSV)", tbl[cols].drop(columns="Image").to_csv(index=False),
                           "price_comparison.csv")

        st.subheader("Competitive price trend")
        kk = st.selectbox("Product", multi.index.tolist(), format_func=lambda x: str(meta.loc[x, "Product"])[:100])
        t = hist[hist["match_key"] == kk].groupby(["scrape_date", "Platform"])["Selling Price"].min().reset_index()
        show(px.line(t, x="scrape_date", y="Selling Price", color="Platform", markers=True))

    st.subheader("Price changes (first vs latest scrape)")
    h = hist.dropna(subset=["Selling Price"]).sort_values("scrape_date").copy()
    gk = ["Platform", "pid", "Zipcode"]
    h["_chg"] = h.groupby(gk)["Selling Price"].diff().fillna(0).ne(0).astype(int)
    chg = h.groupby(gk).agg(Product=("Product Name", "last"), Brand=("Brand", "last"),
                            First=("Selling Price", "first"), Latest=("Selling Price", "last"),
                            Changes=("_chg", "sum"), Snapshots=("scrape_date", "nunique")).reset_index()
    chg = chg[chg["Snapshots"] > 1]
    if chg.empty:
        st.caption("Need more than one scrape date to detect price changes.")
    else:
        chg["Change %"] = (chg["Latest"] / chg["First"] - 1) * 100
        a, b = st.columns(2)
        cc = {"Change %": st.column_config.NumberColumn(format="%.1f%%")}
        a.markdown("**🔻 Biggest price drops**")
        a.dataframe(chg.nsmallest(15, "Change %")[["Platform", "Product", "Brand", "First", "Latest", "Change %"]],
                    hide_index=True, column_config=cc, use_container_width=True)
        b.markdown("**🔺 Biggest price hikes**")
        b.dataframe(chg.nlargest(15, "Change %")[["Platform", "Product", "Brand", "First", "Latest", "Change %"]],
                    hide_index=True, column_config=cc, use_container_width=True)

# ============================ BRANDS ================================
with t_brand:
    bt = latest.groupby("Brand").agg(SKUs=("pid", "nunique"), Avg_Price=("Selling Price", "mean"),
                                     Avg_MRP=("MRP", "mean"), Avg_Discount=("Discount %", "mean"),
                                     In_Stock=("In Stock %", "mean"), Avg_Rating=("Rating", "mean"),
                                     Reviews=("Reviews", "sum"), Platforms=("Platform", "nunique")).reset_index()
    bt = bt.sort_values("SKUs", ascending=False)
    c1, c2 = st.columns(2)
    with c1:
        show(px.bar(bt.head(15), x="SKUs", y="Brand", orientation="h", title="Top brands by SKU count")
             .update_yaxes(autorange="reversed"))
    with c2:
        sc = bt.dropna(subset=["Avg_Price", "Avg_Rating"]).head(40)
        if len(sc):
            show(px.scatter(sc, x="Avg_Price", y="Avg_Rating", size="SKUs", color="Avg_Discount",
                            hover_name="Brand", color_continuous_scale="Blues",
                            title="Price vs rating (bubble = SKUs, colour = discount)"))
    st.dataframe(bt.round(2), hide_index=True, use_container_width=True, height=300,
                 column_config={"Avg_Discount": st.column_config.NumberColumn("Avg Discount %", format="%.1f"),
                                "In_Stock": st.column_config.NumberColumn("In-stock %", format="%.1f")})

    st.subheader("Brand deep-dive")
    fb = st.selectbox("Focus brand", bt["Brand"].tolist())
    mine, rest = latest[latest["Brand"] == fb], latest[latest["Brand"] != fb]
    k = st.columns(4)
    k[0].metric("SKUs", mine["pid"].nunique())
    k[1].metric("Avg price", money(mine["Selling Price"].mean()),
                f"{(mine['Selling Price'].mean() / rest['Selling Price'].mean() - 1) * 100:+.1f}% vs other brands"
                if rest["Selling Price"].notna().any() and mine["Selling Price"].notna().any() else None)
    k[2].metric("Avg discount", f"{mine['Discount %'].mean():.1f}%",
                f"{mine['Discount %'].mean() - rest['Discount %'].mean():+.1f} pts vs others"
                if rest["Discount %"].notna().any() and mine["Discount %"].notna().any() else None)
    k[3].metric("In-stock", f"{mine['In Stock %'].mean():.1f}%")
    c1, c2 = st.columns(2)
    with c1:
        pp = mine.groupby("Platform")["Selling Price"].mean().reset_index()
        show(px.bar(pp, x="Platform", y="Selling Price", title=f"{fb}: avg price by platform"), 320)
    with c2:
        if len(rev):
            bs = rev[rev["Brand"] == fb]["sentiment"].value_counts().reset_index()
            bs.columns = ["Sentiment", "Reviews"]
            if len(bs):
                show(px.pie(bs, names="Sentiment", values="Reviews", hole=.6, color="Sentiment",
                            color_discrete_map=SENT_COLORS, title=f"{fb}: review sentiment"), 320)
    st.dataframe(mine[["img", "Platform", "Product Name", "Selling Price", "MRP", "Discount %", "In Stock", "Rating"]]
                 .rename(columns={"img": "Image"}), hide_index=True, use_container_width=True,
                 column_config={"Image": st.column_config.ImageColumn(),
                                "Discount %": st.column_config.NumberColumn(format="%.1f")})

# ============================ PROMOTIONS ============================
with t_promo:
    thr = st.slider("Show deals with discount ≥ %", 5, 90, 30)
    deals = latest[latest["Discount %"] >= thr]
    k = st.columns(3)
    k[0].metric("Active deals", f"{len(deals):,}")
    k[1].metric("Share of catalogue on deal", f"{len(deals) / max(len(latest), 1) * 100:.1f}%")
    k[2].metric("Deepest discount", f"{latest['Discount %'].max():.0f}%" if latest["Discount %"].notna().any() else "-")
    c1, c2 = st.columns(2)
    with c1:
        dd = deals.groupby("Platform")["pid"].nunique().reset_index(name="Deals")
        if len(dd):
            show(px.bar(dd, x="Platform", y="Deals", title="Deals by platform"))
    with c2:
        hm = latest.pivot_table(index="Category", columns="Platform", values="Discount %", aggfunc="mean")
        hm = hm.loc[hm.notna().sum(axis=1).sort_values(ascending=False).index[:15]] if len(hm) else hm
        if hm.size:
            show(px.imshow(hm, aspect="auto", text_auto=".0f", color_continuous_scale="Blues",
                           title="Avg discount % (category × platform)"))
    st.dataframe(deals.sort_values("Discount %", ascending=False).head(200)[
        ["img", "Platform", "Product Name", "Brand", "MRP", "Selling Price", "Discount %"]]
        .rename(columns={"img": "Image"}), hide_index=True, use_container_width=True,
        column_config={"Image": st.column_config.ImageColumn(),
                       "Discount %": st.column_config.NumberColumn(format="%.0f%%")})

# ============================ AVAILABILITY ==========================
with t_avail:
    if latest["In Stock"].notna().any():
        k = st.columns(3)
        k[0].metric("In-stock rate", f"{latest['In Stock %'].mean():.1f}%")
        k[1].metric("Out-of-stock listings", f"{int((latest['In Stock'] == 0).sum()):,}")
        k[2].metric("Fully OOS products", f"{int((latest.groupby('match_key')['In Stock'].max() == 0).sum()):,}")
        c1, c2 = st.columns(2)
        with c1:
            a = latest.groupby("Platform")["In Stock %"].mean().reset_index()
            show(px.bar(a, x="Platform", y="In Stock %", title="Availability by platform"))
        with c2:
            b = latest.groupby("Brand").agg(oos=("In Stock", lambda s: (1 - s.mean()) * 100),
                                            n=("pid", "nunique")).reset_index()
            b = b[b["n"] >= 3].nlargest(15, "oos")
            show(px.bar(b, x="oos", y="Brand", orientation="h", title="Brands with highest out-of-stock % (≥3 SKUs)")
                 .update_yaxes(autorange="reversed"))
        topz = latest["Zipcode"].value_counts().head(30).index
        pz = latest[latest["Zipcode"].isin(topz)].pivot_table(index="Zipcode", columns="Platform",
                                                              values="In Stock", aggfunc="mean")
        if pz.size and latest["Zipcode"].nunique() > 1:
            show(px.imshow((1 - pz) * 100, aspect="auto", text_auto=".0f", color_continuous_scale="Blues",
                           title="Out-of-stock % by pincode × platform"), 480)
        st.markdown("**Out-of-stock products**")
        st.dataframe(latest[latest["In Stock"] == 0][["img", "Platform", "Zipcode", "Product Name", "Brand", "Selling Price"]]
                     .rename(columns={"img": "Image"}).head(500), hide_index=True, use_container_width=True,
                     column_config={"Image": st.column_config.ImageColumn()})
    else:
        st.info("Stock Availability column has no recognisable values (expected e.g. 'In Stock' / 'Out of Stock').")

# ============================ REVIEWS ===============================
with t_rev:
    if rev.empty:
        st.info("No review data in the selected filters.")
    else:
        k = st.columns(5)
        k[0].metric("Reviews", f"{len(rev):,}")
        k[1].metric("Avg review rating", f"{rev['review_rating'].mean():.2f} ★" if rev["review_rating"].notna().any() else "-")
        k[2].metric("Positive", f"{(rev['sentiment'] == 'Positive').mean() * 100:.1f}%")
        k[3].metric("Negative", f"{(rev['sentiment'] == 'Negative').mean() * 100:.1f}%")
        cb = rev["review_certified_buyer"].astype(str).str.lower().isin(["true", "yes", "1", "y", "1.0"])
        k[4].metric("Certified buyers", f"{cb.mean() * 100:.1f}%")

        c1, c2, c3 = st.columns(3)
        with c1:
            sv = rev["sentiment"].value_counts().reset_index()
            sv.columns = ["Sentiment", "Reviews"]
            show(px.pie(sv, names="Sentiment", values="Reviews", hole=.6, color="Sentiment",
                        color_discrete_map=SENT_COLORS, title="Reviews classification"))
        with c2:
            rd = rev["review_rating"].round().value_counts().sort_index().reset_index()
            rd.columns = ["Stars", "Reviews"]
            show(px.bar(rd, x="Stars", y="Reviews", title="Rating distribution"))
        with c3:
            r2 = rev.assign(Month=rev["rdate"].dt.to_period("M").dt.to_timestamp())
            mt = r2.groupby(["Month", "sentiment"]).size().reset_index(name="Reviews")
            show(px.line(mt, x="Month", y="Reviews", color="sentiment", color_discrete_map=SENT_COLORS,
                         markers=True, title="Reviews over time"))

        st.subheader("What customers talk about")
        c1, c2 = st.columns(2)
        with c1:
            at = aspect_table(rev)
            if len(at):
                show(px.bar(at.sort_values("Negative %"), x="Negative %", y="Aspect", orientation="h",
                            color="Mentions", color_continuous_scale="Blues",
                            title="Aspect analysis: % negative when mentioned"))
        with c2:
            mode = st.radio("Words from", ["Negative", "Positive", "Neutral"], horizontal=True)
            txt = rev.loc[rev["sentiment"] == mode, "_txt"]
            if HAS_WC and len(txt):
                f = top_terms(txt, 80)
                if len(f):
                    img = WordCloud(width=800, height=380, background_color="white", colormap="Blues"
                                    ).generate_from_frequencies(dict(zip(f["term"], f["count"]))).to_array()
                    st.image(img, use_container_width=True)
            elif len(txt):
                show(px.bar(top_terms(txt, 15).iloc[::-1], x="count", y="term", orientation="h"))
        c1, c2 = st.columns(2)
        with c1:
            tw = top_terms(rev.loc[rev["sentiment"] == "Negative", "_txt"], 15, bigram=True)
            if len(tw):
                show(px.bar(tw.iloc[::-1], x="count", y="term", orientation="h", title="Top complaint phrases"))
        with c2:
            tw = top_terms(rev.loc[rev["sentiment"] == "Positive", "_txt"], 15, bigram=True)
            if len(tw):
                show(px.bar(tw.iloc[::-1], x="count", y="term", orientation="h", title="Top praise phrases"))

        st.subheader("Product & brand leaderboard")
        minr = st.slider("Minimum reviews", 1, 100, 5)
        pl = rev.groupby(["Platform", "pid"]).agg(Product=("Product Name", "first"), Brand=("Brand", "first"),
                                                  Reviews=("sentiment", "size"), Avg_Rating=("review_rating", "mean"),
                                                  Negative_pct=("_neg", "mean")).reset_index()
        pl = pl[pl["Reviews"] >= minr]
        a, b = st.columns(2)
        pc = {"Avg_Rating": st.column_config.NumberColumn(format="%.2f"),
              "Negative_pct": st.column_config.NumberColumn("Negative %", format="%.1f")}
        a.markdown("**⚠️ Worst-rated products**")
        a.dataframe(pl.nsmallest(15, "Avg_Rating").drop(columns="pid"), hide_index=True, column_config=pc,
                    use_container_width=True)
        b.markdown("**🏆 Best-rated products**")
        b.dataframe(pl.nlargest(15, "Avg_Rating").drop(columns="pid"), hide_index=True, column_config=pc,
                    use_container_width=True)
        bs = rev.groupby(["Brand", "sentiment"]).size().reset_index(name="Reviews")
        topb = rev["Brand"].value_counts().head(15).index
        show(px.bar(bs[bs["Brand"].isin(topb)], x="Brand", y="Reviews", color="sentiment", barmode="stack",
                    color_discrete_map=SENT_COLORS, title="Brand-wise sentiment (top 15 by reviews)"))
        st.markdown("**Most helpful negative reviews**")
        st.dataframe(rev[rev["sentiment"] == "Negative"].sort_values("review_helpful_count", ascending=False)
                     .head(15)[["Platform", "Product Name", "review_rating", "review_title", "review_text",
                                "review_helpful_count"]], hide_index=True, use_container_width=True)

# ============================ SELLERS & SHIPPING ====================
with t_sell:
    if (latest["Seller Name"] != "Unknown").any():
        sl = latest.groupby(["Platform", "Seller Name"]).agg(SKUs=("pid", "nunique"), Avg_Price=("Selling Price", "mean"),
                                                             Avg_Discount=("Discount %", "mean"),
                                                             In_Stock=("In Stock %", "mean")).reset_index()
        c1, c2 = st.columns(2)
        with c1:
            show(px.bar(sl.nlargest(15, "SKUs"), x="SKUs", y="Seller Name", color="Platform", orientation="h",
                        title="Top sellers by SKUs").update_yaxes(autorange="reversed"))
        with c2:
            sc = latest.groupby("Platform")["Seller Name"].nunique().reset_index(name="Sellers")
            show(px.bar(sc, x="Platform", y="Sellers", title="Number of sellers per platform"))
        st.dataframe(sl.sort_values("SKUs", ascending=False).round(2), hide_index=True, use_container_width=True)
    else:
        st.info("No seller information available.")
    if latest["Shipping Cost"].notna().any():
        sh = latest.groupby("Platform")["Shipping Cost"].agg(Avg_Shipping="mean",
                                                            Free_Shipping_pct=lambda s: (s.fillna(-1) == 0).mean() * 100
                                                            ).reset_index()
        show(px.bar(sh, x="Platform", y="Avg_Shipping", title="Average shipping cost"), 300)

# ============================ DATA ==================================
with t_data:
    st.caption("Latest snapshot per product / platform / pincode (after filters).")
    cols = ["img", "Platform", "Product Name", "Brand", "Category", "Selling Price", "MRP", "Discount %",
            "In Stock", "Rating", "Reviews", "Seller Name", "Zipcode", "scrape_date", "Product Url"]
    st.dataframe(latest[cols].rename(columns={"img": "Image"}), hide_index=True, use_container_width=True, height=520,
                 column_config={"Image": st.column_config.ImageColumn(),
                                "Product Url": st.column_config.LinkColumn("Link"),
                                "Discount %": st.column_config.NumberColumn(format="%.1f")})
    c1, c2 = st.columns(2)
    c1.download_button("⬇️ Products (CSV)", latest[cols].to_csv(index=False), "products.csv")
    if len(rev):
        c2.download_button("⬇️ Reviews (CSV)", rev.drop(columns=["_txt"]).to_csv(index=False), "reviews.csv")