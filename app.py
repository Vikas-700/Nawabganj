"""
Nawabganj Vidhansabha Dashboard  (Vidhan Sabha 121)
Run:  streamlit run app.py
Needs: pip install streamlit pandas numpy plotly openpyxl fpdf2 uharfbuzz
Keep  Nawabganj_121.xlsx  and  pdf_export.py  in the same folder as this file.

Tab 1 = Constituency Overview (whole Vidhan Sabha together)
Tab 2 = Gram Panchayat / Village Detail (villages shown as a table, PDF download)
"""
import os
import re

import numpy as np
import pandas as pd
import plotly.express as px
import streamlit as st

EXCEL_FILE = "Nawabganj_121.xlsx"
PARTIES = ["BJP", "SP", "BSP", "NOTA"]
PARTY_COLORS = {"BJP": "#FF9933", "SP": "#E4002B", "BSP": "#1F4E9E", "NOTA": "#8C8C8C"}
ICONS = {"BJP": "🪷", "SP": "🚲", "BSP": "🐘", "NOTA": "🚫"}
GENDER_COLORS = {"पुरुष": "#1F77B4", "महिला": "#E377C2"}
# Hindu = saffron, Muslim = green everywhere in the dashboard
REL_COLORS = {"Hindu": "#FF9933", "Muslim": "#138808", "Other": "#7F7F7F", "Unknown": "#BDBDBD"}

st.set_page_config(page_title="Nawabganj Vidhansabha Dashboard", page_icon="🗳️", layout="wide")

# ----------------------------------------------------------------------------
# Style
# ----------------------------------------------------------------------------
st.markdown(
    """
    <style>
    html, body, [class*="st-"], .stMarkdown p { font-size: 17px; }
    h1 { font-size: 2.3rem !important; }
    h2 { font-size: 1.7rem !important; margin-top: 1rem; }
    h3 { font-size: 1.35rem !important; margin-top: 1rem; }
    .block-container { padding-top: 1.5rem; }
    .stSelectbox label p, .stMultiSelect label p { font-size: 1.05rem; font-weight: 600; }
    table { width: 100%; }
    table th { font-size: 1.05rem !important; background: #FFF1E0 !important; }
    table td { font-size: 1rem !important; }
    .banner { background: linear-gradient(90deg,#FF9933 0%,#FFFFFF 50%,#138808 100%);
              border-radius:12px; padding:14px 22px; margin-bottom:12px; text-align:center;
              border:1px solid #ddd; }
    .banner h1 { margin:0; padding:0; color:#1a1a1a; }
    .banner p { margin:2px 0 0 0; font-size:1.05rem; color:#333; }
    .card { background:#FFFFFF; border:1px solid #e3e3e3; border-top:4px solid #FF9933;
            border-radius:10px; padding:10px 6px; text-align:center;
            box-shadow:0 2px 5px rgba(0,0,0,.06); }
    .card .ic { font-size:1.6rem; line-height:1.1; }
    .card .vl { font-size:1.7rem; font-weight:700; color:#222; }
    .card .lb { font-size:.95rem; color:#555; }
    .card .sb { font-size:.9rem; color:#B35C00; }
    .infobox { background:#F7F7F7; border-left:6px solid #FF9933; padding:10px 16px;
               border-radius:6px; margin-bottom:8px; font-size:1.05rem; color:#222; }
    .infobox b { color:#B35C00; }
    .note { color:#666; font-size:.9rem; margin:-6px 0 8px 0; }
    </style>
    """,
    unsafe_allow_html=True,
)

# ----------------------------------------------------------------------------
# Loading
# ----------------------------------------------------------------------------
def norm(s):
    return re.sub(r"[^a-z0-9\u0900-\u097f]", "", str(s).lower())


SCHEMAS = {
    "gp": {
        "gp_id": ["gpid"], "gram_panchayat": ["grampanchayat"], "block": ["block"],
        "behavior": ["bihavior", "behavior", "behaviour"],
        "problem": ["मुख्यसमस्या", "mainproblem", "problem"],
        "remark": ["विशेषटिप्पणी", "remark"],
        "present_situation": ["presentsituation"], "sc_toward": ["sctoward", "sctoword"],
        "executive": ["surveyexecutive", "survyexecutive", "surveyexec", "survyexec"],
        "survey_date": ["surveydate", "survydate"],
    },
    "village": {"village_id": ["villageid"], "gp_id": ["gpid"], "village_name": ["villagename"]},
    "booth": {
        "booth_id": ["boothid", "bothid"], "village_id": ["villageid"],
        "booth_no_old": ["boothnoold", "bothnoold"], "booth_no_new": ["boothnonew", "bothnonew"],
        "female_voters": ["femalevoters"], "male_voters": ["malevoters"],
        "total_voters": ["totalvoters"], "booth_condition": ["bothcond", "boothcond"],
    },
    "election": {
        "booth_id": ["boothid", "bothid"], "BJP": ["bjpvotes", "bjp"], "SP": ["spvotes", "sp"],
        "BSP": ["bspvotes", "bsp"], "NOTA": ["notavote", "nota"],
    },
    "caste": {
        "village_id": ["villageid"], "religion": ["religion"],
        "caste_name": ["castename"], "voters": ["voters"],
    },
    "person": {
        "village_id": ["villageid"], "name": ["name"], "role": ["role"], "mobile": ["mobile"],
        "party": ["politicalaffili", "party"], "caste": ["cast", "caste"], "like": ["like"],
    },
}
SHEET_KEYWORD = {"gp": "gram", "village": "village", "booth": "booth",
                 "election": "election", "caste": "caste", "person": "influen"}


def standardize(df, schema):
    df = df.copy()
    df.columns = [str(c) for c in df.columns]
    ren = {}
    for canon, aliases in schema.items():
        for c in df.columns:
            if c in ren:
                continue
            n = norm(c)
            if any(n == a or n.startswith(a) for a in aliases):
                ren[c] = canon
                break
    df = df.rename(columns=ren)
    for canon in schema:
        if canon not in df.columns:
            df[canon] = np.nan
    return df[list(schema)]


def txt(s):
    return s.astype("string").str.strip().replace({"": pd.NA, "nan": pd.NA})


def norm_rel(x):
    s = str(x).strip().lower()
    if s in ("", "nan", "<na>", "none", "unknown"):
        return "Unknown"
    if "hindu" in s or "हिन्दू" in s or "हिंदू" in s:
        return "Hindu"
    if "muslim" in s or "islam" in s or "मुस्लिम" in s or "मुसलमान" in s:
        return "Muslim"
    return str(x).strip().title()


@st.cache_data(show_spinner="Data load ho raha hai...")
def load(path, mtime):
    raw = pd.read_excel(path, sheet_name=None, dtype=object)
    d = {}
    for key, kw in SHEET_KEYWORD.items():
        name = next((s for s in raw if kw in s.lower()), None)
        df = standardize(raw[name], SCHEMAS[key]) if name else pd.DataFrame(columns=list(SCHEMAS[key]))
        for c in df.columns:
            if df[c].dtype == object:
                df[c] = txt(df[c])
        d[key] = df

    gp = d["gp"].dropna(subset=["gp_id", "gram_panchayat"]).copy()
    gp["survey_date"] = pd.to_datetime(gp["survey_date"].astype("object"), dayfirst=True, errors="coerce")
    d["gp"] = gp

    d["village"] = d["village"].dropna(subset=["village_id"]).drop_duplicates("village_id").copy()

    b = d["booth"].dropna(subset=["booth_id"]).copy()
    for c in ["booth_no_old", "booth_no_new", "female_voters", "male_voters", "total_voters"]:
        b[c] = pd.to_numeric(b[c], errors="coerce")
    b["total_voters"] = b["total_voters"].fillna(b["male_voters"] + b["female_voters"])
    d["booth"] = b.dropna(subset=["total_voters"])

    e = d["election"].dropna(subset=["booth_id"]).copy()
    for p in PARTIES:
        e[p] = pd.to_numeric(e[p], errors="coerce")
    e = e[e[PARTIES].sum(axis=1) > 0].copy()  # all-zero rows = result not entered
    d["election"] = e

    c = d["caste"].dropna(subset=["village_id"]).copy()
    c["voters"] = pd.to_numeric(c["voters"], errors="coerce").fillna(0)
    c["caste_name"] = c["caste_name"].str.title().fillna("Unknown")
    c["religion"] = c["religion"].map(norm_rel)
    d["caste"] = c

    p = d["person"].dropna(subset=["name"]).copy()
    p["mobile"] = p["mobile"].astype("string").str.replace(r"\.0$", "", regex=True)
    d["person"] = p
    return d


# ----------------------------------------------------------------------------
# UI helpers
# ----------------------------------------------------------------------------
def chart(fig, height=290):
    fig.update_layout(font_size=13, title_font_size=16, legend_font_size=12, height=height,
                      margin=dict(l=10, r=10, t=45, b=10))
    try:
        st.plotly_chart(fig, width="stretch")
    except TypeError:
        st.plotly_chart(fig, use_container_width=True)


def tbl(df):
    df = df.fillna("-").reset_index(drop=True)
    try:
        st.table(df.style.hide(axis="index"))
    except Exception:
        st.table(df)


def grid(df, height=380):
    """Scrollable, sortable table (better for long lists)."""
    try:
        st.dataframe(df, hide_index=True, width="stretch", height=height)
    except TypeError:
        st.dataframe(df, hide_index=True, use_container_width=True, height=height)


def download(df, name):
    st.download_button("⬇️ Excel/CSV download", df.to_csv(index=False).encode("utf-8-sig"),
                       file_name=name, mime="text/csv")


def cards(items):
    cols = st.columns(len(items))
    for col, it in zip(cols, items):
        icon, label, value = it[:3]
        sub = it[3] if len(it) > 3 else ""
        color = it[4] if len(it) > 4 else "#FF9933"
        col.markdown(
            f'<div class="card" style="border-top-color:{color}"><div class="ic">{icon}</div><div class="vl">{value}</div>'
            f'<div class="lb">{label}</div><div class="sb">{sub}</div></div>',
            unsafe_allow_html=True,
        )


def info(label, value):
    value = "-" if value is None or (isinstance(value, float) and np.isnan(value)) or pd.isna(value) else value
    st.markdown(f'<div class="infobox"><b>{label}:</b> {value}</div>', unsafe_allow_html=True)


def fmt(n):
    return f"{int(n):,}"


PLACEHOLDERS = ("Block mapped nahi hai", "GP mapped nahi hai")


def _nz_unique(s):
    s = pd.to_numeric(s, errors="coerce")
    return int(s[s > 0].nunique())


def n_booths(df):
    """Booth count = number of different NON-ZERO values in the New Booth No. column."""
    if df is None or df.empty or "booth_no_new" not in df.columns:
        return 0
    s = pd.to_numeric(df["booth_no_new"], errors="coerce")
    return int(s[s > 0].nunique())



def religion_cards(Cc):
    rt = Cc.groupby("religion")["voters"].sum()
    tot = rt.sum()
    h, m = int(rt.get("Hindu", 0)), int(rt.get("Muslim", 0))
    o = int(tot - h - m)

    def pc(x):
        return f"{x / tot * 100:.1f}%" if tot else ""

    cards([("🟠", "हिन्दू वोटर", fmt(h), pc(h), REL_COLORS["Hindu"]),
           ("🟢", "मुस्लिम वोटर", fmt(m), pc(m), REL_COLORS["Muslim"]),
           ("⚪", "अन्य", fmt(o), pc(o), REL_COLORS["Other"]),
           ("📋", "जाति data में कुल वोटर", fmt(tot), "", "#1F4E9E")])


def summary_table(vm, Bs, Es, Cc, drop_empty=False):
    # one row per village: voters, Hindu/Muslim, 2022 votes, lead party
    vb = Bs.groupby("village_id").agg(booths=("booth_no_new", _nz_unique), male=("male_voters", "sum"),
                                      female=("female_voters", "sum"),
                                      total=("total_voters", "sum")).reset_index()
    ve = Es.groupby("village_id")[PARTIES].sum().reset_index()
    if Cc.empty:
        vr = pd.DataFrame(columns=["village_id", "Hindu", "Muslim", "Other"])
    else:
        g = Cc.assign(rg=Cc["religion"].map(lambda r: r if r in ("Hindu", "Muslim") else "Other"))
        vr = (g.groupby(["village_id", "rg"])["voters"].sum().unstack(fill_value=0)
              .reindex(columns=["Hindu", "Muslim", "Other"], fill_value=0).reset_index())
    s = (vm.merge(vb, on="village_id", how="left").merge(ve, on="village_id", how="left")
         .merge(vr, on="village_id", how="left"))
    num = ["booths", "male", "female", "total"] + PARTIES + ["Hindu", "Muslim", "Other"]
    s[num] = s[num].apply(pd.to_numeric, errors="coerce").fillna(0).astype(int)
    has = s[PARTIES].sum(axis=1) > 0
    s["Lead"] = "-"
    if has.any():
        s.loc[has, "Lead"] = s.loc[has, PARTIES].idxmax(axis=1)
    if drop_empty:  # data is often entered only under the main village / GP name
        s = s[(s["booths"] > 0) | ((s["Hindu"] + s["Muslim"] + s["Other"]) > 0)]
    s = s.sort_values("total", ascending=False).drop(columns="village_id")
    s = s.rename(columns={"village_name": "गाँव", "gram_panchayat": "ग्राम पंचायत", "block": "ब्लॉक",
                          "booths": "बूथ", "male": "पुरुष", "female": "महिला", "total": "कुल वोटर",
                          "Hindu": "🟠 हिन्दू", "Muslim": "🟢 मुस्लिम", "Other": "⚪ अन्य"})
    return s[["गाँव", "ग्राम पंचायत", "ब्लॉक", "बूथ", "पुरुष", "महिला", "कुल वोटर",
              "🟠 हिन्दू", "🟢 मुस्लिम", "⚪ अन्य"] + PARTIES + ["Lead"]]


# ----------------------------------------------------------------------------
# Data
# ----------------------------------------------------------------------------
here = os.path.dirname(os.path.abspath(__file__))
path = next((p for p in [os.path.join(here, EXCEL_FILE), EXCEL_FILE] if os.path.exists(p)), None)
logo = next((p for p in [os.path.join(here, "logo.png"), "logo.png"] if os.path.exists(p)), None)
BANNER = ('<div class="banner"><h1>🗳️ Nawabganj Vidhansabha Dashboard</h1>'
          '<p>विधानसभा 121 – नवाबगंज | पूरी विधानसभा की जानकारी</p></div>')
if logo:
    lc, tc = st.columns([1, 6])
    lc.image(logo, width=90)
    tc.markdown(BANNER, unsafe_allow_html=True)
else:
    st.markdown(BANNER, unsafe_allow_html=True)

if path is None:
    st.error(f"`{EXCEL_FILE}` file nahi mili. Ise `app.py` ke saath same folder me rakhein.")
    st.stop()

D = load(path, os.path.getmtime(path))
gp, village, booth, election, caste, person = (D[k] for k in ["gp", "village", "booth", "election", "caste", "person"])

vfull = village.merge(gp, on="gp_id", how="left")
vfull["mapped"] = vfull["gram_panchayat"].notna()  # village is linked to a named Gram Panchayat
vfull["gram_panchayat"] = vfull["gram_panchayat"].fillna("GP mapped nahi hai")
vfull["block"] = vfull["block"].fillna("Block mapped nahi hai")
vfull["village_name"] = vfull["village_name"].fillna(vfull["village_id"])

tab_over, tab_vill = st.tabs(["🏛️ पूरी विधानसभा (Overview)", "🏡 गाँव की जानकारी (Village Detail)"])

# ============================================================================
# TAB 1 : CONSTITUENCY OVERVIEW
# ============================================================================
with tab_over:
    # ---------------- Filters ----------------
    f1, f2, f3 = st.columns(3)
    blocks = f1.multiselect("🏢 ब्लॉक (खाली = सभी)", sorted(vfull["block"].unique()))
    vs = vfull[vfull["block"].isin(blocks)] if blocks else vfull
    gps = f2.multiselect("🏘️ ग्राम पंचायत (खाली = सभी)", sorted(vs["gram_panchayat"].unique()))
    vs = vs[vs["gram_panchayat"].isin(gps)] if gps else vs
    religions = ["सभी"] + sorted(caste["religion"].unique())
    rel = f3.selectbox("🕌 धर्म (Religion)", religions)

    ids = set(vs["village_id"])
    vmeta = vs[["village_id", "village_name", "gram_panchayat", "block"]]

    Bs = booth[booth["village_id"].isin(ids)]
    Es = Bs.merge(election, on="booth_id", how="inner")
    Call = caste[caste["village_id"].isin(ids)]  # all religions (for Hindu/Muslim cards)
    Cs = Call
    if rel != "सभी":
        Cs = Cs[Cs["religion"] == rel]
    Cs = Cs.merge(vmeta, on="village_id", how="left")

    # ---------------- KPI cards ----------------
    st.markdown("### 📊 एक नज़र में (At a glance)")
    male, female, total = (int(Bs[c].sum()) for c in ["male_voters", "female_voters", "total_voters"])
    mp = vs[vs["mapped"]]  # only villages linked to a Gram Panchayat are counted
    cards([
        ("🏢", "ब्लॉक", mp.loc[~mp["block"].isin(PLACEHOLDERS), "block"].nunique()),
        ("🏘️", "ग्राम पंचायत", mp["gram_panchayat"].nunique()),
        ("🏡", "गाँव", len(mp)),
        ("🏫", "कुल बूथ", fmt(n_booths(Bs))),
        ("🧑‍🤝‍🧑", "कुल वोटर", fmt(total)),
        ("👨", "पुरुष", fmt(male), f"{male / total * 100:.1f}%" if total else ""),
        ("👩", "महिला", fmt(female), f"{female / total * 100:.1f}%" if total else ""),
    ])

    _bn = pd.to_numeric(Bs["booth_no_new"], errors="coerce")
    st.caption(f"ℹ️ गिनती: सिर्फ GP से जुड़े गाँव गिने गए ({int((~vs['mapped']).sum())} गाँव का GP_ID खाली है – शामिल नहीं). "
               f"बूथ = New Booth No. के अलग-अलग non-zero नंबर | Booth rows: {len(Bs)}, "
               f"New No. 0/खाली: {int((_bn.fillna(0) <= 0).sum())}, दोहराए नंबर: {int(_bn[_bn > 0].duplicated().sum())}")

    st.markdown("### 🟠 हिन्दू / 🟢 मुस्लिम वोटर")
    religion_cards(Call)

    st.markdown("### 🗳️ 2022 चुनाव – कुल वोट")
    if Es.empty:
        st.info("चुने हुए क्षेत्र का 2022 परिणाम अभी enter नहीं हुआ है।")
        tot = None
    else:
        tot = Es[PARTIES].sum()
        gt = tot.sum()
        winner = tot.idxmax()
        cards([("✅", "कुल पड़े वोट", fmt(gt), f"{n_booths(Es)} बूथ का result")] +
              [(ICONS[p], p, fmt(tot[p]), f"{tot[p] / gt * 100:.1f}%") for p in PARTIES] +
              [("🏆", "आगे (Lead)", winner, f"+{fmt(tot[winner] - tot.drop(winner).max())} वोट")])
        st.markdown(f'<div class="note">Result सिर्फ उन बूथ का है जिनका data enter हो चुका है '
                    f'({n_booths(Es)} / {n_booths(Bs)} बूथ).</div>', unsafe_allow_html=True)

    # ---------------- Row of 3 small charts ----------------
    st.markdown("### 📈 मुख्य ग्राफ")
    g1, g2, g3 = st.columns(3)
    with g1:
        if Cs.empty:
            st.info("जाति data नहीं है।")
        else:
            cr = Cs.groupby(["caste_name", "religion"], as_index=False)["voters"].sum()
            top10 = cr.groupby("caste_name")["voters"].sum().nlargest(10)
            top = cr[cr["caste_name"].isin(top10.index)]
            fig = px.bar(top, x="voters", y="caste_name", color="religion", orientation="h", text="voters",
                         title="Top 10 जाति (🟠 हिन्दू / 🟢 मुस्लिम)", color_discrete_map=REL_COLORS,
                         category_orders={"caste_name": top10.sort_values().index.tolist()})
            fig.update_traces(texttemplate="%{text:,}", textposition="inside")
            fig.update_layout(xaxis_title=None, yaxis_title=None, legend_title=None,
                              legend=dict(orientation="h", y=-0.12))
            chart(fig, 340)
    with g2:
        if Cs.empty:
            st.empty()
        else:
            r = Cs.groupby("religion", as_index=False)["voters"].sum()
            fig = px.pie(r, names="religion", values="voters", hole=.55, title="धर्म-वार वोटर",
                         color="religion", color_discrete_map=REL_COLORS)
            fig.update_traces(textinfo="percent+label")
            fig.update_layout(showlegend=False)
            chart(fig, 340)
    with g3:
        if tot is None:
            st.empty()
        else:
            d = tot.reset_index()
            d.columns = ["Party", "Votes"]
            fig = px.pie(d, names="Party", values="Votes", hole=.55, title="2022 वोट शेयर",
                         color="Party", color_discrete_map=PARTY_COLORS)
            fig.update_traces(textinfo="percent+label")
            fig.update_layout(showlegend=False)
            chart(fig, 340)

    # ---------------- Block-wise ----------------
    st.markdown("### 🏢 ब्लॉक-वार तुलना")
    bl1, bl2 = st.columns(2)
    bb = Bs.merge(vmeta, on="village_id").groupby("block", as_index=False)[
        ["male_voters", "female_voters", "total_voters"]].sum()
    with bl1:
        if bb.empty:
            st.info("Booth data नहीं है।")
        else:
            d = bb.melt("block", ["male_voters", "female_voters"], "Gender", "Voters")
            d["Gender"] = d["Gender"].map({"male_voters": "पुरुष", "female_voters": "महिला"})
            fig = px.bar(d, x="block", y="Voters", color="Gender", barmode="stack",
                         title="ब्लॉक-वार वोटर", color_discrete_map=GENDER_COLORS)
            fig.update_layout(xaxis_title=None, yaxis_title=None, legend_title=None)
            chart(fig)
    with bl2:
        if Es.empty:
            st.info("Result data नहीं है।")
        else:
            eb = Es.merge(vmeta, on="village_id").groupby("block")[PARTIES].sum()
            share = (eb.div(eb.sum(axis=1), axis=0) * 100).round(1).reset_index()
            d = share.melt("block", PARTIES, "Party", "Share %")
            fig = px.bar(d, x="Share %", y="block", color="Party", orientation="h", text="Share %",
                         title="ब्लॉक-वार 2022 वोट % ", color_discrete_map=PARTY_COLORS)
            fig.update_layout(xaxis_title=None, yaxis_title=None, legend_title=None, barmode="stack")
            chart(fig)

    # ---------------- Caste selector ----------------
    st.markdown("### 🔎 जाति चुनें – हर गाँव में कितने वोट")
    if Cs.empty:
        st.info("जाति data उपलब्ध नहीं है।")
    else:
        ctot = Cs.groupby("caste_name")["voters"].sum().sort_values(ascending=False)
        sel_caste = st.selectbox(
            "जाति (वोटर संख्या के हिसाब से क्रम में)", ctot.index.tolist(),
            format_func=lambda c: f"{c}  —  {int(ctot[c]):,} वोटर")
        cv = Cs[Cs["caste_name"] == sel_caste].groupby(
            ["village_id", "village_name", "gram_panchayat", "block"], as_index=False)["voters"].sum()
        cv = cv[cv["voters"] > 0].sort_values("voters", ascending=False)
        vtot = Bs.groupby("village_id")["total_voters"].sum().rename("village_total")
        cv = cv.merge(vtot, on="village_id", how="left")
        cv["% of village"] = (cv["voters"] / cv["village_total"] * 100).round(1)

        cards([("👥", f"{sel_caste} – कुल वोटर", fmt(cv["voters"].sum())),
               ("📊", "कुल वोटर में हिस्सा",
                f"{cv['voters'].sum() / total * 100:.1f}%" if total else "-"),
               ("🏡", "कितने गाँव में", len(cv)),
               ("🥇", "सबसे ज़्यादा गाँव", cv.iloc[0]["village_name"] if len(cv) else "-",
                fmt(cv.iloc[0]["voters"]) + " वोटर" if len(cv) else "")])

        cc1, cc2 = st.columns([1, 1])
        with cc1:
            top15 = cv.head(15).sort_values("voters")
            c_rel = Cs[Cs["caste_name"] == sel_caste]["religion"].mode()
            c_col = REL_COLORS.get(c_rel.iloc[0], "#FF9933") if len(c_rel) else "#FF9933"
            fig = px.bar(top15, x="voters", y="village_name", orientation="h", text="voters",
                         title=f"{sel_caste} – Top 15 गाँव", color_discrete_sequence=[c_col])
            fig.update_traces(texttemplate="%{text:,}", textposition="outside", cliponaxis=False)
            fig.update_layout(xaxis_title=None, yaxis_title=None)
            chart(fig, 420)
        with cc2:
            show = cv[["village_name", "gram_panchayat", "block", "voters", "% of village"]].copy()
            show["voters"] = show["voters"].astype(int)
            show.columns = ["गाँव", "ग्राम पंचायत", "ब्लॉक", f"{sel_caste} वोटर", "गाँव में %"]
            grid(show, 420)
            download(show, f"{sel_caste}_village_wise.csv")

    # ---------------- Village x Caste matrix ----------------
    st.markdown("### 🏡 सभी गाँव – जाति-वार वोट (एक साथ)")
    if Cs.empty:
        st.info("जाति data उपलब्ध नहीं है।")
    else:
        n_top = st.slider("कितनी Top जातियाँ दिखानी हैं", 3, 15, 8)
        top_names = Cs.groupby("caste_name")["voters"].sum().nlargest(n_top).index.tolist()
        Cm = Cs.copy()
        Cm["caste_col"] = np.where(Cm["caste_name"].isin(top_names), Cm["caste_name"], "अन्य (Others)")
        pv = Cm.pivot_table(index=["village_name", "gram_panchayat", "block"], columns="caste_col",
                            values="voters", aggfunc="sum", fill_value=0)
        order = top_names + (["अन्य (Others)"] if "अन्य (Others)" in pv.columns else [])
        pv = pv[[c for c in order if c in pv.columns]]
        pv["कुल (Caste data)"] = pv.sum(axis=1)
        pv = pv.sort_values("कुल (Caste data)", ascending=False).reset_index().astype(
            {c: int for c in pv.columns})
        pv = pv.rename(columns={"village_name": "गाँव", "gram_panchayat": "ग्राम पंचायत", "block": "ब्लॉक"})
        grid(pv, 420)
        download(pv, "village_caste_matrix.csv")

    # ---------------- Village summary ----------------
    st.markdown("### 📋 गाँव-वार सारांश (वोटर + हिन्दू/मुस्लिम + 2022 रिज़ल्ट)")
    if len(vmeta) == 0:
        st.info("कोई गाँव नहीं मिला।")
    else:
        vsum = summary_table(vmeta, Bs, Es, Call, drop_empty=True)
        hidden = len(vmeta) - len(vsum)
        if hidden:
            st.caption(f"{hidden} गाँव का अलग data नहीं है (उनका data ग्राम पंचायत के नाम से enter है), इसलिए यहाँ नहीं दिखाए।")
        grid(vsum, 420)
        download(vsum, "village_summary.csv")

# ============================================================================
# TAB 2 : GRAM PANCHAYAT / VILLAGE DETAIL
# ============================================================================
with tab_vill:
    # ---------------- search + selectors ----------------
    q = st.text_input("🔍 सर्च करें (गाँव / ग्राम पंचायत / ब्लॉक का नाम लिखें)", key="vsearch",
                      placeholder="जैसे: Margapur").strip()
    pool = vfull
    if q:
        hit = (vfull["village_name"].str.contains(q, case=False, na=False, regex=False)
               | vfull["gram_panchayat"].str.contains(q, case=False, na=False, regex=False)
               | vfull["block"].str.contains(q, case=False, na=False, regex=False))
        if hit.any():
            pool = vfull.merge(vfull.loc[hit, ["block", "gram_panchayat"]].drop_duplicates(),
                               on=["block", "gram_panchayat"])
            st.caption(f"🔎 '{q}' के लिए {pool['gram_panchayat'].nunique()} ग्राम पंचायत और "
                       f"{len(pool)} गाँव मिले – नीचे से चुनें।")
        else:
            st.warning(f"'{q}' नहीं मिला। सभी गाँव दिखा रहे हैं।")

    # Only Block + Gram Panchayat are selectable. Villages are shown as a plain table
    # (not clickable) because the data is saved against the Gram Panchayat / village code.
    c0, c1 = st.columns(2)
    sel_block = c0.selectbox("🏢 ब्लॉक (Block)", sorted(pool["block"].unique()), key="vb")
    in_block = pool[pool["block"] == sel_block]
    sel_gp = c1.selectbox("🏘️ ग्राम पंचायत (Gram Panchayat)", sorted(in_block["gram_panchayat"].unique()), key="vg")
    vlist = in_block[in_block["gram_panchayat"] == sel_gp].sort_values("village_name")

    gp_mode = True  # always show the complete GP (all its villages together)
    vids = vlist["village_id"].tolist()
    v = vlist.iloc[0]  # GP-level fields are the same for every village of the GP

    vname = vlist.set_index("village_id")["village_name"]
    B = booth[booth["village_id"].isin(vids)].copy()
    B["Village"] = B["village_id"].map(vname)
    E = B.merge(election, on="booth_id", how="inner")
    C = caste[caste["village_id"].isin(vids)].copy()
    C["Village"] = C["village_id"].map(vname)
    P = person[person["village_id"].isin(vids)].copy()
    P["Village"] = P["village_id"].map(vname)

    st.markdown("---")
    head_l, head_r = st.columns([4, 1.4])
    with head_l:
        st.header(f"📍 {sel_gp}")
        st.write(f"**ब्लॉक:** {sel_block}　|　**ग्राम पंचायत:** {sel_gp}　|　**कुल गाँव:** {len(vlist)}")
    with head_r:
        # ---------------- PDF download ----------------
        try:
            from pdf_export import build_pdf
            ground = {k: v[k] for k in ["present_situation", "sc_toward", "behavior", "problem",
                                        "remark", "executive", "survey_date"]}
            pdf_bytes, pdf_note = build_pdf(sel_gp, sel_block, vlist["village_name"].tolist(),
                                            B, E, C, P, ground, PARTIES)
            safe_name = re.sub(r"[^\w\-]+", "_", f"{sel_block}_{sel_gp}", flags=re.UNICODE)
            st.write("")
            st.download_button("📄 PDF download (पूरा data)", pdf_bytes,
                               file_name=f"{safe_name}_report.pdf", mime="application/pdf",
                               key="pdfdl")
            if pdf_note:
                st.caption(f"⚠️ {pdf_note}")
        except ImportError as ex:
            import sys
            st.warning(f"PDF module load nahi hua: **{ex}**\n\n"
                       f"Terminal me yeh chalayein (isi Python ke liye), phir app restart karein:\n\n"
                       f"`\"{sys.executable}\" -m pip install fpdf2 uharfbuzz`")
        except Exception as ex:  # keep the dashboard working even if PDF fails
            st.warning(f"PDF nahi ban paya: {ex}")

    # ---------------- village list as a plain (non-clickable) table ----------------
    st.subheader(f"🏡 इस ग्राम पंचायत के गाँव ({len(vlist)})")
    vt = vlist[["village_name", "village_id"]].reset_index(drop=True)
    vt.insert(0, "क्र.", range(1, len(vt) + 1))
    vt.columns = ["क्र.", "गाँव", "Village ID"]
    tbl(vt)
    st.caption("नीचे का सारा data पूरी ग्राम पंचायत का है (ग्राम पंचायत / गाँव कोड के नाम से enter किया गया data)।")

    S = summary_table(vlist[["village_id", "village_name", "gram_panchayat", "block"]], B, E, C,
                      drop_empty=True)
    if len(S) > 1:  # show village-wise table only if more than one village has its own data
        st.subheader("🏡 गाँव-वार data")
        grid(S.drop(columns=["ब्लॉक", "ग्राम पंचायत"]), min(430, 75 + 36 * len(S)))
        download(S, f"{sel_gp}_villages.csv")

    # ---------------- 1. Voters ----------------
    st.subheader("👥 मतदाता (Voters)")
    male, female, total = int(B["male_voters"].sum()), int(B["female_voters"].sum()), int(B["total_voters"].sum())
    cards([("🏫", "कुल बूथ", n_booths(B)), ("🧑‍🤝‍🧑", "कुल वोटर", f"{total:,}"),
           ("👨", "पुरुष", f"{male:,}"), ("👩", "महिला", f"{female:,}"), ("⭐", "प्रमुख लोग", len(P))])

    if B.empty:
        st.info("इसका Booth data अभी enter नहीं हुआ है।")
    else:
        a, b = st.columns(2)
        with a:
            d = pd.DataFrame({"Gender": ["पुरुष", "महिला"], "Voters": [male, female]})
            chart(px.pie(d, names="Gender", values="Voters", hole=.5, title="पुरुष / महिला वोटर",
                         color="Gender", color_discrete_map=GENDER_COLORS))
        with b:
            d = B.melt("booth_id", ["male_voters", "female_voters"], "Gender", "Voters")
            d["Gender"] = d["Gender"].map({"male_voters": "पुरुष", "female_voters": "महिला"})
            chart(px.bar(d, x="booth_id", y="Voters", color="Gender", barmode="group", text="Voters",
                         title="बूथ-वार वोटर", color_discrete_map=GENDER_COLORS))
        cols = ["Village", "booth_id", "booth_no_old", "booth_no_new", "male_voters",
                "female_voters", "total_voters", "booth_condition"]
        T = B[cols].copy()
        for c in ["booth_no_old", "booth_no_new", "male_voters", "female_voters", "total_voters"]:
            T[c] = T[c].astype("Int64")
        T.columns = ["गाँव", "Booth ID", "Old No.", "New No.", "पुरुष", "महिला", "कुल", "Booth Condition"]
        grid(T, min(400, 75 + 36 * len(T)))

    # ---------------- 2. Ground report ----------------
    st.subheader("📝 ग्राउंड रिपोर्ट (ग्राम पंचायत)")
    if pd.isna(v["present_situation"]) and pd.isna(v["behavior"]) and pd.isna(v["problem"]):
        st.info("इस ग्राम पंचायत की ग्राउंड रिपोर्ट अभी enter नहीं हुई है।")
    else:
        a, b = st.columns(2)
        with a:
            info("वर्तमान स्थिति (Present Situation)", v["present_situation"])
            info("SC वोटर का झुकाव", v["sc_toward"])
            info("व्यवहार (Behavior)", v["behavior"])
        with b:
            info("Survey Executive", v["executive"])
            info("Survey Date", v["survey_date"].strftime("%d-%m-%Y") if pd.notna(v["survey_date"]) else "-")
        info("मुख्य समस्या", v["problem"])
        info("विशेष टिप्पणी", v["remark"])

    # ---------------- 3. Election 2022 ----------------
    st.subheader("🗳️ 2022 विधानसभा चुनाव परिणाम")
    if E.empty:
        st.info("इसके बूथ का 2022 परिणाम अभी enter नहीं हुआ है।")
    else:
        tot_v = E[PARTIES].sum()
        cards([(ICONS[p], p, f"{int(tot_v[p]):,}", f"{tot_v[p] / tot_v.sum() * 100:.1f}%", PARTY_COLORS[p])
               for p in PARTIES])
        st.markdown(f'<div class="note">Result {E["village_id"].nunique()} / {len(vlist)} गाँव '
                    f'({n_booths(E)} / {n_booths(B)} बूथ) का enter हुआ है।</div>', unsafe_allow_html=True)
        a, b = st.columns(2)
        with a:
            d = tot_v.reset_index()
            d.columns = ["Party", "Votes"]
            chart(px.pie(d, names="Party", values="Votes", hole=.5, title="कुल वोट शेयर",
                         color="Party", color_discrete_map=PARTY_COLORS))
        with b:
            d = E.melt("booth_id", PARTIES, "Party", "Votes")
            chart(px.bar(d, x="booth_id", y="Votes", color="Party", barmode="group",
                         title="बूथ-वार वोट", color_discrete_map=PARTY_COLORS))
        T = E[["Village", "booth_id", *PARTIES]].copy()
        T["Winner"] = E[PARTIES].idxmax(axis=1)
        for p in PARTIES:
            T[p] = T[p].astype("Int64")
        T = T.rename(columns={"booth_id": "Booth ID", "Village": "गाँव"})
        grid(T, min(400, 75 + 36 * len(T)))

    # ---------------- 4. Caste & religion ----------------
    st.subheader("🏘️ जाति / धर्म (Caste & Religion)")
    if C.empty:
        st.info("इसका जाति data अभी enter नहीं हुआ है।")
    else:
        religion_cards(C)
        a, b = st.columns(2)
        d = C.groupby(["caste_name", "religion"], as_index=False)["voters"].sum().sort_values("voters")
        with a:
            fig = px.bar(d, x="voters", y="caste_name", color="religion", orientation="h", text="voters",
                         title="जाति-वार वोटर (🟠 हिन्दू / 🟢 मुस्लिम)", color_discrete_map=REL_COLORS)
            fig.update_layout(xaxis_title=None, yaxis_title=None, legend_title=None)
            chart(fig, max(300, 28 * len(d) + 90))
        with b:
            r = C.groupby("religion", as_index=False)["voters"].sum()
            chart(px.pie(r, names="religion", values="voters", hole=.5, title="धर्म-वार वोटर",
                         color="religion", color_discrete_map=REL_COLORS))
        if C["village_id"].nunique() > 1:
            d2 = C.groupby(["Village", "religion"], as_index=False)["voters"].sum()
            fig = px.bar(d2, x="Village", y="voters", color="religion", barmode="stack", text="voters",
                         title="गाँव-वार हिन्दू / मुस्लिम वोटर", color_discrete_map=REL_COLORS)
            fig.update_layout(xaxis_title=None, yaxis_title=None, legend_title=None)
            chart(fig, 320)
            pv = C.pivot_table(index="caste_name", columns="Village", values="voters", aggfunc="sum",
                               fill_value=0)
            pv["कुल"] = pv.sum(axis=1)
            pv = pv.sort_values("कुल", ascending=False).astype(int).reset_index().rename(
                columns={"caste_name": "जाति"})
            st.markdown("**गाँव-वार जाति वोटर (हर गाँव का अलग कॉलम)**")
            grid(pv, min(420, 75 + 36 * len(pv)))
        else:
            T = d.sort_values("voters", ascending=False).copy()
            T["% (caste data me)"] = (T["voters"] / T["voters"].sum() * 100).round(1)
            T["voters"] = T["voters"].astype(int)
            T["religion"] = T["religion"].map({"Hindu": "🟠 Hindu", "Muslim": "🟢 Muslim"}).fillna(T["religion"])
            T.columns = ["जाति", "धर्म", "वोटर", "% हिस्सा"]
            tbl(T)

    # ---------------- 5. Influential persons ----------------
    st.subheader("⭐ प्रमुख जनसूची (Influential Persons)")
    if P.empty:
        st.info("इसके प्रमुख लोगों का data अभी enter नहीं हुआ है।")
    else:
        a, b = st.columns(2)
        with a:
            d = P["party"].fillna("Unknown").value_counts().reset_index()
            d.columns = ["Party", "Count"]
            chart(px.pie(d, names="Party", values="Count", hole=.5, title="पार्टी-वार प्रमुख लोग",
                         color="Party", color_discrete_map=PARTY_COLORS))
        with b:
            d = P["caste"].fillna("Unknown").value_counts().reset_index()
            d.columns = ["Caste", "Count"]
            chart(px.bar(d, x="Caste", y="Count", text="Count", title="जाति-वार प्रमुख लोग",
                         color_discrete_sequence=["#FF9933"]))
        T = P[["Village", "name", "role", "mobile", "party", "caste", "like"]].copy()
        T.columns = ["गाँव", "नाम", "पद", "मोबाइल", "पार्टी", "जाति", "Like"]
        grid(T, min(400, 75 + 36 * len(T)))