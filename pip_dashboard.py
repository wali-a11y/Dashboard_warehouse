import io
import re
from pathlib import Path

import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

st.set_page_config(page_title="Pipes Dashboard", page_icon="📊", layout="wide")
st.markdown("""<style>
/* ===== خلفية: بني غامق ثم لمعة كريمية قطرية ثم برتقالي دافي ===== */
.stApp {
  background:
    linear-gradient(172deg, transparent 36%, rgba(214,176,128,.42) 45%, rgba(255,214,160,.55) 50%, rgba(214,150,90,.30) 56%, transparent 66%),
    radial-gradient(ellipse 60% 40% at 88% 100%, rgba(255,150,50,.55), transparent 70%),
    linear-gradient(180deg, #140905 0%, #2a150b 26%, #55290f 46%, #a9501a 64%, #e0701d 84%, #f39a3d 100%);
  background-attachment: fixed;
}
[data-testid="stHeader"] {background: transparent;}

/* ===== الإطار: ذهبي شامبانيا وفضي ===== */
.stMainBlockContainer {
  direction: rtl; text-align: right;
  margin: 14px auto; padding: 1.8rem 2.2rem !important;
  border: 7px solid transparent; border-radius: 22px;
  background:
    linear-gradient(165deg, rgba(24,11,6,.90), rgba(42,21,11,.86) 55%, rgba(66,31,13,.82)) padding-box,
    linear-gradient(135deg,#a9791c,#e8c26a 16%,#fff0c9 26%,#c9c2b8 38%,#ffffff 48%,#a8a29a 58%,#e8c26a 70%,#fff0c9 80%,#a9791c) border-box;
  box-shadow: 0 0 26px rgba(232,194,106,.38), 0 0 70px rgba(255,140,40,.45), inset 0 0 0 2px rgba(255,235,200,.16);
}
[data-testid="stSidebar"] {
  background: linear-gradient(185deg,#24120a 0%,#4f2410 55%,#a9501a 100%);
  border-right: 5px solid transparent;
  border-image: linear-gradient(180deg,#e8c26a,#e7e2da,#a9791c,#c9c2b8,#e8c26a) 1;
}
[data-testid="stSidebarContent"] {direction: rtl; text-align: right;}

/* ===== ألوان الخطوط ===== */
.stMainBlockContainer h1 {
  background: linear-gradient(90deg,#ffe2a8,#ffffff 50%,#f5b94a);
  -webkit-background-clip: text; background-clip: text;
  -webkit-text-fill-color: transparent;
}
.stMainBlockContainer h2, .stMainBlockContainer h3, .stMainBlockContainer h4,
.stMainBlockContainer label, .stMainBlockContainer [data-testid="stMarkdownContainer"],
.stMainBlockContainer [data-testid="stCaptionContainer"],
[data-testid="stMetricLabel"], [data-testid="stMetricValue"],
[data-testid="stSidebarContent"] label, [data-testid="stSidebarContent"] h3,
[data-testid="stSidebarContent"] h5, [data-testid="stSidebarContent"] [data-testid="stMarkdownContainer"] {
  color: #fff4e5 !important;
}
.stTabs [data-baseweb="tab"] p {color: #ffe6c7;}

[data-testid="stDateInput"] input {direction: ltr;}
[data-testid="stPlotlyChart"] {direction: ltr;}
.stMainBlockContainer h3 {font-size: 1.15rem;}
.card {border-radius:16px; padding:18px; margin-bottom:14px; color:white;
       text-align:center; box-shadow:0 4px 14px rgba(0,0,0,.28);
       border:1px solid rgba(255,225,180,.22);}
.card {transition: transform .15s ease, filter .15s ease;}
.card .t {font-size:16px; opacity:.92;}
.card .v {font-size:32px; font-weight:700; direction:ltr;}
/* الكارت نفسه بقى زرار تحميل: الزرار شفاف وفوق الكارت */
[data-testid="stColumn"]:has([class*="st-key-dl_"]), [data-testid="column"]:has([class*="st-key-dl_"]) {position: relative;}
[class*="st-key-dl_"] {position: absolute !important; top: 0; left: 0; right: 0; bottom: 14px; z-index: 5; margin: 0 !important;}
[class*="st-key-dl_"] div, [class*="st-key-dl_"] button {width: 100% !important; height: 100% !important;}
[class*="st-key-dl_"] button {opacity: 0; cursor: pointer;}
[data-testid="stColumn"]:has([class*="st-key-dl_"]:hover) .card,
[data-testid="column"]:has([class*="st-key-dl_"]:hover) .card {transform: translateY(-3px); filter: brightness(1.12);}
.chip {display:inline-block; padding:3px 12px; margin:0 0 6px 6px; border-radius:14px; font-size:13px;
       background:rgba(255,200,140,.14); border:1px solid rgba(255,200,140,.32);}
</style>""", unsafe_allow_html=True)

# ---- ألوان الكروت الزجاجية (غيّرها براحتك) ----
GLOW_1 = "rgba(255,190,110,.45)"    # توهج أعلى الشمال
GLOW_2 = "rgba(255,120,30,.50)"     # توهج أعلى اليمين
STREAK_1 = "rgba(255,180,100,.10)"  # خطوط الخلفية
STREAK_2 = "rgba(255,230,190,.08)"
BG_TOP, BG_BOTTOM = "#4a2210", "#170a05"
TOTAL_BAR = "linear-gradient(180deg,#fff7e6,#ffd28a 60%,#f08a24)"
TOTAL_GLOW = "rgba(255,190,100,.65)"
PILL = "rgba(255,190,110,.22)"

# ألوان الرسوم (تدرج دافي)
COLORS = ["#ffd28a", "#fbbf24", "#f59e0b", "#fb923c", "#f97316", "#ea580c",
          "#dc6a1f", "#c2410c", "#b45309", "#d97706", "#9a3412"]
C_PROD = "#ffd28a"   # لون الإنتاج
C_SALE = "#f97316"   # لون المبيعات

AR_TO_EN = str.maketrans("٠١٢٣٤٥٦٧٨٩٫", "0123456789.")


def norm(text):
    text = str(text).lower().translate(AR_TO_EN)
    for a, b in [("أ", "ا"), ("إ", "ا"), ("آ", "ا"), ("ى", "ي"), ("ة", "ه")]:
        text = text.replace(a, b)
    return "".join(ch for ch in text if not "\u064b" <= ch <= "\u0652")


def tok(text):
    """يقسّم النص لكلمات وأرقام: قطر110 -> [قطر, 110] و5.3 تفضل رقم واحد."""
    return re.findall(r"\d+(?:\.\d+)?|[^\W\d_]+", norm(text))


def tokstr(text):
    return " ".join(tok(text))


def smart_mask(names, query, codes=None):
    """بحث ذكي: الترتيب مش مهم، الأرقام بتتطابق كاملة (110 مش 1100)،
    والكلمات بتتطابق جزئياً، وبيدور كمان في الكود."""
    mask = pd.Series(True, index=names.index)
    if not str(query).strip():
        return mask
    names = names.map(tokstr)
    for t in tok(query):
        if t[0].isdigit():
            mask &= names.str.contains(rf"(?:^| ){re.escape(t)}(?: |$)", regex=True)
        else:
            mask &= names.str.contains(t, regex=False)
    if codes is not None:
        compact = norm(query).replace(" ", "")
        mask |= codes.map(norm).str.contains(compact, regex=False)
    return mask


def spec(series, patterns):
    out = pd.Series(pd.NA, index=series.index, dtype="object")
    for p in patterns:
        out = out.fillna(series.str.extract(p)[0])
    return pd.to_numeric(out, errors="coerce")


@st.cache_data
def load_data():
    folder = Path(__file__).parent if "__file__" in globals() else Path.cwd()
    files = [f for f in folder.glob("*.xlsx") if not f.name.startswith("~$")]
    files.sort(key=lambda f: "pip" not in f.name.lower())
    if not files:
        st.error(f"مفيش ملف xlsx في الفولدر: {folder}")
        st.stop()
    df = pd.read_excel(files[0], sheet_name="data")
    df["move_name"] = df["move_name"].str.strip()
    df["date"] = pd.to_datetime(df["date"])
    df["item_code"] = df["item_code"].astype(str)
    t = df["item_name"].map(tokstr)
    df["_dia"] = spec(t, [r"قطر (\d+(?:\.\d+)?)", r"(\d+) مم"])
    df["_prs"] = spec(t, [r"ضغط (\d+(?:\.\d+)?)", r"(\d+) بار", r"بار (\d+)"])
    df["_thk"] = spec(t, [r"سمك (\d+(?:\.\d+)?)"])
    df["_label"] = df["item_code"] + " | " + df["item_name"]
    return df


def total(frame, move):
    return frame.loc[frame["move_name"] == move, "weight_ton"].sum()


# ======================= تابة المبيعات =======================
def glass_card(title, big_value, badge, bars, total_label, total_value, H=190, label_fs=11, show_pct=False):
    mx = max(v for _, v, _ in bars)
    cols = []
    for label, v, pct in bars:
        h = 30 + (H - 30) * v / mx
        pill = (f'<div style="font-size:13px;font-weight:700;padding:2px 10px;border-radius:12px;margin-bottom:10px;'
                f'background:{PILL};border:1px solid rgba(255,255,255,.25)">{pct}</div>') if show_pct else ""
        cols.append(
            f'<div style="flex:1;min-width:0;display:flex;flex-direction:column;align-items:center;justify-content:flex-end">'
            f'{pill}<div style="font-size:12px;opacity:.9;margin-bottom:5px">{v:,.0f}</div>'
            f'<div style="width:72%;max-width:46px;height:{h:.0f}px;border-radius:10px 10px 4px 4px;'
            f'background:linear-gradient(180deg,rgba(255,255,255,.62),rgba(255,255,255,.08));'
            f'box-shadow:inset 0 1px 0 rgba(255,255,255,.45)"></div>'
            f'<div style="font-size:{label_fs}px;opacity:.7;margin-top:9px;text-align:center;line-height:1.35">{label}</div></div>')
    tpill = (f'<div style="font-size:13px;font-weight:700;padding:2px 10px;border-radius:12px;margin-bottom:10px;'
             f'background:{PILL};border:1px solid rgba(255,255,255,.25)">100%</div>') if show_pct else ""
    cols.append(
        f'<div style="width:1px;background:rgba(255,255,255,.25);align-self:stretch;margin:0 8px"></div>'
        f'<div style="flex:1.2;min-width:0;display:flex;flex-direction:column;align-items:center;justify-content:flex-end">'
        f'{tpill}<div style="font-size:13px;font-weight:700;margin-bottom:5px">{total_value:,.0f}</div>'
        f'<div style="width:72%;max-width:52px;height:{H}px;border-radius:10px 10px 4px 4px;'
        f'background:{TOTAL_BAR};box-shadow:0 0 24px {TOTAL_GLOW}"></div>'
        f'<div style="font-size:13px;font-weight:700;margin-top:9px">{total_label}</div></div>')

    bg = (f"radial-gradient(circle at 90% 0%,{GLOW_2},transparent 38%),"
          f"radial-gradient(circle at 12% 6%,{GLOW_1},transparent 45%),"
          f"repeating-linear-gradient(90deg,{STREAK_1} 0 10px,transparent 10px 26px,{STREAK_2} 26px 34px,transparent 34px 62px),"
          f"linear-gradient(180deg,{BG_TOP},{BG_BOTTOM})")
    return (f'<div style="direction:ltr;text-align:left;color:white;border-radius:24px;padding:24px 26px;margin-bottom:10px;'
            f'background-color:{BG_BOTTOM};background-image:{bg};box-shadow:0 10px 28px rgba(0,0,0,.35)">'
            f'<div style="font-size:14px;opacity:.75">{title}</div>'
            f'<div style="font-size:44px;font-weight:700;margin:2px 0 24px">{big_value}{badge}</div>'
            f'<div style="display:flex;gap:6px;align-items:flex-end">{"".join(cols)}</div></div>')


def sales_card(monthly, total_sales):
    badge = ""
    if len(monthly) > 1 and monthly.iloc[-2]:
        chg = monthly.iloc[-1] / monthly.iloc[-2] - 1
        badge = (f'<span style="margin-left:12px;font-size:13px;padding:3px 12px;border-radius:20px;vertical-align:middle;'
                 f'background:rgba(255,255,255,.18);border:1px solid rgba(255,255,255,.25)">'
                 f'{chg:+.0%} vs prev month</span>')
    bars = [(pd.to_datetime(m).strftime("%b"), v, None) for m, v in monthly.items()]
    return glass_card("Monthly sales (ton)", f"{total_sales:,.1f}", badge, bars, "Total", total_sales)


def reps_card(rep, total_sales):
    def wrap(name):
        w = name.split()
        return "<br>".join(" ".join(w[i:i + 2]) for i in range(0, len(w), 2))

    bars = [(wrap(n), v, f"{v / total_sales:.1%}") for n, v in rep.items()]
    return glass_card("Sales by representative (ton)", f"{total_sales:,.1f}", "", bars,
                      "الإجمالي", total_sales, H=230, label_fs=10, show_pct=True)


def show_sales(data):
    sales = data[data["move_name"] == "مبيعات"].copy()
    returns = data[data["move_name"] == "أرتجاع - منتج تام"]
    if sales.empty:
        st.info("مفيش مبيعات للفلاتر المختارة.")
        return
    total_sales = sales["weight_ton"].sum()

    # ---------- المبيعات بالشهر ----------
    st.subheader("📅 المبيعات بالشهر (طن)")
    monthly = sales.groupby("year_month")["weight_ton"].sum()
    st.markdown(sales_card(monthly, total_sales), unsafe_allow_html=True)

    # ---------- المناديب ----------
    st.subheader("🧑‍💼 أداء المناديب")
    rep = sales.groupby(sales["salesman"].astype(str))["weight_ton"].sum().sort_values(ascending=False)
    st.markdown(reps_card(rep, total_sales), unsafe_allow_html=True)

    # ---------- المرتجعات ----------
    st.subheader("↩️ المرتجعات ونسبتها من المبيعات")
    ret_total = returns["weight_ton"].sum()
    c1, c2, c3 = st.columns(3)
    c1.metric("المرتجعات (طن)", f"{ret_total:,.1f}", border=True)
    c2.metric("نسبتها من المبيعات", f"{ret_total / total_sales:.2%}", border=True)
    c3.metric("صافي المبيعات (طن)", f"{total_sales - ret_total:,.1f}", border=True)

    # ---------- الحركة المتحركة كل 10 أيام ----------
    st.subheader("🎬 حركة المبيعات كل 10 أيام")
    d = sales["date"]
    first_day = ((d.dt.day - 1) // 10).clip(upper=2) * 10 + 1
    sales["decade"] = pd.to_datetime({"year": d.dt.year, "month": d.dt.month, "day": first_day})
    dec = sales.groupby("decade")["weight_ton"].sum()
    x = [t.strftime("%d %b") for t in dec.index]
    y = dec.tolist()
    colors = [COLORS[(t.month - 1) % len(COLORS)] for t in dec.index]

    def bars(n):
        return go.Bar(x=x, y=y[:n] + [0] * (len(y) - n), marker_color=colors,
                      text=[f"{v:,.0f}" for v in y[:n]] + [""] * (len(y) - n), textposition="outside")

    frames = [go.Frame(data=[bars(i)], name=str(i),
                       layout={"title": f"{x[i - 1]}: {y[i - 1]:,.1f} طن | التراكمي: {sum(y[:i]):,.1f} طن"})
              for i in range(1, len(y) + 1)]
    play = {"frame": {"duration": 500, "redraw": True}, "transition": {"duration": 300}}
    fig = go.Figure(data=[bars(len(y))], frames=frames)
    fig.update_layout(
        height=500, xaxis_type="category", yaxis_range=[0, max(y) * 1.2], yaxis_title="طن",
        updatemenus=[{"type": "buttons", "direction": "left", "x": 0, "y": 1.15, "xanchor": "left",
                      "buttons": [
                          {"label": "▶ تشغيل", "method": "animate", "args": [None, play]},
                          {"label": "⏸ إيقاف", "method": "animate",
                           "args": [[None], {"mode": "immediate", "frame": {"duration": 0}}]}]}])
    st.plotly_chart(fig)


# ======================= تفاصيل الحركات (إكسل) =======================
XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
MOVE_SALES, MOVE_RET = "مبيعات", "أرتجاع - منتج تام"


def detail_excel(frame, title, net=False):
    from openpyxl.worksheet.table import Table, TableStyleInfo

    cols = [c for c in frame.columns if not c.startswith("_")]
    out = frame[cols].sort_values("date", kind="stable", na_position="last").reset_index(drop=True)
    for c in ("date", "week_start"):
        if c in out:
            out[c] = out[c].dt.date
    wb = Workbook()
    ws = wb.active
    ws.title = "Details"
    ws.sheet_view.rightToLeft = True
    n = len(cols)

    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=n)
    ws.cell(1, 1, title).font = Font(bold=True, size=15, color="1F3864")
    ws.cell(1, 1).alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 30

    ws.append(cols)
    rows = out.astype(object).where(out.notna(), None).values.tolist()
    for row in rows:
        ws.append(row)

    last = len(rows) + 2
    fmts = {"weight_kg": "#,##0.00", "weight_ton": "#,##0.000"}
    for i, c in enumerate(cols, 1):
        letter = get_column_letter(i)
        width = max([len(str(c))] + [len(str(v)) for v in out[c].head(300).dropna().tolist()])
        ws.column_dimensions[letter].width = min(max(width + 3, 10), 48)
        if c in fmts:
            for r in range(3, last + 1):
                ws.cell(r, i).number_format = fmts[c]
    for i in range(1, n + 1):
        ws.cell(2, i).alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[2].height = 26

    if rows:
        tbl = Table(displayName="Details", ref=f"A2:{get_column_letter(n)}{last}")
        tbl.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
        ws.add_table(tbl)

        t = last + 1
        fill = PatternFill("solid", fgColor="FFE699")
        for i in range(1, n + 1):
            ws.cell(t, i).fill = fill
            ws.cell(t, i).font = Font(bold=True)
        move_col = get_column_letter(cols.index("move_name") + 1)
        for c in ("weight_kg", "weight_ton"):
            if c in cols:
                letter = get_column_letter(cols.index(c) + 1)
                rng = f"{letter}3:{letter}{last}"
                if net:
                    f = f'=SUMIF({move_col}3:{move_col}{last},"{MOVE_SALES}",{rng})-SUMIF({move_col}3:{move_col}{last},"{MOVE_RET}",{rng})'
                else:
                    f = f"=SUBTOTAL(109,{rng})"
                ws.cell(t, cols.index(c) + 1, f).number_format = fmts[c]
        ws.cell(t, 1, "الصافي (مبيعات − مرتجعات)" if net else "الإجمالي")
    ws.freeze_panes = "A3"
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


@st.cache_data(show_spinner=False)
def detail_xlsx(kind, filters_key, _frame, title):
    return detail_excel(_frame, title, net=(kind == "net"))


# هل نسخة Streamlit بتدعم توليد الملف وقت الضغط بس؟
LAZY_DL = "deferred" in (st.download_button.__doc__ or "").lower()


def card_download(kind, fkey, frame, sheet_title, file_name, key, help_text):
    """زرار تحميل شفاف فوق الكارت."""
    kwargs = dict(file_name=file_name, mime=XLSX, key=key, help=help_text)
    if LAZY_DL:  # الملف بيتجهز وقت الضغط بس
        st.download_button("⬇️ تحميل", lambda: detail_excel(frame, sheet_title, net=(kind == "net")), **kwargs)
    else:        # نسخة أقدم: الملف بيتجهز مسبقاً (مع كاش)
        st.download_button("⬇️ تحميل", detail_xlsx(kind, fkey, frame, sheet_title), **kwargs)


# ======================= تابة الملخص =======================
def show_summary(data, base, fkey):
    production = total(data, "انتاج")
    sales = total(data, "مبيعات")
    returns = total(data, "أرتجاع - منتج تام")
    scrap = total(data, "صرف هوالك")
    closing = total(base, "رصيد اخر المدة")
    rate = scrap / production * 100 if production else 0

    mv = data["move_name"]
    # (عنوان الكارت، القيمة، لون1، لون2، مفتاح، بيانات التفاصيل، اسم الملف، عنوان الشيت)
    cards = [
        ("🏭 الإنتاج (طن)", f"{production:,.1f}", "#d97706", "#92400e", "prod",
         data[mv == "انتاج"], "الإنتاج", "تفاصيل حركات الإنتاج"),
        ("💰 المبيعات (طن)", f"{sales:,.1f}", "#ea580c", "#9a3412", "sales",
         data[mv == MOVE_SALES], "المبيعات", "تفاصيل حركات المبيعات"),
        ("↩️ المرتجعات (طن)", f"{returns:,.1f}", "#b91c1c", "#7f1d1d", "ret",
         data[mv == MOVE_RET], "المرتجعات", "تفاصيل حركات المرتجعات"),
        ("✅ صافي المبيعات (طن)", f"{sales - returns:,.1f}", "#a16207", "#713f12", "net",
         data[mv.isin([MOVE_SALES, MOVE_RET])], "صافي المبيعات", "تفاصيل صافي المبيعات (مبيعات ومرتجعات)"),
        ("📦 رصيد آخر المدة (طن)", f"{closing:,.1f}", "#c2703d", "#7c3a1d", "close",
         base[base["move_name"] == "رصيد اخر المدة"], "رصيد آخر المدة", "تفاصيل رصيد آخر المدة"),
        ("♻️ نسبة الهوالك", f"{rate:.2f}%", "#be123c", "#881337", "scrap",
         data[mv.str.contains("هوالك")], "الهوالك", "تفاصيل حركات الهوالك"),
    ]
    st.caption("💡 اضغط على أي كارت لتحميل تفاصيل حركاته في ملف Excel.")
    for col, (title, value, c1, c2, key, frame, fname, sheet_title) in zip(st.columns(3) + st.columns(3), cards):
        with col:
            st.markdown(f'<div class="card" style="background:linear-gradient(135deg,{c1},{c2})">'
                        f'<div class="t">{title}</div><div class="v">{value}</div></div>',
                        unsafe_allow_html=True)
            card_download(key, fkey, frame, f"{sheet_title} - {fkey[0]} إلى {fkey[1]}",
                          f"{fname}.xlsx", f"dl_{key}", f"تحميل {sheet_title} (Excel)")

    st.subheader("📈 الإنتاج مقابل المبيعات شهرياً")
    m = data[data["move_name"].isin(["انتاج", "مبيعات"])]
    if m.empty:
        st.info("مفيش بيانات للفلاتر المختارة.")
        return
    m = m.groupby(["year_month", "move_name"], as_index=False)["weight_ton"].sum()
    fig = px.line(m, x="year_month", y="weight_ton", color="move_name", markers=True,
                  color_discrete_map={"انتاج": C_PROD, "مبيعات": C_SALE},
                  labels={"year_month": "الشهر", "weight_ton": "طن", "move_name": "الحركة"})
    fig.update_traces(line_width=3, marker_size=9)
    fig.update_xaxes(type="category")
    fig.update_layout(hovermode="x unified")
    st.plotly_chart(fig)


# ======================= تابة التقارير =======================
AR_MONTHS = ["يناير", "فبراير", "مارس", "أبريل", "مايو", "يونيو",
             "يوليو", "أغسطس", "سبتمبر", "أكتوبر", "نوفمبر", "ديسمبر"]


def ar_digits(text):
    return str(text).translate(str.maketrans("0123456789", "٠١٢٣٤٥٦٧٨٩"))


def month_label(ym):
    year, month = str(ym).split("-")
    return f"{AR_MONTHS[int(month) - 1]} {ar_digits(year)}"


def chips(*items):
    st.markdown("".join(f'<span class="chip">{i}</span>' for i in items), unsafe_allow_html=True)


def to_excel(title, headers, rows, formats, widths, total_cols=(), label_col=1):
    wb = Workbook()
    ws = wb.active
    ws.title = "Report"
    ws.sheet_view.rightToLeft = True
    n = len(headers)
    thin = Side(style="thin", color="BFBFBF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=n)
    ws.cell(1, 1, title).font = Font(bold=True, size=15, color="1F3864")
    ws.cell(1, 1).alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 30

    for c, h in enumerate(headers, 1):
        cell = ws.cell(2, c, h)
        cell.font = Font(bold=True, color="FFFFFF", size=12)
        cell.fill = PatternFill("solid", fgColor="1F3864")
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border
    ws.row_dimensions[2].height = 26

    for r, row in enumerate(rows, 3):
        fill = PatternFill("solid", fgColor="D9E1F2" if r % 2 else "FFFFFF")
        for c, value in enumerate(row, 1):
            cell = ws.cell(r, c, value)
            cell.number_format = formats[c - 1]
            cell.fill, cell.border = fill, border
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    if rows and total_cols:
        r = len(rows) + 3
        for c in range(1, n + 1):
            cell = ws.cell(r, c)
            cell.fill = PatternFill("solid", fgColor="FFE699")
            cell.font = Font(bold=True)
            cell.border = border
            cell.number_format = formats[c - 1]
            cell.alignment = Alignment(horizontal="center", vertical="center")
        ws.cell(r, label_col, "الإجمالي")
        for c in total_cols:
            col = get_column_letter(c)
            ws.cell(r, c, f"=SUM({col}3:{col}{r - 1})")

    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A3"
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def month_filter(frame, col, key):
    months = sorted(frame["year_month"].astype(str).unique())
    if not months:
        col.selectbox("📅 الشهر", ["كل الفترة"], key=key)
        return frame, ""
    choice = col.selectbox("📅 الشهر", ["كل الفترة"] + months, key=key,
                           format_func=lambda m: m if m == "كل الفترة" else month_label(m))
    if choice == "كل الفترة":
        label = month_label(months[0]) if len(months) == 1 else f"{month_label(months[0])} - {month_label(months[-1])}"
        return frame, label
    return frame[frame["year_month"].astype(str) == choice], month_label(choice)


def code_filter(frame, col, key):
    codes = col.multiselect("🔢 كود الصنف", sorted(frame["item_code"].unique()), key=key, placeholder="الكل")
    return frame[frame["item_code"].isin(codes)] if codes else frame


def show_table(df, int_cols=(), dec_cols=(), pct_col=None, height=300, name_col=None):
    if df.empty:
        st.info("مفيش نتائج مطابقة.")
        return
    fmt = {c: "{:,.0f}" for c in int_cols}
    fmt.update({c: "{:,.2f}" for c in dec_cols})
    cfg = {"م": st.column_config.NumberColumn("م", width="small", format="%d")}
    if name_col:
        cfg[name_col] = st.column_config.TextColumn(name_col, width="large")
    if pct_col:
        cfg[pct_col] = st.column_config.ProgressColumn(
            pct_col, format="%.1f%%", min_value=0, max_value=float(max(df[pct_col].max(), 1)))
    st.dataframe(df.iloc[:, ::-1].style.format(fmt), column_config=cfg, hide_index=True, height=height)


def item_report(frame, move, key, title, qty_label, pct_label):
    st.markdown(f"### {title}")
    c1, c2, c3 = st.columns([1.1, 2.2, 1])
    f, label = month_filter(frame[frame["move_name"] == move], c1, f"{key}_m")
    search = c2.text_input("🔎 بحث ذكي (اسم أو كود)", key=f"{key}_s", placeholder="مثال: قطر 110 ضغط 10 أو PV10")
    g = f.groupby(["item_code", "item_name"])["weight_kg"].sum().sort_values(ascending=False).reset_index()
    if g.empty:
        st.info("مفيش بيانات للفترة دي.")
        return
    tot = g["weight_kg"].sum()
    out = pd.DataFrame({"م": range(1, len(g) + 1), "كود الصنف": g["item_code"], "اسم الصنف": g["item_name"],
                        qty_label: g["weight_kg"], pct_label: g["weight_kg"] / tot * 100})
    out = out[smart_mask(out["اسم الصنف"], search, out["كود الصنف"])]
    chips(f"الإجمالي: {tot:,.0f} كجم", f"{tot / 1000:,.1f} طن", f"الأصناف: {len(g)}", f"المعروض: {len(out)}")
    show_table(out, dec_cols=[qty_label], pct_col=pct_label, name_col="اسم الصنف")
    plain = title.split(" ", 1)[1]
    xl = to_excel(f"{plain} - {label}", ["م", "كود الصنف", "اسم الصنف", qty_label, pct_label],
                  [[r["م"], r["كود الصنف"], r["اسم الصنف"], r[qty_label], r[pct_label] / 100] for _, r in out.iterrows()],
                  ["0", "@", "@", "#,##0.00", "0.0%"], [6, 18, 60, 22, 18], total_cols=[4], label_col=3)
    c3.write("")
    c3.download_button("⬇️ تحميل Excel", xl, file_name=f"{plain}.xlsx", key=f"{key}_d", mime=XLSX)


def daily_report(frame):
    key, title = "daily", "الإنتاج مقابل المبيعات يومياً"
    st.markdown("### 📆 " + title)
    c1, c2, c3 = st.columns([1.1, 2.2, 1])
    f = code_filter(frame[frame["move_name"].isin(["انتاج", "مبيعات"])], c2, f"{key}_c")
    f, label = month_filter(f, c1, f"{key}_m")
    out = (f.pivot_table(index="date", columns="move_name", values="weight_kg", aggfunc="sum")
           .reindex(columns=["انتاج", "مبيعات"]).fillna(0).reset_index())
    if out.empty:
        st.info("مفيش بيانات للفترة دي.")
        return
    out["date"] = out["date"].dt.strftime("%Y-%m-%d")
    out.columns = ["التاريخ", "إنتاج (كجم)", "مبيعات (كجم)"]
    chips(f"إنتاج: {out['إنتاج (كجم)'].sum():,.0f} كجم", f"مبيعات: {out['مبيعات (كجم)'].sum():,.0f} كجم",
          f"عدد الأيام: {len(out)}")
    fig = go.Figure()
    fig.add_bar(x=out["التاريخ"], y=out["إنتاج (كجم)"], name="إنتاج", marker_color=C_PROD)
    fig.add_bar(x=out["التاريخ"], y=out["مبيعات (كجم)"], name="مبيعات", marker_color=C_SALE)
    fig.update_layout(barmode="group", height=200, margin=dict(t=10, b=10, l=10, r=10), xaxis_type="category",
                      legend=dict(orientation="h", y=1.15))
    st.plotly_chart(fig)
    show_table(out, int_cols=["إنتاج (كجم)", "مبيعات (كجم)"], height=240)
    xl = to_excel(f"{title} - {label}", list(out.columns), out.values.tolist(),
                  ["@", "#,##0", "#,##0"], [18, 20, 20], total_cols=[2, 3])
    c3.write("")
    c3.download_button("⬇️ تحميل Excel", xl, file_name=f"{title}.xlsx", key=f"{key}_d", mime=XLSX)


def customers_report(frame):
    key, title = "cust", "أعلى العملاء"
    st.markdown("### 🏆 " + title)
    c1, c2, c3, c4, c5 = st.columns([1.1, 1.6, 1.3, 0.8, 1])
    f = code_filter(frame[(frame["move_name"] == "مبيعات") & frame["customer"].notna()], c3, f"{key}_c")
    f, label = month_filter(f, c1, f"{key}_m")
    search = c2.text_input("🔎 بحث بالعميل", key=f"{key}_s", placeholder="اكتب جزء من الاسم")
    top_n = c4.number_input("العدد", 1, 500, 15, key=f"{key}_n")
    g = (f.groupby("customer").agg(qty=("weight_kg", "sum"), orders=("sales_order", "nunique"))
         .sort_values("qty", ascending=False))
    if g.empty:
        st.info("مفيش بيانات للفترة دي.")
        return
    out = pd.DataFrame({"م": range(1, len(g) + 1), "اسم العميل": g.index,
                        "إجمالي الكمية المباعة (كجم)": g["qty"].values,
                        "عدد أوامر البيع": g["orders"].values,
                        "من إجمالي المبيعات %": g["qty"].values / g["qty"].sum() * 100})
    out = out[smart_mask(out["اسم العميل"], search)].head(int(top_n))
    chips(f"إجمالي المبيعات: {g['qty'].sum():,.0f} كجم", f"العملاء: {len(g)}", f"المعروض: {len(out)}")
    show_table(out, int_cols=["عدد أوامر البيع"], dec_cols=["إجمالي الكمية المباعة (كجم)"],
               pct_col="من إجمالي المبيعات %", height=min(340, 60 + 34 * len(out)), name_col="اسم العميل")
    cols = list(out.columns)
    xl = to_excel(f"{title} - {label}", cols,
                  [[r[cols[0]], r[cols[1]], r[cols[2]], r[cols[3]], r[cols[4]] / 100] for _, r in out.iterrows()],
                  ["0", "@", "#,##0.00", "0", "0.0%"], [6, 50, 26, 16, 20], total_cols=[3, 4], label_col=2)
    c5.write("")
    c5.download_button("⬇️ تحميل Excel", xl, file_name=f"{title}.xlsx", key=f"{key}_d", mime=XLSX)


def show_reports(data):
    main, _ = st.columns([7, 3])  # التقارير على اليمين وبعرض أصغر
    with main:
        t1, t2, t3, t4 = st.tabs(["🏭 الإنتاج حسب الصنف", "📆 الإنتاج مقابل المبيعات", "🏆 أعلى العملاء", "🛒 المبيعات حسب الصنف"])
        with t1:
            item_report(data, "انتاج", "prod", "🏭 الإنتاج حسب الصنف", "إجمالي الكمية المنتجة (كجم)", "من إجمالي الإنتاج %")
        with t2:
            daily_report(data)
        with t3:
            customers_report(data)
        with t4:
            item_report(data, "مبيعات", "sale", "🛒 المبيعات حسب الصنف", "إجمالي الكمية المباعة (كجم)", "من إجمالي المبيعات %")


# ======================= الصفحة =======================
df = load_data()
st.title("📊 Pipes Dashboard")

min_d, max_d = df["date"].min().date(), df["date"].max().date()


def spec_options(col):
    return sorted(df[col].dropna().unique())


with st.sidebar:
    st.markdown("### 🎛️ الفلاتر")
    start = st.date_input("📅 من تاريخ", min_d, min_value=min_d, max_value=max_d, key="from_date")
    end = st.date_input("📅 إلى تاريخ", max_d, min_value=min_d, max_value=max_d, key="to_date")
    st.divider()
    names_sel = st.multiselect("📦 اسم الصنف", sorted(df["item_name"].unique()), key="f_names",
                               placeholder="اكتب أول حروف الاسم، مثال: قطر 110")
    codes_sel = st.multiselect("🔢 كود الصنف", sorted(df["item_code"].unique()), key="f_codes",
                               placeholder="اكتب أول حروف الكود، مثال: PV10")
    with st.expander("⚙️ فلاتر المواصفات (قطر / ضغط / سمك)"):
        dia = st.multiselect("القطر", spec_options("_dia"), format_func=lambda v: f"{v:g}", placeholder="الكل")
        prs = st.multiselect("الضغط (بار)", spec_options("_prs"), format_func=lambda v: f"{v:g}", placeholder="الكل")
        thk = st.multiselect("السمك", spec_options("_thk"), format_func=lambda v: f"{v:g}", placeholder="الكل")

    mask = pd.Series(True, index=df.index)
    if names_sel:
        mask &= df["item_name"].isin(names_sel)
    if codes_sel:
        mask &= df["item_code"].isin(codes_sel)
    for col, chosen in (("_dia", dia), ("_prs", prs), ("_thk", thk)):
        if chosen:
            mask &= df[col].isin(chosen)
    st.caption(f"✅ الأصناف المطابقة: {df.loc[mask, 'item_code'].nunique()} من {df['item_code'].nunique()}")

if start > end:
    st.error("تاريخ البداية لازم يكون قبل تاريخ النهاية")
    st.stop()

base = df[mask]
if base.empty:
    st.warning("مفيش أصناف مطابقة للفلاتر.")
    st.stop()
data = base[base["date"].between(pd.Timestamp(start), pd.Timestamp(end))]

tab1, tab2, tab3 = st.tabs(["🏠 الملخص التنفيذي", "💰 المبيعات", "📑 التقارير"])
with tab1:
    show_summary(data, base, (str(start), str(end), tuple(names_sel), tuple(codes_sel),
                               tuple(dia), tuple(prs), tuple(thk)))
with tab2:
    show_sales(data)
with tab3:
    show_reports(data)
