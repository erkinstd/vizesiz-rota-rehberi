from __future__ import annotations

from html import escape
from io import BytesIO
from pathlib import Path

import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st


DATA_FILE = Path(__file__).with_name("turk_vatandaslari_vizesiz_ulkeler_23_31_mayis_2026.xlsx")

SCORE_COLUMNS = [
    "Genel Rota Skoru",
    "Vize Kolaylık Skoru",
    "Ulaşım Kolaylık Skoru",
    "Hava Konfor Skoru",
    "Hazırlık Güven Skoru",
    "Deneyim Zenginliği Skoru",
]

TABLE_COLUMNS = [
    "Genel Rota Skoru",
    "Ülke/Bölge",
    "Bölge",
    "Temsilî şehir/rota",
    "Giriş Kategorisi",
    "Rota Tipi",
    "Bütçe Seviyesi",
    "Hazırlık Eforu",
    "Süre Uyumu",
    "Mayıs Uygunluğu",
    "Kimlikle gidilebilir mi?",
    "İzmir direkt?",
    "Dikkat / risk",
]

PALETTE = ["#0f3d3e", "#2f7c74", "#d98c3a", "#c94f4f", "#3f5f8f", "#7967a9", "#5b6b58", "#b15f3b"]


st.set_page_config(page_title="Vizesiz Rota Dashboard", layout="wide")


@st.cache_data(show_spinner=False)
def load_workbook(data_file: Path) -> dict[str, pd.DataFrame]:
    excel = pd.ExcelFile(data_file)

    def read_sheet(name: str, fallback: str | None = None) -> pd.DataFrame:
        sheet = name if name in excel.sheet_names else fallback
        if sheet is None or sheet not in excel.sheet_names:
            return pd.DataFrame()
        return pd.read_excel(data_file, sheet_name=sheet)

    short_list = read_sheet("Kısa Liste")
    routes = read_sheet("Dashboard Veri", "Tam Liste")
    matrix = read_sheet("Karar Matrisi", "Dashboard Veri")
    segments = read_sheet("Segment Özeti")
    sources = read_sheet("Kaynaklar")
    method = read_sheet("Metodoloji")

    for frame in [short_list, routes, matrix, segments, sources, method]:
        if frame.empty:
            continue
        frame.columns = [str(column).strip() for column in frame.columns]
        object_columns = frame.select_dtypes(include="object").columns
        frame[object_columns] = frame[object_columns].fillna("").apply(lambda column: column.astype(str).str.strip())

    for frame in [short_list, routes, matrix]:
        for column in SCORE_COLUMNS + ["Puan"]:
            if column in frame.columns:
                frame[column] = pd.to_numeric(frame[column], errors="coerce").fillna(0)

    if segments.empty and not routes.empty:
        segments = build_segments(routes)

    return {
        "short_list": short_list,
        "routes": routes,
        "matrix": matrix if not matrix.empty else routes,
        "segments": segments,
        "sources": sources,
        "method": method,
    }


def build_segments(routes: pd.DataFrame) -> pd.DataFrame:
    return (
        routes.groupby("Bölge")
        .agg(
            {
                "Ülke/Bölge": "count",
                "Genel Rota Skoru": "mean",
                "Vize Kolaylık Skoru": "mean",
                "Ulaşım Kolaylık Skoru": "mean",
                "Hava Konfor Skoru": "mean",
            }
        )
        .round(1)
        .reset_index()
        .rename(
            columns={
                "Ülke/Bölge": "Rota Sayısı",
                "Genel Rota Skoru": "Ortalama Genel Skor",
                "Vize Kolaylık Skoru": "Ortalama Vize Skoru",
                "Ulaşım Kolaylık Skoru": "Ortalama Ulaşım Skoru",
                "Hava Konfor Skoru": "Ortalama Hava Skoru",
            }
        )
    )


def normalize_text(value: object) -> str:
    return str(value or "").casefold().strip()


def filter_options(frame: pd.DataFrame, column: str) -> list[str]:
    if column not in frame.columns:
        return []
    return sorted([value for value in frame[column].dropna().unique() if str(value).strip()])


def contains_query(row: pd.Series, query: str) -> bool:
    if not query:
        return True
    return query in " ".join(row.astype(str).tolist()).casefold()


def apply_filters(
    routes: pd.DataFrame,
    search: str,
    min_score: int,
    min_weather: int,
    regions: list[str],
    entry_categories: list[str],
    route_types: list[str],
    budgets: list[str],
    efforts: list[str],
    durations: list[str],
    may_fit: list[str],
    only_identity: bool,
    only_izmir: bool,
    only_low_effort: bool,
) -> pd.DataFrame:
    filtered = routes.copy()
    if search:
        filtered = filtered[filtered.apply(lambda row: contains_query(row, search), axis=1)]
    if "Genel Rota Skoru" in filtered.columns:
        filtered = filtered[filtered["Genel Rota Skoru"] >= min_score]
    if "Hava Konfor Skoru" in filtered.columns:
        filtered = filtered[filtered["Hava Konfor Skoru"] >= min_weather]
    if regions:
        filtered = filtered[filtered["Bölge"].isin(regions)]
    if entry_categories:
        filtered = filtered[filtered["Giriş Kategorisi"].isin(entry_categories)]
    if route_types:
        filtered = filtered[filtered["Rota Tipi"].apply(lambda value: any(route_type in value for route_type in route_types))]
    if budgets:
        filtered = filtered[filtered["Bütçe Seviyesi"].isin(budgets)]
    if efforts:
        filtered = filtered[filtered["Hazırlık Eforu"].isin(efforts)]
    if durations:
        filtered = filtered[filtered["Süre Uyumu"].isin(durations)]
    if may_fit:
        filtered = filtered[filtered["Mayıs Uygunluğu"].isin(may_fit)]
    if only_identity:
        filtered = filtered[filtered["Kimlikle gidilebilir mi?"].str.contains("Evet", case=False, na=False)]
    if only_izmir:
        filtered = filtered[filtered["İzmir direkt?"].isin(["Evet", "Evet/Sezonluk"])]
    if only_low_effort:
        filtered = filtered[filtered["Hazırlık Eforu"].eq("Düşük hazırlık")]
    return filtered.sort_values("Genel Rota Skoru", ascending=False).reset_index(drop=True)


def to_excel_bytes(frame: pd.DataFrame, sheet_name: str) -> bytes:
    output = BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        frame.to_excel(writer, index=False, sheet_name=sheet_name[:31])
    return output.getvalue()


def score_color(score: float) -> str:
    if score >= 82:
        return "#2f7c74"
    if score >= 70:
        return "#d98c3a"
    return "#c94f4f"


def as_percent(score: object) -> int:
    try:
        return max(0, min(100, round(float(score))))
    except (TypeError, ValueError):
        return 0


def route_card(row: pd.Series, rank: int | None = None) -> None:
    score = float(row.get("Genel Rota Skoru", 0))
    score_width = as_percent(score)
    country = escape(str(row.get("Ülke/Bölge", "")))
    route = escape(str(row.get("Temsilî şehir/rota", row.get("Ne yapılır?", ""))))
    entry = escape(str(row.get("Giriş Kategorisi", row.get("Statü", ""))))
    route_type = escape(str(row.get("Rota Tipi", "Karma keşif")))
    budget = escape(str(row.get("Bütçe Seviyesi", "")))
    effort = escape(str(row.get("Hazırlık Eforu", "")))
    duration = escape(str(row.get("Süre Uyumu", "")))
    may_fit = escape(str(row.get("Mayıs Uygunluğu", "")))
    summary = escape(str(row.get("Karar Özeti", row.get("Neden önerilir?", ""))))
    caution = escape(str(row.get("Dikkat / risk", row.get("Dikkat", ""))))
    rank_label = f"#{rank}" if rank is not None else "Rota"

    st.markdown(
        f"""
        <article class="route-card">
            <div class="route-card__header">
                <div>
                    <div class="route-card__eyebrow">{rank_label} · {entry}</div>
                    <h3>{country}</h3>
                    <p>{route}</p>
                </div>
                <div class="score-pill" style="border-color:{score_color(score)}; color:{score_color(score)}">{score:.1f}</div>
            </div>
            <div class="scorebar"><span style="width:{score_width}%"></span></div>
            <div class="tag-row">
                <span>{route_type}</span>
                <span>{budget}</span>
                <span>{effort}</span>
                <span>{duration}</span>
                <span>{may_fit}</span>
            </div>
            <p class="route-card__summary">{summary}</p>
            <p class="route-card__caution">{caution}</p>
        </article>
        """,
        unsafe_allow_html=True,
    )


def top_routes_chart(routes: pd.DataFrame) -> go.Figure:
    chart_data = routes.head(12).sort_values("Genel Rota Skoru", ascending=True)
    fig = px.bar(
        chart_data,
        x="Genel Rota Skoru",
        y="Ülke/Bölge",
        orientation="h",
        color="Bölge",
        color_discrete_sequence=PALETTE,
        hover_data=["Giriş Kategorisi", "Rota Tipi", "Hazırlık Eforu"],
        text="Genel Rota Skoru",
    )
    fig.update_traces(texttemplate="%{text:.1f}", textposition="outside", cliponaxis=False)
    fig.update_layout(
        height=430,
        margin=dict(l=8, r=34, t=8, b=8),
        xaxis_title="Genel skor",
        yaxis_title="",
        legend_title="Bölge",
        plot_bgcolor="rgba(0,0,0,0)",
        paper_bgcolor="rgba(0,0,0,0)",
    )
    return fig


def category_donut(routes: pd.DataFrame, column: str, title: str) -> go.Figure:
    counts = routes[column].value_counts().reset_index()
    counts.columns = [column, "Rota sayısı"]
    fig = px.pie(
        counts,
        names=column,
        values="Rota sayısı",
        hole=0.58,
        color_discrete_sequence=PALETTE,
    )
    fig.update_layout(
        title=title,
        height=360,
        margin=dict(l=8, r=8, t=44, b=8),
        legend_title="",
        paper_bgcolor="rgba(0,0,0,0)",
    )
    return fig


def scatter_chart(routes: pd.DataFrame) -> go.Figure:
    fig = px.scatter(
        routes,
        x="Ulaşım Kolaylık Skoru",
        y="Hava Konfor Skoru",
        size="Genel Rota Skoru",
        color="Bölge",
        hover_name="Ülke/Bölge",
        hover_data=["Giriş Kategorisi", "Rota Tipi", "Bütçe Seviyesi", "Hazırlık Eforu"],
        color_discrete_sequence=PALETTE,
        size_max=34,
    )
    fig.update_layout(
        height=430,
        margin=dict(l=8, r=8, t=8, b=8),
        xaxis_title="Ulaşım kolaylığı",
        yaxis_title="Hava konforu",
        legend_title="Bölge",
        plot_bgcolor="rgba(0,0,0,0)",
        paper_bgcolor="rgba(0,0,0,0)",
    )
    fig.update_xaxes(range=[0, 105], gridcolor="rgba(15,61,62,.08)")
    fig.update_yaxes(range=[0, 105], gridcolor="rgba(15,61,62,.08)")
    return fig


def radar_chart(routes: pd.DataFrame) -> go.Figure:
    categories = [
        "Vize",
        "Ulaşım",
        "Hava",
        "Hazırlık",
        "Deneyim",
    ]
    columns = [
        "Vize Kolaylık Skoru",
        "Ulaşım Kolaylık Skoru",
        "Hava Konfor Skoru",
        "Hazırlık Güven Skoru",
        "Deneyim Zenginliği Skoru",
    ]
    fig = go.Figure()
    for _, row in routes.iterrows():
        values = [float(row[column]) for column in columns]
        fig.add_trace(
            go.Scatterpolar(
                r=values + [values[0]],
                theta=categories + [categories[0]],
                name=str(row["Ülke/Bölge"]),
                fill="toself" if len(routes) == 1 else None,
                opacity=0.72,
            )
        )
    fig.update_layout(
        height=480,
        margin=dict(l=32, r=32, t=16, b=16),
        polar=dict(radialaxis=dict(visible=True, range=[0, 100])),
        paper_bgcolor="rgba(0,0,0,0)",
        showlegend=True,
    )
    return fig


def render_detail(row: pd.Series) -> None:
    with st.expander(f"{row['Ülke/Bölge']} · {row['Temsilî şehir/rota']}"):
        metric_cols = st.columns(5)
        metric_cols[0].metric("Genel", f"{row['Genel Rota Skoru']:.1f}", border=True)
        metric_cols[1].metric("Vize", f"{row['Vize Kolaylık Skoru']:.0f}", border=True)
        metric_cols[2].metric("Ulaşım", f"{row['Ulaşım Kolaylık Skoru']:.0f}", border=True)
        metric_cols[3].metric("Hava", f"{row['Hava Konfor Skoru']:.0f}", border=True)
        metric_cols[4].metric("Hazırlık", f"{row['Hazırlık Güven Skoru']:.0f}", border=True)

        left, right = st.columns([1.05, 1])
        with left:
            st.markdown("**Karar özeti**")
            st.write(row["Karar Özeti"])
            st.markdown("**Hazırlık kontrol listesi**")
            st.write(row["Hazırlık Kontrol Listesi"])
            st.markdown("**Dikkat / risk**")
            st.write(row["Dikkat / risk"])
        with right:
            st.markdown("**Giriş ve kalış**")
            st.write(row["Giriş statüsü (umuma mahsus T.C.)"])
            st.caption(row["Kalış / ön koşul"])
            st.markdown("**Uçuş notları**")
            st.write(f"İzmir: {row['İzmir çıkış uçuş süresi']}")
            st.write(f"İstanbul: {row['İstanbul çıkış notu']}")
            st.markdown("**Hava ve tema**")
            st.write(row["23-31 Mayıs 2026 hava"])
            st.write(row["Neler yapılır / tema"])


def render_css() -> None:
    st.markdown(
        """
        <style>
        :root {
            --ink: #162126;
            --muted: #627071;
            --panel: #ffffff;
            --line: rgba(22, 33, 38, .12);
            --teal: #0f3d3e;
            --mint: #2f7c74;
            --amber: #d98c3a;
            --coral: #c94f4f;
            --mist: #f5f7f6;
        }

        .stApp {
            background:
                linear-gradient(180deg, #f5f7f6 0%, #eef4f2 42%, #f9faf8 100%);
            color: var(--ink);
        }

        .block-container {
            padding-top: 3.25rem;
            padding-bottom: 3rem;
            max-width: 1420px;
        }

        .dashboard-hero {
            border: 1px solid rgba(255,255,255,.22);
            border-radius: 8px;
            padding: 1.35rem 1.45rem;
            margin-top: .6rem;
            margin-bottom: 1rem;
            background:
                linear-gradient(135deg, #0f3d3e 0%, #205d59 54%, #d98c3a 145%);
            color: #fff;
            box-shadow: 0 18px 42px rgba(15, 61, 62, .16);
        }

        .dashboard-hero__grid {
            display: grid;
            grid-template-columns: minmax(0, 1fr) auto;
            gap: 1rem;
            align-items: end;
        }

        .dashboard-hero__kicker {
            margin: 0 0 .28rem;
            font-size: .78rem;
            font-weight: 800;
            letter-spacing: .08em;
            text-transform: uppercase;
            opacity: .76;
        }

        .dashboard-hero h1 {
            margin: 0;
            font-size: clamp(2rem, 4vw, 3.7rem);
            line-height: 1.02;
            letter-spacing: 0;
        }

        .dashboard-hero p {
            max-width: 920px;
            margin: .55rem 0 0;
            color: rgba(255,255,255,.84);
            line-height: 1.55;
            font-size: 1rem;
        }

        .dashboard-hero__date {
            min-width: 190px;
            padding: .75rem .85rem;
            border: 1px solid rgba(255,255,255,.24);
            border-radius: 8px;
            background: rgba(255,255,255,.1);
            text-align: right;
        }

        .dashboard-hero__date span {
            display: block;
            font-size: .76rem;
            opacity: .76;
        }

        .dashboard-hero__date strong {
            display: block;
            font-size: 1.05rem;
            margin-top: .1rem;
        }

        .section-title {
            margin: .6rem 0 .45rem;
            font-size: 1.16rem;
            font-weight: 800;
            color: var(--ink);
        }

        .route-card {
            height: 100%;
            padding: 1rem;
            border: 1px solid var(--line);
            border-radius: 8px;
            background: rgba(255,255,255,.92);
            box-shadow: 0 10px 26px rgba(22, 33, 38, .07);
        }

        .route-card__header {
            display: flex;
            justify-content: space-between;
            gap: .9rem;
            align-items: flex-start;
        }

        .route-card__eyebrow {
            color: var(--mint);
            font-size: .74rem;
            font-weight: 900;
            letter-spacing: .05em;
            text-transform: uppercase;
        }

        .route-card h3 {
            margin: .25rem 0 .18rem;
            color: var(--ink);
            font-size: 1.38rem;
            line-height: 1.16;
            letter-spacing: 0;
        }

        .route-card p {
            margin: 0;
            color: var(--muted);
            line-height: 1.42;
        }

        .score-pill {
            min-width: 58px;
            padding: .35rem .48rem;
            border: 1px solid;
            border-radius: 8px;
            text-align: center;
            font-weight: 900;
            background: #fff;
        }

        .scorebar {
            height: 8px;
            margin: .85rem 0;
            border-radius: 999px;
            background: #e7ecea;
            overflow: hidden;
        }

        .scorebar span {
            display: block;
            height: 100%;
            border-radius: inherit;
            background: linear-gradient(90deg, var(--mint), var(--amber));
        }

        .tag-row {
            display: flex;
            flex-wrap: wrap;
            gap: .35rem;
            margin-bottom: .75rem;
        }

        .tag-row span {
            padding: .25rem .45rem;
            border: 1px solid rgba(47, 124, 116, .18);
            border-radius: 999px;
            color: var(--teal);
            background: #eff7f5;
            font-size: .76rem;
            font-weight: 700;
        }

        .route-card__summary {
            color: var(--ink) !important;
            font-size: .93rem;
        }

        .route-card__caution {
            margin-top: .65rem !important;
            color: #8a4b00 !important;
            font-size: .86rem;
        }

        .callout {
            border-left: 4px solid var(--amber);
            border-radius: 8px;
            padding: .78rem .92rem;
            background: #fff7ec;
            color: #593814;
            line-height: 1.45;
        }

        div[data-testid="stMetric"] {
            background: rgba(255,255,255,.82);
            border-color: var(--line);
            border-radius: 8px;
            box-shadow: 0 6px 16px rgba(22, 33, 38, .04);
        }

        @media (max-width: 780px) {
            .dashboard-hero__grid {
                grid-template-columns: 1fr;
            }
            .dashboard-hero__date {
                text-align: left;
            }
            .route-card__header {
                display: block;
            }
            .score-pill {
                margin-top: .55rem;
            }
        }
        </style>
        """,
        unsafe_allow_html=True,
    )


if not DATA_FILE.exists():
    st.error(f"Excel dosyası bulunamadı: {DATA_FILE.name}")
    st.stop()

render_css()
data = load_workbook(DATA_FILE)
routes_df = data["routes"]
short_df = data["short_list"]
segments_df = data["segments"]
sources_df = data["sources"]
method_df = data["method"]

if routes_df.empty:
    st.error("Dashboard verisi okunamadı. Excel dosyasındaki sayfaları kontrol edin.")
    st.stop()

last_checked = routes_df.get("Son Kontrol Tarihi", pd.Series([""])).dropna().astype(str)
last_checked_label = last_checked.iloc[0] if not last_checked.empty else "Belirtilmedi"

st.markdown(
    f"""
    <section class="dashboard-hero">
        <div class="dashboard-hero__grid">
            <div>
                <div class="dashboard-hero__kicker">23-31 Mayıs 2026 · Türk vatandaşları için rota kararı</div>
                <h1>Vizesiz Rota Dashboard</h1>
                <p>
                    Vize kolaylığı, İzmir/İstanbul ulaşımı, hava konforu, hazırlık eforu ve deneyim zenginliğini
                    tek ekranda karşılaştıran zenginleştirilmiş karar paneli.
                </p>
            </div>
            <div class="dashboard-hero__date">
                <span>Son veri kontrolü</span>
                <strong>{escape(last_checked_label)}</strong>
            </div>
        </div>
    </section>
    """,
    unsafe_allow_html=True,
)

with st.sidebar:
    st.header("Filtreler")
    search_query = normalize_text(st.text_input("Arama", placeholder="Ülke, şehir, tema, risk..."))
    min_score = st.slider("Minimum genel skor", 0, 100, 60)
    min_weather = st.slider("Minimum hava konforu", 0, 100, 0)

    regions = st.multiselect("Bölge", filter_options(routes_df, "Bölge"))
    entry_categories = st.multiselect("Giriş kategorisi", filter_options(routes_df, "Giriş Kategorisi"))

    all_route_tags = sorted(
        {
            tag.strip()
            for value in routes_df["Rota Tipi"].dropna().astype(str)
            for tag in value.split(",")
            if tag.strip()
        }
    )
    route_types = st.multiselect("Rota tipi", all_route_tags)
    budgets = st.multiselect("Bütçe seviyesi", filter_options(routes_df, "Bütçe Seviyesi"))
    efforts = st.multiselect("Hazırlık eforu", filter_options(routes_df, "Hazırlık Eforu"))
    durations = st.multiselect("Süre uyumu", filter_options(routes_df, "Süre Uyumu"))
    may_fit = st.multiselect("Mayıs uygunluğu", filter_options(routes_df, "Mayıs Uygunluğu"))

    st.divider()
    only_identity = st.checkbox("Sadece kimlikle gidilebilenler")
    only_izmir = st.checkbox("İzmir direkt veya sezonluk")
    only_low_effort = st.checkbox("Düşük hazırlık eforu")

filtered_routes = apply_filters(
    routes_df,
    search=search_query,
    min_score=min_score,
    min_weather=min_weather,
    regions=regions,
    entry_categories=entry_categories,
    route_types=route_types,
    budgets=budgets,
    efforts=efforts,
    durations=durations,
    may_fit=may_fit,
    only_identity=only_identity,
    only_izmir=only_izmir,
    only_low_effort=only_low_effort,
)

if filtered_routes.empty:
    st.warning("Bu filtrelerle sonuç bulunamadı. Filtreleri biraz gevşetip tekrar deneyin.")
    st.stop()

score_series = filtered_routes["Genel Rota Skoru"]
top_route = filtered_routes.iloc[0]
identity_count = filtered_routes["Kimlikle gidilebilir mi?"].str.contains("Evet", case=False, na=False).sum()
direct_count = filtered_routes["İzmir direkt?"].isin(["Evet", "Evet/Sezonluk"]).sum()

metric_cols = st.columns(5)
metric_cols[0].metric("Filtreli rota", f"{len(filtered_routes)}", f"{len(routes_df)} toplam", border=True)
metric_cols[1].metric("Ortalama skor", f"{score_series.mean():.1f}", f"en yüksek {score_series.max():.1f}", border=True)
metric_cols[2].metric("Lider rota", str(top_route["Ülke/Bölge"]), f"{top_route['Genel Rota Skoru']:.1f} skor", border=True)
metric_cols[3].metric("Kimlikle giriş", f"{identity_count}", "filtreli sonuç", border=True)
metric_cols[4].metric("İzmir direkt", f"{direct_count}", "direkt/sezonluk", border=True)

overview_tab, cards_tab, explorer_tab, compare_tab, method_tab = st.tabs(
    ["Genel Bakış", "Öneri Kartları", "Rota Explorer", "Karşılaştır", "Kaynak & Metodoloji"]
)

with overview_tab:
    left, right = st.columns([1.38, 1])
    with left:
        st.markdown('<div class="section-title">En Güçlü Rotalar</div>', unsafe_allow_html=True)
        st.plotly_chart(top_routes_chart(filtered_routes), width="stretch", config={"displayModeBar": False})
    with right:
        st.markdown('<div class="section-title">Giriş Kolaylığı</div>', unsafe_allow_html=True)
        st.plotly_chart(category_donut(filtered_routes, "Giriş Kategorisi", ""), width="stretch", config={"displayModeBar": False})

    st.markdown('<div class="section-title">Ulaşım x Hava Konforu Haritası</div>', unsafe_allow_html=True)
    st.plotly_chart(scatter_chart(filtered_routes), width="stretch", config={"displayModeBar": False})

    st.markdown('<div class="section-title">Bölge Segmentleri</div>', unsafe_allow_html=True)
    visible_segments = build_segments(filtered_routes)
    st.dataframe(
        visible_segments,
        width="stretch",
        hide_index=True,
        column_config={
            "Ortalama Genel Skor": st.column_config.ProgressColumn(min_value=0, max_value=100, format="%.1f"),
            "Ortalama Vize Skoru": st.column_config.ProgressColumn(min_value=0, max_value=100, format="%.1f"),
            "Ortalama Ulaşım Skoru": st.column_config.ProgressColumn(min_value=0, max_value=100, format="%.1f"),
            "Ortalama Hava Skoru": st.column_config.ProgressColumn(min_value=0, max_value=100, format="%.1f"),
        },
    )

with cards_tab:
    st.markdown('<div class="section-title">Öncelikli Karar Kartları</div>', unsafe_allow_html=True)
    card_min_score = st.slider(
        "Kart minimum genel skoru",
        0,
        100,
        max(60, min_score),
        help="Kartlarda kullanılan ana skor artık 100 üzerinden hesaplanan Genel Rota Skoru.",
        key="card_min_score",
    )
    card_limit = st.slider("Gösterilecek kart sayısı", 6, 24, 12, step=3, key="card_limit")
    card_source = short_df.copy()
    if not card_source.empty and "Puan" in card_source.columns:
        card_source = card_source[card_source["Ülke/Bölge"].isin(filtered_routes["Ülke/Bölge"])]
        if "Genel Rota Skoru" in card_source.columns:
            card_source = card_source[card_source["Genel Rota Skoru"] >= card_min_score]
            card_source = card_source.sort_values(["Genel Rota Skoru", "Puan"], ascending=[False, False])
        else:
            card_source = card_source.sort_values("Puan", ascending=False)
    else:
        card_source = filtered_routes[filtered_routes["Genel Rota Skoru"] >= card_min_score].head(24)

    if card_source.empty:
        st.info("Bu skor eşiğiyle kısa liste boş kaldı; filtreli tam listedeki en güçlü rotalar gösteriliyor.")
        card_source = filtered_routes.head(card_limit)

    card_source = card_source.head(card_limit)

    for start in range(0, len(card_source), 3):
        cols = st.columns(3)
        for offset, (_, row) in enumerate(card_source.iloc[start : start + 3].iterrows(), start=1):
            with cols[offset - 1]:
                route_card(row, rank=start + offset)

with explorer_tab:
    st.markdown('<div class="section-title">Filtreli Veri Tablosu</div>', unsafe_allow_html=True)
    table_cols = [column for column in TABLE_COLUMNS if column in filtered_routes.columns]
    st.dataframe(
        filtered_routes[table_cols],
        width="stretch",
        hide_index=True,
        column_config={
            "Genel Rota Skoru": st.column_config.ProgressColumn(min_value=0, max_value=100, format="%.1f"),
            "Dikkat / risk": st.column_config.TextColumn(width="large"),
            "Temsilî şehir/rota": st.column_config.TextColumn(width="medium"),
        },
    )

    download_cols = st.columns([1, 1, 3])
    with download_cols[0]:
        st.download_button(
            "CSV indir",
            data=filtered_routes.to_csv(index=False).encode("utf-8-sig"),
            file_name="vizesiz_rota_dashboard_filtreli.csv",
            mime="text/csv",
            width="stretch",
            icon=":material/download:",
        )
    with download_cols[1]:
        st.download_button(
            "Excel indir",
            data=to_excel_bytes(filtered_routes, "Filtreli Dashboard"),
            file_name="vizesiz_rota_dashboard_filtreli.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            width="stretch",
            icon=":material/download:",
        )

    st.markdown('<div class="section-title">Detay İncelemesi</div>', unsafe_allow_html=True)
    detail_limit = st.slider("Gösterilecek detay sayısı", 3, 25, min(8, max(3, len(filtered_routes))))
    for _, row in filtered_routes.head(detail_limit).iterrows():
        render_detail(row)

with compare_tab:
    st.markdown('<div class="section-title">Rota Karşılaştırma</div>', unsafe_allow_html=True)
    default_countries = filtered_routes["Ülke/Bölge"].head(3).tolist()
    selected_countries = st.multiselect(
        "Karşılaştırılacak ülkeler",
        filtered_routes["Ülke/Bölge"].tolist(),
        default=default_countries,
        max_selections=5,
    )
    compared = filtered_routes[filtered_routes["Ülke/Bölge"].isin(selected_countries)]
    if compared.empty:
        st.info("Karşılaştırma için en az bir rota seçin.")
    else:
        chart_col, table_col = st.columns([1.12, 1])
        with chart_col:
            st.plotly_chart(radar_chart(compared), width="stretch", config={"displayModeBar": False})
        with table_col:
            st.dataframe(
                compared[
                    [
                        "Ülke/Bölge",
                        "Genel Rota Skoru",
                        "Giriş Kategorisi",
                        "Rota Tipi",
                        "Bütçe Seviyesi",
                        "Hazırlık Eforu",
                        "Süre Uyumu",
                    ]
                ],
                width="stretch",
                hide_index=True,
                column_config={
                    "Genel Rota Skoru": st.column_config.ProgressColumn(min_value=0, max_value=100, format="%.1f"),
                },
            )
            for _, row in compared.iterrows():
                st.markdown(f"**{row['Ülke/Bölge']}**")
                st.write(row["Karar Özeti"])

with method_tab:
    st.markdown('<div class="section-title">Kaynaklar</div>', unsafe_allow_html=True)
    st.markdown(
        """
        <div class="callout">
            Vize, transit, pasaport geçerliliği ve sağlık koşulları dinamik değişebilir.
            Rezervasyon öncesinde resmi kaynaklardan tekrar kontrol etmek gerekir.
        </div>
        """,
        unsafe_allow_html=True,
    )
    if not sources_df.empty:
        st.dataframe(
            sources_df,
            width="stretch",
            hide_index=True,
            column_config={
                "URL": st.column_config.LinkColumn("URL"),
                "Not": st.column_config.TextColumn(width="large"),
                "Kapsam": st.column_config.TextColumn(width="large"),
            },
        )
    if not method_df.empty:
        st.markdown('<div class="section-title">Skorlama Metodolojisi</div>', unsafe_allow_html=True)
        st.dataframe(method_df, width="stretch", hide_index=True)
    if not segments_df.empty:
        st.markdown('<div class="section-title">Excel Segment Özeti</div>', unsafe_allow_html=True)
        st.dataframe(segments_df, width="stretch", hide_index=True)

st.caption(f"Kaynak dosya: {DATA_FILE.name}")
