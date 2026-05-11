from __future__ import annotations

from io import BytesIO
from pathlib import Path

import pandas as pd
import streamlit as st


DATA_FILE = Path(__file__).with_name(
    "turk_vatandaslari_vizesiz_ulkeler_23_31_mayis_2026.xlsx"
)


st.set_page_config(
    page_title="Vizesiz Rota Rehberi",
    layout="wide",
)


@st.cache_data(show_spinner=False)
def load_data(data_file: Path) -> tuple[pd.DataFrame, pd.DataFrame]:
    short_list = pd.read_excel(data_file, sheet_name=0)
    full_list = pd.read_excel(data_file, sheet_name=1)

    for frame in (short_list, full_list):
        frame.columns = [str(column).strip() for column in frame.columns]
        object_columns = frame.select_dtypes(include="object").columns
        frame[object_columns] = frame[object_columns].fillna("").apply(
            lambda column: column.astype(str).str.strip()
        )

    short_list["Puan"] = pd.to_numeric(short_list["Puan"], errors="coerce").fillna(0).astype(int)
    return short_list, full_list


def normalize_text(value: object) -> str:
    return str(value).casefold().strip()


def contains_query(row: pd.Series, query: str) -> bool:
    if not query:
        return True
    text = " ".join(row.astype(str).tolist()).casefold()
    return query in text


def filter_full_list(
    data: pd.DataFrame,
    search: str,
    regions: list[str],
    statuses: list[str],
    identity_options: list[str],
    izmir_direct: list[str],
) -> pd.DataFrame:
    filtered = data.copy()

    if search:
        filtered = filtered[filtered.apply(lambda row: contains_query(row, search), axis=1)]
    if regions:
        filtered = filtered[filtered["Bölge"].isin(regions)]
    if statuses:
        filtered = filtered[filtered["Giriş statüsü (umuma mahsus T.C.)"].isin(statuses)]
    if identity_options:
        filtered = filtered[filtered["Kimlikle gidilebilir mi?"].isin(identity_options)]
    if izmir_direct:
        filtered = filtered[filtered["İzmir direkt?"].isin(izmir_direct)]

    return filtered.reset_index(drop=True)


def filter_short_list(data: pd.DataFrame, search: str, min_score: int) -> pd.DataFrame:
    filtered = data[data["Puan"] >= min_score].copy()
    if search:
        filtered = filtered[filtered.apply(lambda row: contains_query(row, search), axis=1)]
    return filtered.sort_values(["Puan", "Ülke/Bölge"], ascending=[False, True]).reset_index(drop=True)


def to_excel_bytes(frame: pd.DataFrame, sheet_name: str) -> bytes:
    output = BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        frame.to_excel(writer, index=False, sheet_name=sheet_name[:31])
    return output.getvalue()


def metric_card(label: str, value: str, help_text: str | None = None) -> None:
    st.metric(label=label, value=value, help=help_text)


def score_badge(score: int) -> str:
    return f"{score}/5"


def country_card(row: pd.Series) -> None:
    score = int(row["Puan"])
    st.markdown(
        f"""
        <div class="route-card">
            <div class="route-card__top">
                <div>
                    <div class="route-card__country">{row["Ülke/Bölge"]}</div>
                    <div class="route-card__status">{row["Statü"]}</div>
                </div>
                <div class="route-card__score" aria-label="{score} puan">{score_badge(score)}</div>
            </div>
            <div class="route-card__grid">
                <div><span>İzmir</span>{row["İzmir çıkış"]}</div>
                <div><span>İstanbul</span>{row["İstanbul çıkış"]}</div>
                <div><span>Hava</span>{row["23-31 Mayıs hava"]}</div>
                <div><span>Rota</span>{row["Ne yapılır?"]}</div>
            </div>
            <div class="route-card__why">{row["Neden önerilir?"]}</div>
            <div class="route-card__note">{row["Dikkat"]}</div>
        </div>
        """,
        unsafe_allow_html=True,
    )


def full_list_detail(row: pd.Series) -> None:
    title = f"{row['Ülke/Bölge']} · {row['Temsilî şehir/rota']}"
    with st.expander(title):
        top_cols = st.columns(4)
        top_cols[0].metric("Bölge", row["Bölge"])
        top_cols[1].metric("Giriş", row["Giriş statüsü (umuma mahsus T.C.)"])
        top_cols[2].metric("Kimlik", row["Kimlikle gidilebilir mi?"])
        top_cols[3].metric("İzmir direkt", row["İzmir direkt?"])

        detail_cols = st.columns(2)
        with detail_cols[0]:
            st.markdown("**Kalış / ön koşul**")
            st.write(row["Kalış / ön koşul"])
            st.markdown("**İzmir çıkış uçuş süresi**")
            st.write(row["İzmir çıkış uçuş süresi"])
            st.markdown("**İstanbul çıkış notu**")
            st.write(row["İstanbul çıkış notu"])
        with detail_cols[1]:
            st.markdown("**23-31 Mayıs 2026 hava**")
            st.write(row["23-31 Mayıs 2026 hava"])
            st.markdown("**Neler yapılır / tema**")
            st.write(row["Neler yapılır / tema"])
            st.markdown("**Dikkat / risk**")
            st.write(row["Dikkat / risk"])


st.markdown(
    """
    <style>
    :root {
        --route-border: rgba(31, 41, 55, .14);
        --route-muted: #596274;
        --route-panel: #ffffff;
        --route-ink: #19202e;
        --route-accent: #006b74;
        --route-warn: #8a4b00;
        --route-soft: #f6f8fb;
    }

    .block-container {
        padding-top: 2rem;
        padding-bottom: 3rem;
    }

    .app-title {
        margin-bottom: .25rem;
        font-size: clamp(2rem, 4vw, 3.8rem);
        font-weight: 800;
        color: var(--route-ink);
        letter-spacing: 0;
        line-height: 1.05;
    }

    .app-subtitle {
        max-width: 920px;
        color: var(--route-muted);
        font-size: 1.04rem;
        line-height: 1.55;
        margin-bottom: 1.1rem;
    }

    .route-card {
        border: 1px solid var(--route-border);
        border-radius: 8px;
        padding: 1rem;
        background: var(--route-panel);
        box-shadow: 0 12px 26px rgba(25, 32, 46, .06);
        height: 100%;
    }

    .route-card__top {
        display: flex;
        align-items: flex-start;
        justify-content: space-between;
        gap: .75rem;
        border-bottom: 1px solid var(--route-border);
        padding-bottom: .75rem;
        margin-bottom: .75rem;
    }

    .route-card__country {
        color: var(--route-ink);
        font-size: 1.35rem;
        font-weight: 800;
        line-height: 1.15;
    }

    .route-card__status {
        color: var(--route-accent);
        font-size: .9rem;
        font-weight: 700;
        margin-top: .25rem;
    }

    .route-card__score {
        color: #bd6f00;
        white-space: nowrap;
        font-size: .98rem;
        line-height: 1.2;
    }

    .route-card__grid {
        display: grid;
        grid-template-columns: repeat(2, minmax(0, 1fr));
        gap: .7rem .9rem;
        color: var(--route-ink);
        font-size: .92rem;
        line-height: 1.35;
    }

    .route-card__grid span {
        display: block;
        color: var(--route-muted);
        font-size: .76rem;
        font-weight: 800;
        letter-spacing: .03em;
        text-transform: uppercase;
        margin-bottom: .18rem;
    }

    .route-card__why {
        margin-top: .9rem;
        padding: .75rem;
        border-radius: 8px;
        background: var(--route-soft);
        color: var(--route-ink);
        line-height: 1.42;
    }

    .route-card__note {
        margin-top: .7rem;
        color: var(--route-warn);
        font-size: .9rem;
        line-height: 1.35;
    }

    @media (max-width: 740px) {
        .route-card__top {
            display: block;
        }

        .route-card__score {
            margin-top: .45rem;
        }

        .route-card__grid {
            grid-template-columns: 1fr;
        }
    }
    </style>
    """,
    unsafe_allow_html=True,
)


if not DATA_FILE.exists():
    st.error(f"Excel dosyası bulunamadı: {DATA_FILE.name}")
    st.stop()

short_df, full_df = load_data(DATA_FILE)

st.markdown('<div class="app-title">Vizesiz Rota Rehberi</div>', unsafe_allow_html=True)
st.markdown(
    """
    <div class="app-subtitle">
        23-31 Mayıs 2026 dönemi için Türk vatandaşlarına vizesiz, kimlikle,
        e-vizeyle veya kapıda vizeyle uygun rota seçenekleri.
    </div>
    """,
    unsafe_allow_html=True,
)

with st.sidebar:
    st.header("Filtreler")
    search = normalize_text(st.text_input("Arama", placeholder="Ülke, şehir, tema..."))
    min_score = st.slider("Minimum öneri puanı", 1, 5, 3)

    regions = st.multiselect(
        "Bölge",
        options=sorted(full_df["Bölge"].dropna().unique()),
    )
    statuses = st.multiselect(
        "Giriş statüsü",
        options=sorted(full_df["Giriş statüsü (umuma mahsus T.C.)"].dropna().unique()),
    )
    identity_options = st.multiselect(
        "Kimlikle gidilebilir mi?",
        options=sorted(full_df["Kimlikle gidilebilir mi?"].dropna().unique()),
    )
    izmir_direct = st.multiselect(
        "İzmir direkt?",
        options=sorted(full_df["İzmir direkt?"].dropna().unique()),
    )

    st.divider()
    only_identity = st.checkbox("Sadece kimlikle gidilebilenler")
    only_easy_izmir = st.checkbox("İzmir direkt veya sezonluk")

if only_identity:
    identity_options = [
        option for option in full_df["Kimlikle gidilebilir mi?"].dropna().unique() if "Evet" in option
    ]
if only_easy_izmir:
    izmir_direct = [
        option
        for option in full_df["İzmir direkt?"].dropna().unique()
        if option in {"Evet", "Evet/Sezonluk", "Kontrol edilmeli"}
    ]

filtered_full = filter_full_list(
    full_df,
    search=search,
    regions=regions,
    statuses=statuses,
    identity_options=identity_options,
    izmir_direct=izmir_direct,
)
filtered_short = filter_short_list(short_df, search=search, min_score=min_score)

metric_cols = st.columns(4)
with metric_cols[0]:
    metric_card("Tam liste", f"{len(filtered_full)} rota", f"Toplam kayıt: {len(full_df)}")
with metric_cols[1]:
    metric_card("Bölge", f"{filtered_full['Bölge'].nunique()} adet")
with metric_cols[2]:
    identity_count = filtered_full["Kimlikle gidilebilir mi?"].str.contains("Evet", na=False).sum()
    metric_card("Kimlikle", f"{identity_count} rota")
with metric_cols[3]:
    direct_count = filtered_full["İzmir direkt?"].isin(["Evet", "Evet/Sezonluk"]).sum()
    metric_card("İzmir direkt", f"{direct_count} rota")

recommended_tab, full_tab, compare_tab = st.tabs(["Öneriler", "Tam liste", "Özet"])

with recommended_tab:
    st.subheader("Kısa Liste")
    if filtered_short.empty:
        st.warning("Bu filtrelerle kısa listede sonuç yok.")
    else:
        for start in range(0, len(filtered_short), 2):
            columns = st.columns(2)
            for column, (_, row) in zip(columns, filtered_short.iloc[start : start + 2].iterrows()):
                with column:
                    country_card(row)

with full_tab:
    st.subheader("Tam Liste")
    table_columns = [
        "Bölge",
        "Ülke/Bölge",
        "Temsilî şehir/rota",
        "Giriş statüsü (umuma mahsus T.C.)",
        "Kalış / ön koşul",
        "Kimlikle gidilebilir mi?",
        "İzmir direkt?",
        "İzmir çıkış uçuş süresi",
        "İstanbul çıkış notu",
        "23-31 Mayıs 2026 hava",
        "Neler yapılır / tema",
        "Dikkat / risk",
    ]

    st.dataframe(
        filtered_full[table_columns],
        width="stretch",
        hide_index=True,
        column_config={
            "Bölge": st.column_config.TextColumn(width="medium"),
            "Ülke/Bölge": st.column_config.TextColumn(width="medium"),
            "Temsilî şehir/rota": st.column_config.TextColumn(width="medium"),
            "Giriş statüsü (umuma mahsus T.C.)": st.column_config.TextColumn(width="medium"),
            "Kalış / ön koşul": st.column_config.TextColumn(width="medium"),
            "23-31 Mayıs 2026 hava": st.column_config.TextColumn(width="large"),
            "Neler yapılır / tema": st.column_config.TextColumn(width="large"),
            "Dikkat / risk": st.column_config.TextColumn(width="large"),
        },
    )

    download_cols = st.columns([1, 1, 3])
    with download_cols[0]:
        st.download_button(
            "CSV indir",
            data=filtered_full.to_csv(index=False).encode("utf-8-sig"),
            file_name="vizesiz_rota_filtreli.csv",
            mime="text/csv",
            width="stretch",
        )
    with download_cols[1]:
        st.download_button(
            "Excel indir",
            data=to_excel_bytes(filtered_full, "Filtreli Liste"),
            file_name="vizesiz_rota_filtreli.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            width="stretch",
        )

    st.subheader("Detay Kartları")
    detail_limit = st.slider("Gösterilecek detay sayısı", 3, 30, min(10, max(3, len(filtered_full))))
    for _, row in filtered_full.head(detail_limit).iterrows():
        full_list_detail(row)

with compare_tab:
    st.subheader("Bölge Dağılımı")
    region_counts = (
        filtered_full["Bölge"]
        .value_counts()
        .rename_axis("Bölge")
        .reset_index(name="Rota sayısı")
    )
    status_counts = (
        filtered_full["Giriş statüsü (umuma mahsus T.C.)"]
        .value_counts()
        .rename_axis("Giriş statüsü")
        .reset_index(name="Rota sayısı")
    )

    chart_cols = st.columns(2)
    with chart_cols[0]:
        st.bar_chart(region_counts.set_index("Bölge"), horizontal=True)
    with chart_cols[1]:
        st.bar_chart(status_counts.head(12).set_index("Giriş statüsü"), horizontal=True)

    st.subheader("Kısa Liste Puanları")
    score_counts = (
        filtered_short["Puan"]
        .value_counts()
        .sort_index(ascending=False)
        .rename_axis("Puan")
        .reset_index(name="Rota sayısı")
    )
    st.bar_chart(score_counts.set_index("Puan"))

st.caption(f"Kaynak dosya: {DATA_FILE.name}")
