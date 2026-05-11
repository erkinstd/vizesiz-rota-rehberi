from __future__ import annotations

import re
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter


DATA_FILE = Path("turk_vatandaslari_vizesiz_ulkeler_23_31_mayis_2026.xlsx")
LAST_CHECKED = "2026-05-11"


def clean_text(value: object) -> str:
    return str(value or "").casefold()


def clamp(value: float, lower: int = 0, upper: int = 100) -> int:
    return int(max(lower, min(upper, round(value))))


def visa_score(status: str, identity: str) -> int:
    text = clean_text(f"{status} {identity}")
    if "kimlikle" in text:
        return 100
    if "tam vizesiz" in text:
        return 92
    if "vizesiz +" in text or "dijital" in text or "k-eta" in text:
        return 82
    if "ücretsiz giriş" in text or "fiilen vizesiz" in text:
        return 80
    if "kapıda" in text and "e-vize" in text:
        return 72
    if "kapıda" in text or "varışta" in text or "kaşe" in text:
        return 70
    if "e-vize" in text or "eta" in text or "seyahat yetkisi" in text:
        return 64
    if "şartlı" in text:
        return 56
    return 50


def entry_category(status: str, identity: str) -> str:
    text = clean_text(f"{status} {identity}")
    if "kimlikle" in text:
        return "Kimlikle en kolay giriş"
    if "tam vizesiz" in text:
        return "Tam vizesiz"
    if "vizesiz +" in text:
        return "Vizesiz ama ön kayıtlı"
    if "kapıda" in text or "varışta" in text or "kaşe" in text:
        return "Kapıda/varışta işlemli"
    if "e-vize" in text or "eta" in text or "seyahat yetkisi" in text:
        return "Online izin/e-vize gerekli"
    return "Ek kontrol gerekli"


def extract_hours(text: str) -> float | None:
    text = clean_text(text).replace(",", ".")
    hours: list[float] = []
    for match in re.finditer(r"(\d+(?:\.\d+)?)\s*s", text):
        hours.append(float(match.group(1)))
    for match in re.finditer(r"(\d+)\s*-\s*(\d+)s", text):
        hours.extend([float(match.group(1)), float(match.group(2))])
    return min(hours) if hours else None


def flight_score(row: pd.Series) -> int:
    direct = clean_text(row["İzmir direkt?"])
    izmir_note = clean_text(row["İzmir çıkış uçuş süresi"])
    ist_note = clean_text(row["İstanbul çıkış notu"])

    if direct == "evet":
        score = 96
    elif "evet/sezonluk" in direct:
        score = 88
    elif "kontrol" in direct:
        score = 72
    elif "genelde hayır" in direct:
        score = 54
    else:
        score = 42

    hours = extract_hours(izmir_note) or extract_hours(ist_note)
    if hours is not None:
        if hours <= 2.5:
            score += 10
        elif hours <= 5:
            score += 4
        elif hours >= 12:
            score -= 18
        elif hours >= 8:
            score -= 10

    if "direkt" in ist_note:
        score += 4
    if "aktarmalı" in izmir_note:
        score -= 3

    return clamp(score)


def weather_score(text: str) -> int:
    raw = clean_text(text)
    score = 76
    temps = [int(value) for value in re.findall(r"(\d+)\s*°?c", raw)]
    if temps:
        high = max(temps)
        low = min(temps)
        if 18 <= high <= 29:
            score += 10
        if high >= 32:
            score -= 12
        if low <= 8:
            score -= 7
    if any(word in raw for word in ["güneşli", "parçalı", "ılık", "keyifli", "iyi ilkbahar"]):
        score += 8
    if any(word in raw for word in ["yağmur", "sağanak", "gök gürültülü"]):
        score -= 12
    if any(word in raw for word in ["rüzgarlı", "çok bulutlu", "serin"]):
        score -= 4
    if "sıcak" in raw or "kuru" in raw:
        score -= 3
    return clamp(score)


def risk_score(row: pd.Series) -> int:
    text = clean_text(
        " ".join(
            [
                row["Dikkat / risk"],
                row["Kalış / ön koşul"],
                row["Giriş statüsü (umuma mahsus T.C.)"],
            ]
        )
    )
    score = 86
    penalties = {
        "sigorta": 8,
        "belge": 7,
        "kayıt": 8,
        "e-vize": 6,
        "eta": 6,
        "seyahat yetkisi": 6,
        "dolandırıcılık": 14,
        "güvenlik": 14,
        "transdinyester": 18,
        "yağmur": 5,
        "sıcak": 5,
        "pahalanabilir": 6,
        "dolar": 5,
        "soldan trafik": 6,
        "kumar": 6,
        "sarı humma": 16,
        "aşı": 12,
        "uzak": 5,
        "vize": 5,
        "şartlı": 10,
    }
    for word, penalty in penalties.items():
        if word in text:
            score -= penalty
    return clamp(score, 20, 100)


def experience_score(theme: str, route: str) -> int:
    text = clean_text(f"{theme} {route}")
    keywords = [
        "unesco",
        "plaj",
        "sahil",
        "doğa",
        "müze",
        "gece",
        "tarihi",
        "şehir",
        "yemek",
        "kültür",
        "ada",
        "çöl",
        "şarap",
    ]
    hits = sum(1 for word in keywords if word in text)
    return clamp(58 + hits * 6, 45, 96)


def theme_type(theme: str, country: str = "") -> str:
    text = clean_text(f"{theme} {country}")
    tags: list[str] = []
    rules = [
        ("Deniz ve sahil", ["plaj", "sahil", "ada", "körfez", "deniz", "maldiv", "seyşel", "mauritius", "kktc"]),
        ("Kültür ve tarih", ["unesco", "tarihi", "müze", "eski şehir", "osmanlı", "savaş tarihi", "medina"]),
        ("Doğa ve macera", ["doğa", "kanyon", "dağ", "yürüyüş", "safari", "volkan", "çöl"]),
        ("Şehir kaçamağı", ["kafe", "şehir", "başkent", "bulvar", "mahalle", "gece hayatı"]),
        ("Gastronomi", ["yemek", "kahve", "şarap", "kültürü"]),
        ("Gece hayatı", ["gece hayatı", "casino", "kumar"]),
    ]
    for tag, words in rules:
        if any(word in text for word in words):
            tags.append(tag)
    return ", ".join(tags[:3]) if tags else "Karma keşif"


def budget_level(row: pd.Series) -> str:
    region = clean_text(row["Bölge"])
    country = clean_text(row["Ülke/Bölge"])
    premium = ["maldiv", "seyşel", "singapur", "japonya", "güney kore", "katar", "bahamalar", "barbados", "fiji", "vanuatu"]
    economy = ["arnavutluk", "bosna", "kosova", "kuzey makedonya", "sırbistan", "moldova", "gürcistan", "azerbaycan", "özbekistan", "tunus"]
    if any(word in country for word in premium) or "okyanusya" in region or "amerika" in region:
        return "Premium"
    if any(word in country for word in economy) or "balkan" in region or "kafkasya" in region:
        return "Ekonomik-Orta"
    if "afrika" in region or "güneydoğu asya" in region:
        return "Orta"
    return "Orta-Premium"


def effort_level(visa: int, flight: int, risk: int) -> str:
    average = (visa + flight + risk) / 3
    if average >= 84:
        return "Düşük hazırlık"
    if average >= 68:
        return "Orta hazırlık"
    return "Yüksek hazırlık"


def trip_profile(row: pd.Series, flight: int, theme: str) -> str:
    if "Kimlikle" in row["Giriş Kategorisi"] and flight >= 70:
        return "İlk kez yurt dışı / hızlı kaçamak"
    if "Deniz" in theme:
        return "Deniz tatili ve rahat tempo"
    if "Doğa" in theme:
        return "Doğa, rota ve keşif odaklı"
    if flight < 50:
        return "Uzak rota / güçlü deneyim"
    if "Kültür" in theme:
        return "Kültür ve şehir keşfi"
    return "Esnek şehir kaçamağı"


def trip_duration_fit(flight: int, region: str) -> str:
    region_text = clean_text(region)
    if flight >= 78:
        return "3-5 gün için uygun"
    if "amerika" in region_text or "okyanusya" in region_text or flight < 48:
        return "7-9 gün daha mantıklı"
    return "5-7 gün ideal"


def prep_checklist(row: pd.Series) -> str:
    status = clean_text(row["Giriş statüsü (umuma mahsus T.C.)"])
    identity = clean_text(row["Kimlikle gidilebilir mi?"])
    note = clean_text(row["Dikkat / risk"])
    items = ["Pasaport/kimlik geçerliliğini kontrol et"]
    if "kimlikle" in status or "evet" in identity:
        items.append("Yeni tip T.C. kimlik kartını hazırla")
    if "e-vize" in status or "eta" in status or "k-eta" in status or "seyahat yetkisi" in status:
        items.append("Online izin/e-vize başvurusunu uçuş öncesi tamamla")
    if "kapıda" in status or "varışta" in status:
        items.append("Varışta vize/harç için evrak ve ödeme hazırlığı yap")
    if "sigorta" in note:
        items.append("Seyahat sağlık/kaza sigortasını yazdır veya PDF hazır tut")
    if "araç" in note:
        items.append("Araç kiralama ve trafik yönü kurallarını kontrol et")
    items.append("Gidiş-dönüş bilet, konaklama ve yeterli bakiye belgelerini sakla")
    return "; ".join(dict.fromkeys(items))


def source_note(_: pd.Series) -> str:
    return "T.C. Dışişleri vize sayfası ve IATA Travel Centre ile seyahat öncesi yeniden teyit önerilir."


def style_workbook(path: Path) -> None:
    workbook = load_workbook(path)
    header_fill = PatternFill(fill_type="solid", fgColor="0F3D3E")
    header_font = Font(color="FFFFFF", bold=True)
    subtle_fill = PatternFill(fill_type="solid", fgColor="E7F2F0")

    for worksheet in workbook.worksheets:
        worksheet.freeze_panes = "A2"
        worksheet.auto_filter.ref = worksheet.dimensions
        for cell in worksheet[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        for row in worksheet.iter_rows(min_row=2):
            for cell in row:
                cell.alignment = Alignment(vertical="top", wrap_text=True)
        for col_idx, column_cells in enumerate(worksheet.columns, start=1):
            max_length = 0
            for cell in list(column_cells)[:80]:
                value = "" if cell.value is None else str(cell.value)
                max_length = max(max_length, min(len(value), 60))
            worksheet.column_dimensions[get_column_letter(col_idx)].width = max(12, min(max_length + 2, 42))
        for row_idx in range(2, min(worksheet.max_row, 40) + 1, 2):
            for cell in worksheet[row_idx]:
                cell.fill = subtle_fill

    workbook.save(path)


def main() -> None:
    short_df = pd.read_excel(DATA_FILE, sheet_name="Kısa Liste")
    full_df = pd.read_excel(DATA_FILE, sheet_name="Tam Liste")

    for frame in (short_df, full_df):
        frame.columns = [str(column).strip() for column in frame.columns]
        object_columns = frame.select_dtypes(include="object").columns
        frame[object_columns] = frame[object_columns].fillna("").apply(lambda column: column.astype(str).str.strip())

    base_short_columns = [
        "Puan",
        "Ülke/Bölge",
        "Statü",
        "İzmir çıkış",
        "İstanbul çıkış",
        "23-31 Mayıs hava",
        "Ne yapılır?",
        "Neden önerilir?",
        "Dikkat",
    ]
    base_full_columns = [
        "Bölge",
        "Ülke/Bölge",
        "Temsilî şehir/rota",
        "Giriş statüsü (umuma mahsus T.C.)",
        "Kalış / ön koşul",
        "Kimlikle gidilebilir mi?",
        "İzmir çıkış uçuş süresi",
        "İzmir direkt?",
        "İstanbul çıkış notu",
        "23-31 Mayıs 2026 hava",
        "Neler yapılır / tema",
        "Dikkat / risk",
    ]
    short_df = short_df[[column for column in base_short_columns if column in short_df.columns]]
    full_df = full_df[[column for column in base_full_columns if column in full_df.columns]]

    enriched = full_df.copy()
    enriched["Giriş Kategorisi"] = enriched.apply(
        lambda row: entry_category(row["Giriş statüsü (umuma mahsus T.C.)"], row["Kimlikle gidilebilir mi?"]),
        axis=1,
    )
    enriched["Vize Kolaylık Skoru"] = enriched.apply(
        lambda row: visa_score(row["Giriş statüsü (umuma mahsus T.C.)"], row["Kimlikle gidilebilir mi?"]),
        axis=1,
    )
    enriched["Ulaşım Kolaylık Skoru"] = enriched.apply(flight_score, axis=1)
    enriched["Hava Konfor Skoru"] = enriched["23-31 Mayıs 2026 hava"].apply(weather_score)
    enriched["Hazırlık Güven Skoru"] = enriched.apply(risk_score, axis=1)
    enriched["Deneyim Zenginliği Skoru"] = enriched.apply(
        lambda row: experience_score(row["Neler yapılır / tema"], row["Temsilî şehir/rota"]),
        axis=1,
    )
    enriched["Genel Rota Skoru"] = (
        enriched["Vize Kolaylık Skoru"] * 0.26
        + enriched["Ulaşım Kolaylık Skoru"] * 0.24
        + enriched["Hava Konfor Skoru"] * 0.18
        + enriched["Hazırlık Güven Skoru"] * 0.14
        + enriched["Deneyim Zenginliği Skoru"] * 0.18
    ).round(1)
    enriched["Rota Tipi"] = enriched.apply(lambda row: theme_type(row["Neler yapılır / tema"], row["Ülke/Bölge"]), axis=1)
    enriched["Bütçe Seviyesi"] = enriched.apply(budget_level, axis=1)
    enriched["Hazırlık Eforu"] = enriched.apply(
        lambda row: effort_level(row["Vize Kolaylık Skoru"], row["Ulaşım Kolaylık Skoru"], row["Hazırlık Güven Skoru"]),
        axis=1,
    )
    enriched["Seyahat Profili"] = enriched.apply(
        lambda row: trip_profile(row, row["Ulaşım Kolaylık Skoru"], row["Rota Tipi"]),
        axis=1,
    )
    enriched["Süre Uyumu"] = enriched.apply(lambda row: trip_duration_fit(row["Ulaşım Kolaylık Skoru"], row["Bölge"]), axis=1)
    enriched["Mayıs Uygunluğu"] = enriched["Hava Konfor Skoru"].apply(
        lambda score: "Çok iyi" if score >= 82 else "İyi" if score >= 70 else "Dikkatli planla"
    )
    enriched["Hazırlık Kontrol Listesi"] = enriched.apply(prep_checklist, axis=1)
    enriched["Karar Özeti"] = enriched.apply(
        lambda row: (
            f"{row['Ülke/Bölge']}: {row['Giriş Kategorisi']}; "
            f"{row['Rota Tipi']}; {row['Seyahat Profili']}. "
            f"Hazırlık: {row['Hazırlık Eforu']}"
        ),
        axis=1,
    )
    enriched["Kaynak Kontrol Notu"] = enriched.apply(source_note, axis=1)
    enriched["Son Kontrol Tarihi"] = LAST_CHECKED

    lookup_columns = [
        "Ülke/Bölge",
        "Genel Rota Skoru",
        "Vize Kolaylık Skoru",
        "Ulaşım Kolaylık Skoru",
        "Hava Konfor Skoru",
        "Rota Tipi",
        "Bütçe Seviyesi",
        "Hazırlık Eforu",
        "Seyahat Profili",
        "Süre Uyumu",
        "Mayıs Uygunluğu",
        "Karar Özeti",
        "Kaynak Kontrol Notu",
    ]
    short_enriched = short_df.merge(enriched[lookup_columns], how="left", on="Ülke/Bölge")
    short_enriched["Öncelik Segmenti"] = short_enriched["Puan"].apply(
        lambda score: "Birinci öncelik" if score >= 5 else "Güçlü aday" if score >= 4 else "Alternatif"
    )

    matrix_columns = [
        "Genel Rota Skoru",
        "Ülke/Bölge",
        "Bölge",
        "Temsilî şehir/rota",
        "Giriş Kategorisi",
        "Vize Kolaylık Skoru",
        "Ulaşım Kolaylık Skoru",
        "Hava Konfor Skoru",
        "Hazırlık Güven Skoru",
        "Deneyim Zenginliği Skoru",
        "Rota Tipi",
        "Bütçe Seviyesi",
        "Hazırlık Eforu",
        "Süre Uyumu",
        "Mayıs Uygunluğu",
        "Dikkat / risk",
        "Hazırlık Kontrol Listesi",
    ]
    karar_matrisi = enriched[matrix_columns].sort_values("Genel Rota Skoru", ascending=False).reset_index(drop=True)

    segment_ozeti = (
        enriched.groupby("Bölge")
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
    kimlik_counts = (
        enriched.assign(_kimlik=enriched["Kimlikle gidilebilir mi?"].astype(str).str.contains("Evet", case=False, na=False))
        .groupby("Bölge")["_kimlik"]
        .sum()
        .rename("Kimlikle Rota")
    )
    direct_counts = (
        enriched.assign(_direct=enriched["İzmir direkt?"].astype(str).isin(["Evet", "Evet/Sezonluk"]))
        .groupby("Bölge")["_direct"]
        .sum()
        .rename("İzmir Direkt")
    )
    segment_ozeti = (
        segment_ozeti.merge(kimlik_counts, on="Bölge", how="left")
        .merge(direct_counts, on="Bölge", how="left")
        .sort_values("Ortalama Genel Skor", ascending=False)
    )

    kaynaklar = pd.DataFrame(
        [
            {
                "Kaynak": "T.C. Dışişleri Bakanlığı - Türk Vatandaşlarının Tabi Olduğu Vize Uygulamaları",
                "URL": "https://www.mfa.gov.tr/turk-vatandaslarinin-tabi-oldugu-vize-uygulamalari.tr.mfa",
                "Kapsam": "Umuma mahsus T.C. pasaportu için vize/kalış bilgileri ve resmi uyarılar",
                "Son Kontrol": LAST_CHECKED,
                "Not": "Turistik tek giriş bilgileri için seyahat öncesinde yeniden kontrol edilmelidir.",
            },
            {
                "Kaynak": "IATA Travel Centre",
                "URL": "https://www.iata.org/en/travel-centre/",
                "Kapsam": "Havayolu check-in ve sınır geçişlerinde kullanılan pasaport, vize ve sağlık gereklilikleri kontrol noktası",
                "Son Kontrol": LAST_CHECKED,
                "Not": "Uçuş, transit, sağlık ve pasaport geçerlilik koşulları için kullanılmalıdır.",
            },
            {
                "Kaynak": "Mevcut Excel hava/uçuş notları",
                "URL": DATA_FILE.name,
                "Kapsam": "23-31 Mayıs 2026 hava, İzmir/İstanbul uçuş notları ve rota temaları",
                "Son Kontrol": LAST_CHECKED,
                "Not": "Hava ve uçuş müsaitliği dinamik olduğu için rezervasyon öncesi güncel servislerden teyit edilmelidir.",
            },
        ]
    )

    metodoloji = pd.DataFrame(
        [
            {
                "Alan": "Genel Rota Skoru",
                "Açıklama": "Vize %26, ulaşım %24, hava %18, hazırlık güveni %14, deneyim zenginliği %18 ağırlıklarıyla hesaplandı.",
            },
            {
                "Alan": "Vize Kolaylık Skoru",
                "Açıklama": "Kimlikle giriş en yüksek; tam vizesiz, ön kayıtlı vizesiz, kapıda vize, e-vize/ETA ve şartlı durumlar kademeli puanlandı.",
            },
            {
                "Alan": "Ulaşım Kolaylık Skoru",
                "Açıklama": "İzmir direkt/sezonluk hat, aktarma notu, İstanbul direkt alternatifi ve yaklaşık uçuş süresi sinyalleri kullanıldı.",
            },
            {
                "Alan": "Hava Konfor Skoru",
                "Açıklama": "Mevcut hava notlarındaki sıcaklık, güneş, yağmur, rüzgar ve sıcak/serin uyarıları yorumlandı.",
            },
            {
                "Alan": "Hazırlık Güven Skoru",
                "Açıklama": "Sigorta, belge, e-vize, güvenlik, pahalılaşma, dolandırıcılık, trafik yönü, aşı ve benzeri risk sinyalleri düşürücü etki yaptı.",
            },
            {
                "Alan": "Deneyim Zenginliği Skoru",
                "Açıklama": "UNESCO, sahil, doğa, müze, gece hayatı, gastronomi, çöl, şarap ve benzeri tema çeşitliliği puanlandı.",
            },
            {
                "Alan": "Uyarı",
                "Açıklama": "Bu çalışma karar destek amaçlıdır; ülkeye giriş ve sağlık koşulları seyahatten hemen önce resmi kaynaklardan teyit edilmelidir.",
            },
        ]
    )

    with pd.ExcelWriter(DATA_FILE, engine="openpyxl") as writer:
        short_enriched.to_excel(writer, sheet_name="Kısa Liste", index=False)
        enriched.to_excel(writer, sheet_name="Tam Liste", index=False)
        enriched.to_excel(writer, sheet_name="Dashboard Veri", index=False)
        karar_matrisi.to_excel(writer, sheet_name="Karar Matrisi", index=False)
        segment_ozeti.to_excel(writer, sheet_name="Segment Özeti", index=False)
        kaynaklar.to_excel(writer, sheet_name="Kaynaklar", index=False)
        metodoloji.to_excel(writer, sheet_name="Metodoloji", index=False)

    style_workbook(DATA_FILE)
    print(f"Saved {DATA_FILE} with {len(enriched)} enriched routes and {len(short_enriched)} shortlist rows.")


if __name__ == "__main__":
    main()
