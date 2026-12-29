import json
import os
import hashlib
import re
import urllib.request
from io import StringIO
from pathlib import Path
from datetime import datetime, timedelta
from zoneinfo import ZoneInfo

import pandas as pd


# Der Tabellen-Link liegt geschuetzt in den GitHub-Einstellungen (Secret SHEET_CSV_URL)
SHEET_CSV_URL = os.environ.get("SHEET_CSV_URL", "").strip()
FERIEN_SOURCE_URL = "https://www.schule.sachsen.de/schuljahrestermine-4793.html"

BLOCKED_STATUS_WORDS = ("storniert", "ausgebucht", "abgesagt")

CARD_COLORS = [
    ("#0f5fa8", "#edf6ff"),
    ("#8a3d72", "#fff1f8"),
    ("#2f7d4a", "#eefaf2"),
    ("#a45b12", "#fff6e9"),
    ("#6350a3", "#f5f1ff"),
    ("#147a82", "#edfbfc"),
    ("#9a3f3f", "#fff1f1"),
]

COUNTRY_CODE_RULES = [
    (("menorca", "mallorca", "spanien", "andalus", "kanaren", "teneriffa", "gran canaria", "ibiza"), "es"),
    (("verona", "apulien", "italien", "sizilien", "sardinien", "toscana", "rom", "venedig", "kalabrien"), "it"),
    (("jersey",), "je"),
    (("indien",), "in"),
    (("island",), "is"),
    (("norwegen", "fjord"), "no"),
    (("schweden",), "se"),
    (("finnland",), "fi"),
    (("daenemark", "dänemark"), "dk"),
    (("portugal", "madeira", "azoren"), "pt"),
    (("frankreich", "provence", "normandie", "bretagne", "paris", "korsika"), "fr"),
    (("griechenland", "kreta", "rhodos", "korfu"), "gr"),
    (("tuerkei", "türkei", "kappadokien"), "tr"),
    (("kroatien",), "hr"),
    (("slowenien",), "si"),
    (("albanien",), "al"),
    (("montenegro",), "me"),
    (("bosnien",), "ba"),
    (("serbien",), "rs"),
    (("nordmazedonien", "mazedonien"), "mk"),
    (("bulgarien",), "bg"),
    (("rumaenien", "rumänien"), "ro"),
    (("ungarn", "budapest"), "hu"),
    (("tschechien", "prag", "boehmen", "böhmen"), "cz"),
    (("polen", "breslau", "warschau", "krakau"), "pl"),
    (("oesterreich", "österreich", "wien", "tirol", "bregenz"), "at"),
    (("schweiz", "basel"), "ch"),
    (("niederlande", "holland", "amsterdam"), "nl"),
    (("belgien", "bruessel", "brüssel"), "be"),
    (("irland",), "ie"),
    (("schottland", "england", "grossbritannien", "großbritannien", "london", "wales"), "gb"),
    (("marokko",), "ma"),
    (("aegypten", "ägypten", "kairo"), "eg"),
    (("tunesien",), "tn"),
    (("suedafrika", "südafrika"), "za"),
    (("namibia",), "na"),
    (("kenia",), "ke"),
    (("tansania", "sansibar"), "tz"),
    (("japan",), "jp"),
    (("china",), "cn"),
    (("vietnam",), "vn"),
    (("thailand",), "th"),
    (("sri lanka",), "lk"),
    (("nepal",), "np"),
    (("indonesien", "bali"), "id"),
    (("malaysia",), "my"),
    (("singapur",), "sg"),
    (("kanada",), "ca"),
    (("usa", "vereinigte staaten", "kalifornien", "new york", "florida"), "us"),
    (("mexiko",), "mx"),
    (("kuba",), "cu"),
    (("brasilien",), "br"),
    (("argentinien",), "ar"),
    (("chile",), "cl"),
    (("peru",), "pe"),
    (("australien",), "au"),
    (("neuseeland",), "nz"),
]

# PDF-Ausschreibungen auf der Vereinsseite: (Wort im Reisenamen, Startdatum, Datei)
# Ein Link erscheint nur, wenn Name UND Startdatum passen.
PDF_BASE_URL = "https://www.dresden-bucht-hier.de/pdf/"
PDF_LINKS = [
    ("fjorde", "2027-02-24", "2027_norwegen-fjorde.pdf"),
    ("portugal", "2027-03-14", "2027_portugal-wandern.pdf"),
    ("jersey wandern", "2027-04-27", "2027_england-jersey.pdf"),
    ("menorca", "2027-05-04", "2027_spanien-menorca.pdf"),
    ("montenegro", "2027-05-10", "2027_montenegro-landschaftliches-juwel.pdf"),
    ("bregenz", "2027-08-08", "2027_oesterreich-bodensee.pdf"),
    ("azoren", "2027-08-25", "2027_portugal-azoren.pdf"),
    ("basel", "2027-09-02", "2027_deutschland-rhein.pdf"),
    ("koenigsstaedte", "2027-11-02", "2027_marokko-rundreise.pdf"),
    ("china", "2027-11-13", "2027_china-rundreise.pdf"),
    # Ausschreibungen aus dem Vereinsordner (nur lesbar freigegeben)
    ("finnland", "2027-02-07", "https://drive.google.com/file/d/19qG26KKOBaOwgmX9DN45kSiuGvbjiBWz/view"),
    ("pomme", "2027-04-27", "https://drive.google.com/file/d/1GrEirDQGmXQDfJaRAE2-eqFie8PPT-qr/view"),
    ("nordmazedonien", "2027-05-25", "https://drive.google.com/file/d/1uJZFecHR59Blf-gzmo89e0uFk3RA8wzR/view"),
    ("schweiz", "2027-06-14", "https://drive.google.com/file/d/1a657LgFQ0SBkEnw5eebTXxRNRRBJfRUq/view"),
    ("ostkanada", "2027-09-06", "https://drive.google.com/file/d/1uatE7O2oKzyNyM982m_ThIqGTESO3jVk/view"),
    ("andalusien", "2027-10-11", "https://drive.google.com/file/d/1ToNENc028ksvWhf49ep0Cc4daHtP9kXq/view"),
    ("marokko", "2027-11-02", "https://drive.google.com/file/d/15GqEr8BaRMz5HFMJxtOSXAcDaipFos3H/view"),
    # Kopie in diesem Projekt
    ("normandie", "2027-04-27", "https://flugcenter.github.io/Dresden-bucht-hier/pdf/2027_jersey-hotel-de-normandie.pdf"),
]

# Reisen, die nicht angezeigt werden, obwohl der Vermerk in der Buchungstabelle fehlt:
# (Wort im Reisenamen, Startdatum)
HIDDEN_TRIPS = [
    ("finnland", "2027-02-07"),   # ausgebucht (Vereinsuebersicht 2027, Hinweis vom 28.12.2026)
    ("norwegen", "2027-02-24"),   # von Vianova abgesagt (Hinweis vom 28.12.2026)
]

# Zusatzangaben: (Wort im Reisenamen, Startdatum, Mindestteilnehmer, Link zum Veranstalter)
TRIP_EXTRAS = [
    ("schweiz", "2027-06-14", 30, "https://www.reise-wuensche.de/katalog/Reiseangebote/Themenreise_%E2%80%93_Berggeheimnisse_der_Schweiz:_Als_die_Felsen_zur_Festung_wurden/"),
]

# Offizielle sächsische Schulferientermine, kalenderjährlich zusammengeführt.
# Die Anzeige verwendet automatisch die Jahre, in denen Reisen stattfinden.
SAXONY_HOLIDAYS = {
    2026: [
        ("Weihnachtsferien", "01.01.–02.01.2026"),
        ("Winterferien", "09.02.–21.02.2026"),
        ("Osterferien", "03.04.–10.04.2026"),
        ("Unterrichtsfreier Tag", "15.05.2026"),
        ("Sommerferien", "04.07.–14.08.2026"),
        ("Herbstferien", "12.10.–24.10.2026"),
        ("Weihnachtsferien", "23.12.2026–02.01.2027"),
    ],
    2027: [
        ("Weihnachtsferien", "01.01.–02.01.2027"),
        ("Winterferien", "08.02.–19.02.2027"),
        ("Osterferien", "26.03.–02.04.2027"),
        ("Unterrichtsfreier Tag", "07.05.2027"),
        ("Pfingstferien", "15.05.–18.05.2027"),
        ("Sommerferien", "10.07.–20.08.2027"),
        ("Herbstferien", "11.10.–23.10.2027"),
        ("Weihnachtsferien", "23.12.2027–01.01.2028"),
    ],
    2028: [
        ("Weihnachtsferien", "01.01.2028"),
        ("Winterferien", "14.02.–26.02.2028"),
        ("Osterferien", "14.04.–22.04.2028"),
        ("Unterrichtsfreier Tag", "26.05.2028"),
        ("Sommerferien", "22.07.–01.09.2028"),
        ("Herbstferien", "23.10.–03.11.2028"),
        ("Weihnachtsferien", "23.12.2028–03.01.2029"),
    ],
}


def clean(value):
    if pd.isna(value):
        return ""
    return str(value).strip()


def normalize_label(text):
    text = clean(text).lower()
    text = text.replace("ä", "ae").replace("ö", "oe").replace("ü", "ue").replace("ß", "ss")
    return " ".join(text.split())


def to_int(value):
    text = clean(value)
    if not text:
        return None

    text = text.replace("\xa0", "").replace(" ", "")
    text = text.replace(".", "").replace(",", ".")

    try:
        return int(float(text))
    except Exception:
        return None


def parse_date(text):
    text = clean(text)
    if not text:
        return None

    text = text.replace("–", "-").replace("—", "-")

    try:
        start = text.split("-")[0].strip().rstrip(".")
        parts = [p for p in start.split(".") if p]

        # Kurzform "7.-14.2.27": Der Monat steht nur beim Enddatum
        if len(parts) == 1 and "-" in text:
            end_parts = [p for p in text.split("-", 1)[1].split(".") if p.strip()]
            if len(end_parts) >= 2:
                parts.append(end_parts[1])

        if len(parts) < 2:
            return None

        day = int(parts[0])
        month = int(parts[1])

        digits = "".join(ch for ch in text if ch.isdigit())
        if len(digits) < 2:
            return None

        year = 2000 + int(digits[-2:])
        return datetime(year, month, day)

    except Exception:
        return None


def trip_duration_days(text):
    text = clean(text)
    if not text:
        return None

    text = text.replace("–", "-").replace("—", "-")

    try:
        if "-" not in text:
            return None

        start_text, end_text = text.split("-", 1)
        start_numbers = [int(x) for x in re.findall(r"\d+", start_text)]
        end_numbers = [int(x) for x in re.findall(r"\d+", end_text)]

        if len(start_numbers) < 1 or len(end_numbers) < 2:
            return None

        end_day = end_numbers[0]
        end_month = end_numbers[1]

        if len(end_numbers) >= 3:
            end_year = end_numbers[2]
            if end_year < 100:
                end_year += 2000
        else:
            digits = "".join(ch for ch in text if ch.isdigit())
            if len(digits) < 2:
                return None
            end_year = 2000 + int(digits[-2:])

        start_day = start_numbers[0]
        start_month = start_numbers[1] if len(start_numbers) >= 2 else end_month

        if len(start_numbers) >= 3:
            start_year = start_numbers[2]
            if start_year < 100:
                start_year += 2000
        else:
            start_year = end_year

        start_date = datetime(start_year, start_month, start_day)
        end_date = datetime(end_year, end_month, end_day)

        if end_date < start_date and len(start_numbers) < 3:
            start_date = datetime(end_year - 1, start_month, start_day)

        days = (end_date.date() - start_date.date()).days + 1
        return days if days > 0 else None

    except Exception:
        return None


def is_blocked(status):
    status = clean(status).lower()
    if not status:
        return False
    return any(word in status for word in BLOCKED_STATUS_WORDS)


def find_row(raw, labels):
    wanted = {normalize_label(x) for x in labels}

    for i in range(raw.shape[0]):
        if normalize_label(raw.iat[i, 0]) in wanted:
            return i

    return None


def last_filled_row(raw, col):
    for i in range(raw.shape[0] - 1, -1, -1):
        if clean(raw.iat[i, col]):
            return i
    return None


def free_class(free_value):
    if isinstance(free_value, int):
        if free_value <= 0:
            return "free-full"
        if free_value <= 3:
            return "free-low"
    return "free-ok"


def color_for_title(title):
    digest = hashlib.md5(title.encode("utf-8")).hexdigest()
    index = int(digest[:8], 16) % len(CARD_COLORS)
    return CARD_COLORS[index]


def country_code_for_title(title):
    normalized = normalize_label(title)
    for keywords, code in COUNTRY_CODE_RULES:
        for keyword in keywords:
            if normalize_label(keyword) in normalized:
                return code
    return None


def pdf_url_for_trip(title, start_date):
    normalized = normalize_label(title)
    for keyword, date, filename in PDF_LINKS:
        if keyword in normalized and date == start_date:
            return filename if filename.startswith("https://") else PDF_BASE_URL + filename
    return None


def is_hidden_trip(title, start_date):
    normalized = normalize_label(title)
    return any(word in normalized and date == start_date for word, date in HIDDEN_TRIPS)


def extras_for_trip(title, start_date):
    normalized = normalize_label(title)
    for word, date, minimum, url in TRIP_EXTRAS:
        if word in normalized and date == start_date:
            return minimum, url
    return None, None


def fetch_text(url):
    request = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
    with urllib.request.urlopen(request, timeout=60) as response:
        return response.read().decode("utf-8", errors="replace")


def parse_trip_sheet(text):
    """Gibt die Tabelle zurueck, wenn das Blatt die Reisedaten enthaelt, sonst None."""
    try:
        raw = pd.read_csv(StringIO(text), header=None)
    except (pd.errors.EmptyDataError, pd.errors.ParserError):
        return None
    if raw.shape[0] < 4 or raw.shape[1] < 2:
        return None
    if normalize_label(raw.iat[0, 0]) == "reiseziel" or find_row(raw, ["gebuchte teilnehmer"]) is not None:
        return raw
    return None


def load_trip_sheet():
    """Liest das Blatt aus dem Link. Ist es leer oder falsch, werden alle Blaetter durchsucht."""
    raw = parse_trip_sheet(fetch_text(SHEET_CSV_URL))
    if raw is not None:
        return raw

    match = re.search(r"/spreadsheets/d/(?!e/)([\w-]+)", SHEET_CSV_URL)
    if match:
        print("Das verlinkte Blatt enthaelt keine Reisedaten, suche in den anderen Blaettern.")
        base = f"https://docs.google.com/spreadsheets/d/{match.group(1)}"
        overview = fetch_text(f"{base}/htmlview")
        for gid in dict.fromkeys(re.findall(r"gid[\"'=:\s]+(\d+)", overview)):
            raw = parse_trip_sheet(fetch_text(f"{base}/export?format=csv&gid={gid}"))
            if raw is not None:
                print(f"Reisedaten im Blatt mit der Kennung {gid} gefunden.")
                return raw

    raise SystemExit("In der Tabelle wurde kein Blatt mit Reisedaten gefunden. Die Seite bleibt unveraendert.")


def main():
    if not SHEET_CSV_URL:
        raise SystemExit("Secret SHEET_CSV_URL fehlt in den GitHub-Einstellungen.")

    raw = load_trip_sheet()

    ROW_DEST = 0
    ROW_DATE = 1
    ROW_RESPONSIBLE = 2
    FIRST_COL = 1

    row_booked = find_row(raw, ["gebuchte teilnehmer", "gebuchte tn", "gebucht"])
    row_min = find_row(raw, ["mindestteilnehmer", "mindest teilnehmer", "mindest-tn", "mindest tn"])
    row_max = find_row(raw, ["max-tn", "max tn", "maximalteilnehmer", "maximal teilnehmer"])

    if row_booked is None:
        row_booked = 32
    if row_min is None:
        row_min = 33
    if row_max is None:
        row_max = 34

    berlin_now = datetime.now(ZoneInfo("Europe/Berlin"))
    today = berlin_now.date()
    cutoff = today + timedelta(days=7)

    data = []

    for col in range(FIRST_COL, raw.shape[1]):
        title = clean(raw.iat[ROW_DEST, col])
        date_text = clean(raw.iat[ROW_DATE, col])
        responsible = clean(raw.iat[ROW_RESPONSIBLE, col])

        if not title:
            continue

        start = parse_date(date_text)
        if start is None:
            continue

        if start.date() <= cutoff:
            continue

        if is_hidden_trip(title, start.strftime("%Y-%m-%d")):
            continue

        booked = to_int(raw.iat[row_booked, col])
        min_tn = to_int(raw.iat[row_min, col])
        max_tn = to_int(raw.iat[row_max, col])

        if min_tn is None and booked is not None and booked > 0:
            min_tn = 1

        last = last_filled_row(raw, col)
        status = clean(raw.iat[last, col]) if last is not None else ""

        if is_blocked(status):
            continue

        if max_tn is None:
            free_value = "auf Anfrage"
        else:
            free_value = max_tn if booked is None else max_tn - booked

        accent, tint = color_for_title(title)

        data.append({
            "titel": title,
            "termin": date_text,
            "dauer": trip_duration_days(date_text),
            "reisebuero": responsible,
            "gebucht": booked if booked is not None else 0,
            "max_tn": max_tn,
            "frei": free_value,
            "country_code": country_code_for_title(title),
            "accent": accent,
            "tint": tint,
            "sort_date": start.strftime("%Y-%m-%d")
        })

    data.sort(key=lambda x: x["sort_date"])

    json_output = [
        {
            "titel": item["titel"],
            "termin": item["termin"],
            "frei": item["frei"]
        }
        for item in data
    ]

    Path("reisen.json").write_text(
        json.dumps(json_output, ensure_ascii=False, indent=2),
        encoding="utf-8"
    )

    now = berlin_now.strftime("%d.%m.%Y %H:%M")
    # Nur Ferien der Jahre zeigen, in denen auch Reisen stattfinden
    holiday_years = sorted({int(item["sort_date"][:4]) for item in data}) or [berlin_now.year + 1]
    holiday_years_text = " + ".join(str(year) for year in holiday_years)

    html = f"""<!doctype html>
<html lang="de">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Dresden bucht hier – Aktuelle Reisen</title>
<style>
* {{ box-sizing: border-box; }}
body {{
    font-family: Arial, Helvetica, sans-serif;
    margin: 0;
    background: #f4f6f8;
    color: #1f2937;
}}
.header {{
    background: linear-gradient(135deg, #075895, #0a6da9 55%, #0a4879);
    color: white;
    padding: 18px 20px;
    box-shadow: 0 2px 10px rgba(0,0,0,0.12);
}}
.header-inner {{
    max-width: 1120px;
    margin: auto;
    display: flex;
    justify-content: space-between;
    align-items: center;
    gap: 16px;
}}
.header h1 {{
    margin: 0;
    font-size: 28px;
    line-height: 1.1;
}}
.subtitle {{
    margin-top: 4px;
    font-size: 14px;
    opacity: 0.92;
}}
.status {{
    margin-top: 5px;
    font-size: 12px;
    opacity: 0.78;
}}
.info-button {{
    background: white;
    color: #075895;
    text-decoration: none;
    padding: 10px 15px;
    border-radius: 9px;
    font-size: 14px;
    font-weight: 700;
    white-space: nowrap;
    box-shadow: 0 1px 4px rgba(0,0,0,0.1);
}}
.info-button:hover {{ background: #eef7ff; }}
.container {{
    max-width: 1120px;
    margin: 16px auto 0;
    padding: 0 12px;
}}
.card {{
    display: grid;
    grid-template-columns: minmax(0, 1fr) auto;
    align-items: center;
    gap: 16px;
    background: white;
    border-radius: 11px;
    padding: 11px 14px;
    margin-bottom: 9px;
    box-shadow: 0 1px 5px rgba(0,0,0,0.07);
    border-left: 5px solid var(--accent);
}}
.card-main {{ min-width: 0; }}
.title-row {{
    display: flex;
    align-items: center;
    gap: 9px;
}}
.country-flag {{
    width: 28px;
    height: 19px;
    object-fit: cover;
    border-radius: 3px;
    box-shadow: 0 0 0 1px rgba(0,0,0,0.12);
    flex: 0 0 auto;
}}
.title {{
    color: var(--accent);
    font-size: 18px;
    line-height: 1.2;
    font-weight: 800;
}}
.pdf-link {{
    flex: 0 0 auto;
    padding: 4px 10px;
    border: 1px solid #b3261e;
    border-radius: 6px;
    color: #b3261e;
    background: white;
    font-size: 12px;
    font-weight: 700;
    text-decoration: none;
}}
.pdf-link:hover {{ background: #b3261e; color: white; }}
.details {{
    display: flex;
    flex-wrap: wrap;
    align-items: center;
    gap: 5px 14px;
    margin-top: 6px;
    color: #5f6874;
    font-size: 13px;
}}
.detail strong {{ color: #303846; }}
.booking-box {{
    display: flex;
    align-items: stretch;
    background: var(--tint);
    border-radius: 9px;
    overflow: hidden;
    min-width: 250px;
}}
.booking-item {{
    min-width: 118px;
    padding: 8px 12px;
    text-align: center;
}}
.booking-item + .booking-item {{
    border-left: 1px solid rgba(31,41,55,0.12);
}}
.booking-number {{
    color: var(--accent);
    font-size: 20px;
    line-height: 1.1;
    font-weight: 800;
}}
.booking-label {{
    color: #596273;
    font-size: 11px;
    margin-top: 2px;
}}
.free-ok {{ color: #137333; }}
.free-low {{ color: #b26a00; }}
.free-full {{ color: #b00020; }}

.holiday-section {{
    margin-top: 22px;
}}
.holiday-heading {{
    display: flex;
    justify-content: space-between;
    align-items: end;
    gap: 12px;
    margin-bottom: 10px;
}}
.holiday-heading h2 {{
    margin: 0;
    color: #123c5a;
    font-size: 19px;
}}
.holiday-heading a {{
    color: #075895;
    font-size: 12px;
    text-decoration: none;
}}
.holiday-grid {{
    display: grid;
    grid-template-columns: repeat(auto-fit, minmax(min(100%, 380px), 1fr));
    gap: 12px;
}}
.holiday-year {{
    background: white;
    border-radius: 11px;
    box-shadow: 0 1px 5px rgba(0,0,0,0.07);
    overflow: hidden;
}}
.holiday-year-title {{
    background: #eaf3fa;
    color: #075895;
    padding: 9px 12px;
    font-size: 16px;
    font-weight: 800;
}}
.holiday-list {{
    margin: 0;
    padding: 4px 12px 7px;
    list-style: none;
}}
.holiday-row {{
    display: grid;
    grid-template-columns: minmax(135px, 1fr) auto;
    gap: 12px;
    padding: 6px 0;
    border-bottom: 1px solid #edf0f3;
    font-size: 12px;
}}
.holiday-row:last-child {{ border-bottom: 0; }}
.holiday-name {{ font-weight: 700; color: #344054; }}
.holiday-date {{ color: #5f6874; white-space: nowrap; }}
.holiday-note {{
    margin-top: 8px;
    color: #6b7280;
    font-size: 11px;
}}

.footer {{
    max-width: 1120px;
    margin: 20px auto 22px;
    padding: 0 12px;
    display: flex;
    justify-content: space-between;
    gap: 14px;
    flex-wrap: wrap;
    color: #6b7280;
    font-size: 12px;
}}
.footer a {{
    color: #075895;
    text-decoration: none;
}}
.footer a:hover {{ text-decoration: underline; }}
@media (max-width: 760px) {{
    .header-inner {{
        align-items: flex-start;
        flex-direction: column;
    }}
    .header h1 {{ font-size: 24px; }}
    .card {{
        grid-template-columns: 1fr;
        gap: 9px;
    }}
    .booking-box {{
        min-width: 0;
        width: 100%;
    }}
    .booking-item {{
        flex: 1;
        min-width: 0;
    }}
    .holiday-grid {{ grid-template-columns: 1fr; }}
    .holiday-heading {{ align-items: flex-start; flex-direction: column; }}
}}
</style>
</head>
<body>
<div class="header">
    <div class="header-inner">
        <div>
            <h1>Dresden bucht hier</h1>
            <div class="subtitle">Interne Mitarbeiterübersicht</div>
            <div class="status">Stand: {now}</div>
        </div>
        <a class="info-button"
           href="https://www.dresden-bucht-hier.de/"
           target="_blank"
           rel="noopener noreferrer">
            Weitere Informationen
        </a>
    </div>
</div>
<div class="container">
"""

    if not data:
        html += "<p>Zurzeit keine passenden Reisen vorhanden.</p>"
    else:
        for item in data:
            cls = free_class(item["frei"])
            duration_text = f" · {item['dauer']} Tage" if item["dauer"] is not None else ""
            flag_html = ""
            if item["country_code"]:
                code = item["country_code"]
                flag_html = f'<img class="country-flag" src="https://flagcdn.com/w40/{code}.png" alt="Flagge" loading="lazy">'

            pdf_html = ""
            pdf_url = pdf_url_for_trip(item["titel"], item["sort_date"])
            if pdf_url:
                pdf_html = f'<a class="pdf-link" href="{pdf_url}" target="_blank" rel="noopener noreferrer" aria-label="PDF zur Reise {item["titel"]}">PDF</a>'

            extra_html = ""
            extra_min, extra_url = extras_for_trip(item["titel"], item["sort_date"])
            if extra_min:
                extra_html += f'<span class="detail"><strong>Mindestteilnehmer:</strong> {extra_min}</span>'
            if extra_url:
                pdf_html += f'<a class="pdf-link" href="{extra_url}" target="_blank" rel="noopener noreferrer" aria-label="Veranstalterseite zur Reise {item["titel"]}">Veranstalter</a>'

            html += f"""
<div class="card" style="--accent:{item['accent']}; --tint:{item['tint']};">
    <div class="card-main">
        <div class="title-row">
            {flag_html}
            <div class="title">{item['titel']}</div>
            {pdf_html}
        </div>
        <div class="details">
            <span class="detail">📅 {item['termin']}{duration_text}</span>
            <span class="detail"><strong>Reisebüro:</strong> {item['reisebuero']}</span>
            {extra_html}
        </div>
    </div>
    <div class="booking-box">
        <div class="booking-item">
            <div class="booking-number">{item['gebucht']}</div>
            <div class="booking-label">Plätze gebucht</div>
        </div>
"""

            if item["max_tn"] is not None:
                html += f"""
        <div class="booking-item">
            <div class="booking-number {cls}">{item['frei']}</div>
            <div class="booking-label">Noch frei</div>
        </div>
"""

            html += """
    </div>
</div>
"""

    html += f"""
<div class="holiday-section">
    <div class="holiday-heading">
        <h2>Schulferien Sachsen · {holiday_years_text}</h2>
        <a href="{FERIEN_SOURCE_URL}" target="_blank" rel="noopener noreferrer">Offizielle Quelle: Freistaat Sachsen</a>
    </div>
    <div class="holiday-grid">
"""

    for year in holiday_years:
        holidays = SAXONY_HOLIDAYS.get(year, [])
        html += f'<div class="holiday-year"><div class="holiday-year-title">{year}</div><ul class="holiday-list">'
        if holidays:
            for name, date_range in holidays:
                html += f'<li class="holiday-row"><span class="holiday-name">{name}</span><span class="holiday-date">{date_range}</span></li>'
        else:
            html += '<li class="holiday-row"><span class="holiday-name">Termine noch nicht hinterlegt</span><span class="holiday-date"></span></li>'
        html += '</ul></div>'

    html += f"""
    </div>
    <div class="holiday-note">Zusätzlich gibt es je nach Schuljahr einen frei beweglichen Ferientag, den die jeweilige Schule festlegt. Angegeben sind jeweils erster und letzter Ferientag.</div>
</div>
</div>
<div class="footer">
    <div>
        <strong>Dresdner Reisebüros e.V.</strong>
        &nbsp;·&nbsp;
        <a href="https://www.dresden-bucht-hier.de/" target="_blank" rel="noopener noreferrer">www.dresden-bucht-hier.de</a>
        &nbsp;·&nbsp;
        <a href="https://www.dresden-bucht-hier.de/#impressum" target="_blank" rel="noopener noreferrer">Impressum</a>
    </div>
    <div>Stand: {now}</div>
</div>
</body>
</html>
"""

    Path("index.html").write_text(html, encoding="utf-8")


if __name__ == "__main__":
    main()
