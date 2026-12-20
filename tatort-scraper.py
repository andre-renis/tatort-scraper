import gzip
import io
import re
from pathlib import Path
from openpyxl import load_workbook
from openpyxl.formatting.rule import ColorScaleRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import pandas as pd
import requests

# URLs der Datenquellen
WIKI_URL = "https://de.wikipedia.org/wiki/Liste_der_Tatort-Folgen"
IMDB_SERIES_ID = "tt0806910"  # Hauptserie "Tatort" auf IMDb

IMDB_EPISODE_URL = "https://datasets.imdbws.com/title.episode.tsv.gz"
IMDB_BASICS_URL = "https://datasets.imdbws.com/title.basics.tsv.gz"
IMDB_RATINGS_URL = "https://datasets.imdbws.com/title.ratings.tsv.gz"

CACHE_DIR = Path("imdb_cache")
CACHE_DIR.mkdir(exist_ok=True)

# Gezielte Korrekturen / Overrides aus dem manuellen Abgleich (88 Folgen)
MANUAL_CITY_OVERRIDES = {
    13: "Essen",
    15: "Frankfurt am Main",
    22: "Essen",
    57: "Essen",
    69: "Essen",
    80: "Essen",
    85: "Frankfurt am Main",
    93: "Essen",
    97: "Hamburg",
    101: "Essen",
    104: "Essen",
    110: "Essen",
    115: "Essen",
    121: "Frankfurt am Main",
    124: "Kiel",
    125: "Essen",
    128: "Essen",
    133: "Saarbrücken",
    136: "Essen",
    139: "Kiel",
    140: "Essen",
    147: "Frankfurt am Main",
    148: "Kiel",
    149: "Wien",
    152: "Essen",
    153: "Hamburg",
    158: "Kiel",
    163: "Frankfurt am Main",
    166: "Hamburg",
    170: "Kiel",
    172: "Frankfurt am Main",
    175: "Essen",
    181: "Saarbrücken",
    182: "Kiel",
    186: "Frankfurt am Main",
    190: "Stuttgart",
    193: "Kiel",
    195: "Zürich",
    203: "Stuttgart",
    206: "Kiel",
    210: "Stuttgart",
    213: "Essen",
    218: "Essen",
    229: "Saarbrücken",
    242: "Zürich",
    243: "Kiel",
    245: "Kiel",
    248: "Kiel",
    269: "Kiel",
    275: "Kiel",
    287: "Kiel",
    296: "Kiel",
    303: "Saarbrücken",
    305: "Kiel",
    338: "Essen",
    355: "Bremen",
    358: "Kiel",
    359: "Bremen",
    360: "Kiel",
    643: "Frankfurt am Main",
    656: "Frankfurt am Main",
    704: "Frankfurt am Main",
    731: "Frankfurt am Main",
    754: "Frankfurt am Main",
    789: "Frankfurt am Main",
    825: "Frankfurt am Main",
    860: "Kiel",
    869: "Kiel",
    885: "Leipzig",
    897: "Kiel",
    926: "Leipzig",
    927: "Kiel",
    972: "Kiel",
    981: "Ludwigshafen",
    1009: "Kiel",
    1041: "Kiel",
    1053: "Ludwigshafen",
    1082: "Kiel",
    1175: "Ludwigshafen",
    1206: "Ludwigshafen",
    1245: "Ludwigshafen",
    1309: "Kiel",
    1316: "Kiel",
    1332: "Kiel",
    1342: "Kiel",
    1343: "Kiel",
    1347: "Kiel",
    1355: "Stuttgart",
}

ACCURATE_CITY_RULES = [
    (r"\b(?:Batic|Leitmayr|Veigl|Lenz|Böck)\b", "München"),
    (r"\b(?:Ritter|Stark|Karow|Rubin|Bonard|Batu|Walther|Bülow|Hellmann)\b", "Berlin"),
    (r"\b(?:Stoever|Brockmöller|Casstorff|Holicek|Falke|Grosz|Lorenz|Schmitt|Tschiller|Gümer|Trimmel|Finke|Brammer|Nagel|Dietze|Rullmann)\b", "Hamburg"),
    (r"\b(?:Lürsen|Stedefreund|Moormann|Selb|Andersen|Mommsen|Sommer)\b", "Bremen"),
    (r"\b(?:Dellwo|Sänger|Kressin|Konrad|Bergmann|Schäfermann|Buchmüller|Gerber|Pflüger|Hirth|Kappl|Deininger)\b", "Frankfurt am Main"),
    (r"\b(?:Saalfeld|Keppler|Ehrlicher|Kain|Funck|Schaffert|Grewel)\b", "Leipzig"),
    (r"\b(?:Gorniak|Winkler|Schnabel|Sieland|Mohr)\b", "Dresden"),
    (r"\b(?:Lessing|Dorn)\b", "Weimar"),
    (r"\b(?:Schürk|Hölzer|Baumann|Heinrich|Palu|Liersdahl|Howald|Felber|Riedmüller|Rolfs)\b", "Saarbrücken"),
    (r"\b(?:Bienzle|Gächter|Lannert|Bootz|Lutz|Schreitle|Buvak|Hammermann|Kreutzer|Enders)\b", "Stuttgart"),
    (r"\b(?:Odenthal|Stern|Berlinger|Rascher)\b", "Ludwigshafen"),
    (r"\b(?:Blum|Perlmann|Lüthi)\b", "Konstanz"),
    (r"\b(?:Tobler|Berg)\b", "Freiburg"),
    (r"\b(?:Flückiger|Ritschard|Lanning|von Burg|Gertsch|Carlucci|Scherrer)\b", "Zürich"),
    (r"\b(?:Grandjean|Ott)\b", "Luzern"),
    (r"\b(?:Eisner|Fellner|Marek|Pfeifer|Ronke)\b", "Wien"),
    (r"\b(?:Steier|Mey|Fichtl)\b", "Graz"),
    (r"\b(?:Ballauf|Schenk|Janneke|Brix|Flemming|Koch)\b", "Köln"),
    (r"\b(?:Faber|Bönisch|Dalay|Pawlak|Kossik)\b", "Dortmund"),
    (r"\b(?:Thiel|Boerne)\b", "Münster"),
    (r"\b(?:Haferkamp|Kasulke|Behnke|Piper|Schmidt|Delius|Brandenburg|Sander|Becker|Schnoor|Beck|Greve)\b", "Essen"),
    (r"\b(?:Schimanski|Thanner)\b", "Duisburg"),
    (r"\b(?:Borowski|Şahin|Krieger|Wiegand|Markowitz|Stellbrink|Marx|Kant|Varanasi|Azadi|Kulina)\b", "Kiel"),
    (r"\b(?:Murot|Wächter|Brinkmann)\b", "Wiesbaden"),
    (r"\b(?:Voss|Rathgeber)\b", "Nürnberg"),
    (r"\b(?:Roiter|Zorowski)\b", "Baden-Baden"),
]


def download_if_missing(url: str, filename: str) -> Path:
    """Lädt eine Datei herunter, falls sie noch nicht lokal im Cache liegt."""
    target = CACHE_DIR / filename
    if not target.exists():
        print(f"Lade {filename} herunter...")
        response = requests.get(url, stream=True, timeout=120)
        response.raise_for_status()
        with open(target, "wb") as f:
            for chunk in response.iter_content(chunk_size=1024 * 1024):
                f.write(chunk)
    else:
        print(f"Nutze lokale Cache-Datei: {filename}")
    return target


def clean_wiki_text(value) -> str:
    """Entfernt Wikipedia-Fußnoten wie [1] und bereinigt Leerzeichen."""
    if pd.isna(value):
        return ""
    text = re.sub(r"\[[^\]]*\]", "", str(value))
    text = re.sub(r"\s+", " ", text).strip()
    return "" if text.lower() == "nan" else text


def extract_city(folgen_nr: int, kommissare_text: str, titel: str, jahr: int | None) -> str:
    """Bestimmt den Schauplatz über Overrides, Sonderfälle, Klammern und Ermittler-Regeln."""
    if folgen_nr in MANUAL_CITY_OVERRIDES:
        return MANUAL_CITY_OVERRIDES[folgen_nr]

    if "In der Familie" in titel:
        return "Dortmund / München"

    main_kom = re.split(r"\(\s*gastauftritt", kommissare_text, flags=re.IGNORECASE)[0].strip()

    if re.search(r"\bLindholm\b", main_kom, flags=re.IGNORECASE):
        if jahr is not None and 2019 <= int(jahr) <= 2024:
            return "Göttingen"
        return "Hannover"

    parens = re.findall(r"\(([^()]+)\)", main_kom)
    for p in parens:
        p_clean = p.strip()
        if p_clean and not re.search(r"\b(gast|vertretung|folge|teil|a\.\s*d\.)\b", p_clean, flags=re.IGNORECASE):
            return p_clean

    for text_candidate in (main_kom, kommissare_text):
        for pattern, city in ACCURATE_CITY_RULES:
            if re.search(pattern, text_candidate, flags=re.IGNORECASE):
                return city

    return ""


def build_imdb_url(tconst) -> str | None:
    """Erzeugt den direkten IMDb-Link aus der Episoden-ID (z. B. tt7942708)."""
    if pd.isna(tconst) or not str(tconst).strip():
        return None
    return f"https://www.imdb.com/title/{str(tconst).strip()}/"


def normalize_title(title: str) -> str:
    """Normiert Titel für einen robusten Abgleich zwischen Wikipedia und IMDb."""
    if not isinstance(title, str):
        return ""
    title = title.lower().strip()
    title = re.sub(r"\[[^\]]*\]", "", title)
    title = re.sub(r"\([^)]*\)", "", title)
    title = re.sub(r"[^a-z0-9äöüß\s]", " ", title)
    title = re.sub(r"\s+", " ", title).strip()
    return title


def extract_year(value) -> int | None:
    """Extrahiert eine 4-stellige Jahreszahl."""
    if pd.isna(value):
        return None
    match = re.search(r"\b(196\d|197\d|198\d|199\d|20\d\d)\b", str(value))
    return int(match.group(1)) if match else None


def load_wikipedia_tatort() -> pd.DataFrame:
    """Liest alle Folgentabellen inklusive Regie, Ermittlern und Stadt von Wikipedia ein."""
    print("Lade Tatort-Folgen von Wikipedia...")
    headers = {"User-Agent": "TatortCollectorBot/2.0 (private fan project)"}
    html = requests.get(WIKI_URL, headers=headers, timeout=60).text
    tables = pd.read_html(io.StringIO(html))

    rows = []
    for df in tables:
        cols = {str(c).strip().lower(): c for c in df.columns}
        nr_col = next((v for k, v in cols.items() if k in {"nr.", "nr", "folge", "folgennr"}), None)
        title_col = next((v for k, v in cols.items() if "titel" in k), None)
        regie_col = next((v for k, v in cols.items() if "regie" in k or "regisseur" in k), None)
        ermittler_col = next((v for k, v in cols.items() if "ermittler" in k or "kommissar" in k or "team" in k), None)
        stadt_col = next((v for k, v in cols.items() if "stadt" in k or "ort" in k or "schauplatz" in k), None)
        date_col = next((v for k, v in cols.items() if any(w in k for w in ("ausstrahlung", "erstsendung", "datum", "jahr"))), None)

        if not (nr_col and title_col):
            continue

        for _, r in df.iterrows():
            raw_nr = str(r[nr_col]).strip()
            nr_match = re.match(r"^(\d+)$", re.sub(r"\[[^\]]*\]", "", raw_nr))
            if not nr_match:
                continue

            folgen_nr = int(nr_match.group(1))
            titel_raw = clean_wiki_text(r[title_col])
            regisseur = clean_wiki_text(r[regie_col]) if regie_col else ""
            kommissare = clean_wiki_text(r[ermittler_col]) if ermittler_col else ""
            jahr = extract_year(r[date_col]) if date_col else None

            if stadt_col:
                stadt = clean_wiki_text(r[stadt_col])
            else:
                stadt = extract_city(folgen_nr, kommissare, titel_raw, jahr)

            rows.append(
                {
                    "folgennr": folgen_nr,
                    "jahr": jahr,
                    "titel": titel_raw,
                    "regisseur": regisseur,
                    "kommissare": kommissare,
                    "stadt": stadt,
                    "titel_norm": normalize_title(titel_raw),
                }
            )

    wiki_df = pd.DataFrame(rows)
    if wiki_df.empty:
        raise RuntimeError("Konnte keine Folgentabellen auf Wikipedia erkennen.")

    wiki_df = wiki_df.sort_values("folgennr").drop_duplicates(subset=["folgennr"], keep="first")
    wiki_df["jahr"] = pd.to_numeric(wiki_df["jahr"], errors="coerce").astype("Int64")

    # Staffel nach Ausstrahlungsjahr (1970 = S00, 1972 = S02) + laufende Folge im Jahr
    wiki_df = wiki_df.sort_values(["jahr", "folgennr"]).reset_index(drop=True)
    ep_in_year = wiki_df.groupby("jahr", dropna=False).cumcount() + 1
    wiki_df["episode"] = [
        f"S{int(y) - 1970:02d}E{int(e):02d}" if pd.notna(y) else None
        for y, e in zip(wiki_df["jahr"], ep_in_year)
    ]

    print(f"{len(wiki_df)} Tatort-Folgen von Wikipedia eingelesen.")
    return wiki_df


def load_imdb_tatort() -> pd.DataFrame:
    """Lädt Titel, Jahre, IMDb-IDs (tconst) und Bewertungen aus den IMDb-TSVs."""
    ep_path = download_if_missing(IMDB_EPISODE_URL, "title.episode.tsv.gz")
    basics_path = download_if_missing(IMDB_BASICS_URL, "title.basics.tsv.gz")
    ratings_path = download_if_missing(IMDB_RATINGS_URL, "title.ratings.tsv.gz")

    print("Filtere Tatort-Episoden aus IMDb title.episode...")
    episode_ids = set()
    with gzip.open(ep_path, "rt", encoding="utf-8") as f:
        header = f.readline().strip().split("\t")
        idx_tconst = header.index("tconst")
        idx_parent = header.index("parentTconst")
        for line in f:
            parts = line.rstrip("\n").split("\t")
            if parts[idx_parent] == IMDB_SERIES_ID:
                episode_ids.add(parts[idx_tconst])

    print(f"{len(episode_ids)} IMDb-Episoden-IDs zu Tatort gefunden.")

    print("Lese Titel und Jahre aus IMDb title.basics...")
    basics = []
    with gzip.open(basics_path, "rt", encoding="utf-8") as f:
        header = f.readline().strip().split("\t")
        idx_tconst = header.index("tconst")
        idx_primary = header.index("primaryTitle")
        idx_original = header.index("originalTitle")
        idx_year = header.index("startYear")
        for line in f:
            parts = line.rstrip("\n").split("\t")
            tconst = parts[idx_tconst]
            if tconst in episode_ids:
                year_str = parts[idx_year]
                basics.append(
                    {
                        "tconst": tconst,
                        "imdb_year": int(year_str) if year_str.isdigit() else None,
                        "norm_primary": normalize_title(parts[idx_primary]),
                        "norm_original": normalize_title(parts[idx_original]),
                    }
                )
    basics_df = pd.DataFrame(basics)

    print("Lese IMDb-Wertungen aus title.ratings...")
    ratings = []
    with gzip.open(ratings_path, "rt", encoding="utf-8") as f:
        header = f.readline().strip().split("\t")
        idx_tconst = header.index("tconst")
        idx_rating = header.index("averageRating")
        idx_votes = header.index("numVotes")
        for line in f:
            parts = line.rstrip("\n").split("\t")
            tconst = parts[idx_tconst]
            if tconst in episode_ids:
                ratings.append(
                    {
                        "tconst": tconst,
                        "imdb_wertung": float(parts[idx_rating]),
                        "imdb_stimmen": int(parts[idx_votes]),
                    }
                )
    ratings_df = pd.DataFrame(ratings)

    imdb_df = basics_df.merge(ratings_df, on="tconst", how="left")
    imdb_df["imdb_year"] = pd.to_numeric(imdb_df["imdb_year"], errors="coerce").astype("Int64")
    return imdb_df


def style_excel_for_sharing(filepath: str) -> None:
    """Formatiert die Excel-Tabelle übersichtlich für Excel und LibreOffice Calc."""
    wb = load_workbook(filepath)
    ws = wb.active
    ws.title = "Tatort Folgen"

    header_fill = PatternFill(start_color="1F3864", end_color="1F3864", fill_type="solid")
    header_font = Font(bold=True, color="FFFFFF", size=11)
    zebra_fill = PatternFill(start_color="F4F7FA", end_color="F4F7FA", fill_type="solid")
    thin_border = Border(
        left=Side(style="thin", color="D9D9D9"),
        right=Side(style="thin", color="D9D9D9"),
        top=Side(style="thin", color="D9D9D9"),
        bottom=Side(style="thin", color="D9D9D9"),
    )

    for col_idx in range(1, ws.max_column + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(
            horizontal="center" if col_idx in (1, 2, 3, 8) else "left",
            vertical="center",
        )
    ws.row_dimensions[1].height = 24

    for row_idx in range(2, ws.max_row + 1):
        is_even = row_idx % 2 == 0
        for col_idx in range(1, ws.max_column + 1):
            cell = ws.cell(row=row_idx, column=col_idx)
            cell.border = thin_border
            if is_even:
                cell.fill = zebra_fill
            if col_idx in (1, 2, 3):
                cell.alignment = Alignment(horizontal="center")
            elif col_idx == 8:
                cell.alignment = Alignment(horizontal="right")
                if cell.value is not None:
                    cell.number_format = "0.0"

    # Spaltenbreiten für: folgennr, episode, jahr, titel, regisseur, kommissare, stadt, imdb_wertung, imdb_url
    col_widths = {1: 11, 2: 12, 3: 8, 4: 46, 5: 28, 6: 38, 7: 22, 8: 14, 9: 42}
    for col_idx, width in col_widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = width

    for existing_range in list(ws.conditional_formatting):
        if all(area.min_col == 8 and area.max_col == 8 for area in existing_range.sqref.ranges):
            del ws.conditional_formatting[existing_range.sqref]
    rating_range = f"H2:H{ws.max_row}"
    ws.conditional_formatting.add(
        rating_range,
        ColorScaleRule(
            start_type="min",
            start_color="F8696B",
            end_type="max",
            end_color="00B050",
        ),
    )

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(ws.max_column)}{ws.max_row}"
    wb.save(filepath)


def build_tatort_table(output_excel: str = "tatort_komplett_mit_imdb_links.xlsx") -> pd.DataFrame:
    """Führt Wikipedia- und IMDb-Daten zusammen und exportiert sie nach Excel."""
    wiki_df = load_wikipedia_tatort()
    imdb_df = load_imdb_tatort()

    imdb_sorted = imdb_df.sort_values("imdb_stimmen", ascending=False, na_position="last")

    # Match 1: Normierter Titel + Jahr (gegen primaryTitle)
    imdb_primary = imdb_sorted.drop_duplicates(subset=["norm_primary", "imdb_year"], keep="first")
    merged = pd.merge(
        wiki_df,
        imdb_primary[["norm_primary", "imdb_year", "imdb_wertung", "imdb_stimmen", "tconst"]],
        left_on=["titel_norm", "jahr"],
        right_on=["norm_primary", "imdb_year"],
        how="left",
    )

    # Match 2: Normierter Titel + Jahr (gegen originalTitle)
    unmatched_mask = merged["tconst"].isna()
    if unmatched_mask.any():
        imdb_original = imdb_sorted.drop_duplicates(subset=["norm_original", "imdb_year"], keep="first")
        fallback = pd.merge(
            merged.loc[unmatched_mask, ["folgennr", "titel_norm", "jahr"]],
            imdb_original[["norm_original", "imdb_year", "imdb_wertung", "imdb_stimmen", "tconst"]],
            left_on=["titel_norm", "jahr"],
            right_on=["norm_original", "imdb_year"],
            how="left",
        )
        fallback.index = merged.index[unmatched_mask]
        for col in ["imdb_wertung", "imdb_stimmen", "tconst"]:
            merged.loc[unmatched_mask, col] = fallback[col]

    # Match 3: Toleranz von +/- 1 Jahr bei Titel-Treffer
    still_missing = merged["tconst"].isna()
    if still_missing.any():
        for idx, row in merged[still_missing].iterrows():
            candidates = imdb_sorted[
                (imdb_sorted["norm_primary"] == row["titel_norm"])
                | (imdb_sorted["norm_original"] == row["titel_norm"])
            ]
            if pd.notna(row["jahr"]) and not candidates.empty:
                candidates = candidates[
                    candidates["imdb_year"].notna()
                    & ((candidates["imdb_year"] - row["jahr"]).abs() <= 1)
                ]
            if not candidates.empty:
                best = candidates.iloc[0]
                merged.loc[idx, "imdb_wertung"] = best["imdb_wertung"]
                merged.loc[idx, "imdb_stimmen"] = best["imdb_stimmen"]
                merged.loc[idx, "tconst"] = best["tconst"]

    merged["imdb_url"] = merged["tconst"].apply(build_imdb_url)

    final_cols = [
        "folgennr",
        "episode",
        "jahr",
        "titel",
        "regisseur",
        "kommissare",
        "stadt",
        "imdb_wertung",
        "imdb_url",
    ]
    result_df = merged[final_cols].sort_values("folgennr").reset_index(drop=True)

    result_df.to_excel(output_excel, index=False)
    style_excel_for_sharing(output_excel)

    matched_count = result_df["imdb_url"].notna().sum()
    print(
        f"Fertig! '{output_excel}' wurde gespeichert "
        f"({matched_count} von {len(result_df)} Folgen mit direktem IMDb-Link)."
    )
    return result_df


if __name__ == "__main__":
    build_tatort_table("tatort_komplett_mit_imdb_links.xlsx")