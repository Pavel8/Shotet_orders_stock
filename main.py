import requests
import csv
import os
from datetime import date, timedelta, datetime
import openpyxl
from openpyxl.styles import Font
from dotenv import load_dotenv

load_dotenv()

CZ_HASH      = os.getenv("CZ_HASH")
SK_HASH      = os.getenv("SK_HASH")
PRODUCTS_HASH = os.getenv("PRODUCTS_HASH")

# ------------------------------------------------------------------
# NASTAVENÍ DAT – posledních 60 dní
# ------------------------------------------------------------------
date_until = date.today()
date_from = date_until - timedelta(days=60)

date_until_str = f"{date_until.year}-{date_until.month}-{date_until.day}"
date_from_str  = f"{date_from.year}-{date_from.month}-{date_from.day}"

# ------------------------------------------------------------------
# STAŽENÍ CSV OBJEDNÁVEK
# ------------------------------------------------------------------
def stahni_csv(base_url: str, params: dict) -> str | None:
    """Stáhne CSV s parametry a vrátí jeho obsah jako řetězec."""
    query    = "&".join(f"{k}={v}" for k, v in params.items())
    final_url = f"{base_url}?{query}"
    try:
        r = requests.get(final_url, timeout=60)
        r.raise_for_status()
        return r.content.decode("utf-8")
    except requests.RequestException as e:
        print(f"[CSV] Chyba při stahování: {e}")
        return None

# ------------------------------------------------------------------
# SPOJENÍ DVOU CSV ŘETĚZCŮ DO JEDNOHO SOUBORU
# ------------------------------------------------------------------
def spoj_a_uloz_csv(obsahy: list[str], vystupni_soubor: str):
    radky = []
    for idx, obsah in enumerate(obsahy):
        lines = obsah.strip().splitlines()
        radky.extend(lines if idx == 0 else lines[1:])  # první má hlavičku
    try:
        with open(vystupni_soubor, "w", encoding="utf-8") as f:
            f.write("\n".join(radky))
        print(f"[INFO] Objednávky spojeny → {vystupni_soubor}")
    except PermissionError:
        print(f"[CHYBA] Nelze zapsat do \'{vystupni_soubor}\' – soubor je pravděpodobně otevřený v Excelu nebo jiném programu. Zavřete ho a spusťte skript znovu.")
        raise

# ------------------------------------------------------------------
# SEŘAZENÍ CSV PODLE SLOUPCE S DATEM
# ------------------------------------------------------------------
def serad_csv_podle_datumu(
    vstupni_soubor: str,
    vystupni_soubor: str,
    nazev_sloupce: str = "date",
    format_data: str = "%Y-%m-%d %H:%M:%S",
    delimiter: str = ";",
    quote: str = '"',
):
    with open(vstupni_soubor, encoding="utf-8") as f:
        reader     = csv.DictReader(f, delimiter=delimiter, quotechar=quote)
        fieldnames = [n.strip().strip('"') for n in reader.fieldnames]

        col = next((n for n in fieldnames if n.strip('"').strip() == nazev_sloupce), None)
        if not col:
            raise KeyError(f"Sloupec '{nazev_sloupce}' nenalezen. Dostupné: {fieldnames}")

        rows = []
        chyby_parsovani = 0
        for raw in reader:
            row = {k.strip().strip('"'): v.strip().replace("\r", "") for k, v in raw.items()}
            hodnota_data = row.get(col, "")
            try:
                row["_datum"] = datetime.strptime(hodnota_data, format_data)
            except (ValueError, KeyError):
                row["_datum"] = datetime.min
                chyby_parsovani += 1
                if chyby_parsovani <= 3:  # ukáže max 3 příklady
                    print(f"[WARN] Nelze parsovat datum: '{hodnota_data}' (očekávaný formát: {format_data})")
            rows.append(row)

        if chyby_parsovani > 0:
            print(f"[WARN] Celkem {chyby_parsovani} řádků s neparsovatelným datem – budou na začátku.")

    uspesne = sum(1 for r in rows if r["_datum"] != datetime.min)
    print(f"[INFO] Parsováno dat: {uspesne}/{len(rows)} řádků")
    rows.sort(key=lambda r: r["_datum"])

    try:
        with open(vystupni_soubor, "w", newline="", encoding="utf-8") as f:
            writer = csv.DictWriter(f, fieldnames=fieldnames, delimiter=delimiter, quotechar=quote)
            writer.writeheader()
            writer.writerows([{k: row.get(k, "") for k in fieldnames} for row in rows])
        print(f"[INFO] Seřazeno podle '{nazev_sloupce}' → {vystupni_soubor}")
    except PermissionError:
        print(f"[CHYBA] Nelze zapsat do '{vystupni_soubor}' – zavřete soubor a spusťte skript znovu.")
        raise

# ------------------------------------------------------------------
# ROZDĚLENÍ DO 4 TABULEK VEDLE SEBE
# ------------------------------------------------------------------
def rozdel_do_tabulek(
    vstupni_soubor: str,
    vystupni_soubor: str,
    nazev_sloupce: str = "date",
    format_data: str = "%Y-%m-%d %H:%M:%S",
    delimiter: str = ";",
    quote: str = '"',
):
    """
    Načte seřazené CSV a zapíše 4 tabulky vedle sebe oddělené prázdným sloupcem:
      T1 (A): starší než 30 dní
      T2 (G): posledních 30 dní
      T3   : posledních 14 dní  (podmnožina T2)
      T4   : posledních 7 dní   (podmnožina T2)
    """
    dnes = datetime.now().replace(hour=0, minute=0, second=0, microsecond=0)
    hranice_30 = dnes - timedelta(days=30)
    hranice_14 = dnes - timedelta(days=14)
    hranice_7  = dnes - timedelta(days=7)

    # Načtení řádků
    with open(vstupni_soubor, encoding="utf-8") as f:
        reader     = csv.DictReader(f, delimiter=delimiter, quotechar=quote)
        fieldnames = [n.strip().strip('"') for n in reader.fieldnames]

        col = next((n for n in fieldnames if n.strip('"').strip() == nazev_sloupce), None)
        if not col:
            raise KeyError(f"Sloupec '{nazev_sloupce}' nenalezen. Dostupné: {fieldnames}")

        vsechny = []
        for raw in reader:
            row = {k.strip().strip('"'): v.strip().replace("\r", "") for k, v in raw.items()}
            try:
                row["_datum"] = datetime.strptime(row[col], format_data)
            except (ValueError, KeyError):
                row["_datum"] = datetime.min
            vsechny.append(row)

    # Rozdělení do skupin
    t1 = [r for r in vsechny if r["_datum"] <  hranice_30]   # starší 30 dní
    t2 = [r for r in vsechny if r["_datum"] >= hranice_30]   # posledních 30 dní
    t3 = [r for r in vsechny if r["_datum"] >= hranice_14]   # posledních 14 dní
    t4 = [r for r in vsechny if r["_datum"] >= hranice_7]    # posledních 7 dní

    def radky_tabulky(skupina):
        """Vrátí seznam řádků tabulky (bez sloupce _datum) jako list[list[str]]."""
        out = [fieldnames]  # hlavička
        for r in skupina:
            out.append([r.get(k, "") for k in fieldnames])
        return out

    tabulky = [radky_tabulky(t) for t in [t1, t2, t3, t4]]

    # Zjistíme maximální počet řádků přes všechny tabulky
    max_radku = max(len(t) for t in tabulky)
    prazdny_sloupec = [""]  # oddělovač – jeden prázdný sloupec mezi tabulkami

    pocty = [len(t1), len(t2), len(t3), len(t4)]

    # Výpočet počátečních sloupců každé tabulky (1-based, s 1 prázdným sloupcem mezi nimi)
    n = len(fieldnames)
    zacatky = []  # číslo sloupce kde začíná každá tabulka
    col_offset = 1
    for _ in tabulky:
        zacatky.append(col_offset)
        col_offset += n  # tabulky těsně vedle sebe


    try:
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Objednávky"

        for t_idx, tabulka in enumerate(tabulky):
            start_col = zacatky[t_idx]
            for r_idx, radek_dat in enumerate(tabulka):
                for c_idx, hodnota in enumerate(radek_dat):
                    bunka = ws.cell(row=r_idx + 1, column=start_col + c_idx, value=hodnota)
                    if r_idx == 0:  # hlavička tučně
                        bunka.font = Font(bold=True)

        wb.save(vystupni_soubor)
    except PermissionError:
        print(f"[CHYBA] Nelze zapsat do '{vystupni_soubor}' – zavřete soubor a spusťte skript znovu.")
        raise
    print(f"[INFO] Tabulky zapsány → {vystupni_soubor}")
    print(f"       T1 (>30 dní): {pocty[0]} řádků | T2 (30 dní): {pocty[1]} | T3 (14 dní): {pocty[2]} | T4 (7 dní): {pocty[3]}")

# ------------------------------------------------------------------
# STAŽENÍ LIBOVOLNÉHO SOUBORU
# ------------------------------------------------------------------
def stahni_soubor(url: str, lokalni_nazev: str, ext: str | None = None) -> str | None:
    if ext is None:
        ext = os.path.splitext(url.split("?")[0])[1].lstrip(".") or "bin"
    filename = f"{lokalni_nazev}.{ext}"
    try:
        r = requests.get(url, timeout=60)
        r.raise_for_status()
        with open(filename, "wb") as f:
            f.write(r.content)
        print(f"[{lokalni_nazev.upper()}] Staženo: {filename}")
        return filename
    except requests.RequestException as e:
        print(f"[{lokalni_nazev.upper()}] Chyba při stahování: {e}")
        return None

# ------------------------------------------------------------------
# STAHUJEME OBJEDNÁVKY (CZ + SK)
# ------------------------------------------------------------------
cz_obsah = stahni_csv(
    base_url="https://www.bewear.cz/export/orders.csv",
    params={
        "patternId":  2,
        "partnerId":  9,
        "dateFrom":   date_from_str,
        "dateUntil":  date_until_str,
        "hash":       CZ_HASH,
    },
)

sk_obsah = stahni_csv(
    base_url="https://www.bewear.sk/export/orders.csv",
    params={
        "patternId":  11,
        "partnerId":  6,
        "dateFrom":   date_from_str,
        "dateUntil":  date_until_str,
        "hash":       SK_HASH,
    },
)

# ------------------------------------------------------------------
# SPOJENÍ A SEŘAZENÍ OBJEDNÁVEK
# ------------------------------------------------------------------
OBJEDNAVKY_CSV = "vsechny_objednavky.csv"

if cz_obsah and sk_obsah:
    spoj_a_uloz_csv([cz_obsah, sk_obsah], OBJEDNAVKY_CSV)
    serad_csv_podle_datumu(OBJEDNAVKY_CSV, OBJEDNAVKY_CSV)
    rozdel_do_tabulek(OBJEDNAVKY_CSV, "objednavky_tabulky.xlsx")
elif cz_obsah:
    print("[WARN] Chybí SK data – ukládám pouze CZ objednávky.")
    with open(OBJEDNAVKY_CSV, "w", encoding="utf-8") as f:
        f.write(cz_obsah)
elif sk_obsah:
    print("[WARN] Chybí CZ data – ukládám pouze SK objednávky.")
    with open(OBJEDNAVKY_CSV, "w", encoding="utf-8") as f:
        f.write(sk_obsah)
else:
    print("[ERROR] Nepodařilo se stáhnout žádné objednávky.")

# ------------------------------------------------------------------
# STÁHNOUT PRODUKTY DO XLS
# ------------------------------------------------------------------
stahni_soubor(
    url=(
        "https://www.bewear.cz/export/products.xls"
        "?patternId=7&partnerId=9"
        f"&hash={PRODUCTS_HASH}"
    ),
    lokalni_nazev="products",
    ext="xls",
)

# test