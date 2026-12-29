#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
BrickLink Minifigures -> Excel
==============================

Scarica dall'API UFFICIALE di BrickLink i prezzi delle minifigure collezionabili
LEGO e li scrive in un file Excel, un foglio per serie.

Per ogni minifigure: prezzo medio in vendita (Nuovo/Usato) e media del venduto
negli ultimi 6 mesi (Nuovo/Usato), filtrati per regione e nella valuta scelta,
come la Price Guide del sito. 4 chiamate API per minifigure + 1 per serie.

Uso:
    python bricklink_minifigs.py                 # aggiorna tutti i fogli
    python bricklink_minifigs.py --only "01,Disney 1"
    python bricklink_minifigs.py --verify        # controlla solo i numeri di set
    python bricklink_minifigs.py --list          # elenca le serie configurate

Vedi README.md per le credenziali API e le opzioni.
"""

import argparse
import html
import json
import os
import re
import sys
import time
from datetime import datetime

try:
    from openpyxl import Workbook, load_workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
except ImportError:
    sys.exit("Manca openpyxl. Esegui:  pip install -r requirements.txt")


API_BASE = "https://api.bricklink.com/api/store/v1"
HERE = os.path.dirname(os.path.abspath(__file__))

HEADERS = [
    "Item No",
    "Nome personaggio",
    "Prezzo medio NUOVO (in vendita)",
    "Prezzo medio USATO (in vendita)",
    "Ultimi 6 mesi - media NUOVO (venduto)",
    "Ultimi 6 mesi - media USATO (venduto)",
]

CRED_KEYS = ("consumer_key", "consumer_secret", "token_value", "token_secret")

# Regioni accettate dall'API BrickLink per il filtro del venditore ("" = tutto il mondo)
REGIONS = {"", "asia", "africa", "north_america", "south_america", "middle_east",
           "europe", "eu", "oceania"}


# =============================================================================
# Config e credenziali
# =============================================================================
def read_dotenv(path):
    """Legge un file .env (righe CHIAVE=valore, # = commento)."""
    values = {}
    if not os.path.isfile(path):
        return values
    with open(path, "r", encoding="utf-8-sig") as fh:
        for line in fh:
            line = line.strip()
            if not line or line.startswith("#") or "=" not in line:
                continue
            key, val = line.split("=", 1)
            val = val.strip()
            if len(val) >= 2 and val[0] == val[-1] and val[0] in "\"'":
                val = val[1:-1]
            values[key.strip()] = val
    return values


def resolve_credentials(creds, env_path):
    """
    In config.json ogni credenziale e' la chiave vera oppure un segnaposto
    "${NOME_VARIABILE}": in quel caso il valore si prende dalle variabili d'ambiente
    o dal file .env (facoltativo, non va su git).
    """
    dotenv = read_dotenv(env_path)

    def sub(value):
        return re.sub(r"\$\{(\w+)\}",
                      lambda m: os.environ.get(m.group(1)) or dotenv.get(m.group(1), ""),
                      str(value or ""))
    return {k: sub(creds.get(k, "")) for k in CRED_KEYS}


def load_config(path):
    if not os.path.isfile(path):
        sys.exit(f"Config non trovata: {path}")
    with open(path, "r", encoding="utf-8") as fh:
        cfg = json.load(fh)
    cfg.setdefault("settings", {})
    cfg.setdefault("series", [])
    env_path = os.path.join(os.path.dirname(os.path.abspath(path)), ".env")
    cfg["credentials"] = resolve_credentials(cfg.get("credentials", {}), env_path)
    return cfg


def check_credentials(creds):
    missing = [k for k in CRED_KEYS if not creds.get(k)]
    if missing:
        sys.exit(
            "Credenziali API mancanti: " + ", ".join(missing) + "\n"
            "1. Diventa venditore su https://www.bricklink.com/v2/register/seller_upgrade.page\n"
            "2. Registra le chiavi su https://www.bricklink.com/v3/api/register_consumer.page\n"
            "3. In config.json sostituisci i segnaposto ${BRICKLINK_...} con le tue chiavi "
            "(vedi README.md)."
        )


def price_settings(settings):
    """Filtri della Price Guide: regione o paese del venditore, valuta, IVA."""
    region = str(settings.get("region", "europe") or "").strip().lower()
    if region not in REGIONS:
        sys.exit(f"Regione non valida in config.json: '{region}'. "
                 f"Valori ammessi: {', '.join(sorted(r for r in REGIONS if r))} oppure \"\".")
    return {
        "region": region,
        "country_code": str(settings.get("country_code", "") or "").strip().upper(),
        "currency": str(settings.get("currency_code", "EUR") or "EUR").strip().upper(),
        "vat": "Y" if str(settings.get("vat", "N")).upper() == "Y" else "N",
    }


def describe_filter(pc):
    zona = pc["country_code"] or pc["region"] or "tutto il mondo"
    iva = "con IVA" if pc["vat"] == "Y" else "senza IVA"
    return f"venditori: {zona} / {pc['currency']} / {iva}"


# =============================================================================
# Client API BrickLink
# =============================================================================
class BrickLinkClient:
    def __init__(self, creds, sleep=0.3, max_retries=3, timeout=30):
        try:
            import requests
            from requests_oauthlib import OAuth1
        except ImportError:
            sys.exit("Mancano le dipendenze. Esegui:  pip install -r requirements.txt")
        self._requests = requests
        self.auth = OAuth1(creds["consumer_key"], client_secret=creds["consumer_secret"],
                           resource_owner_key=creds["token_value"],
                           resource_owner_secret=creds["token_secret"],
                           signature_type="auth_header")
        self.sleep = sleep
        self.max_retries = max_retries
        self.timeout = timeout
        self.session = requests.Session()
        self.calls = 0  # limite BrickLink: ~5000 chiamate al giorno

    def _get(self, path, params=None):
        """GET con retry. Ritorna il campo 'data' oppure None se la risorsa non esiste."""
        url = API_BASE + path
        last_err = None
        for attempt in range(1, self.max_retries + 1):
            try:
                self.calls += 1
                resp = self.session.get(url, params=params, auth=self.auth, timeout=self.timeout)
                if resp.status_code in (429, 500, 502, 503, 504):
                    last_err = f"HTTP {resp.status_code}"
                    time.sleep(self.sleep * attempt * 3)
                    continue
                try:
                    payload = resp.json()
                except ValueError:
                    snippet = " ".join((resp.text or "").split())[:300] or "(body vuoto)"
                    last_err = f"risposta non-JSON: HTTP {resp.status_code}, body: {snippet}"
                    time.sleep(self.sleep * attempt * 2)
                    continue
                meta = payload.get("meta", {})
                code = meta.get("code")
                time.sleep(self.sleep)
                if code == 200:
                    return payload.get("data")
                if code == 404:
                    return None
                raise RuntimeError(f"API code {code}: {meta.get('message')} "
                                   f"({meta.get('description')}) [{path}]")
            except self._requests.RequestException as exc:
                last_err = str(exc)
                time.sleep(self.sleep * attempt * 2)
        raise RuntimeError(f"Chiamata fallita dopo {self.max_retries} tentativi [{path}]: {last_err}")

    def get_set_info(self, set_no):
        return self._get(f"/items/SET/{set_no}")

    def get_figures_in_set(self, set_no):
        """Personaggi di una serie CMF: [(item_no, nome, item_type), ...]. 1 chiamata."""
        figs, seen = [], set()
        for match in (self._get(f"/items/SET/{set_no}/subsets") or []):
            for entry in match.get("entries", []):
                item = entry.get("item", {})
                no = item.get("no", "")
                if entry.get("is_counterpart") or not no.lower().startswith("col") or no in seen:
                    continue
                seen.add(no)
                figs.append((no, clean_name(item.get("name", "")), item.get("type", "SET")))
        return figs

    def get_figures_by_prefix(self, prefix, max_items=40, max_misses=3):
        """Prova prefix-1, prefix-2, ... finche' trova max_misses codici di fila inesistenti."""
        figs, misses = [], 0
        for n in range(1, max_items + 1):
            item_no = f"{prefix}-{n}"
            try:
                info = self._get(f"/items/SET/{item_no}")
            except RuntimeError:
                info = None
            if not info:
                misses += 1
                if misses >= max_misses:
                    break
                continue
            misses = 0
            figs.append((item_no, clean_name(info.get("name", "")), "SET"))
        return figs

    def get_avg_price(self, item_no, item_type, guide_type, new_or_used, pc):
        """
        Prezzo medio della Price Guide (il valore "Avg Price" del sito), oppure None.
        guide_type: 'stock' (in vendita) | 'sold' (venduto ultimi 6 mesi). 1 chiamata.
        """
        params = {"guide_type": guide_type, "new_or_used": new_or_used,
                  "currency_code": pc["currency"], "vat": pc["vat"]}
        if pc["country_code"]:
            params["country_code"] = pc["country_code"]
        elif pc["region"]:
            params["region"] = pc["region"]
        data = self._get(f"/items/{item_type}/{item_no}/price", params=params)
        if not data:
            return None
        try:
            if int(data.get("unit_quantity") or 0) <= 0:
                return None  # nessun annuncio/vendita: cella vuota
            return round(float(data.get("avg_price") or 0), 2)
        except (TypeError, ValueError):
            return None


def clean_name(raw):
    """Decodifica le entita' HTML e toglie i suffissi ripetitivi dal nome."""
    s = html.unescape(raw or "")
    s = re.sub(r"\s*\([^()]*\)\s*$", "", s)                 # "(Complete Set ...)"
    s = re.sub(r",\s*Series\s+[^,]*$", "", s, flags=re.I)   # ", Series X"
    return s.strip()


def _fmt(v):
    return "-" if v is None else f"{v:.2f}"


def fetch_prices(client, figs, pc, log):
    """Righe [item_no, nome, newStock, usedStock, newSold, usedSold]. 4 chiamate a figura."""
    rows = []
    for idx, (item_no, name, item_type) in enumerate(figs, start=1):
        vals = [client.get_avg_price(item_no, item_type, g, nu, pc)
                for g, nu in (("stock", "N"), ("stock", "U"), ("sold", "N"), ("sold", "U"))]
        rows.append([item_no, name] + vals)
        log(f"    [{idx}/{len(figs)}] {item_no:<9} {name[:38]:<38} "
            f"N {_fmt(vals[0])}  U {_fmt(vals[1])}  soldN {_fmt(vals[2])}  soldU {_fmt(vals[3])}")
    return rows


# =============================================================================
# Excel
# =============================================================================
HEADER_FILL = PatternFill(start_color="FF1F3864", end_color="FF1F3864", fill_type="solid")
TITLE_FILL = PatternFill(start_color="FFD9E1F2", end_color="FFD9E1F2", fill_type="solid")
THIN = Side(style="thin", color="FFBFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
COL_WIDTHS = [12, 42, 20, 20, 24, 24]
IMG_HEADER = "Foto"
IMG_COL_WIDTH = 13
IMG_HEIGHT_PX = 70
IMG_ROW_HEIGHT_PT = 56


def money_format(currency):
    if currency == "EUR":
        return u'#,##0.00 "€";[Red]-#,##0.00 "€"'
    if currency == "USD":
        return u'"$"#,##0.00;[Red]-"$"#,##0.00'
    return f'#,##0.00 "{currency}";[Red]-#,##0.00 "{currency}"'


class ImageFetcher:
    """
    Foto dei personaggi da img.bricklink.com (non e' l'API: non consuma il limite
    giornaliero), tenute in cache nella cartella 'immagini'.
    """
    URLS = [
        "https://img.bricklink.com/ItemImage/SN/0/{no}.png",
        "https://img.bricklink.com/ItemImage/ST/0/{no}.t1.png",
    ]

    def __init__(self, folder, log=print):
        self.folder = folder
        self.log = log
        self.ok = True
        self._failed = set()
        try:
            import requests
            from PIL import Image as _PIL  # noqa: F401
        except ImportError:
            self.ok = False
            log("[avviso] manca Pillow: niente foto. Esegui:  pip install -r requirements.txt")
            return
        self.session = requests.Session()
        self.session.headers["User-Agent"] = "Mozilla/5.0 (bricklink_minifigs script)"
        os.makedirs(folder, exist_ok=True)

    def path_for(self, item_no):
        if not self.ok or not item_no or item_no in self._failed:
            return None
        path = os.path.join(self.folder, re.sub(r"[^A-Za-z0-9_.-]", "_", item_no) + ".png")
        if os.path.isfile(path) and os.path.getsize(path) > 0:
            return path
        from io import BytesIO
        from PIL import Image as PILImage
        for url in self.URLS:
            try:
                r = self.session.get(url.format(no=item_no), timeout=20)
                if r.status_code != 200 or not r.content:
                    continue
                im = PILImage.open(BytesIO(r.content))
                im.load()
                im = im.convert("RGBA")
                ratio = (IMG_HEIGHT_PX * 2) / float(im.height)
                im = im.resize((max(1, int(im.width * ratio)), IMG_HEIGHT_PX * 2), PILImage.LANCZOS)
                im.save(path, "PNG", optimize=True)
                return path
            except Exception:
                continue
        self._failed.add(item_no)
        self.log(f"    [foto] non trovata per {item_no}")
        return None


def add_image(ws, cell_ref, path):
    from openpyxl.drawing.image import Image as XLImage
    img = XLImage(path)
    ratio = IMG_HEIGHT_PX / float(img.height)
    img.height = IMG_HEIGHT_PX
    img.width = int(img.width * ratio)
    ws.add_image(img, cell_ref)


def read_sheet_rows(ws):
    """Titolo e righe di un foglio gia' scritto (con o senza colonna Foto)."""
    title = ws.cell(row=1, column=1).value or ws.title
    # I fogli vecchi avevano anche "| venditori: ... / EUR / senza IVA": lo togliamo.
    title = re.sub(r"\s*\|\s*venditori:[^|]*?(?=\s+\||$)", "", str(title))
    off = 1 if ws.cell(row=2, column=1).value == IMG_HEADER else 0
    rows, r = [], 3
    while ws.cell(row=r, column=1 + off).value:
        rows.append([ws.cell(row=r, column=c + off).value for c in range(1, len(HEADERS) + 1)])
        r += 1
    return title, rows


def _pin_images(wb):
    """
    openpyxl chiude i file delle immagini lette da un Excel esistente dopo il primo
    salvataggio: copiamo i byte in memoria cosi' i salvataggi successivi funzionano.
    """
    from io import BytesIO
    for ws in wb.worksheets:
        for img in getattr(ws, "_images", []):
            if isinstance(img.ref, str):
                continue
            data = getattr(img, "_bl_bytes", None)
            if data is None:
                data = img._data()
                img._bl_bytes = data
            img.ref = BytesIO(data)


def save_workbook_safe(wb, path):
    """Salva su un file temporaneo e poi sostituisce l'originale (niente Excel corrotti)."""
    _pin_images(wb)
    tmp = path + ".tmp"
    try:
        wb.save(tmp)
        os.replace(tmp, path)
    except PermissionError:
        if os.path.exists(tmp):
            os.remove(tmp)
        sys.exit(f"\nImpossibile salvare {path}. Chiudi il file Excel se e' aperto e riprova.")
    except Exception:
        if os.path.exists(tmp):
            os.remove(tmp)
        raise


def open_workbook(path):
    if os.path.isfile(path):
        wb = load_workbook(path)
        _pin_images(wb)
        return wb
    wb = Workbook()
    wb.remove(wb.active)
    return wb


def upsert_sheet(wb, sheet_name, title_text, rows, currency, images=None):
    """Crea/ricrea il foglio: colonna A = foto, poi Item No, Nome e prezzi."""
    if sheet_name in wb.sheetnames:
        del wb[sheet_name]
    ws = wb.create_sheet(title=sheet_name)
    headers = [IMG_HEADER] + HEADERS
    ncols = len(headers)
    fmt = money_format(currency)

    ws.cell(row=1, column=1, value=title_text)
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncols)
    t = ws.cell(row=1, column=1)
    t.font = Font(name="Arial", bold=True, size=11, color="FF1F3864")
    t.fill = TITLE_FILL
    t.alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[1].height = 22

    for c, head in enumerate(headers, start=1):
        cell = ws.cell(row=2, column=c, value=head)
        cell.font = Font(name="Arial", bold=True, color="FFFFFFFF", size=10)
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = BORDER
    ws.row_dimensions[2].height = 34

    for r, row in enumerate(rows, start=3):
        ws.cell(row=r, column=1).border = BORDER
        for c, value in enumerate(row, start=2):
            cell = ws.cell(row=r, column=c, value=value)
            cell.font = Font(name="Arial", size=10)
            cell.border = BORDER
            if c >= 4:
                cell.number_format = fmt
                cell.alignment = Alignment(horizontal="right", vertical="center")
            elif c == 2:
                cell.alignment = Alignment(horizontal="center", vertical="center")
            else:
                cell.alignment = Alignment(vertical="center")
        path = images.path_for(row[0]) if images else None
        if path:
            add_image(ws, f"A{r}", path)
            ws.row_dimensions[r].height = IMG_ROW_HEIGHT_PT

    for c, w in enumerate([IMG_COL_WIDTH] + COL_WIDTHS, start=1):
        ws.column_dimensions[get_column_letter(c)].width = w
    ws.freeze_panes = "A3"
    ws.auto_filter.ref = f"A2:{get_column_letter(ncols)}{max(2, 2 + len(rows))}"
    return ws


def write_info_sheet(wb, filtro, updated_sheets):
    if "Info" in wb.sheetnames:
        del wb["Info"]
    ws = wb.create_sheet(title="Info", index=0)
    lines = [
        ("BrickLink Minifigures - Dati di prezzo", True),
        ("", False),
        (f"Ultimo aggiornamento: {datetime.now():%Y-%m-%d %H:%M}", False),
        (f"Filtro prezzi: {filtro}", False),
        ("Fonte: API ufficiale BrickLink (Price Guide, valore 'Avg Price')", False),
        ("", False),
        ("Legenda colonne:", True),
        ("- Prezzo medio NUOVO/USATO (in vendita): media degli annunci attualmente in vendita.", False),
        ("- Ultimi 6 mesi - media NUOVO/USATO (venduto): media delle vendite degli ultimi 6 mesi.", False),
        ("- Cella vuota = nessun annuncio/vendita con il filtro selezionato.", False),
        ("", False),
        (f"Fogli aggiornati in questa esecuzione: {', '.join(updated_sheets) or 'nessuno'}", False),
    ]
    for r, (text, bold) in enumerate(lines, start=1):
        cell = ws.cell(row=r, column=1, value=text)
        cell.font = Font(name="Arial", bold=bold, size=12 if (bold and r == 1) else 10)
    ws.column_dimensions["A"].width = 100


def reorder_sheets(wb, desired_order):
    """Riordina i fogli come nella config; 'Info' resta primo."""
    order = ["Info"] if "Info" in wb.sheetnames else []
    order += [n for n in desired_order if n in wb.sheetnames and n not in order]
    order += [n for n in wb.sheetnames if n not in order]
    wb._sheets.sort(key=lambda s: order.index(s.title))


# =============================================================================
# Main
# =============================================================================
def select_series(series, only):
    if not only:
        return list(series)
    wanted = {name.strip().lower() for name in only.split(",") if name.strip()}
    # scorciatoie: "numerate" = serie 01..29, "tematiche" = tutte le altre
    for s in series:
        sh = s.get("sheet", "")
        if ("numerate" in wanted and sh.isdigit()) or ("tematiche" in wanted and not sh.isdigit()):
            wanted.add(sh.lower())
    wanted -= {"numerate", "tematiche"}
    chosen = [s for s in series if s.get("sheet", "").lower() in wanted]
    for miss in wanted - {s.get("sheet", "").lower() for s in chosen}:
        print(f"[avviso] serie non trovata in config: '{miss}'")
    return chosen


def series_figures(client, s):
    if s.get("prefix"):
        return client.get_figures_by_prefix(s["prefix"])
    return client.get_figures_in_set(s["set"])


def cmd_list(cfg):
    print(f"Serie configurate ({len(cfg['series'])}):")
    for s in cfg["series"]:
        src = f"prefix={s['prefix']}" if s.get("prefix") else f"set={s.get('set')}"
        print(f"  {s.get('sheet'):<18} {src:<16} {s.get('label', '')}")


def cmd_verify(client, series):
    print("Verifica numeri di set (nome ufficiale + n. minifigure):\n")
    for s in series:
        sheet = s.get("sheet")
        flag = "  <-- DA VERIFICARE" if s.get("verify") else ""
        if not s.get("set") and not s.get("prefix"):
            print(f"  {sheet:<18} (saltato: ne' 'set' ne' 'prefix'){flag}")
            continue
        try:
            figs = series_figures(client, s)
            if s.get("prefix"):
                nome = ", ".join(n for _, n, _ in figs[:4]) + "..."
                src = s["prefix"] + "-*"
            else:
                info = client.get_set_info(s["set"])
                nome = html.unescape(info.get("name", "")) if info else "(set non trovato!)"
                src = s["set"]
            print(f"  {sheet:<18} {src:<10} {len(figs):>2} pers.  ->  {nome}{flag}")
        except Exception as exc:
            print(f"  {sheet:<18} ERRORE: {exc}{flag}")
    print(f"\nChiamate API usate: {client.calls}")


def cmd_discover(client, cfg):
    """Cerca su BrickLink le serie CMF esistenti e segnala quelle mancanti (~110 chiamate)."""
    candidates = ["8683-1", "8684-1", "8803-1", "8804-1", "8805-1", "8827-1",
                  "8831-1", "8833-1", "8909-1"] + [f"{n}-1" for n in range(71000, 71100)]
    in_config = {s.get("set"): s.get("sheet") for s in cfg["series"] if s.get("set")}
    print("Scansione set CMF su BrickLink:\n")
    missing = []
    for set_no in candidates:
        try:
            info = client.get_set_info(set_no)
        except Exception as exc:
            print(f"  {set_no:<10} ERRORE: {exc}")
            continue
        if not info:
            continue
        nome = html.unescape(info.get("name", ""))
        anno = info.get("year_released", "")
        sheet = in_config.get(set_no)
        if "minifig" not in nome.lower():
            if sheet:
                print(f"  {set_no:<10} {anno}  (!) in config come '{sheet}' ma il nome e': {nome}")
            continue
        if not sheet:
            missing.append((set_no, anno, nome))
        stato = f"OK  -> foglio '{sheet}'" if sheet else "MANCA nella config"
        print(f"  {set_no:<10} {anno}  {stato:<32} {nome}")
    print("\n" + "=" * 60)
    if missing:
        print(f"Serie CMF NON presenti in config.json ({len(missing)}):")
        for set_no, anno, nome in missing:
            print(f'  {{ "sheet": "...", "label": "{nome} ({anno})", "set": "{set_no}" }},')
    else:
        print("La config contiene tutte le serie CMF trovate.")
    print(f"\nChiamate API usate: {client.calls}")


def cmd_photos_only(wb, series, out_path, currency, images):
    done = 0
    for s in series:
        sheet = s.get("sheet")
        if sheet not in wb.sheetnames:
            continue
        title, rows = read_sheet_rows(wb[sheet])
        if not rows:
            continue
        upsert_sheet(wb, sheet, title, rows, currency, images)
        done += 1
        print(f"  {sheet:<18} {len(rows)} foto")
    save_workbook_safe(wb, out_path)
    print(f"\nFatto: foto inserite in {done} fogli -> {out_path}")


def main():
    parser = argparse.ArgumentParser(description="Aggiorna l'Excel delle minifigure LEGO da BrickLink.")
    parser.add_argument("--config", default=os.path.join(HERE, "config.json"), help="percorso config.json")
    parser.add_argument("--output", default=None, help="file Excel di output (default da config)")
    parser.add_argument("--only", default=None, help="aggiorna solo questi fogli (es. \"01,Disney 1\")")
    parser.add_argument("--list", action="store_true", help="elenca le serie configurate ed esci")
    parser.add_argument("--verify", action="store_true", help="controlla i numeri di set, senza prezzi")
    parser.add_argument("--discover", action="store_true", help="cerca serie CMF mancanti nella config")
    parser.add_argument("--solo-foto", action="store_true", help="aggiunge solo le foto (0 chiamate API)")
    args = parser.parse_args()

    cfg = load_config(args.config)
    settings = cfg["settings"]
    series = select_series(cfg["series"], args.only)
    if args.list:
        return cmd_list(cfg)

    pc = price_settings(settings)
    out_path = args.output or settings.get("output_file", "bricklink_minifigures.xlsx")
    if not os.path.isabs(out_path):
        out_path = os.path.join(HERE, out_path)
    images = ImageFetcher(os.path.join(HERE, "immagini")) if settings.get("images", True) else None

    if args.solo_foto:
        return cmd_photos_only(open_workbook(out_path), series, out_path, pc["currency"], images)

    check_credentials(cfg["credentials"])
    client = BrickLinkClient(cfg["credentials"],
                             sleep=float(settings.get("request_sleep_seconds", 0.3)),
                             max_retries=int(settings.get("max_retries", 3)))
    if args.discover:
        return cmd_discover(client, cfg)
    if args.verify:
        return cmd_verify(client, series)

    # ---- Aggiornamento prezzi -------------------------------------------------
    wb = open_workbook(out_path)
    filtro = describe_filter(pc)
    budget = int(settings.get("daily_call_budget", 4800))
    print(f"Filtro prezzi: {filtro}")
    updated, skipped, not_done = [], [], []

    for i, s in enumerate(series):
        sheet, label = s.get("sheet"), s.get("label", s.get("sheet"))
        if not s.get("set") and not s.get("prefix"):
            print(f"[salto] {sheet}: ne' 'set' ne' 'prefix' configurati (vedi config.json).")
            skipped.append(sheet)
            continue
        origine = f"codici {s['prefix']}-*" if s.get("prefix") else f"set {s['set']}"
        print(f"\n=== {sheet}  ({origine} - {label}) ===")
        try:
            figs = series_figures(client, s)
            if not figs:
                print(f"[salto] {sheet}: nessun personaggio trovato, foglio non toccato.")
                skipped.append(sheet)
                continue
            if client.calls + 4 * len(figs) > budget:
                not_done = [x.get("sheet") for x in series[i:]]
                print(f"[stop] il limite giornaliero di {budget} chiamate verrebbe superato.")
                break
            rows = fetch_prices(client, figs, pc, print)
        except Exception as exc:
            if re.search(r"429|too.?many|exceed|limit|quota", str(exc), re.I):
                print(f"[stop] BrickLink rifiuta le richieste (limite giornaliero?): {exc}")
                not_done = [x.get("sheet") for x in series[i:]]
                break
            print(f"[errore] {sheet}: {exc} -- foglio saltato.")
            skipped.append(sheet)
            continue

        title = f"{label}  |  {origine}  |  agg. {datetime.now():%Y-%m-%d %H:%M}"
        upsert_sheet(wb, sheet, title, rows, pc["currency"], images)
        updated.append(sheet)
        # Salvataggio dopo ogni serie: se qualcosa si interrompe, i fogli fatti restano.
        write_info_sheet(wb, filtro, updated)
        reorder_sheets(wb, [x.get("sheet") for x in cfg["series"]])
        save_workbook_safe(wb, out_path)
        print(f"    salvato ({len(rows)} minifig) -> {out_path}")

    print("\n" + "=" * 60)
    print(f"Fatto. Fogli aggiornati: {len(updated)}  |  saltati: {len(skipped)}")
    if skipped:
        print("Saltati: " + ", ".join(skipped))
    print(f"Chiamate API usate: {client.calls}  (limite BrickLink ~5000/giorno)")
    if not_done:
        print(f"\n(!) Non aggiornate per il limite giornaliero: {', '.join(not_done)}")
        print(f'    Domani rilancia solo quelle:  run.bat --only "{",".join(not_done)}"')
    print(f"File: {out_path}")


if __name__ == "__main__":
    try:
        main()
    except KeyboardInterrupt:
        print("\n\n(!) Interrotto. I fogli gia' salvati restano nell'Excel.")
        sys.exit(1)
