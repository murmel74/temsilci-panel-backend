# -*- coding: utf-8 -*-
from __future__ import annotations

import os
import json
import hashlib
import re
import time
import threading
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Callable, Dict, List, Optional, Tuple

import pandas as pd
import requests
from bs4 import BeautifulSoup
from dateutil import parser as dtparser

from openpyxl import Workbook, load_workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils.dataframe import dataframe_to_rows
from openpyxl.worksheet.table import Table, TableStyleInfo

from reportlab.lib.pagesizes import A4
from reportlab.lib.units import cm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.pdfgen import canvas


# =========================================================
# VARSAYILAN AYARLAR
# =========================================================
DEFAULT_INPUT_SHEET_NAME = 0
DEFAULT_KLASMAN_SHEET_NAME = 0
REQUEST_TIMEOUT = 25
SLEEP_BETWEEN_REQUESTS = 0.3

USER_AGENT = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
    "(KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36"
)

POLITE_MODE = True
FAST_SCRAPING = False
PARALLEL_SCRAPING = False
MAX_WORKERS = 6

_thread_local = threading.local()


APP_NAME = "TemsilciPanel"

def get_user_documents_dir() -> Path:
    home = Path.home()
    docs = home / "Documents"
    return docs if docs.exists() else home

USER_BASE_DIR = get_user_documents_dir() / APP_NAME
USER_CACHE_DIR = USER_BASE_DIR / "cache"
USER_OUTPUT_DIR = USER_BASE_DIR / "output"
USER_TEMP_DIR = USER_BASE_DIR / "temp"
SETTINGS_FILE = USER_BASE_DIR / "app_settings.json"

for _p in (USER_BASE_DIR, USER_CACHE_DIR, USER_OUTPUT_DIR, USER_TEMP_DIR):
    _p.mkdir(parents=True, exist_ok=True)

CACHE_DIR = USER_CACHE_DIR
CACHE_ENABLED = True

def get_cache_path(url: str) -> Path:
    h = hashlib.md5(url.encode("utf-8")).hexdigest()
    return CACHE_DIR / f"{h}.json"

def load_from_cache(url: str) -> Optional[str]:
    if not CACHE_ENABLED:
        return None
    path = get_cache_path(url)
    if path.exists():
        try:
            return path.read_text(encoding="utf-8")
        except Exception:
            return None
    return None

def save_to_cache(url: str, html: str) -> None:
    if not CACHE_ENABLED or not html:
        return
    path = get_cache_path(url)
    try:
        path.write_text(html, encoding="utf-8")
    except Exception:
        pass

def clear_cache_dir() -> None:
    if not CACHE_DIR.exists():
        return
    for fp in CACHE_DIR.glob("*.json"):
        try:
            fp.unlink()
        except Exception:
            pass



# =========================================================
# DASHBOARD RENK / STİL
# =========================================================
NAVY = "1F4E78"
BLUE = "D9EAF7"
MID_BLUE = "9DC3E6"
SKY = "EAF4FB"
GOLD = "D9A300"
GOLD_LIGHT = "FFF2CC"
GREEN = "2E7D32"
GREEN_LIGHT = "E2F0D9"
RED = "C00000"
RED_LIGHT = "FDE9E7"
GRAY = "666666"
GRAY_LIGHT = "F3F4F6"
LAVENDER = "EDE7F6"
PURPLE = "6A1B9A"
TOP10_FILL = "E8F1FB"
WHITE = "FFFFFF"
BLACK = "000000"
ORANGE = "F4B183"
LIGHT_ORANGE = "FCE4D6"
TEAL = "117A65"
TEAL_LIGHT = "D5F5E3"
LIGHT_YELLOW = "FFF9DB"

THIN_GRAY = Side(style="thin", color="C9D2DC")
MED_BLUE = Side(style="medium", color=NAVY)
ALL_BORDER = Border(left=THIN_GRAY, right=THIN_GRAY, top=THIN_GRAY, bottom=THIN_GRAY)
BOX_BORDER = Border(left=MED_BLUE, right=MED_BLUE, top=MED_BLUE, bottom=MED_BLUE)
BOTTOM_BORDER = Border(bottom=MED_BLUE)

CENTER = Alignment(horizontal="center", vertical="center")
CENTER_WRAP = Alignment(horizontal="center", vertical="center", wrap_text=True)
LEFT = Alignment(horizontal="left", vertical="center")
LEFT_WRAP = Alignment(horizontal="left", vertical="center", wrap_text=True)

TITLE_FONT = Font(name="Calibri", size=12, bold=True, color=NAVY)
HEADER_FONT = Font(name="Calibri", size=11, bold=True, color=WHITE)
BODY_FONT = Font(name="Calibri", size=10, color=BLACK)
BODY_BOLD = Font(name="Calibri", size=10, bold=True, color=BLACK)
BIG_VALUE_FONT = Font(name="Calibri", size=14, bold=True, color=NAVY)
KPI_VALUE_FONT = Font(name="Calibri", size=16, bold=True, color=NAVY)
KPI_TITLE_FONT = Font(name="Calibri", size=10, bold=True, color=NAVY)

KNOWN_SECTION_TITLES = {
    "Temsilci Görev Sayıları (Filtreye Duyarlı)",
    "Lig / Sezon Özeti (Filtreye Duyarlı)",
    "Ay Bazlı Analiz (Filtreye Duyarlı)",
    "Hafta (ISO) Bazlı Analiz (Filtreye Duyarlı)",
}


# =========================================================
# YARDIMCILAR
# =========================================================
def make_logger(callback: Optional[Callable[[str], None]] = None):
    def _log(msg: str) -> None:
        if callback:
            callback(str(msg))
        else:
            print(msg, flush=True)
    return _log


def create_session() -> requests.Session:
    session = requests.Session()
    session.headers.update({"User-Agent": USER_AGENT})
    return session


def safe_filename(base: str, ext: str, output_dir: Optional[str] = None) -> str:
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    name = f"{base}_{ts}{ext}"
    return os.path.join(output_dir, name) if output_dir else name


def safe_output_name(src: Path, suffix: str = "_dashboard") -> Path:
    return src.with_name(src.stem + suffix + src.suffix)


def normalize_text(s: str) -> str:
    if s is None:
        return ""
    s = s.replace("\xa0", " ")
    s = re.sub(r"\s+", " ", s).strip()
    return s


def parse_datetime_tr(s: str) -> Optional[datetime]:
    s = normalize_text(s)
    if not s:
        return None
    try:
        return dtparser.parse(s, dayfirst=True, fuzzy=True)
    except Exception:
        return None


def season_from_date(dt: Optional[datetime]) -> str:
    if not dt:
        return ""
    y = dt.year
    return f"{y}/{y+1}" if dt.month >= 8 else f"{y-1}/{y}"


def iso_week_label(dt: Optional[datetime]) -> str:
    if not dt:
        return ""
    iso_year, iso_week, _ = dt.isocalendar()
    return f"{iso_year}-W{iso_week:02d}"


def month_label(dt: Optional[datetime]) -> str:
    if not dt:
        return ""
    return f"{dt.year}-{dt.month:02d}"


def strip_role_from_name(raw: str) -> str:
    t = normalize_text(raw)
    t = re.sub(r"\(\s*[^)]*temsilci[^)]*\)", "", t, flags=re.I).strip()
    t = re.sub(r"\btemsilci(ler)?\b[:\-]?", "", t, flags=re.I).strip()
    t = re.sub(r"[-:]+$", "", t).strip()
    return t


def load_klasman_map(path: str, sheet=0, log_func=None) -> Dict[str, str]:
    log = log_func or print
    path = (path or "").strip()
    if not path:
        return {}
    if not os.path.exists(path):
        log(f"[Uyarı] Klasman eşleştirme dosyası bulunamadı: {path} (atlanıyor)")
        return {}
    try:
        if path.lower().endswith((".xlsx", ".xls")):
            df = pd.read_excel(path, sheet_name=sheet)
        else:
            df = pd.read_csv(path, sep=None, engine="python")
    except Exception as e:
        log(f"[Uyarı] Klasman eşleştirme dosyası okunamadı: {e} (atlanıyor)")
        return {}

    cols = [str(c).strip() for c in df.columns]
    df.columns = cols

    if "Temsilci" not in df.columns or "Klasman" not in df.columns:
        if df.shape[1] >= 2:
            df = df.iloc[:, :2].copy()
            df.columns = ["Temsilci", "Klasman"]
        else:
            log("[Uyarı] Klasman dosyasında yeterli sütun yok (atlanıyor)")
            return {}

    mp: Dict[str, str] = {}
    for _, row in df.iterrows():
        name = normalize_text(str(row.get("Temsilci", "")))
        klas = normalize_text(str(row.get("Klasman", "")))
        if name and klas and name not in mp:
            mp[name] = klas

    log(f"[Bilgi] Klasman eşleştirme yüklendi: {len(mp)} kayıt")
    return mp


# =========================================================
# PDF FONT
# =========================================================
def register_turkish_font() -> str:
    script_dir = os.path.dirname(os.path.abspath(__file__))
    candidates = [
        r"C:\Windows\Fonts\DejaVuSans.ttf",
        r"C:\Windows\Fonts\arial.ttf",
        r"C:\Windows\Fonts\Arial.ttf",
        os.path.join(script_dir, "DejaVuSans.ttf"),
        os.path.join(script_dir, "fonts", "DejaVuSans.ttf"),
    ]

    for fp in candidates:
        try:
            if fp and os.path.exists(fp):
                try:
                    pdfmetrics.getFont("TRFont")
                    return "TRFont"
                except Exception:
                    pass
                pdfmetrics.registerFont(TTFont("TRFont", fp))
                return "TRFont"
        except Exception:
            continue

    return "Helvetica"


# =========================================================
# MODEL
# =========================================================
@dataclass
class MatchData:
    url: str
    tur: str = ""
    organizasyon: str = ""
    mac_kodu: str = ""
    stad: str = ""
    tarih_saat_raw: str = ""
    tarih_saat: Optional[datetime] = None
    sezon: str = ""
    hafta_iso: str = ""
    ay: str = ""
    ev_sahibi: str = ""
    deplasman: str = ""
    temsilciler: List[str] = None
    hata: str = ""

    def __post_init__(self):
        if self.temsilciler is None:
            self.temsilciler = []


# =========================================================
# WEB / PARSE
# =========================================================
def fetch_page(
    url: str,
    session: requests.Session,
    log_callback: Optional[Callable[[str], None]] = None,
    use_cache: bool = True,
    force_refresh: bool = False,
) -> Tuple[Optional[str], Optional[str]]:
    try:
        if use_cache and not force_refresh:
            cached_html = load_from_cache(url)
            if cached_html:
                if log_callback:
                    log_callback(f"[CACHE] Kullanıldı: {url}")
                return cached_html, None

        if log_callback:
            if force_refresh:
                log_callback(f"[WEB] Güncel çekiliyor (cache yok sayıldı): {url}")
            else:
                log_callback(f"[WEB] Çekiliyor: {url}")

        r = session.get(url, timeout=REQUEST_TIMEOUT)
        if r.status_code != 200:
            return None, f"HTTP {r.status_code}"

        enc = r.encoding or "utf-8"
        if enc.lower() in ("iso-8859-1", "latin-1"):
            enc = "windows-1254"

        text = r.content.decode(enc, errors="replace")

        if use_cache and text:
            save_to_cache(url, text)

        return text, None

    except Exception as e:
        return None, f"İstek hatası: {type(e).__name__}: {e}"


def soup_from_html(html: str) -> BeautifulSoup:
    try:
        return BeautifulSoup(html, "lxml")
    except Exception:
        return BeautifulSoup(html, "html.parser")


_TUR_HEADER_RE = re.compile(r"\b([1-9])\s*\.?\s*Tur\s*Maç", re.IGNORECASE)


def extract_page598_detaylar_with_tur(html: str, page_url: str) -> List[Tuple[str, str]]:
    soup = soup_from_html(html)
    current_tur = ""
    out: List[Tuple[str, str]] = []
    seen: set[str] = set()

    for node in soup.find_all(["tr", "div", "td", "p", "span"]):
        txt = normalize_text(node.get_text(" ", strip=True))
        if txt:
            m = _TUR_HEADER_RE.search(txt)
            if m:
                current_tur = f"{m.group(1)}. TUR"

        for a in node.find_all("a"):
            a_txt = normalize_text(a.get_text(" ", strip=True)).lower()
            href = a.get("href") or ""
            if not href:
                continue
            if "detay" not in a_txt:
                continue

            full = requests.compat.urljoin(page_url, href)
            if full in seen:
                continue
            seen.add(full)
            out.append((full, current_tur))

    return out


def expand_input_urls(
    urls: List[str],
    session: requests.Session,
    force_refresh: bool = False,
) -> List[Tuple[str, str]]:
    expanded: List[Tuple[str, str]] = []
    seen: set[str] = set()

    for u in urls:
        if "pageID=598" not in u:
            if u not in seen:
                expanded.append((u, ""))
                seen.add(u)
            continue

        html, err = fetch_page(
            u,
            session,
            use_cache=True,
            force_refresh=force_refresh,
        )

        if err or not html:
            if u not in seen:
                expanded.append((u, ""))
                seen.add(u)
            continue

        dets = extract_page598_detaylar_with_tur(html, u)
        if dets:
            for link, tur in dets:
                if link not in seen:
                    expanded.append((link, tur))
                    seen.add(link)
        else:
            if u not in seen:
                expanded.append((u, ""))
                seen.add(u)

        if POLITE_MODE:
            time.sleep(SLEEP_BETWEEN_REQUESTS)

    return expanded


def find_first_text_by_id_contains(soup: BeautifulSoup, id_sub: str) -> str:
    tag = soup.find(
        lambda t: getattr(t, "name", None) is not None
        and t.has_attr("id")
        and id_sub in t.get("id", "")
    )
    if not tag:
        return ""
    return normalize_text(tag.get_text(" ", strip=True))


def find_first_anchor_text_by_id_contains(soup: BeautifulSoup, id_sub: str) -> str:
    tag = soup.find(
        lambda t: getattr(t, "name", None) == "a"
        and t.has_attr("id")
        and id_sub in t.get("id", "")
    )
    if not tag:
        return ""
    return normalize_text(tag.get_text(" ", strip=True))


def parse_match(html: str, url: str, tur: str = "") -> MatchData:
    s = soup_from_html(html)
    md = MatchData(url=url, tur=tur)

    md.organizasyon = find_first_text_by_id_contains(s, "MacBilgiDisplay1_dtMacBilgisi_lblOrganizasyonAdi")
    md.organizasyon = md.organizasyon.replace("  ", " ").strip()
    md.mac_kodu = find_first_text_by_id_contains(s, "MacBilgiDisplay1_dtMacBilgisi_lblKod")
    md.stad = find_first_anchor_text_by_id_contains(s, "MacBilgiDisplay1_dtMacBilgisi_lnkStad")
    md.tarih_saat_raw = find_first_text_by_id_contains(s, "MacBilgiDisplay1_dtMacBilgisi_lblTarih")
    md.tarih_saat = parse_datetime_tr(md.tarih_saat_raw)
    md.sezon = season_from_date(md.tarih_saat)
    md.hafta_iso = iso_week_label(md.tarih_saat)
    md.ay = month_label(md.tarih_saat)
    md.ev_sahibi = find_first_anchor_text_by_id_contains(s, "MacBilgiDisplay1_dtMacBilgisi_lnkTakim1")
    md.deplasman = find_first_anchor_text_by_id_contains(s, "MacBilgiDisplay1_dtMacBilgisi_lnkTakim2")

    temsilci_nodes = s.find_all(
        lambda t: getattr(t, "name", None) is not None
        and t.has_attr("id")
        and "MacBilgiDisplay1_dtMacBilgisi_tem_" in t.get("id", "")
        and normalize_text(t.get_text(" ", strip=True))
    )

    reps: List[str] = []
    for node in temsilci_nodes:
        txt = normalize_text(node.get_text(" ", strip=True))
        if re.search(r"temsilci", txt, flags=re.I):
            name = strip_role_from_name(txt)
            if name:
                reps.append(name)

    if not reps:
        full_text = normalize_text(s.get_text("\n", strip=True))
        m = re.search(r"Temsilciler?\s*[:\-]\s*(.+)", full_text, flags=re.I)
        if m:
            tail = m.group(1).split("\n")[0]
            parts = re.split(r"[;,/]| ve ", tail, flags=re.I)
            for p in parts:
                p = normalize_text(strip_role_from_name(p))
                if len(p) >= 5:
                    reps.append(p)

    seen = set()
    uniq = []
    for t in reps:
        if t not in seen:
            uniq.append(t)
            seen.add(t)
    md.temsilciler = uniq

    if not md.temsilciler:
        md.hata = "Temsilci bulunamadı (format farklı olabilir)"
    if not md.ev_sahibi or not md.deplasman:
        md.hata = (md.hata + " | " if md.hata else "") + "Ev/Deplasman okunamadı"

    return md


# =========================================================
# EXCEL OKUMA
# =========================================================
def read_urls_from_excel(path: str, input_sheet_name=0) -> List[str]:
    df = pd.read_excel(path, sheet_name=input_sheet_name, header=None)
    col0 = df.iloc[:, 0].astype(str).tolist()

    urls = []
    for i, v in enumerate(col0):
        if i == 0:
            continue
        v = v.strip()
        if not v or v.lower() == "nan":
            continue
        v = v.strip('"').strip("'").strip()
        if v.startswith("http"):
            urls.append(v)
    return urls


# =========================================================
# DATAFRAME
# =========================================================
def build_outputs(matches: List[MatchData], klasman_map: Dict[str, str] | None = None):
    rows = []
    for m in matches:
        if m.hata and not m.temsilciler:
            rows.append({
                "Temsilci": "",
                "Aynı Maç 2. Temsilci": "",
                "Aynı Maç 3. Temsilci": "",
                "Aynı Maç 4. Temsilci": "",
                "Tur": m.tur,
                "Lig/Organizasyon": m.organizasyon,
                "Maç Kodu": m.mac_kodu,
                "Tarih-Saat": m.tarih_saat_raw,
                "Sezon": m.sezon,
                "ISO Hafta": m.hafta_iso,
                "Ay": m.ay,
                "Stat": m.stad,
                "Ev Sahibi": m.ev_sahibi,
                "Deplasman": m.deplasman,
                "URL": m.url,
                "Hata": m.hata,
            })
            continue

        reps = m.temsilciler[:] if m.temsilciler else []

        second = reps[1] if len(reps) >= 2 else ""
        third = reps[2] if len(reps) >= 3 else ""
        fourth = reps[3] if len(reps) >= 4 else ""

        for idx, rep in enumerate(reps):
            rows.append({
                "Temsilci": rep,
                "Aynı Maç 2. Temsilci": (second if idx == 0 else ""),
                "Aynı Maç 3. Temsilci": (third if idx == 0 else ""),
                "Aynı Maç 4. Temsilci": (fourth if idx == 0 else ""),
                "Tur": m.tur,
                "Lig/Organizasyon": m.organizasyon,
                "Maç Kodu": m.mac_kodu,
                "Tarih-Saat": m.tarih_saat_raw,
                "Sezon": m.sezon,
                "ISO Hafta": m.hafta_iso,
                "Ay": m.ay,
                "Stat": m.stad,
                "Ev Sahibi": m.ev_sahibi,
                "Deplasman": m.deplasman,
                "URL": m.url,
                "Hata": m.hata,
            })

    detail_df = pd.DataFrame(rows)

    if 'Klasman' not in detail_df.columns:
        detail_df.insert(detail_df.columns.get_loc('Temsilci') + 1, 'Klasman', '')

    if klasman_map:
        def _kkey(x: str) -> str:
            return normalize_text(str(x)).casefold()
        km = {_kkey(k): normalize_text(v) for k, v in klasman_map.items() if str(k).strip()}
        detail_df["Klasman"] = detail_df["Temsilci"].apply(lambda t: km.get(_kkey(t), ""))

    detail_df["__sort"] = detail_df["Temsilci"].fillna("").apply(lambda x: (0, x) if x else (1, ""))
    detail_df = detail_df.sort_values("__sort").drop(columns=["__sort"]).reset_index(drop=True)

    valid = detail_df[detail_df["Temsilci"].astype(str).str.len() > 0].copy()
    counts_df = (
        valid.groupby("Temsilci", as_index=False)
        .size()
        .rename(columns={"size": "Görev Sayısı"})
        .sort_values("Görev Sayısı", ascending=False)
        .reset_index(drop=True)
    )

    if klasman_map:
        def _kkey2(x: str) -> str:
            return normalize_text(str(x)).casefold()
        km2 = {_kkey2(k): normalize_text(v) for k, v in klasman_map.items() if str(k).strip()}

        if "Klasman" not in counts_df.columns:
            counts_df.insert(1, "Klasman", counts_df["Temsilci"].apply(lambda t: km2.get(_kkey2(t), "")))
        else:
            counts_df["Klasman"] = counts_df["Temsilci"].apply(lambda t: km2.get(_kkey2(t), ""))

    top10_df = counts_df.head(10).copy()

    lig_sezon_df = (
        valid.groupby(["Lig/Organizasyon", "Sezon"], as_index=False)
        .size()
        .rename(columns={"size": "Toplam Görev"})
        .sort_values("Toplam Görev", ascending=False)
        .reset_index(drop=True)
    )

    month_df = (
        valid.groupby("Ay", as_index=False)
        .size()
        .rename(columns={"size": "Toplam Görev"})
        .sort_values("Ay", ascending=False)
        .reset_index(drop=True)
    )

    week_df = (
        valid.groupby("ISO Hafta", as_index=False)
        .size()
        .rename(columns={"size": "Toplam Görev"})
        .sort_values("ISO Hafta", ascending=False)
        .reset_index(drop=True)
    )

    valid_weeks = valid[
        (valid["Temsilci"].astype(str).str.strip() != "") &
        (valid["ISO Hafta"].astype(str).str.strip() != "")
    ].copy()

    if not valid_weeks.empty:
        valid_weeks["Temsilci"] = valid_weeks["Temsilci"].astype(str).apply(normalize_text)
        valid_weeks["ISO Hafta"] = valid_weeks["ISO Hafta"].astype(str).apply(normalize_text)

        week_order = sorted(valid_weeks["ISO Hafta"].dropna().unique().tolist())
        temsilci_order = sorted(valid_weeks["Temsilci"].dropna().unique().tolist(), key=lambda x: x.casefold())

        matrix = (
            valid_weeks.assign(Tik="✓")
            .drop_duplicates(subset=["Temsilci", "ISO Hafta"])
            .pivot(index="Temsilci", columns="ISO Hafta", values="Tik")
            .reindex(index=temsilci_order, columns=week_order)
            .fillna("")
            .reset_index()
        )

        klas_lookup = {}
        if "Klasman" in detail_df.columns:
            det2 = detail_df[["Temsilci", "Klasman"]].copy()
            det2["Temsilci"] = det2["Temsilci"].astype(str).apply(normalize_text)
            det2["Klasman"] = det2["Klasman"].astype(str).apply(normalize_text)
            for _, rr in det2.iterrows():
                if rr["Temsilci"] and rr["Temsilci"] not in klas_lookup and rr["Klasman"]:
                    klas_lookup[rr["Temsilci"]] = rr["Klasman"]

        matrix.insert(1, "Klasman", matrix["Temsilci"].map(lambda x: klas_lookup.get(normalize_text(str(x)), "")))
        rep_week_matrix_df = matrix
    else:
        rep_week_matrix_df = pd.DataFrame(columns=["Temsilci", "Klasman"])

    return detail_df, counts_df, top10_df, lig_sezon_df, month_df, week_df, rep_week_matrix_df


# =========================================================
# EXCEL YAZMA
# =========================================================
def autosize_columns(ws, max_width: int = 55):
    for col in ws.columns:
        max_len = 0
        for cell in col:
            val = "" if cell.value is None else str(cell.value)
            max_len = max(max_len, len(val))
        ws.column_dimensions[col[0].column_letter].width = min(max(10, max_len + 2), max_width)


def style_header(ws, header_row: int = 1):
    fill = PatternFill("solid", fgColor="FF1F4E79")
    font = Font(color="FFFFFF", bold=True)
    align = Alignment(horizontal="center", vertical="center", wrap_text=True)
    thin = Side(style="thin", color="CCCCCC")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    for cell in ws[header_row]:
        cell.fill = fill
        cell.font = font
        cell.alignment = align
        cell.border = border

    ws.freeze_panes = ws["A2"]


def add_table(ws, start_cell: str, end_cell: str, name: str):
    tab = Table(displayName=name, ref=f"{start_cell}:{end_cell}")
    style = TableStyleInfo(name="TableStyleMedium9", showRowStripes=True)
    tab.tableStyleInfo = style
    ws.add_table(tab)


def write_excel(detail_df, temsilci_counts_df, top10_df, lig_sezon_df, month_df, week_df,
                rep_week_matrix_df, output_path: str, klasman_map: Optional[Dict[str, str]] = None) -> str:

    if "Klasman" not in detail_df.columns and "Temsilci" in detail_df.columns:
        detail_df.insert(detail_df.columns.get_loc("Temsilci") + 1, "Klasman", "")

    if "__Visible" not in detail_df.columns:
        detail_df["__Visible"] = ""

    wb = Workbook()

    ws1 = wb.active
    ws1.title = "Detay"
    for row in dataframe_to_rows(detail_df, index=False, header=True):
        ws1.append(row)

    style_header(ws1, 1)
    autosize_columns(ws1)

    header_vals = [ws1.cell(row=1, column=col).value for col in range(1, ws1.max_column + 1)]

    def col_index(name: str) -> int:
        try:
            return header_vals.index(name) + 1
        except ValueError:
            return -1

    col_temsilci = col_index("Temsilci")
    col_visible = col_index("__Visible")

    if col_temsilci > 0 and col_visible > 0:
        temsilci_letter = ws1.cell(row=1, column=col_temsilci).column_letter
        visible_letter = ws1.cell(row=1, column=col_visible).column_letter
        for r in range(2, ws1.max_row + 1):
            ws1[f"{visible_letter}{r}"].value = f"=SUBTOTAL(103,{temsilci_letter}{r})"

    end_row = ws1.max_row
    end_col = ws1.max_column
    add_table(ws1, "A1", ws1.cell(row=end_row, column=end_col).coordinate, "DetayTablo")

    ws2 = wb.create_sheet("Ozet")
    ws2["A1"] = "Filtre Durumu"
    ws2["A1"].font = Font(bold=True, size=12)
    ws2["B1"] = '=IF(SUBTOTAL(103,DetayTablo[Temsilci])<COUNTA(DetayTablo[Temsilci]),"⚠ Filtre Aktif","Filtre Kapalı")'
    ws2["A2"] = "Görünen Satır (Detay)"
    ws2["B2"] = "=SUBTOTAL(103,DetayTablo[Temsilci])"
    ws2["A3"] = "Toplam Satır (Detay)"
    ws2["B3"] = "=COUNTA(DetayTablo[Temsilci])"

    ws2["D1"] = "En Çok Görev Alan Temsilci"
    ws2["D1"].font = Font(bold=True, size=12)
    ws2["D2"] = "Temsilci"
    ws2["D3"] = "Görev Sayısı"

    title_row = 5
    header_row = 6
    data_start = 7

    ws2.cell(row=title_row, column=1, value="Temsilci Görev Sayıları (Filtreye Duyarlı)").font = Font(bold=True, size=12)
    ws2.cell(row=header_row, column=1, value="Temsilci")
    ws2.cell(row=header_row, column=2, value="Klasman")
    ws2.cell(row=header_row, column=3, value="Görünen Görev Sayısı")
    ws2.cell(row=header_row, column=4, value="Sıra (benzersiz)")

    temsilci_list = []
    klasman_lookup = {}
    if 'Temsilci' in detail_df.columns and 'Klasman' in detail_df.columns:
        for t, k in zip(detail_df['Temsilci'].astype(str).tolist(), detail_df['Klasman'].astype(str).tolist()):
            t2 = normalize_text(str(t))
            if t2 and t2 not in klasman_lookup and normalize_text(str(k)):
                klasman_lookup[t2] = normalize_text(str(k))

    if not temsilci_counts_df.empty and "Temsilci" in temsilci_counts_df.columns:
        temsilci_list = [str(x) for x in temsilci_counts_df["Temsilci"].tolist() if str(x).strip()]
    elif "Temsilci" in detail_df.columns:
        temsilci_list = sorted({str(x).strip() for x in detail_df["Temsilci"].tolist() if str(x).strip()})

    for i, name in enumerate(temsilci_list):
        rr = data_start + i
        ws2.cell(row=rr, column=1, value=name)
        ws2.cell(row=rr, column=2, value=klasman_lookup.get(normalize_text(str(name)), ""))

    data_end = data_start + len(temsilci_list) - 1
    if data_end < data_start:
        data_end = data_start

    for r in range(data_start, data_end + 1):
        ws2.cell(row=r, column=3).value = f'=IF(A{r}="","",SUMIFS(DetayTablo[__Visible],DetayTablo[Temsilci],A{r}))'

    b_rng = f"$C${data_start}:$C${data_end}"
    for r in range(data_start, data_end + 1):
        ws2.cell(row=r, column=4).value = f'=IF(C{r}<=0,"",RANK(C{r},{b_rng},0)+COUNTIF($C${data_start}:C{r},C{r})-1)'

    ws2["E2"] = f'=IFERROR(INDEX($A${data_start}:$A${data_end},MATCH(MAX({b_rng}),{b_rng},0)),"")'
    ws2["E3"] = f"=IFERROR(MAX({b_rng}),0)"

    for cell in ws2[header_row]:
        cell.font = Font(bold=True)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    ws2["E5"] = "Top 10 Temsilci (Filtreye Duyarlı)"
    ws2["E5"].font = Font(bold=True, size=12)
    ws2["E6"] = "Temsilci"
    ws2["F6"] = "Klasman"
    ws2["G6"] = "Görünen Görev Sayısı"
    ws2["E6"].font = Font(bold=True)
    ws2["F6"].font = Font(bold=True)
    ws2["G6"].font = Font(bold=True)

    rank_rng = f"$D${data_start}:$D${data_end}"
    name_rng = f"$A${data_start}:$A${data_end}"
    klas_rng = f"$B${data_start}:$B${data_end}"
    cnt_rng = f"$C${data_start}:$C${data_end}"

    for i in range(1, 11):
        rr = data_start + (i - 1)
        ws2.cell(row=rr, column=5).value = f'=IFERROR(INDEX({name_rng},MATCH({i},{rank_rng},0)),"")'
        ws2.cell(row=rr, column=6).value = f'=IF($E{rr}="","",IFERROR(INDEX({klas_rng},MATCH({i},{rank_rng},0)),""))'
        ws2.cell(row=rr, column=7).value = f'=IF($E{rr}="","",IFERROR(INDEX({cnt_rng},MATCH({i},{rank_rng},0)),0))'

    cats = Reference(ws2, min_col=5, min_row=data_start, max_row=data_start + 9)
    vals = Reference(ws2, min_col=7, min_row=data_start - 1, max_row=data_start + 9)
    chart = BarChart()
    chart.type = "col"
    chart.title = "Top 10 Temsilci - Görev Sayısı (Filtreye Duyarlı)"
    chart.y_axis.title = "Görev Sayısı"
    chart.x_axis.title = "Temsilci"
    chart.add_data(vals, titles_from_data=True)
    chart.set_categories(cats)
    chart.height = 11
    chart.width = 24
    ws2.add_chart(chart, "I5")

    cur = data_end + 3

    def write_two_key_summary(title: str, keys_df: pd.DataFrame, key1: str, key2: str, start_row: int) -> int:
        ws2.cell(row=start_row, column=1, value=title).font = Font(bold=True, size=12)
        ws2.cell(row=start_row + 1, column=1, value=key1).font = Font(bold=True)
        ws2.cell(row=start_row + 1, column=2, value=key2).font = Font(bold=True)
        ws2.cell(row=start_row + 1, column=3, value="Toplam Görev (Görünen)").font = Font(bold=True)

        pairs = []
        if not keys_df.empty and key1 in keys_df.columns and key2 in keys_df.columns:
            pairs = list(dict.fromkeys([(str(a), str(b)) for a, b in zip(keys_df[key1], keys_df[key2])]))

        row0 = start_row + 2
        for i, (a, b) in enumerate(pairs):
            r = row0 + i
            ws2.cell(row=r, column=1, value=a)
            ws2.cell(row=r, column=2, value=b)
            ws2.cell(row=r, column=3).value = f'=SUMIFS(DetayTablo[__Visible],DetayTablo[{key1}],A{r},DetayTablo[{key2}],B{r})'
        return row0 + len(pairs) + 2

    def write_one_key_summary(title: str, keys_df: pd.DataFrame, key: str, start_row: int) -> int:
        ws2.cell(row=start_row, column=1, value=title).font = Font(bold=True, size=12)
        ws2.cell(row=start_row + 1, column=1, value=key).font = Font(bold=True)
        ws2.cell(row=start_row + 1, column=2, value="Toplam Görev (Görünen)").font = Font(bold=True)

        vals_list = []
        if not keys_df.empty and key in keys_df.columns:
            vals_list = list(dict.fromkeys([str(x) for x in keys_df[key].tolist() if str(x).strip()]))

        row0 = start_row + 2
        for i, v in enumerate(vals_list):
            r = row0 + i
            ws2.cell(row=r, column=1, value=v)
            ws2.cell(row=r, column=2).value = f'=SUMIFS(DetayTablo[__Visible],DetayTablo[{key}],A{r})'
        return row0 + len(vals_list) + 2

    cur = write_two_key_summary("Lig / Sezon Özeti (Filtreye Duyarlı)", lig_sezon_df, "Lig/Organizasyon", "Sezon", cur)
    cur = write_one_key_summary("Ay Bazlı Analiz (Filtreye Duyarlı)", month_df, "Ay", cur)
    cur = write_one_key_summary("Hafta (ISO) Bazlı Analiz (Filtreye Duyarlı)", week_df, "ISO Hafta", cur)

    autosize_columns(ws2)

    ws_hf = wb.create_sheet("Hafta Cizelgesi")
    ws_hf["A1"] = "Temsilci Haftalık Görev Çizelgesi"
    ws_hf["A1"].font = Font(bold=True, size=13)
    ws_hf["A2"] = "Satırlar temsilcileri, B sütunu klasmanı, diğer sütunlar haftaları gösterir. İlgili haftada görev alan temsilciler ✓ ile işaretlenmiştir."

    start_row_hf = 4
    if rep_week_matrix_df is not None and not rep_week_matrix_df.empty:
        for row_idx, row in enumerate(dataframe_to_rows(rep_week_matrix_df, index=False, header=True), start=start_row_hf):
            for col_idx, value in enumerate(row, start=1):
                ws_hf.cell(row=row_idx, column=col_idx, value=value)

        header_row = start_row_hf
        data_start_row = header_row + 1
        data_end_row = ws_hf.max_row
        total_row = data_end_row + 1

        ws_hf.cell(row=total_row, column=1, value="Toplam ✓")
        ws_hf.cell(row=total_row, column=1).font = Font(bold=True)
        if ws_hf.max_column >= 2:
            ws_hf.cell(row=total_row, column=2, value="")

        for c in range(3, ws_hf.max_column + 1):
            col_letter = ws_hf.cell(row=header_row, column=c).column_letter
            ws_hf.cell(row=total_row, column=c).value = (
                f'=SUMPRODUCT(SUBTOTAL(103,OFFSET({col_letter}{data_start_row},ROW({col_letter}{data_start_row}:{col_letter}{data_end_row})-ROW({col_letter}{data_start_row}),0,1)),--({col_letter}{data_start_row}:{col_letter}{data_end_row}="✓"))'
            )
            ws_hf.cell(row=total_row, column=c).font = Font(bold=True)
            ws_hf.cell(row=total_row, column=c).alignment = Alignment(horizontal="center", vertical="center")

        style_header(ws_hf, header_row)
        ws_hf.freeze_panes = "C5"

        for r in range(data_start_row, data_end_row + 1):
            for c in range(3, ws_hf.max_column + 1):
                ws_hf.cell(row=r, column=c).alignment = Alignment(horizontal="center", vertical="center")

        autosize_columns(ws_hf, max_width=18)
        ws_hf.column_dimensions["A"].width = 28
        ws_hf.column_dimensions["B"].width = 14

        end_coord = ws_hf.cell(row=ws_hf.max_row, column=ws_hf.max_column).coordinate
        add_table(ws_hf, "A4", end_coord, "HaftaCizelgesiTablo")
    else:
        ws_hf["A4"] = "Temsilci"
        ws_hf["B4"] = "Klasman"
        style_header(ws_hf, 4)
        ws_hf["A5"] = "Veri yok"
        ws_hf.column_dimensions["A"].width = 28
        ws_hf.column_dimensions["B"].width = 14

    ws_chk = wb.create_sheet("Kontrol")
    ws_chk["A1"] = "Dosya Uygunluk Kontrolü"
    ws_chk["A1"].font = Font(bold=True, size=13)
    ws_chk["A3"] = "Kontrol"
    ws_chk["B3"] = "Sonuç"
    ws_chk["C3"] = "Açıklama"
    for c in ["A3", "B3", "C3"]:
        ws_chk[c].font = Font(bold=True)

    checks = [
        ("DetayTablo başlıkları", 'IF(ISNUMBER(MATCH("Temsilci",Detay!$1:$1,0)),"OK","HATA")', "Detay sayfasında 'Temsilci' başlığı var mı?"),
        ("Klasman sütunu", 'IF(ISNUMBER(MATCH("Klasman",Detay!$1:$1,0)),"OK","HATA")', "Detay sayfasında 'Klasman' başlığı var mı?"),
        ("__Visible sütunu", 'IF(ISNUMBER(MATCH("__Visible",Detay!$1:$1,0)),"OK","HATA")', "Filtreye duyarlı özet için gerekli yardımcı sütun."),
        ("URL sütunu", 'IF(ISNUMBER(MATCH("URL",Detay!$1:$1,0)),"OK","HATA")', "Detay sayfasında URL alanı var mı?"),
        ("Özet formülleri", 'IFERROR(IF(LEN(Ozet!B1)>0,"OK","HATA"),"HATA")', "Özet sayfasında filtre durumu formülü var mı?"),
    ]
    start = 4
    for i, (name, formula, desc) in enumerate(checks):
        r = start + i
        ws_chk.cell(row=r, column=1, value=name)
        ws_chk.cell(row=r, column=2, value=f"={formula}")
        ws_chk.cell(row=r, column=3, value=desc)

    ws_chk.column_dimensions["A"].width = 30
    ws_chk.column_dimensions["B"].width = 12
    ws_chk.column_dimensions["C"].width = 70

    ws_miss = wb.create_sheet("Eksikler")
    ws_miss["A1"] = "Eksik / Uyarı Raporları"
    ws_miss["A1"].font = Font(bold=True, size=13)

    ws_miss["A3"] = "Klasman Bulunamayan Temsilciler"
    ws_miss["A3"].font = Font(bold=True, size=12)

    try:
        tmp = detail_df.copy()
        tmp["Temsilci"] = tmp["Temsilci"].astype(str).apply(normalize_text)
        tmp["Klasman"] = tmp["Klasman"].astype(str).apply(normalize_text) if "Klasman" in tmp.columns else ""
        miss_names = sorted({t for t, k in zip(tmp["Temsilci"], tmp["Klasman"]) if t and not k})
    except Exception:
        miss_names = []

    ws_miss["A4"] = "Adet"
    ws_miss["B4"] = len(miss_names)
    ws_miss["A4"].font = Font(bold=True)
    ws_miss["B4"].font = Font(bold=True)

    r0 = 6
    ws_miss.cell(row=r0, column=1, value="Temsilci").font = Font(bold=True)
    for i, nm in enumerate(miss_names, start=1):
        ws_miss.cell(row=r0 + i, column=1, value=nm)

    r2 = r0 + len(miss_names) + 3
    ws_miss.cell(row=r2, column=1, value="Klasman Dosyasında Var, Detay'da Yok").font = Font(bold=True, size=12)

    if klasman_map:
        try:
            det_set = {normalize_text(x).casefold() for x in detail_df["Temsilci"].astype(str).tolist() if normalize_text(x)}
            km_set = {normalize_text(x).casefold() for x in klasman_map.keys() if normalize_text(x)}
            only_in_map = sorted({k for k in klasman_map.keys() if normalize_text(k).casefold() in (km_set - det_set)})
        except Exception:
            only_in_map = []
    else:
        only_in_map = []

    ws_miss.cell(row=r2 + 1, column=1, value="Adet").font = Font(bold=True)
    ws_miss.cell(row=r2 + 1, column=2, value=len(only_in_map)).font = Font(bold=True)

    ws_miss.cell(row=r2 + 3, column=1, value="Temsilci").font = Font(bold=True)
    for i, nm in enumerate(only_in_map, start=1):
        ws_miss.cell(row=r2 + 3 + i, column=1, value=normalize_text(nm))

    r3 = r2 + 3 + len(only_in_map) + 4
    ws_miss.cell(row=r3, column=1, value="Temsilci Bulunamayan / Hatalı Maçlar").font = Font(bold=True, size=12)

    ws_miss.cell(row=r3 + 1, column=1, value="URL").font = Font(bold=True)
    ws_miss.cell(row=r3 + 1, column=2, value="Lig/Organizasyon").font = Font(bold=True)
    ws_miss.cell(row=r3 + 1, column=3, value="Tarih-Saat").font = Font(bold=True)
    ws_miss.cell(row=r3 + 1, column=4, value="Hata").font = Font(bold=True)

    try:
        bad = detail_df.copy()
        bad["Temsilci"] = bad["Temsilci"].astype(str).apply(normalize_text)
        bad["Hata"] = bad["Hata"].astype(str).apply(normalize_text) if "Hata" in bad.columns else ""
        bad = bad[(bad["Temsilci"] == "") & (bad["Hata"] != "")]
        bad = bad.drop_duplicates(subset=["URL", "Hata"]) if "URL" in bad.columns else bad
        bad_rows = bad.to_dict("records")
    except Exception:
        bad_rows = []

    for i, rr in enumerate(bad_rows, start=1):
        rowi = r3 + 1 + i
        ws_miss.cell(row=rowi, column=1, value=rr.get("URL", ""))
        ws_miss.cell(row=rowi, column=2, value=rr.get("Lig/Organizasyon", ""))
        ws_miss.cell(row=rowi, column=3, value=rr.get("Tarih-Saat", ""))
        ws_miss.cell(row=rowi, column=4, value=rr.get("Hata", ""))

    ws_miss.column_dimensions["A"].width = 55
    ws_miss.column_dimensions["B"].width = 28
    ws_miss.column_dimensions["C"].width = 20
    ws_miss.column_dimensions["D"].width = 55
    ws_miss.freeze_panes = ws_miss["A6"]

    ws_macro = wb.create_sheet("Makro")
    ws_macro["A1"] = "Opsiyonel: Excel 2010 Renklendirme (VBA) - Talimat"
    ws_macro["A3"] = "Bu dosya makrosuz da çalışır. Renklendirmeyi Excel tarafında otomatik yapmak isterseniz VBA kullanabilirsiniz."
    ws_macro["A5"] = "Not: Filtreye duyarlı sayım ve Top10 için makro gerekmez."
    ws_macro.column_dimensions["A"].width = 120

    try:
        wb.save(output_path)
        return output_path
    except PermissionError:
        alt = safe_filename("temsilci_rapor", ".xlsx", os.path.dirname(output_path))
        wb.save(alt)
        return alt


# =========================================================
# DASHBOARD GÜZELLEŞTİRME
# =========================================================
def fill_row(ws, row: int, start_col: int, end_col: int, fill: PatternFill):
    for col in range(start_col, end_col + 1):
        ws.cell(row, col).fill = fill


def style_range_border(ws, min_row: int, max_row: int, min_col: int, max_col: int, border=ALL_BORDER):
    for r in range(min_row, max_row + 1):
        for c in range(min_col, max_col + 1):
            ws.cell(r, c).border = border


def zebra_rows(ws, start_row: int, end_row: int, start_col: int, end_col: int, even_fill: str = SKY):
    fill_even = PatternFill("solid", fgColor=even_fill)
    for r in range(start_row, end_row + 1):
        if r % 2 == 0:
            for c in range(start_col, end_col + 1):
                ws.cell(r, c).fill = fill_even


def center_numeric_columns(ws, start_row: int, end_row: int, cols: list[int]):
    for r in range(start_row, end_row + 1):
        for c in cols:
            ws.cell(r, c).alignment = CENTER


def find_section_row(ws, title: str) -> int | None:
    for r in range(1, ws.max_row + 1):
        if str(ws.cell(r, 1).value).strip() == title:
            return r
    return None


def find_last_data_row(ws, start_row: int, key_col: int = 1) -> int:
    r = start_row
    last = start_row - 1
    while r <= ws.max_row:
        txt = str(ws.cell(r, key_col).value).strip() if ws.cell(r, key_col).value is not None else ""
        if txt in KNOWN_SECTION_TITLES:
            break
        if txt != "":
            last = r
        r += 1
    return last


def style_card(ws, min_row: int, max_row: int, min_col: int, max_col: int, title_fill: str, body_fill: str):
    title_fill_obj = PatternFill("solid", fgColor=title_fill)
    body_fill_obj = PatternFill("solid", fgColor=body_fill)

    for c in range(min_col, max_col + 1):
        ws.cell(min_row, c).fill = title_fill_obj
        ws.cell(min_row, c).font = HEADER_FONT
        ws.cell(min_row, c).alignment = CENTER_WRAP
        ws.cell(min_row, c).border = BOX_BORDER

    for r in range(min_row + 1, max_row + 1):
        for c in range(min_col, max_col + 1):
            cell = ws.cell(r, c)
            cell.fill = body_fill_obj
            cell.font = BODY_FONT
            cell.alignment = CENTER_WRAP if c == max_col else LEFT_WRAP
            cell.border = BOX_BORDER


def style_kpi_box(ws, cell_range: str, title: str, formula: str, fill_color: str):
    from openpyxl.utils.cell import range_boundaries
    min_col, min_row, max_col, max_row = range_boundaries(cell_range)
    for r in range(min_row, max_row + 1):
        for c in range(min_col, max_col + 1):
            cell = ws.cell(r, c)
            cell.fill = PatternFill("solid", fgColor=fill_color)
            cell.border = BOX_BORDER
            cell.alignment = CENTER_WRAP
    ws.cell(min_row, min_col, title).font = KPI_TITLE_FONT
    ws.cell(min_row + 1, min_col, formula).font = KPI_VALUE_FONT


def apply_conditional_formatting(ws):
    ws.conditional_formatting.add(
        "B1",
        FormulaRule(
            formula=['ISNUMBER(SEARCH("Aktif",B1))'],
            fill=PatternFill("solid", fgColor=RED_LIGHT),
            font=Font(bold=True, color=RED),
            border=BOX_BORDER,
        ),
    )
    ws.conditional_formatting.add(
        "B1",
        FormulaRule(
            formula=['ISNUMBER(SEARCH("Kapalı",B1))'],
            fill=PatternFill("solid", fgColor=GREEN_LIGHT),
            font=Font(bold=True, color=GREEN),
            border=BOX_BORDER,
        ),
    )
    ws.conditional_formatting.add(
        "E3",
        FormulaRule(
            formula=["E3>0"],
            fill=PatternFill("solid", fgColor=GOLD_LIGHT),
            font=Font(bold=True, color=NAVY, size=14),
            border=BOX_BORDER,
        ),
    )


def build_dashboard_area(ws):
    extra_widths = {
        "I": 16, "J": 16, "K": 16, "L": 16, "M": 16, "N": 16,
        "O": 16, "P": 16, "Q": 16, "R": 16, "S": 16, "T": 16,
    }
    for col, width in extra_widths.items():
        ws.column_dimensions[col].width = width

    for c in range(9, 21):
        ws.cell(1, c).fill = PatternFill("solid", fgColor=NAVY)
        ws.cell(1, c).border = BOX_BORDER
    ws["I1"] = "Özet Dashboard"
    ws["I1"].font = Font(name="Calibri", size=14, bold=True, color=WHITE)
    ws["I1"].alignment = LEFT_WRAP

    style_kpi_box(ws, "I2:J3", "Görünen Satır", "=B2", BLUE)
    style_kpi_box(ws, "K2:L3", "Toplam Satır", "=B3", LIGHT_YELLOW)
    style_kpi_box(ws, "M2:N3", "En Aktif Temsilci", "=E2", LAVENDER)
    style_kpi_box(ws, "O2:P3", "Görev Sayısı", "=E3", GOLD_LIGHT)
    style_kpi_box(ws, "Q2:R3", "Temsilci Sayısı", '=COUNTIF($A$7:$A$9999,"<>")', TEAL_LIGHT)
    style_kpi_box(ws, "S2:T3", "Ort. Görev", '=IFERROR(B2/COUNTIF($A$7:$A$9999,"<>"),0)', LIGHT_ORANGE)

    for c in range(9, 21):
        ws.cell(5, c).fill = PatternFill("solid", fgColor="DCE6F1")
        ws.cell(5, c).border = BOX_BORDER
    ws["I5"] = "Grafikler filtreye duyarlıdır. Excel dosyasını açınca formüller yeniden hesaplanır."
    ws["I5"].font = BODY_BOLD
    ws["I5"].alignment = LEFT_WRAP


def style_existing_tables(ws):
    ws.sheet_view.showGridLines = False
    ws.freeze_panes = "A6"
    ws.row_dimensions[1].height = 24
    ws.row_dimensions[5].height = 24
    ws.row_dimensions[6].height = 22

    widths = {
        "A": 28, "B": 18, "C": 18, "D": 16,
        "E": 28, "F": 18, "G": 18, "H": 4,
    }
    for col, width in widths.items():
        ws.column_dimensions[col].width = width

    style_card(ws, 1, 3, 1, 2, NAVY, BLUE)
    style_card(ws, 1, 3, 4, 5, NAVY, GOLD_LIGHT)

    for cell_ref in ["B1", "B2", "B3", "E2", "E3"]:
        ws[cell_ref].alignment = CENTER_WRAP
        ws[cell_ref].font = BODY_BOLD

    ws["B1"].font = Font(name="Calibri", size=11, bold=True)
    ws["E2"].font = BIG_VALUE_FONT
    ws["E3"].font = BIG_VALUE_FONT
    ws["A1"].font = HEADER_FONT
    ws["D1"].font = HEADER_FONT
    ws["A2"].font = BODY_BOLD
    ws["A3"].font = BODY_BOLD
    ws["D2"].font = BODY_BOLD
    ws["D3"].font = BODY_BOLD

    fill_row(ws, 5, 1, 4, PatternFill("solid", fgColor="DCE6F1"))
    for c in range(1, 5):
        ws.cell(5, c).font = TITLE_FONT
        ws.cell(5, c).alignment = LEFT_WRAP if c == 1 else CENTER_WRAP
        ws.cell(5, c).border = BOTTOM_BORDER
        ws.cell(6, c).fill = PatternFill("solid", fgColor=NAVY)
        ws.cell(6, c).font = HEADER_FONT
        ws.cell(6, c).alignment = CENTER_WRAP
        ws.cell(6, c).border = ALL_BORDER

    fill_row(ws, 5, 5, 7, PatternFill("solid", fgColor=LAVENDER))
    for c in range(5, 8):
        ws.cell(5, c).font = Font(name="Calibri", size=12, bold=True, color=PURPLE)
        ws.cell(5, c).alignment = LEFT_WRAP if c == 5 else CENTER_WRAP
        ws.cell(5, c).border = BOTTOM_BORDER
        ws.cell(6, c).fill = PatternFill("solid", fgColor=PURPLE)
        ws.cell(6, c).font = HEADER_FONT
        ws.cell(6, c).alignment = CENTER_WRAP
        ws.cell(6, c).border = ALL_BORDER

    rep_data_start = 7
    lig_row = find_section_row(ws, "Lig / Sezon Özeti (Filtreye Duyarlı)")
    rep_data_end = (lig_row - 3) if lig_row else 16
    if rep_data_end >= rep_data_start:
        zebra_rows(ws, rep_data_start, rep_data_end, 1, 4, SKY)
        style_range_border(ws, rep_data_start, rep_data_end, 1, 4)
        center_numeric_columns(ws, rep_data_start, rep_data_end, [3, 4])
        for r in range(rep_data_start, rep_data_end + 1):
            ws.cell(r, 1).font = BODY_BOLD
            ws.cell(r, 1).alignment = LEFT
            ws.cell(r, 2).alignment = CENTER
            ws.cell(r, 3).font = BODY_BOLD
            ws.cell(r, 4).font = BODY_FONT

    top10_start = 7
    top10_end = 16
    zebra_rows(ws, top10_start, top10_end, 5, 7, TOP10_FILL)
    style_range_border(ws, top10_start, top10_end, 5, 7)
    center_numeric_columns(ws, top10_start, top10_end, [7])
    for r in range(top10_start, top10_end + 1):
        ws.cell(r, 5).font = BODY_BOLD
        ws.cell(r, 5).alignment = LEFT
        ws.cell(r, 6).alignment = CENTER
        ws.cell(r, 7).font = BODY_BOLD

    for r in range(1, ws.max_row + 1):
        val = ws.cell(r, 1).value
        txt = str(val).strip() if val is not None else ""
        if txt in {
            "Lig / Sezon Özeti (Filtreye Duyarlı)",
            "Ay Bazlı Analiz (Filtreye Duyarlı)",
            "Hafta (ISO) Bazlı Analiz (Filtreye Duyarlı)",
        }:
            for c in range(1, 4):
                ws.cell(r, c).fill = PatternFill("solid", fgColor="DCE6F1")
                ws.cell(r, c).font = TITLE_FONT
                ws.cell(r, c).alignment = LEFT_WRAP if c == 1 else CENTER_WRAP
                ws.cell(r, c).border = BOTTOM_BORDER

            header_r = r + 1
            for c in range(1, 4):
                ws.cell(header_r, c).fill = PatternFill("solid", fgColor=NAVY)
                ws.cell(header_r, c).font = HEADER_FONT
                ws.cell(header_r, c).alignment = CENTER_WRAP
                ws.cell(header_r, c).border = ALL_BORDER

            data_r1 = r + 2
            data_r2 = find_last_data_row(ws, data_r1, 1)
            if data_r2 >= data_r1:
                zebra_rows(ws, data_r1, data_r2, 1, 3, GRAY_LIGHT)
                style_range_border(ws, data_r1, data_r2, 1, 3)
                center_numeric_columns(ws, data_r1, data_r2, [3])
                for rr in range(data_r1, data_r2 + 1):
                    ws.cell(rr, 1).alignment = LEFT
                    ws.cell(rr, 2).alignment = CENTER
                    ws.cell(rr, 3).font = BODY_BOLD
                    ws.cell(rr, 3).alignment = CENTER

    ws.page_setup.fitToWidth = 1
    ws.page_margins.left = 0.25
    ws.page_margins.right = 0.25
    ws.page_margins.top = 0.5
    ws.page_margins.bottom = 0.5
    ws.print_title_rows = "$1:$6"

    apply_conditional_formatting(ws)


def add_chart_common(chart, title: str, height: float, width: float):
    chart.title = title
    chart.height = height
    chart.width = width
    chart.style = 10
    chart.legend = None
    chart.dLbls = DataLabelList()
    chart.dLbls.showVal = True
    return chart


def add_dashboard_charts(ws):
    try:
        ws._charts = []
    except Exception:
        pass

    top10_chart = BarChart()
    top10_chart.type = "bar"
    top10_chart.y_axis.title = "Temsilci"
    top10_chart.x_axis.title = "Görev Sayısı"
    vals = Reference(ws, min_col=7, min_row=6, max_row=16)
    cats = Reference(ws, min_col=5, min_row=7, max_row=16)
    top10_chart.add_data(vals, titles_from_data=True)
    top10_chart.set_categories(cats)
    add_chart_common(top10_chart, "Top 10 Temsilci", 8.5, 14)
    ws.add_chart(top10_chart, "I7")

    lig_title = find_section_row(ws, "Lig / Sezon Özeti (Filtreye Duyarlı)")
    if lig_title:
        data_start = lig_title + 2
        data_end = find_last_data_row(ws, data_start, 1)
        if data_end >= data_start:
            lig_chart = BarChart()
            lig_chart.type = "col"
            lig_chart.y_axis.title = "Görev"
            lig_chart.x_axis.title = "Lig/Organizasyon"
            vals = Reference(ws, min_col=3, min_row=lig_title + 1, max_row=min(data_end, data_start + 9))
            cats = Reference(ws, min_col=1, min_row=data_start, max_row=min(data_end, data_start + 9))
            lig_chart.add_data(vals, titles_from_data=True)
            lig_chart.set_categories(cats)
            add_chart_common(lig_chart, "Lig Bazlı Görev Dağılımı", 8.5, 14)
            ws.add_chart(lig_chart, "I24")

    ay_title = find_section_row(ws, "Ay Bazlı Analiz (Filtreye Duyarlı)")
    if ay_title:
        data_start = ay_title + 2
        data_end = find_last_data_row(ws, data_start, 1)
        if data_end >= data_start:
            month_chart = LineChart()
            month_chart.y_axis.title = "Görev"
            month_chart.x_axis.title = "Ay"
            vals = Reference(ws, min_col=2, min_row=ay_title + 1, max_row=data_end)
            cats = Reference(ws, min_col=1, min_row=data_start, max_row=data_end)
            month_chart.add_data(vals, titles_from_data=True)
            month_chart.set_categories(cats)
            add_chart_common(month_chart, "Ay Bazlı Trend", 8.5, 14)
            ws.add_chart(month_chart, "I41")

    hafta_title = find_section_row(ws, "Hafta (ISO) Bazlı Analiz (Filtreye Duyarlı)")
    if hafta_title:
        data_start = hafta_title + 2
        data_end = find_last_data_row(ws, data_start, 1)
        if data_end >= data_start:
            week_chart = BarChart()
            week_chart.type = "col"
            week_chart.y_axis.title = "Görev"
            week_chart.x_axis.title = "ISO Hafta"
            vals = Reference(ws, min_col=2, min_row=hafta_title + 1, max_row=min(data_end, data_start + 11))
            cats = Reference(ws, min_col=1, min_row=data_start, max_row=min(data_end, data_start + 11))
            week_chart.add_data(vals, titles_from_data=True)
            week_chart.set_categories(cats)
            add_chart_common(week_chart, "Haftalık Dağılım", 8.5, 14)
            ws.add_chart(week_chart, "I58")


def beautify_ozet(ws):
    style_existing_tables(ws)
    build_dashboard_area(ws)
    add_dashboard_charts(ws)


def apply_dashboard_to_excel(path_str: str, log_callback: Optional[Callable[[str], None]] = None,
                             save_as_new_file: bool = False) -> str:
    log = make_logger(log_callback)

    src = Path(path_str).expanduser().resolve()
    if not src.exists():
        raise FileNotFoundError(f"Dosya bulunamadı: {src}")
    if src.suffix.lower() != ".xlsx":
        raise ValueError("Bu işlem yalnızca .xlsx dosyaları için tasarlanmıştır.")

    log("Dashboard uygulanıyor...")
    wb = load_workbook(src)
    if "Ozet" not in wb.sheetnames:
        raise KeyError("Excel dosyasında 'Ozet' isimli bir sayfa bulunamadı.")

    ws = wb["Ozet"]
    beautify_ozet(ws)

    out = safe_output_name(src) if save_as_new_file else src
    wb.save(out)

    log(f"Dashboard tamamlandı: {out}")
    return str(out)


# =========================================================
# PDF
# =========================================================
def draw_pdf(output_pdf: str, counts_df: pd.DataFrame, top10_df: pd.DataFrame,
             lig_sezon_df: pd.DataFrame, month_df: pd.DataFrame, week_df: pd.DataFrame,
             total_links: int, total_rows: int) -> str:
    font_name = register_turkish_font()

    try:
        c = canvas.Canvas(output_pdf, pagesize=A4)
        w, h = A4

        def line(y: float):
            c.line(2 * cm, y, w - 2 * cm, y)

        def draw_two_col(df: pd.DataFrame, y: float, title: str, max_rows: int = 12) -> float:
            c.setFont(font_name, 11)
            c.drawString(2 * cm, y, title)
            y -= 0.5 * cm

            c.setFont(font_name, 9)
            if df.empty:
                c.drawString(2 * cm, y, "Veri yok.")
                return y - 0.6 * cm

            show = df.head(max_rows)
            c.drawString(2 * cm, y, str(show.columns[0]))
            c.drawRightString(w - 2 * cm, y, str(show.columns[1]))
            y -= 0.4 * cm

            for _, r in show.iterrows():
                c.drawString(2 * cm, y, str(r.iloc[0])[:45])
                c.drawRightString(w - 2 * cm, y, str(r.iloc[1]))
                y -= 0.4 * cm
                if y < 2.5 * cm:
                    c.showPage()
                    y = h - 2 * cm
            return y - 0.3 * cm

        y = h - 2 * cm
        c.setFont(font_name, 14)
        c.drawString(2 * cm, y, "Temsilci Görev Raporu")
        y -= 0.7 * cm
        c.setFont(font_name, 10)
        c.drawString(2 * cm, y, f"Rapor Tarihi: {datetime.now().strftime('%d.%m.%Y %H:%M:%S')}")
        y -= 0.5 * cm
        c.drawString(2 * cm, y, f"Toplam link: {total_links} | Detay satırı: {total_rows}")
        y -= 0.5 * cm
        line(y)
        y -= 0.7 * cm

        if not counts_df.empty:
            top_name = str(counts_df.iloc[0]["Temsilci"])
            top_cnt = int(counts_df.iloc[0]["Görev Sayısı"])
            c.setFont(font_name, 11)
            c.drawString(2 * cm, y, f"En çok görev alan: {top_name} ({top_cnt})")
            y -= 0.7 * cm

        y = draw_two_col(top10_df[["Temsilci", "Görev Sayısı"]], y, "Top 10 Temsilci", 10)

        if not lig_sezon_df.empty:
            temp = lig_sezon_df.copy()
            temp["Lig-Sezon"] = temp["Lig/Organizasyon"].astype(str) + " | " + temp["Sezon"].astype(str)
            temp2 = temp[["Lig-Sezon", "Toplam Görev"]]
        else:
            temp2 = pd.DataFrame(columns=["Lig-Sezon", "Toplam Görev"])

        y = draw_two_col(temp2, y, "Lig/Sezon Özeti (ilk 12)", 12)
        y = draw_two_col(month_df[["Ay", "Toplam Görev"]], y, "Ay Bazlı Analiz (ilk 12)", 12)
        y = draw_two_col(week_df[["ISO Hafta", "Toplam Görev"]], y, "Hafta Bazlı Analiz (ilk 12)", 12)

        c.save()
        return output_pdf
    except PermissionError:
        alt = safe_filename("temsilci_rapor", ".pdf", os.path.dirname(output_pdf))
        return draw_pdf(alt, counts_df, top10_df, lig_sezon_df, month_df, week_df, total_links, total_rows)


# =========================================================
# ANA MODLAR
# =========================================================
def run_full_report(
    input_xlsx: str,
    klasman_map_file: Optional[str] = None,
    output_dir: Optional[str] = None,
    input_sheet_name=DEFAULT_INPUT_SHEET_NAME,
    klasman_sheet_name=DEFAULT_KLASMAN_SHEET_NAME,
    log_callback: Optional[Callable[[str], None]] = None,
    apply_dashboard: bool = True,
    force_refresh: bool = False,
) -> dict:
    log = make_logger(log_callback)
    log("=== FULL RAPOR BAŞLADI ===")

    if not input_xlsx or not os.path.exists(input_xlsx):
        raise FileNotFoundError(f"Girdi dosyası bulunamadı: {input_xlsx}")

    if output_dir is None or not str(output_dir).strip():
        output_dir = str(USER_OUTPUT_DIR)

    os.makedirs(output_dir, exist_ok=True)

    log(f"Girdi dosyası: {input_xlsx}")
    log(f"Çıktı klasörü: {output_dir}")

    urls = read_urls_from_excel(input_xlsx, input_sheet_name=input_sheet_name)
    if not urls:
        raise ValueError("Excel'de URL bulunamadı. İlk sütunda http ile başlayan linkler olmalı.")

    log(f"URL sayısı: {len(urls)}")

    session = create_session()
    url_items = expand_input_urls(urls, session, force_refresh=force_refresh)
    log(f"İşlenecek maç URL sayısı (genişletilmiş): {len(url_items)}")

    klasman_map = {}
    km_file = (klasman_map_file or "").strip()

    if not km_file:
        candidate = os.path.join(os.path.dirname(os.path.abspath(input_xlsx)), "klasman_eslestirme.xlsx")
        if os.path.exists(candidate):
            km_file = candidate
            log(f"[Bilgi] Otomatik klasman dosyası bulundu: {km_file}")

    if km_file:
        klasman_map = load_klasman_map(km_file, sheet=klasman_sheet_name, log_func=log)
        log(f"[Bilgi] Klasman eşleştirme kaydı: {len(klasman_map)}")

    def progress(done: int, total: int, url: str, tur: str):
        log(f"[{done}/{total}] İşlendi: {url} (Tur={tur or '-'}")

    if PARALLEL_SCRAPING:
        log(f"[Bilgi] Paralel scraping aktif. Worker sayısı: {min(MAX_WORKERS, max(1, len(url_items)))}")
        matches = process_url_items_parallel(
            url_items,
            log_callback=log,
            progress_callback=progress,
            max_workers=MAX_WORKERS,
            use_cache=True,
            force_refresh=force_refresh,
        )
    else:
        matches: List[MatchData] = []

        for i, (url, tur) in enumerate(url_items, start=1):
            log(f"[{i}/{len(url_items)}] İşleniyor: {url} (Tur={tur or '-'}")
            html, err = fetch_page(
                url,
                session,
                log_callback=log,
                use_cache=True,
                force_refresh=force_refresh,
            )

            if err or not html:
                md = MatchData(url=url, tur=tur, hata=f"Sayfadan bilgi alınamadı: {err or 'Bilinmeyen hata'}")
                matches.append(md)
                continue

            try:
                md = parse_match(html, url, tur=tur)
                matches.append(md)
            except Exception as e:
                matches.append(MatchData(url=url, tur=tur, hata=f"Parse hatası: {type(e).__name__}: {e}"))

            if POLITE_MODE:
                time.sleep(SLEEP_BETWEEN_REQUESTS)

    detail_df, counts_df, top10_df, lig_sezon_df, month_df, week_df, rep_week_matrix_df = build_outputs(matches, klasman_map)

    out_xlsx = safe_filename("temsilci_rapor", ".xlsx", output_dir)
    out_pdf = safe_filename("temsilci_rapor", ".pdf", output_dir)

    log("Excel yazılıyor...")
    saved_xlsx = write_excel(
        detail_df, counts_df, top10_df, lig_sezon_df, month_df, week_df,
        rep_week_matrix_df, out_xlsx, klasman_map=klasman_map
    )

    if apply_dashboard:
        log("Dashboard uygulanıyor...")
        saved_xlsx = apply_dashboard_to_excel(saved_xlsx, log_callback=log_callback, save_as_new_file=True)

    log("PDF yazılıyor...")
    saved_pdf = draw_pdf(
        out_pdf, counts_df, top10_df, lig_sezon_df, month_df, week_df,
        total_links=len(url_items), total_rows=len(detail_df)
    )

    result = {
        "success": True,
        "excel": os.path.abspath(saved_xlsx),
        "pdf": os.path.abspath(saved_pdf),
        "total_input_urls": len(urls),
        "total_expanded_urls": len(url_items),
        "total_rows": len(detail_df),
        "mode": "full"
    }

    log("TAMAMLANDI.")
    log(f"Excel: {result['excel']}")
    log(f"PDF  : {result['pdf']}")
    return result


def run_dashboard_only(
    input_excel: str,
    log_callback: Optional[Callable[[str], None]] = None,
    save_as_new_file: bool = False
) -> dict:
    log = make_logger(log_callback)
    log("=== SADECE DASHBOARD MODU BAŞLADI ===")

    out = apply_dashboard_to_excel(input_excel, log_callback=log_callback, save_as_new_file=save_as_new_file)

    result = {
        "success": True,
        "excel": os.path.abspath(out),
        "pdf": "",
        "mode": "dashboard_only"
    }

    log("TAMAMLANDI.")
    log(f"Excel: {result['excel']}")
    return result