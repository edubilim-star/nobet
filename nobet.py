import io
import random
import datetime
import re
import os
import html
import tempfile
import json
import base64
import urllib.error
import urllib.parse
import urllib.request
import hashlib
import unicodedata
import pandas as pd
import streamlit as st
from PIL import Image, ImageDraw, ImageFont
from docx import Document
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from reportlab.lib.pagesizes import letter, landscape
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib import colors
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont

st.set_page_config(
    page_title="Okul Nöbet Otomasyon Sistemi",
    layout="wide",
    menu_items={}
)
st.set_option("client.toolbarMode", "auto")

# --- VERİTABANI / SESSION STATE BAŞLANGICI ---
if "school_info" not in st.session_state:
    st.session_state.school_info = {
        "okul_adi": "MEHMET AKİF ERSOY İLKOKULU",
        "mudur_adi": "HAMDİ ALTINTAŞ",
        "not_metni": (
            "Nöbetçi öğretmenler dersler başlamadan 15 dakika önce nöbet defterini imzalayıp görev yerlerinde olacaklar, "
            "en son dersten 15 dakika sonra (öğrencilerin okuldan güvenli şekilde ayrılmaları için gerekli tedbirleri alarak "
            "öğrencileri evlerine gönderdikten sonra) nöbet defterini imzalayacaklardır."
        )
    }

if "locations" not in st.session_state:
    st.session_state.locations = pd.DataFrame({
        "Nöbet Yeri / Bölüm": [
            "BAHÇE", "GİRİŞ", "1.KAT", "2.KAT", "3.KAT", 
            "ANASINIFI KAPI", "EK BİNA 1.KAT", "EK BİNA 2.KAT"
        ],
        "Gerekli Öğretmen Sayısı": [2, 1, 1, 1, 1, 2, 1, 1]
    })

WEEKDAYS = ["PAZARTESİ", "SALI", "ÇARŞAMBA", "PERŞEMBE", "CUMA"]
def current_week_monday():
    """Programın açıldığı günün ait olduğu haftanın Pazartesi tarihi (Türkiye saatiyle)."""
    try:
        from zoneinfo import ZoneInfo
        today = datetime.datetime.now(ZoneInfo("Europe/Istanbul")).date()
    except Exception:
        today = datetime.date.today()
    return today - datetime.timedelta(days=today.weekday())


TURKISH_MONTHS = {
    "OCAK": 1, "ŞUBAT": 2, "MART": 3, "NİSAN": 4, "MAYIS": 5, "HAZİRAN": 6,
    "TEMMUZ": 7, "AĞUSTOS": 8, "EYLÜL": 9, "EKİM": 10, "KASIM": 11, "ARALIK": 12,
}


def infer_week_start_from_name(week_name, reference_dates=None):
    """'12-16 EKİM NÖBET', '30-4 ARALIK', '28 EYLÜL-2 EKİM' gibi hafta adından Pazartesi tarihini çıkarır.
    Yıl, adında olmadığı için kayıtlı diğer tarihlere en yakın olan (ve Pazartesi'ye denk gelen) yıl seçilir."""
    import unicodedata
    text = unicodedata.normalize("NFC", str(week_name)).replace("i", "İ").replace("ı", "I").upper()
    match = re.search(r"(\d{1,2})\s*([A-ZÇĞİÖŞÜ]+)?\s*-\s*(\d{1,2})\s*([A-ZÇĞİÖŞÜ]+)", text)
    if not match:
        return None
    day1, month1_name, day2, month2_name = match.groups()
    month2 = TURKISH_MONTHS.get(month2_name)
    if month2 is None:
        return None
    day1, day2 = int(day1), int(day2)
    if month1_name:
        month1 = TURKISH_MONTHS.get(month1_name)
        if month1 is None:
            return None
    else:
        month1 = month2 if day1 <= day2 else (month2 - 1 or 12)  # '30-4 ARALIK' -> 30 Kasım
    refs = [d for d in (reference_dates or []) if d is not None]
    if refs:
        refs = sorted(refs)
        reference = refs[len(refs) // 2]
    else:
        reference = current_week_monday()
    best = None
    for year in (reference.year - 1, reference.year, reference.year + 1):
        try:
            candidate = datetime.date(year, month1, day1)
        except ValueError:
            continue
        distance = abs((candidate - reference).days)
        score = (distance > 183, candidate.weekday() != 0, distance)  # önce kayıtlara yakın yıl, sonra Pazartesi
        if best is None or score < best[0]:
            best = (score, candidate)
    if best is None:
        return None
    start = best[1]
    if start.weekday() >= 5:  # hafta sonuna denk gelen başlangıç -> izleyen Pazartesi
        return start + datetime.timedelta(days=7 - start.weekday())
    return start - datetime.timedelta(days=start.weekday())


def search_normalize(value):
    text = str(value).casefold().replace("ı", "i")
    text = unicodedata.normalize("NFKD", text)
    text = "".join(char for char in text if not unicodedata.combining(char))
    return re.sub(r"[^a-z0-9]+", " ", text).strip()

DEFAULT_EXCEL_SECTIONS = [
    {"Excel Başlığı": "BAHÇE"},
    {"Excel Başlığı": "SINIF VE KORİDORLAR"},
    {"Excel Başlığı": "ANASINIFI KAPI"},
    {"Excel Başlığı": "EK BİNA"},
]

if "teachers_dict_list" not in st.session_state:
    default_teachers = [
        "KÜBRA BIYIKOĞLU", "MELİSA GÜVENÇ", "MERVE GÜLER", "MELİKE ÖDEN",
        "EMEL KAYABAŞI", "AYSEL GÜL", "RABİA ŞAHİN BAKRAKTAR", "EBRU BAĞCI",
        "İBRAHİM KILIÇ", "YUNUS KARACA", "SEHER TAŞ", "ALEV AYÇA AÇIKEL",
        "ŞULE YÜKSELAY", "MERVE AYDEMİR KESİKBAŞ", "MERVE ÜLKER KÖKEN",
        "AYŞEGÜL SEVİM BOZĞOLU", "ESMANUR SEZER", "ÖZGÜR ESER", "DİLARA SAVAŞKAN",
        "MÜNEVER ALICI", "HATİCE BİRER OKAY", "FATMA ÖZMEN", "AYŞE ZORKOL",
        "ÖZGE KEPENEK", "BEYZA NUR ÇAĞLAR SEZGİN", "AYŞEGÜL SÜER", "BERNA ÜLKER",
        "FERİDE ÖZDEMİR", "KÜBRA EVREN", "HATİCE BETÜL TURAN",
        "NİHAL GÖKSU"
    ]
    t_list = []
    for t in default_teachers:
        t_list.append({
            "Ad Soyad": t,
            "Sabit Yer": "Yok",
            "Hariç Tutulan Bölümler": [],
            "İzinli Günler": [],
            "Haftada 2 Nöbet İstiyor": False
        })
    st.session_state.teachers_dict_list = t_list
st.session_state.teachers_dict_list = [
    t for t in st.session_state.teachers_dict_list
    if str(t.get("Ad Soyad", "")).strip().upper() != "AYŞENUR AKBOĞA"
]

if "holidays" not in st.session_state:
    st.session_state.holidays = pd.DataFrame(columns=["Tarih", "Tatil Açıklaması"])

def normalized_holidays(frame):
    """Return holiday rows with date objects, valid descriptions, and no duplicates."""
    if frame is None or frame.empty:
        return pd.DataFrame(columns=["Tarih", "Tatil Açıklaması"])
    result = frame.reindex(columns=["Tarih", "Tatil Açıklaması"]).copy()
    result["Tarih"] = pd.to_datetime(result["Tarih"], errors="coerce").dt.date
    result["Tatil Açıklaması"] = result["Tatil Açıklaması"].fillna("").astype(str).str.strip()
    result = result.dropna(subset=["Tarih"]).drop_duplicates(subset=["Tarih"], keep="last")
    return result.reset_index(drop=True)

def is_holiday(frame, day):
    frame = normalized_holidays(frame)
    return frame[frame["Tarih"] == day]

LEAVE_COLUMNS = ["Öğretmen", "Tarih", "Tür"]

if "teacher_leaves" not in st.session_state:
    st.session_state.teacher_leaves = pd.DataFrame(columns=LEAVE_COLUMNS)

def normalized_leaves(frame):
    """Öğretmen izin/rapor kayıtlarını temizler: geçerli tarih, boş olmayan ad, tekrar yok."""
    if frame is None or frame.empty:
        return pd.DataFrame(columns=LEAVE_COLUMNS)
    result = frame.reindex(columns=LEAVE_COLUMNS).copy()
    result["Tarih"] = pd.to_datetime(result["Tarih"], errors="coerce").dt.date
    result["Öğretmen"] = result["Öğretmen"].fillna("").astype(str).str.strip()
    result["Tür"] = result["Tür"].fillna("İzinli").astype(str).str.strip()
    result = result[(result["Öğretmen"] != "") & result["Tarih"].notna()]
    result = result.drop_duplicates(subset=["Öğretmen", "Tarih"], keep="last")
    return result.sort_values(["Tarih", "Öğretmen"]).reset_index(drop=True)

if "mudur_yardimcilari" not in st.session_state:
    st.session_state.mudur_yardimcilari = ["AYŞENUR AKBOĞA"]

if "history" not in st.session_state:
    st.session_state.history = pd.DataFrame(columns=["Tarih/Hafta", "Tarih", "Gün", "Bölüm/Yer", "Öğretmen", "Çift Nöbetçi mi", "Kaynak"])
else:
    if "Tarih" not in st.session_state.history.columns:
        st.session_state.history["Tarih"] = pd.NaT
    st.session_state.history = st.session_state.history.drop(
        st.session_state.history[st.session_state.history.get("Öğretmen", pd.Series(dtype=str)).astype(str).str.strip().str.upper() == "AYŞENUR AKBOĞA"].index,
        errors="ignore"
    )

if "current_schedule" not in st.session_state:
    st.session_state.current_schedule = None
if "saved_schedules" not in st.session_state:
    st.session_state.saved_schedules = {}
if "mudur_yardimcisi_sayilari" not in st.session_state:
    st.session_state.mudur_yardimcisi_sayilari = {day: 1 for day in WEEKDAYS}
if "mudur_yardimcisi_gecmisi" not in st.session_state:
    st.session_state.mudur_yardimcisi_gecmisi = {}
if "excel_headings" not in st.session_state:
    st.session_state.excel_headings = {"Gün Başlığı": "NÖBET GÜNÜ", "Müdür Yardımcısı Başlığı": "MÜDÜR YRD"}
if "processed_uploads" not in st.session_state:
    st.session_state.processed_uploads = set()

DATA_FILE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "nobet_verileri.json")

def github_storage_settings():
    """Read optional GitHub persistence settings from Streamlit secrets."""
    try:
        secrets = st.secrets
        token = str(secrets.get("GITHUB_TOKEN", "")).strip()
        repository = str(secrets.get("GITHUB_REPOSITORY", "")).strip()
        branch = str(secrets.get("GITHUB_BRANCH", "main")).strip() or "main"
        data_path = str(secrets.get("GITHUB_DATA_PATH", "nobet_verileri.json")).strip()
    except Exception:
        return None
    if not token and not repository:
        return None
    if not token or not repository or "/" not in repository:
        raise ValueError("GitHub Secrets içinde GITHUB_TOKEN ve sahip/depo biçiminde GITHUB_REPOSITORY birlikte tanımlanmalı.")
    return {"token": token, "repository": repository, "branch": branch, "path": data_path}

def github_contents_request(settings, method="GET", payload=None):
    """Call GitHub's Contents API for the persistent JSON file."""
    encoded_path = urllib.parse.quote(settings["path"].strip("/"), safe="/")
    url = f"https://api.github.com/repos/{settings['repository']}/contents/{encoded_path}"
    if method == "GET":
        url += "?ref=" + urllib.parse.quote(settings["branch"], safe="")
    body = json.dumps(payload, ensure_ascii=False).encode("utf-8") if payload is not None else None
    request = urllib.request.Request(
        url,
        data=body,
        method=method,
        headers={
            "Accept": "application/vnd.github+json",
            "Authorization": f"Bearer {settings['token']}",
            "X-GitHub-Api-Version": "2022-11-28",
            "User-Agent": "okul-nobet-streamlit",
            **({"Content-Type": "application/json"} if body is not None else {}),
        },
    )
    try:
        with urllib.request.urlopen(request, timeout=20) as response:
            response_body = response.read()
            return json.loads(response_body.decode("utf-8")) if response_body else {}
    except urllib.error.HTTPError as exc:
        detail = exc.read().decode("utf-8", errors="replace")
        raise RuntimeError(f"GitHub API isteği başarısız (HTTP {exc.code}): {detail[:300]}") from None
    except (urllib.error.URLError, TimeoutError) as exc:
        raise RuntimeError(f"GitHub'a bağlanılamadı: {getattr(exc, 'reason', exc)}") from None

def read_github_app_data(settings):
    try:
        result = github_contents_request(settings)
    except RuntimeError as exc:
        if "HTTP 404" in str(exc):
            return {}
        raise
    content = result.get("content", "")
    if result.get("encoding") != "base64" or not content:
        return {}
    return json.loads(base64.b64decode(content).decode("utf-8"))

def write_github_app_data(settings, data):
    content = json.dumps(data, ensure_ascii=False, indent=2)
    encoded_content = base64.b64encode(content.encode("utf-8")).decode("ascii")
    for attempt in range(3):
        try:
            current = github_contents_request(settings)
        except RuntimeError as exc:
            if "HTTP 404" not in str(exc):
                raise
            current = {}

        current_content = current.get("content", "")
        if current_content and current.get("encoding") == "base64":
            try:
                existing = base64.b64decode(current_content).decode("utf-8")
                if json.loads(existing) == data:
                    return False
            except (ValueError, json.JSONDecodeError, UnicodeDecodeError):
                pass

        payload = {
            "message": "Nöbet uygulaması verilerini güncelle",
            "content": encoded_content,
            "branch": settings["branch"],
        }
        if current.get("sha"):
            payload["sha"] = current["sha"]
        try:
            github_contents_request(settings, method="PUT", payload=payload)
            return True
        except RuntimeError as exc:
            if "HTTP 409" not in str(exc) or attempt == 2:
                raise
    return False

def _records_for_json(frame):
    if frame is None or frame.empty:
        return []
    return json.loads(frame.to_json(orient="records", date_format="iso"))

def save_app_data():
    data = {
        "school_info": st.session_state.school_info,
        "locations": _records_for_json(st.session_state.locations),
        "excel_sections": _records_for_json(st.session_state.excel_sections),
        "excel_headings": st.session_state.excel_headings,
        "teachers_dict_list": st.session_state.teachers_dict_list,
        "holidays": _records_for_json(st.session_state.holidays),
        "teacher_leaves": _records_for_json(st.session_state.teacher_leaves),
        "mudur_yardimcilari": st.session_state.mudur_yardimcilari,
        "mudur_yardimcisi_sayilari": st.session_state.mudur_yardimcisi_sayilari,
        "mudur_yardimcisi_gecmisi": st.session_state.mudur_yardimcisi_gecmisi,
        "history": _records_for_json(st.session_state.history),
        "current_schedule": _records_for_json(st.session_state.current_schedule),
        "saved_schedules": {
            name: _records_for_json(schedule if isinstance(schedule, pd.DataFrame) else pd.DataFrame(schedule))
            for name, schedule in st.session_state.saved_schedules.items()
        },
    }
    temp_path = DATA_FILE + ".tmp"
    with open(temp_path, "w", encoding="utf-8") as file:
        json.dump(data, file, ensure_ascii=False, indent=2)
    os.replace(temp_path, DATA_FILE)
    settings = st.session_state.get("_github_storage_settings")
    if settings:
        try:
            write_github_app_data(settings, data)
            st.session_state["_github_storage_error"] = None
        except Exception as exc:
            st.session_state["_github_storage_error"] = str(exc)

def commit_location_editor_changes():
    """Commit data-editor deltas before navigation or another widget can rerun the app."""
    widget_state = st.session_state.get("location_editor", {})
    if not isinstance(widget_state, dict):
        return
    locations = st.session_state.locations.copy().reset_index(drop=True)
    for raw_index, changes in widget_state.get("edited_rows", {}).items():
        try:
            row_index = int(raw_index)
        except (TypeError, ValueError):
            continue
        if 0 <= row_index < len(locations) and isinstance(changes, dict):
            for column, value in changes.items():
                if column in locations.columns:
                    if column == "Aktif Günler":
                        value = [day for day in value if day in WEEKDAYS] if isinstance(value, (list, tuple, set)) else []
                    locations.at[row_index, column] = value
    deleted = sorted(
        (int(index) for index in widget_state.get("deleted_rows", []) if str(index).isdigit()),
        reverse=True,
    )
    for row_index in deleted:
        if 0 <= row_index < len(locations):
            locations = locations.drop(index=row_index)
    for added in widget_state.get("added_rows", []):
        if isinstance(added, dict):
            new_row = {column: added.get(column) for column in locations.columns}
            if "Aktif Günler" in new_row and not isinstance(new_row["Aktif Günler"], (list, tuple, set)):
                new_row["Aktif Günler"] = []
            locations = pd.concat([locations, pd.DataFrame([new_row])], ignore_index=True)
    st.session_state.locations = locations.reset_index(drop=True)
    save_app_data()

def _frame_from_records(records, columns):
    frame = pd.DataFrame(records or [])
    if frame.empty:
        return pd.DataFrame(columns=columns)
    for column in columns:
        if column not in frame.columns:
            frame[column] = pd.NA
    if "Tarih" in frame.columns:
        frame["Tarih"] = pd.to_datetime(frame["Tarih"], errors="coerce").dt.date
    return frame.reindex(columns=columns)

if not st.session_state.get("_persistence_loaded", False):
    saved_data = {}
    try:
        settings = github_storage_settings()
        st.session_state["_github_storage_settings"] = settings
        if settings:
            saved_data = read_github_app_data(settings)
            if not saved_data:
                try:
                    with open(DATA_FILE, "r", encoding="utf-8") as file:
                        saved_data = json.load(file)
                except (OSError, json.JSONDecodeError):
                    saved_data = {}
        else:
            try:
                with open(DATA_FILE, "r", encoding="utf-8") as file:
                    saved_data = json.load(file)
            except (OSError, json.JSONDecodeError):
                saved_data = {}
    except Exception as exc:
        st.session_state["_github_storage_settings"] = None
        st.session_state["_github_storage_error"] = str(exc)
        try:
            with open(DATA_FILE, "r", encoding="utf-8") as file:
                saved_data = json.load(file)
        except (OSError, json.JSONDecodeError):
            saved_data = {}
    for key in ("school_info", "teachers_dict_list", "mudur_yardimcilari", "mudur_yardimcisi_sayilari", "mudur_yardimcisi_gecmisi"):
        if key in saved_data:
            st.session_state[key] = saved_data[key]
    if "locations" in saved_data:
        st.session_state.locations = pd.DataFrame(saved_data["locations"])
    if "excel_sections" in saved_data:
        st.session_state.excel_sections = pd.DataFrame(saved_data["excel_sections"])
    if "excel_headings" in saved_data:
        st.session_state.excel_headings = saved_data["excel_headings"]
    if "holidays" in saved_data:
        st.session_state.holidays = normalized_holidays(pd.DataFrame(saved_data["holidays"]))
    if "teacher_leaves" in saved_data:
        st.session_state.teacher_leaves = normalized_leaves(pd.DataFrame(saved_data["teacher_leaves"]))
    if "history" in saved_data:
        st.session_state.history = _frame_from_records(
            saved_data["history"], ["Tarih/Hafta", "Tarih", "Gün", "Bölüm/Yer", "Öğretmen", "Çift Nöbetçi mi", "Kaynak"]
        )
    if "current_schedule" in saved_data and saved_data["current_schedule"]:
        st.session_state.current_schedule = _frame_from_records(
            saved_data["current_schedule"], ["Tarih/Hafta", "Tarih", "Gün", "Bölüm/Yer", "Öğretmen", "Çift Nöbetçi mi", "Kaynak"]
        )
    st.session_state.saved_schedules = {
        name: pd.DataFrame(records) for name, records in saved_data.get("saved_schedules", {}).items()
    }
    if st.session_state.saved_schedules:
        dated_schedules = []
        for name, frame in st.session_state.saved_schedules.items():
            if "Tarih" in frame.columns:
                dates = pd.to_datetime(frame["Tarih"], errors="coerce").dropna()
                if not dates.empty:
                    dated_schedules.append((dates.max(), name, frame))
        if dated_schedules:
            _, latest_name, latest_frame = max(dated_schedules, key=lambda item: item[0])
            st.session_state.current_schedule = _frame_from_records(
                latest_frame.to_dict("records"),
                ["Tarih/Hafta", "Tarih", "Gün", "Bölüm/Yer", "Öğretmen", "Çift Nöbetçi mi", "Kaynak"]
            )
    st.session_state.teachers_dict_list = [
        teacher for teacher in st.session_state.teachers_dict_list
        if str(teacher.get("Ad Soyad", "")).strip().upper() != "AYŞENUR AKBOĞA"
    ]
    st.session_state["_persistence_loaded"] = True

def solve_duty_schedule(
    slots, active_day_order, teacher_names, slot_candidates, *,
    fixed_place, wants_double, previous_places, previous_double,
    place_counts, double_history, last_place_by_teacher, place_order,
    double_day_rank, repeat_allowed, time_limit=9.0, rng=None,
):
    """Haftalık nöbet çizelgesi üretir.

    Kesin kurallar (hiçbir zaman esnetilmez): izin, hariç tutma, sabit yer,
    aynı gün tek görev, ardışık günlerde görev yok.
    Esnetilebilir kurallar (yalnızca gerekirse, en az kişi için):
      1) Geçen hafta çift nöbet tutana bu hafta çift nöbet verilmemesi
      2) Geçen haftaki yerin tekrar verilmemesi
      3) Aynı hafta aynı yere ikinci kez nöbet verilmemesi (ANASINIFI hariç)
    Dönüş: dict(ok, assignments, counts, relaxed, notes, blockers)
    """
    import time as _time

    rng = rng or random.Random()
    started = _time.time()
    S = len(slots)
    nt = len(teacher_names)

    def norm(value):
        return str(value).strip().casefold()

    PEN1, PEN2 = 60, 40          # esnetilen kural cezaları (tercih sırasından büyük)
    BIG = 99

    slot_day = [active_day_order.get(gun, -1) for gun, _ in slots]
    slot_place = [norm(place) for _, place in slots]
    slot_repeat_ok = [bool(repeat_allowed(place)) for _, place in slots]
    tindex = {name: i for i, name in enumerate(teacher_names)}

    cand_sets = [set() for _ in range(nt)]
    for si, cands in enumerate(slot_candidates):
        for name in cands:
            cand_sets[tindex[name]].add(si)
    eligible_t = [t for t in range(nt) if cand_sets[t]]

    fixed_norm = [
        (norm(fixed_place.get(name)) if fixed_place.get(name) not in (None, "", "Yok") else None)
        for name in teacher_names
    ]
    prev_norm = [{norm(p) for p in previous_places.get(name, set())} for name in teacher_names]
    prevdouble = [norm(name) in previous_double for name in teacher_names]

    counts_norm = {}
    for (name, place), value in place_counts.items():
        key = (name, norm(place))
        counts_norm[key] = counts_norm.get(key, 0) + int(value)
    distinct_places = list(dict.fromkeys(slot_place))
    total_hist = [
        sum(counts_norm.get((name, p), 0) for p in distinct_places) for name in teacher_names
    ]

    # ---- Kesin engeller (esnetilemeyen kurallar tek başına imkânsızsa) ----
    def indep_days(days):
        picked, last = 0, -99
        for d in sorted(set(days)):
            if d - last > 1:
                picked += 1
                last = d
        return picked

    blockers = []
    for si, cands in enumerate(slot_candidates):
        if not cands:
            blockers.append(f"{slots[si][0]} / {slots[si][1]}: bu göreve uygun hiç öğretmen yok.")
    blockers = list(dict.fromkeys(blockers))
    day_names = list(dict.fromkeys(g for g, _ in slots))
    for gun in day_names:
        day_slots = [i for i, (g, _) in enumerate(slots) if g == gun]
        pool = {t for t in eligible_t if cand_sets[t] & set(day_slots)}
        if len(pool) < len(day_slots):
            blockers.append(
                f"{gun}: {len(day_slots)} nöbet görevi var ama o gün görev alabilecek "
                f"yalnızca {len(pool)} öğretmen var (izin/sabit yer/hariç tutma)."
            )
    place_slots = {}
    for si in range(S):
        place_slots.setdefault(slot_place[si], []).append(si)
    place_title = {slot_place[si]: slots[si][1] for si in range(S)}
    for p, sl in place_slots.items():
        for gun in dict.fromkeys(slots[si][0] for si in sl):
            day_sl = [si for si in sl if slots[si][0] == gun]
            pool_day = {t for t in eligible_t if cand_sets[t] & set(day_sl)}
            if len(pool_day) < len(day_sl):
                blockers.append(
                    f"{place_title[p]} / {gun}: {len(day_sl)} görev var ama o gün bu yere uygun "
                    f"yalnızca {len(pool_day)} öğretmen var (hariç tutma/izin/sabit yer)."
                )
    maxd_relaxed = {t: indep_days(slot_day[s] for s in cand_sets[t]) for t in eligible_t}
    place_pool = {}
    for p, sl in place_slots.items():
        place_pool[p] = [t for t in eligible_t if any(slot_place[si] == p for si in cand_sets[t] if si in set(sl))]
        cap_p = sum(indep_days(slot_day[si] for si in sl if si in cand_sets[t]) for t in place_pool[p])
        if cap_p < len(sl):
            blockers.append(
                f"{place_title[p]}: haftada {len(sl)} görev var ama bu yere uygun öğretmenler "
                f"(hariç tutma/sabit yer/izin ve ardışık gün yasağıyla) en fazla {cap_p} görev alabiliyor."
            )
    capacity = sum(maxd_relaxed.values())
    if capacity < S:
        blockers.append(
            f"Toplam kapasite yetersiz: {S} görev var; ardışık gün yasağı ve izin/sabit yer/hariç tutma "
            f"ayarlarıyla öğretmenler en fazla {capacity} görev alabiliyor."
        )
    if blockers:
        return {"ok": False, "blockers": blockers, "notes": [], "relaxed": {}}

    # ---- Her öğretmenin kişisel yer sırası: önce az tuttuğu yer, eşitlikte döngü sırası ----
    place_order_norm = [norm(p) for p in place_order]
    pidx = {p: i for i, p in enumerate(place_order_norm)}
    n_places = max(len(place_order_norm), 1)
    rank = []
    for t, name in enumerate(teacher_names):
        last = last_place_by_teacher.get(str(name).casefold())
        if last is not None and norm(last) in pidx:
            start = (pidx[norm(last)] + 1) % n_places
        else:
            start = t % n_places      # geçmişi olmayanları döngüde dağıt
        my_places = {slot_place[s] for s in cand_sets[t]}
        allowed = [p for p in my_places if not (p in prev_norm[t] and fixed_norm[t] != p)]
        allowed.sort(key=lambda p: (counts_norm.get((name, p), 0), (pidx.get(p, start) - start) % n_places))
        ranks = {p: i for i, p in enumerate(allowed)}
        for p in my_places:
            ranks.setdefault(p, len(allowed))
        rank.append(ranks)

    # ---- Aşama 1: kim kaç nöbet tutacak (istatistiğe göre azdan çoğa) ----
    def strict_max(t):
        usable = [
            s for s in cand_sets[t]
            if not (slot_place[s] in prev_norm[t] and fixed_norm[t] != slot_place[s])
        ]
        places = {slot_place[s] for s in usable}
        bound = sum(BIG if any(slot_repeat_ok[s] for s in usable if slot_place[s] == p) else 1 for p in places)
        return min(indep_days(slot_day[s] for s in usable), bound)

    maxd_strict = {t: strict_max(t) for t in eligible_t}

    def s1_only_max(t):
        # Geçen haftaki yer kuralı esnetilmiş, aynı hafta yer kuralı duruyor.
        places = {slot_place[s] for s in cand_sets[t]}
        bound = sum(
            BIG if any(slot_repeat_ok[s] for s in cand_sets[t] if slot_place[s] == p) else 1
            for p in places
        )
        return min(indep_days(slot_day[s] for s in cand_sets[t]), bound)

    maxd_s1 = {t: s1_only_max(t) for t in eligible_t}

    def s2_only_max(t):
        # Aynı hafta yer kuralı esnetilmiş, geçen haftaki yer kuralı duruyor.
        usable = [
            s for s in cand_sets[t]
            if not (slot_place[s] in prev_norm[t] and fixed_norm[t] != slot_place[s])
        ]
        return indep_days(slot_day[s] for s in usable)

    maxd_s2 = {t: s2_only_max(t) for t in eligible_t}
    quota = [0] * nt
    forced = {}
    active_t = []

    def make_plan(noise):
        """Kim kaç nöbet tutacak. noise>0 ise çift nöbet sırası biraz karıştırılır (takılırsa yeniden planlamak için)."""
        for t in range(nt):
            quota[t] = 0
        forced.clear()
        first_order = sorted(eligible_t, key=lambda t: (total_hist[t], rng.random()))
        for t in first_order[:S]:
            quota[t] = 1
        # Bir yeri yalnızca belirli öğretmenler alabiliyorsa (sabit yer / hariç tutma),
        # o yerin görev sayısı için gereken fazla nöbetleri önce onlara dağıt (en az nöbetli önce).
        for _ in range(S * 3):
            progressed = False
            for p, sl in place_slots.items():
                pool = place_pool[p]
                repeat_ok = any(slot_repeat_ok[si] for si in sl)
                have = sum(min(quota[t], BIG if repeat_ok else 1) for t in pool)
                if have >= len(sl):
                    continue
                room = [t for t in pool if quota[t] < maxd_relaxed[t] and (repeat_ok or quota[t] == 0)]
                if not room:
                    continue
                room.sort(key=lambda t: (quota[t], total_hist[t], rng.random()))
                t = room[0]
                quota[t] += 1
                if quota[t] >= 2:
                    forced[t] = p
                progressed = True
                break
            if not progressed:
                break
        remaining = S - sum(quota)
        if remaining < 0:
            return False
        level = 2
        while remaining > 0:
            pool = [t for t in eligible_t if quota[t] == level - 1 and maxd_relaxed[t] >= level]
            if not pool:
                return False
            pool.sort(key=lambda t: (
                1 if (level == 2 and prevdouble[t]) else 0,
                0 if maxd_strict[t] >= level else 1,
                double_history.get(teacher_names[t], 0) + (rng.random() * noise if noise else 0),
                0 if wants_double.get(teacher_names[t]) else 1,
                total_hist[t],
                rng.random(),
            ))
            for t in pool:
                if remaining == 0:
                    break
                quota[t] += 1
                remaining -= 1
            level += 1
        active_t[:] = [t for t in eligible_t if quota[t] > 0]
        return True

    if not make_plan(0):
        return {"ok": False, "blockers": ["Görevler öğretmenlere paylaştırılamadı."], "notes": [], "relaxed": {}}

    # ---- Maliyet ve kural kontrolleri ----
    day_rank_default = len(double_day_rank)

    def base_cost(t, s):
        cost = rank[t][slot_place[s]]
        if quota[t] >= 2 and double_day_rank:
            cost += 2 * double_day_rank.get(slots[s][0], day_rank_default)
        return cost

    def set_cost(t, sset, ex1, ex2):
        enforce_s1, enforce_s2 = t not in ex1, t not in ex2
        days = sorted(slot_day[s] for s in sset)
        for a, b in zip(days, days[1:]):
            if b - a <= 1:
                return None
        total, seen = 0, {}
        for s in sset:
            if s not in cand_sets[t]:
                return None
            p = slot_place[s]
            total += base_cost(t, s)
            if p in prev_norm[t] and fixed_norm[t] != p:
                if enforce_s2:
                    return None
                total += PEN2
            if not slot_repeat_ok[s]:
                seen[p] = seen.get(p, 0) + 1
                if seen[p] > 1:
                    if enforce_s1:
                        return None
                    total += PEN1
        return total

    daymask = {}
    for s in range(S):
        daymask[slot_day[s]] = daymask.get(slot_day[s], 0) | (1 << s)
    adjmask = {d: daymask.get(d - 1, 0) | daymask.get(d + 1, 0) for d in daymask}
    placemask = {}
    for s in range(S):
        if not slot_repeat_ok[s]:
            placemask[slot_place[s]] = placemask.get(slot_place[s], 0) | (1 << s)

    def popcount(x):
        return bin(x).count("1")

    # Güçlü budama için gruplar: (yer, gün) çiftleri ve haftalık farklı-öğretmen gerektiren yerler.
    pd_groups = {}
    for si in range(S):
        pd_groups[(slot_day[si], slot_place[si])] = pd_groups.get((slot_day[si], slot_place[si]), 0) | (1 << si)
    pairgroups = [m_ for m_ in pd_groups.values() if popcount(m_) >= 2]
    weekgroups = [placemask[p] for p in placemask]

    def mask_indep(mask):
        days = [d for d, dm in daymask.items() if mask & dm]
        return indep_days(days)

    class _Limit(Exception):
        pass


    def search(ex1, ex2, node_limit):
        valid = [0] * nt
        sv = [0] * S
        for t in active_t:
            m = 0
            for s in cand_sets[t]:
                if t not in ex2 and slot_place[s] in prev_norm[t] and fixed_norm[t] != slot_place[s]:
                    continue
                m |= 1 << s
            valid[t] = m
            mm = m
            while mm:
                low = mm & -mm
                sv[low.bit_length() - 1] |= 1 << t
                mm ^= low
        assign = [None] * S
        used_places = [dict() for _ in range(nt)]
        nodes = [0]
        slot_noise = [rng.random() for _ in range(S)]

        def dfs(valid, sv, q, unfilled):
            nodes[0] += 1
            if nodes[0] > node_limit:
                raise _Limit()
            if unfilled == 0:
                return True
            for t in active_t:
                if q[t] > 0:
                    v = valid[t]
                    if q[t] == 1:
                        if v == 0:
                            return False
                    elif popcount(v) < q[t] or mask_indep(v) < q[t]:
                        return False
            # (yer, gün) grubu: aynı gün aynı yerin birden fazla boş görevi için farklı öğretmenler gerekir.
            for gm in pairgroups:
                need = popcount(unfilled & gm)
                if need >= 2:
                    have = 0
                    for t in active_t:
                        if valid[t] & gm:
                            have += 1
                            if have >= need:
                                break
                    if have < need:
                        return False
            # Yer bazlı Hall: aynı hafta aynı yere ikinci kez yazılmayan öğretmenler yetmeli.
            for gm in weekgroups:
                need = popcount(unfilled & gm)
                if need >= 2:
                    have = 0
                    for t in active_t:
                        vm = valid[t] & gm
                        if vm:
                            have += min(popcount(vm), q[t]) if t in ex1 else 1
                            if have >= need:
                                break
                    if have < need:
                        return False
            # Gün bazlı Hall kontrolü: bir günün boş görev sayısı kadar farklı öğretmen kalmalı.
            for d, dm in daymask.items():
                need = popcount(unfilled & dm)
                if need:
                    have = 0
                    for t in active_t:
                        if valid[t] & dm:
                            have += 1
                    if have < need:
                        return False
            best, best_key = None, None
            m = unfilled
            while m:
                low = m & -m
                s = low.bit_length() - 1
                m ^= low
                c = popcount(sv[s])
                if c == 0:
                    return False
                key = (c, slot_noise[s])
                if best_key is None or key < best_key:
                    best, best_key = s, key
            s = best
            cands = []
            mm = sv[s]
            while mm:
                low = mm & -mm
                t = low.bit_length() - 1
                mm ^= low
                cost = base_cost(t, s)
                if slot_place[s] in prev_norm[t] and fixed_norm[t] != slot_place[s]:
                    cost += PEN2
                if not slot_repeat_ok[s] and used_places[t].get(slot_place[s]):
                    cost += PEN1
                slack = popcount(valid[t]) - q[t]
                cands.append((cost, slack, rng.random(), t))
            cands.sort()
            sb = 1 << s
            for _, _, _, t in cands:
                tb = 1 << t
                v2, sv2, q2 = valid[:], sv[:], q[:]
                mm = sv[s]
                while mm:
                    low = mm & -mm
                    v2[low.bit_length() - 1] &= ~sb
                    mm ^= low
                sv2[s] = 0
                d = slot_day[s]
                rem = daymask[d] | adjmask.get(d, 0)
                if t not in ex1 and not slot_repeat_ok[s]:
                    rem |= placemask[slot_place[s]]
                removed = v2[t] & rem
                v2[t] &= ~rem
                while removed:
                    low = removed & -removed
                    sv2[low.bit_length() - 1] &= ~tb
                    removed ^= low
                q2[t] -= 1
                if q2[t] == 0:
                    rest = v2[t]
                    while rest:
                        low = rest & -rest
                        sv2[low.bit_length() - 1] &= ~tb
                        rest ^= low
                    v2[t] = 0
                assign[s] = t
                used_places[t][slot_place[s]] = used_places[t].get(slot_place[s], 0) + 1
                if dfs(v2, sv2, q2, unfilled & ~sb):
                    return True
                used_places[t][slot_place[s]] -= 1
                assign[s] = None
            return False

        try:
            ok = dfs(valid, sv, quota[:], (1 << S) - 1)
        except _Limit:
            return None, False        # süre/düğüm sınırı: kanıtlanmış imkânsızlık değil
        return (assign if ok else None), True

    def improve(assign, ex1, ex2):
        by_t = {}
        for s, t in enumerate(assign):
            by_t.setdefault(t, set()).add(s)
        for _ in range(30):
            changed = False
            for i in range(S):
                for j in range(i + 1, S):
                    a, b = assign[i], assign[j]
                    if a == b:
                        continue
                    na = (by_t[a] - {i}) | {j}
                    nb = (by_t[b] - {j}) | {i}
                    ca = set_cost(a, na, ex1, ex2)
                    cb = set_cost(b, nb, ex1, ex2)
                    if ca is None or cb is None:
                        continue
                    old = set_cost(a, by_t[a], ex1, ex2)
                    oldb = set_cost(b, by_t[b], ex1, ex2)
                    if ca + cb < old + oldb:
                        by_t[a], by_t[b] = na, nb
                        assign[i], assign[j] = b, a
                        changed = True
            if not changed:
                break
        return assign

    # ---- Kişi bazlı esnetme: yalnızca kotasını başka türlü alamayanlar muaf tutulur ----
    hall_lb = [0]

    def compute_init():
        i1, i2 = set(), set()
        hall_lb[0] = 0
        for t in active_t:
            q = quota[t]
            if q <= maxd_strict[t]:
                continue
            if q <= maxd_s1[t]:
                i2.add(t)
            elif q <= maxd_s2[t]:
                i1.add(t)
            else:
                i1.add(t)
                i2.add(t)
        # Yer bazlı Hall kontrolü: geçen haftaki yeri hariç tutunca bir yere yetecek kadar
        # öğretmen kalmıyorsa, eksik kişi kadar öğretmen (o yeri en az tutanlar) muaf tutulur.
        act = set(active_t)
        for p, sl in place_slots.items():
            if any(slot_repeat_ok[si] for si in sl):
                continue
            pool = [t for t in place_pool[p] if t in act]
            holders = [t for t in pool if p in prev_norm[t] and fixed_norm[t] != p]
            deficit = len(sl) - (len(pool) - len(holders))
            if deficit > 0 and holders:
                holders.sort(key=lambda t: (counts_norm.get((teacher_names[t], p), 0), rng.random()))
                for t in holders[:deficit]:
                    i2.add(t)
                hall_lb[0] += min(deficit, len(holders))
        return i1, i2

    def violators(assign):
        v1, v2, total = set(), set(), 0
        by = {}
        for s_, t_ in enumerate(assign):
            by.setdefault(t_, []).append(s_)
        for t_, sl_ in by.items():
            seen_ = {}
            for s_ in sl_:
                if slot_place[s_] in prev_norm[t_] and fixed_norm[t_] != slot_place[s_]:
                    v2.add(t_)
                    total += 1
                if not slot_repeat_ok[s_]:
                    seen_[slot_place[s_]] = seen_.get(slot_place[s_], 0) + 1
            for c_ in seen_.values():
                if c_ > 1:
                    v1.add(t_)
                    total += c_ - 1
        return v1, v2, total

    def attempt(ex1, ex2, deadline):
        """(sonuç, kanıtlanmış_imkânsız) döndürür. Kısa yeniden başlatmalarla ağır kuyruk sorunu azaltılır."""
        n = 0
        while True:
            n += 1
            result, complete = search(ex1, ex2, node_limit=min(600 + 150 * n, 3000))
            if result is not None:
                return result, False
            if complete:
                return None, True
            if _time.time() > deadline:
                return None, False

    slot_cand_t = [[t for t in eligible_t if si in cand_sets[t]] for si in range(S)]

    def cpsat_solve():
        """Kuruluysa OR-Tools CP-SAT ile kesin (optimal) çözüm üretir; yoksa None döner."""
        try:
            from ortools.sat.python import cp_model
        except Exception:
            return None
        try:
            m = cp_model.CpModel()
            x = {}
            for t in eligible_t:
                for si in cand_sets[t]:
                    x[t, si] = m.NewBoolVar("")
            for si in range(S):
                m.AddExactlyOne([x[t, si] for t in slot_cand_t[si]])
            obj = []
            days_sorted = sorted(daymask)
            enough = S >= len(eligible_t)
            for t in eligible_t:
                name = teacher_names[t]
                mine = sorted(cand_sets[t])
                for d in days_sorted:
                    a_ = [x[t, si] for si in mine if slot_day[si] == d]
                    b_ = [x[t, si] for si in mine if slot_day[si] == d + 1]
                    if a_:
                        m.Add(sum(a_) + sum(b_) <= 1)
                tot = sum(x[t, si] for si in mine)
                m.Add(tot >= 1 if enough else tot <= 1)
                m.Add(tot <= maxd_relaxed[t])
                for si in mine:
                    p = slot_place[si]
                    obj.append(10 * rank[t][p] * x[t, si])
                    if p in prev_norm[t] and fixed_norm[t] != p:
                        obj.append(1000 * x[t, si])
                for p, sl in place_slots.items():
                    if any(slot_repeat_ok[si] for si in sl):
                        continue
                    mp = [x[t, si] for si in sl if (t, si) in x]
                    if len(mp) >= 2:
                        v = m.NewIntVar(0, len(mp), "")
                        m.Add(v >= sum(mp) - 1)
                        obj.append(1200 * v)   # aynı hafta aynı yer, geçen haftaki yerden biraz daha ağır
                extra = m.NewIntVar(0, 2, "")
                m.AddMaxEquality(extra, [tot - 1, 0])
                coef = 30 * double_history.get(name, 0) - (20 if wants_double.get(name) else 0) + total_hist[t] // 5
                obj.append(coef * extra)
                is_double = m.NewBoolVar("")
                m.Add(extra >= 1).OnlyEnforceIf(is_double)
                m.Add(extra == 0).OnlyEnforceIf(is_double.Not())
                if t not in forced:
                    if prevdouble[t]:
                        obj.append(1000 * is_double)
                    is_triple = m.NewBoolVar("")
                    m.Add(extra >= 2).OnlyEnforceIf(is_triple)
                    m.Add(extra <= 1).OnlyEnforceIf(is_triple.Not())
                    obj.append(3000 * is_triple)
                if double_day_rank:
                    for si in mine:
                        z = m.NewBoolVar("")
                        m.Add(z >= x[t, si] + is_double - 1)
                        obj.append(2 * double_day_rank.get(slots[si][0], day_rank_default) * z)
            m.Minimize(sum(obj))
            solver = cp_model.CpSolver()
            solver.parameters.max_time_in_seconds = max(2.0, min(4.0, time_limit * 0.5))
            solver.parameters.absolute_gap_limit = 100  # bir ihlal ağırlığından (1000) çok küçük
            solver.parameters.num_workers = 4
            solver.parameters.random_seed = rng.randrange(1, 1000000)
            status = solver.Solve(m)
            if status not in (cp_model.OPTIMAL, cp_model.FEASIBLE):
                return None
            assign = [None] * S
            for (t, si), var in x.items():
                if solver.Value(var):
                    assign[si] = t
            return assign if all(a_ is not None for a_ in assign) else None
        except Exception:
            return None

    found = cpsat_solve()
    engine = "cpsat" if found is not None else "arama"
    if found is not None:
        for t in range(nt):
            quota[t] = 0
        for t in found:
            quota[t] += 1
        active_t[:] = [t for t in eligible_t if quota[t] > 0]
        ex1, ex2 = set(), set()
    else:
        init1, init2 = set(), set()
        ex1, ex2 = set(), set()
    if found is None:
        found = None
        init1, init2 = compute_init()
        plan_deadline = started + time_limit * 0.6
        plan_try, proven = 0, 0
        while found is None and _time.time() < plan_deadline:
            if plan_try > 0:
                if not make_plan(min(0.4 * plan_try, 3.0)):
                    break
                init1, init2 = compute_init()
            plan_try += 1
            found, was_proven = attempt(init1, init2, min(plan_deadline, _time.time() + max(0.8, time_limit * 0.1)))
            if found is None and was_proven:
                proven += 1
                if proven >= 3:
                    break
        if found is None:
            everyone = set(active_t)
            found, _ = attempt(everyone, everyone, started + time_limit * 0.8)

        def minimize(first, deadline):
            """Esnetilen kural sayısını azalt: ihlal eden her öğretmeni sırayla muafiyetten çıkarıp yeniden dene."""
            best = first
            v1, v2, _ = violators(best)
            improved = True
            while improved and _time.time() < deadline:
                improved = False
                todo = [(1, t) for t in v1] + [(2, t) for t in v2]
                rng.shuffle(todo)
                for kind, t in todo:
                    if _time.time() > deadline:
                        break
                    e1 = set(v1) - ({t} if kind == 1 else set())
                    e2 = set(v2) - ({t} if kind == 2 else set())
                    trial, _p = attempt(e1, e2, min(deadline, _time.time() + 0.4))
                    if trial is not None:
                        best = trial
                        v1, v2, _ = violators(best)
                        improved = True
                        break
            return best, v1, v2

        def objective(assign):
            _, _, place_total = violators(assign)
            double_total = sum(
                1 for t in active_t if quota[t] >= 2 and prevdouble[t] and t not in forced
            )
            return place_total + double_total

        ex1, ex2 = set(), set()
        if found is not None:
            end_by = started + time_limit * 0.97
            found, ex1, ex2 = minimize(found, end_by)
            best_obj = objective(found)
            best_state = (quota[:], dict(forced), active_t[:])
            # Alt sınırın üstündeyse, çift nöbet planını biraz değiştirip daha az ihlalli çözüm ara.
            tries = 0
            while best_obj > hall_lb[0] and tries < 5 and _time.time() < end_by:
                tries += 1
                if not make_plan(min(0.4 + 0.3 * tries, 1.5)):
                    break
                i1, i2 = compute_init()
                cand, _p = attempt(i1, i2, min(end_by, _time.time() + 1.0))
                if cand is None:
                    continue
                cand, c1, c2 = minimize(cand, end_by)
                obj = objective(cand)
                if obj < best_obj:
                    found, ex1, ex2, best_obj = cand, c1, c2, obj
                    best_state = (quota[:], dict(forced), active_t[:])
            quota[:] = best_state[0]
            forced.clear()
            forced.update(best_state[1])
            active_t[:] = best_state[2]
    if found is None:
        return {
            "ok": False,
            "blockers": [],
            "notes": [],
            "relaxed": {},
            "reason": "Tüm esnetilebilir kurallar gevşetilse bile uygun dağılım bulunamadı.",
            "quota": {teacher_names[t]: quota[t] for t in eligible_t},
        }

    if engine == "arama":
        found = improve(list(found), ex1, ex2)
    assignments = [teacher_names[t] for t in found]
    counts = {name: 0 for name in teacher_names}
    for name in assignments:
        counts[name] += 1

    # ---- Esnetilen kuralların raporu ----
    relaxed = {"prev_double": [], "prev_place": [], "same_week_place": [], "triple": [], "no_duty": [], "forced": {}}
    by_t = {}
    for s, t in enumerate(found):
        by_t.setdefault(t, []).append(s)
    for t, sl in by_t.items():
        name = teacher_names[t]
        if t in forced and len(sl) >= 2:
            relaxed["forced"][name] = (place_title.get(forced[t], forced[t]), len(sl))
        elif len(sl) >= 2 and prevdouble[t]:
            relaxed["prev_double"].append(name)
        if len(sl) >= 3 and t not in forced:
            relaxed["triple"].append(name)
        for s in sl:
            if slot_place[s] in prev_norm[t] and fixed_norm[t] != slot_place[s]:
                relaxed["prev_place"].append((name, slots[s][1]))
        seen = {}
        for s in sl:
            if not slot_repeat_ok[s]:
                seen[slot_place[s]] = seen.get(slot_place[s], 0) + 1
        for p, c in seen.items():
            if c > 1:
                relaxed["same_week_place"].append((name, next(slots[s][1] for s in sl if slot_place[s] == p)))
    relaxed["no_duty"] = [teacher_names[t] for t in eligible_t if t not in by_t]

    doubles_needed = sum(1 for t in eligible_t if quota[t] >= 2 and t not in forced)
    free_for_double = [
        t for t in eligible_t if not prevdouble[t] and maxd_strict[t] >= 2 and t not in forced
    ]
    place_info = {}
    for p, sl in place_slots.items():
        pool_p = [t for t in place_pool[p] if quota[t] > 0]
        holders = [t for t in pool_p if p in prev_norm[t] and fixed_norm[t] != p]
        place_info[place_title[p]] = {"slots": len(sl), "pool": len(pool_p), "prev_holders": len(holders)}
    notes = {
        "slots": S,
        "teachers": len(eligible_t),
        "doubles": doubles_needed,
        "free_for_double": len(free_for_double),
        "places": place_info,
    }
    return {
        "ok": True, "assignments": assignments, "counts": counts,
        "relaxed": relaxed, "notes": notes, "blockers": [],
        "quota": {teacher_names[t]: quota[t] for t in eligible_t},
    }


def canonical_location_name(value):
    """Use one canonical label for main-building floors across settings and archives."""
    name = str(value).strip()
    normalized = search_normalize(name)
    aliases = {
        "sinif 1 kat": "1.KAT",
        "sinif 2 kat": "2.KAT", "sinif 3 kat": "3.KAT",
    }
    return aliases.get(normalized, name)

# Normalize previously saved location names so the same main-building floor is not
# kept as two separate places in assignment lists, history, or imported schedules.
if "Nöbet Yeri / Bölüm" in st.session_state.locations.columns:
    st.session_state.locations["Nöbet Yeri / Bölüm"] = st.session_state.locations["Nöbet Yeri / Bölüm"].apply(canonical_location_name)
    merged_rows = []
    for place_name, group in st.session_state.locations.groupby("Nöbet Yeri / Bölüm", sort=False, dropna=False):
        row = group.iloc[0].copy()
        if "Gerekli Öğretmen Sayısı" in group.columns:
            capacities = pd.to_numeric(group["Gerekli Öğretmen Sayısı"], errors="coerce").dropna()
            if not capacities.empty:
                row["Gerekli Öğretmen Sayısı"] = capacities.max()
        if "Aktif Günler" in group.columns:
            day_selections = [
                set(day for day in days if day in WEEKDAYS)
                if isinstance(days, (list, tuple, set)) else set()
                for days in group["Aktif Günler"]
            ]
            if search_normalize(place_name) == "giris" and len(day_selections) > 1:
                # Older app versions accidentally appended a full-week GİRİŞ row
                # on every rerun. Intersect duplicates so a deliberate narrow
                # selection (such as Monday only) is retained while collapsing them.
                active_days = [day for day in WEEKDAYS if all(day in selection for selection in day_selections)]
            else:
                active_days = [day for day in WEEKDAYS if any(day in selection for selection in day_selections)]
            row["Aktif Günler"] = active_days
        if "Excel'de Yer Başlığını Göster" in group.columns:
            row["Excel'de Yer Başlığını Göster"] = bool(group["Excel'de Yer Başlığını Göster"].fillna(True).any())
        merged_rows.append(row)
    st.session_state.locations = pd.DataFrame(merged_rows).reset_index(drop=True)
    if not st.session_state.locations["Nöbet Yeri / Bölüm"].apply(lambda value: search_normalize(value) == "giris").any():
        new_entry = {column: None for column in st.session_state.locations.columns}
        new_entry["Nöbet Yeri / Bölüm"] = "GİRİŞ"
        if "Gerekli Öğretmen Sayısı" in new_entry:
            new_entry["Gerekli Öğretmen Sayısı"] = 1
        if "Aktif Günler" in new_entry:
            new_entry["Aktif Günler"] = WEEKDAYS.copy()
        if "Excel'de Yer Başlığını Göster" in new_entry:
            new_entry["Excel'de Yer Başlığını Göster"] = True
        if "Excel Bölümü" in new_entry:
            new_entry["Excel Bölümü"] = "SINIF VE KORİDORLAR"
        st.session_state.locations = pd.concat(
            [st.session_state.locations, pd.DataFrame([new_entry])], ignore_index=True
        )

for frame_name in ("history", "current_schedule"):
    frame = st.session_state.get(frame_name)
    if isinstance(frame, pd.DataFrame) and "Bölüm/Yer" in frame.columns:
        frame["Bölüm/Yer"] = frame["Bölüm/Yer"].apply(canonical_location_name)
for schedule_name, frame in list(st.session_state.saved_schedules.items()):
    if isinstance(frame, pd.DataFrame) and "Bölüm/Yer" in frame.columns:
        frame["Bölüm/Yer"] = frame["Bölüm/Yer"].apply(canonical_location_name)
        st.session_state.saved_schedules[schedule_name] = frame

if "Kaynak" not in st.session_state.history.columns:
    st.session_state.history["Kaynak"] = st.session_state.history["Tarih/Hafta"].apply(
        lambda name: "Oluşturulan" if str(name) in st.session_state.saved_schedules else "Eski Liste"
    )
else:
    missing_source = st.session_state.history["Kaynak"].isna()
    st.session_state.history.loc[missing_source, "Kaynak"] = st.session_state.history.loc[
        missing_source, "Tarih/Hafta"
    ].apply(lambda name: "Oluşturulan" if str(name) in st.session_state.saved_schedules else "Eski Liste")

if "Aktif Günler" not in st.session_state.locations.columns:
    st.session_state.locations["Aktif Günler"] = [WEEKDAYS.copy() for _ in range(len(st.session_state.locations))]
else:
    st.session_state.locations["Aktif Günler"] = st.session_state.locations["Aktif Günler"].apply(
        lambda days: [day for day in days if day in WEEKDAYS]
        if isinstance(days, (list, tuple, set)) else []
    )
if "Excel'de Yer Başlığını Göster" not in st.session_state.locations.columns:
    st.session_state.locations["Excel'de Yer Başlığını Göster"] = True
else:
    st.session_state.locations["Excel'de Yer Başlığını Göster"] = st.session_state.locations["Excel'de Yer Başlığını Göster"].fillna(True).astype(bool)
if "Excel Sırası" in st.session_state.locations.columns:
    st.session_state.locations = st.session_state.locations.drop(columns=["Excel Sırası"])

if "excel_sections" not in st.session_state:
    st.session_state.excel_sections = pd.DataFrame(DEFAULT_EXCEL_SECTIONS)
if st.session_state.excel_sections.empty or "Excel Başlığı" not in st.session_state.excel_sections.columns:
    st.session_state.excel_sections = pd.DataFrame(DEFAULT_EXCEL_SECTIONS)

def guess_excel_section(location_name, headers=None):
    headers = headers or st.session_state.excel_sections["Excel Başlığı"].astype(str).tolist()
    normalized = search_normalize(location_name)
    preferred = None
    if "bahce" in normalized:
        preferred = "BAHÇE"
    elif "anasinifi" in normalized:
        preferred = "ANASINIFI KAPI"
    elif "ek bina" in normalized:
        preferred = "EK BİNA"
    elif any(word in normalized for word in ("sinif", "kat", "koridor", "giris")):
        preferred = "SINIF VE KORİDORLAR"
    return preferred if preferred in headers else (headers[0] if headers else "")

if "Excel Bölümü" not in st.session_state.locations.columns:
    st.session_state.locations["Excel Bölümü"] = st.session_state.locations["Nöbet Yeri / Bölüm"].apply(guess_excel_section)
else:
    excel_headers = st.session_state.excel_sections["Excel Başlığı"].astype(str).tolist() if "Excel Başlığı" in st.session_state.excel_sections.columns else [row["Excel Başlığı"] for row in DEFAULT_EXCEL_SECTIONS]
    st.session_state.locations["Excel Bölümü"] = st.session_state.locations.apply(
        lambda row: row["Excel Bölümü"] if row["Excel Bölümü"] in excel_headers else guess_excel_section(row["Nöbet Yeri / Bölüm"], excel_headers),
        axis=1
    )

# CSS GÜNCELLEMESİ: Üst kısım ve indirme butonları hizalaması
st.markdown("""
<style>
/* Üst menü butonlarının tam görünmesi için üst padding artırıldı */
div[data-testid="stAppViewBlockContainer"], .block-container {
  padding-top: 4.5rem !important;
}

/* İndirme butonlarının sağa yaslanması için */
.download-btn-container {
  display: flex;
  justify-content: flex-end;
  gap: 10px;
}

.app-footer { 
  margin-top: 1.5rem; 
  padding: 0.75rem 0 0.3rem; 
  border-top: 1px solid rgba(128, 128, 128, 0.25); 
  color: #64748b; 
  font-size: 0.85rem; 
  font-weight: 600; 
  letter-spacing: 0.04em; 
  text-align: left; 
}

.app-title {
  width: fit-content;
  max-width: 100%;
  margin: -2.1rem auto 0.9rem;
  padding: 0.25rem 1rem 0.4rem;
  border-bottom: 2px solid #4f81bd;
  color: inherit;
  font-size: 1.25rem;
  font-weight: 750;
  line-height: 1.35;
  letter-spacing: 0.01em;
  text-align: center;
}

.teacher-count-card {
  display: flex;
  width: fit-content;
  align-items: baseline;
  gap: 0.55rem;
  margin: 0.25rem 0 0.8rem auto;
  padding: 0.55rem 0.9rem;
  border: 1px solid rgba(79, 129, 189, 0.28);
  border-radius: 0.7rem;
  background: linear-gradient(110deg, rgba(79, 129, 189, 0.12), rgba(79, 129, 189, 0.035));
  color: #334155;
  box-shadow: 0 1px 3px rgba(15, 23, 42, 0.06);
}
.teacher-count-card span { font-size: 0.9rem; font-weight: 600; }
.teacher-count-card strong { color: #1d4e89; font-size: 1.45rem; line-height: 1; }
.teacher-count-card small { color: #64748b; font-size: 0.78rem; }

@media (max-width: 700px) {
  .block-container { padding-left: 0.75rem; padding-right: 0.75rem; padding-top: 4.5rem !important; }
  [data-testid="stDataFrame"] { max-width: 100%; overflow-x: auto; }
}
</style>
""", unsafe_allow_html=True)

# --- UYGULAMA GEZİNME MENÜSÜ ---
def turkish_title_case(value):
    lowered = str(value or "Okul").strip().lower().replace("i\u0307", "i")
    words = lowered.split()
    return " ".join(("İ" if word.startswith("i") else "I" if word.startswith("ı") else word[:1].upper()) + word[1:] for word in words)

def turkish_upper(value):
    text = str(value or "").strip()
    text = text.replace("i", "İ").replace("ı", "I")
    return text.upper()

school_title = turkish_title_case(st.session_state.school_info.get("okul_adi", "Okul"))
st.markdown(
    f"<div class='app-title'>{html.escape(school_title)} Nöbet Hazırlama Programı</div>",
    unsafe_allow_html=True,
)
MENU_OPTIONS = [
    "📅 Nöbet Listesi Oluştur",
    "👥 Öğretmen Yönetimi",
    "📍 Nöbet Yerleri ve Kontenjan",
    "⚙️ Okul, Tatil ve Ayarlar",
    "📂 Eski Listeler & Arşiv",
    "📊 İstatistikler",
]
if st.session_state.get("main_navigation") not in MENU_OPTIONS:
    st.session_state.main_navigation = MENU_OPTIONS[0]

for row_start in range(0, len(MENU_OPTIONS), 3):
    nav_columns = st.columns(3)
    for column_index, nav_label in enumerate(MENU_OPTIONS[row_start:row_start + 3]):
        button_index = row_start + column_index
        with nav_columns[column_index]:
            if st.button(
                nav_label,
                key=f"main_navigation_button_{button_index}",
                type=("primary" if st.session_state.main_navigation == nav_label else "secondary"),
                width="stretch",
            ):
                st.session_state.main_navigation = nav_label
                st.rerun()

main_menu = st.session_state.main_navigation

# ================= EXCEL ÜRETME FONKSİYONU =================
def create_custom_excel(df, hafta_baslik, my_listesi, start_date, school_name, principal_name, note_text, holidays_df, locations_df, sections_df, headings):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Nöbet Çizelgesi"
    ws.views.sheetView[0].showGridLines = True

    section_headers = [str(value).strip() for value in sections_df["Excel Başlığı"].tolist() if str(value).strip()]
    if not section_headers:
        section_headers = ["BAHÇE", "SINIF VE KORİDORLAR", "ANASINIFI KAPI", "EK BİNA"]
    location_groups = {}
    for original_index, row in locations_df.iterrows():
        location_name = str(row.get("Nöbet Yeri / Bölüm", "")).strip()
        if not location_name or location_name.casefold() == "nan":
            continue
        section = str(row.get("Excel Bölümü", "")).strip()
        if section not in section_headers:
            section = guess_excel_section(location_name, section_headers)
        show_location_title = row.get("Excel'de Yer Başlığını Göster", True)
        if pd.isna(show_location_title):
            show_location_title = True
        location_groups[location_name] = (section, original_index, bool(show_location_title))
    first_data_col = 2
    deputy_col = first_data_col + len(section_headers)
    last_col = deputy_col

    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=last_col)
    ws["A1"] = school_name
    ws["A1"].font = Font(name="Calibri", size=14, bold=True)
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")

    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=last_col)
    ws["A2"] = f"{hafta_baslik} NÖBET ÇİZELGESİ"
    ws["A2"].font = Font(name="Calibri", size=12, bold=True)
    ws["A2"].alignment = Alignment(horizontal="center", vertical="center")

    ws.cell(row=3, column=1, value=headings.get("Gün Başlığı", "NÖBET GÜNÜ"))
    for index, section_header in enumerate(section_headers):
        ws.cell(row=3, column=first_data_col + index, value=section_header)
    ws.cell(row=3, column=deputy_col, value=headings.get("Müdür Yardımcısı Başlığı", "MÜDÜR YRD"))

    header_fill = PatternFill(start_color="4F81BD", end_color="4F81BD", fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    thin_border = Border(
        left=Side(style="thin", color="000000"), right=Side(style="thin", color="000000"),
        top=Side(style="thin", color="000000"), bottom=Side(style="thin", color="000000")
    )

    for col in range(1, last_col + 1):
        cell = ws.cell(row=3, column=col)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    gunler = ["PAZARTESİ", "SALI", "ÇARŞAMBA", "PERŞEMBE", "CUMA"]
    start_row = 4
    holiday_excel_rows = []
    for idx, gun in enumerate(gunler):
        row = start_row + idx
        gun_tarihi = start_date + datetime.timedelta(days=idx)
        tarih_str = gun_tarihi.strftime("%d.%m.%Y")
        
        tatil_aciklama = ""
        if not holidays_df.empty and "Tarih" in holidays_df.columns:
            match_tatil = is_holiday(holidays_df, gun_tarihi)
            if not match_tatil.empty:
                tatil_aciklama = match_tatil["Tatil Açıklaması"].values[0]

        gun_baslik = f"{gun}\n({tarih_str})"
        gun_df = df[df["Gün"] == gun]

        ws.cell(row=row, column=1, value=gun_baslik).font = Font(name="Calibri", size=10, bold=True)
        for index, section_header in enumerate(section_headers):
            group_locations = [
                (name, order, show_title) for name, (group, order, show_title) in location_groups.items()
                if search_normalize(group) == search_normalize(section_header)
            ]
            group_locations.sort(key=lambda item: item[1])
            if tatil_aciklama:
                section_value = f"*** TATİL ({tatil_aciklama}) ***" if index == 0 else ""
            else:
                section_lines = []
                for location, _, show_title in group_locations:
                    matches = gun_df[gun_df["Bölüm/Yer"] == location]["Öğretmen"].tolist()
                    clean_matches = [name.split(" (")[0] for name in matches]
                    if clean_matches:
                        if show_title:
                            section_lines.append(
                                f"{location}: {clean_matches[0]}"
                                + ("\n" + "\n".join(clean_matches[1:]) if len(clean_matches) > 1 else "")
                            )
                        else:
                            section_lines.append("\n".join(clean_matches))
                section_value = "\n".join(section_lines)
            ws.cell(row=row, column=first_data_col + index, value=section_value)

        if tatil_aciklama and last_col > 2:
            holiday_excel_rows.append(row)

        assistants = my_listesi.get(gun, []) if isinstance(my_listesi, dict) else my_listesi
        if not tatil_aciklama:
            ws.cell(row=row, column=deputy_col, value="\n".join(assistants))
        
        ws.row_dimensions[row].height = 70
        
        for col in range(1, last_col + 1):
            cell = ws.cell(row=row, column=col)
            cell.border = thin_border
            cell.alignment = Alignment(horizontal="center" if col in [1, deputy_col] else "left", vertical="center", wrap_text=True)
            cell.font = Font(name="Calibri", size=10, bold=(col==1))

    # Merge holiday cells only after all cell values and styles are prepared.
    for holiday_row in holiday_excel_rows:
        ws.merge_cells(start_row=holiday_row, start_column=2, end_row=holiday_row, end_column=last_col)
        ws.cell(row=holiday_row, column=2).alignment = Alignment(
            horizontal="center", vertical="center", wrap_text=True
        )

    footer_row = start_row + len(gunler) + 1
    ws.merge_cells(start_row=footer_row, start_column=1, end_row=footer_row+1, end_column=last_col)
    note_cell = ws.cell(row=footer_row, column=1)
    note_cell.value = note_text
    note_cell.font = Font(name="Calibri", size=9, italic=True)
    note_cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)

    sig_row = footer_row + 3
    ws.cell(row=sig_row, column=last_col, value=principal_name).font = Font(name="Calibri", size=11, bold=True)
    ws.cell(row=sig_row, column=last_col).alignment = Alignment(horizontal="center")
    ws.cell(row=sig_row+1, column=last_col, value="OKUL MÜDÜRÜ").font = Font(name="Calibri", size=10, bold=True)
    ws.cell(row=sig_row+1, column=last_col).alignment = Alignment(horizontal="center")

    ws.column_dimensions["A"].width = 18
    for col in range(first_data_col, deputy_col):
        ws.column_dimensions[openpyxl.utils.get_column_letter(col)].width = 32
    ws.column_dimensions[openpyxl.utils.get_column_letter(deputy_col)].width = 24
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True

    temp_path = None
    try:
        with tempfile.NamedTemporaryFile(suffix=".xlsx", delete=False) as temp_file:
            temp_path = temp_file.name
        wb.save(temp_path)
        with open(temp_path, "rb") as saved_file:
            output = io.BytesIO(saved_file.read())
        output.seek(0)
        return output
    finally:
        if temp_path and os.path.exists(temp_path):
            os.remove(temp_path)

# ================= ÖĞRETMEN KISIT LİSTESİ EXCEL ÜRETİCİSİ =================
def generate_teacher_restrictions_excel(teachers_list, locations_list, group_by_section=False):
    import io
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Öğretmen Kısıt Listesi"
    ws.views.sheetView[0].showGridLines = True

    days = ["PAZARTESİ", "SALI", "ÇARŞAMBA", "PERŞEMBE", "CUMA"]
    header_fill = PatternFill(start_color="4F81BD", end_color="4F81BD", fill_type="solid")
    section_fill = PatternFill(start_color="DCE6F1", end_color="DCE6F1", fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    section_font = Font(name="Calibri", size=11, bold=True, color="1F497D")
    thin_border = Border(
        left=Side(style="thin", color="000000"), right=Side(style="thin", color="000000"),
        top=Side(style="thin", color="000000"), bottom=Side(style="thin", color="000000")
    )
    
    center_align = Alignment(horizontal="center", vertical="center")
    left_align = Alignment(horizontal="left", vertical="center")
    vertical_header_align = Alignment(horizontal="center", vertical="center", text_rotation=90, wrap_text=True)

    headers = ["No", "Ad Soyad", "Okul Bölümü", "Sabit Yer"] + [f"Hariç: {loc}" for loc in locations_list] + [f"İzin: {day}" for day in days] + ["Çift Nöbet"]

    if not group_by_section:
        ws.append(headers)
        ws.row_dimensions[1].height = 100
        for col_num in range(1, len(headers) + 1):
            cell = ws.cell(row=1, column=col_num)
            cell.fill = header_fill
            cell.font = header_font
            cell.border = thin_border
            cell.alignment = left_align if col_num in [2] else (center_align if col_num in [1,3,4] else vertical_header_align)

        sorted_teachers = sorted(teachers_list, key=lambda t: t.get("Ad Soyad", "").casefold())
        for idx, t in enumerate(sorted_teachers, start=1):
            name = t.get("Ad Soyad", "")
            bolum = t.get("Okul Bölümü", "Yok")
            sabit = t.get("Sabit Yer", "Yok")
            cift = "EVET" if t.get("Haftada 2 Nöbet İstiyor", False) else "HAYIR"
            haricler = set(t.get("Hariç Tutulan Bölümler", []))
            izinler = set(t.get("İzinli Günler", []))

            row_data = [idx, name, bolum, sabit]
            row_data.extend(["X" if loc in haricler else "" for loc in locations_list])
            row_data.extend(["X" if day in izinler else "" for day in days])
            row_data.append(cift)

            ws.append(row_data)
            r_idx = idx + 1
            ws.row_dimensions[r_idx].height = 20
            for col_num in range(1, len(headers) + 1):
                c = ws.cell(row=r_idx, column=col_num)
                c.border = thin_border
                c.font = Font(name="Calibri", size=10)
                c.alignment = left_align if col_num == 2 else center_align
    else:
        # Bölüme göre gruplayarak listeleme
        grouped = {}
        for t in teachers_list:
            b = t.get("Okul Bölümü", "Bölüm Atanmamış")
            grouped.setdefault(b, []).append(t)

        current_row = 1
        for section, t_list in sorted(grouped.items()):
            ws.merge_cells(start_row=current_row, start_column=1, end_row=current_row, end_column=len(headers))
            sec_cell = ws.cell(row=current_row, column=1, value=f"📍 {section.upper()} (Toplam: {len(t_list)} Öğretmen)")
            sec_cell.font = section_font
            sec_cell.fill = section_fill
            sec_cell.alignment = left_align
            ws.row_dimensions[current_row].height = 25
            current_row += 1

            ws.append(headers)
            ws.row_dimensions[current_row].height = 100
            for col_num in range(1, len(headers) + 1):
                cell = ws.cell(row=current_row, column=col_num)
                cell.fill = header_fill
                cell.font = header_font
                cell.border = thin_border
                cell.alignment = left_align if col_num in [2] else (center_align if col_num in [1,3,4] else vertical_header_align)
            current_row += 1

            sorted_group = sorted(t_list, key=lambda x: x.get("Ad Soyad", "").casefold())
            for idx, t in enumerate(sorted_group, start=1):
                name = t.get("Ad Soyad", "")
                bolum = t.get("Okul Bölümü", "Yok")
                sabit = t.get("Sabit Yer", "Yok")
                cift = "EVET" if t.get("Haftada 2 Nöbet İstiyor", False) else "HAYIR"
                haricler = set(t.get("Hariç Tutulan Bölümler", []))
                izinler = set(t.get("İzinli Günler", []))

                row_data = [idx, name, bolum, sabit]
                row_data.extend(["X" if loc in haricler else "" for loc in locations_list])
                row_data.extend(["X" if day in izinler else "" for day in days])
                row_data.append(cift)

                ws.append(row_data)
                ws.row_dimensions[current_row].height = 20
                for col_num in range(1, len(headers) + 1):
                    c = ws.cell(row=current_row, column=col_num)
                    c.border = thin_border
                    c.font = Font(name="Calibri", size=10)
                    c.alignment = left_align if col_num == 2 else center_align
                current_row += 1
            current_row += 1 # Gruplar arası boşluk

    # Genişlik ayarları
    ws.column_dimensions["A"].width = 5
    ws.column_dimensions["B"].width = 25
    ws.column_dimensions["C"].width = 16
    ws.column_dimensions["D"].width = 16
    for c_idx in range(5, len(headers) + 1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(c_idx)].width = 5

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    return output
# ================= PDF ÜRETME FONKSİYONU =================
def build_schedule_preview_html(df, hafta_baslik, my_listesi, start_date, school_name, principal_name,
                                note_text, holidays_df, locations_df, sections_df, headings):
    """Excel/PDF çıktısındaki düzenin aynısını ekranda gösteren HTML tablo üretir."""
    def esc(value):
        return html.escape(str(value), quote=False).replace("\n", "<br>")

    section_headers = [str(v).strip() for v in sections_df["Excel Başlığı"].tolist() if str(v).strip()]
    if not section_headers:
        section_headers = ["BAHÇE", "SINIF VE KORİDORLAR", "ANASINIFI KAPI", "EK BİNA"]
    location_groups = {}
    for original_index, row in locations_df.iterrows():
        location_name = str(row.get("Nöbet Yeri / Bölüm", "")).strip()
        if not location_name or location_name.casefold() == "nan":
            continue
        section = str(row.get("Excel Bölümü", "")).strip()
        if section not in section_headers:
            section = guess_excel_section(location_name, section_headers)
        show_title = row.get("Excel'de Yer Başlığını Göster", True)
        if pd.isna(show_title):
            show_title = True
        location_groups[location_name] = (section, original_index, bool(show_title))

    border = "1px solid #000"
    th_style = (f"background:#4F81BD;color:#fff;font-weight:700;text-align:center;vertical-align:middle;"
                f"border:{border};padding:8px 6px;")
    td_base = f"background:#fff;color:#000;border:{border};padding:8px 10px;vertical-align:middle;font-size:13px;"
    col_count = 1 + len(section_headers) + 1

    parts = [
        "<div style='overflow-x:auto;background:#fff;color:#000;border:1px solid #cfcfcf;border-radius:6px;padding:14px;'>",
        f"<div style='text-align:center;font-weight:700;font-size:17px;color:#000;'>{esc(school_name)}</div>",
        f"<div style='text-align:center;font-weight:700;font-size:15px;color:#000;margin:2px 0 10px 0;'>{esc(hafta_baslik)} NÖBET ÇİZELGESİ</div>",
        "<table style='border-collapse:collapse;width:100%;table-layout:fixed;min-width:760px;'>",
        "<tr>",
        f"<th style='{th_style}width:130px;'>{esc(headings.get('Gün Başlığı', 'NÖBET GÜNÜ'))}</th>",
    ]
    for section_header in section_headers:
        parts.append(f"<th style='{th_style}'>{esc(section_header)}</th>")
    parts.append(f"<th style='{th_style}width:150px;'>{esc(headings.get('Müdür Yardımcısı Başlığı', 'MÜDÜR YRD'))}</th></tr>")

    gunler = ["PAZARTESİ", "SALI", "ÇARŞAMBA", "PERŞEMBE", "CUMA"]
    for idx, gun in enumerate(gunler):
        gun_tarihi = start_date + datetime.timedelta(days=idx)
        tatil_aciklama = ""
        if holidays_df is not None and not holidays_df.empty and "Tarih" in holidays_df.columns:
            match_tatil = is_holiday(holidays_df, gun_tarihi)
            if not match_tatil.empty:
                tatil_aciklama = match_tatil["Tatil Açıklaması"].values[0]
        day_cell = (f"<td style='{td_base}text-align:center;font-weight:700;'>{esc(gun)}"
                    f"<br>({gun_tarihi.strftime('%d.%m.%Y')})</td>")
        if tatil_aciklama:
            parts.append(
                f"<tr style='height:70px;'>{day_cell}"
                f"<td colspan='{col_count - 1}' style='{td_base}text-align:center;font-weight:700;'>"
                f"&#42;&#42;&#42; TATİL ({esc(tatil_aciklama)}) &#42;&#42;&#42;</td></tr>"
            )
            continue
        gun_df = df[df["Gün"] == gun]
        parts.append(f"<tr style='height:70px;'>{day_cell}")
        for section_header in section_headers:
            group_locations = [
                (name, order, show_title) for name, (group, order, show_title) in location_groups.items()
                if search_normalize(group) == search_normalize(section_header)
            ]
            group_locations.sort(key=lambda item: item[1])
            lines = []
            for location, _, show_title in group_locations:
                matches = gun_df[gun_df["Bölüm/Yer"] == location]["Öğretmen"].tolist()
                names = [str(name).split(" (")[0] for name in matches]
                if not names:
                    continue
                if show_title:
                    lines.append(f"<b>{esc(location)}:</b> {esc(names[0])}" + "".join(f"<br>{esc(n)}" for n in names[1:]))
                else:
                    lines.append("<br>".join(esc(n) for n in names))
            parts.append(f"<td style='{td_base}text-align:left;'>{'<br>'.join(lines)}</td>")
        assistants = my_listesi.get(gun, []) if isinstance(my_listesi, dict) else my_listesi
        parts.append(f"<td style='{td_base}text-align:center;'>{'<br>'.join(esc(n) for n in assistants)}</td></tr>")

    parts.append("</table>")
    parts.append(f"<div style='font-size:12px;font-style:italic;color:#000;margin-top:12px;'>{esc(note_text)}</div>")
    parts.append(
        "<div style='text-align:right;color:#000;margin-top:18px;'>"
        f"<div style='font-weight:700;'>{esc(principal_name)}</div><div style='font-weight:700;'>OKUL MÜDÜRÜ</div></div>"
    )
    parts.append("</div>")
    return "".join(parts)


def create_pdf(df, hafta_baslik, my_listesi, school_name, principal_name, note_text, start_date, holidays_df, locations_df=None):
    pdf_buffer = io.BytesIO()
    doc = SimpleDocTemplate(pdf_buffer, pagesize=landscape(letter), rightMargin=30, leftMargin=30, topMargin=30, bottomMargin=30)
    elements = []
    
    styles = getSampleStyleSheet()
    bundled_fonts = os.path.join(os.path.dirname(os.path.abspath(__file__)), "fonts")
    font_candidates = [
        (os.path.join(bundled_fonts, "NotoSans-Regular.ttf"), os.path.join(bundled_fonts, "NotoSans-Bold.ttf")),
        (r"C:\Windows\Fonts\arial.ttf", r"C:\Windows\Fonts\arialbd.ttf"),
        (r"C:\Windows\Fonts\calibri.ttf", r"C:\Windows\Fonts\calibrib.ttf"),
        (r"C:\Windows\Fonts\segoeui.ttf", r"C:\Windows\Fonts\segoeuib.ttf"),
        (r"C:\Windows\Fonts\tahoma.ttf", r"C:\Windows\Fonts\tahomabd.ttf"),
        ("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf", "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf"),
    ]
    regular_font, bold_font = "Helvetica", "Helvetica-Bold"
    unicode_font_found = False
    for regular_path, bold_path in font_candidates:
        if os.path.exists(regular_path) and os.path.exists(bold_path):
            pdfmetrics.registerFont(TTFont("SchoolUnicode", regular_path))
            pdfmetrics.registerFont(TTFont("SchoolUnicode-Bold", bold_path))
            pdfmetrics.registerFontFamily(
                "SchoolUnicode",
                normal="SchoolUnicode",
                bold="SchoolUnicode-Bold",
                italic="SchoolUnicode",
                boldItalic="SchoolUnicode-Bold",
            )
            regular_font, bold_font = "SchoolUnicode", "SchoolUnicode-Bold"
            unicode_font_found = True
            break
    if not unicode_font_found:
        raise RuntimeError("Türkçe karakter destekli yazı tipi bulunamadı. Uygulamayla birlikte fonts/NotoSans-Regular.ttf ve fonts/NotoSans-Bold.ttf dosyalarını yükleyin.")
    title_style = ParagraphStyle('TitleStyle', parent=styles['Heading1'], fontName=bold_font, fontSize=14, alignment=1)
    cell_style = ParagraphStyle('CellStyle', parent=styles['Normal'], fontName=regular_font, fontSize=9)
    holiday_style = ParagraphStyle('HolidayStyle', parent=cell_style, fontName=bold_font, alignment=1)
    right_style = ParagraphStyle('RightStyle', parent=cell_style, alignment=2)
    header_style = ParagraphStyle('HeaderStyle', parent=styles['Normal'], fontName=bold_font, fontSize=10, textColor=colors.whitesmoke, alignment=1)

    def safe_text(txt):
        return html.escape(str(txt), quote=False).replace("\n", "<br/>")

    elements.append(Paragraph(safe_text(school_name), title_style))
    elements.append(Paragraph(safe_text(f"{hafta_baslik} NÖBET ÇİZELGESİ"), title_style))
    elements.append(Spacer(1, 10))

    table_data = [[
        Paragraph("NÖBET GÜNÜ", header_style),
        Paragraph("BAHÇE", header_style),
        Paragraph("SINIF VE KORİDORLAR", header_style),
        Paragraph("ANASINIFI KAPI", header_style),
        Paragraph("EK BİNA", header_style),
        Paragraph("MÜDÜR YRD", header_style)
    ]]

    gunler = ["PAZARTESİ", "SALI", "ÇARŞAMBA", "PERŞEMBE", "CUMA"]
    holiday_rows = []
    for idx, gun in enumerate(gunler):
        gun_tarihi = start_date + datetime.timedelta(days=idx)
        tatil_aciklama = ""
        if not holidays_df.empty and "Tarih" in holidays_df.columns:
            match_tatil = is_holiday(holidays_df, gun_tarihi)
            if not match_tatil.empty:
                tatil_aciklama = match_tatil["Tatil Açıklaması"].values[0]

        gun_df = df[df["Gün"] == gun]
        def get_section_text(section_name):
            if tatil_aciklama:
                return safe_text(f"*** TATİL ({tatil_aciklama}) ***" if section_name == "BAHÇE" else "")
            if locations_df is None or locations_df.empty or "Excel Bölümü" not in locations_df.columns:
                return ""
            section_locations = locations_df[
                locations_df["Excel Bölümü"].astype(str).map(search_normalize) == search_normalize(section_name)
            ]
            parts = []
            for _, location_row in section_locations.iterrows():
                location = str(location_row.get("Nöbet Yeri / Bölüm", "")).strip()
                if not location:
                    continue
                names = gun_df[gun_df["Bölüm/Yer"].astype(str) == location]["Öğretmen"].astype(str).tolist()
                names = [name.split(" (")[0] for name in names]
                if not names:
                    continue
                show_title = location_row.get("Excel'de Yer Başlığını Göster", True)
                if pd.isna(show_title):
                    show_title = True
                if bool(show_title):
                    parts.append(f"<b>{safe_text(location)}:</b> {safe_text(names[0])}" + "".join(f"<br/>{safe_text(name)}" for name in names[1:]))
                else:
                    parts.append("<br/>".join(safe_text(name) for name in names))
            return "<br/>".join(parts)

        sinif_text = get_section_text("SINIF VE KORİDORLAR")
        ek_text = get_section_text("EK BİNA")

        assistants = my_listesi.get(gun, []) if isinstance(my_listesi, dict) else my_listesi
        my_str = "<br/>".join(safe_text(name) for name in assistants)
        if tatil_aciklama:
            holiday_rows.append(len(table_data))
            table_data.append([
                Paragraph(f"<b>{safe_text(gun)}</b><br/>({gun_tarihi.strftime('%d.%m.%Y')})", cell_style),
                Paragraph(f"*** TATİL ({safe_text(tatil_aciklama)}) ***", holiday_style),
                "", "", "", ""
            ])
        else:
            table_data.append([
                Paragraph(f"<b>{safe_text(gun)}</b><br/>({gun_tarihi.strftime('%d.%m.%Y')})", cell_style),
                Paragraph(get_section_text('BAHÇE'), cell_style),
                Paragraph(sinif_text, cell_style),
                Paragraph(get_section_text('ANASINIFI KAPI'), cell_style),
                Paragraph(ek_text, cell_style),
                Paragraph(my_str, cell_style)
            ])

    t = Table(table_data, colWidths=[90, 120, 150, 120, 120, 100])
    t.setStyle(TableStyle([
        ('BACKGROUND', (0,0), (-1,0), colors.HexColor('#4F81BD')),
        ('ALIGN', (0,0), (-1,-1), 'CENTER'),
        ('VALIGN', (0,0), (-1,-1), 'MIDDLE'),
        ('GRID', (0,0), (-1,-1), 0.5, colors.black),
        ('TOPPADDING', (0,0), (-1,-1), 6),
        ('BOTTOMPADDING', (0,0), (-1,-1), 6),
    ]))
    for row_index in holiday_rows:
        t.setStyle(TableStyle([
            ('SPAN', (1, row_index), (-1, row_index)),
            ('ALIGN', (1, row_index), (-1, row_index), 'CENTER'),
            ('VALIGN', (1, row_index), (-1, row_index), 'MIDDLE'),
        ]))
    
    elements.append(t)
    elements.append(Spacer(1, 15))
    elements.append(Paragraph(safe_text(note_text), cell_style))
    elements.append(Spacer(1, 10))
    elements.append(Paragraph(f"<b>{safe_text(principal_name)}</b>", right_style))
    elements.append(Paragraph("OKUL MÜDÜRÜ", right_style))

    doc.build(elements)
    pdf_buffer.seek(0)
    return pdf_buffer


def create_schedule_image(df, hafta_baslik, my_listesi, start_date, school_name, principal_name, note_text, holidays_df, locations_df, sections_df):
    section_headers = sections_df["Excel Başlığı"].astype(str).tolist() if sections_df is not None and "Excel Başlığı" in sections_df else ["BAHÇE", "SINIF VE KORİDORLAR", "ANASINIFI KAPI", "EK BİNA"]
    if not section_headers:
        section_headers = ["BAHÇE", "SINIF VE KORİDORLAR", "ANASINIFI KAPI", "EK BİNA"]
    columns = ["NÖBET GÜNÜ", *section_headers, "MÜDÜR YRD"]
    width = 2600
    margin, title_height = 60, 180
    table_width = width - margin * 2
    widths = [250] + [int((table_width - 250 - 250) / len(section_headers))] * len(section_headers) + [250]
    widths[1] += table_width - sum(widths)
    bundled_fonts = os.path.join(os.path.dirname(os.path.abspath(__file__)), "fonts")
    font_paths = [os.path.join(bundled_fonts, "NotoSans-Regular.ttf"), r"C:\Windows\Fonts\arial.ttf", r"C:\Windows\Fonts\calibri.ttf", r"/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"]
    bold_paths = [os.path.join(bundled_fonts, "NotoSans-Bold.ttf"), r"C:\Windows\Fonts\arialbd.ttf", r"C:\Windows\Fonts\calibrib.ttf", r"/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf"]
    regular_path = next((path for path in font_paths if os.path.exists(path)), None)
    bold_path = next((path for path in bold_paths if os.path.exists(path)), regular_path)
    if not regular_path:
        raise RuntimeError("PNG oluşturmak için Unicode destekli yazı tipi bulunamadı. Uygulamayla birlikte fonts/NotoSans-Regular.ttf ve fonts/NotoSans-Bold.ttf dosyalarını yükleyin.")
    title_font = ImageFont.truetype(bold_path, 42)
    header_font = ImageFont.truetype(bold_path, 28)
    body_font = ImageFont.truetype(regular_path, 25)
    bold_body_font = ImageFont.truetype(bold_path, 25)
    day_font = ImageFont.truetype(bold_path, 25)
    measure_draw = ImageDraw.Draw(Image.new("RGB", (1, 1), "white"))

    def wrap_to_width(text, font, max_width):
        output = []
        source_lines = [line.strip() for line in str(text).splitlines() if line.strip()]
        for source_line in source_lines or [""]:
            words = source_line.split()
            current = ""
            for word in words:
                candidate = f"{current} {word}".strip()
                if current and measure_draw.textbbox((0, 0), candidate, font=font)[2] > max_width:
                    output.append(current)
                    current = word
                else:
                    current = candidate
                if measure_draw.textbbox((0, 0), current, font=font)[2] > max_width:
                    fragment = ""
                    for character in current:
                        if fragment and measure_draw.textbbox((0, 0), fragment + character, font=font)[2] > max_width:
                            output.append(fragment)
                            fragment = character
                        else:
                            fragment += character
                    current = fragment
            output.append(current)
        return output

    location_info = {}
    for order, (_, loc_row) in enumerate(locations_df.iterrows()):
        loc = str(loc_row.get("Nöbet Yeri / Bölüm", "")).strip()
        if not loc:
            continue
        section = str(loc_row.get("Excel Bölümü", "")).strip()
        if section not in section_headers:
            section = guess_excel_section(loc, section_headers)
        show_title_value = loc_row.get("Excel'de Yer Başlığını Göster", True)
        show_title = True if pd.isna(show_title_value) else bool(show_title_value)
        location_info[loc] = (section, order, show_title)

    holidays = normalized_holidays(holidays_df)
    days = ["PAZARTESİ", "SALI", "ÇARŞAMBA", "PERŞEMBE", "CUMA"]
    daily_values = []
    for day_idx, day in enumerate(days):
        day_date = start_date + datetime.timedelta(days=day_idx)
        holiday_rows = holidays[holidays["Tarih"] == day_date] if not holidays.empty else pd.DataFrame()
        values = [f"{day}\n({day_date.strftime('%d.%m.%Y')})"]
        row_df = df[df["Gün"] == day]
        for section in section_headers:
            if not holiday_rows.empty:
                values.append(f"*** TATİL ({holiday_rows.iloc[0]['Tatil Açıklaması']}) ***" if section == section_headers[0] else "")
                continue
            content = []
            for place, (place_section, _, show_title) in sorted(location_info.items(), key=lambda item: item[1][1]):
                if search_normalize(place_section) != search_normalize(section):
                    continue
                teachers = row_df[row_df["Bölüm/Yer"].astype(str) == place]["Öğretmen"].astype(str).tolist()
                teachers = [name.split(" (")[0] for name in teachers]
                if teachers:
                    content.append((f"{place}: {teachers[0]}\n" + "\n".join(teachers[1:])) if show_title else "\n".join(teachers))
            values.append("\n".join(content))
        assistants = my_listesi.get(day, []) if isinstance(my_listesi, dict) else my_listesi
        values.append("\n".join(assistants))
        daily_values.append(values)

    header_line_height = measure_draw.textbbox((0, 0), "Ay", font=header_font)[3] + 8
    header_height = max(100, max(len(wrap_to_width(label, header_font, widths[idx] - 24)) for idx, label in enumerate(columns)) * header_line_height + 24)
    body_line_height = measure_draw.textbbox((0, 0), "Ay", font=body_font)[3] + 2
    row_heights = []
    for values in daily_values:
        is_holiday_row = bool(values[1].startswith("*** TATİL"))
        line_count = max(
            len(wrap_to_width(
                value,
                day_font if col_idx == 0 else (bold_body_font if is_holiday_row and col_idx == 1 else body_font),
                (sum(widths[1:-1]) - 24) if is_holiday_row and col_idx == 1 else widths[col_idx] - 24,
            ))
            for col_idx, value in enumerate(values)
        )
        row_heights.append(max(150, line_count * body_line_height + 28))
    note_lines = wrap_to_width(note_text, body_font, table_width)
    footer_height = max(150, len(note_lines) * body_line_height + 110)
    height = title_height + header_height + sum(row_heights) + footer_height
    image = Image.new("RGB", (width, height), "white")
    draw = ImageDraw.Draw(image)
    draw.text((width // 2, 30), str(school_name), fill="#1f2937", font=title_font, anchor="mt")
    draw.text((width // 2, 95), f"{hafta_baslik} NÖBET ÇİZELGESİ", fill="#1f2937", font=header_font, anchor="mt")
    x_positions = [margin]
    for col_width in widths:
        x_positions.append(x_positions[-1] + col_width)
    table_top = title_height
    for col_idx, heading in enumerate(columns):
        x0, x1 = x_positions[col_idx], x_positions[col_idx + 1]
        draw.rectangle((x0, table_top, x1, table_top + header_height), fill="#4F81BD", outline="#263238", width=2)
        lines = wrap_to_width(heading, header_font, x1 - x0 - 24)
        y = table_top + max(12, (header_height - len(lines) * header_line_height) // 2)
        for line in lines:
            draw.text(((x0 + x1) // 2, y), line, fill="white", font=header_font, anchor="mt")
            y += header_line_height

    top = table_top + header_height
    for day_idx, values in enumerate(daily_values):
        row_height = row_heights[day_idx]
        is_holiday_row = bool(values[1].startswith("*** TATİL"))
        for col_idx, value in enumerate(values):
            x0, x1 = x_positions[col_idx], x_positions[col_idx + 1]
            draw.rectangle((x0, top, x1, top + row_height), fill="white", outline="#374151", width=2)
            if is_holiday_row and 1 <= col_idx < len(columns) - 1:
                continue
            lines = wrap_to_width(value, day_font if col_idx == 0 else body_font, x1 - x0 - 24)
            y = top + 12
            for line in lines:
                matched_place = next((
                    place for place, (_, _, show_title) in location_info.items()
                    if col_idx > 0 and show_title and line.startswith(f"{place}:")
                ), None)
                if col_idx == 0:
                    draw.text((x0 + 12, y), line, fill="#111827", font=day_font)
                elif matched_place is not None:
                    bold_label = f"{matched_place}:"
                    rest = line[len(bold_label):]
                    draw.text((x0 + 12, y), bold_label, fill="#111827", font=bold_body_font)
                    label_width = draw.textbbox((0, 0), bold_label, font=bold_body_font)[2]
                    draw.text((x0 + 12 + label_width, y), rest, fill="#111827", font=body_font)
                else:
                    draw.text((x0 + 12, y), line, fill="#111827", font=body_font)
                y += body_line_height
        if is_holiday_row:
            merge_left, merge_right = x_positions[1], x_positions[-2]
            draw.rectangle((merge_left, top, merge_right, top + row_height), fill="white", outline="#374151", width=2)
            holiday_text = values[1]
            lines = wrap_to_width(holiday_text, bold_body_font, merge_right - merge_left - 24)
            text_height = len(lines) * body_line_height
            y = top + max(12, (row_height - text_height) // 2)
            for line in lines:
                draw.text(((merge_left + merge_right) // 2, y), line, fill="#111827", font=bold_body_font, anchor="mt")
                y += body_line_height
        top += row_height

    footer_y = top + 20
    note_y = footer_y
    for line in note_lines:
        draw.text((margin, note_y), line, fill="#111827", font=body_font)
        note_y += body_line_height
    footer_y = max(footer_y + 45, note_y + 15)
    draw.text((width - margin, footer_y), str(principal_name), fill="#111827", font=body_font, anchor="rt")
    draw.text((width - margin, footer_y + 40), "OKUL MÜDÜRÜ", fill="#111827", font=body_font, anchor="rt")
    output = io.BytesIO()
    image.save(output, format="PNG")
    output.seek(0)
    return output


# ================= 1. SEKME: NÖBET LİSTESİ OLUŞTUR =================
if main_menu == "📅 Nöbet Listesi Oluştur":
    with st.container(border=True):
        st.header("Haftalık Nöbet Çizelgesi ve Dağıtım Sihirbazı")

        def distribute_deputies(start_date, daily_counts, deputy_names, saved_deputy_history, active_days=None):
            days = WEEKDAYS
            active_days = set(days if active_days is None else active_days)
            names = list(dict.fromkeys(str(name).strip() for name in deputy_names if str(name).strip()))
            if not names:
                return {day: [] for day in days}, False
            prior_start = start_date - datetime.timedelta(days=7)
            prior_entry = None
            for entry in saved_deputy_history.values():
                try:
                    entry_start = datetime.date.fromisoformat(entry.get("start_date", ""))
                except (TypeError, ValueError):
                    continue
                if entry_start == prior_start:
                    prior_entry = entry
                    break
            pointer = 0
            if prior_entry:
                prior_assignments = prior_entry.get("assignments", {})
                last_prior_duty = next((prior_assignments.get(day, []) for day in reversed(days) if prior_assignments.get(day)), [])
                if last_prior_duty:
                    pointer = (names.index(last_prior_duty[-1]) + 1) % len(names) if last_prior_duty[-1] in names else 0
            assignments = {}
            previous_day = set()
            consecutive_fallback = False
            for day in days:
                if day not in active_days:
                    assignments[day] = []
                    continue
                requested = max(0, min(int(daily_counts.get(day, 1)), len(names)))
                rotated = names[pointer:] + names[:pointer]
                available = [name for name in rotated if name not in previous_day]
                chosen = available[:requested]
                if len(chosen) < requested:
                    consecutive_fallback = True
                    chosen.extend(name for name in rotated if name not in chosen and len(chosen) < requested)
                assignments[day] = chosen
                previous_day = set(chosen)
                if names:
                    pointer = (pointer + max(requested, 1)) % len(names)
            return assignments, consecutive_fallback
    
        # Eski veya oluşturulmuş kayıtları aynı ekrandan yeniden görüntüleyebilme.
        archive_frames = {}
        archive_frames.update({
            str(name): frame.copy() if isinstance(frame, pd.DataFrame) else pd.DataFrame(frame)
            for name, frame in st.session_state.saved_schedules.items()
        })
        if not st.session_state.history.empty and "Tarih/Hafta" in st.session_state.history.columns:
            for name, frame in st.session_state.history.groupby("Tarih/Hafta", dropna=True):
                name = str(name)
                if name not in archive_frames or archive_frames[name].empty:
                    archive_frames[name] = frame.copy()
        archive_labels = []
        archive_name_by_label = {}
        archive_reference_dates = []
        for frame in archive_frames.values():
            known = pd.to_datetime(frame.get("Tarih", pd.Series(dtype=object)), errors="coerce").dropna()
            if not known.empty:
                archive_reference_dates.append(known.min().date())
        for name, frame in archive_frames.items():
            dates = pd.to_datetime(frame.get("Tarih", pd.Series(dtype=object)), errors="coerce").dropna()
            date_value = dates.min() if not dates.empty else pd.NaT
            if pd.isna(date_value):
                inferred_start = infer_week_start_from_name(name, archive_reference_dates)
                if inferred_start is not None:
                    date_value = pd.Timestamp(inferred_start)
            date_label = date_value.strftime("%d.%m.%Y") if not pd.isna(date_value) else "tarih yok"
            label = f"{date_label} · {name}"
            archive_labels.append((date_value if not pd.isna(date_value) else pd.Timestamp.min, label))
            archive_name_by_label[label] = name
        archive_labels.sort(key=lambda item: item[0], reverse=True)
        archive_options = [label for _, label in archive_labels]
        current_label = st.session_state.get("schedule_archive_selection", "")
        if current_label not in archive_options:
            current_label = ""
        archive_preview_selected = bool(current_label)
        selected_name = archive_name_by_label.get(current_label)
        selected_frame = archive_frames.get(selected_name) if selected_name else None
        if selected_frame is not None and not selected_frame.empty:
            st.session_state.current_schedule = selected_frame.copy()

        with st.container(border=True):
            st.markdown("#### Yeni haftalık çizelge")
            col1, col2 = st.columns(2)
            # Program ilk açıldığında içinde bulunulan haftanın Pazartesi'si varsayılan olur.
            default_start_date = st.session_state.get("schedule_start_date", current_week_monday())

            def update_schedule_period_name():
                selected_start = st.session_state.get("schedule_start_date", default_start_date)
                selected_end = selected_start + datetime.timedelta(days=4)
                month_names = {1: "OCAK", 2: "ŞUBAT", 3: "MART", 4: "NİSAN", 5: "MAYIS", 6: "HAZİRAN", 7: "TEMMUZ", 8: "AĞUSTOS", 9: "EYLÜL", 10: "EKİM", 11: "KASIM", 12: "ARALIK"}
                st.session_state["schedule_period_name"] = f"{selected_start.day}-{selected_end.day} {month_names[selected_end.month]}"
                st.session_state["schedule_period_date"] = selected_start

            if "schedule_start_date" not in st.session_state:
                st.session_state["schedule_start_date"] = default_start_date
            if "schedule_period_name" not in st.session_state:
                update_schedule_period_name()
            elif st.session_state.get("schedule_period_date") != st.session_state["schedule_start_date"]:
                update_schedule_period_name()

            with col1:
                baslangic_tarihi = st.date_input(
                    "Haftanın Başlangıç Tarihi (Pazartesi)",
                    key="schedule_start_date",
                    on_change=update_schedule_period_name,
                )
            with col2:
                bitis_tarihi = baslangic_tarihi + datetime.timedelta(days=4)
                hafta_adi = st.text_input("Nöbet Dönem Adı (Otomatik Gelir)", key="schedule_period_name")
            prioritize_double_days = st.checkbox(
                "Öncelikli çift günleri seç",
                key="prioritize_double_days",
                help="Açıkken seçtiğiniz günlerde, uygun olduğu ölçüde çift nöbetler önce değerlendirilir.",
            )
            double_day_priority = []
            if prioritize_double_days:
                if "double_day_priority_order" not in st.session_state:
                    st.session_state.double_day_priority_order = list(st.session_state.get("double_day_priority", []))
                if "double_day_priority_pills" not in st.session_state:
                    st.session_state.double_day_priority_pills = list(st.session_state.double_day_priority_order)

                def update_double_day_priority_order():
                    selected = st.session_state.get("double_day_priority_pills", [])
                    old_order = st.session_state.get("double_day_priority_order", [])
                    st.session_state.double_day_priority_order = [day for day in old_order if day in selected]
                    st.session_state.double_day_priority_order.extend(
                        day for day in selected if day not in old_order
                    )

                selected_double_days = st.pills(
                    "Öncelik sırasına göre günleri seçin",
                    options=WEEKDAYS,
                    selection_mode="multi",
                    key="double_day_priority_pills",
                    on_change=update_double_day_priority_order,
                    help="Günlere tıklama sıranız, çift nöbet önceliğidir.",
                )
                double_day_priority = [
                    day for day in st.session_state.double_day_priority_order if day in selected_double_days
                ]
                if double_day_priority:
                    st.caption("Öncelik sırası: " + " → ".join(double_day_priority))
            generate_clicked = st.button(
                "🎲 Akıllı Kurallı Dağıtımla Çizelgeyi Oluştur",
                type="primary", use_container_width=True,
            )

            if archive_options:
                with st.expander("Önceki çizelgeyi görüntüle", expanded=False):
                    archive_choice = st.selectbox(
                        "Kayıtlı çizelgeler (en yeni tarih üstte)", [""] + archive_options,
                        index=( [""] + archive_options).index(current_label) if current_label else 0,
                        key="schedule_archive_selection",
                        format_func=lambda value: "Bir eski çizelge seçin" if value == "" else value,
                    )
                    archive_preview_selected = bool(archive_choice)
                    if archive_choice:
                        selected_name = archive_name_by_label[archive_choice]
                        st.caption(f"Ön izleme: {selected_name}")
    if "overwrite_pending" not in st.session_state:
        st.session_state.overwrite_pending = False
    if "overwrite_week" not in st.session_state:
        st.session_state.overwrite_week = ""

    week_dates = {
        baslangic_tarihi + datetime.timedelta(days=offset)
        for offset in range(5)
    }
    existing_weeks = set()
    for saved_name, saved_frame in st.session_state.saved_schedules.items():
        if str(saved_name).strip().casefold() == hafta_adi.strip().casefold():
            existing_weeks.add(str(saved_name))
            continue
        if isinstance(saved_frame, pd.DataFrame) and "Tarih" in saved_frame.columns:
            saved_dates = pd.to_datetime(saved_frame["Tarih"], errors="coerce").dt.date
            if any(day in week_dates for day in saved_dates.dropna()):
                existing_weeks.add(str(saved_name))
    if not st.session_state.history.empty and {"Tarih/Hafta", "Tarih"}.issubset(st.session_state.history.columns):
        history_dates = pd.to_datetime(st.session_state.history["Tarih"], errors="coerce").dt.date
        matching_history = st.session_state.history[history_dates.isin(week_dates)]
        existing_weeks.update(matching_history["Tarih/Hafta"].dropna().astype(str).tolist())

    if generate_clicked:
        if existing_weeks:
            st.session_state.overwrite_pending = True
            st.session_state.overwrite_week = hafta_adi
        else:
            st.session_state.overwrite_pending = False

    overwrite_confirmed = False
    if st.session_state.overwrite_pending and st.session_state.overwrite_week == hafta_adi:
        st.warning(
            f"{', '.join(sorted(existing_weeks)) or hafta_adi} için kayıtlı bir nöbet listesi var. "
            "Devam ederseniz bu haftanın eski verileri yeni çizelgeyle değiştirilecek."
        )
        confirm_col, cancel_col = st.columns(2)
        with confirm_col:
            overwrite_confirmed = st.button("Evet, üzerine yaz", type="primary", key="confirm_overwrite_schedule")
        with cancel_col:
            if st.button("İptal", key="cancel_overwrite_schedule"):
                st.session_state.overwrite_pending = False
                st.session_state.overwrite_week = ""
                st.rerun()

    if ((generate_clicked and not archive_preview_selected and not existing_weeks) or overwrite_confirmed):
        st.session_state.overwrite_pending = False
        st.session_state.overwrite_week = ""
        teachers_list = st.session_state.teachers_dict_list
        locs_df = st.session_state.locations
        holidays_df = st.session_state.holidays
        
        gunler = ["PAZARTESİ", "SALI", "ÇARŞAMBA", "PERŞEMBE", "CUMA"]
        
        holidays_df = normalized_holidays(holidays_df)
        tatil_gunleri = []
        for idx, g in enumerate(gunler):
            g_tarih = baslangic_tarihi + datetime.timedelta(days=idx)
            if not is_holiday(holidays_df, g_tarih).empty:
                tatil_gunleri.append(g)

        schedule_records = []
        active_gunler = [g for g in gunler if g not in tatil_gunleri]
        
        if not teachers_list:
            st.error("Nöbet dağıtımı yapılamadı: öğretmen listesi boş.")
            st.stop()

        for teacher in teachers_list:
            teacher.setdefault("Sabit Yer", "Yok")
            teacher.setdefault("Hariç Tutulan Bölümler", [])
            teacher.setdefault("İzinli Günler", [])
            teacher.setdefault("Haftada 2 Nöbet İstiyor", False)

        slots = []
        for gun in active_gunler:
            for _, loc_row in locs_df.iterrows():
                bolge = str(loc_row["Nöbet Yeri / Bölüm"]).strip()
                try:
                    raw_capacity = loc_row.get("Gerekli Öğretmen Sayısı", 1)
                    if pd.isna(raw_capacity) or str(raw_capacity).strip() == "":
                        capacity = 1
                    else:
                        numeric_capacity = float(raw_capacity)
                        if not numeric_capacity.is_integer() or numeric_capacity < 0:
                            raise ValueError
                        capacity = int(numeric_capacity)
                except (TypeError, ValueError):
                    st.error(f"'{bolge}' için gerekli öğretmen sayısı geçersiz.")
                    st.stop()
                active_days = loc_row.get("Aktif Günler", WEEKDAYS)
                if not isinstance(active_days, (list, tuple, set)):
                    active_days = []
                if gun in active_days:
                    slots.extend((gun, bolge) for _ in range(capacity))

        teacher_by_name = {t["Ad Soyad"]: t for t in teachers_list}
        teacher_names = list(teacher_by_name)

        leave_frame = normalized_leaves(st.session_state.teacher_leaves)
        leave_lookup = {
            (str(row["Öğretmen"]).strip().casefold(), row["Tarih"])
            for _, row in leave_frame.iterrows()
        }

        def eligible(name, slot):
            info = teacher_by_name[name]
            gun, bolge = slot
            slot_date = baslangic_tarihi + datetime.timedelta(days=gunler.index(gun))
            if (str(name).strip().casefold(), slot_date) in leave_lookup:
                return False  # O tarihte izinli/raporlu: yalnızca o güne nöbet verilmez
            izinler = {str(x).strip().casefold() for x in info["İzinli Günler"]}
            haricler = {str(x).strip().casefold() for x in info["Hariç Tutulan Bölümler"]}
            return (
                gun.casefold() not in izinler
                and bolge.casefold() not in haricler
                and info["Sabit Yer"] in ("Yok", bolge)
            )

        slot_candidates = [
            [name for name in teacher_names if eligible(name, slot)]
            for slot in slots
        ]
        # İzin/rapor yüzünden adayı kalmayan görevler (örn. sabit yerli öğretmen raporlu) çizelgenin
        # tamamını durdurmasın: o görev boş bırakılır ve kullanıcıya bildirilir.
        leave_unfilled = []
        if leave_lookup:
            kept_slots, kept_candidates = [], []
            for slot, candidates in zip(slots, slot_candidates):
                if not candidates:
                    slot_date = baslangic_tarihi + datetime.timedelta(days=gunler.index(slot[0]))
                    on_leave = [
                        n for n in teacher_names
                        if (str(n).strip().casefold(), slot_date) in leave_lookup
                        and teacher_by_name[n]["Sabit Yer"] in ("Yok", slot[1])
                        and slot[1].casefold() not in {str(x).strip().casefold() for x in teacher_by_name[n]["Hariç Tutulan Bölümler"]}
                        and slot[0].casefold() not in {str(x).strip().casefold() for x in teacher_by_name[n]["İzinli Günler"]}
                    ]
                    if on_leave:
                        leave_unfilled.append((slot, on_leave))
                        continue
                kept_slots.append(slot)
                kept_candidates.append(candidates)
            slots, slot_candidates = kept_slots, kept_candidates
        double_day_rank = {
            day: index for index, day in enumerate(double_day_priority)
        } if prioritize_double_days else {}
        assignments = [None] * len(slots)
        counts = {name: 0 for name in teacher_names}
        history = st.session_state.history.copy()
        prior_history = history[~history["Tarih/Hafta"].astype(str).isin(existing_weeks | {hafta_adi})] if "Tarih/Hafta" in history.columns else history
        if "Tarih" in prior_history.columns:
            prior_dates = pd.to_datetime(prior_history["Tarih"], errors="coerce").dt.date
            prior_history = prior_history.loc[~prior_dates.isin(week_dates)]
        # Takvimde "geçen hafta" yerine, arşivde bu haftadan önceki EN SON
        # kayıtlı haftayı bul. Böylece araya tatil girse bile bir önceki
        # dolu haftaya göre kıyaslama yapılır.
        if "Tarih" in history.columns:
            history["_date"] = pd.to_datetime(history["Tarih"], errors="coerce").dt.date
            prior_mask = (
                history["_date"].notna()
                & ~history["_date"].isin(week_dates)
                & (history["_date"] < baslangic_tarihi)
                & (history["Tarih/Hafta"].astype(str) != hafta_adi)
            )
            prior_dated = history[prior_mask]
            if not prior_dated.empty:
                last_week_start = prior_dated["_date"].max() - datetime.timedelta(
                    days=prior_dated["_date"].max().weekday()
                )
                last_week_end = last_week_start + datetime.timedelta(days=4)
                previous_rows = prior_dated[
                    prior_dated["_date"].between(last_week_start, last_week_end)
                ]
            else:
                previous_rows = pd.DataFrame()
        else:
            previous_rows = pd.DataFrame()
        previous_places = {}
        if not previous_rows.empty:
            for _, row in previous_rows.iterrows():
                previous_places.setdefault(row["Öğretmen"], set()).add(str(row["Bölüm/Yer"]).strip().casefold())
        previous_week_double_names = set()
        if not previous_rows.empty and "Öğretmen" in previous_rows.columns:
            previous_week_counts = previous_rows.groupby("Öğretmen").size()
            previous_week_double_names = {
                str(name).casefold()
                for name in previous_week_counts[previous_week_counts > 1].index
            }
        prior_weekly_counts = prior_history.groupby(["Tarih/Hafta", "Öğretmen"]).size() if {"Tarih/Hafta", "Öğretmen"}.issubset(prior_history.columns) else pd.Series(dtype=int)
        historic_double_weeks = prior_weekly_counts[prior_weekly_counts > 1].reset_index().groupby("Öğretmen").size().to_dict() if not prior_weekly_counts.empty else {}
        all_place_counts = {}
        last_place_dates = {}
        rotation_place_order = list(dict.fromkeys(
            str(place).strip() for place in locs_df["Nöbet Yeri / Bölüm"].dropna()
            if str(place).strip()
        ))
        rotation_place_index = {
            place.casefold(): index for index, place in enumerate(rotation_place_order)
        }
        last_place_by_teacher = {}
        if not prior_history.empty and {"Öğretmen", "Bölüm/Yer"}.issubset(prior_history.columns):
            known_place_history = prior_history[prior_history["Bölüm/Yer"].isin(locs_df["Nöbet Yeri / Bölüm"].astype(str))]
            all_place_counts = known_place_history.groupby(["Öğretmen", "Bölüm/Yer"]).size().to_dict()
            if "Tarih" in known_place_history.columns:
                dated_places = known_place_history.assign(
                    _rotation_date=pd.to_datetime(known_place_history["Tarih"], errors="coerce").dt.normalize()
                ).dropna(subset=["_rotation_date"])
                last_place_dates = {
                    (str(name), str(place)): max(day.toordinal() for day in days)
                    for (name, place), days in dated_places.groupby(["Öğretmen", "Bölüm/Yer"])["_rotation_date"]
                }
                earlier_places = dated_places[
                    dated_places["_rotation_date"] < pd.Timestamp(baslangic_tarihi).normalize()
                ]
                for _, history_row in earlier_places.sort_values("_rotation_date", kind="stable").iterrows():
                    last_place_by_teacher[str(history_row["Öğretmen"]).casefold()] = str(history_row["Bölüm/Yer"]).strip()
        any_double_preference = any(bool(info["Haftada 2 Nöbet İstiyor"]) for info in teacher_by_name.values())
        active_day_order = {day: index for index, day in enumerate(active_gunler)}

        def same_week_repeat_allowed(place):
            normalized_place = search_normalize(place)
            return "anasinifi" in normalized_place or "ana sinif" in normalized_place

        solver_result = solve_duty_schedule(
            slots, active_day_order, teacher_names, slot_candidates,
            fixed_place={name: teacher_by_name[name]["Sabit Yer"] for name in teacher_names},
            wants_double={name: bool(teacher_by_name[name]["Haftada 2 Nöbet İstiyor"]) for name in teacher_names},
            previous_places=previous_places,
            previous_double=previous_week_double_names,
            place_counts=all_place_counts,
            double_history=historic_double_weeks,
            last_place_by_teacher=last_place_by_teacher,
            place_order=rotation_place_order,
            double_day_rank=double_day_rank,
            repeat_allowed=same_week_repeat_allowed,
        )
        if not solver_result["ok"]:
            solver_blockers = solver_result.get("blockers") or []
            if solver_blockers:
                st.error(
                    "Nöbet çizelgesi oluşturulamadı. Bu ayarlarla bazı görevler hiçbir şekilde doldurulamıyor:\n\n"
                    + "\n".join(f"- {note}" for note in solver_blockers)
                    + "\n\nİlgili öğretmenlerin izin/hariç tutma/sabit yer ayarlarını gevşetin, "
                      "kontenjanı azaltın veya öğretmen ekleyin."
                )
            else:
                st.error(
                    "Kesin kurallar (aynı gün tek görev, ardışık gün yok, izin, sabit yer, hariç tutma) "
                    "ile çizelge bulunamadı. Özellikle aynı güne denk gelen izinleri ve hariç tutmaları kontrol edin."
                )
            st.stop()
        assignments = solver_result["assignments"]
        counts = solver_result["counts"]
        relaxed_rules = solver_result["relaxed"]
        plan_notes = solver_result["notes"]

        deputy_assignments, _deputy_adjacent_fallback = distribute_deputies(
            baslangic_tarihi,
            {
                day: 0 if day in tatil_gunleri else st.session_state.mudur_yardimcisi_sayilari.get(day, 1)
                for day in gunler
            },
            st.session_state.mudur_yardimcilari,
            st.session_state.mudur_yardimcisi_gecmisi,
            active_gunler,
        )
        st.session_state.mudur_yardimcisi_gecmisi[hafta_adi] = {
            "start_date": baslangic_tarihi.isoformat(),
            "assignments": deputy_assignments,
        }
        ogretmen_haftalik_sayac = dict(counts)
        for (gun, bolge), secilen_ogretmen in zip(slots, assignments):
            day_index = gunler.index(gun)
            schedule_records.append({
                "Tarih/Hafta": hafta_adi,
                "Tarih": baslangic_tarihi + datetime.timedelta(days=day_index),
                "Gün": gun,
                "Bölüm/Yer": bolge,
                "Öğretmen": secilen_ogretmen,
                "Çift Nöbetçi mi": counts[secilen_ogretmen] > 1,
                "Kaynak": "Oluşturulan"
            })
        
        sched_df = pd.DataFrame(schedule_records)
        st.session_state.current_schedule = sched_df
        
        if not st.session_state.history.empty:
            history_dates = pd.to_datetime(st.session_state.history["Tarih"], errors="coerce").dt.date
            replace_rows = st.session_state.history["Tarih/Hafta"].astype(str).isin(existing_weeks | {hafta_adi})
            replace_rows |= history_dates.isin(week_dates)
            st.session_state.history = st.session_state.history.loc[~replace_rows].copy()
        for old_name in existing_weeks:
            if old_name != hafta_adi:
                st.session_state.saved_schedules.pop(old_name, None)
                st.session_state.mudur_yardimcisi_gecmisi.pop(old_name, None)
        
        st.session_state.history = pd.concat([st.session_state.history, sched_df], ignore_index=True)
        st.session_state.saved_schedules[hafta_adi] = sched_df.copy()
        save_app_data()
        st.success(f"✨ '{hafta_adi}' dönemi çizelgesi başarıyla oluşturuldu!")
        relax_lines = []
        if relaxed_rules.get("forced"):
            forced_by_place = {}
            for name, (place, cnt) in relaxed_rules["forced"].items():
                forced_by_place.setdefault(place, []).append(f"{name} ({cnt} nöbet)")
            for place, items in forced_by_place.items():
                relax_lines.append(
                    f"**{place} görevi için zorunlu fazla nöbet:** bu yeri yalnızca sabit yerli/uygun öğretmenler "
                    f"alabildiği için şu öğretmenler haftada birden fazla nöbet tutuyor: "
                    + ", ".join(sorted(items, key=str.casefold))
                    + ". Fazla nöbetler her hafta nöbeti en az olana verilir, böylece dönüşümlü gider."
                )
        if relaxed_rules["prev_double"]:
            if plan_notes["doubles"] > plan_notes["free_for_double"]:
                why = (
                    f"bu hafta {plan_notes['slots']} görev ve {plan_notes['teachers']} öğretmen var; "
                    f"{plan_notes['doubles']} kişinin çift nöbet tutması gerekiyor ama geçen hafta çift nöbet "
                    f"tutmamış uygun öğretmen yalnızca {plan_notes['free_for_double']}. "
                    "Çift nöbet sayısı en az olanlar seçildi"
                )
            else:
                why = "izin, sabit yer ve ardışık gün kurallarıyla birlikte başka çözüm bulunamadı"
            relax_lines.append(
                "**İki hafta üst üste çift nöbet verildi:** "
                + ", ".join(sorted(relaxed_rules["prev_double"], key=str.casefold))
                + f". Neden: {why}."
            )
        if relaxed_rules["prev_place"]:
            prev_by_place = {}
            for name, place in sorted(relaxed_rules["prev_place"], key=lambda x: str(x[0]).casefold()):
                prev_by_place.setdefault(place, []).append(name)
            prev_parts = []
            for place, who in prev_by_place.items():
                info = plan_notes.get("places", {}).get(place)
                why_place = ""
                if info:
                    why_place = (
                        f" — {place} için haftada {info['slots']} görev var, bu yere uygun yalnızca "
                        f"{info['pool']} öğretmen var ve {info['prev_holders']} kişi geçen hafta oradaydı"
                    )
                prev_parts.append(f"{place}{why_place}: " + ", ".join(who))
            relax_lines.append(
                "**Geçen haftaki nöbet yeri tekrar verildi** (en az sayıda kişiye): " + "; ".join(prev_parts) + "."
            )
        if relaxed_rules["same_week_place"]:
            relax_lines.append(
                "**Aynı hafta içinde aynı yere ikinci kez verildi:** "
                + ", ".join(f"{name} ({place})" for name, place in sorted(relaxed_rules["same_week_place"], key=lambda x: str(x[0]).casefold()))
                + ". Neden: sabit yer/hariç tutma/izin nedeniyle bu öğretmenin gidebileceği başka yer yetmedi."
            )
        if relaxed_rules["triple"]:
            relax_lines.append(
                "**Haftada 3 nöbet verildi:** "
                + ", ".join(sorted(relaxed_rules["triple"], key=str.casefold))
                + ". Neden: toplam görev sayısı kişi başı 2 nöbetle karşılanamadı."
            )
        if relax_lines:
            st.warning(
                "Öğretmen sayısı veya ayarlar yetmediği için şu kurallar yalnızca gerektiği kadar esnetildi:\n\n"
                + "\n\n".join(relax_lines)
            )
        else:
            st.info("Tüm kurallar eksiksiz uygulandı (esnetilen kural yok).")
        if leave_unfilled:
            st.warning(
                "İzin/rapor nedeniyle şu nöbet görevlerine uygun başka öğretmen bulunamadı, bu yerler boş bırakıldı: "
                + "; ".join(f"{slot[0]} / {slot[1]} ({', '.join(names)} izinli)" for slot, names in leave_unfilled)
                + ". Bu yerleri doldurmak için başka bir öğretmenin o yerdeki hariç tutma ayarını gevşetebilirsiniz."
            )
        unassigned_eligible = [
            name for name in teacher_names
            if any(name in candidates for candidates in slot_candidates) and counts.get(name, 0) == 0
        ]
        if unassigned_eligible:
            st.warning(
                "Kısıtlar nedeniyle şu uygun öğretmenlere bu hafta görev verilemedi: "
                + ", ".join(unassigned_eligible)
            )

    if st.session_state.current_schedule is not None:
        with st.container(border=True):
            st.subheader("Çizelge Önizlemesi")
        
            preview_df = st.session_state.current_schedule.copy()
            schedule_name_for_export = str(preview_df["Tarih/Hafta"].dropna().iloc[0]) if "Tarih/Hafta" in preview_df and not preview_df["Tarih/Hafta"].dropna().empty else hafta_adi
            schedule_start_for_export = baslangic_tarihi
            if "Tarih" in preview_df.columns:
                preview_df["Tarih"] = pd.to_datetime(preview_df["Tarih"], errors="coerce").dt.date
                preview_dates = pd.to_datetime(preview_df["Tarih"], errors="coerce").dropna()
                if not preview_dates.empty:
                    first_date = preview_dates.min().date()
                    schedule_start_for_export = first_date - datetime.timedelta(days=first_date.weekday())
                else:
                    # Eski içe aktarılmış listelerde tarih yok: hafta adından çıkar (seçili tarihe düşme).
                    inferred_start = infer_week_start_from_name(schedule_name_for_export, archive_reference_dates)
                    if inferred_start is not None:
                        schedule_start_for_export = inferred_start
            current_deputy_assignments = st.session_state.mudur_yardimcisi_gecmisi.get(schedule_name_for_export, {}).get("assignments", {})
            # 3 BUTON YAN YANA SAĞA YASLI HİZALAMA
            col_spacer, col_excel, col_pdf, col_img = st.columns([3, 1, 1, 1], gap="small")
        
            with col_excel:
                xlsx_data = create_custom_excel(
                    st.session_state.current_schedule, schedule_name_for_export,
                    current_deputy_assignments, schedule_start_for_export,
                    st.session_state.school_info["okul_adi"], st.session_state.school_info["mudur_adi"],
                    st.session_state.school_info["not_metni"], st.session_state.holidays,
                    st.session_state.locations, st.session_state.excel_sections,
                    st.session_state.excel_headings
                )
                st.download_button(
                    label="📥 Excel İndir",
                    data=xlsx_data,
                    file_name=f"{schedule_name_for_export}_Nobet_Cizelgesi.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    type="primary",
                    use_container_width=True
                )

            with col_pdf:
                pdf_data = create_pdf(
                    st.session_state.current_schedule, schedule_name_for_export,
                    current_deputy_assignments,
                    st.session_state.school_info["okul_adi"], st.session_state.school_info["mudur_adi"],
                    st.session_state.school_info["not_metni"], schedule_start_for_export, st.session_state.holidays,
                    st.session_state.locations
                )
                st.download_button(
                    label="📄 PDF İndir",
                    data=pdf_data,
                    file_name=f"{schedule_name_for_export}_Nobet_Cizelgesi.pdf",
                    mime="application/pdf",
                    type="secondary",
                    use_container_width=True
                )
            
            with col_img:
                image_data = create_schedule_image(
                    st.session_state.current_schedule, schedule_name_for_export,
                    current_deputy_assignments, schedule_start_for_export,
                    st.session_state.school_info["okul_adi"], st.session_state.school_info["mudur_adi"],
                    st.session_state.school_info["not_metni"], st.session_state.holidays,
                    st.session_state.locations, st.session_state.excel_sections
                )
                st.download_button(
                    label="🖼️ Resim İndir",
                    data=image_data,
                    file_name=f"{schedule_name_for_export}_Nobet_Cizelgesi.png",
                    mime="image/png",
                    type="secondary",
                    use_container_width=True
                )


            st.markdown(
                build_schedule_preview_html(
                    st.session_state.current_schedule, schedule_name_for_export,
                    current_deputy_assignments, schedule_start_for_export,
                    st.session_state.school_info["okul_adi"], st.session_state.school_info["mudur_adi"],
                    st.session_state.school_info["not_metni"], st.session_state.holidays,
                    st.session_state.locations, st.session_state.excel_sections,
                    st.session_state.excel_headings,
                ),
                unsafe_allow_html=True,
            )

            hist_df = st.session_state.history.copy()
            original_teacher_names = preview_df["Öğretmen"].fillna("").astype(str).tolist()
            preview_name_key = f"schedule_preview_names_{search_normalize(schedule_name_for_export)}"
            preview_revision_key = f"schedule_preview_revision_{search_normalize(schedule_name_for_export)}"
            signature_columns = [column for column in ["Tarih", "Gün", "Bölüm/Yer", "Öğretmen"] if column in preview_df.columns]
            preview_signature = hashlib.sha1(
                preview_df[signature_columns].fillna("").astype(str).to_json(orient="records").encode("utf-8")
            ).hexdigest()[:10]
            if st.session_state.get(f"{preview_name_key}_signature") != preview_signature:
                st.session_state[preview_name_key] = list(original_teacher_names)
                st.session_state[f"{preview_name_key}_signature"] = preview_signature
            if preview_revision_key not in st.session_state:
                st.session_state[preview_revision_key] = 0
            editor_revision = st.session_state[preview_revision_key]
            editor_key = f"schedule_preview_teacher_editor_{search_normalize(schedule_name_for_export)}_{preview_signature}_{editor_revision}"
            preview_warning_key = f"schedule_preview_teacher_warning_{search_normalize(schedule_name_for_export)}"

            def persist_preview_teacher_edits():
                widget_state = st.session_state.get(editor_key, {})
                edited_rows = widget_state.get("edited_rows", {}) if isinstance(widget_state, dict) else {}
                stored_names = list(st.session_state.get(preview_name_key, original_teacher_names))
                needs_refresh = False
                registered = {
                    str(teacher.get("Ad Soyad", "")).strip().casefold()
                    for teacher in st.session_state.teachers_dict_list
                }
                rejected = []
                for row_index, changes in edited_rows.items():
                    if isinstance(changes, dict) and "Öğretmen" in changes:
                        row_index = int(row_index)
                        if 0 <= row_index < len(stored_names):
                            typed_name = str(changes["Öğretmen"] or "").strip()
                            upper_name = turkish_upper(typed_name)
                            needs_refresh |= typed_name != upper_name
                            if (upper_name.casefold() != original_teacher_names[row_index].strip().casefold()
                                    and upper_name.casefold() not in registered):
                                rejected.append(upper_name)
                                stored_names[row_index] = original_teacher_names[row_index]
                                needs_refresh = True
                            else:
                                stored_names[row_index] = upper_name
                st.session_state[preview_name_key] = stored_names
                st.session_state[preview_warning_key] = (
                    "Kayıtlı olmayan öğretmen adı: " + ", ".join(sorted(set(rejected)))
                    + ". Eski öğretmen adı geri yüklendi."
                    if rejected else ""
                )
                if needs_refresh:
                    st.session_state[preview_revision_key] += 1

            def make_preview_table(teacher_names):
                edited_assignments = preview_df.copy()
                edited_assignments["Öğretmen"] = teacher_names
                if "Tarih/Hafta" in hist_df.columns:
                    history_without_current = hist_df[hist_df["Tarih/Hafta"].astype(str) != schedule_name_for_export].copy()
                else:
                    history_without_current = hist_df.copy()
                combined = pd.concat([history_without_current, edited_assignments], ignore_index=True, sort=False)
                total_by_teacher = combined.groupby("Öğretmen").size().to_dict() if "Öğretmen" in combined else {}
                double_by_teacher = {}
                if {"Tarih/Hafta", "Öğretmen"}.issubset(combined.columns):
                    weekly = combined.groupby(["Tarih/Hafta", "Öğretmen"]).size()
                    double_by_teacher = weekly[weekly > 1].reset_index().groupby("Öğretmen").size().to_dict()
                current_week_counts = pd.Series(teacher_names).value_counts().to_dict()
                display = edited_assignments.copy()
                display["Toplam Nöbet"] = display["Öğretmen"].map(total_by_teacher).fillna(0).astype(int)
                display["Çift Nöbet"] = display["Öğretmen"].map(double_by_teacher).fillna(0).astype(int)
                display["Çift Nöbet mi"] = display["Öğretmen"].map(lambda name: current_week_counts.get(name, 0) > 1)
                if "Çift Nöbetçi mi" in display.columns:
                    display = display.drop(columns=["Çift Nöbetçi mi"])
                preferred_columns = ["Tarih", "Gün", "Bölüm/Yer", "Öğretmen", "Toplam Nöbet", "Çift Nöbet", "Çift Nöbet mi"]
                return display[[column for column in preferred_columns if column in display.columns]]

            with st.expander("✏️ Öğretmen adlarını düzenle", expanded=bool(st.session_state.get(preview_warning_key))):
                st.caption("Yukarıdaki çizelge kaydedilmiş hâlidir. Bir kişiyi değiştirmek için adı tabloda düzenleyip onaylayın.")
                proposed_teacher_names = list(st.session_state[preview_name_key])
                preview_table = make_preview_table(proposed_teacher_names)
                if st.session_state.get(preview_warning_key):
                    st.warning(st.session_state[preview_warning_key])
                edited_preview = st.data_editor(
                    preview_table,
                    use_container_width=True,
                    hide_index=True,
                    disabled=[column for column in preview_table.columns if column != "Öğretmen"],
                    column_config={
                        "Tarih": st.column_config.DateColumn("Tarih", format="DD.MM.YYYY"),
                        "Öğretmen": st.column_config.TextColumn("Öğretmen", required=True),
                        "Toplam Nöbet": st.column_config.NumberColumn("Toplam Nöbet", format="%d"),
                        "Çift Nöbet": st.column_config.NumberColumn("Çift Nöbet", format="%d"),
                        "Çift Nöbet mi": st.column_config.CheckboxColumn("Çift Nöbet mi"),
                    },
                    key=editor_key,
                    on_change=persist_preview_teacher_edits,
                )
                edited_teacher_names = [turkish_upper(name) for name in edited_preview["Öğretmen"].fillna("").astype(str).tolist()]
                st.session_state[preview_name_key] = edited_teacher_names
                changed_teacher_rows = [
                    index for index, (old_name, new_name) in enumerate(zip(original_teacher_names, edited_teacher_names))
                    if old_name.strip().casefold() != new_name.casefold()
                ]
                confirm_spacer, confirm_button_col = st.columns([5, 2])
                with confirm_button_col:
                    confirm_teacher_changes = st.button(
                        "✅ Öğretmen adı değişikliklerini onayla",
                        key=f"confirm_preview_teacher_names_{search_normalize(schedule_name_for_export)}",
                        disabled=not changed_teacher_rows,
                        use_container_width=True,
                    )
                if confirm_teacher_changes:
                    registered_names = {
                        str(teacher.get("Ad Soyad", "")).strip().casefold(): str(teacher.get("Ad Soyad", "")).strip()
                        for teacher in st.session_state.teachers_dict_list
                    }
                    unknown_names = sorted({edited_teacher_names[index] for index in changed_teacher_rows if edited_teacher_names[index].casefold() not in registered_names})
                    if unknown_names:
                        st.session_state[preview_warning_key] = (
                            "Kayıtlı olmayan öğretmen adı: " + ", ".join(unknown_names)
                            + ". Eski öğretmen adı geri yüklendi."
                        )
                        restored_names = list(edited_teacher_names)
                        for index in changed_teacher_rows:
                            if restored_names[index].casefold() not in registered_names:
                                restored_names[index] = original_teacher_names[index]
                        st.session_state[preview_name_key] = restored_names
                        st.session_state[preview_revision_key] += 1
                        st.rerun()
                    else:
                        updated_schedule = st.session_state.current_schedule.copy()
                        updated_schedule["Öğretmen"] = [registered_names.get(name.casefold(), name) for name in edited_teacher_names]
                        updated_weekly_counts = updated_schedule.groupby("Öğretmen").size()
                        double_names = set(updated_weekly_counts[updated_weekly_counts > 1].index.astype(str))
                        updated_schedule["Çift Nöbetçi mi"] = updated_schedule["Öğretmen"].astype(str).isin(double_names)
                        st.session_state.current_schedule = updated_schedule
                        if schedule_name_for_export in st.session_state.saved_schedules:
                            st.session_state.saved_schedules[schedule_name_for_export] = updated_schedule.copy()

                        history_week_mask = st.session_state.history["Tarih/Hafta"].astype(str) == schedule_name_for_export
                        used_history_indexes = set()
                        for row_index, (_, schedule_row) in enumerate(updated_schedule.iterrows()):
                            old_name = original_teacher_names[row_index]
                            row_dates = pd.to_datetime(st.session_state.history["Tarih"], errors="coerce").dt.date
                            schedule_date = pd.to_datetime(schedule_row.get("Tarih"), errors="coerce")
                            schedule_date = schedule_date.date() if not pd.isna(schedule_date) else None
                            matches = st.session_state.history.index[
                                history_week_mask
                                & (st.session_state.history["Gün"].astype(str) == str(schedule_row.get("Gün", "")))
                                & (st.session_state.history["Bölüm/Yer"].astype(str) == str(schedule_row.get("Bölüm/Yer", "")))
                                & (st.session_state.history["Öğretmen"].astype(str) == old_name)
                                & (row_dates == schedule_date)
                            ]
                            history_index = next((index for index in matches if index not in used_history_indexes), None)
                            if history_index is not None:
                                st.session_state.history.at[history_index, "Öğretmen"] = updated_schedule.iloc[row_index]["Öğretmen"]
                                used_history_indexes.add(history_index)
                        history_week = st.session_state.history.loc[history_week_mask]
                        history_week_counts = history_week.groupby("Öğretmen").size()
                        history_double_names = set(history_week_counts[history_week_counts > 1].index.astype(str))
                        st.session_state.history.loc[history_week.index, "Çift Nöbetçi mi"] = history_week["Öğretmen"].astype(str).isin(history_double_names).values
                        save_app_data()
                        st.success("Öğretmen adı değişiklikleri onaylandı ve nöbet sayıları güncellendi.")
                        st.rerun()




# ================= 2. SEKME: ÖĞRETMEN YÖNETİMİ =================
elif main_menu == "👥 Öğretmen Yönetimi":
    with st.container(border=True):
        st.header("👥 Öğretmen Yönetimi ve Kısıtlar Paneli")
        save_spacer, save_button_col = st.columns([5, 1.6])
        with save_button_col:
            if st.button("💾 Ayarları kaydet", key="save_teacher_settings_top", type="primary", use_container_width=True):
                save_app_data()
                st.success("Öğretmen listesi ve kısıt ayarları kaydedildi.")

        tum_bolgeler = st.session_state.locations["Nöbet Yeri / Bölüm"].tolist()
        yer_listesi = ["Yok"] + tum_bolgeler
        gun_listesi = ["PAZARTESİ", "SALI", "ÇARŞAMBA", "PERŞEMBE", "CUMA"]

        if "_tab2_mesaj" in st.session_state:
            st.success(st.session_state.pop("_tab2_mesaj"))







# Bu kısım öğretmen yönetimi panelinin içinde, ana sekmenizin altında yer almalıdır
        with st.expander("⚡ Toplu Kısıtlama Uygulama Paneli", expanded=True):
            st.markdown("Aşağıdan bir bölüm seçerek belirli bir gruba veya tüm öğretmenlere tek tıkla hariç tutma kısıtı ekleyebilirsiniz.")
            
            col_t1, col_t2 = st.columns(2)
            with col_t1:
                toplu_secilen_bolge = st.selectbox("Kısıtlama Eklenmek İstenecek Bölüm", tum_bolgeler, key="toplu_bolge_secim_input")
            with col_t2:
                toplu_hedef_okul_bolumu = st.selectbox("Hangi Bölümdeki Öğretmenlere Uygulansın?", ["Tüm Öğretmenler"] + tum_bolgeler, key="toplu_hedef_bolum")

            def toplu_kisit_ekle():
                bolge = st.session_state.get("toplu_bolge_secim_input")
                hedef = st.session_state.get("toplu_hedef_bolum", "Tüm Öğretmenler")
                eklenen, zaten_var, sabit_yer = 0, 0, 0
                for t in st.session_state.teachers_dict_list:
                    if hedef != "Tüm Öğretmenler" and t.get("Okul Bölümü", "Yok") != hedef:
                        continue
                    haric = list(t.get("Hariç Tutulan Bölümler", []))
                    if bolge in haric:
                        zaten_var += 1
                        continue
                    if t.get("Sabit Yer", "Yok") == bolge:
                        sabit_yer += 1  # Sabit yeri olan bölüm hariç tutulamaz (çelişki)
                        continue
                    haric.append(bolge)
                    t["Hariç Tutulan Bölümler"] = haric
                    # Öğretmen kartındaki kutunun değeri de güncellenmeli; yoksa eski değer geri yazılır.
                    st.session_state[f"haric_{t.get('Ad Soyad', '')}"] = list(haric)
                    eklenen += 1
                save_app_data()
                mesaj = f"✅ {eklenen} öğretmenin kısıtlarına '{bolge}' eklendi."
                if zaten_var:
                    mesaj += f" {zaten_var} öğretmende zaten vardı."
                if sabit_yer:
                    mesaj += f" {sabit_yer} öğretmenin sabit yeri '{bolge}' olduğu için atlandı."
                st.session_state["_tab2_mesaj"] = mesaj

            def toplu_kisit_temizle():
                for t in st.session_state.teachers_dict_list:
                    t["Hariç Tutulan Bölümler"] = []
                    st.session_state[f"haric_{t.get('Ad Soyad', '')}"] = []
                save_app_data()
                st.session_state["_tab2_mesaj"] = "✅ Tüm öğretmenlerin hariç tutulan bölümleri temizlendi!"

            b_col1, b_col2 = st.columns(2)
            with b_col1:
                st.button("➕ Seçilen Gruba Kısıtlama Ekle", key="btn_toplu_grup_ekle",
                          use_container_width=True, on_click=toplu_kisit_ekle)
            with b_col2:
                st.button("🧹 Tüm Kısıtları Temizle", key="btn_toplu_temizle_yeni",
                          use_container_width=True, on_click=toplu_kisit_temizle)

        st.markdown("---")

        with st.expander("➕ Yeni Öğretmen Ekle"):
            col_y1, col_y2 = st.columns([4, 1])
            with col_y1:
                yeni_ogretmen_adi = st.text_input("Öğretmen Adı Soyadı", key="yeni_ogretmen_input", label_visibility="collapsed", placeholder="Öğretmen Adı Soyadı")
            with col_y2:
                if st.button("Ekle", key="btn_ogretmen_ekle", use_container_width=True):
                    if yeni_ogretmen_adi and yeni_ogretmen_adi.strip():
                        yeni_isim = yeni_ogretmen_adi.strip().upper()
                        mevcut_isimler = [t["Ad Soyad"] for t in st.session_state.teachers_dict_list]
                        if yeni_isim not in mevcut_isimler:
                            yeni_liste = list(st.session_state.teachers_dict_list)
                            yeni_liste.append({
                                "Ad Soyad": yeni_isim,
                                "Sabit Yer": "Yok",
                                "Hariç Tutulan Bölümler": [],
                                "İzinli Günler": [],
                                "Haftada 2 Nöbet İstiyor": False
                            })
                            st.session_state.teachers_dict_list = yeni_liste
                            st.session_state["_tab2_mesaj"] = f"✅ {yeni_isim} başarıyla eklendi!"
                            save_app_data()
                            st.rerun()
                        else:
                            st.warning(f"{yeni_isim} zaten listede var.")

        with st.expander("➕ Toplu öğretmen ekle"):
            bulk_teacher_text = st.text_area(
                "İsimleri satır satır veya virgülle ayırarak yazın",
                key="bulk_teacher_names",
                placeholder="ÖRNEK ÖĞRETMEN\nDİĞER ÖĞRETMEN"
            )
            if st.button("Toplu eklemeyi uygula", key="bulk_teacher_add", use_container_width=True):
                raw_names = re.split(r"[\n,;]+", bulk_teacher_text)
                existing_names = {str(t.get("Ad Soyad", "")).strip().casefold() for t in st.session_state.teachers_dict_list}
                added_names = []
                for raw_name in raw_names:
                    name = raw_name.strip().upper()
                    if name and name.casefold() not in existing_names:
                        st.session_state.teachers_dict_list.append({
                            "Ad Soyad": name,
                            "Sabit Yer": "Yok",
                            "Hariç Tutulan Bölümler": [],
                            "İzinli Günler": [],
                            "Haftada 2 Nöbet İstiyor": False,
                        })
                        existing_names.add(name.casefold())
                        added_names.append(name)
                save_app_data()
                st.success(f"{len(added_names)} öğretmen eklendi.")
                st.rerun()

        if "confirm_delete_all_teachers" not in st.session_state:
            st.session_state.confirm_delete_all_teachers = False
        if st.button("🗑️ Tüm öğretmenleri sil", key="delete_all_teachers_start", use_container_width=True):
            st.session_state.confirm_delete_all_teachers = True
        if st.session_state.confirm_delete_all_teachers:
            st.warning("Tüm öğretmenler listesinden silinecek. Bu işlem geri alınamaz.")
            del_col, keep_col = st.columns(2)
            with del_col:
                if st.button("Evet, tümünü sil", key="delete_all_teachers_confirm", type="primary", use_container_width=True):
                    for teacher in st.session_state.teachers_dict_list:
                        teacher_name = teacher.get("Ad Soyad", "")
                        for prefix in ("sabit_", "haric_", "izin_", "cift_"):
                            st.session_state.pop(f"{prefix}{teacher_name}", None)
                    st.session_state.teachers_dict_list = []
                    st.session_state.confirm_delete_all_teachers = False
                    save_app_data()
                    st.rerun()
            with keep_col:
                if st.button("İptal", key="delete_all_teachers_cancel", use_container_width=True):
                    st.session_state.confirm_delete_all_teachers = False
                    st.rerun()

        st.markdown("---")
        st.subheader("📋 Öğretmen Listesi ve Kısıt Ayarları")
        st.caption("Nöbet sayaçları arşivdeki çizelgelere göre hesaplanır. Listeyi ada veya nöbet sayılarına göre sıralayabilirsiniz.")

        sort_mode = st.selectbox(
            "Öğretmenleri sırala",
            ["Ada göre (A-Z)", "Bölüme (Kat) göre grupla ve sırala (A-Z)","Toplam nöbet sayısına göre (çoktan aza)", "Çift nöbet sayısına göre (çoktan aza)"],
            key="teacher_sort_mode"
        )

        silinecek_indexler = []
        degisiklik_var = False

        mevcut_liste = st.session_state.teachers_dict_list

        hist_for_counts = st.session_state.history
        count_col, btn_col = st.columns([3, 2], vertical_alignment="center")
        with count_col:
            st.markdown(
                f"<div class='teacher-count-card'><span>Toplam öğretmen sayısı</span>"
                f"<strong>{len(mevcut_liste)}</strong><small>öğretmen kayıtlı</small></div>",
                unsafe_allow_html=True,
            )
        ex_col1, ex_col2 = st.columns(2)
        with ex_col1:
            excel_by_name = generate_teacher_restrictions_excel(mevcut_liste, tum_bolgeler, group_by_section=False)
            st.download_button("📊 Ada Göre Excel Listesi İndir", data=excel_by_name, file_name="Ogretmen_Kisit_Listesi_AdaGore.xlsx", use_container_width=True)
        with ex_col2:
            excel_by_section = generate_teacher_restrictions_excel(mevcut_liste, tum_bolgeler, group_by_section=True)
            st.download_button("📂 Bölüme Göre Gruplu Excel İndir", data=excel_by_section, file_name="Ogretmen_Kisit_Listesi_BolumGore.xlsx", use_container_width=True)
        total_duty_counts = {}
        double_duty_counts = {}
        if not hist_for_counts.empty and "Öğretmen" in hist_for_counts.columns:
            total_duty_counts = hist_for_counts.groupby("Öğretmen").size().to_dict()
            if "Tarih/Hafta" in hist_for_counts.columns:
                double_weeks = hist_for_counts.groupby(["Tarih/Hafta", "Öğretmen"]).size()
                double_duty_counts = double_weeks[double_weeks > 1].reset_index().groupby("Öğretmen").size().to_dict()

        indexed_teachers = list(enumerate(mevcut_liste))
        
        # Eski kayıtlarda "Okul Bölümü" eksikse çökmemesi için varsayılan değer atıyoruz
        for idx, t_data in indexed_teachers:
            t_data.setdefault("Okul Bölümü", "Yok")

        if sort_mode == "Toplam nöbet sayısına göre (çoktan aza)":
            indexed_teachers.sort(key=lambda pair: (-total_duty_counts.get(pair[1]["Ad Soyad"], 0), pair[1]["Ad Soyad"].casefold()))
        elif sort_mode == "Çift nöbet sayısına göre (çoktan aza)":
            indexed_teachers.sort(key=lambda pair: (-double_duty_counts.get(pair[1]["Ad Soyad"], 0), pair[1]["Ad Soyad"].casefold()))
        elif sort_mode == "Bölüme (Kat) göre grupla ve sırala (A-Z)":
            # Önce okul bölümüne (kata), sonra ada göre sıralar
            indexed_teachers.sort(key=lambda pair: (str(pair[1].get("Okul Bölümü", "Yok")).casefold(), pair[1]["Ad Soyad"].casefold()))
        else:
            # "Ada göre (A-Z)" seçildiğinde çalışır
            indexed_teachers.sort(key=lambda pair: pair[1]["Ad Soyad"].casefold())

        for idx, t_data in indexed_teachers:
            t_data.setdefault("Sabit Yer", "Yok")
            t_data.setdefault("Okul Bölümü", "Yok")
            t_data.setdefault("Hariç Tutulan Bölümler", [])
            t_data.setdefault("İzinli Günler", [])
            t_data.setdefault("Haftada 2 Nöbet İstiyor", False)
            teacher_name = t_data["Ad Soyad"]
            okul_bolumu = t_data.get("Okul Bölümü", "Yok")
            total_duties = total_duty_counts.get(teacher_name, 0)
            double_weeks_count = double_duty_counts.get(teacher_name, 0)
            with st.expander(f"{teacher_name}  · Sınıfının Olduğu Kat: {okul_bolumu}  · Toplam nöbet: {total_duties}  ·  Çift nöbet haftası: {double_weeks_count}"):
                st.caption("Bir haftadaki çift nöbet, sayaçta bir hafta olarak sayılır.")
# === YENİ EKLENECEK KISIM: Okul Bölümü / Kat Seçimi ===
                t_data.setdefault("Okul Bölümü", "Yok")
                curr_bolum = t_data["Okul Bölümü"]
                # yer_listesi içinde "Yok" ve tum_bolgeler olduğunu varsayıyoruz
                bolum_secenekleri = ["Yok"] + tum_bolgeler 
                bolum_idx = bolum_secenekleri.index(curr_bolum) if curr_bolum in bolum_secenekleri else 0
                
                yeni_okul_bolumu = st.selectbox(
                    "Sınıfın Bulunduğu Okul Bölümü / Kat", 
                    bolum_secenekleri, 
                    index=bolum_idx,
                    key=f"okul_bolumu_{teacher_name}"
                )
                if yeni_okul_bolumu != t_data["Okul Bölümü"]:
                    t_data["Okul Bölümü"] = yeni_okul_bolumu
                    degisiklik_var = True
                # ====================================================



                curr_sabit = t_data["Sabit Yer"]
                sabit_idx = yer_listesi.index(curr_sabit) if curr_sabit in yer_listesi else 0
                yeni_sabit = st.selectbox(
                    "Sabit nöbet yeri", yer_listesi, index=sabit_idx,
                    key=f"sabit_{teacher_name}"
                )
                if yeni_sabit != t_data["Sabit Yer"]:
                    t_data["Sabit Yer"] = yeni_sabit
                    degisiklik_var = True

                haric_key = f"haric_{teacher_name}"
                if haric_key not in st.session_state:
                    st.session_state[haric_key] = [h for h in t_data["Hariç Tutulan Bölümler"] if h in tum_bolgeler]
                else:
                    gecerli_haric = [h for h in st.session_state[haric_key] if h in tum_bolgeler]
                    if gecerli_haric != st.session_state[haric_key]:
                        st.session_state[haric_key] = gecerli_haric
                yeni_haric = st.multiselect(
                    "Hariç tutulacak yerler", tum_bolgeler,
                    key=haric_key,
                    placeholder="Hariç bölümler..."
                )
                if yeni_haric != t_data["Hariç Tutulan Bölümler"]:
                    t_data["Hariç Tutulan Bölümler"] = yeni_haric
                    degisiklik_var = True

                curr_izin = [i for i in t_data["İzinli Günler"] if i in gun_listesi]
                yeni_izin = st.multiselect(
                    "İzinli günler", gun_listesi, default=curr_izin,
                    key=f"izin_{teacher_name}",
                    placeholder="İzinli günler..."
                )
                if yeni_izin != t_data["İzinli Günler"]:
                    t_data["İzinli Günler"] = yeni_izin
                    degisiklik_var = True

                yeni_cift = st.checkbox(
                    "Zorunlu Çift Nöbet", value=t_data["Haftada 2 Nöbet İstiyor"],
                    key=f"cift_{teacher_name}"
                )
                if yeni_cift != t_data["Haftada 2 Nöbet İstiyor"]:
                    t_data["Haftada 2 Nöbet İstiyor"] = yeni_cift
                    degisiklik_var = True

                if st.button("🗑️ Öğretmeni sil", key=f"del_t_{teacher_name}", use_container_width=True):
                    silinecek_indexler.append(idx)

        if silinecek_indexler:
            for silinen_idx in silinecek_indexler:
                silinen_ad = st.session_state.teachers_dict_list[silinen_idx].get("Ad Soyad", "")
                for prefix in ("sabit_", "haric_", "izin_", "cift_", "okul_bolumu_"):
                    st.session_state.pop(f"{prefix}{silinen_ad}", None)
            yeni_liste = [
                t for i, t in enumerate(st.session_state.teachers_dict_list)
                if i not in silinecek_indexler
            ]
            st.session_state.teachers_dict_list = yeni_liste
            st.session_state["_tab2_mesaj"] = f"🗑️ {len(silinecek_indexler)} öğretmen silindi!"
            save_app_data()
            st.rerun()

        if degisiklik_var:
            st.session_state.teachers_dict_list = list(st.session_state.teachers_dict_list)
            save_app_data()

# ================= 3. SEKME: NÖBET YERLERİ VE KONTENJAN =================
elif main_menu == "📍 Nöbet Yerleri ve Kontenjan":
    with st.container(border=True):
        st.header("Nöbet Yerleri ve Kişi Sayısı Yönetimi")
        st.caption("Her yer için aktif günleri seçin. Seçilmeyen günlerde bu yerde nöbet görevi oluşturulmaz.")
        excel_headers = st.session_state.excel_sections["Excel Başlığı"].astype(str).tolist()

        edited_locs = st.data_editor(
            st.session_state.locations,
            num_rows="dynamic",
            use_container_width=True,
            key="location_editor",
            on_change=commit_location_editor_changes,
            column_config={
                "Nöbet Yeri / Bölüm": st.column_config.TextColumn("Nöbet Yeri / Bölüm", required=True),
                "Gerekli Öğretmen Sayısı": st.column_config.NumberColumn("Gerekli Öğretmen Sayısı", min_value=0, step=1, default=1),
                "Aktif Günler": st.column_config.MultiselectColumn("Aktif Günler", options=WEEKDAYS),
                "Excel Bölümü": st.column_config.SelectboxColumn("Excel Bölümü", options=excel_headers),
                "Excel'de Yer Başlığını Göster": st.column_config.CheckboxColumn("Excel'de yer adını göster", default=True)
            }
        )
        if "Gerekli Öğretmen Sayısı" in edited_locs.columns:
            edited_locs["Gerekli Öğretmen Sayısı"] = pd.to_numeric(
                edited_locs["Gerekli Öğretmen Sayısı"], errors="coerce"
            ).fillna(1).astype(int)
        edited_locs["Excel Bölümü"] = edited_locs.apply(
            lambda row: row["Excel Bölümü"]
            if isinstance(row.get("Excel Bölümü"), str) and row["Excel Bölümü"] in excel_headers
            else guess_excel_section(row.get("Nöbet Yeri / Bölüm", ""), excel_headers),
            axis=1
        )
        section_order_map = {str(header).strip(): index for index, header in enumerate(excel_headers)}
        edited_locs["_section_order"] = edited_locs["Excel Bölümü"].astype(str).map(section_order_map).fillna(len(section_order_map))
        edited_locs = edited_locs.sort_values("_section_order", kind="stable").drop(columns="_section_order")
        st.session_state.locations = edited_locs.reset_index(drop=True)
        # Persist on every editor rerun. A later st.stop() in schedule generation
        # must not be able to discard the last location-day selection.
        save_app_data()
        st.caption("Aynı Excel başlığı altındaki yerleri seçip yukarı/aşağı taşıyarak sıralayın. Yer adını gizlerseniz Excel'de yalnızca öğretmen adları görünür.")
        order_section = st.selectbox("Sıralanacak Excel başlığı", excel_headers, key="location_order_section")
        section_positions = [
            idx for idx, value in st.session_state.locations["Excel Bölümü"].items()
            if str(value).strip() == order_section
        ]
        if section_positions:
            selected_location = st.selectbox(
                "Yer", [str(st.session_state.locations.at[idx, "Nöbet Yeri / Bölüm"]) for idx in section_positions],
                key="location_order_item"
            )
            selected_idx = next(
                idx for idx in section_positions
                if str(st.session_state.locations.at[idx, "Nöbet Yeri / Bölüm"]) == selected_location
            )
            move_up, move_down = st.columns(2)
            with move_up:
                if st.button("⬆️ Yukarı taşı", key="location_order_up", disabled=section_positions.index(selected_idx) == 0):
                    ordered = st.session_state.locations.reset_index(drop=True)
                    positions = [idx for idx, value in ordered["Excel Bölümü"].items() if str(value).strip() == order_section]
                    pos = positions.index(selected_idx)
                    swap_pos = positions[pos - 1]
                    row_values = ordered.iloc[[selected_idx, swap_pos]].to_numpy().copy()
                    ordered.iloc[selected_idx] = row_values[1]
                    ordered.iloc[swap_pos] = row_values[0]
                    st.session_state.locations = ordered
                    save_app_data()
                    st.rerun()
            with move_down:
                if st.button("⬇️ Aşağı taşı", key="location_order_down", disabled=section_positions.index(selected_idx) == len(section_positions) - 1):
                    ordered = st.session_state.locations.reset_index(drop=True)
                    positions = [idx for idx, value in ordered["Excel Bölümü"].items() if str(value).strip() == order_section]
                    pos = positions.index(selected_idx)
                    swap_pos = positions[pos + 1]
                    row_values = ordered.iloc[[selected_idx, swap_pos]].to_numpy().copy()
                    ordered.iloc[selected_idx] = row_values[1]
                    ordered.iloc[swap_pos] = row_values[0]
                    st.session_state.locations = ordered
                    save_app_data()
                    st.rerun()

        st.markdown("---")
        st.subheader("Excel çizelgesi başlıkları")
        st.caption("Başlıkları değiştirebilir, yeni başlık ekleyebilir veya satır silebilirsiniz. Her nöbet yerini yukarıdaki Excel bölümüne bağlayın.")
        old_excel_headers = excel_headers.copy()
        edited_sections = st.data_editor(
            st.session_state.excel_sections,
            num_rows="dynamic",
            use_container_width=True,
            hide_index=True,
            column_config={"Excel Başlığı": st.column_config.TextColumn("Excel Sütun Başlığı", required=True)},
            key="excel_sections_editor"
        )
        edited_sections["Excel Başlığı"] = edited_sections["Excel Başlığı"].fillna("").astype(str).str.strip()
        edited_sections = edited_sections[edited_sections["Excel Başlığı"] != ""].drop_duplicates(subset=["Excel Başlığı"])
        if edited_sections.empty:
            edited_sections = pd.DataFrame(DEFAULT_EXCEL_SECTIONS)
        st.session_state.excel_sections = edited_sections.reset_index(drop=True)
        new_excel_headers = st.session_state.excel_sections["Excel Başlığı"].astype(str).tolist()
        renamed_headers = dict(zip(old_excel_headers, new_excel_headers))
        st.session_state.locations["Excel Bölümü"] = st.session_state.locations.apply(
            lambda row: renamed_headers.get(str(row.get("Excel Bölümü", "")), str(row.get("Excel Bölümü", "")))
            if renamed_headers.get(str(row.get("Excel Bölümü", "")), str(row.get("Excel Bölümü", ""))) in new_excel_headers
            else guess_excel_section(row.get("Nöbet Yeri / Bölüm", ""), new_excel_headers),
            axis=1
        )
        heading_col1, heading_col2 = st.columns(2)
        with heading_col1:
            st.session_state.excel_headings["Gün Başlığı"] = st.text_input(
                "Gün sütununun başlığı",
                value=st.session_state.excel_headings.get("Gün Başlığı", "NÖBET GÜNÜ"),
                key="excel_day_heading"
            )
        with heading_col2:
            st.session_state.excel_headings["Müdür Yardımcısı Başlığı"] = st.text_input(
                "Müdür yardımcısı sütununun başlığı",
                value=st.session_state.excel_headings.get("Müdür Yardımcısı Başlığı", "MÜDÜR YRD"),
                key="excel_deputy_heading"
            )

# ================= 4. SEKME: OKUL, TATİL VE AYARLAR =================
elif main_menu == "⚙️ Okul, Tatil ve Ayarlar":
    with st.expander("Okul, Yönetici, Çizelge Notu", expanded=False):
        st.caption("Çizelgenin başlığında ve altında görünen okul adı, müdür adı ve not metni.")
        okul_adi_input = st.text_input("Okul Adı", value=st.session_state.school_info["okul_adi"])
        mudur_adi_input = st.text_input("Okul Müdürü Ad Soyad", value=st.session_state.school_info["mudur_adi"])
        not_metni_input = st.text_area("Çizelge Altı Notu (Açıklama Metni)", value=st.session_state.school_info["not_metni"], height=100)
    
        if st.button("Bilgileri Kaydet"):
            st.session_state.school_info["okul_adi"] = okul_adi_input
            st.session_state.school_info["mudur_adi"] = mudur_adi_input
            st.session_state.school_info["not_metni"] = not_metni_input
            save_app_data()
            st.success("Okul bilgileri güncellendi!")

    with st.expander("📅 Okulun Tatil Olduğu Günler (Takvimden Seçim)", expanded=False):
        st.caption("Tatil günleri çizelgede “TATİL” olarak gösterilir ve o güne nöbet yazılmaz.")
    
        holiday_date = st.date_input("Tatil tarihini takvimden seçin", value=None, key="holiday_date_picker")
        holiday_note = st.text_input("Tatil açıklaması (isteğe bağlı)", key="holiday_note_input", placeholder="Örn. Resmî tatil")
        if st.button("📅 Seçili tarihi tatil olarak kaydet", key="holiday_add", type="primary"):
            if holiday_date is None:
                st.warning("Önce takvimden bir tarih seçin.")
            else:
                holidays = normalized_holidays(st.session_state.holidays)
                holidays = holidays[holidays["Tarih"] != holiday_date]
                holidays.loc[len(holidays)] = [holiday_date, holiday_note.strip()]
                st.session_state.holidays = normalized_holidays(holidays)
                st.session_state.pop("holiday_date_picker", None)
                save_app_data()
                st.success(f"{holiday_date.strftime('%d.%m.%Y')} tatil günlerine kaydedildi.")
                st.rerun()

        holidays_view = normalized_holidays(st.session_state.holidays)
        if not holidays_view.empty:
            st.caption("Kaydedilmiş tatil günleri. Açıklamayı düzenleyebilir veya satırları seçip silebilirsiniz.")
            edited_holidays = st.data_editor(
                holidays_view,
                num_rows="fixed",
                use_container_width=True,
                hide_index=True,
                column_config={
                    "Tarih": st.column_config.DateColumn("Tatil Tarihi", format="DD.MM.YYYY", disabled=True),
                    "Tatil Açıklaması": st.column_config.TextColumn("Tatil Açıklaması")
                }
            )
            if st.button("💾 Tatil açıklamalarını kaydet", key="holiday_save"):
                st.session_state.holidays = normalized_holidays(edited_holidays)
                save_app_data()
                st.success("Tatil kayıtları güncellendi.")
                st.rerun()
            to_delete = st.multiselect("Silinecek tatil tarihleri", holidays_view["Tarih"].tolist(), format_func=lambda d: d.strftime("%d.%m.%Y"), key="holiday_delete_select")
            if st.button("🗑️ Seçili tatil günlerini sil", key="holiday_delete", disabled=not to_delete):
                st.session_state.holidays = holidays_view[~holidays_view["Tarih"].isin(to_delete)].reset_index(drop=True)
                save_app_data()
                st.success(f"{len(to_delete)} tatil kaydı silindi.")
                st.rerun()
        else:
            st.info("Henüz tatil günü eklenmedi.")

    with st.expander("🩺 Öğretmen İzin / Rapor Günleri", expanded=False):
        st.caption("Seçilen öğretmene yalnızca girdiğiniz tarihte nöbet verilmez; diğer günlerde normal şekilde nöbet alabilir.")
        if "_leave_msg" in st.session_state:
            st.success(st.session_state.pop("_leave_msg"))

        leave_teacher_names = sorted(
            [str(t.get("Ad Soyad", "")).strip() for t in st.session_state.teachers_dict_list if str(t.get("Ad Soyad", "")).strip()],
            key=lambda n: turkish_upper(n),
        )
        lv_col1, lv_col2, lv_col3 = st.columns([3, 3, 2])
        with lv_col1:
            leave_teacher = st.selectbox("Öğretmen", leave_teacher_names, index=None,
                                         placeholder="Öğretmen seçin", key="leave_teacher_select")
        with lv_col2:
            leave_dates = st.date_input("İzinli/raporlu olduğu tarih (birden fazla gün için aralık seçin)",
                                        value=None, key="leave_date_picker", format="DD.MM.YYYY")
        with lv_col3:
            leave_type = st.selectbox("Durum", ["İzinli", "Raporlu"], key="leave_type_select")

        def add_teacher_leave():
            teacher = st.session_state.get("leave_teacher_select")
            picked = st.session_state.get("leave_date_picker")
            if not teacher:
                st.session_state["_leave_msg_warn"] = "Önce bir öğretmen seçin."
                return
            if picked is None:
                st.session_state["_leave_msg_warn"] = "Önce takvimden bir tarih seçin."
                return
            if isinstance(picked, (list, tuple)):
                picked = [d for d in picked if d is not None]
                if not picked:
                    st.session_state["_leave_msg_warn"] = "Önce takvimden bir tarih seçin."
                    return
                first_day, last_day = picked[0], picked[-1]
            else:
                first_day = last_day = picked
            days = [first_day + datetime.timedelta(days=i) for i in range((last_day - first_day).days + 1)]
            week_days = [d for d in days if d.weekday() < 5]  # hafta sonu nöbet yok
            if not week_days:
                st.session_state["_leave_msg_warn"] = "Seçilen tarihler hafta sonuna denk geliyor; nöbet olmadığı için kaydedilmedi."
                return
            new_rows = pd.DataFrame(
                [{"Öğretmen": teacher, "Tarih": d, "Tür": st.session_state.get("leave_type_select", "İzinli")} for d in week_days]
            )
            st.session_state.teacher_leaves = normalized_leaves(
                pd.concat([st.session_state.teacher_leaves, new_rows], ignore_index=True)
            )
            save_app_data()
            msg = f"✅ {teacher} için {', '.join(d.strftime('%d.%m.%Y') for d in week_days)} tarihine nöbet verilmeyecek."
            # Bu tarihlerde zaten kayıtlı bir nöbeti varsa uyar
            hist = st.session_state.history
            if hist is not None and not hist.empty and "Tarih" in hist.columns:
                hist_dates = pd.to_datetime(hist["Tarih"], errors="coerce").dt.date
                clash = hist[(hist["Öğretmen"].astype(str).str.strip().str.casefold() == teacher.casefold()) & hist_dates.isin(week_days)]
                if not clash.empty:
                    clash_text = ", ".join(sorted({pd.to_datetime(d).strftime("%d.%m.%Y") for d in clash["Tarih"]}))
                    msg += (f" ⚠️ Ancak oluşturulmuş çizelgede bu öğretmenin {clash_text} tarihinde nöbeti var; "
                            "yeni ayarın geçerli olması için o haftanın çizelgesini yeniden oluşturun veya önizlemeden adı değiştirin.")
            st.session_state["_leave_msg"] = msg
            st.session_state.pop("leave_date_picker", None)

        st.button("➕ İzin / rapor gününü kaydet", key="leave_add", type="primary", on_click=add_teacher_leave)
        if "_leave_msg_warn" in st.session_state:
            st.warning(st.session_state.pop("_leave_msg_warn"))

        leaves_view = normalized_leaves(st.session_state.teacher_leaves)
        if not leaves_view.empty:
            show_view = leaves_view.copy()
            show_view["Gün"] = show_view["Tarih"].map(lambda d: WEEKDAYS[d.weekday()] if d.weekday() < 5 else "")
            st.dataframe(
                show_view[["Öğretmen", "Tarih", "Gün", "Tür"]],
                use_container_width=True, hide_index=True,
                column_config={"Tarih": st.column_config.DateColumn("Tarih", format="DD.MM.YYYY")},
            )
            leave_labels = {
                f"{row['Öğretmen']} · {row['Tarih'].strftime('%d.%m.%Y')} · {row['Tür']}": (row["Öğretmen"], row["Tarih"])
                for _, row in leaves_view.iterrows()
            }
            leave_to_delete = st.multiselect("Silinecek kayıtlar", list(leave_labels), key="leave_delete_select")

            def delete_teacher_leaves():
                chosen = {leave_labels[label] for label in st.session_state.get("leave_delete_select", []) if label in leave_labels}
                current = normalized_leaves(st.session_state.teacher_leaves)
                keep = [(r["Öğretmen"], r["Tarih"]) not in chosen for _, r in current.iterrows()]
                st.session_state.teacher_leaves = current[keep].reset_index(drop=True)
                save_app_data()
                st.session_state["_leave_msg"] = f"🗑️ {len(chosen)} izin/rapor kaydı silindi."
                st.session_state["leave_delete_select"] = []

            st.button("🗑️ Seçili kayıtları sil", key="leave_delete", disabled=not leave_to_delete, on_click=delete_teacher_leaves)
        else:
            st.info("Henüz izin/rapor kaydı eklenmedi.")

    with st.expander("Müdür Yardımcıları Listesi", expanded=False):
        st.caption("Çizelgedeki Müdür Yrd. sütununda görevlendirilecek kişiler.")
        my_input = st.text_input("Yeni Müdür Yardımcısı Ekle", key="yeni_my_input")
        if st.button("Müdür Yardımcısı Ekle", key="btn_my_ekle"):
            if my_input and my_input not in st.session_state.mudur_yardimcilari:
                st.session_state.mudur_yardimcilari.append(my_input)
                save_app_data()
                st.success(f"{my_input} eklendi.")
                st.rerun()

        for idx, my in enumerate(st.session_state.mudur_yardimcilari):
            col_a, col_b = st.columns([4, 1])
            with col_a:
                st.write(f"- {my}")
            with col_b:
                if st.button("Sil", key=f"del_my_{idx}"):
                    st.session_state.mudur_yardimcilari.pop(idx)
                    save_app_data()
                    st.rerun()

    with st.expander("Günlük müdür yardımcısı nöbet sayısı", expanded=False):
        st.caption("Aynı müdür yardımcısı mümkün olduğunca arka arkaya günlerde görevlendirilmez; dağıtım önceki haftanın sırasını izler.")
        count_cols = st.columns(2)
        for day_index, day in enumerate(WEEKDAYS):
            with count_cols[day_index % 2]:
                current_count = int(st.session_state.mudur_yardimcisi_sayilari.get(day, 1))
                current_count = max(0, min(current_count, len(st.session_state.mudur_yardimcilari)))
                st.session_state.mudur_yardimcisi_sayilari[day] = st.number_input(
                    f"{day} günü kişi sayısı",
                    min_value=0,
                    max_value=len(st.session_state.mudur_yardimcilari),
                    value=current_count,
                    step=1,
                    key=f"deputy_count_{day}"
                )


# ================= 5. SEKME: ESKİ LİSTELER & ARŞİV =================
elif main_menu == "📂 Eski Listeler & Arşiv":
    with st.container(border=True):
        st.header("Eski Listeler ve Nöbet Arşivi")
        st.markdown("Geçmiş Word veya bu uygulamanın oluşturduğu Excel çizelgelerini yükleyin. Excel aktarımı tarih, gün ve nöbet yerlerini arşive işler.")
    
        uploaded_files = st.file_uploader("Eski nöbet listelerini seçin (Word veya oluşturulan Excel)", type=["docx", "xlsx"], accept_multiple_files=True)
        if uploaded_files and st.button("🔄 Seçili dosyaları yeniden tara", key="rescan_archives"):
            for file in uploaded_files:
                st.session_state.processed_uploads.discard(hashlib.sha256(file.getvalue()).hexdigest())
    
        if uploaded_files:
            known_names = [t["Ad Soyad"].strip().upper() for t in st.session_state.teachers_dict_list if t.get("Ad Soyad")]
            if "Öğretmen" in st.session_state.history.columns:
                known_names.extend(st.session_state.history["Öğretmen"].dropna().astype(str).str.strip().str.upper().tolist())
            known_names.append("AYŞENUR AKBOĞA")
            valid_teachers = sorted(set(known_names), key=len, reverse=True)
            known_locations = {
                search_normalize(str(name)): str(name)
                for name in st.session_state.locations["Nöbet Yeri / Bölüm"].dropna().tolist()
            }
        
            for uploaded_file in uploaded_files:
                try:
                    upload_signature = hashlib.sha256(uploaded_file.getvalue()).hexdigest()
                    if upload_signature in st.session_state.processed_uploads:
                        continue
                    parsed_records = []
                    hafta_adi_str = os.path.splitext(uploaded_file.name)[0].upper()
                    teacher_occurrences = []
                    deputy_occurrences = {day: [] for day in WEEKDAYS}
                    imported_start_date = None
                    assistant_names = list(dict.fromkeys(
                        list(st.session_state.mudur_yardimcilari)
                        + [name for entry in st.session_state.mudur_yardimcisi_gecmisi.values()
                           for day_names in entry.get("assignments", {}).values() for name in day_names]
                    ))
                    if uploaded_file.name.lower().endswith(".docx"):
                        doc = Document(uploaded_file)
                        current_gun = "BİLİNMEYEN GÜN"
                        current_place = "ESKİ ARŞİV"
                        day_lookup = {search_normalize(day): day for day in WEEKDAYS}

                        def day_in_text(text):
                            normalized = search_normalize(text)
                            for day_key, day_value in day_lookup.items():
                                if re.search(rf"\b{re.escape(day_key)}\b", normalized):
                                    return day_value
                            return None

                        def add_word_teachers(text, day_value, place_value="ESKİ ARŞİV"):
                            normalized_line = f" {search_normalize(text)} "
                            for assistant in assistant_names:
                                normalized_assistant = search_normalize(assistant)
                                if day_value in deputy_occurrences and normalized_assistant and f" {normalized_assistant} " in normalized_line:
                                    deputy_occurrences[day_value].append(assistant)
                            for teacher in valid_teachers:
                                normalized_teacher = search_normalize(teacher)
                                if normalized_teacher and f" {normalized_teacher} " in normalized_line:
                                    teacher_occurrences.append({
                                        "Tarih/Hafta": hafta_adi_str,
                                        "Tarih": pd.NaT,
                                        "Gün": day_value,
                                        "Bölüm/Yer": place_value,
                                        "Öğretmen": teacher,
                                    })

                        def location_in_text(text):
                            normalized = search_normalize(text)
                            matches = [
                                (len(normalized_name), place) for normalized_name, place in known_locations.items()
                                if normalized_name and f" {normalized_name} " in f" {normalized} "
                            ]
                            return max(matches)[1] if matches else None

                        for paragraph in doc.paragraphs:
                            text = paragraph.text.strip()
                            if not text:
                                continue
                            found_day = day_in_text(text)
                            if found_day:
                                current_gun = found_day
                            found_place = location_in_text(text)
                            if found_place:
                                current_place = found_place
                            add_word_teachers(text, current_gun, current_place)

                        floor_names = {
                            "1": ("1.KAT", "EK BİNA 1.KAT"),
                            "2": ("2.KAT", "EK BİNA 2.KAT"),
                            "3": ("3.KAT", None),
                        }
                        for table in doc.tables:
                            rows = [[cell.text.strip() for cell in row.cells] for row in table.rows]
                            if len(rows) < 3:
                                continue
                            # Word templates often use merged cells; repeated cell text is deduplicated below.
                            headers = rows[1]
                            for row in rows[2:7]:
                                day_value = next((day_in_text(cell) for cell in row[:2] if day_in_text(cell)), None)
                                if not day_value:
                                    continue
                                current_gun = day_value
                                seen_cells = set()
                                for col_index, cell_text in enumerate(row):
                                    if not cell_text or cell_text in seen_cells:
                                        continue
                                    seen_cells.add(cell_text)
                                    header_text = headers[col_index] if col_index < len(headers) else ""
                                    header_norm = search_normalize(header_text)
                                    if "mudur yrd" in header_norm:
                                        add_word_teachers(cell_text, day_value, "MÜDÜR YRD")
                                        continue
                                    if "sinif ve koridorlar" in header_norm:
                                        entrance_match = re.search(r"(?i)(?:^|[|\n])\s*giri[sş]\s*:?\s*([^|\n]*)", cell_text)
                                        if entrance_match:
                                            add_word_teachers(entrance_match.group(1), day_value, "GİRİŞ")
                                        # Each floor label scopes only the names that follow it.
                                        for match in re.finditer(r"(?i)(?:^|[|\n])\s*([123])\s*\.\s*kat\s*:?\s*([^|\n]*)", cell_text):
                                            floor_no, names_text = match.groups()
                                            class_place = floor_names[floor_no][0]
                                            add_word_teachers(names_text, day_value, class_place)
                                        continue
                                    if "ek bina" in header_norm:
                                        for match in re.finditer(r"(?i)(?:^|[|\n])\s*([12])\s*\.\s*kat\s*:?\s*([^|\n]*)", cell_text):
                                            floor_no, names_text = match.groups()
                                            add_word_teachers(names_text, day_value, floor_names[floor_no][1])
                                        continue
                                    place_value = location_in_text(header_text)
                                    if place_value is None and "bahce" in header_norm:
                                        place_value = "BAHÇE"
                                    elif place_value is None and "anasinifi kapi" in header_norm:
                                        place_value = "ANASINIFI KAPI"
                                    if place_value:
                                        add_word_teachers(cell_text, day_value, place_value)
                    else:
                        sheet = openpyxl.load_workbook(uploaded_file, data_only=True, read_only=True).active
                        if sheet["A2"].value:
                            hafta_adi_str = str(sheet["A2"].value).replace(" NÖBET ÇİZELGESİ", "").strip().upper()
                        excel_place_map = {2: "BAHÇE", 3: "SINIF", 4: "ANASINIFI KAPI", 5: "EK BİNA"}
                        floor_locations = {
                            (3, "1"): "1.KAT", (3, "2"): "2.KAT", (3, "3"): "3.KAT",
                            (5, "1"): "EK BİNA 1.KAT", (5, "2"): "EK BİNA 2.KAT",
                        }
                        known_locations = {
                            search_normalize(str(name)): str(name)
                            for name in st.session_state.locations["Nöbet Yeri / Bölüm"].dropna().tolist()
                        }
                        configured_deputy_heading = search_normalize(
                            st.session_state.excel_headings.get("Müdür Yardımcısı Başlığı", "MÜDÜR YRD")
                        )
                        deputy_col_idx = next(
                            (
                                col for col in range(1, sheet.max_column + 1)
                                if search_normalize(sheet.cell(3, col).value or "") == configured_deputy_heading
                                or "mudur yrd" in search_normalize(sheet.cell(3, col).value or "")
                            ),
                            sheet.max_column,
                        )
                        for row_idx in range(4, 9):
                            day_cell = str(sheet.cell(row_idx, 1).value or "")
                            day_match = re.search(r"(PAZARTESİ|SALI|ÇARŞAMBA|PERŞEMBE|CUMA)", day_cell.upper())
                            if not day_match:
                                continue
                            day_name = day_match.group(1)
                            date_match = re.search(r"(\d{2})\.(\d{2})\.(\d{4})", day_cell)
                            duty_date = datetime.date(int(date_match.group(3)), int(date_match.group(2)), int(date_match.group(1))) if date_match else pd.NaT
                            if date_match and imported_start_date is None:
                                imported_start_date = duty_date - datetime.timedelta(days=duty_date.weekday())
                            deputy_text = str(sheet.cell(row_idx, deputy_col_idx).value or "")
                            normalized_deputy_text = f" {search_normalize(deputy_text)} "
                            for assistant in assistant_names:
                                normalized_assistant = search_normalize(assistant)
                                if normalized_assistant and f" {normalized_assistant} " in normalized_deputy_text:
                                    deputy_occurrences[day_name].append(assistant)
                            for col_idx in range(2, sheet.max_column + 1):
                                heading = search_normalize(sheet.cell(3, col_idx).value or "")
                                if col_idx == deputy_col_idx or "mudur yrd" in heading:
                                    continue
                                cell_text = str(sheet.cell(row_idx, col_idx).value or "")
                                current_place = None
                                for line in cell_text.splitlines():
                                    prefix, separator, teacher_text = line.partition(":")
                                    place = known_locations.get(search_normalize(prefix)) if separator else None
                                    if place is None and separator and search_normalize(prefix) in ("giris", "giris bolumu"):
                                        place = "GİRİŞ"
                                    floor_match = re.search(r"([123])\s*\.\s*KAT", prefix.upper()) if separator else None
                                    if place is None and floor_match and col_idx in (3, 5):
                                        place = floor_locations.get((col_idx, floor_match.group(1)))
                                    if place is not None:
                                        current_place = place
                                    elif current_place is not None:
                                        place = current_place
                                        teacher_text = line
                                    if place is None and col_idx in excel_place_map:
                                        place = excel_place_map[col_idx]
                                    if place is None:
                                        continue
                                    searchable_teacher_text = f" {search_normalize(teacher_text if separator else line)} "
                                    for teacher in valid_teachers:
                                        normalized_teacher = search_normalize(teacher)
                                        if normalized_teacher and f" {normalized_teacher} " in searchable_teacher_text:
                                            teacher_occurrences.append({"Tarih/Hafta": hafta_adi_str, "Tarih": duty_date, "Gün": day_name, "Bölüm/Yer": place, "Öğretmen": teacher})

                    temp = pd.DataFrame(teacher_occurrences).drop_duplicates(subset=["Tarih/Hafta", "Tarih", "Gün", "Bölüm/Yer", "Öğretmen"])
                    weekly_teacher_counts = temp.groupby("Öğretmen").size().to_dict() if not temp.empty else {}
                    if not temp.empty:
                        temp["Çift Nöbetçi mi"] = temp["Öğretmen"].map(lambda name: weekly_teacher_counts.get(name, 0) > 1)
                        parsed_records = temp.to_dict("records")
                
                    if parsed_records:
                        temp_df = pd.DataFrame(parsed_records).reindex(columns=["Tarih/Hafta", "Tarih", "Gün", "Bölüm/Yer", "Öğretmen", "Çift Nöbetçi mi"])
                        temp_df["Kaynak"] = "Eski Liste"
                        temp_df = temp_df.drop_duplicates()
                        st.session_state.history = st.session_state.history[st.session_state.history["Tarih/Hafta"] != hafta_adi_str]
                        st.session_state.history = pd.concat([st.session_state.history, temp_df], ignore_index=True)
                        st.session_state.processed_uploads.add(upload_signature)
                        save_app_data()
                        st.success(f"'{uploaded_file.name}' okundu ve arşive işlendi!")
                    normalized_deputies = {
                        day: list(dict.fromkeys(names)) for day, names in deputy_occurrences.items()
                    }
                    if any(normalized_deputies.values()):
                        st.session_state.mudur_yardimcisi_gecmisi[hafta_adi_str] = {
                            "start_date": imported_start_date.isoformat() if imported_start_date else "",
                            "assignments": normalized_deputies,
                        }
                        if not parsed_records:
                            st.session_state.processed_uploads.add(upload_signature)
                            save_app_data()
                            st.success(f"'{uploaded_file.name}' müdür yardımcısı görevleriyle arşive işlendi!")
                except Exception as e:
                    st.error(f"Dosya okunurken hata: {e}")

        with st.container(border=True):
            st.subheader("Kayıtlı Listeler ve Eski Nöbet Arşivi")
            archive_names = set(st.session_state.mudur_yardimcisi_gecmisi.keys())
            if not st.session_state.history.empty and "Tarih/Hafta" in st.session_state.history.columns:
                archive_names.update(st.session_state.history["Tarih/Hafta"].dropna().astype(str).unique().tolist())
            archive_names = sorted(archive_names) or [""]
            if archive_names:
                    with st.expander("↗️ Arşivde öğretmen adlarını düzenle", expanded=False):
                        edit_archive_name = st.selectbox("Düzenlenecek eski liste", archive_names, key="archive_teacher_edit_period")
                        edit_rows = st.session_state.history[
                            st.session_state.history["Tarih/Hafta"].astype(str) == edit_archive_name
                        ].copy()
                        if not edit_rows.empty:
                            editable_archive = edit_rows[[col for col in ["Tarih", "Gün", "Bölüm/Yer", "Öğretmen"] if col in edit_rows.columns]].copy()
                            editable_archive["Tarih"] = pd.to_datetime(editable_archive["Tarih"], errors="coerce").dt.strftime("%d.%m.%Y")
                            archive_slug = search_normalize(edit_archive_name)
                            archive_revision_key = f"archive_teacher_revision_{archive_slug}"
                            archive_signature_columns = [column for column in ["Tarih", "Gün", "Bölüm/Yer", "Öğretmen"] if column in edit_rows.columns]
                            archive_signature = hashlib.sha1(
                                edit_rows[archive_signature_columns].fillna("").astype(str).to_json(orient="records").encode("utf-8")
                            ).hexdigest()[:10]
                            archive_names_key = f"archive_teacher_names_{archive_slug}_{archive_signature}"
                            if archive_names_key not in st.session_state:
                                st.session_state[archive_names_key] = edit_rows["Öğretmen"].fillna("").astype(str).tolist()
                            if archive_revision_key not in st.session_state:
                                st.session_state[archive_revision_key] = 0
                            archive_editor_key = f"archive_teacher_editor_{archive_slug}_{st.session_state[archive_revision_key]}"
                            archive_warning_key = f"archive_teacher_warning_{archive_slug}"

                            def persist_archive_teacher_edits():
                                widget_state = st.session_state.get(archive_editor_key, {})
                                edited_rows = widget_state.get("edited_rows", {}) if isinstance(widget_state, dict) else {}
                                stored_names = list(st.session_state.get(archive_names_key, []))
                                needs_refresh = False
                                original_names = edit_rows["Öğretmen"].fillna("").astype(str).tolist()
                                registered = {
                                    str(teacher.get("Ad Soyad", "")).strip().casefold()
                                    for teacher in st.session_state.teachers_dict_list
                                }
                                rejected = []
                                for row_index, changes in edited_rows.items():
                                    if isinstance(changes, dict) and "Öğretmen" in changes:
                                        row_index = int(row_index)
                                        if 0 <= row_index < len(stored_names):
                                            typed_name = str(changes["Öğretmen"] or "").strip()
                                            upper_name = turkish_upper(typed_name)
                                            needs_refresh |= typed_name != upper_name
                                            if (upper_name.casefold() != original_names[row_index].strip().casefold()
                                                    and upper_name.casefold() not in registered):
                                                rejected.append(upper_name)
                                                stored_names[row_index] = original_names[row_index]
                                                needs_refresh = True
                                            else:
                                                stored_names[row_index] = upper_name
                                st.session_state[archive_names_key] = stored_names
                                st.session_state[archive_warning_key] = (
                                    "Kayıtlı olmayan öğretmen adı: " + ", ".join(sorted(set(rejected)))
                                    + ". Eski öğretmen adı geri yüklendi."
                                    if rejected else ""
                                )
                                if needs_refresh:
                                    st.session_state[archive_revision_key] += 1

                            editable_archive["Öğretmen"] = st.session_state[archive_names_key]
                            st.caption("İsim değişince kayıtlı öğretmen listesinde aranır ve büyük harfe çevrilir. Kaydetmek için onaylayın.")
                            if st.session_state.get(archive_warning_key):
                                st.warning(st.session_state[archive_warning_key])
                            edited_archive = st.data_editor(
                                editable_archive, use_container_width=True, hide_index=True,
                                disabled=[col for col in editable_archive.columns if col != "Öğretmen"],
                                key=archive_editor_key,
                                on_change=persist_archive_teacher_edits,
                            )
                            if st.button("💾 Öğretmen adı değişikliklerini kaydet", key="save_archive_teacher_names"):
                                edited_names = [turkish_upper(name) for name in edited_archive["Öğretmen"].fillna("").astype(str).tolist()]
                                original_names = edit_rows["Öğretmen"].fillna("").astype(str).tolist()
                                registered = {
                                    str(teacher.get("Ad Soyad", "")).strip().casefold(): str(teacher.get("Ad Soyad", "")).strip()
                                    for teacher in st.session_state.teachers_dict_list
                                }
                                unknown = sorted({
                                    name for old_name, name in zip(original_names, edited_names)
                                    if old_name.strip().casefold() != name.casefold() and name.casefold() not in registered
                                })
                                if unknown:
                                    st.session_state[archive_warning_key] = (
                                        "Kayıtlı olmayan öğretmen adı: " + ", ".join(unknown)
                                        + ". Eski öğretmen adı geri yüklendi."
                                    )
                                    restored_names = list(edited_names)
                                    for index, (old_name, new_name) in enumerate(zip(original_names, edited_names)):
                                        if old_name.strip().casefold() != new_name.casefold() and new_name.casefold() not in registered:
                                            restored_names[index] = old_name
                                    st.session_state[archive_names_key] = restored_names
                                    st.session_state[archive_revision_key] += 1
                                    st.rerun()
                                edited_names = [registered.get(name.casefold(), name) for name in edited_names]
                                target_indexes = edit_rows.index.tolist()
                                for idx, teacher_name in zip(target_indexes, edited_names):
                                    st.session_state.history.at[idx, "Öğretmen"] = teacher_name
                                current_week = st.session_state.history[
                                    st.session_state.history["Tarih/Hafta"].astype(str) == edit_archive_name
                                ]
                                weekly_counts = current_week.groupby("Öğretmen").size()
                                double_names = set(weekly_counts[weekly_counts > 1].index.astype(str))
                                st.session_state.history.loc[current_week.index, "Çift Nöbetçi mi"] = current_week["Öğretmen"].astype(str).isin(double_names).values
                                if edit_archive_name in st.session_state.saved_schedules:
                                    st.session_state.saved_schedules[edit_archive_name] = current_week.copy().reset_index(drop=True)
                                if st.session_state.current_schedule is not None and not st.session_state.current_schedule.empty and "Tarih/Hafta" in st.session_state.current_schedule:
                                    if (st.session_state.current_schedule["Tarih/Hafta"].astype(str) == edit_archive_name).any():
                                        st.session_state.current_schedule = current_week.copy().reset_index(drop=True)
                                save_app_data()
                                st.success("Öğretmen adları güncellendi.")
                                st.rerun()
                    with st.expander("Arşiv kayıtlarını yönet", expanded=False):
                        backup_payload = {
                            "backup_version": 1,
                            "history": _records_for_json(st.session_state.history),
                            "saved_schedules": {
                                str(name): _records_for_json(frame if isinstance(frame, pd.DataFrame) else pd.DataFrame(frame))
                                for name, frame in st.session_state.saved_schedules.items()
                            },
                            "current_schedule": _records_for_json(st.session_state.current_schedule),
                            "mudur_yardimcisi_gecmisi": st.session_state.mudur_yardimcisi_gecmisi,
                        }
                        st.download_button(
                            "📦 Tüm arşivi yedekle",
                            data=json.dumps(backup_payload, ensure_ascii=False, indent=2),
                            file_name=f"nobet_arsiv_yedegi_{datetime.date.today().isoformat()}.json",
                            mime="application/json", use_container_width=True,
                            key="download_archive_backup",
                        )
                        backup_file = st.file_uploader("Arşiv yedeğini seçin", type=["json"], key="archive_backup_upload")
                        if st.button("♻️ Yedeği geri yükle", key="restore_archive_backup", disabled=backup_file is None, use_container_width=True):
                            try:
                                restored = json.loads(backup_file.getvalue().decode("utf-8-sig"))
                                if not isinstance(restored, dict) or not all(key in restored for key in ("history", "saved_schedules", "mudur_yardimcisi_gecmisi")):
                                    raise ValueError("Dosya geçerli bir nöbet arşiv yedeği değil.")
                                history_columns = ["Tarih/Hafta", "Tarih", "Gün", "Bölüm/Yer", "Öğretmen", "Çift Nöbetçi mi", "Kaynak"]
                                st.session_state.history = pd.DataFrame(restored["history"]).reindex(columns=history_columns)
                                st.session_state.history["Tarih"] = pd.to_datetime(st.session_state.history["Tarih"], errors="coerce")
                                st.session_state.saved_schedules = {str(name): pd.DataFrame(rows) for name, rows in restored["saved_schedules"].items()}
                                current_rows = restored.get("current_schedule")
                                st.session_state.current_schedule = pd.DataFrame(current_rows) if current_rows else None
                                st.session_state.mudur_yardimcisi_gecmisi = restored["mudur_yardimcisi_gecmisi"]
                                st.session_state.processed_uploads = set()
                                save_app_data()
                                st.success("Arşiv yedeği geri yüklendi.")
                                st.rerun()
                            except Exception as exc:
                                st.error(f"Yedek geri yüklenemedi: {exc}")
                        st.markdown("---")
                        selected_archive = st.selectbox("Silmek istediğiniz liste veya dönemi seçin", archive_names, key="archive_to_delete")
                        if st.button("🗑️ Seçili listeyi sil", key="delete_archive", type="secondary", use_container_width=True):
                            st.session_state.history = st.session_state.history[
                                st.session_state.history["Tarih/Hafta"].astype(str) != selected_archive
                            ].reset_index(drop=True)
                            st.session_state.saved_schedules.pop(selected_archive, None)
                            st.session_state.mudur_yardimcisi_gecmisi.pop(selected_archive, None)
                            if st.session_state.current_schedule is not None and not st.session_state.current_schedule.empty:
                                if (st.session_state.current_schedule["Tarih/Hafta"].astype(str) == selected_archive).any():
                                    st.session_state.current_schedule = None
                            save_app_data()
                            st.success(f"'{selected_archive}' silindi; ilgili kayıtlar istatistiklerden kaldırıldı.")
                            st.rerun()
                        if st.button("🧹 Eski listelerin tamamını sil", key="delete_all_archives", use_container_width=True):
                            st.session_state.history = pd.DataFrame(columns=["Tarih/Hafta", "Tarih", "Gün", "Bölüm/Yer", "Öğretmen", "Çift Nöbetçi mi", "Kaynak"])
                            st.session_state.saved_schedules = {}
                            st.session_state.mudur_yardimcisi_gecmisi = {}
                            st.session_state.current_schedule = None
                            st.session_state.processed_uploads = set()
                            save_app_data()
                            st.success("Tüm nöbet ve arşiv kayıtları silindi.")
                            st.rerun()

            archive_display = st.session_state.history.rename(columns={"Çift Nöbetçi mi": "Çift Nöbet mi"})
            st.dataframe(archive_display, use_container_width=True)


# ================= 6. SEKME: İSTATİSTİKLER =================
elif main_menu == "📊 İstatistikler":
    with st.container(border=True):
        stats_title_col, stats_sort_col = st.columns([7, 3], vertical_alignment="center")
        with stats_title_col:
            st.header("Öğretmen Nöbet Dağılımı ve Çift Nöbet İstatistikleri")
        if not st.session_state.history.empty:
            hist = st.session_state.history
        
            toplam_stats = hist.groupby("Öğretmen").size().reset_index(name="Toplam Nöbet Sayısı")
            weekly_counts = hist.groupby(["Tarih/Hafta", "Öğretmen"]).size().rename("Haftalık Nöbet").reset_index()
            cift_df = weekly_counts[weekly_counts["Haftalık Nöbet"] > 1]

            if not cift_df.empty:
                cift_stats = cift_df.groupby("Öğretmen").size().reset_index(name="Çift Nöbet Sayısı")
                final_stats = pd.merge(toplam_stats, cift_stats, on="Öğretmen", how="left")
            else:
                final_stats = toplam_stats
                final_stats["Çift Nöbet Sayısı"] = 0

            final_stats["Çift Nöbet Sayısı"] = final_stats["Çift Nöbet Sayısı"].fillna(0).astype(int)

            place_columns = []
            if "Bölüm/Yer" in hist.columns:
                place_stats = hist.pivot_table(
                    index="Öğretmen", columns="Bölüm/Yer", values="Tarih/Hafta",
                    aggfunc="count", fill_value=0
                )
                place_stats.columns = [str(place) for place in place_stats.columns]
                place_stats = place_stats.reset_index()
                final_stats = pd.merge(final_stats, place_stats, on="Öğretmen", how="left")
                place_columns = [str(place) for place in hist["Bölüm/Yer"].dropna().astype(str).unique() if str(place) in final_stats.columns]
                final_stats[place_columns] = final_stats[place_columns].fillna(0).astype(int)
            sort_options = ["Ada Göre", "Toplam Nöbet Sayısına Göre", "Çift Nöbet Sayısına Göre"] + [f"Bölüm: {place}" for place in sorted(place_columns, key=str.casefold)]
            with stats_sort_col:
                sort_choice = st.selectbox(
                    "Sırala", sort_options, key="teacher_statistics_sort",
                    accept_new_options=False,
                ) or sort_options[0]
            if sort_choice == "Toplam Nöbet Sayısına Göre":
                final_stats = final_stats.sort_values(["Toplam Nöbet Sayısı", "Öğretmen"], ascending=[False, True], key=lambda column: column.astype(str).str.casefold() if column.name == "Öğretmen" else column)
            elif sort_choice == "Çift Nöbet Sayısına Göre":
                final_stats = final_stats.sort_values(["Çift Nöbet Sayısı", "Öğretmen"], ascending=[False, True], key=lambda column: column.astype(str).str.casefold() if column.name == "Öğretmen" else column)
            elif sort_choice.startswith("Bölüm: "):
                selected_place = sort_choice[len("Bölüm: "):]
                final_stats = final_stats.sort_values([selected_place, "Öğretmen"], ascending=[False, True], key=lambda column: column.astype(str).str.casefold() if column.name == "Öğretmen" else column)
            else:
                final_stats = final_stats.sort_values("Öğretmen", key=lambda column: column.astype(str).str.casefold())
            final_stats.insert(0, "No", range(1, len(final_stats) + 1))
            priority_column = (
                selected_place if sort_choice.startswith("Bölüm: ")
                else "Çift Nöbet Sayısı" if sort_choice == "Çift Nöbet Sayısına Göre"
                else None
            )
            if priority_column in final_stats.columns:
                reordered_columns = ["No", "Öğretmen", priority_column] + [
                    column for column in final_stats.columns
                    if column not in {"No", "Öğretmen", priority_column}
                ]
                final_stats = final_stats[reordered_columns]
            # Her ekran genişliğinde ilk iki tanımlayıcı sütunu görünür tut.
            stats_column_config = {
                "No": st.column_config.NumberColumn("No", width=36, pinned=True, alignment="center"),
                "Öğretmen": st.column_config.TextColumn("Öğretmen", width=160, pinned=True),
            }
            for numeric_column in final_stats.select_dtypes(include="number").columns:
                if numeric_column != "No":
                    stats_column_config[numeric_column] = st.column_config.NumberColumn(
                        str(numeric_column), format="%d", alignment="center"
                    )
            with st.container(border=True):
                st.dataframe(
                    final_stats, use_container_width=True, hide_index=True,
                    column_config=stats_column_config,
                )
        else:
            st.warning("Henüz sistemde işlenmiş nöbet verisi bulunmuyor.")

        st.subheader("Müdür Yardımcısı Nöbet İstatistikleri")
        deputy_totals = {}
        for entry in st.session_state.mudur_yardimcisi_gecmisi.values():
            assignments_by_day = entry.get("assignments", {})
            for day_names in assignments_by_day.values():
                for name in set(day_names):
                    deputy_totals[name] = deputy_totals.get(name, 0) + 1
        if deputy_totals:
            deputy_stats = pd.DataFrame([
                {"Müdür Yardımcısı": name, "Toplam Görev Günü": count}
                for name, count in deputy_totals.items()
            ]).sort_values(["Toplam Görev Günü", "Müdür Yardımcısı"], ascending=[False, True])
            deputy_stats.insert(0, "No", range(1, len(deputy_stats) + 1))
            st.dataframe(
                deputy_stats,
                use_container_width=True,
                hide_index=True,
                column_config={"No": st.column_config.NumberColumn("No", width="small")},
            )
        else:
            st.info("Müdür yardımcısı görev geçmişi henüz yok.")

save_app_data()
if st.session_state.get("_github_storage_error"):
    st.warning(
        "GitHub kayıt işlemi tamamlanamadı. Bu oturumdaki veriler yalnızca geçici yerel dosyaya yazılabilir. "
        f"Ayarları kontrol edin. Ayrıntı: {st.session_state['_github_storage_error']}"
    )
st.markdown('<div class="app-footer">KILIÇ BİLİŞİM</div>', unsafe_allow_html=True)
