import hashlib
import hmac
import io
import json
import os
import random
import re
import secrets
import shutil
import smtplib
import time
from datetime import datetime
from email.message import EmailMessage
from functools import wraps
from urllib.parse import quote, unquote
from flask import (
    Flask,
    jsonify,
    redirect,
    request,
    send_file,
    send_from_directory,
    session,
    url_for,
)

try:
    import openpyxl
    from openpyxl.styles import Alignment, Font, PatternFill

    HAS_OPENPYXL = True
except Exception:
    HAS_OPENPYXL = False

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DATA_DIR = os.path.join(BASE_DIR, "emlak_veri")
MEDIA_ROOT = os.path.join(DATA_DIR, "medya")
DB_FILE = os.path.join(DATA_DIR, "kayitlar.json")
DEMANDS_FILE = os.path.join(DATA_DIR, "talepler.json")
USERS_FILE = os.path.join(DATA_DIR, "users.json")
MAX_PHOTOS = 100

# --- 5G / GUVENLIK / GMAIL AYARLARI (Ortam degiskenleri ile override edilebilir) ---
MASTER_ACCESS_CODE = os.environ.get("EMLAK_MASTER_CODE", "GOKHAN-2026")
SMTP_SENDER = os.environ.get("EMLAK_SMTP_EMAIL", "")
SMTP_APP_PASSWORD = os.environ.get("EMLAK_SMTP_PASSWORD", "")
PUBLIC_5G_URL = os.environ.get("EMLAK_PUBLIC_URL", "")
OTP_TTL_SECONDS = 300
BYPASS_SMTP_OTP = os.environ.get("EMLAK_BYPASS_OTP", "1") == "1"

EXCEL_SHEETS = [
    "Satılık 1+0 daire",
    "Satılık 1+1 daire",
    "Satılık 2+1 daire",
    "Satılık 3+1 daire",
    "Satılık 4+1 daire",
    "Satılık villa",
    "Satılık bitişik nizam villa",
    "Kiralık 1+0 daire",
    "Kiralık 1+1 daire",
    "Kiralık 2+1 daire",
    "Kiralık 3+1 daire",
    "Kiralık 4+1 daire",
    "Kiralık villa",
    "Kiralık bitişik nizam villa",
    "Satılık dükkan",
    "Kiralık dükkan",
    "Satılık arsa",
]

UNITS = [
    "1+0 daire",
    "1+1 daire",
    "2+1 daire",
    "3+1 daire",
    "4+1 daire",
    "villa",
    "bitişik nizam villa",
]

HEATING_OPTIONS = [
    "Klima",
    "Kat kaloriferli",
    "Soba",
    "Yerden ısıtmalı",
    "Güneş enerjili",
    "Isı pompalı",
]
FACADE_OPTIONS = ["Doğu", "Batı", "Kuzey", "Güney"]
VIEW_OPTIONS = ["Doğa manzaralı", "Dağ manzaralı", "Deniz manzaralı", "Şehir manzaralı"]

LOCATION_DATA = {
    "Aydın": {
        "Bozdoğan": ["Alamut", "Altıntaş", "Çarşı", "Hışımlar", "Kemer", "Yazıkent", "Yeni"],
        "Buharkent": ["Camikebir", "Ericek", "Feslek", "Gelenbe", "Kızıldere", "Menderes", "Ortakçı", "Zafer"],
        "Çine": ["Cumhuriyet", "Evciler", "Hamitabat", "Karakollar", "Sarıköy", "Soğancılar", "Şevketiye", "Yeni", "Yeniköy"],
        "Didim": [
            "Akbük",
            "Akköy",
            "Akyeniköy",
            "Altınkum",
            "Balat",
            "Batıköy",
            "Çamlık",
            "Cumhuriyet",
            "Denizköy",
            "Efeler",
            "Fevzipaşa",
            "Hisar",
            "Mavişehir",
            "Mersindere",
            "Yalıköy",
            "Yeni",
        ],
        "Efeler": [
            "Adnan Menderes",
            "Ata",
            "Cumhuriyet",
            "Çeştepe",
            "Dalama",
            "Efeler",
            "Fatih",
            "Girne",
            "Güzelhisar",
            "Kurtuluş",
            "Mimar Sinan",
            "Osman Yozgatlı",
            "Ovaeymir",
            "Tepecik",
            "Umurlu",
            "Zafer",
        ],
        "Germencik": ["Abdurrahmanlar", "Alangüllü", "Balatçık", "Camikebir", "Hıdırbeyli", "İstasyon", "Mursallı", "Neşetiye", "Ortaklar", "Park", "Yeni"],
        "İncirliova": ["Acarlar", "Cumhuriyet", "Hürriyet", "İstiklal", "Kurtuluş", "Sandıklı", "Zafer"],
        "Karacasu": ["Ataeymir", "Cuma", "Geyre", "Yaykın", "Yenice"],
        "Karpuzlu": ["Cumhuriyet", "Orta", "Tekeler", "Yeni"],
        "Koçarlı": ["Bıyıklı", "Orta", "Yeni", "Yeniköy"],
        "Köşk": ["Altıeylül", "Başçayır", "Cumhuriyet", "Soğukkuyu", "Yeni"],
        "Kuşadası": ["Caferli", "Camiatik", "Camikebir", "Cumhuriyet", "Çınarköy", "Dağ", "Davutlar", "Değirmendere", "Güzelçamlı", "Kadıkalesi", "Kadınlar Denizi", "Karaova", "Kirazlı", "Soğucak", "Türkmen", "Yavansu", "Yaylaköy", "Yeni", "Yeniköy"],
        "Kuyucak": ["Başaran", "Cumhuriyet", "Horsunlu", "Kurtuluş", "Pamukören", "Yamalak", "Yeni"],
        "Nazilli": ["Akpınar", "Aksu", "Altıntaş", "Apaklar", "Arslanlı", "Aşağıörencik", "Aşağıyakacık", "Aydoğdu", "Bağcıllı", "Bayındır", "Beğerli", "Bekirler", "Bereketli", "Bozyurt", "Cumhuriyet", "Çapahasan", "Çatak", "Çaylı", "Çobanlar", "Dallıca", "Demirciler", "Dereağzı", "Derebaşı", "Dualar", "Dumlupınar", "Durasıllı", "Hamidiye", "Hamzallı", "Hasköy", "Haydarlı", "Hisarcık", "İsabeyli", "Karaçay", "Pirlibey", "Sümer", "Turan", "Yeni", "Yeşil", "Yıldıztepe", "Zafer"],
        "Söke": ["Akçakonak", "Atatürk", "Atburgazı", "Bağarası", "Cumhuriyet", "Çeltikçi", "Fevzipaşa", "Güllübahçe", "Kemalpaşa", "Konak", "Sarıkemer", "Savuca", "Sazlı", "Yenicamii", "Yenidoğan", "Yenikent"],
        "Sultanhisar": ["Atça", "Kurtuluş", "Yeni", "Zafer"],
        "Yenipazar": ["Çarşı", "Hükümet", "Karacaören", "Yeni"],
    },
    "Muğla": {
        "Bodrum": ["Akçaalan", "Akyarlar", "Bitez", "Çarşı", "Göltürkbükü", "Gümbet", "Gümüşlük", "Gündoğan", "Güvercinlik", "Konacık", "Mazıköy", "Mumcular", "Ortakent", "Peksimet", "Türkbükü", "Türkkuyusu", "Turgutreis", "Umurça", "Yalı", "Yalıkavak", "Yakaköy"],
        "Dalaman": ["Altıntaş", "Atakent", "Bezkese", "Cumhuriyet", "Ege", "Hürriyet", "Karaçalı", "Kargınkürü", "Merkez"],
        "Datça": ["Emecik", "İskele", "Kızlan", "Reşadiye", "Yaka"],
        "Fethiye": ["Akarca", "Babataşı", "Bozyer", "Cami", "Çalış", "Çamköy", "Çatalarık", "Çenger", "Çiftlik", "Eldirek", "Esenköy", "Faralya", "Foça", "Göcek", "Gökben", "Gökçeovacık", "Hisarönü", "İncirköy", "İnlice", "Karaağaç", "Karacaören", "Karagedik", "Karagözler", "Karakeçililer", "Karaçulha", "Kargı", "Kayaköy", "Kesikkapı", "Kızılbel", "Koruköy", "Menteşeoğlu", "Nif", "Ölüdeniz", "Patlangıç", "Pazaryeri", "Söğütlü", "Taşyaka", "Tuzla", "Yakacık", "Yanıklar", "Yeni", "Yenimahalle", "Yeşilüzümlü"],
        "Kavaklıdere": ["Bakırcılar", "Çamlıbel", "Çamlıyurt", "Çavdır", "Çayboyu", "Derebağ", "Kurucaova", "Menteşe", "Nebiler", "Ortaköy", "Salkım", "Yeşilköy"],
        "Köyceğiz": ["Beyobası", "Döğüşbelen", "Gülpınar", "Hamitköy", "Köyceğiz", "Otmanlar", "Toparlar", "Ula", "Ulucami", "Yangı", "Yeni", "Yeniköy", "Zeytinalanı"],
        "Marmaris": ["Adaköy", "Armutalan", "Beldibi", "Bozburun", "Çıldır", "Hisarönü", "İçmeler", "Kemalpaşa", "Kemeraltı", "Orhaniye", "Selimiye", "Siteler", "Söğüt", "Tepe", "Turunç"],
        "Menteşe": ["Akçaova", "Akkaya", "Bayır", "Emirbeyazıt", "Kafaca", "Kiramettin", "Kötekli", "Muslihittin", "Orhaniye", "Ortaköy", "Yenice", "Yeniköy", "Yerkesik", "Yeşilyurt"],
        "Milas": [
            "Ağaçlıhüyük",
            "Ahmetçavuş-Hayıtlı",
            "Akçakaya",
            "Akçalı",
            "Akkovanlık",
            "Akyol",
            "Alaçam",
            "Alatepe",
            "Bafa",
            "Bağdamları",
            "Beçin",
            "Boğaziçi",
            "Burgaz",
            "Cumhuriyet",
            "Damlıboğaz",
            "Danişment",
            "Demirciler",
            "Dereköy",
            "Derince",
            "Dibekdere",
            "Dörttepe",
            "Eğridere",
            "Ekinanbarı",
            "Ekindere",
            "Emek",
            "Epçe",
            "Etrenli",
            "Fesliğen",
            "Firuzpaşa-Gazipaşa",
            "Güllük",
            "Hacıabti",
            "Hacıahmetler",
            "Hacıilyas",
            "Hasanlar",
            "Hisarbaşı-Hoca Bedrettin",
            "Hisarcık",
            "Hüsamlar",
            "İçme",
            "İkizköy",
            "İkiztaş",
            "İsmetpaşa",
            "Kazıklı",
            "Kırcağız",
            "Kıyıkışlacık",
            "Kızılağaç",
            "Koru",
            "Menteş",
            "Meşelik",
            "Olukbaşı",
            "Ortaköy",
            "Ovakışlacık",
            "Ören",
            "Pınararası",
            "Pınarcık",
            "Pınarköy",
            "Sakarkaya",
            "Sarıkaya",
            "Savran",
            "Sekköy",
            "Selimiye",
            "Söğütçük",
            "Şenköy",
            "Şevketiye",
            "Tuzabat",
            "Türkevleri",
            "Yakaköy",
            "Yaşyer",
            "Yoğunoluk",
            "Yusufca",
        ],
        "Ortaca": ["Arıkbaşı", "Atatürk", "Bahçelievler", "Beşköprü", "Çaylı", "Dalyan", "Dikmekavak", "Ekşiliyurt", "Eskiköy", "Güzelyurt", "Karaburun", "Kemaliye", "Okçular"],
        "Seydikemer": ["Arsaköy", "Bekçiler", "Ceylan", "Çaltılar", "Çaykenarı", "Eşen", "Gerişburnu", "Gölbent", "Güneşli", "Kabaağaç", "Kadıköy", "Karadere", "Karaköy", "Kayacık", "Kumluova", "Ortaköy", "Ören", "Saklıkent", "Seki", "Yakaköy", "Zorlar"],
        "Ula": ["Akyaka", "Alpaslan", "Ayazkayı", "Demirtaş", "Gökçe", "Gökova", "Karabörtlen", "Kızılağaç", "Kızılyaka", "Köprübaşı", "Yeni"],
        "Yatağan": ["Akyol", "Atatürk", "Bencik", "Bozüyük", "Cumhuriyet", "Konak", "Madenler", "Turgut", "Yenimahalle"],
    },
}

os.makedirs(MEDIA_ROOT, exist_ok=True)
app = Flask(__name__)
app.secret_key = os.environ.get("EMLAK_SECRET_KEY", secrets.token_hex(32))

PENDING_OTP: dict[str, dict] = {}


def safe_return_url(candidate: str | None, fallback: str) -> str:
    if not candidate:
        return fallback
    val = unquote(candidate).strip()
    if val.startswith("/") and not val.startswith("//"):
        return val
    return fallback


def load_list(path):
    if not os.path.exists(path):
        return []
    try:
        with open(path, "r", encoding="utf-8") as f:
            data = json.load(f)
            return data if isinstance(data, list) else []
    except Exception:
        return []


def save_list(path, data):
    os.makedirs(os.path.dirname(path), exist_ok=True)
    with open(path, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)


def hash_password(password: str, salt: str | None = None) -> str:
    salt = salt or secrets.token_hex(16)
    digest = hashlib.pbkdf2_hmac("sha256", password.encode("utf-8"), salt.encode("utf-8"), 120_000).hex()
    return f"{salt}${digest}"


def verify_password(password: str, stored: str) -> bool:
    if "$" not in stored:
        return False
    salt, digest = stored.split("$", 1)
    check = hashlib.pbkdf2_hmac("sha256", password.encode("utf-8"), salt.encode("utf-8"), 120_000).hex()
    return hmac.compare_digest(digest, check)


def send_gmail_otp(to_email: str, full_name: str, code: str) -> tuple[bool, str]:
    if not SMTP_SENDER or not SMTP_APP_PASSWORD:
        return False, "Gmail SMTP ayarlı değil (EMLAK_SMTP_EMAIL ve EMLAK_SMTP_PASSWORD ortam değişkenlerini tanımlayın)."
    clean_password = re.sub(r"\s+", "", SMTP_APP_PASSWORD)
    msg = EmailMessage()
    msg["Subject"] = "Emlak Programı — Gmail Doğrulama Kodu"
    msg["From"] = SMTP_SENDER
    msg["To"] = to_email
    msg.set_content(
        f"Merhaba {full_name},\n\n"
        f"Emlak Programı giriş doğrulama kodunuz: {code}\n"
        f"Bu kod 5 dakika geçerlidir.\n"
    )
    errors = []
    try:
        with smtplib.SMTP("smtp.gmail.com", 587, timeout=15) as smtp:
            smtp.ehlo()
            smtp.starttls()
            smtp.ehlo()
            smtp.login(SMTP_SENDER, clean_password)
            smtp.send_message(msg)
        return True, "Doğrulama kodu Gmail adresinize gönderildi."
    except Exception as e:
        errors.append(f"587/STARTTLS: {e}")

    try:
        with smtplib.SMTP_SSL("smtp.gmail.com", 465, timeout=15) as smtp:
            smtp.login(SMTP_SENDER, clean_password)
            smtp.send_message(msg)
        return True, "Doğrulama kodu Gmail adresinize gönderildi."
    except Exception as e:
        errors.append(f"465/SSL: {e}")

    return False, "Gmail gönderimi başarısız (" + " | ".join(errors) + ")"


def login_required(f):
    @wraps(f)
    def decorated(*args, **kwargs):
        if not session.get("auth_user"):
            return redirect(url_for("login_page"))
        return f(*args, **kwargs)

    return decorated


def parse_price(val):
    if val is None:
        return None
    s = str(val).replace("TL", "").replace("tl", "").replace(" ", "").strip()
    if not s:
        return None
    if "." in s and "," in s:
        s = s.replace(".", "").replace(",", ".")
    elif s.count(".") > 1 or ("." in s and len(s.split(".")[-1]) == 3):
        s = s.replace(".", "")
    else:
        s = s.replace(",", ".")
    try:
        return float(s)
    except ValueError:
        return None


def format_price_tr(val):
    p = parse_price(val)
    if p is not None:
        return f"{int(p):,}".replace(",", ".") + " TL"
    return str(val or "-").strip() or "-"


def sanitize_sheet_name(name):
    cleaned = re.sub(r"[\\/?*:\[\]]", "-", name).strip()
    return cleaned[:31] or "Sayfa"


def map_record_to_sheet(rec):
    kategori = str(rec.get("kategori", "")).lower()
    birim = str(rec.get("birim", "")).lower()
    if "dükkan" in kategori or "dükkan" in birim:
        return "Kiralık dükkan" if "kiralık" in kategori else "Satılık dükkan"
    if "arsa" in kategori or "arsa" in birim:
        return "Satılık arsa"
    prefix = "Kiralık" if "kiralık" in kategori else "Satılık"
    for label in ["1+0 daire", "1+1 daire", "2+1 daire", "3+1 daire", "4+1 daire", "bitişik nizam villa"]:
        if label.split()[0] in birim or label in birim:
            return f"{prefix} {label}"
    return f"{prefix} villa"


def compute_inventory_counts(records: list[dict]) -> dict[str, int]:
    counts = {
        "Satılık Konut": 0,
        "Kiralık Konut": 0,
        "Satılık Dükkan": 0,
        "Kiralık Dükkan": 0,
        "Satılık Arsa": 0,
    }
    for r in records:
        kat = r.get("kategori", "")
        if kat in counts:
            counts[kat] += 1
    return counts


BASE_CSS = """
<style>
  * { box-sizing: border-box; }
  body { margin: 0; font-family: 'Segoe UI', system-ui, sans-serif; background: #eef2f5; color: #16202a; }
  .wrap { max-width: 1120px; margin: 0 auto; padding: 14px; }
  .title { text-align: center; font-size: 24px; font-weight: 700; margin: 6px 0 16px; }
  .topbar { display: flex; align-items: center; gap: 12px; flex-wrap: wrap; margin-bottom: 14px; }
  .back-btn { background: #fff; color: #16202a; border: 1px solid #cbd5e1; padding: 9px 14px; border-radius: 6px; text-decoration: none; font-weight: 700; }
  .page-title { font-size: 20px; font-weight: 700; color: #0f5c4c; }
  .home-grid { display: grid; grid-template-columns: repeat(2, 1fr); gap: 14px; }
  .home-btn { display: flex; align-items: center; justify-content: center; min-height: 88px; border-radius: 6px; color: #fff; font-size: 19px; font-weight: 700; text-decoration: none; padding: 14px; text-align: center; }
  .home-btn.span2 { grid-column: 1 / -1; }
  .unit-grid { display: grid; grid-template-columns: repeat(2, 1fr); gap: 12px; }
  @media (min-width: 768px) { .unit-grid { grid-template-columns: repeat(4, 1fr); } }
  .unit-card { background: #fff; border: 1px solid #cbd5e1; border-radius: 6px; min-height: 120px; display: flex; align-items: center; justify-content: center; text-decoration: none; color: #16202a; font-weight: 700; font-size: 16px; padding: 12px; text-align: center; }
  .box { background: #fff; border: 1px solid #cbd5e1; border-radius: 6px; padding: 12px; margin-bottom: 12px; }
  .box-title { font-weight: 700; font-size: 14px; margin-bottom: 8px; color: #0f172a; }
  .sub-box { background: #f8fafc; border: 1px solid #cbd5e1; border-radius: 6px; padding: 10px; margin-top: 8px; }
  .grid4 { display: grid; grid-template-columns: 1fr; gap: 10px; }
  @media (min-width: 720px) { .grid4 { grid-template-columns: repeat(4, 1fr); } }
  .grid3 { display: grid; grid-template-columns: 1fr; gap: 10px; }
  @media (min-width: 720px) { .grid3 { grid-template-columns: 2fr 1fr 1fr; } }
  .stat-grid { display: grid; grid-template-columns: repeat(2, 1fr); gap: 10px; }
  @media (min-width: 720px) { .stat-grid { grid-template-columns: repeat(5, 1fr); } }
  .stat-card { background: #f8fafc; border: 1px solid #cbd5e1; border-radius: 6px; padding: 12px; text-align: center; }
  .stat-num { font-size: 24px; font-weight: 800; color: #0f5c4c; }
  label { display: block; font-size: 12px; font-weight: 700; color: #475569; margin-bottom: 4px; }
  input, select, textarea { width: 100%; padding: 9px 10px; border: 1px solid #cbd5e1; border-radius: 4px; font-size: 14px; background: #fff; }
  .checks { display: flex; flex-wrap: wrap; gap: 10px; }
  .checks label { display: inline-flex; align-items: center; gap: 5px; font-weight: 600; color: #16202a; margin: 0; }
  .checks input[type=checkbox], .radio-row input[type=radio] { width: auto; }
  .radio-row { display: flex; gap: 14px; align-items: center; padding-top: 6px; }
  .btn { border: none; border-radius: 4px; color: #fff; font-weight: 700; padding: 10px 16px; cursor: pointer; font-size: 14px; text-decoration: none; display: inline-block; }
  .btn-green { background: #0f5c4c; }
  .btn-blue { background: #1d4ed8; }
  .btn-purple { background: #5b21b6; }
  .btn-red { background: #dc2626; }
  .btn-amber { background: #d97706; }
  .table-wrap { overflow-x: auto; }
  table { width: 100%; border-collapse: collapse; font-size: 13px; }
  th, td { border: 1px solid #e2e8f0; padding: 8px; text-align: left; white-space: nowrap; }
  th { background: #f8fafc; }
  .thumbs { display: flex; gap: 8px; overflow-x: auto; margin-top: 8px; }
  .thumbs img { height: 110px; border-radius: 4px; }
  .flash { background: #dcfce7; color: #166534; padding: 10px 12px; border-radius: 6px; margin-bottom: 12px; font-weight: 600; }
  .err { background: #fee2e2; color: #991b1b; padding: 10px 12px; border-radius: 6px; margin-bottom: 12px; font-weight: 600; }
</style>
"""


@app.route("/giris", methods=["GET", "POST"])
def login_page():
    msg = ""
    err = ""
    step = request.form.get("step", "send_otp") if request.method == "POST" else "send_otp"
    form_data = {
        "ad": request.form.get("ad", "").strip(),
        "soyad": request.form.get("soyad", "").strip(),
        "gmail": request.form.get("gmail", "").strip().lower(),
        "sifre": request.form.get("sifre", ""),
        "erisim_sifresi": request.form.get("erisim_sifresi", ""),
    }

    if request.method == "POST":
        action = request.form.get("action", "send_otp")
        if action == "send_otp":
            if not (form_data["ad"] and form_data["soyad"] and form_data["gmail"] and form_data["sifre"] and form_data["erisim_sifresi"]):
                err = "Ad, Soyad, Gmail, kendi şifren ve erişim şifresi zorunludur."
            elif not hmac.compare_digest(form_data["erisim_sifresi"], MASTER_ACCESS_CODE):
                err = "Erişim şifresi hatalı."
            elif BYPASS_SMTP_OTP:
                users = load_list(USERS_FILE)
                existing = next((u for u in users if u.get("gmail") == form_data["gmail"]), None)
                if existing:
                    if not verify_password(form_data["sifre"], existing.get("password_hash", "")):
                        err = "Bu Gmail için girdiğiniz kişisel şifre hatalı."
                    else:
                        existing["ad"] = form_data["ad"]
                        existing["soyad"] = form_data["soyad"]
                        existing["last_login"] = datetime.now().strftime("%d.%m.%Y %H:%M")
                        save_list(USERS_FILE, users)
                        session["auth_user"] = {"ad": existing["ad"], "soyad": existing["soyad"], "gmail": existing["gmail"]}
                        return redirect(url_for("home"))
                else:
                    user_rec = {
                        "ad": form_data["ad"],
                        "soyad": form_data["soyad"],
                        "gmail": form_data["gmail"],
                        "password_hash": hash_password(form_data["sifre"]),
                        "created_at": datetime.now().strftime("%d.%m.%Y %H:%M"),
                        "last_login": datetime.now().strftime("%d.%m.%Y %H:%M"),
                    }
                    users.append(user_rec)
                    save_list(USERS_FILE, users)
                    session["auth_user"] = {"ad": user_rec["ad"], "soyad": user_rec["soyad"], "gmail": user_rec["gmail"]}
                    return redirect(url_for("home"))
            else:
                code = f"{random.randint(100000, 999999)}"
                PENDING_OTP[form_data["gmail"]] = {
                    "code": code,
                    "expires": time.time() + OTP_TTL_SECONDS,
                    "ad": form_data["ad"],
                    "soyad": form_data["soyad"],
                    "password_hash": hash_password(form_data["sifre"]),
                }
                ok, info = send_gmail_otp(form_data["gmail"], f"{form_data['ad']} {form_data['soyad']}", code)
                if ok:
                    msg = info
                    step = "verify_otp"
                else:
                    err = info
        elif action == "verify_otp":
            otp_input = request.form.get("otp_code", "").strip()
            pending = PENDING_OTP.get(form_data["gmail"])
            if not pending or time.time() > pending["expires"]:
                err = "Doğrulama kodunun süresi doldu veya bulunamadı. Tekrar kod isteyin."
            elif not hmac.compare_digest(otp_input, pending["code"]):
                err = "Gmail doğrulama kodu hatalı."
            else:
                users = load_list(USERS_FILE)
                existing = next((u for u in users if u.get("gmail") == form_data["gmail"]), None)
                if existing:
                    if not verify_password(form_data["sifre"], existing.get("password_hash", "")):
                        err = "Bu Gmail için girdiğiniz kişisel şifre hatalı."
                    else:
                        existing["ad"] = pending["ad"]
                        existing["soyad"] = pending["soyad"]
                        existing["last_login"] = datetime.now().strftime("%d.%m.%Y %H:%M")
                        save_list(USERS_FILE, users)
                        PENDING_OTP.pop(form_data["gmail"], None)
                        session["auth_user"] = {"ad": existing["ad"], "soyad": existing["soyad"], "gmail": existing["gmail"]}
                        return redirect(url_for("home"))
                else:
                    user_rec = {
                        "ad": pending["ad"],
                        "soyad": pending["soyad"],
                        "gmail": form_data["gmail"],
                        "password_hash": pending["password_hash"],
                        "created_at": datetime.now().strftime("%d.%m.%Y %H:%M"),
                        "last_login": datetime.now().strftime("%d.%m.%Y %H:%M"),
                    }
                    users.append(user_rec)
                    save_list(USERS_FILE, users)
                    PENDING_OTP.pop(form_data["gmail"], None)
                    session["auth_user"] = {"ad": user_rec["ad"], "soyad": user_rec["soyad"], "gmail": user_rec["gmail"]}
                    return redirect(url_for("home"))
                step = "verify_otp"

    otp_box = ""
    if step == "verify_otp" and not BYPASS_SMTP_OTP:
        otp_box = """
        <div style="margin-top:12px">
          <label>Gmail'e Gelen Doğrulama Kodu</label>
          <input name="otp_code" placeholder="6 haneli kod" required>
          <button class="btn btn-green" type="submit" name="action" value="verify_otp" style="width:100%;margin-top:10px">Doğrula ve Giriş Yap</button>
        </div>
        """

    btn_label = "Erişim Şifresi ile Giriş Yap (Test Modu)" if BYPASS_SMTP_OTP else "Gmail'e Doğrulama Kodu Gönder"

    return f"""<!doctype html><html lang="tr"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
    <title>Giriş — Emlak Programı</title>{BASE_CSS}</head><body><div class="wrap" style="max-width:480px;margin-top:28px">
    <div class="box">
      <div class="title" style="font-size:20px">Emlak Programı Giriş</div>
      {"<div class='flash'>" + msg + "</div>" if msg else ""}
      {"<div class='err'>" + err + "</div>" if err else ""}
      <form method="post">
        <input type="hidden" name="step" value="{step}">
        <label>Ad</label><input name="ad" value="{form_data['ad']}" required>
        <label style="margin-top:8px">Soyad</label><input name="soyad" value="{form_data['soyad']}" required>
        <label style="margin-top:8px">Gmail Adresi</label><input type="email" name="gmail" value="{form_data['gmail']}" required>
        <label style="margin-top:8px">Kendi Şifren</label><input type="password" name="sifre" value="{form_data['sifre']}" required>
        <label style="margin-top:8px">Yetkili Erişim Şifresi (Verilen Şifre)</label><input type="password" name="erisim_sifresi" value="{form_data['erisim_sifresi']}" required>
        <button class="btn btn-purple" type="submit" name="action" value="send_otp" style="width:100%;margin-top:12px">{btn_label}</button>
        {otp_box}
      </form>
    </div></div></body></html>"""


@app.route("/cikis")
def logout_page():
    session.clear()
    return redirect(url_for("login_page"))


@app.route("/")
@login_required
def home():
    buttons = [
        ("Satılık Konut", "#0f5c4c", url_for("konut_menu", kategori="Satılık Konut"), False),
        ("Kiralık Konut", "#1d4ed8", url_for("konut_menu", kategori="Kiralık Konut"), False),
        ("Satılık Dükkan", "#b45309", url_for("property_form", kategori="Satılık Dükkan", birim="Dükkan"), False),
        ("Kiralık Dükkan", "#0369a1", url_for("property_form", kategori="Kiralık Dükkan", birim="Dükkan"), False),
        ("Satılık Arsa", "#854d0e", url_for("property_form", kategori="Satılık Arsa", birim="Arsa"), False),
        ("Müşteri Talebi", "#5b21b6", url_for("demands_page"), False),
        ("Veri Aktar", "#0f766e", url_for("inventory_export_page"), True),
    ]
    user = session.get("auth_user", {})
    msg = request.args.get("msg", "")
    tunnel_note = f" · 5G Bağlantı: {PUBLIC_5G_URL}" if PUBLIC_5G_URL else ""
    html = f"""<!doctype html><html lang="tr"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
    <title>Gökhan Turan Emlak Programı</title>{BASE_CSS}</head><body><div class="wrap">
    <div class="topbar" style="justify-content:space-between">
      <div class="title" style="margin:0;text-align:left">Gökhan Turan Emlak Programı</div>
      <div style="font-size:13px">{user.get('ad','')} {user.get('soyad','')}{tunnel_note} · <a href="{url_for('logout_page')}">Çıkış</a></div>
    </div>
    {"<div class='flash'>" + msg + "</div>" if msg else ""}
    <div class="home-grid">
      {"".join(f'<a class="home-btn {"span2" if span2 else ""}" style="background:{bg}" href="{href}">{label}</a>' for label, bg, href, span2 in buttons)}
    </div></div></body></html>"""
    return html


@app.route("/konut/<path:kategori>")
@login_required
def konut_menu(kategori):
    cards = "".join(
        f'<a class="unit-card" href="{url_for("property_form", kategori=kategori, birim=u)}">{u}</a>'
        for u in UNITS
    )
    return f"""<!doctype html><html lang="tr"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
    <title>{kategori}</title>{BASE_CSS}</head><body><div class="wrap">
    <div class="topbar"><a class="back-btn" href="{url_for('home')}">← Ana Menü</a><div class="page-title">{kategori}</div></div>
    <div class="unit-grid">{cards}</div></div></body></html>"""


@app.route("/form", methods=["GET", "POST"])
@login_required
def property_form():
    kategori = request.values.get("kategori", "Satılık Konut")
    birim = request.values.get("birim", "1+0 daire")
    is_simple = birim in ("Arsa", "Dükkan")
    records = load_list(DB_FILE)
    msg = request.args.get("msg", "")

    if request.method == "POST":
        rec_id = str(int(datetime.now().timestamp() * 1000))
        rec_dir = os.path.join(MEDIA_ROOT, rec_id)
        os.makedirs(rec_dir, exist_ok=True)

        saved_photos = []
        for idx, file in enumerate(request.files.getlist("photos")[:MAX_PHOTOS]):
            if file and file.filename:
                ext = os.path.splitext(file.filename)[1].lower() or ".jpg"
                dst = os.path.join(rec_dir, f"foto_{idx+1:03d}{ext}")
                file.save(dst)
                saved_photos.append(dst)

        saved_video = ""
        vid = request.files.get("video")
        if vid and vid.filename:
            ext = os.path.splitext(vid.filename)[1].lower() or ".mp4"
            dst = os.path.join(rec_dir, f"video{ext}")
            vid.save(dst)
            saved_video = dst

        rec = {
            "id": rec_id,
            "tarih": datetime.now().strftime("%d.%m.%Y %H:%M"),
            "kategori": kategori,
            "birim": birim,
            "sahip_ad": request.form.get("sahip_ad", "").strip(),
            "sahip_tel": request.form.get("sahip_tel", "").strip(),
            "adres": request.form.get("adres", "").strip(),
            "fiyat": request.form.get("fiyat", "").strip(),
            "il": request.form.get("il", "Aydın").strip(),
            "ilce": request.form.get("ilce", "").strip(),
            "mahalle": request.form.get("mahalle", "").strip(),
            "ada_parsel": request.form.get("ada_parsel", "").strip(),
            "tasinmaz_no": request.form.get("tasinmaz_no", "").strip(),
            "yetki_bitis": request.form.get("yetki_bitis", "").strip(),
            "tapu": request.form.get("tapu", ""),
            "takas": request.form.get("takas", "Hayır"),
            "arsa_m2": request.form.get("arsa_m2", "").strip(),
            "brut_m2": request.form.get("brut_m2", "").strip(),
            "net_m2": request.form.get("net_m2", "").strip(),
            "bina_yasi": request.form.get("bina_yasi", "").strip(),
            "kat_sayisi": request.form.get("kat_sayisi", "").strip(),
            "kat": request.form.get("kat", "").strip(),
            "banyo": request.form.get("banyo", "").strip(),
            "mutfak": request.form.get("mutfak", "Kapalı Mutfak"),
            "kullanim": request.form.get("kullanim", "Boş"),
            "asansor": request.form.get("asansor", "Var"),
            "otopark": request.form.get("otopark", "Var"),
            "esyali": request.form.get("esyali", "Hayır"),
            "isitma": request.form.getlist("isitma"),
            "cephe": request.form.getlist("cephe"),
            "manzara": request.form.getlist("manzara"),
            "not": request.form.get("not", "").strip(),
            "photos": saved_photos,
            "video": saved_video,
        }
        records.insert(0, rec)
        save_list(DB_FILE, records)
        msg = f"{kategori} — {birim} kaydı hafızaya alındı."

    scoped = [r for r in records if r.get("kategori") == kategori and r.get("birim") == birim]
    current_form_url = url_for("property_form", kategori=kategori, birim=birim)
    next_encoded = quote(current_form_url, safe="")

    tapu_opts = ["Kat İrtifakı", "Kat Mülkiyeti"] if birim == "Dükkan" else (
        ["Hisseli Tapu", "Müstakil Tapu"] if is_simple else ["Kat İrtifaklı", "Kat Mülkiyetli", "Hisseli Tapu", "Müstakil Tapu"]
    )
    back_url = url_for("home") if is_simple else url_for("konut_menu", kategori=kategori)
    header = kategori if is_simple else f"{'Satılık Mülk' if 'Satılık' in kategori else 'Kiralık Mülk'} — {birim}"

    rows_html = ""
    for r in scoped:
        konum = " / ".join(x for x in [r.get("il", ""), r.get("ilce", ""), r.get("mahalle", "")] if x)
        rows_html += f"""<tr>
          <td>{r.get('tarih','')}</td>
          <td>{r.get('sahip_ad','')}</td>
          <td>{konum}</td>
          <td>{format_price_tr(r.get('fiyat'))}</td>
          <td>
            <a class="btn btn-blue" href="{url_for('property_detail', rec_id=r['id'])}">Detay / Düzelt</a>
            <form method="post" action="{url_for('delete_record', rec_id=r['id'])}?next={next_encoded}" style="display:inline" onsubmit="return confirm('Mülk silinsin mi?')">
              <button class="btn btn-red" type="submit">Kayıt Sil ✓</button>
            </form>
          </td>
        </tr>"""

    delete_panel_options = "".join(
        f'<option value="{r["id"]}">{r.get("tarih","")} - {r.get("sahip_ad","-")} ({r.get("ilce","-")} / {r.get("mahalle","-")}) ({format_price_tr(r.get("fiyat"))})</option>'
        for r in scoped
    )

    extra_sections = ""
    if is_simple:
        extra_sections = """<div class="box"><div class="box-title">Arsa / Dükkan Bilgisi</div>
          <label>Metrekare (m²)</label><input name="arsa_m2"></div>"""
    else:
        heat_checks = "".join(f'<label><input type="checkbox" name="isitma" value="{h}">{h}</label>' for h in HEATING_OPTIONS)
        fac_checks = "".join(f'<label><input type="checkbox" name="cephe" value="{f}">{f}</label>' for f in FACADE_OPTIONS)
        view_checks = "".join(f'<label><input type="checkbox" name="manzara" value="{v}">{v}</label>' for v in VIEW_OPTIONS)
        extra_sections = f"""
        <div class="box"><div class="box-title">Mülk Özellikleri</div><div class="grid4">
          <div><label>Brüt m²</label><input name="brut_m2"></div>
          <div><label>Net m²</label><input name="net_m2"></div>
          <div><label>Binanın Yaşı</label><input name="bina_yasi"></div>
          <div><label>Kat Sayısı</label><input name="kat_sayisi"></div>
          <div><label>Bulunduğu Kat</label><input name="kat"></div>
          <div><label>Banyo Sayısı</label><input name="banyo"></div>
          <div><label>Mutfak</label><select name="mutfak"><option>Kapalı Mutfak</option><option>Açık Mutfak</option><option>Amerikan Mutfak</option></select></div>
          <div><label>Kullanım Durumu</label><select name="kullanim"><option>Boş</option><option>Ev Sahibi</option><option>Kiracı</option></select></div>
          <div><label>Asansör</label><select name="asansor"><option>Var</option><option>Yok</option></select></div>
          <div><label>Otopark</label><select name="otopark"><option>Var</option><option>Yok</option><option>Kapalı Otopark</option></select></div>
          <div><label>Eşyalı mı?</label><select name="esyali"><option>Hayır</option><option>Evet</option></select></div>
        </div></div>
        <div class="box"><div class="grid3">
          <div><div class="box-title">Isıtma Türü</div><div class="checks">{heat_checks}</div></div>
          <div><div class="box-title">Cephe</div><div class="checks">{fac_checks}</div></div>
          <div><div class="box-title">Manzara</div><div class="checks">{view_checks}</div></div>
        </div></div>
        <div class="box"><div class="box-title">Evin Özellikleri / Notlar</div><textarea name="not" rows="3"></textarea></div>"""

    return f"""<!doctype html><html lang="tr"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
    <title>{header}</title>{BASE_CSS}</head><body><div class="wrap">
    <div class="topbar"><a class="back-btn" href="{back_url}">← Geri</a><div class="page-title">{header}</div></div>
    {"<div class='flash'>" + msg + "</div>" if msg else ""}
    <form method="post" enctype="multipart/form-data">
      <input type="hidden" name="kategori" value="{kategori}">
      <input type="hidden" name="birim" value="{birim}">
      <div class="box"><div class="box-title">Sahip ve Tapu Bilgileri</div>
        <div class="grid4">
          <div><label>Adı Soyadı</label><input name="sahip_ad"></div>
          <div><label>Telefon</label><input name="sahip_tel"></div>
          <div><label>Adres</label><input name="adres"></div>
          <div><label>Fiyat (TL)</label><input name="fiyat"></div>
          <div><label>Şehir</label><div class="radio-row">
            <label><input type="radio" name="il" value="Aydın" checked onchange="syncIl()">Aydın</label>
            <label><input type="radio" name="il" value="Muğla" onchange="syncIl()">Muğla</label>
          </div></div>
          <div><label>İlçe</label><select id="ilce" name="ilce" onchange="syncMah()"></select></div>
          <div><label>Mahalle</label><select id="mahalle" name="mahalle"></select></div>
          <div><label>Ada / Parsel</label><input name="ada_parsel"></div>
          <div><label>Taşınmaz Numarası</label><input name="tasinmaz_no"></div>
          <div><label>Yetki Bitiş Tarihi</label><input type="date" name="yetki_bitis"></div>
          <div><label>Tapu Durumu</label><select name="tapu">{"".join(f"<option>{t}</option>" for t in tapu_opts)}</select></div>
          <div><label>Takasa Açık mı?</label><select name="takas"><option>Hayır</option><option>Evet</option><option>Değerlendirilir</option></select></div>
        </div>
      </div>
      {extra_sections}
      <div class="box"><div class="grid4">
        <div style="grid-column:span 2"><label>Fotoğraf Yükle (En fazla {MAX_PHOTOS})</label><input type="file" name="photos" accept="image/*" multiple></div>
        <div style="grid-column:span 2"><label>Video Ekle</label><input type="file" name="video" accept="video/*"></div>
      </div></div>
      <button class="btn btn-green" type="submit">Mülkü Kaydet</button>
    </form>
    <div class="box" style="margin-top:14px"><div class="box-title">Kayıtlı Mülkler ({header})</div>
      <div class="table-wrap"><table><thead><tr>
        <th>Tarih</th><th>Sahip</th><th>Konum</th><th>Fiyat</th><th>İşlem</th>
      </tr></thead><tbody>{rows_html or '<tr><td colspan="5">Henüz kayıt yok.</td></tr>'}</tbody></table></div>
      <form method="post" action="{url_for('delete_selected_record')}?next={next_encoded}" style="margin-top:12px;display:flex;gap:8px;flex-wrap:wrap" onsubmit="return confirm('Seçili hatalı kayıt silinsin mi?')">
        <select name="rec_id" style="max-width:480px">{delete_panel_options or '<option value="">Silinecek kayıt yok</option>'}</select>
        <button class="btn btn-red" type="submit">Kayıt Sil ✓</button>
      </form>
    </div></div>
    <script>
      const LOC = {json.dumps(LOCATION_DATA, ensure_ascii=False)};
      function syncIl() {{
        const il = document.querySelector('input[name="il"]:checked').value;
        const ilceSel = document.getElementById('ilce');
        const ilceler = Object.keys(LOC[il] || {{}}).sort((a,b)=>a.localeCompare(b,'tr'));
        ilceSel.innerHTML = ilceler.map(x=>`<option value="${{x}}">${{x}}</option>`).join('');
        syncMah();
      }}
      function syncMah() {{
        const il = document.querySelector('input[name="il"]:checked').value;
        const ilce = document.getElementById('ilce').value;
        const mahSel = document.getElementById('mahalle');
        const mahs = ((LOC[il]||{{}})[ilce]||[]).slice().sort((a,b)=>a.localeCompare(b,'tr'));
        mahSel.innerHTML = mahs.length
          ? mahs.map(m=>`<option value="${{m}}">${{m}}</option>`).join('')
          : '<option value="">Mahalle yok</option>';
      }}
      syncIl();
    </script></body></html>"""


@app.route("/detay/<rec_id>", methods=["GET", "POST"])
@login_required
def property_detail(rec_id):
    records = load_list(DB_FILE)
    rec = next((r for r in records if r.get("id") == rec_id), None)
    if not rec:
        return redirect(url_for("home"))
    msg = ""
    if request.method == "POST":
        rec["sahip_ad"] = request.form.get("sahip_ad", rec.get("sahip_ad", "")).strip()
        rec["sahip_tel"] = request.form.get("sahip_tel", rec.get("sahip_tel", "")).strip()
        rec["fiyat"] = request.form.get("fiyat", rec.get("fiyat", "")).strip()
        rec["adres"] = request.form.get("adres", rec.get("adres", "")).strip()
        rec["not"] = request.form.get("not", rec.get("not", "")).strip()
        save_list(DB_FILE, records)
        msg = "Kayıt güncellendi."

    imgs = "".join(
        f'<img src="{url_for("media_file", rec_id=rec_id, filename=os.path.basename(p))}" alt="">'
        for p in rec.get("photos", [])
    )
    return f"""<!doctype html><html lang="tr"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
    <title>Mülk Detayı</title>{BASE_CSS}</head><body><div class="wrap">
    <div class="topbar"><a class="back-btn" href="javascript:history.back()">← Geri</a><div class="page-title">Mülk Detayı & Düzelt</div></div>
    {"<div class='flash'>" + msg + "</div>" if msg else ""}
    <form class="box" method="post">
      <div class="grid4">
        <div><label>Adı Soyadı</label><input name="sahip_ad" value="{rec.get('sahip_ad','')}"></div>
        <div><label>Telefon</label><input name="sahip_tel" value="{rec.get('sahip_tel','')}"></div>
        <div><label>Fiyat (TL)</label><input name="fiyat" value="{rec.get('fiyat','')}"></div>
        <div><label>Adres</label><input name="adres" value="{rec.get('adres','')}"></div>
      </div>
      <div style="margin-top:8px"><label>Notlar</label><textarea name="not" rows="3">{rec.get('not','')}</textarea></div>
      <button class="btn btn-green" type="submit" style="margin-top:10px">Değişiklikleri Kaydet</button>
    </form>
    <div class="box"><div class="box-title">Medya</div><div class="thumbs">{imgs}</div></div>
    <form method="post" action="{url_for('delete_record', rec_id=rec_id)}" onsubmit="return confirm('Mülk silinsin mi?')">
      <button class="btn btn-red" type="submit">Kayıt Sil ✓</button>
    </form></div></body></html>"""


@app.route("/talepler", methods=["GET", "POST"])
@login_required
def demands_page():
    demands = load_list(DEMANDS_FILE)
    records = load_list(DB_FILE)
    cats_selected = request.form.getlist("cats") if request.method == "POST" else []
    satilik_units = request.form.getlist("satilik_units") if request.method == "POST" else []
    kiralik_units = request.form.getlist("kiralik_units") if request.method == "POST" else []
    il_selected = request.form.get("il", "").strip() if request.method == "POST" else ""
    ilce_selected = request.form.get("ilce", "").strip() if request.method == "POST" else ""
    mahalle_selected = request.form.get("mahalle", "").strip() if request.method == "POST" else ""
    min_p = parse_price(request.form.get("min_fiyat")) if request.method == "POST" else None
    max_p = parse_price(request.form.get("max_fiyat")) if request.method == "POST" else None
    action = request.form.get("action", "") if request.method == "POST" else ""
    hidden_ids = set(request.form.getlist("hidden_ids")) if request.method == "POST" else set()

    if action == "clear_pool":
        hidden_ids = {r.get("id", "") for r in records}
    elif action == "save":
        selected_units = []
        if "Satılık Konut" in cats_selected:
            selected_units.extend(satilik_units)
        if "Kiralık Konut" in cats_selected:
            selected_units.extend(kiralik_units)
        demands.insert(0, {
            "id": str(int(datetime.now().timestamp() * 1000)),
            "tarih": datetime.now().strftime("%d.%m.%Y %H:%M"),
            "ad_soyad": request.form.get("ad_soyad", "").strip(),
            "telefon": request.form.get("telefon", "").strip(),
            "il": il_selected,
            "ilce": ilce_selected,
            "mahalle": mahalle_selected,
            "kategoriler": cats_selected,
            "birimler": selected_units,
            "min_fiyat": request.form.get("min_fiyat", "").strip(),
            "max_fiyat": request.form.get("max_fiyat", "").strip(),
        })
        save_list(DEMANDS_FILE, demands)

    matched = []
    if cats_selected and action != "clear_pool":
        for r in records:
            if r.get("id") in hidden_ids:
                continue
            kat = r.get("kategori", "")
            if kat not in cats_selected:
                continue
            if kat == "Satılık Arsa" and r.get("birim") != "Arsa":
                continue
            if "Dükkan" in kat and r.get("birim") != "Dükkan":
                continue
            if kat == "Satılık Konut" and satilik_units and r.get("birim") not in satilik_units:
                continue
            if kat == "Kiralık Konut" and kiralik_units and r.get("birim") not in kiralik_units:
                continue
            if il_selected and r.get("il") != il_selected:
                continue
            if ilce_selected and r.get("ilce") != ilce_selected:
                continue
            if mahalle_selected and r.get("mahalle") != mahalle_selected:
                continue
            p = parse_price(r.get("fiyat"))
            if min_p is not None and (p is None or p < min_p):
                continue
            if max_p is not None and (p is None or p > max_p):
                continue
            matched.append(r)

    cat_opts = ["Satılık Konut", "Kiralık Konut", "Satılık Dükkan", "Kiralık Dükkan", "Satılık Arsa"]
    cat_html = "".join(
        f'<label><input type="checkbox" name="cats" value="{c}" {"checked" if c in cats_selected else ""} onchange="syncUnitBoxes()">{c}</label>'
        for c in cat_opts
    )
    satilik_unit_html = "".join(
        f'<label><input type="checkbox" name="satilik_units" value="{u}" {"checked" if u in satilik_units else ""}>{u}</label>'
        for u in UNITS
    )
    kiralik_unit_html = "".join(
        f'<label><input type="checkbox" name="kiralik_units" value="{u}" {"checked" if u in kiralik_units else ""}>{u}</label>'
        for u in UNITS
    )

    d_rows = "".join(f"""<tr>
      <td>{d.get('tarih','')}</td><td>{d.get('ad_soyad','')}</td><td>{d.get('telefon','')}</td>
      <td>{' / '.join(x for x in [d.get('il',''), d.get('ilce',''), d.get('mahalle','')] if x)}</td>
      <td>{', '.join(d.get('kategoriler',[]))}</td><td>{', '.join(d.get('birimler',[]))}</td>
      <td><form method="post" action="{url_for('delete_demand', demand_id=d['id'])}" onsubmit="return confirm('Talep silinsin mi?')">
        <button class="btn btn-red" type="submit">Kayıt Sil ✓</button></form></td>
    </tr>""" for d in demands)

    m_rows = "".join(f"""<tr>
      <td>{r.get('kategori','')}</td><td>{r.get('birim','')}</td>
      <td>{r.get('il','')} / {r.get('ilce','')} / {r.get('mahalle','')}</td>
      <td>{format_price_tr(r.get('fiyat'))}</td><td>{r.get('sahip_ad','')}</td>
      <td><a class="btn btn-blue" href="{url_for('property_detail', rec_id=r['id'])}">Detay</a></td>
    </tr>""" for r in matched)

    return f"""<!doctype html><html lang="tr"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
    <title>Müşteri Talebi</title>{BASE_CSS}</head><body><div class="wrap">
    <div class="topbar"><a class="back-btn" href="{url_for('home')}">← Ana Menü</a><div class="page-title">Müşteri Talebi & Havuz Eşleştirme</div></div>
    <form class="box" method="post">
      <div class="grid4">
        <div><label>Adı Soyadı</label><input name="ad_soyad"></div>
        <div><label>Telefon</label><input name="telefon"></div>
        <div><label>Min Fiyat (TL)</label><input name="min_fiyat"></div>
        <div><label>Max Fiyat (TL)</label><input name="max_fiyat"></div>
        <div><label>Şehir</label><select id="t_il" name="il" onchange="syncTalepIl()">
          <option value="">Tümü</option><option value="Aydın">Aydın</option><option value="Muğla">Muğla</option>
        </select></div>
        <div><label>İlçe</label><select id="t_ilce" name="ilce" onchange="syncTalepMah()"><option value="">Tümü</option></select></div>
        <div><label>Mahalle</label><select id="t_mahalle" name="mahalle"><option value="">Tümü</option></select></div>
      </div>
      <div style="margin-top:10px"><label>Talep Türü</label><div class="checks">{cat_html}</div></div>
      <div id="satilik_unit_box" class="sub-box" style="display:none">
        <div class="box-title" style="color:#0f5c4c;margin-bottom:6px">Satılık Konut Birimleri</div>
        <div class="checks">{satilik_unit_html}</div>
      </div>
      <div id="kiralik_unit_box" class="sub-box" style="display:none">
        <div class="box-title" style="color:#1d4ed8;margin-bottom:6px">Kiralık Konut Birimleri</div>
        <div class="checks">{kiralik_unit_html}</div>
      </div>
      <div style="margin-top:12px;display:flex;gap:8px;flex-wrap:wrap">
        <button class="btn btn-purple" type="submit" name="action" value="save">Talebi Kaydet & Eşleştir</button>
        <button class="btn btn-green" type="submit" name="action" value="search">Havuzda Ara</button>
        <button class="btn btn-amber" type="submit" name="action" value="clear_pool">Ekranı Temizle</button>
      </div>
    </form>
    <div class="box"><div class="box-title">Kayıtlı Müşteri Talepleri</div><div class="table-wrap"><table>
      <thead><tr><th>Tarih</th><th>Adı Soyadı</th><th>Telefon</th><th>Konum</th><th>Talep Türü</th><th>Birimler</th><th>İşlem</th></tr></thead>
      <tbody>{d_rows or '<tr><td colspan="7">Kayıtlı talep yok.</td></tr>'}</tbody></table></div></div>
    <div class="box"><div class="box-title">Havuzdaki Uygun Mülkler</div><div class="table-wrap"><table>
      <thead><tr><th>Kategori</th><th>Birim</th><th>Konum</th><th>Fiyat</th><th>Sahip</th><th>Detay</th></tr></thead>
      <tbody>{m_rows or '<tr><td colspan="6">Havuz ekranı boş veya eşleşen kayıt yok.</td></tr>'}</tbody></table></div></div>
    </div>
    <script>
      const LOC = {json.dumps(LOCATION_DATA, ensure_ascii=False)};
      function syncTalepIl() {{
        const il = document.getElementById('t_il').value;
        const ilceSel = document.getElementById('t_ilce');
        const mahSel = document.getElementById('t_mahalle');
        if (!il) {{
          ilceSel.innerHTML = '<option value="">Tümü</option>';
          mahSel.innerHTML = '<option value="">Tümü</option>';
          return;
        }}
        const ilceler = Object.keys(LOC[il] || {{}}).sort((a,b)=>a.localeCompare(b,'tr'));
        ilceSel.innerHTML = '<option value="">Tümü</option>' + ilceler.map(x=>`<option value="${{x}}">${{x}}</option>`).join('');
        syncTalepMah();
      }}
      function syncTalepMah() {{
        const il = document.getElementById('t_il').value;
        const ilce = document.getElementById('t_ilce').value;
        const mahSel = document.getElementById('t_mahalle');
        const mahs = ((LOC[il]||{{}})[ilce]||[]).slice().sort((a,b)=>a.localeCompare(b,'tr'));
        mahSel.innerHTML = '<option value="">Tümü</option>' + mahs.map(m=>`<option value="${{m}}">${{m}}</option>`).join('');
      }}
      function syncUnitBoxes() {{
        const selected = new Set(
          Array.from(document.querySelectorAll('input[name="cats"]:checked')).map(el => el.value)
        );
        const satBox = document.getElementById('satilik_unit_box');
        const kirBox = document.getElementById('kiralik_unit_box');
        satBox.style.display = selected.has('Satılık Konut') ? 'block' : 'none';
        kirBox.style.display = selected.has('Kiralık Konut') ? 'block' : 'none';
        if (!selected.has('Satılık Konut')) {{
          satBox.querySelectorAll('input[type="checkbox"]').forEach(cb => cb.checked = false);
        }}
        if (!selected.has('Kiralık Konut')) {{
          kirBox.querySelectorAll('input[type="checkbox"]').forEach(cb => cb.checked = false);
        }}
      }}
      syncUnitBoxes();
    </script></body></html>"""


@app.get("/veri-aktar")
@login_required
def inventory_export_page():
    records = load_list(DB_FILE)
    counts = compute_inventory_counts(records)
    cards = "".join(
        f'<div class="stat-card"><div style="font-size:12px;color:#475569;font-weight:700">{k}</div><div class="stat-num">{v}</div></div>'
        for k, v in counts.items()
    )
    return f"""<!doctype html><html lang="tr"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
    <title>Veri Aktar & Envanter</title>{BASE_CSS}</head><body><div class="wrap">
    <div class="topbar"><a class="back-btn" href="{url_for('home')}">← Ana Menü</a><div class="page-title">Envanter Özeti & Veri Aktar</div></div>
    <div class="box">
      <div class="box-title">Kayıtlı Toplam Mülk: {len(records)}</div>
      <div class="stat-grid">{cards}</div>
      <div style="margin-top:14px"><a class="btn btn-green" href="{url_for('export_excel')}">Excel (.xlsx) İndir</a></div>
    </div></div></body></html>"""


@app.post("/sil-secili")
@login_required
def delete_selected_record():
    rec_id = request.form.get("rec_id", "").strip()
    target = safe_return_url(request.args.get("next"), url_for("home"))
    if rec_id:
        records = [r for r in load_list(DB_FILE) if r.get("id") != rec_id]
        save_list(DB_FILE, records)
        shutil.rmtree(os.path.join(MEDIA_ROOT, rec_id), ignore_errors=True)
    sep = "&" if "?" in target else "?"
    return redirect(f"{target}{sep}msg=" + quote("Seçili mülk kaydı silindi."))


@app.post("/sil/<rec_id>")
@login_required
def delete_record(rec_id):
    target = safe_return_url(request.args.get("next"), url_for("home"))
    records = [r for r in load_list(DB_FILE) if r.get("id") != rec_id]
    save_list(DB_FILE, records)
    shutil.rmtree(os.path.join(MEDIA_ROOT, rec_id), ignore_errors=True)
    sep = "&" if "?" in target else "?"
    return redirect(f"{target}{sep}msg=" + quote("Mülk kaydı silindi."))


@app.post("/talep-sil/<demand_id>")
@login_required
def delete_demand(demand_id):
    demands = [d for d in load_list(DEMANDS_FILE) if d.get("id") != demand_id]
    save_list(DEMANDS_FILE, demands)
    return redirect(url_for("demands_page"))


@app.route("/medya/<rec_id>/<filename>")
@login_required
def media_file(rec_id, filename):
    return send_from_directory(os.path.join(MEDIA_ROOT, rec_id), filename)


@app.get("/excel-aktar")
@login_required
def export_excel():
    if not HAS_OPENPYXL:
        return "openpyxl kurulu değil. Kurmak için: pip install openpyxl", 400
    records = load_list(DB_FILE)
    wb = openpyxl.Workbook()
    ws_map = {}
    for idx, raw in enumerate(EXCEL_SHEETS):
        name = sanitize_sheet_name(raw)
        ws = wb.active if idx == 0 else wb.create_sheet(title=name)
        ws.title = name
        ws_map[name] = ws
        ws.append(["Tarih", "Kategori", "Birim", "Adı Soyadı", "Telefon", "İl", "İlçe", "Mahalle", "Adres", "Fiyat (TL)", "Yetki Bitiş", "Tapu", "Takas", "Notlar"])
        for cell in ws[1]:
            cell.fill = PatternFill("solid", fgColor="0F5C4C")
            cell.font = Font(color="FFFFFF", bold=True)
            cell.alignment = Alignment(horizontal="center")
    for r in records:
        ws = ws_map.get(sanitize_sheet_name(map_record_to_sheet(r)))
        if ws:
            ws.append([r.get("tarih",""), r.get("kategori",""), r.get("birim",""), r.get("sahip_ad",""), r.get("sahip_tel",""), r.get("il",""), r.get("ilce",""), r.get("mahalle",""), r.get("adres",""), parse_price(r.get("fiyat")) or r.get("fiyat",""), r.get("yetki_bitis",""), r.get("tapu",""), r.get("takas",""), r.get("not","")])
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    filename = f"Emlak_Aktarim_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx"
    return send_file(buf, as_attachment=True, download_name=filename, mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


@app.get("/api/talepler")
@login_required
def api_demands():
    return jsonify(load_list(DEMANDS_FILE))


if __name__ == "__main__":
    app.run(host="0.0.0.0", port=5000, debug=False)
