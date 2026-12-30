import asyncio
import calendar
import copy
import hashlib
import hmac
import io
import json
import logging
import os
import random
import threading
import time
from datetime import datetime, timedelta, timezone
from urllib.parse import parse_qsl
from aiohttp import web
import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
import requests
from telegram import (
    InlineKeyboardButton,
    InlineKeyboardMarkup,
    KeyboardButton,
    MenuButtonDefault,
    MenuButtonWebApp,
    ReplyKeyboardMarkup,
    Update,
    WebAppInfo,
)
from telegram.error import BadRequest
from telegram.ext import (
    Application,
    CallbackQueryHandler,
    CommandHandler,
    ContextTypes,
    ConversationHandler,
    MessageHandler,
    filters,
)

logging.basicConfig(
    format="%(asctime)s - %(name)s - %(levelname)s - %(message)s",
    level=logging.INFO,
)
# httpx har bir so'rov URL'ini (ichida BOT_TOKEN bor) logga yozardi — tokenni yashiramiz
logging.getLogger("httpx").setLevel(logging.WARNING)

# --- SOZLAMALAR ---
TELEGRAM_TOKEN = os.environ.get("BOT_TOKEN")
FIREBASE_SECRET = os.environ.get("FIREBASE_SECRET", "")
PORT = int(os.environ.get("PORT", 8080))

ADMIN_NAMES = {
    1264738478: "Dilshodbek",
    7090331311: "Anvar",
    7035014220: "Abbos",
}
ALL_ADMIN_IDS = list(ADMIN_NAMES.keys())
MONTHLY_REPORT_RECIPIENTS = [1264738478, 7090331311]

BRANCH_LABELS = {
    "labzak": "Labzak",
    "qoraqamish": "Qoraqamish",
}

# Har bir filialning oylik tarqatish sanasi
BRANCH_PAYDAY = {"labzak": 5, "qoraqamish": 1}

FIREBASE_URL = "https://ishchilar-oyligi-default-rtdb.asia-southeast1.firebasedatabase.app"
# Panel sahifalarini botning o'zi beradi (GitHub Pages navbatiga bog'liq bo'lmaslik uchun).
# Manba baribir Oylik-bot repozitoriysining main branchi: u yerga push qilinsa, panel yangilanadi.
PUBLIC_URL = "https://oylik1.onrender.com"
WEBAPP_URL = f"{PUBLIC_URL}/panel"
WORKER_WEBAPP_URL = f"{PUBLIC_URL}/hisobim"
PAGES_SOURCE_URL = "https://raw.githubusercontent.com/dilshodsharopov05-alt/Oylik-bot/main/"
PAGES_FALLBACK_URL = "https://dilshodsharopov05-alt.github.io/Oylik-bot/"
PAGES_CACHE_TTL = 120
_pages_cache = {}  # fayl nomi -> (olingan vaqt, matn)

UZ_TZ = timezone(timedelta(hours=5))

# Brute-force himoyasi (user_id -> {"fails": int, "blocked_until": float})
WORKER_LOGIN_ATTEMPTS = {}


def now_uz():
    return datetime.now(UZ_TZ).replace(tzinfo=None)


def get_user_branch(user_id, context: ContextTypes.DEFAULT_TYPE):
    if "active_branch" not in context.user_data:
        context.user_data["active_branch"] = "qoraqamish" if user_id == 7035014220 else "labzak"
    return context.user_data["active_branch"]


# --- TELEGRAM WEBAPP INITDATA KRIPTOGRAFIK TEKSHIRUVI ---
def verify_telegram_init_data(init_data_raw: str):
    """Telegram imzosini tekshiradi va foydalanuvchi ID sini qaytaradi (har qanday foydalanuvchi)."""
    if not init_data_raw or not TELEGRAM_TOKEN:
        return None
    try:
        parsed = dict(parse_qsl(init_data_raw, keep_blank_values=True))
        received_hash = parsed.pop("hash", None)
        if not received_hash:
            return None

        auth_date = int(parsed.get("auth_date", "0"))
        if time.time() - auth_date > 86400:
            return None

        data_check_string = "\n".join(
            f"{k}={v}" for k, v in sorted(parsed.items())
        )
        secret_key = hmac.new(
            b"WebAppData", TELEGRAM_TOKEN.encode("utf-8"), hashlib.sha256
        ).digest()
        calculated_hash = hmac.new(
            secret_key, data_check_string.encode("utf-8"), hashlib.sha256
        ).hexdigest()

        if not hmac.compare_digest(calculated_hash, received_hash):
            return None

        user_json = parsed.get("user")
        if not user_json:
            return None
        user_obj = json.loads(user_json)
        uid = int(user_obj.get("id", 0))
        return uid or None
    except Exception as e:
        logging.warning(f"WebApp auth xatosi: {e}")
        return None


def verify_telegram_webapp_user(init_data_raw: str):
    uid = verify_telegram_init_data(init_data_raw)
    if not uid or uid not in ALL_ADMIN_IDS:
        return None
    return {"id": uid, "name": ADMIN_NAMES[uid]}


# --- FIREBASE REALTIME DATABASE FUNKSIYALARI ---
def _fb_url(path):
    base = f"{FIREBASE_URL}/{path}.json"
    if FIREBASE_SECRET:
        return f"{base}?auth={FIREBASE_SECRET}"
    return base


class FirebaseError(Exception):
    pass


# Bitta doimiy ulanish (keep-alive): har so'rovda qaytadan TLS ulanish ochilmaydi
_FB_SESSION = requests.Session()
_FB_SESSION.mount("https://", requests.adapters.HTTPAdapter(pool_connections=4, pool_maxsize=8))

# Tez-tez o'qiladigan bo'limlar xotirada saqlanadi. Barcha yozuvlar shu bot orqali
# o'tadi va har bir yozuvdan keyin kesh tozalanadi; Firebase konsolida qo'lda
# o'zgartirilgan bo'lsa ham CACHE_TTL soniyadan keyin yangilanadi.
CACHED_ROOTS = ("workers", "reports", "salary_archive")
CACHE_TTL = 30
_FB_CACHE = {}
_FB_CACHE_LOCK = threading.Lock()


def _cache_root(path):
    root = str(path).split("/", 1)[0]
    return root if root in CACHED_ROOTS else None


def _invalidate_cache(path):
    root = _cache_root(path)
    with _FB_CACHE_LOCK:
        if root:
            _FB_CACHE.pop(root, None)
        elif not str(path).strip("/"):
            _FB_CACHE.clear()


def _fb_request(method, path, data=None, strict=False):
    """Firebase so'rovi. Xato bo'lsa None qaytaradi (strict=True bo'lsa FirebaseError)."""
    if method != "GET":
        _invalidate_cache(path)
    try:
        res = _FB_SESSION.request(method, _fb_url(path), json=data, timeout=10)
        if res.status_code != 200:
            raise FirebaseError(f"HTTP {res.status_code}: {res.text[:200]}")
        return res.json()
    except Exception as e:
        logging.error(f"Firebase {method} xatosi ({path}): {e}")
        if strict:
            raise FirebaseError(str(e))
        return None


def fb_get(path, strict=False):
    root = _cache_root(path)
    if strict or not root:
        return _fb_request("GET", path, strict=strict)

    now_ts = time.monotonic()
    with _FB_CACHE_LOCK:
        entry = _FB_CACHE.get(root)
    if entry is None or now_ts - entry[0] > CACHE_TTL:
        data = _fb_request("GET", root)
        if data is None and entry is None:
            # Firebase javob bermadi yoki bo'lim bo'sh — keshlamaymiz
            return None if "/" in str(path) else data
        if data is not None or entry is None:
            entry = (now_ts, data)
            with _FB_CACHE_LOCK:
                _FB_CACHE[root] = entry

    node = entry[1]
    for part in [p for p in str(path).split("/")[1:] if p]:
        if not isinstance(node, dict):
            # Firebase ro'yxat qaytargan bo'lishi mumkin
            if isinstance(node, list) and part.isdigit() and int(part) < len(node):
                node = node[int(part)]
                continue
            return None
        node = node.get(part)
        if node is None:
            return None
    return copy.deepcopy(node)


def fb_put(path, data):
    return _fb_request("PUT", path, data)


def fb_patch(path, data):
    return _fb_request("PATCH", path, data)


def fb_post(path, data):
    return _fb_request("POST", path, data)


def fb_delete(path):
    _invalidate_cache(path)
    try:
        res = _FB_SESSION.delete(_fb_url(path), timeout=10)
        if res.status_code != 200:
            raise FirebaseError(f"HTTP {res.status_code}: {res.text[:200]}")
        return True
    except Exception as e:
        logging.error(f"Firebase DELETE xatosi ({path}): {e}")
        return False


def md(text):
    """Telegram Markdown (V1) uchun foydalanuvchi matnini xavfsiz qilish (_ * ` [ belgilar)."""
    s = str(text if text is not None else "")
    for ch in ("_", "*", "`", "["):
        s = s.replace(ch, "\\" + ch)
    return s


def split_long_message(text, limit=3900):
    """Telegram 4096 belgidan uzun xabarlarni qatorlar bo'yicha bo'laklaydi."""
    parts = []
    cur = ""
    for line in text.split("\n"):
        while len(line) > limit:
            if cur:
                parts.append(cur)
                cur = ""
            parts.append(line[:limit])
            line = line[limit:]
        if len(cur) + len(line) + 1 > limit:
            parts.append(cur)
            cur = line
        else:
            cur = f"{cur}\n{line}" if cur else line
    if cur:
        parts.append(cur)
    return parts or [""]


def truncate_message(text, limit=3900):
    if len(text) <= limit:
        return text
    cut = text.rfind("\n", 0, limit)
    if cut <= 0:
        cut = limit
    return text[:cut] + "\n..."


async def reply_long(message, text, **kwargs):
    """Uzun xabarni bo'laklab yuboradi; klaviatura faqat oxirgi bo'lakka qo'yiladi."""
    reply_markup = kwargs.pop("reply_markup", None)
    parts = split_long_message(text)
    for i, part in enumerate(parts):
        is_last = i == len(parts) - 1
        await message.reply_text(part, reply_markup=reply_markup if is_last else None, **kwargs)


def generate_unique_id():
    # Har bir kodni alohida tekshiramiz: Firebase javob bermasa xato ko'taramiz,
    # aks holda mavjud xodim ustiga yozib yuborish (ma'lumot yo'qotish) xavfi bor edi.
    for _ in range(50):
        code = str(random.randint(1000000, 9999999))
        if fb_get(f"workers/{code}", strict=True) is None and fb_get(f"deleted_workers/{code}", strict=True) is None:
            return code
    raise FirebaseError("Bo'sh ID topilmadi")


def add_worker(name, salary, branch="labzak"):
    code = generate_unique_id()
    today_str = now_uz().strftime("%Y-%m-%d")
    worker_data = {
        "name": name,
        "id_code": code,
        "branch": branch,
        "salary": salary,
        "carryover_balance": 0,
        "start_date": today_str,
        "is_paused": False,
        "is_paid_current": False,
        "last_paid_amount": 0,
        "tg_user_id": None,
        "pauses": [],
    }
    if fb_put(f"workers/{code}", worker_data) is None:
        raise FirebaseError("Xodim saqlanmadi")
    return code, today_str


def update_worker_salary(id_code, new_salary):
    """Stavkani o'zgartiradi va o'zgarish tarixini saqlaydi.

    Avval yangi stavka butun joriy davrga (o'tgan kunlarga ham) qo'llanib ketardi.
    Endi yangi stavka faqat o'zgartirilgan kundan boshlab hisoblanadi.
    """
    w = fb_get(f"workers/{id_code}")
    if not w or not isinstance(w, dict):
        return False
    old_salary = int(w.get("salary", 0))
    changes = _as_list(w.get("salary_changes"))
    changes.append(
        {"date": now_uz().strftime("%Y-%m-%d"), "old": old_salary, "new": int(new_salary)}
    )
    fb_patch(f"workers/{id_code}", {"salary": int(new_salary), "salary_changes": changes})
    return True


def _as_list(value):
    """Firebase ba'zan ro'yxatni dict ko'rinishida qaytaradi — ikkalasini ham qo'llab-quvvatlaymiz."""
    if not value:
        return []
    if isinstance(value, dict):
        return [v for _, v in sorted(value.items(), key=lambda kv: int(kv[0]) if str(kv[0]).isdigit() else 0) if v]
    if isinstance(value, list):
        return [v for v in value if v]
    return []


def bind_worker_telegram(id_code, tg_user_id):
    fb_patch(f"workers/{id_code}", {"tg_user_id": tg_user_id})


def unbind_worker_telegram(id_code):
    w = fb_get(f"workers/{id_code}")
    if not w:
        return None
    fb_patch(f"workers/{id_code}", {"tg_user_id": None})
    return w.get("name", id_code)


def get_workers_by_branch(branch):
    data = fb_get("workers") or {}
    result = []
    for code, w in data.items():
        if isinstance(w, dict):
            w_branch = w.get("branch") or "labzak"
            if w_branch == branch:
                result.append(
                    (
                        w.get("name", "Nomsiz"),
                        code,
                        int(w.get("salary", 0)),
                        w.get("start_date"),
                        bool(w.get("is_paused", False)),
                        w.get("tg_user_id"),
                        bool(w.get("is_paid_current", False)),
                        int(w.get("last_paid_amount", 0)),
                    )
                )
    return result


def delete_worker(id_code, allowed_branch=None):
    """Xodimni ro'yxatdan olib tashlaydi, lekin ma'lumotlarini YO'Q QILMAYDI:
    xodim va uning barcha yozuvlari avval `deleted_workers` / `deleted_reports` ga
    zaxiralanadi (keyin kerak bo'lsa tiklash mumkin)."""
    w = fb_get(f"workers/{id_code}")
    if not w or not isinstance(w, dict):
        return False
    if allowed_branch and (w.get("branch") or "labzak") != allowed_branch:
        return False

    deleted_at = now_uz().strftime("%Y-%m-%d %H:%M")
    backup = dict(w)
    backup["deleted_at"] = deleted_at
    if fb_put(f"deleted_workers/{id_code}", backup) is None:
        return False

    reports = fb_get("reports") or {}
    for key, r in reports.items():
        if isinstance(r, dict) and r.get("worker_id_code") == id_code:
            r_backup = dict(r)
            r_backup["deleted_at"] = deleted_at
            if fb_put(f"deleted_reports/{key}", r_backup) is not None:
                fb_delete(f"reports/{key}")

    fb_delete(f"workers/{id_code}")
    return True


def toggle_worker_pause(id_code):
    w = fb_get(f"workers/{id_code}")
    if not w or not isinstance(w, dict):
        return None

    name = w.get("name")
    is_paused = bool(w.get("is_paused", False))
    tg_user_id = w.get("tg_user_id")
    pauses = _as_list(w.get("pauses"))
    today_str = now_uz().strftime("%Y-%m-%d")

    if not is_paused:
        pauses.append({"paused_at": today_str, "resumed_at": None})
        fb_patch(f"workers/{id_code}", {"is_paused": True, "pauses": pauses})
        new_state = "paused"
    else:
        for i in range(len(pauses) - 1, -1, -1):
            if not pauses[i].get("resumed_at"):
                pauses[i]["resumed_at"] = today_str
                break
        fb_patch(f"workers/{id_code}", {"is_paused": False, "pauses": pauses})
        new_state = "active"

    return name, new_state, today_str, tg_user_id


def add_transaction(id_code, amount, t_type, note="", branch="labzak", custom_date_str=None):
    now = now_uz()
    if custom_date_str:
        date_str = f"{custom_date_str} {now.strftime('%H:%M')}"
    else:
        date_str = now.strftime("%Y-%m-%d %H:%M")

    saved = fb_post(
        "reports",
        {
            "worker_id_code": id_code,
            "branch": branch,
            "amount": amount,
            "type": t_type,
            "note": note,
            "is_archived": False,
            "date": date_str,
        },
    )
    if saved is None:
        raise FirebaseError("Amaliyot saqlanmadi")
    return date_str


def delete_transaction_by_key(r_key):
    """Noto'g'ri yozuvni hisobdan olib tashlaydi, lekin nusxasini `deleted_reports` da saqlaydi."""
    if not r_key or "/" in r_key:
        return None
    r = fb_get(f"reports/{r_key}")
    if not r or not isinstance(r, dict):
        return None
    if r.get("is_archived", False):
        # Yopilgan (oyligi berilgan) davrdagi yozuvni o'chirish hisobni buzadi
        return None
    backup = dict(r)
    backup["deleted_at"] = now_uz().strftime("%Y-%m-%d %H:%M")
    if fb_put(f"deleted_reports/{r_key}", backup) is None:
        return None
    if not fb_delete(f"reports/{r_key}"):
        return None
    return r


def tx_type_label(t_type):
    if t_type == "bonus":
        return "Bonus"
    if t_type == "jarima":
        return "Jarima"
    return "Avans"


def salary_for_day(day, base_salary, salary_changes):
    """Berilgan kun uchun amalda bo'lgan oylik stavka."""
    changes = []
    for c in salary_changes or []:
        if isinstance(c, dict) and c.get("date"):
            try:
                changes.append((datetime.strptime(c["date"], "%Y-%m-%d").date(), int(c.get("old", 0)), int(c.get("new", 0))))
            except Exception:
                pass
    if not changes:
        return base_salary
    changes.sort(key=lambda x: x[0])
    rate = changes[0][1]
    for c_date, _, new in changes:
        if c_date <= day:
            rate = new
        else:
            break
    return rate


def calculate_continuous_earnings(start_date_str, pauses, base_salary, today_date, salary_changes=None, payday=1):
    if start_date_str:
        try:
            start_date = datetime.strptime(start_date_str, "%Y-%m-%d").date()
        except Exception:
            start_date = datetime(today_date.year, today_date.month, 1).date()
    else:
        start_date = datetime(today_date.year, today_date.month, 1).date()

    if start_date > today_date:
        return 0, 0, 0

    pause_ranges = []
    for p in _as_list(pauses):
        if isinstance(p, dict) and p.get("paused_at"):
            try:
                p_date = datetime.strptime(p["paused_at"], "%Y-%m-%d").date()
                r_date = (
                    datetime.strptime(p["resumed_at"], "%Y-%m-%d").date()
                    if p.get("resumed_at")
                    else today_date + timedelta(days=1)
                )
                pause_ranges.append((p_date, r_date))
            except Exception:
                pass

    worked_days = 0
    paused_days = 0
    earned_exact = 0.0

    cur = start_date
    while cur <= today_date:
        is_day_paused = any(p_d <= cur < r_d for p_d, r_d in pause_ranges)
        if is_day_paused:
            paused_days += 1
        else:
            worked_days += 1
            earned_exact += salary_for_day(cur, base_salary, salary_changes) / pay_period_days(cur, payday)
        cur += timedelta(days=1)

    return worked_days, paused_days, round(earned_exact)


def pay_period_days(day, payday):
    """Shu kun kiradigan oylik davri (oylik kunining ertasidan keyingi oylik kunigacha) necha kun.
    Bu davr boshlangan oyning kunlar soniga teng, shuning uchun to'liq davr aynan stavkani beradi."""
    start_month = day if day.day > payday else day.replace(day=1) - timedelta(days=1)
    return calendar.monthrange(start_month.year, start_month.month)[1]


def payout_period_end(branch, start_date_str, today_date):
    """Hozir oylik berilsa, davr qaysi kun bilan yopilishini qaytaradi (o'sha kun ham kiradi).
    Oylik kechiksa ham davr oylik kunida yopiladi. Oylik kuni hali kelmagan bo'lsa, bugun yopiladi."""
    payday = BRANCH_PAYDAY.get(branch, 1)
    if today_date.day >= payday:
        last_payday = today_date.replace(day=payday)
    else:
        last_payday = (today_date.replace(day=1) - timedelta(days=1)).replace(day=payday)
    try:
        start_date = datetime.strptime(start_date_str, "%Y-%m-%d").date()
    except (TypeError, ValueError):
        start_date = today_date.replace(day=1)
    return last_payday if start_date <= last_payday else today_date


def get_payout_summary(id_code, w=None, all_reports=None):
    """Oylik berish uchun hisob: faqat yopiladigan davrning kunlari va amaliyotlari."""
    if w is None:
        w = fb_get(f"workers/{id_code}") if id_code else None
    if not w or not isinstance(w, dict):
        return None
    end = payout_period_end(w.get("branch") or "labzak", w.get("start_date"), now_uz().date())
    return get_worker_summary(id_code, w=w, all_reports=all_reports, period_end=end)


def get_worker_summary(id_code, w=None, all_reports=None, period_end=None):
    """w va all_reports oldindan berilsa, Firebase'ga qayta so'rov yuborilmaydi
    (ro'yxatlarda har bir xodim uchun butun bazani qayta yuklash sekinlashtirardi)."""
    if not id_code:
        return None
    if w is None:
        w = fb_get(f"workers/{id_code}")
    if not w or not isinstance(w, dict):
        return None

    name = w.get("name", "Nomsiz")
    branch = w.get("branch") or "labzak"
    base_salary = int(w.get("salary", 0))
    carryover_balance = int(w.get("carryover_balance", 0))
    start_date_str = w.get("start_date")
    is_paused = bool(w.get("is_paused", False))
    is_paid_current = bool(w.get("is_paid_current", False))
    last_paid_amount = int(w.get("last_paid_amount", 0))
    tg_user_id = w.get("tg_user_id")
    pauses = _as_list(w.get("pauses"))
    salary_changes = _as_list(w.get("salary_changes"))

    if all_reports is None:
        all_reports = fb_get("reports") or {}
    transactions = []
    for key, r in all_reports.items():
        if (
            isinstance(r, dict)
            and r.get("worker_id_code") == id_code
            and not r.get("is_archived", False)
            # Oy yopilmaguncha avans va jarima doim eski davrdan ayiriladi,
            # oylik kunidan keyingi bonus esa yangi davrga o'tadi.
            and (
                period_end is None
                or r.get("type", "avans") != "bonus"
                or str(r.get("date", ""))[:10] <= period_end.isoformat()
            )
        ):
            transactions.append(
                (
                    int(r.get("amount", 0)),
                    r.get("type", "avans"),
                    r.get("note", ""),
                    r.get("date", ""),
                    key,
                )
            )
    transactions.sort(key=lambda x: x[3], reverse=True)

    now = now_uz()
    today_date = period_end or now.date()

    worked_days_cur, paused_days_cur, earned_salary_cur = calculate_continuous_earnings(
        start_date_str, pauses, base_salary, today_date, salary_changes, BRANCH_PAYDAY.get(branch, 1)
    )
    percent_cur = round((earned_salary_cur / base_salary) * 100, 1) if base_salary > 0 else 0

    total_taken = sum(t[0] for t in transactions if t[1] == "avans")
    total_penalty = sum(t[0] for t in transactions if t[1] == "jarima")
    total_bonus = sum(t[0] for t in transactions if t[1] == "bonus")

    current_balance = (carryover_balance + earned_salary_cur + total_bonus) - (total_taken + total_penalty)

    late = None
    if period_end is None:
        old_end = payout_period_end(branch, start_date_str, today_date)
        if old_end < today_date:
            # Oylik kechikdi: eski davr yopilmaguncha turadi, yonida yangi davr hisoblanadi
            old = get_worker_summary(id_code, w=w, all_reports=all_reports, period_end=old_end)
            new_earned = earned_salary_cur - old["earned_salary_cur"]
            late = {
                "old_start": old["start_date"],
                "old_end": old["period_end"],
                "old_days": old["worked_days_cur"],
                "old_earned": old["earned_salary_cur"],
                "old_percent": old["percent_cur"],
                "old_balance": old["current_balance"],
                "new_start": (old_end + timedelta(days=1)).strftime("%Y-%m-%d"),
                "new_days": worked_days_cur - old["worked_days_cur"],
                "new_earned": new_earned,
                "new_percent": round(new_earned / base_salary * 100, 1) if base_salary > 0 else 0,
                "new_bonus": total_bonus - old["total_bonus"],
                "new_balance": current_balance - old["current_balance"],
            }

    return {
        "code": id_code,
        "name": name,
        "branch": branch,
        "base_salary": base_salary,
        "carryover_balance": carryover_balance,
        "start_date": start_date_str or today_date.strftime("%Y-%m-%d"),
        "period_end": today_date.strftime("%Y-%m-%d"),
        "is_paused": is_paused,
        "is_paid_current": is_paid_current,
        "last_paid_amount": last_paid_amount,
        "tg_user_id": tg_user_id,
        "worked_days_cur": worked_days_cur,
        "paused_days_cur": paused_days_cur,
        "percent_cur": percent_cur,
        "earned_salary_cur": earned_salary_cur,
        "total_taken": total_taken,
        "total_penalty": total_penalty,
        "total_bonus": total_bonus,
        "current_balance": current_balance,
        "late": late,
        "transactions": transactions,
    }


def format_late_periods(late, indent=""):
    """Oylik kechikkanda ikkala davrni alohida ko'rsatadi (kechikmagan bo'lsa bo'sh matn)."""
    if not late:
        return ""

    def bar(percent):
        filled = max(0, min(10, int(percent // 10)))
        return "🟦" * filled + "⬜" * (10 - filled)

    bonus = f", bonus {late['new_bonus']:,}" if late["new_bonus"] else ""
    return (
        f"{indent}⏰ **Eski davr yopilmagan** ({late['old_start']} — {late['old_end']}, {late['old_days']} kun)\n"
        f"{indent}{bar(late['old_percent'])} {late['old_percent']}% | Qoldiq: **{late['old_balance']:,} so'm**\n"
        f"{indent}🆕 **Yangi davr** ({late['new_start']} dan, {late['new_days']} kun{bonus})\n"
        f"{indent}{bar(late['new_percent'])} {late['new_percent']}% | Yig'ildi: **{late['new_balance']:,} so'm**\n"
    )


def get_branch_summaries(branch, for_payout=False):
    """Filialdagi barcha xodimlar hisobini bitta workers + bitta reports so'rovi bilan qaytaradi.
    for_payout=True bo'lsa, faqat hozir yopiladigan davr hisoblanadi."""
    summarize = get_payout_summary if for_payout else get_worker_summary
    workers = fb_get("workers") or {}
    all_reports = fb_get("reports") or {}
    result = []
    for code, w in workers.items():
        if not isinstance(w, dict) or (w.get("branch") or "labzak") != branch:
            continue
        s = summarize(code, w=w, all_reports=all_reports)
        if s:
            result.append(s)
    return result


def get_worker_full_database(id_code):
    all_reports = fb_get("reports") or {}
    summary = get_worker_summary(id_code, all_reports=all_reports)
    if not summary:
        return None

    all_arch = fb_get("salary_archive") or {}
    worker_archives = []
    for _, item in all_arch.items():
        if isinstance(item, dict) and item.get("worker_id_code") == id_code:
            worker_archives.append(item)
    worker_archives.sort(key=lambda x: x.get("paid_date", ""), reverse=True)

    open_txs = []
    archived_txs = []
    for key, r in all_reports.items():
        if isinstance(r, dict) and r.get("worker_id_code") == id_code:
            tx_obj = {
                "key": key,
                "amount": int(r.get("amount", 0)),
                "type": r.get("type", "avans"),
                "note": r.get("note", ""),
                "date": r.get("date", ""),
                "is_archived": bool(r.get("is_archived", False)),
            }
            if tx_obj["is_archived"]:
                archived_txs.append(tx_obj)
            else:
                open_txs.append(tx_obj)

    open_txs.sort(key=lambda x: x["date"], reverse=True)
    archived_txs.sort(key=lambda x: x["date"], reverse=True)

    last_paid_date = worker_archives[0].get("paid_date", "") if worker_archives else None
    last_paid_sum = int(worker_archives[0].get("paid_amount", 0)) if worker_archives else 0

    return {
        "summary": summary,
        "archives": worker_archives,
        "open_txs": open_txs,
        "archived_txs": archived_txs,
        "last_paid_date": last_paid_date,
        "last_paid_sum": last_paid_sum,
    }


def pauses_after(pauses, next_start_str, is_paused):
    """Yangi davrga tegishli pauzalar: davrdan oldin tugaganlari tashlanadi, qolgani kesiladi."""
    kept = [
        {**p, "paused_at": max(p["paused_at"], next_start_str)}
        for p in _as_list(pauses)
        if isinstance(p, dict) and p.get("paused_at")
        and (not p.get("resumed_at") or p["resumed_at"] > next_start_str)
    ]
    if not is_paused:
        return [p for p in kept if p.get("resumed_at")]
    if not any(not p.get("resumed_at") for p in kept):
        kept.append({"paused_at": next_start_str, "resumed_at": None})
    return kept


def archive_worker_salary(id_code, paid_now, pay_full=False):
    w = fb_get(f"workers/{id_code}")
    summary = get_payout_summary(id_code, w=w)
    if not summary:
        return None
    if summary["is_paid_current"]:
        # Ikki marta bosilganda (yoki eski tugmadan) oylik ikki marta yopilmasin
        return "already_paid"

    if pay_full:
        paid_now = max(0, summary["current_balance"])
    paid_now = max(0, int(paid_now))

    next_carryover = summary["current_balance"] - paid_now
    now = now_uz()
    period = f"{now.year}-{now.month:02d}"
    # Davrning oxirgi kuni yopilgan hisobga kirdi, shuning uchun yangi davr undan keyingi
    # kundan boshlanadi (aks holda o'sha kun ikki marta hisoblanardi).
    end_str = summary["period_end"]
    next_start_str = (datetime.strptime(end_str, "%Y-%m-%d") + timedelta(days=1)).strftime("%Y-%m-%d")
    next_start_str = max(next_start_str, summary["start_date"])
    now_str = now.strftime("%Y-%m-%d %H:%M")

    note_text = f"Oylik ({summary['worked_days_cur']} kun ishladi — {summary['start_date']} dan {end_str} gacha)"
    if next_carryover > 0:
        note_text += f" | Jamg'armaga o'tdi: +{next_carryover:,}"
    elif next_carryover < 0:
        note_text += f" | Keyingi oyga qarz: -{abs(next_carryover):,}"

    fb_post(
        "salary_archive",
        {
            "worker_id_code": id_code,
            "worker_name": summary["name"],
            "branch": summary["branch"],
            "base_salary": summary["base_salary"],
            "prev_carryover": summary["carryover_balance"],
            "worked_days": summary["worked_days_cur"],
            "paused_days": summary["paused_days_cur"],
            "earned_salary": summary["earned_salary_cur"],
            "period_start": summary["start_date"],
            "period_end": end_str,
            "total_bonus": summary["total_bonus"],
            "total_taken": summary["total_taken"],
            "total_penalty": summary["total_penalty"],
            "paid_amount": paid_now,
            "next_carryover": next_carryover,
            "period_month": period,
            "note": note_text,
            "paid_date": now_str,
        },
    )

    for _, _, _, _, r_key in summary["transactions"]:
        fb_patch(f"reports/{r_key}", {"is_archived": True})

    new_pauses = pauses_after(w.get("pauses"), next_start_str, summary["is_paused"])

    fb_patch(
        f"workers/{id_code}",
        {
            "carryover_balance": next_carryover,
            "is_paid_current": True,
            "last_paid_amount": paid_now,
            "start_date": next_start_str,
            "pauses": new_pauses,
        },
    )

    return summary["name"], paid_now, next_carryover, summary["tg_user_id"], summary["worked_days_cur"], next_start_str


def reset_new_month_for_branch(branch):
    """Faqat "oylik olgan" belgilarini tozalaydi.

    Avval bu yerda start_date ham bugunga ko'chirilardi — natijada oylik berilgan
    kundan yangi oy ochilgan kungacha ishlangan kunlar (yoki hali oylik olmagan
    xodimlarning butun davri) yo'qolib ketardi. Ish davri oylik berilganda
    allaqachon yangidan boshlanadi, shuning uchun bu yerda unga tegmaymiz."""
    today_str = now_uz().strftime("%Y-%m-%d")
    workers = get_workers_by_branch(branch)
    for _, code, _, _, _, _, _, _ in workers:
        fb_patch(
            f"workers/{code}",
            {
                "is_paid_current": False,
                "last_paid_amount": 0,
            },
        )
    return today_str, len(workers)


def get_archive_by_branch(branch):
    data = fb_get("salary_archive") or {}
    return [
        item
        for _, item in data.items()
        if isinstance(item, dict) and (item.get("branch") or "labzak") == branch
    ]


def build_full_backup_excel():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Joriy Holat"

    headers = [
        "Filial",
        "Xodim",
        "ID",
        "Holati",
        "Boshlagan Sana",
        "Ishlagan Kun",
        "Pauza Kun",
        "100% Stavka",
        "Ishlab Topdi",
        "O'tgan Qoldiq",
        "Bonus",
        "Olingan Avans",
        "Jarima",
        "Sof Qoldiq",
    ]
    ws.append(headers)
    h_fill = PatternFill(start_color="1E3A8A", end_color="1E3A8A", fill_type="solid")
    h_font = Font(bold=True, color="FFFFFF")
    for c in ws[1]:
        c.fill = h_fill
        c.font = h_font

    for br in ("labzak", "qoraqamish"):
        for s in get_branch_summaries(br):
            ws.append(
                [
                    BRANCH_LABELS[br],
                    s["name"],
                    s["code"],
                    "Pauzada" if s["is_paused"] else "Ishlayapti",
                    s["start_date"],
                    s["worked_days_cur"],
                    s["paused_days_cur"],
                    s["base_salary"],
                    s["earned_salary_cur"],
                    s["carryover_balance"],
                    s["total_bonus"],
                    s["total_taken"],
                    s["total_penalty"],
                    s["current_balance"],
                ]
            )

    for col in ws.columns:
        max_len = max(len(str(cell.value or "")) for cell in col)
        ws.column_dimensions[col[0].column_letter].width = max_len + 4

    bio = io.BytesIO()
    wb.save(bio)
    bio.seek(0)
    return bio


async def notify_worker_raw(bot, tg_id, text):
    if tg_id:
        try:
            await bot.send_message(chat_id=tg_id, text=text, parse_mode="Markdown")
        except BadRequest as e:
            # Markdown xatosi bo'lsa ham xabar yetib borsin
            logging.warning(f"Markdown xatosi, oddiy matn yuborilmoqda ({tg_id}): {e}")
            try:
                await bot.send_message(chat_id=tg_id, text=text.replace("**", "").replace("`", ""))
            except Exception as e2:
                logging.warning(f"Xodimga xabar yuborilmadi ({tg_id}): {e2}")
        except Exception as e:
            logging.warning(f"Xodimga xabar yuborilmadi ({tg_id}): {e}")


async def notify_worker(context: ContextTypes.DEFAULT_TYPE, tg_id, text):
    await notify_worker_raw(context.bot, tg_id, text)


# --- XAVFSIZ WEBAPP REST API ENDPOINTLARI ---
CORS_HEADERS = {
    "Access-Control-Allow-Origin": "*",
    "Access-Control-Allow-Methods": "GET, POST, OPTIONS",
    "Access-Control-Allow-Headers": "Content-Type, X-Telegram-Init-Data",
}


async def api_options(request):
    return web.Response(status=204, headers=CORS_HEADERS)


async def api_get_state(request):
    init_data = request.headers.get("X-Telegram-Init-Data", "")
    admin = verify_telegram_webapp_user(init_data)
    if not admin:
        return web.json_response(
            {"ok": False, "error": "Ruxsat yo'q (Noto'g'ri Telegram imzosi)"},
            status=401,
            headers=CORS_HEADERS,
        )

    def load_state():
        return fb_get("workers") or {}, fb_get("reports") or {}, fb_get("salary_archive") or {}

    # Firebase o'qish alohida oqimda — WebApp so'rovi botni to'xtatib qo'ymasin
    workers, reports, archive = await asyncio.to_thread(load_state)
    return web.json_response(
        {
            "ok": True,
            "admin": admin,
            "workers": workers,
            "reports": reports,
            "archive": archive,
        },
        headers=CORS_HEADERS,
    )


async def api_worker_me(request):
    """Xodim uchun faqat o'qish: Telegram akkauntiga ulangan xodimning o'z hisobi."""
    uid = verify_telegram_init_data(request.headers.get("X-Telegram-Init-Data", ""))
    if not uid:
        return web.json_response(
            {"ok": False, "error": "Ruxsat yo'q (Noto'g'ri Telegram imzosi)"},
            status=401,
            headers=CORS_HEADERS,
        )

    def load():
        workers = fb_get("workers") or {}
        codes = [
            code for code, w in workers.items()
            if isinstance(w, dict) and w.get("tg_user_id") and str(w.get("tg_user_id")) == str(uid)
        ]
        if not codes:
            return []
        reports = fb_get("reports") or {}
        archive = fb_get("salary_archive") or {}
        result = []
        for code in codes:
            s = get_worker_summary(code, w=workers[code], all_reports=reports)
            if not s:
                continue
            archives = [
                {
                    "period_month": a.get("period_month", ""),
                    "period_start": a.get("period_start", ""),
                    "period_end": a.get("period_end", ""),
                    "paid_date": a.get("paid_date", ""),
                    "worked_days": int(a.get("worked_days", 0) or 0),
                    "earned_salary": int(a.get("earned_salary", 0) or 0),
                    "total_bonus": int(a.get("total_bonus", 0) or 0),
                    "total_taken": int(a.get("total_taken", 0) or 0),
                    "total_penalty": int(a.get("total_penalty", 0) or 0),
                    "paid_amount": int(a.get("paid_amount", 0) or 0),
                    "next_carryover": int(a.get("next_carryover", 0) or 0),
                }
                for a in archive.values()
                if isinstance(a, dict) and a.get("worker_id_code") == code
            ]
            archives.sort(key=lambda a: a["paid_date"], reverse=True)
            result.append({
                "name": s["name"],
                "branch": s["branch"],
                "branch_label": BRANCH_LABELS.get(s["branch"], s["branch"]),
                "base_salary": s["base_salary"],
                "carryover_balance": s["carryover_balance"],
                "start_date": s["start_date"],
                "is_paused": s["is_paused"],
                "worked_days": s["worked_days_cur"],
                "paused_days": s["paused_days_cur"],
                "percent": s["percent_cur"],
                "earned_salary": s["earned_salary_cur"],
                "total_bonus": s["total_bonus"],
                "total_taken": s["total_taken"],
                "total_penalty": s["total_penalty"],
                "current_balance": s["current_balance"],
                "late": s["late"],
                "transactions": [
                    {"amount": t[0], "type": t[1], "note": t[2], "date": t[3]}
                    for t in s["transactions"]
                ],
                "archives": archives[:24],
            })
        return result

    try:
        workers = await asyncio.to_thread(load)
    except Exception as e:
        logging.exception(f"Xodim API xatosi: {e}")
        return web.json_response({"ok": False, "error": "Server xatosi"}, status=500, headers=CORS_HEADERS)

    if not workers:
        return web.json_response(
            {"ok": False, "error": "not_linked"},
            status=404,
            headers=CORS_HEADERS,
        )
    return web.json_response(
        {"ok": True, "today": now_uz().strftime("%Y-%m-%d"), "workers": workers},
        headers=CORS_HEADERS,
    )


async def api_action(request):
    init_data = request.headers.get("X-Telegram-Init-Data", "")
    admin = verify_telegram_webapp_user(init_data)
    if not admin:
        return web.json_response(
            {"ok": False, "error": "Ruxsat yo'q (Noto'g'ri Telegram imzosi)"},
            status=401,
            headers=CORS_HEADERS,
        )

    try:
        body = await request.json()
    except Exception:
        return web.json_response({"ok": False, "error": "Noto'g'ri JSON"}, status=400, headers=CORS_HEADERS)

    if not isinstance(body, dict):
        return web.json_response({"ok": False, "error": "Noto'g'ri JSON"}, status=400, headers=CORS_HEADERS)

    try:
        return await _api_action_inner(request, body)
    except (TypeError, ValueError):
        return web.json_response({"ok": False, "error": "Ma'lumotlar noto'g'ri"}, status=400, headers=CORS_HEADERS)
    except Exception as e:
        logging.exception(f"API xatosi: {e}")
        return web.json_response({"ok": False, "error": "Server xatosi"}, status=500, headers=CORS_HEADERS)


def _valid_date_str(value):
    if not value:
        return None
    try:
        datetime.strptime(str(value), "%Y-%m-%d")
        return str(value)
    except Exception:
        raise ValueError("Sana noto'g'ri")


async def _api_action_inner(request, body):
    action = body.get("action")
    bot = request.app["bot"]

    if action == "add_worker":
        name = str(body.get("name", "")).strip()
        salary = int(body.get("salary", 0))
        branch = body.get("branch", "labzak")
        if not name or salary <= 0 or branch not in BRANCH_LABELS:
            return web.json_response({"ok": False, "error": "Ma'lumotlar noto'g'ri"}, status=400, headers=CORS_HEADERS)
        code, start_d = add_worker(name, salary, branch=branch)
        return web.json_response({"ok": True, "code": code, "start_date": start_d}, headers=CORS_HEADERS)

    if action == "edit_salary":
        code = str(body.get("code", ""))
        new_sal = int(body.get("salary", 0))
        worker = get_worker_summary(code)
        if not worker or new_sal <= 0:
            return web.json_response({"ok": False, "error": "Xodim yoki summa topilmadi"}, status=400, headers=CORS_HEADERS)
        if new_sal == worker["base_salary"]:
            return web.json_response({"ok": True}, headers=CORS_HEADERS)
        update_worker_salary(code, new_sal)
        await notify_worker_raw(
            bot,
            worker["tg_user_id"],
            f"📢 **Stavkangiz yangilandi!**\nSizning 1 oylik (100%) maoshingiz **{new_sal:,} so'm** etib belgilandi.",
        )
        return web.json_response({"ok": True}, headers=CORS_HEADERS)

    if action == "toggle_pause":
        code = str(body.get("code", ""))
        res = toggle_worker_pause(code)
        if not res:
            return web.json_response({"ok": False, "error": "Xodim topilmadi"}, status=404, headers=CORS_HEADERS)
        name, new_state, t_date, tg_id = res
        if new_state == "paused":
            await notify_worker_raw(
                bot,
                tg_id,
                f"⏸ **Sizning hisobingiz pauzaga qo'yildi ({t_date})**\nIshga qaytguningizcha kunlik oylik yozilishi vaqtincha to'xtatildi.",
            )
        else:
            await notify_worker_raw(
                bot,
                tg_id,
                f"🟢 **Siz yana ishga qaytarildingiz ({t_date})**\nBugundan boshlab kunlik oylik hisoblanishi davom etadi.",
            )
        return web.json_response({"ok": True, "state": new_state}, headers=CORS_HEADERS)

    if action == "unbind_tg":
        code = str(body.get("code", ""))
        w_name = unbind_worker_telegram(code)
        if not w_name:
            return web.json_response({"ok": False, "error": "Xodim topilmadi"}, status=404, headers=CORS_HEADERS)
        return web.json_response({"ok": True, "name": w_name}, headers=CORS_HEADERS)

    if action == "delete_worker":
        code = str(body.get("code", ""))
        if not delete_worker(code):
            return web.json_response({"ok": False, "error": "Xodim topilmadi"}, status=404, headers=CORS_HEADERS)
        return web.json_response({"ok": True}, headers=CORS_HEADERS)

    if action == "add_transaction":
        code = str(body.get("code", ""))
        amount = int(body.get("amount", 0))
        t_type = body.get("type", "avans")
        note = str(body.get("note", "")).strip()[:200]
        custom_date = _valid_date_str(body.get("date"))
        worker = get_worker_summary(code)
        if not worker or amount <= 0 or t_type not in ("avans", "bonus", "jarima"):
            return web.json_response({"ok": False, "error": "Noto'g'ri ma'lumot"}, status=400, headers=CORS_HEADERS)
        saved_dt = add_transaction(code, amount, t_type, note, branch=worker["branch"], custom_date_str=custom_date)
        updated = get_worker_summary(code) or worker
        label_uz = tx_type_label(t_type)
        note_line = f"\n📝 Izoh: {md(note)}" if note else ""
        await notify_worker_raw(
            bot,
            updated["tg_user_id"],
            f"💳 **Hisobingizda yangi amaliyot!** ({BRANCH_LABELS[worker['branch']]})\n"
            f"📌 Turi: **{label_uz}**\n"
            f"💵 Summa: **{amount:,} so'm**\n"
            f"📅 Sana: `{saved_dt}`{note_line}\n"
            f"━━━━━━━━━━━━━━\n"
            f"💰 Bugungi kunga jami sof qoldiq: **{updated['current_balance']:,} so'm**",
        )
        return web.json_response({"ok": True}, headers=CORS_HEADERS)

    if action == "delete_transaction":
        key = str(body.get("key", ""))
        deleted = delete_transaction_by_key(key)
        if not deleted:
            return web.json_response({"ok": False, "error": "Yozuv topilmadi"}, status=404, headers=CORS_HEADERS)
        updated = get_worker_summary(deleted.get("worker_id_code"))
        if updated:
            await notify_worker_raw(
                bot,
                updated["tg_user_id"],
                f"🗑 **Hisobingizdan xato yozuv o'chirildi!**\n"
                f"📌 Bekor qilingan {tx_type_label(deleted.get('type'))}: **{int(deleted.get('amount', 0)):,} so'm**\n"
                f"━━━━━━━━━━━━━━\n"
                f"💰 Yangilangan sof qoldiq: **{updated['current_balance']:,} so'm**",
            )
        return web.json_response({"ok": True}, headers=CORS_HEADERS)

    if action == "payout":
        code = str(body.get("code", ""))
        pay_full = bool(body.get("full", False))
        paid_now = int(body.get("paid_now", 0) or 0)
        if paid_now < 0:
            return web.json_response({"ok": False, "error": "Summa manfiy bo'lishi mumkin emas"}, status=400, headers=CORS_HEADERS)
        res = archive_worker_salary(code, paid_now=paid_now, pay_full=pay_full)
        if res == "already_paid":
            return web.json_response({"ok": False, "error": "Bu xodimga oylik allaqachon berilgan"}, status=409, headers=CORS_HEADERS)
        if not res:
            return web.json_response({"ok": False, "error": "Xodim topilmadi"}, status=404, headers=CORS_HEADERS)
        name, paid, next_carryover, tg_id, w_days, next_start = res
        if next_carryover > 0:
            extra_msg = f"📦 **Jamg'armaga (keyingi oyga) o'tkazildi:** +{next_carryover:,} so'm"
        elif next_carryover < 0:
            extra_msg = f"⚠️ **Keyingi oyga o'tgan qarz:** -{abs(next_carryover):,} so'm"
        else:
            extra_msg = "✅ Hisob 0 balans bilan yopildi."
        await notify_worker_raw(
            bot,
            tg_id,
            f"🎉 **Oylik hisob-kitobi yopildi!**\n"
            f"🔄 Yangi davr {next_start} dan hisoblanadi (Yopildi: {w_days} kun)\n"
            f"💵 Qo'lingizga berilgan summa: **{paid:,} so'm**\n"
            f"{extra_msg}",
        )
        return web.json_response({"ok": True, "paid": paid, "next_carryover": next_carryover}, headers=CORS_HEADERS)

    if action == "start_new_month":
        branch = body.get("branch", "labzak")
        if branch not in BRANCH_LABELS:
            return web.json_response({"ok": False, "error": "Filial noto'g'ri"}, status=400, headers=CORS_HEADERS)
        reset_new_month_for_branch(branch)
        return web.json_response({"ok": True}, headers=CORS_HEADERS)

    return web.json_response({"ok": False, "error": "Noma'lum amal"}, status=400, headers=CORS_HEADERS)


# --- HAR OYNING 1-SANASI 09:00 AVTOMATIK ESLATMA VA BACKUP ---
# --- XAMIR SANAGICH (KAMERA) ---
# Sexdagi mini-kompyuter xamirlarni kameradan sanab, /api/dough ga yuboradi.
# Baza: dough/<smena>/batches/<id> va dough/<smena>/watched (kuzatilgan soniyalar).
DOUGH_RECIPIENTS = [1264738478]
DOUGH_SHIFT_HOURS = 12
DOUGH_MIXERS = {1: "Oldingi", 2: "Orqadagi"}
_last_dough_report = None


def dough_key():
    """Kompyuter uchun kalit. Bot tokenidan hosil qilinadi, tokenni oshkor qilmaydi."""
    return hmac.new(TELEGRAM_TOKEN.encode("utf-8"), b"xamir-sanagich", hashlib.sha256).hexdigest()[:32]


def dough_shift(moment):
    """Vaqt qaysi smenaga tegishli: (kalit, boshlanishi). Smenalar 07:00-19:00 va 19:00-07:00."""
    start = moment.replace(minute=0, second=0, microsecond=0)
    if 7 <= moment.hour < 19:
        return f"{start:%Y-%m-%d}-kun", start.replace(hour=7)
    if moment.hour < 7:
        start -= timedelta(days=1)
    return f"{start:%Y-%m-%d}-tun", start.replace(hour=19)


async def api_dough(request):
    if not hmac.compare_digest(request.headers.get("X-Dough-Key", "").encode("utf-8"), dough_key().encode("utf-8")):
        return web.json_response({"ok": False, "error": "Kalit noto'g'ri"}, status=401)

    writes = []
    try:
        body = await request.json()
        for b in body.get("batches", []):
            moment = datetime.strptime(b["time"], "%Y-%m-%d %H:%M:%S")
            mixer = int(b["mixer"])
            if mixer not in DOUGH_MIXERS:
                raise ValueError("mixer")
            # Id vaqt va qorg'ichdan tuziladi: qayta yuborilgan xamir ikki marta yozilmaydi
            batch_id = f"{moment:%Y%m%d%H%M%S}-{mixer}"
            writes.append((
                f"dough/{dough_shift(moment)[0]}/batches/{batch_id}",
                {"mixer": mixer, "time": f"{moment:%Y-%m-%d %H:%M:%S}"},
            ))
        for start, seconds in body.get("watched", {}).items():
            shift = dough_shift(datetime.strptime(start, "%Y-%m-%d %H:%M:%S"))[0]
            writes.append((f"dough/{shift}/watched", max(0, int(seconds))))
    except (AttributeError, KeyError, TypeError, ValueError):
        return web.json_response({"ok": False, "error": "Ma'lumotlar noto'g'ri"}, status=400)

    def save():
        return all(fb_put(path, data) is not None for path, data in writes)

    if not await asyncio.to_thread(save):
        # Kompyuter ma'lumotni saqlab turadi va keyinroq qayta yuboradi
        return web.json_response({"ok": False, "error": "Baza javob bermadi"}, status=503)
    return web.json_response({"ok": True})


def format_dough_report(data, start, now):
    """Bitta smena hisoboti. now smena tugashidan oldin bo'lsa, hozirgacha bo'lgan holat."""
    data = data or {}
    end = start + timedelta(hours=DOUGH_SHIFT_HOURS)
    batches = [b for b in (data.get("batches") or {}).values() if isinstance(b, dict)]
    counts = {m: sum(1 for b in batches if b.get("mixer") == m) for m in DOUGH_MIXERS}
    name = "Kunduzgi" if start.hour == 7 else "Tungi"
    lines = [
        f"🥣 {name} smena, {start:%d.%m.%Y} ({start:%H:%M}-{end:%H:%M})",
        f"Jami xamir: {len(batches)} ta" + (" (hozircha)" if now < end else ""),
    ]
    lines += [f"  • {label} qorg'ich: {counts[m]} ta" for m, label in DOUGH_MIXERS.items()]
    elapsed = (min(now, end) - start).total_seconds()
    missed = int((elapsed - int(data.get("watched") or 0)) // 60)
    if missed >= 15:
        lines.append(
            f"⚠️ Kamera {missed // 60} soat {missed % 60} daqiqa kuzatilmadi, son kam chiqqan bo'lishi mumkin."
        )
    return "\n".join(lines)


async def maybe_send_dough_report(bot):
    """Smena tugagach (07:00 va 19:00) uning xamir sonini adminga yuboradi."""
    global _last_dough_report
    now = now_uz()
    shift, start = dough_shift(dough_shift(now)[1] - timedelta(hours=1))
    # Oxirgi xamir yetib kelishi uchun 2 daqiqa kutamiz
    if _last_dough_report == shift or now < start + timedelta(hours=DOUGH_SHIFT_HOURS, minutes=2):
        return

    def load():
        if fb_get("meta/last_dough_report") == shift:
            return "sent"
        data = fb_get(f"dough/{shift}", strict=True)
        if data is None:
            # Kompyuter bu smenada ishlamagan: oldingi smenada ishlagan bo'lsagina ogohlantiramiz
            before = dough_shift(start - timedelta(hours=1))[0]
            return {} if fb_get(f"dough/{before}", strict=True) else "off"
        return data

    data = await asyncio.to_thread(load)
    if isinstance(data, dict):
        text = format_dough_report(data, start, now)
        sent = False
        for admin_id in DOUGH_RECIPIENTS:
            try:
                await bot.send_message(chat_id=admin_id, text=text)
                sent = True
            except Exception as e:
                logging.error(f"Xamir hisoboti yuborilmadi ({admin_id}): {e}")
        if not sent:
            return
        await asyncio.to_thread(fb_put, "meta/last_dough_report", shift)
    _last_dough_report = shift


async def dough_status(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """/xamir: joriy smenada hozirgacha nechta xamir bo'lgani."""
    if update.effective_user.id not in DOUGH_RECIPIENTS:
        return
    now = now_uz()
    shift, start = dough_shift(now)
    try:
        data = await asyncio.to_thread(fb_get, f"dough/{shift}", True)
    except FirebaseError:
        await update.message.reply_text("⚠️ Baza javob bermadi, birozdan keyin qayta urinib ko'ring.")
        return
    await update.message.reply_text(format_dough_report(data, start, now))


async def dough_show_key(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """/xamir_kalit: mini-kompyuterni botga ulash kaliti (faqat shaxsiy chatda)."""
    if update.effective_user.id not in DOUGH_RECIPIENTS or update.effective_chat.type != "private":
        return
    await update.message.reply_text(
        f"Mini-kompyuter uchun kalit:\n{dough_key()}\n\nUni faqat sexdagi kompyuterga kiriting."
    )


async def monthly_reminder_loop(bot_app):
    # Yuborilgan oy Firebase'da saqlanadi: Render qayta ishga tushsa ham eslatma
    # ikki marta ketmaydi, server 09:00 da uxlab qolgan bo'lsa ham kun davomida yuboriladi.
    # Har bir filial o'z oylik kunida: Qoraqamish 1-sana, Labzak 5-sana.
    last_sent = {}
    while True:
        try:
            now = now_uz()
            ym = f"{now.year}-{now.month:02d}"
            for br, payday in BRANCH_PAYDAY.items():
                if now.day != payday or now.hour < 9 or last_sent.get(br) == ym:
                    continue
                # 1-sana uchun eski belgi nomi saqlanadi, yangilanishdan keyin takror ketmasin
                key = "meta/last_monthly_reminder" + ("" if payday == 1 else f"_{br}")
                stored = fb_get(key)
                last_sent[br] = ym
                if stored != ym:
                    fb_put(key, ym)
                    await send_monthly_report(bot_app.bot, now, br)
        except Exception as e:
            logging.error(f"Monthly reminder loop xatosi: {e}")

        try:
            await maybe_send_daily_backup(bot_app.bot)
        except Exception as e:
            logging.error(f"Kunlik zaxira xatosi: {e}")

        try:
            await maybe_send_dough_report(bot_app.bot)
        except Exception as e:
            logging.error(f"Xamir hisoboti xatosi: {e}")

        await asyncio.sleep(60)


# --- HAR KUNI 23:30 DA BUTUN BAZANING ZAXIRA NUSXASI (FAQAT O'QISH) ---
BACKUP_RECIPIENTS = [1264738478]
BACKUP_HOUR, BACKUP_MINUTE = 23, 30
_last_backup_day = None


async def maybe_send_daily_backup(bot):
    """Butun Firebase bazasini JSON fayl qilib adminga yuboradi.
    Bazada hech narsa o'zgartirilmaydi — faqat o'qiladi (meta belgisidan tashqari)."""
    global _last_backup_day
    now = now_uz()
    day = now.strftime("%Y-%m-%d")
    if (now.hour, now.minute) < (BACKUP_HOUR, BACKUP_MINUTE) or _last_backup_day == day:
        return
    if fb_get("meta/last_daily_backup") == day:
        _last_backup_day = day
        return

    data = await asyncio.to_thread(fb_get, "")  # butun baza
    if data is None:
        logging.error("Kunlik zaxira: Firebase'dan ma'lumot olinmadi, keyinroq qayta uriniladi")
        return

    payload = json.dumps(data, ensure_ascii=False, indent=1).encode("utf-8")
    workers_cnt = len(data.get("workers") or {}) if isinstance(data, dict) else 0
    reports_cnt = len(data.get("reports") or {}) if isinstance(data, dict) else 0
    archive_cnt = len(data.get("salary_archive") or {}) if isinstance(data, dict) else 0

    sent = False
    for admin_id in BACKUP_RECIPIENTS:
        try:
            await bot.send_document(
                chat_id=admin_id,
                document=io.BytesIO(payload),
                filename=f"Baza_zaxira_{day}.json",
                caption=(
                    f"🗄 Kunlik zaxira nusxa ({day})\n"
                    f"Xodimlar: {workers_cnt} | Amaliyotlar: {reports_cnt} | Arxiv: {archive_cnt}\n"
                    f"Faylni saqlab qo'ying — kerak bo'lsa baza shu fayldan tiklanadi."
                ),
                disable_notification=True,
            )
            sent = True
        except Exception as e:
            logging.error(f"Zaxira yuborilmadi ({admin_id}): {e}")

    if sent:
        _last_backup_day = day
        fb_put("meta/last_daily_backup", day)


def build_branch_month_report(branch, closed_period):
    """Oy yakuni uchun filial hisoboti: joriy holat, ochiq amaliyotlar va o'tgan oy to'lovlari."""
    summaries = get_branch_summaries(branch, for_payout=True)
    h_fill = PatternFill(start_color="1E3A8A", end_color="1E3A8A", fill_type="solid")
    h_font = Font(bold=True, color="FFFFFF")
    total_fill = PatternFill(start_color="DBEAFE", end_color="DBEAFE", fill_type="solid")
    total_font = Font(bold=True, color="1E3A8A")

    def style_header(ws):
        for c in ws[1]:
            c.fill = h_fill
            c.font = h_font
            c.alignment = Alignment(horizontal="center", vertical="center")

    def autosize(ws):
        for col in ws.columns:
            ws.column_dimensions[col[0].column_letter].width = max(len(str(c.value or "")) for c in col) + 4

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Joriy holat"
    ws.append([
        "Xodim", "ID", "Holati", "Boshlagan", "Ishlagan kun", "Pauza kun", "Stavka",
        "Ishlab topdi", "O'tgan qoldiq", "Bonus", "Avans", "Jarima", "Beriladigan (sof qoldiq)",
    ])
    style_header(ws)
    tot = [0] * 6
    for s in summaries:
        vals = [s["earned_salary_cur"], s["carryover_balance"], s["total_bonus"], s["total_taken"], s["total_penalty"], s["current_balance"]]
        tot = [a + b for a, b in zip(tot, vals)]
        ws.append([
            s["name"], s["code"], "Pauzada" if s["is_paused"] else "Ishlayapti", s["start_date"],
            s["worked_days_cur"], s["paused_days_cur"], s["base_salary"], *vals,
        ])
    ws.append(["JAMI", f"{len(summaries)} nafar", "", "", "", "", "", *tot])
    for c in ws[ws.max_row]:
        c.fill = total_fill
        c.font = total_font
    autosize(ws)

    ws2 = wb.create_sheet("Ochiq amaliyotlar")
    ws2.append(["Sana", "Xodim", "Turi", "Summa", "Izoh"])
    style_header(ws2)
    tx_rows = []
    for s in summaries:
        for amount, t_type, note, date_s, _ in s["transactions"]:
            tx_rows.append([date_s, s["name"], tx_type_label(t_type), amount, note])
    for row in sorted(tx_rows, key=lambda r: r[0]):
        ws2.append(row)
    autosize(ws2)

    arch_rows = [
        a for a in get_archive_by_branch(branch)
        if (a.get("period_month") or a.get("paid_date", "")[:7]) == closed_period
    ]
    ws3 = wb.create_sheet(f"{closed_period} to'lovlar")
    ws3.append(["Sana", "Xodim", "Ishlagan kun", "Ishlab topdi", "Bonus", "Avans", "Jarima", "Qo'liga berildi", "Keyingi oyga o'tdi"])
    style_header(ws3)
    paid_sum = 0
    for a in sorted(arch_rows, key=lambda x: x.get("paid_date", "")):
        paid_sum += int(a.get("paid_amount", 0))
        ws3.append([
            a.get("paid_date", ""), a.get("worker_name", ""), a.get("worked_days", ""),
            int(a.get("earned_salary", 0) or 0), int(a.get("total_bonus", 0)), int(a.get("total_taken", 0)),
            int(a.get("total_penalty", 0)), int(a.get("paid_amount", 0)), int(a.get("next_carryover", 0)),
        ])
    ws3.append(["JAMI", f"{len(arch_rows)} ta to'lov", "", "", "", "", "", paid_sum, ""])
    for c in ws3[ws3.max_row]:
        c.fill = total_fill
        c.font = total_font
    autosize(ws3)

    bio = io.BytesIO()
    wb.save(bio)
    bio.seek(0)
    return bio, len(summaries), tot[5]


async def send_monthly_report(bot, now, br):
    today_str = now.strftime("%Y-%m-%d")
    prev_month_last_day = now.replace(day=1) - timedelta(days=1)
    closed_period = prev_month_last_day.strftime("%Y-%m")
    lines = [
        f"🔔 **OYLIK TARQATISH ESLATMASI (`{today_str}`)**",
        f"Bugun oyning {now.day}-sanasi — {BRANCH_LABELS[br]} filialida oylik kuni!\n",
    ]
    summaries = get_branch_summaries(br, for_payout=True)
    br_sum = 0
    lines.append(f"🏢 **{BRANCH_LABELS[br]} ({len(summaries)} kishi):**")
    for s in summaries:
        bal = s["current_balance"]
        if bal > 0:
            br_sum += bal
        lines.append(
            f"  • {md(s['name'])}: {s['worked_days_cur']} kun ({s['period_end']} gacha) | Qoldiq: **{bal:,} so'm**"
        )
    lines.append(f"  👉 Jami beriladigan: **{br_sum:,} so'm**\n")

    msg_text = "\n".join(lines)
    for admin_id in MONTHLY_REPORT_RECIPIENTS:
        try:
            for part in split_long_message(msg_text):
                await bot.send_message(chat_id=admin_id, text=part, parse_mode="Markdown")
            backup_bio = build_full_backup_excel()
            await bot.send_document(
                chat_id=admin_id,
                document=backup_bio,
                filename=f"Oylik_Zaxira_{today_str}.xlsx",
                caption="📊 Oylik kuni avtomatik Excel zaxira hisoboti (ikkala filial).",
            )
            rep_bio, cnt, payable = build_branch_month_report(br, closed_period)
            await bot.send_document(
                chat_id=admin_id,
                document=rep_bio,
                filename=f"Oy_yakuni_{BRANCH_LABELS[br]}_{closed_period}.xlsx",
                caption=(
                    f"📑 {BRANCH_LABELS[br]} — {closed_period} oy yakuni hisoboti\n"
                    f"Xodimlar: {cnt} | Hozir beriladigan jami: {payable:,} so'm"
                ),
            )
        except Exception as e:
            logging.error(f"Oylik eslatma yuborilmadi ({admin_id}): {e}")


# --- TELEGRAM BOT HANDLERLARI ---
(
    ADD_NAME,
    ADD_SALARY,
    DEL_ID,
    TRANS_TYPE,
    TRANS_AMOUNT,
    TRANS_DATE,
    TRANS_NOTE,
    WORKER_CHECK_ID,
    EDIT_SAL_AMOUNT,
    PARTIAL_PAY_AMOUNT,
) = range(10)

ADMIN_MENU_REGEX = (
    "^(➕ Ishchi qo'shish|🗑 Ishchini o'chirish|💸 Pul berish \\(Avans/Bonus/Jarima\\)|"
    "✏️ Stavkani tahrirlash|⏸ Pauza / Ishga qaytarish|📋 Ishchilar ro'yxati|"
    "💰 Oylik tarqatish|📂 Arxiv|🗄 Ma'lumotlar bazasi|🏢 Filial: Labzak|🏢 Filial: Qoraqamish|🌐 Panelni ochish)"
)


def get_admin_menu(branch):
    next_label = "Qoraqamish" if branch == "labzak" else "Labzak"
    buttons = [
        [
            KeyboardButton(
                text=f"🌐 WebApp ({BRANCH_LABELS[branch]})",
                web_app=WebAppInfo(url=WEBAPP_URL),
            )
        ],
        [f"🏢 Filial: {BRANCH_LABELS[branch]} (Almashtirish -> {next_label})"],
        ["➕ Ishchi qo'shish", "🗑 Ishchini o'chirish"],
        ["💸 Pul berish (Avans/Bonus/Jarima)", "✏️ Stavkani tahrirlash"],
        ["⏸ Pauza / Ishga qaytarish", "📋 Ishchilar ro'yxati"],
        ["💰 Oylik tarqatish", "🗄 Ma'lumotlar bazasi"],
        ["📂 Arxiv", "🌐 Panelni ochish"],
    ]
    return ReplyKeyboardMarkup(buttons, resize_keyboard=True)


WORKER_MENU = ReplyKeyboardMarkup(
    [["🔍 Hisobimni tekshirish"]], resize_keyboard=True
)


def format_carryover_line(carry):
    if carry > 0:
        return f"📦 **O'tgan oydan jamg'arma:** +{carry:,} so'm\n"
    elif carry < 0:
        return f"⚠️ **O'tgan oydan qarz:** -{abs(carry):,} so'm\n"
    return ""


def webapp_inline_keyboard():
    return InlineKeyboardMarkup(
        [[InlineKeyboardButton("🌐 WebApp panelni ochish", web_app=WebAppInfo(url=WEBAPP_URL))]]
    )


async def set_admin_menu_button(bot, chat_id):
    """Adminlar chatidagi pastki chap "Menu" tugmasini WebApp panelga aylantiradi."""
    try:
        await bot.set_chat_menu_button(
            chat_id=chat_id,
            menu_button=MenuButtonWebApp(text="🌐 Panel", web_app=WebAppInfo(url=WEBAPP_URL)),
        )
    except Exception as e:
        logging.warning(f"Menu tugmasi o'rnatilmadi ({chat_id}): {e}")


def worker_webapp_inline_keyboard():
    return InlineKeyboardMarkup(
        [[InlineKeyboardButton("📱 Hisobimni WebApp'da ochish", web_app=WebAppInfo(url=WORKER_WEBAPP_URL))]]
    )


async def set_worker_menu_button(bot, chat_id):
    """Xodim chatidagi pastki chap "Menu" tugmasini xodim WebApp'iga aylantiradi."""
    try:
        await bot.set_chat_menu_button(
            chat_id=chat_id,
            menu_button=MenuButtonWebApp(text="📱 Hisobim", web_app=WebAppInfo(url=WORKER_WEBAPP_URL)),
        )
    except Exception as e:
        logging.warning(f"Xodim menu tugmasi o'rnatilmadi ({chat_id}): {e}")


async def set_worker_menu_buttons_for_bound(bot):
    """Telegramga ulangan xodimlarga /start bosmasdan ham "📱 Hisobim" tugmasi ko'rinsin."""
    try:
        workers = await asyncio.to_thread(fb_get, "workers") or {}
        tg_ids = set()
        for w in workers.values():
            if isinstance(w, dict) and w.get("tg_user_id"):
                try:
                    tg_ids.add(int(w["tg_user_id"]))
                except (TypeError, ValueError):
                    pass
        for tg_id in tg_ids:
            if tg_id in ALL_ADMIN_IDS:
                continue
            await set_worker_menu_button(bot, tg_id)
            await asyncio.sleep(0.1)
    except Exception as e:
        logging.warning(f"Xodim menu tugmalari o'rnatilmadi: {e}")


async def open_webapp_handler(update: Update, context: ContextTypes.DEFAULT_TYPE):
    user_id = update.effective_user.id
    if user_id not in ALL_ADMIN_IDS:
        return ConversationHandler.END
    await update.message.reply_text(
        "🌐 Admin panelni ochish uchun quyidagi tugmani bosing:",
        reply_markup=webapp_inline_keyboard(),
    )
    return ConversationHandler.END


async def start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    user_id = update.effective_user.id

    if user_id in ALL_ADMIN_IDS and update.effective_chat.type == "private":
        await set_admin_menu_button(context.bot, update.effective_chat.id)
    elif update.effective_chat.type == "private":
        await set_worker_menu_button(context.bot, update.effective_chat.id)
    else:
        try:
            await context.bot.set_chat_menu_button(
                chat_id=update.effective_chat.id,
                menu_button=MenuButtonDefault(),
            )
        except Exception:
            pass

    if user_id in ALL_ADMIN_IDS:
        branch = get_user_branch(user_id, context)
        workers = get_workers_by_branch(branch)
        active_cnt = sum(1 for w in workers if not w[4])
        paused_cnt = sum(1 for w in workers if w[4])
        today_str = now_uz().strftime("%Y-%m-%d")
        admin_name = ADMIN_NAMES[user_id]

        await update.message.reply_text(
            f"👨‍💼 **Bosh Administrator: {admin_name}** (`{today_str}`)\n"
            f"🏢 Faol filial: **{BRANCH_LABELS[branch]}**\n"
            f"🟢 Ishlayotganlar: {active_cnt} ta | ⏸ Pauzada: {paused_cnt} ta\n\n"
            f"Kerakli bo'limni tanlang:",
            parse_mode="Markdown",
            reply_markup=get_admin_menu(branch),
        )
        await update.message.reply_text(
            "🌐 WebApp admin panel:", reply_markup=webapp_inline_keyboard()
        )
    else:
        await update.message.reply_text(
            "👷‍♂️ **Xodimlar oynasi**\n"
            "Hisobingizni ko'rish va bildirishnomalarni ulash uchun 7 xonali ID kodingizni kiriting:",
            parse_mode="Markdown",
            reply_markup=WORKER_MENU,
        )
        return WORKER_CHECK_ID
    return ConversationHandler.END


async def switch_branch_handler(update: Update, context: ContextTypes.DEFAULT_TYPE):
    user_id = update.effective_user.id
    if user_id not in ALL_ADMIN_IDS:
        return ConversationHandler.END

    cur = get_user_branch(user_id, context)
    new_branch = "qoraqamish" if cur == "labzak" else "labzak"
    context.user_data["active_branch"] = new_branch

    workers = get_workers_by_branch(new_branch)
    active_cnt = sum(1 for w in workers if not w[4])
    paused_cnt = sum(1 for w in workers if w[4])

    await update.message.reply_text(
        f"🔄 Filial o'zgartirildi: **{BRANCH_LABELS[new_branch]}**\n"
        f"🟢 Ishlayotganlar: {active_cnt} ta | ⏸ Pauzada: {paused_cnt} ta",
        parse_mode="Markdown",
        reply_markup=get_admin_menu(new_branch),
    )
    return ConversationHandler.END


# --- NOTO'G'RI YOZILGAN BONUS / AVANS / JARIMANI O'CHIRISH ---
def build_delete_tx_keyboard(branch, worker_code=None):
    workers = fb_get("workers") or {}
    reports = fb_get("reports") or {}
    items = []
    for key, r in reports.items():
        if not isinstance(r, dict) or r.get("is_archived", False):
            continue
        w_code = r.get("worker_id_code")
        if worker_code and w_code != worker_code:
            continue
        w = workers.get(w_code)
        if not w or (w.get("branch") or "labzak") != branch:
            continue
        items.append((r.get("date", ""), key, w.get("name", w_code), r.get("type", "avans"), int(r.get("amount", 0)), r.get("note", "")))

    items.sort(key=lambda x: x[0], reverse=True)
    buttons = []
    for dt, key, w_name, t_type, amount, note in items[:20]:
        t_lbl = tx_type_label(t_type)
        note_s = f" ({note})" if note else ""
        buttons.append(
            [
                InlineKeyboardButton(
                    f"🗑 {w_name} | {t_lbl}: {amount:,} | {dt[5:16]}{note_s}",
                    callback_data=f"deltx_ask_{key}",
                )
            ]
        )

    back_cb = f"db_worker_{worker_code}" if worker_code else "tr_cancel"
    buttons.append([InlineKeyboardButton("🔙 Bekor qilish", callback_data=back_cb)])
    return InlineKeyboardMarkup(buttons), len(items)


async def handle_delete_tx_callback(update: Update, context: ContextTypes.DEFAULT_TYPE):
    query = update.callback_query
    user_id = query.from_user.id
    if user_id not in ALL_ADMIN_IDS:
        await query.answer()
        return

    branch = get_user_branch(user_id, context)
    data = query.data

    # Callback'ga faqat bir marta javob berish mumkin (ikkinchisi xato beradi)
    if not data.startswith("deltx_worker_"):
        await query.answer()

    if data == "deltx_list":
        kb, cnt = build_delete_tx_keyboard(branch)
        if cnt == 0:
            await query.edit_message_text(
                f"ℹ️ **{BRANCH_LABELS[branch]}** filialida yopilmagan amaliyotlar yo'q.",
                parse_mode="Markdown",
            )
            return
        await query.edit_message_text(
            f"🗑 **NOTO'G'RI YOZILGAN AMALIYOTNI O'CHIRISH ({BRANCH_LABELS[branch]})**\n"
            f"O'chirmoqchi bo'lgan yozuv ustiga bosing:",
            parse_mode="Markdown",
            reply_markup=kb,
        )
        return

    if data.startswith("deltx_worker_"):
        w_code = data.replace("deltx_worker_", "")
        kb, cnt = build_delete_tx_keyboard(branch, worker_code=w_code)
        if cnt == 0:
            await query.answer("Bu xodimda yopilmagan yozuv yo'q!", show_alert=True)
            return
        await query.answer()
        await query.edit_message_text(
            "🗑 **O'chirmoqchi bo'lgan yozuvni tanlang:**",
            parse_mode="Markdown",
            reply_markup=kb,
        )
        return

    if data.startswith("deltx_ask_"):
        r_key = data.replace("deltx_ask_", "")
        r = fb_get(f"reports/{r_key}")
        if not r or not isinstance(r, dict):
            await query.edit_message_text("❌ Ushbu yozuv allaqachon o'chirilgan.")
            return
        if r.get("is_archived", False):
            await query.edit_message_text("❌ Bu yozuv yopilgan oylikka tegishli, uni o'chirib bo'lmaydi.")
            return
        w = fb_get(f"workers/{r.get('worker_id_code')}") or {}
        t_lbl = tx_type_label(r.get("type", "avans"))
        note_s = f"\n📝 Izoh: {md(r.get('note'))}" if r.get("note") else ""
        kb = InlineKeyboardMarkup(
            [
                [
                    InlineKeyboardButton("✅ Ha, o'chirilsin", callback_data=f"deltx_confirm_{r_key}"),
                    InlineKeyboardButton("❌ Yo'q", callback_data="deltx_list"),
                ]
            ]
        )
        await query.edit_message_text(
            f"⚠️ **Haqiqatan ham ushbu yozuvni o'chirasizmi?**\n\n"
            f"👤 Xodim: **{md(w.get('name', 'Nomsiz'))}**\n"
            f"📌 Turi: **{t_lbl}**\n"
            f"💵 Summa: **{int(r.get('amount', 0)):,} so'm**\n"
            f"📅 Sana: `{r.get('date', '')}`{note_s}",
            parse_mode="Markdown",
            reply_markup=kb,
        )
        return

    if data.startswith("deltx_confirm_"):
        r_key = data.replace("deltx_confirm_", "")
        deleted = delete_transaction_by_key(r_key)
        if not deleted:
            await query.edit_message_text("❌ Yozuv topilmadi.")
            return

        w_code = deleted.get("worker_id_code")
        updated_s = get_worker_summary(w_code)
        t_lbl = tx_type_label(deleted.get("type", "avans"))
        amount = int(deleted.get("amount", 0))

        if updated_s:
            await notify_worker(
                context,
                updated_s["tg_user_id"],
                f"🗑 **Hisobingizdan xato yozuv o'chirildi!**\n"
                f"📌 Bekor qilingan {t_lbl}: **{amount:,} so'm** (`{deleted.get('date', '')}`)\n"
                f"━━━━━━━━━━━━━━\n"
                f"💰 Yangilangan sof qoldiq: **{updated_s['current_balance']:,} so'm**",
            )

        new_bal_line = (
            f"\n💰 Yangi qoldiq: **{updated_s['current_balance']:,} so'm**" if updated_s else ""
        )
        await query.edit_message_text(
            f"✅ **O'chirildi!** _(nusxasi zaxirada saqlandi)_\n"
            f"👤 Xodim: **{md(updated_s['name']) if updated_s else w_code}**\n"
            f"🗑 O'chirilgan {t_lbl}: **{amount:,} so'm**"
            f"{new_bal_line}",
            parse_mode="Markdown",
        )


# --- MA'LUMOTLAR BAZASI ---
async def show_database_menu(update: Update, context: ContextTypes.DEFAULT_TYPE):
    user_id = update.effective_user.id
    if user_id not in ALL_ADMIN_IDS:
        return ConversationHandler.END

    branch = get_user_branch(user_id, context)
    workers = get_workers_by_branch(branch)
    if not workers:
        await update.message.reply_text(
            f"🗄 **{BRANCH_LABELS[branch]}** ma'lumotlar bazasida hozircha ishchilar yo'q.",
            parse_mode="Markdown",
            reply_markup=get_admin_menu(branch),
        )
        return ConversationHandler.END

    buttons = [
        [
            InlineKeyboardButton(
                f"👤 {name} (ID: {code})",
                callback_data=f"db_worker_{code}",
            )
        ]
        for name, code, _, _, _, _, _, _ in workers
    ]

    await update.message.reply_text(
        f"🗄 **MA'LUMOTLAR BAZASI ({BRANCH_LABELS[branch]})**\n"
        f"Batafsil tarixini ko'rish va Telegram ulanishini boshqarish uchun xodimni tanlang:",
        parse_mode="Markdown",
        reply_markup=InlineKeyboardMarkup(buttons),
    )
    return ConversationHandler.END


def format_worker_db_message(db_data):
    s = db_data["summary"]
    archives = db_data["archives"]
    open_txs = db_data["open_txs"]
    archived_txs = db_data["archived_txs"]
    last_paid_date = db_data["last_paid_date"]
    last_paid_sum = db_data["last_paid_sum"]

    today_str = now_uz().strftime("%Y-%m-%d")
    holat = "⏸ PAUZADA" if s["is_paused"] else "🟢 ISHLAMOQDA"
    tg_status = f"Ulangan (`{s['tg_user_id']}`)" if s["tg_user_id"] else "Ulanmagan"

    msg = (
        f"🗄 **MA'LUMOTLAR BAZASI — {md(s['name'])}**\n"
        f"🏢 Filial: **{BRANCH_LABELS[s['branch']]}** | 🔑 ID: `{s['code']}`\n"
        f"🔔 Telegram: {tg_status}\n"
        f"📌 Holati: {holat} | 💰 Stavka: **{s['base_salary']:,} so'm**\n"
        f"━━━━━━━━━━━━━━━━━━━━\n\n"
    )

    if last_paid_date:
        msg += (
            f"📌 **1. OYLIK TARQATILGAN KUNDAN BERI ({last_paid_date[:10]} dan {today_str} gacha):**\n"
            f"• Oxirgi oylik olgan sana: `{last_paid_date}` (**{last_paid_sum:,} so'm**)\n"
        )
    else:
        msg += (
            f"📌 **1. ISH BOSHLAGAN KUNDAN BERI (`{s['start_date']}` dan `{today_str}` gacha):**\n"
            f"• Hali oylik yopilmagan (birinchi davr)\n"
        )

    msg += (
        f"• Hisob boshlangan sana: `{s['start_date']}`\n"
        f"• Ishlagan kunlari: **{s['worked_days_cur']} kun** (Pauza: {s['paused_days_cur']} kun)\n"
        f"• Ishlab topgan puli: **{s['earned_salary_cur']:,} so'm**\n"
    )
    if s["carryover_balance"] > 0:
        msg += f"• O'tgan oydan jamg'arma: **+{s['carryover_balance']:,} so'm**\n"
    elif s["carryover_balance"] < 0:
        msg += f"• O'tgan oydan qarz: **-{abs(s['carryover_balance']):,} so'm**\n"

    msg += (
        f"• Shu davrda olgan avanslari: **{s['total_taken']:,} so'm**\n"
        f"• Shu davrda jarimalari: **{s['total_penalty']:,} so'm**\n"
        f"• Shu davrda olgan bonuslari: **{s['total_bonus']:,} so'm**\n"
        f"• 👉 **Hozirgi sof qoldiq:** **{s['current_balance']:,} so'm**\n"
        f"{format_late_periods(s['late'])}\n"
    )

    msg += "🧾 **Shu davrdagi amaliyotlar (sana bo'yicha):**\n"
    if not open_txs:
        msg += "_Hozircha yozuv yo'q._\n\n"
    else:
        for tx in open_txs[:15]:
            t_lbl = tx_type_label(tx["type"])
            note_s = f" ({md(tx['note'])})" if tx["note"] else ""
            msg += f"  • `{tx['date']}` — {t_lbl}: **{tx['amount']:,} so'm**{note_s}\n"
        msg += "\n"

    msg += "━━━━━━━━━━━━━━━━━━━━\n"
    msg += "📅 **2. O'TGAN OYLAR BO'YICHA TARIX:**\n"
    if not archives:
        msg += "_Hali yopilgan oyliklar tarixi yo'q._\n\n"
    else:
        for idx, arc in enumerate(archives[:10], 1):
            p_month = arc.get("period_month") or arc.get("paid_date", "")[:7]
            w_days = arc.get("worked_days")
            days_txt = f"{w_days} kun ishlagan" if w_days is not None else md(arc.get("note", ""))
            msg += (
                f"\n**{idx}) {p_month} oyi** ({days_txt})\n"
                f"   • Oylik olgan sana: `{arc.get('paid_date', '')}`\n"
                f"   • Qo'liga olgan oyligi: **{int(arc.get('paid_amount', 0)):,} so'm**\n"
                f"   • Avans: {int(arc.get('total_taken', 0)):,} | Jarima: {int(arc.get('total_penalty', 0)):,} | Bonus: {int(arc.get('total_bonus', 0)):,}\n"
            )
            nc = int(arc.get("next_carryover", 0))
            if nc > 0:
                msg += f"   • Jamg'armaga o'tdi: +{nc:,} so'm\n"
            elif nc < 0:
                msg += f"   • Keyingi oyga qarz: -{abs(nc):,} so'm\n"

    if archived_txs:
        msg += "\n📜 **Avvalgi oylardagi avans/jarima/bonuslar:**\n"
        for tx in archived_txs[:12]:
            t_lbl = tx_type_label(tx["type"])
            note_s = f" ({md(tx['note'])})" if tx["note"] else ""
            msg += f"  • `{tx['date']}` — {t_lbl}: {tx['amount']:,} so'm{note_s}\n"

    return msg


async def handle_database_callback(update: Update, context: ContextTypes.DEFAULT_TYPE):
    query = update.callback_query
    user_id = query.from_user.id
    if user_id not in ALL_ADMIN_IDS:
        await query.answer()
        return

    branch = get_user_branch(user_id, context)

    if query.data.startswith("db_unbind_"):
        code = query.data.replace("db_unbind_", "")
        w_name = unbind_worker_telegram(code)
        if w_name:
            await query.answer(f"🔓 {w_name} ning Telegram ulanishi uzildi!", show_alert=True)
        else:
            await query.answer("Xodim topilmadi", show_alert=True)
        db_data = get_worker_full_database(code)
        if db_data:
            msg = truncate_message(format_worker_db_message(db_data))
            kb_rows = [
                [
                    InlineKeyboardButton(
                        "📥 Xodim tarixini Excel (.xlsx) yuklash",
                        callback_data=f"db_excel_{code}",
                    )
                ],
                [InlineKeyboardButton("🔙 Xodimlar ro'yxatiga qaytish", callback_data="db_back")],
            ]
            await query.edit_message_text(msg, parse_mode="Markdown", reply_markup=InlineKeyboardMarkup(kb_rows))
        return

    await query.answer()

    if query.data == "db_back":
        workers = get_workers_by_branch(branch)
        buttons = [
            [
                InlineKeyboardButton(
                    f"👤 {name} (ID: {code})",
                    callback_data=f"db_worker_{code}",
                )
            ]
            for name, code, _, _, _, _, _, _ in workers
        ]
        if not buttons:
            await query.edit_message_text(f"🗄 {BRANCH_LABELS[branch]} bazasida ishchilar yo'q.")
            return
        await query.edit_message_text(
            f"🗄 **MA'LUMOTLAR BAZASI ({BRANCH_LABELS[branch]})**\n"
            f"Batafsil tarixini ko'rish uchun xodimni tanlang:",
            parse_mode="Markdown",
            reply_markup=InlineKeyboardMarkup(buttons),
        )
        return

    if query.data.startswith("db_excel_"):
        code = query.data.replace("db_excel_", "")
        db_data = get_worker_full_database(code)
        if not db_data:
            return

        s = db_data["summary"]
        wb = openpyxl.Workbook()

        ws1 = wb.active
        ws1.title = "Oyliklar Tarixi"
        headers1 = [
            "Xodim",
            "Filial",
            "Davr (Oy)",
            "Ishlagan kun",
            "Stavka",
            "Olingan Avans",
            "Jarima",
            "Bonus",
            "Qo'liga Berildi",
            "Keyingi Oyga O'tdi",
            "Sana",
            "Izoh",
        ]
        ws1.append(headers1)
        h_fill = PatternFill(start_color="1E3A8A", end_color="1E3A8A", fill_type="solid")
        h_font = Font(bold=True, color="FFFFFF")
        for c in ws1[1]:
            c.fill = h_fill
            c.font = h_font

        ws1.append(
            [
                s["name"],
                BRANCH_LABELS[s["branch"]],
                "JORIY (Yopilmagan)",
                s["worked_days_cur"],
                s["base_salary"],
                s["total_taken"],
                s["total_penalty"],
                s["total_bonus"],
                0,
                s["current_balance"],
                f"{s['start_date']} dan",
                "Oylik tarqatilgan kundan beri",
            ]
        )

        for arc in db_data["archives"]:
            ws1.append(
                [
                    s["name"],
                    BRANCH_LABELS[s["branch"]],
                    arc.get("period_month", ""),
                    arc.get("worked_days", ""),
                    int(arc.get("base_salary", 0)),
                    int(arc.get("total_taken", 0)),
                    int(arc.get("total_penalty", 0)),
                    int(arc.get("total_bonus", 0)),
                    int(arc.get("paid_amount", 0)),
                    int(arc.get("next_carryover", 0)),
                    arc.get("paid_date", ""),
                    arc.get("note", ""),
                ]
            )

        ws2 = wb.create_sheet(title="Avans Jarima Bonus")
        ws2.append(["Sana va Vaqt", "Turi", "Summa (so'm)", "Holati", "Izoh"])
        for c in ws2[1]:
            c.fill = h_fill
            c.font = h_font

        all_txs = db_data["open_txs"] + db_data["archived_txs"]
        all_txs.sort(key=lambda x: x["date"], reverse=True)
        for tx in all_txs:
            ws2.append(
                [
                    tx["date"],
                    tx_type_label(tx["type"]),
                    tx["amount"],
                    "Yopilgan (Arxiv)" if tx["is_archived"] else "Joriy (Yopilmagan)",
                    tx["note"],
                ]
            )

        for ws in (ws1, ws2):
            for col in ws.columns:
                max_len = max(len(str(cell.value or "")) for cell in col)
                ws.column_dimensions[col[0].column_letter].width = max_len + 4

        bio = io.BytesIO()
        wb.save(bio)
        bio.seek(0)
        safe_name = "".join(ch if ch.isalnum() else "_" for ch in s["name"]) or s["code"]
        await query.message.reply_document(
            document=bio,
            filename=f"Baza_{safe_name}_{now_uz().strftime('%Y-%m-%d')}.xlsx",
            caption=f"🗄 **{md(s['name'])}** — to'liq ma'lumotlar bazasi (barcha oylar va amaliyotlar tarixi).",
            parse_mode="Markdown",
        )
        return

    if query.data.startswith("db_worker_"):
        code = query.data.replace("db_worker_", "")
        db_data = get_worker_full_database(code)
        if not db_data:
            await query.edit_message_text("❌ Xodim ma'lumotlari topilmadi.")
            return

        msg = truncate_message(format_worker_db_message(db_data))

        kb_rows = []
        if db_data["summary"]["tg_user_id"]:
            kb_rows.append(
                [
                    InlineKeyboardButton(
                        "🔓 Telegram ulanishini uzish (Qayta ulash uchun)",
                        callback_data=f"db_unbind_{code}",
                    )
                ]
            )
        if db_data["open_txs"]:
            kb_rows.append(
                [
                    InlineKeyboardButton(
                        "🗑 Noto'g'ri yozuvni o'chirish",
                        callback_data=f"deltx_worker_{code}",
                    )
                ]
            )
        kb_rows.append(
            [
                InlineKeyboardButton(
                    "📥 Xodim tarixini Excel (.xlsx) yuklash",
                    callback_data=f"db_excel_{code}",
                )
            ]
        )
        kb_rows.append([InlineKeyboardButton("🔙 Xodimlar ro'yxatiga qaytish", callback_data="db_back")])

        await query.edit_message_text(msg, parse_mode="Markdown", reply_markup=InlineKeyboardMarkup(kb_rows))


async def check_worker_stats(update: Update, context: ContextTypes.DEFAULT_TYPE):
    user_tg_id = update.effective_user.id
    now_ts = time.time()

    # Brute-force tekshiruvi
    rec = WORKER_LOGIN_ATTEMPTS.get(user_tg_id)
    if rec and rec.get("blocked_until", 0) and rec["blocked_until"] <= now_ts:
        # Blok muddati tugadi — hisoblagichni yangidan boshlaymiz
        WORKER_LOGIN_ATTEMPTS.pop(user_tg_id, None)
        rec = None
    if rec and rec.get("blocked_until", 0) > now_ts:
        rem_min = int((rec["blocked_until"] - now_ts) // 60) + 1
        await update.message.reply_text(
            f"⛔️ Juda ko'p noto'g'ri urinish! Xavfsizlik uchun {rem_min} daqiqadan keyin urinib ko'ring."
        )
        return WORKER_CHECK_ID

    text = update.message.text.strip()
    if text == "🔍 Hisobimni tekshirish":
        await update.message.reply_text("7 xonali ID kodingizni kiriting:")
        return WORKER_CHECK_ID

    if not text.isdigit() or len(text) != 7:
        await update.message.reply_text(
            "❌ Noto'g'ri format. 7 xonali raqamli ID kodni kiriting:"
        )
        return WORKER_CHECK_ID

    data = get_worker_summary(text)
    if not data:
        fails = (rec.get("fails", 0) if rec else 0) + 1
        blocked_until = now_ts + 900 if fails >= 5 else 0
        WORKER_LOGIN_ATTEMPTS[user_tg_id] = {"fails": fails, "blocked_until": blocked_until}
        await update.message.reply_text(
            "❌ Bunday ID kod topilmadi. Qaytadan kiriting:"
        )
        return WORKER_CHECK_ID

    # ID o'g'irlanishidan himoya: agar ID boshqa Telegram akkauntga ulangan bo'lsa, bloklash
    if data["tg_user_id"] and int(data["tg_user_id"]) != int(user_tg_id):
        await update.message.reply_text(
            "🔒 **Ushbu ID kod allaqachon boshqa Telegram hisobiga ulangan!**\n"
            "Agar telefon raqamingizni almashtirgan bo'lsangiz, bosh administratordan (Dilshodbek yoki Anvar) Telegram ulanishini uzib berishni so'rang.",
            parse_mode="Markdown",
        )
        return WORKER_CHECK_ID

    WORKER_LOGIN_ATTEMPTS.pop(user_tg_id, None)

    newly_bound = False
    if not data["tg_user_id"]:
        bind_worker_telegram(text, user_tg_id)
        newly_bound = True

    holat_badge = (
        "⏸ PAUZADA (Oylik yozilishi to'xtatilgan)"
        if data["is_paused"]
        else "🟢 ISHLAMOQDA"
    )
    status = (
        f"✅ Bugungi kunga jami sof qoldiq: {data['current_balance']:,} so'm"
        if data["current_balance"] >= 0
        else f"⚠️ Ortiqcha olingan (jami qarz): {abs(data['current_balance']):,} so'm"
    )

    msg = ""
    if newly_bound:
        msg += "🔔 _Telegram hisobingiz ushbu ID ga himoyalangan holda biriktirildi! Endi faqat sizning akkauntingizdan kirish mumkin._\n\n"

    carry_line = format_carryover_line(data["carryover_balance"])

    msg += (
        f"👤 **Xodim:** {md(data['name'])} (🏢 {BRANCH_LABELS.get(data['branch'], data['branch'])})\n"
        f"📌 **Holati:** {holat_badge}\n"
        f"📅 **Ish boshlagan sana:** `{data['start_date']}`\n"
        f"💰 **1 oylik stavka (100%):** {data['base_salary']:,} so'm\n"
        f"{carry_line}"
        f"📈 **Ishlagan kunlari ({data['worked_days_cur']} kun, pauza: {data['paused_days_cur']} kun — {data['percent_cur']}%):** {data['earned_salary_cur']:,} so'm\n"
        f"🎁 **Bonuslar:** {data['total_bonus']:,} so'm\n"
        f"💸 **Olingan pullar (avans):** {data['total_taken']:,} so'm\n"
        f"⚠️ **Jarimalar:** {data['total_penalty']:,} so'm\n"
        f"━━━━━━━━━━━━━━\n"
        f"{format_late_periods(data['late'])}"
        f"**{status}**\n\n"
        f"📜 **Yopilmagan avans, jarima va bonuslar:**\n"
    )

    if not data["transactions"]:
        msg += "Hozircha yozuv yo'q."
    else:
        for amount, t_type, note, date, _ in data["transactions"][:15]:
            note_str = f" ({md(note)})" if note else ""
            label = tx_type_label(t_type).upper()
            msg += f"• {date[:16]} | {label}: {amount:,} so'm{note_str}\n"

    await reply_long(update.message, msg, parse_mode="Markdown", reply_markup=WORKER_MENU)
    if update.effective_chat.type == "private":
        await set_worker_menu_button(context.bot, update.effective_chat.id)
        await update.message.reply_text(
            "📱 Hisobingizni qulay ko'rinishda (oylar bo'yicha tarix bilan) ko'rish uchun:",
            reply_markup=worker_webapp_inline_keyboard(),
        )
    return WORKER_CHECK_ID


async def start_edit_salary(update: Update, context: ContextTypes.DEFAULT_TYPE):
    user_id = update.effective_user.id
    if user_id not in ALL_ADMIN_IDS:
        return ConversationHandler.END
    branch = get_user_branch(user_id, context)
    workers = get_workers_by_branch(branch)
    if not workers:
        await update.message.reply_text(f"{BRANCH_LABELS[branch]} filialida ishchilar yo'q.")
        return ConversationHandler.END

    buttons = [
        [
            InlineKeyboardButton(
                f"👤 {name} (Hozirgi: {salary:,} so'm)",
                callback_data=f"editsal_{code}",
            )
        ]
        for name, code, salary, _, _, _, _, _ in workers
    ]
    buttons.append(
        [InlineKeyboardButton("❌ Bekor qilish", callback_data="editsal_cancel")]
    )

    await update.message.reply_text(
        f"✏️ **Stavkani tahrirlash ({BRANCH_LABELS[branch]})**\nQaysi ishchining oylik maoshini o'zgartirmoqchisiz?",
        parse_mode="Markdown",
        reply_markup=InlineKeyboardMarkup(buttons),
    )
    return EDIT_SAL_AMOUNT


async def edit_salary_selected(
    update: Update, context: ContextTypes.DEFAULT_TYPE
):
    query = update.callback_query
    await query.answer()

    if query.data == "editsal_cancel":
        await query.edit_message_text("❌ Bekor qilindi.")
        return ConversationHandler.END

    code = query.data.replace("editsal_", "")
    worker = get_worker_summary(code)
    if not worker:
        await query.edit_message_text("❌ Xodim topilmadi (o'chirilgan bo'lishi mumkin).")
        return ConversationHandler.END
    context.user_data["edit_sal_code"] = code
    await query.edit_message_text(
        f"👤 Tanlandi: **{md(worker['name'])}**\n"
        f"💰 Hozirgi stavkasi: {worker['base_salary']:,} so'm\n\n"
        f"Yangi 1 oylik (100%) maosh miqdorini faqat raqamda kiriting:",
        parse_mode="Markdown",
    )
    return EDIT_SAL_AMOUNT


async def finish_edit_salary(update: Update, context: ContextTypes.DEFAULT_TYPE):
    user_id = update.effective_user.id
    branch = get_user_branch(user_id, context)
    text = update.message.text.strip().replace(" ", "")
    if not text.isdigit():
        await update.message.reply_text("Faqat raqam kiriting:")
        return EDIT_SAL_AMOUNT

    new_sal = int(text)
    if new_sal <= 0:
        await update.message.reply_text("Stavka 0 dan katta bo'lishi kerak:")
        return EDIT_SAL_AMOUNT
    code = context.user_data.get("edit_sal_code")
    worker = get_worker_summary(code)
    if not worker:
        await update.message.reply_text(
            "❌ Avval ro'yxatdan xodimni tanlang.", reply_markup=get_admin_menu(branch)
        )
        return ConversationHandler.END
    context.user_data.pop("edit_sal_code", None)
    update_worker_salary(code, new_sal)

    await notify_worker(
        context,
        worker["tg_user_id"],
        f"📢 **Stavkangiz yangilandi!**\nSizning 1 oylik (100%) maoshingiz **{new_sal:,} so'm** etib belgilandi.",
    )

    await update.message.reply_text(
        f"✅ **{md(worker['name'])}** ning yangi oylik stavkasi **{new_sal:,} so'm** etib saqlandi!\n"
        f"_(Yangi stavka bugundan boshlab hisoblanadi, o'tgan kunlar eski stavkada qoladi)_",
        parse_mode="Markdown",
        reply_markup=get_admin_menu(branch),
    )
    return ConversationHandler.END


def build_pause_keyboard(branch):
    workers = get_workers_by_branch(branch)
    buttons = []
    for name, code, _, _, is_paused, _, _, _ in workers:
        icon = (
            "⏸ Pauzada (Ishga qaytarish)"
            if is_paused
            else "🟢 Ishlayapti (Pauza qilish)"
        )
        buttons.append(
            [
                InlineKeyboardButton(
                    f"{name} — {icon}",
                    callback_data=f"toggle_pause_{code}",
                )
            ]
        )
    buttons.append(
        [InlineKeyboardButton("🔙 Yopish", callback_data="pause_close")]
    )
    return InlineKeyboardMarkup(buttons)


async def pause_menu(update: Update, context: ContextTypes.DEFAULT_TYPE):
    user_id = update.effective_user.id
    if user_id not in ALL_ADMIN_IDS:
        return ConversationHandler.END
    branch = get_user_branch(user_id, context)
    workers = get_workers_by_branch(branch)
    if not workers:
        await update.message.reply_text(
            f"{BRANCH_LABELS[branch]} filialida ishchilar yo'q.",
            reply_markup=get_admin_menu(branch),
        )
        return ConversationHandler.END

    await update.message.reply_text(
        build_pause_text(branch, workers), parse_mode="Markdown", reply_markup=build_pause_keyboard(branch)
    )
    return ConversationHandler.END


def build_pause_text(branch, workers):
    # Avval "Yo`q" ichidagi ` belgisi Markdown'ni buzib, menyu ochilmay qolardi
    active_list = [md(w[0]) for w in workers if not w[4]]
    paused_list = [md(w[0]) for w in workers if w[4]]
    return truncate_message(
        f"⏸ **PAUZA BOSHQARUVI ({BRANCH_LABELS[branch]})**\n\n"
        f"🟢 **Ishlayotganlar ({len(active_list)}):** {', '.join(active_list) if active_list else 'yo‘q'}\n"
        f"⏸ **Pauzadagilar ({len(paused_list)}):** {', '.join(paused_list) if paused_list else 'yo‘q'}\n\n"
        f"Holatini o'zgartirish uchun ishchining ustiga bosing:"
    )


async def handle_pause_callback(
    update: Update, context: ContextTypes.DEFAULT_TYPE
):
    query = update.callback_query
    user_id = query.from_user.id
    if user_id not in ALL_ADMIN_IDS:
        await query.answer()
        return

    if query.data == "pause_close":
        await query.answer()
        await query.edit_message_text("✅ Pauza boshqaruvi oynasi yopildi.")
        return

    branch = get_user_branch(user_id, context)
    if query.data.startswith("toggle_pause_"):
        code = query.data.replace("toggle_pause_", "")
        res = toggle_worker_pause(code)
        if not res:
            await query.answer("Xodim topilmadi", show_alert=True)
        else:
            name, new_state, t_date, tg_id = res
            if new_state == "paused":
                await query.answer(
                    f"⏸ {name} {t_date} dan pauzaga olindi!", show_alert=True
                )
                await notify_worker(
                    context,
                    tg_id,
                    f"⏸ **Sizning hisobingiz pauzaga qo'yildi ({t_date})**\nIshga qaytguningizcha kunlik oylik yozilishi vaqtincha to'xtatildi.",
                )
            else:
                await query.answer(
                    f"🟢 {name} {t_date} dan ishga qaytarildi!", show_alert=True
                )
                await notify_worker(
                    context,
                    tg_id,
                    f"🟢 **Siz yana ishga qaytarildingiz ({t_date})**\nBugundan boshlab kunlik oylik hisoblanishi davom etadi.",
                )

        workers = get_workers_by_branch(branch)
        await query.edit_message_text(
            build_pause_text(branch, workers), parse_mode="Markdown", reply_markup=build_pause_keyboard(branch)
        )


async def start_add_worker(update: Update, context: ContextTypes.DEFAULT_TYPE):
    user_id = update.effective_user.id
    if user_id not in ALL_ADMIN_IDS:
        return ConversationHandler.END
    branch = get_user_branch(user_id, context)
    await update.message.reply_text(
        f"🏢 **{BRANCH_LABELS[branch]}** filiali uchun yangi ishchining ism-familiyasini kiriting:",
        parse_mode="Markdown",
    )
    return ADD_NAME


async def get_worker_name(update: Update, context: ContextTypes.DEFAULT_TYPE):
    name = update.message.text.strip()[:60]
    if not name:
        await update.message.reply_text("Ism-familiyani kiriting:")
        return ADD_NAME
    context.user_data["new_name"] = name
    await update.message.reply_text(
        "Ushbu ishchining 1 oylik (100%) maoshini faqat raqamda kiriting (masalan: 3000000):"
    )
    return ADD_SALARY


async def get_worker_salary(update: Update, context: ContextTypes.DEFAULT_TYPE):
    user_id = update.effective_user.id
    branch = get_user_branch(user_id, context)
    text = update.message.text.strip().replace(" ", "")
    if not text.isdigit():
        await update.message.reply_text("Faqat raqam kiriting:")
        return ADD_SALARY

    name = context.user_data.get("new_name")
    salary = int(text)
    if not name:
        await update.message.reply_text("❌ Qaytadan boshlang.", reply_markup=get_admin_menu(branch))
        return ConversationHandler.END
    if salary <= 0:
        await update.message.reply_text("Oylik 0 dan katta bo'lishi kerak:")
        return ADD_SALARY
    try:
        id_code, start_d = add_worker(name, salary, branch=branch)
    except FirebaseError:
        await update.message.reply_text(
            "❌ Bazaga ulanib bo'lmadi, ishchi qo'shilmadi. Birozdan keyin qayta urinib ko'ring.",
            reply_markup=get_admin_menu(branch),
        )
        return ConversationHandler.END
    context.user_data.pop("new_name", None)

    await update.message.reply_text(
        f"✅ **Ishchi qo'shildi!**\n\n"
        f"🏢 Filial: **{BRANCH_LABELS[branch]}**\n"
        f"👤 Ismi: {md(name)}\n"
        f"📅 Ish boshlagan sana: `{start_d}`\n"
        f"💰 100% Oyligi: {salary:,} so'm\n"
        f"🔑 ID kodi: `{id_code}`",
        parse_mode="Markdown",
        reply_markup=get_admin_menu(branch),
    )
    return ConversationHandler.END


async def start_del_worker(update: Update, context: ContextTypes.DEFAULT_TYPE):
    user_id = update.effective_user.id
    if user_id not in ALL_ADMIN_IDS:
        return ConversationHandler.END
    branch = get_user_branch(user_id, context)
    await update.message.reply_text(
        f"🏢 **{BRANCH_LABELS[branch]}** filialidan o'chirmoqchi bo'lgan ishchining 7 xonali ID kodini kiriting:",
        parse_mode="Markdown",
    )
    return DEL_ID


async def finish_del_worker(update: Update, context: ContextTypes.DEFAULT_TYPE):
    user_id = update.effective_user.id
    branch = get_user_branch(user_id, context)
    code = update.message.text.strip()
    if not code.isdigit() or len(code) != 7:
        await update.message.reply_text("❌ 7 xonali raqamli ID kiriting:")
        return DEL_ID
    if delete_worker(code, allowed_branch=branch):
        await update.message.reply_text(
            f"🗑 ID `{code}` egasi ro'yxatdan o'chirildi.\n"
            f"_(Uning barcha ma'lumotlari zaxirada saqlandi, kerak bo'lsa tiklash mumkin.)_",
            parse_mode="Markdown",
            reply_markup=get_admin_menu(branch),
        )
    else:
        await update.message.reply_text(
            f"❌ Ushbu ID **{BRANCH_LABELS[branch]}** filialida topilmadi.",
            parse_mode="Markdown",
            reply_markup=get_admin_menu(branch),
        )
    return ConversationHandler.END


async def start_transaction(update: Update, context: ContextTypes.DEFAULT_TYPE):
    user_id = update.effective_user.id
    if user_id not in ALL_ADMIN_IDS:
        return ConversationHandler.END
    branch = get_user_branch(user_id, context)
    workers = get_workers_by_branch(branch)
    if not workers:
        await update.message.reply_text(f"{BRANCH_LABELS[branch]} filialida ishchilar yo'q.")
        return ConversationHandler.END

    buttons = [
        [
            InlineKeyboardButton(
                "🗑 Noto'g'ri yozilgan amaliyotni o'chirish",
                callback_data="deltx_list",
            )
        ]
    ]
    for name, code, _, _, _, _, _, _ in workers:
        buttons.append(
            [
                InlineKeyboardButton(
                    f"👤 {name} ({code})", callback_data=f"tr_sel_{code}"
                )
            ]
        )
    buttons.append(
        [InlineKeyboardButton("❌ Bekor qilish", callback_data="tr_cancel")]
    )
    await update.message.reply_text(
        f"💸 **Pul berish / Bonus / Jarima ({BRANCH_LABELS[branch]})**\nXodimni tanlang yoki xato yozuvni o'chiring:",
        parse_mode="Markdown",
        reply_markup=InlineKeyboardMarkup(buttons),
    )
    return TRANS_TYPE


async def tr_worker_selected(update: Update, context: ContextTypes.DEFAULT_TYPE):
    query = update.callback_query
    await query.answer()

    if query.data == "tr_cancel":
        await query.edit_message_text("❌ Bekor qilindi.")
        return ConversationHandler.END

    code = query.data.replace("tr_sel_", "")
    worker = get_worker_summary(code)
    if not worker:
        await query.edit_message_text("❌ Xodim topilmadi (o'chirilgan bo'lishi mumkin).")
        return ConversationHandler.END
    context.user_data["trans_id"] = code
    context.user_data["trans_name"] = worker["name"]
    context.user_data["trans_branch"] = worker["branch"]

    kb = ReplyKeyboardMarkup(
        [["Avans (Xarajat)", "Bonus"], ["⚠️ Jarima (Ushlab qolish)"]], resize_keyboard=True
    )
    await query.edit_message_text(
        f"👤 Tanlandi: **{md(worker['name'])}** ({BRANCH_LABELS[worker['branch']]})",
        parse_mode="Markdown",
    )
    await query.message.reply_text("Amaliyot turini tanlang:", reply_markup=kb)
    return TRANS_TYPE


async def get_trans_type(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not context.user_data.get("trans_id"):
        await update.message.reply_text("Avval yuqoridagi ro'yxatdan xodimni tanlang:")
        return TRANS_TYPE
    raw = update.message.text.strip().lower()
    if "avans" in raw:
        t_type = "avans"
    elif "bonus" in raw:
        t_type = "bonus"
    elif "jarima" in raw:
        t_type = "jarima"
    else:
        await update.message.reply_text("Tugmalardan birini tanlang:")
        return TRANS_TYPE

    context.user_data["trans_type"] = t_type
    await update.message.reply_text("Summani kiriting (masalan: 150000):")
    return TRANS_AMOUNT


async def get_trans_amount(update: Update, context: ContextTypes.DEFAULT_TYPE):
    text = update.message.text.strip().replace(" ", "")
    if not text.isdigit() or int(text) <= 0:
        await update.message.reply_text("Faqat 0 dan katta raqam kiriting:")
        return TRANS_AMOUNT

    context.user_data["trans_amount"] = int(text)
    now = now_uz()
    today_s = now.strftime("%Y-%m-%d")
    yest_s = (now - timedelta(days=1)).strftime("%Y-%m-%d")

    kb = ReplyKeyboardMarkup(
        [[f"📅 Bugun ({today_s})", f"⏪ Kecha ({yest_s})"]],
        resize_keyboard=True,
    )
    await update.message.reply_text(
        "Sanani tanlang yoki `YYYY-MM-DD` formatida yozing (masalan: `2026-12-05`):",
        parse_mode="Markdown",
        reply_markup=kb,
    )
    return TRANS_DATE


async def get_trans_date(update: Update, context: ContextTypes.DEFAULT_TYPE):
    raw = update.message.text.strip()
    now = now_uz()
    if "Bugun" in raw:
        chosen_date = now.strftime("%Y-%m-%d")
    elif "Kecha" in raw:
        chosen_date = (now - timedelta(days=1)).strftime("%Y-%m-%d")
    else:
        try:
            datetime.strptime(raw, "%Y-%m-%d")
            chosen_date = raw
        except Exception:
            await update.message.reply_text("❌ Noto'g'ri sana. Tugmani bosing yoki `2026-12-06` ko'rinishida kiriting:")
            return TRANS_DATE

    context.user_data["trans_date"] = chosen_date
    await update.message.reply_text(
        "Izoh yozing (masalan: Tushlikka, Kechikish uchun yoki '-' yuboring):"
    )
    return TRANS_NOTE


async def finish_transaction(update: Update, context: ContextTypes.DEFAULT_TYPE):
    user_id = update.effective_user.id
    branch = get_user_branch(user_id, context)
    note = update.message.text.strip()[:200]
    if note == "-":
        note = ""

    code = context.user_data.get("trans_id")
    if not code or "trans_amount" not in context.user_data or "trans_type" not in context.user_data:
        await update.message.reply_text("❌ Qaytadan boshlang.", reply_markup=get_admin_menu(branch))
        return ConversationHandler.END
    name = context.user_data["trans_name"]
    w_branch = context.user_data.get("trans_branch", branch)
    t_type = context.user_data["trans_type"]
    amount = context.user_data["trans_amount"]
    custom_date = context.user_data.get("trans_date")

    try:
        saved_dt = add_transaction(code, amount, t_type, note, branch=w_branch, custom_date_str=custom_date)
    except FirebaseError:
        await update.message.reply_text(
            "❌ Bazaga ulanib bo'lmadi, amaliyot SAQLANMADI. Qayta urinib ko'ring.",
            reply_markup=get_admin_menu(branch),
        )
        return ConversationHandler.END
    for k in ("trans_id", "trans_name", "trans_branch", "trans_type", "trans_amount", "trans_date"):
        context.user_data.pop(k, None)
    updated_summary = get_worker_summary(code) or {"tg_user_id": None, "current_balance": 0}

    label_uz = tx_type_label(t_type)
    note_line = f"\n📝 Izoh: {md(note)}" if note else ""

    await notify_worker(
        context,
        updated_summary["tg_user_id"],
        f"💳 **Hisobingizda yangi amaliyot!** ({BRANCH_LABELS[w_branch]})\n"
        f"📌 Turi: **{label_uz}**\n"
        f"💵 Summa: **{amount:,} so'm**\n"
        f"📅 Sana: `{saved_dt}`{note_line}\n"
        f"━━━━━━━━━━━━━━\n"
        f"💰 Bugungi kunga jami sof qoldiq: **{updated_summary['current_balance']:,} so'm**",
    )

    await update.message.reply_text(
        f"✅ **Saqlandi va xodimga xabar yuborildi!**\n"
        f"👤 {md(name)} (`{code}`)\n📌 {label_uz}: {amount:,} so'm\n📅 Sana: `{saved_dt}`{note_line}",
        parse_mode="Markdown",
        reply_markup=get_admin_menu(branch),
    )
    return ConversationHandler.END


# --- OYLIK TARQATISH ---
async def distribute_salary_menu(
    update: Update, context: ContextTypes.DEFAULT_TYPE
):
    user_id = update.effective_user.id
    if user_id not in ALL_ADMIN_IDS:
        return ConversationHandler.END
    branch = get_user_branch(user_id, context)
    summaries = get_branch_summaries(branch, for_payout=True)
    if not summaries:
        await update.message.reply_text(
            f"{BRANCH_LABELS[branch]} filialida ishchilar yo'q.",
            reply_markup=get_admin_menu(branch),
        )
        return ConversationHandler.END

    total_spent = sum(s["last_paid_amount"] for s in summaries if s["is_paid_current"])
    unpaid = [s for s in summaries if not s["is_paid_current"]]
    if not unpaid:
        kb = InlineKeyboardMarkup(
            [
                [
                    InlineKeyboardButton(
                        "🔄 Yangi oyni boshlash",
                        callback_data="start_new_month",
                    )
                ]
            ]
        )
        await update.message.reply_text(
            f"🎉 **{BRANCH_LABELS[branch]} filialida barcha {len(summaries)} ta xodimga oylik tarqatildi!**\n"
            f"💰 Oylikda jami ketgan pul: **{total_spent:,} so'm**\n\n"
            f"Keyingi oy hisob-kitobini ochish uchun quyidagi tugmani bosing:",
            parse_mode="Markdown",
            reply_markup=kb,
        )
        return ConversationHandler.END

    payday = BRANCH_PAYDAY.get(branch, 1)
    period_line = f"📅 Davr har oyning **{payday}-sanasida** yopiladi\n"
    if any(int(s["period_end"][8:]) != payday for s in unpaid):
        period_line += "⚠️ Oylik kuni kelmagan xodimga hozir bersangiz, davri bugungi kun bilan yopiladi\n"
    msg = (
        f"📊 **OYLIK TARQATISH ({BRANCH_LABELS[branch]})**\n"
        f"{period_line}"
        f"👥 Oylik olmaganlar: **{len(unpaid)}/{len(summaries)} kishi**\n\n"
    )
    total_payout = 0

    for idx, s in enumerate(unpaid, 1):
        bal = s["current_balance"]
        if bal > 0:
            total_payout += bal

        carry_str = ""
        if s["carryover_balance"] > 0:
            carry_str = f" | Jamg'arma: +{s['carryover_balance']:,}"
        elif s["carryover_balance"] < 0:
            carry_str = f" | O'tgan qarz: -{abs(s['carryover_balance']):,}"

        pen_str = f" | Jarima: {s['total_penalty']:,}" if s["total_penalty"] > 0 else ""

        holat = (
            f"✅ Shu kungacha sof balans: +{bal:,} so'm"
            if bal >= 0
            else f"⚠️ Qarzi bor: -{abs(bal):,} so'm"
        )
        msg += (
            f"{idx}. 👤 **{md(s['name'])}** (`{s['code']}`)\n"
            f"   Ishladi: {s['worked_days_cur']} kun ({s['start_date']} dan {s['period_end']} gacha) • Pauza: {s['paused_days_cur']} kun\n"
            f"   Yig'ildi: {s['earned_salary_cur']:,} | Bonus: {s['total_bonus']:,} | Olgan: {s['total_taken']:,}{pen_str}{carry_str}\n"
            f"   👉 {holat}\n\n"
        )

    msg += f"━━━━━━━━━━━━━━\n💰 **Shu kungacha beriladigan jami:** {total_payout:,} so'm\n\n"
    msg += "Tarqatishni boshlaysizmi?"

    kb = InlineKeyboardMarkup(
        [
            [
                InlineKeyboardButton(
                    "✅ Tarqatishni boshlash", callback_data="confirm_payout"
                ),
                InlineKeyboardButton(
                    "❌ Bekor qilish", callback_data="cancel_payout"
                ),
            ]
        ]
    )
    await reply_long(update.message, msg, parse_mode="Markdown", reply_markup=kb)
    return ConversationHandler.END


def build_payout_workers_keyboard(branch):
    summaries = get_branch_summaries(branch, for_payout=True)
    unpaid = [s for s in summaries if not s["is_paid_current"]]
    buttons = []
    for idx, s in enumerate(unpaid, 1):
        bal = s["current_balance"]
        name = s["name"]
        code = s["code"]
        row = []
        if bal > 0:
            row.append(
                InlineKeyboardButton(
                    f"💵 {idx}. {name} — To'liq ({s['period_end'][5:]} gacha: {bal:,})",
                    callback_data=f"pay_full_{code}",
                )
            )
        row.append(
            InlineKeyboardButton(
                f"💰 {name} — Qisman / Jamg'arma",
                callback_data=f"pay_part_{code}",
            )
        )
        buttons.append(row)
    buttons.append(
        [InlineKeyboardButton("🔙 Yopish", callback_data="cancel_payout")]
    )
    total_spent = sum(s["last_paid_amount"] for s in summaries if s["is_paid_current"])
    return InlineKeyboardMarkup(buttons), len(unpaid), len(summaries), total_spent


async def send_payout_notification(context, name, paid_now, next_carryover, tg_id, worked_days, next_start):
    if next_carryover > 0:
        extra_msg = f"📦 **Jamg'armaga (keyingi oyga) o'tkazildi:** +{next_carryover:,} so'm"
    elif next_carryover < 0:
        extra_msg = f"⚠️ **Keyingi oyga o'tgan qarz:** -{abs(next_carryover):,} so'm"
    else:
        extra_msg = "✅ Hisob 0 balans bilan yopildi."

    await notify_worker(
        context,
        tg_id,
        f"🎉 **Oylik hisob-kitobi yopildi!**\n"
        f"🔄 Yangi davr {next_start} dan hisoblanadi (Yopildi: {worked_days} kun)\n"
        f"💵 Qo'lingizga berilgan summa: **{paid_now:,} so'm**\n"
        f"{extra_msg}",
    )


def _all_paid_keyboard():
    return InlineKeyboardMarkup(
        [[InlineKeyboardButton("🔄 Yangi oyni boshlash", callback_data="start_new_month")]]
    )


async def handle_payout_callbacks(
    update: Update, context: ContextTypes.DEFAULT_TYPE
):
    query = update.callback_query
    user_id = query.from_user.id
    if user_id not in ALL_ADMIN_IDS:
        await query.answer()
        return ConversationHandler.END

    branch = get_user_branch(user_id, context)
    data = query.data

    if data == "cancel_payout":
        await query.answer()
        await query.edit_message_text("❌ Oylik tarqatish oynasi yopildi.")
        return ConversationHandler.END

    if data == "start_new_month":
        await query.answer()
        today_str, total_cnt = reset_new_month_for_branch(branch)
        await query.edit_message_text(
            f"🔄 **{BRANCH_LABELS[branch]} filiali uchun YANGI OY ochildi!**\n"
            f"📅 Sana: `{today_str}`\n"
            f"👥 Faollashtirilgan xodimlar: **{total_cnt} ta**\n\n"
            f"_(Barcha jamg'arma, qarz qoldiqlari va ishlangan kunlar saqlanib qoldi)._",
            parse_mode="Markdown",
        )
        return ConversationHandler.END

    if data == "confirm_payout":
        await query.answer()
        kb, rem_cnt, tot_cnt, _ = build_payout_workers_keyboard(branch)
        await query.edit_message_text(
            f"💸 **Oylik tarqatish ({BRANCH_LABELS[branch]}):**\n"
            f"🔄 _Oylik olgan bola ro'yxatdan chiqadi va kunlari 0 dan boshlanadi_ (Qoldi: **{rem_cnt}/{tot_cnt}**):",
            parse_mode="Markdown",
            reply_markup=kb,
        )
        return ConversationHandler.END

    if data.startswith("pay_full_"):
        code = data.replace("pay_full_", "")
        # To'liq summa server tomonida, aynan shu daqiqadagi balansdan hisoblanadi
        res = archive_worker_salary(code, paid_now=0, pay_full=True)
        if res == "already_paid":
            await query.answer("⚠️ Bu xodimga oylik allaqachon berilgan!", show_alert=True)
        elif not res:
            await query.answer("❌ Xodim topilmadi", show_alert=True)
        else:
            name, paid, next_carry, tg_id, w_days, next_start = res
            await query.answer(
                f"✅ {name} oyligini oldi ({paid:,} so'm) va hisobi 0 dan boshlandi!",
                show_alert=True,
            )
            await send_payout_notification(context, name, paid, next_carry, tg_id, w_days, next_start)

        kb, rem_cnt, tot_cnt, total_spent = build_payout_workers_keyboard(branch)
        if rem_cnt == 0:
            await query.edit_message_text(
                f"🎉 **{BRANCH_LABELS[branch]} filialida barcha {tot_cnt} ta xodimga oylik tarqatildi!**\n"
                f"💰 Oylikda jami ketgan pul: **{total_spent:,} so'm**\n\n"
                f"Keyingi oy hisob-kitobini ochish uchun tugmani bosing:",
                parse_mode="Markdown",
                reply_markup=_all_paid_keyboard(),
            )
        else:
            await query.edit_message_text(
                f"💸 **Oylik tarqatish ({BRANCH_LABELS[branch]}):**\n"
                f"🔄 _Oylik olgach kunlar 0 dan boshlanadi_ (Qolganlar: **{rem_cnt}/{tot_cnt}**)",
                parse_mode="Markdown",
                reply_markup=kb,
            )
        return ConversationHandler.END

    if data.startswith("pay_part_"):
        code = data.replace("pay_part_", "")
        s = get_payout_summary(code)
        if not s:
            await query.answer("❌ Xodim topilmadi", show_alert=True)
            return ConversationHandler.END
        if s["is_paid_current"]:
            await query.answer("⚠️ Bu xodimga oylik allaqachon berilgan!", show_alert=True)
            return ConversationHandler.END
        await query.answer()
        context.user_data["partial_pay_code"] = code
        bal = s["current_balance"]
        bal_info = (
            f"{s['period_end']} gacha sof balansi: **+{bal:,} so'm** ({s['worked_days_cur']} kun)"
            if bal >= 0
            else f"{s['period_end']} gacha qarzi: **-{abs(bal):,} so'm**"
        )
        await query.edit_message_text(
            f"💰 **Qisman berish / Jamg'arish**\n"
            f"👤 Xodim: **{md(s['name'])}** ({BRANCH_LABELS[s['branch']]})\n"
            f"🔄 _Tasdiqlangach kunlar 0 dan boshlanadi_\n"
            f"📊 {bal_info}\n\n"
            f"Xodimning qo'liga berilgan summani faqat raqamda kiriting\n"
            f"_(Qolgan qismi yoki qarzi avtomatik keyingi oyga o'tadi. Agar qarz bo'lsa va pul berilmasa 0 yuboring)_:",
            parse_mode="Markdown",
        )
        return PARTIAL_PAY_AMOUNT

    await query.answer()
    return ConversationHandler.END


async def finish_partial_payout(update: Update, context: ContextTypes.DEFAULT_TYPE):
    user_id = update.effective_user.id
    branch = get_user_branch(user_id, context)
    text = update.message.text.strip().replace(" ", "")
    if not text.isdigit():
        await update.message.reply_text("Faqat raqam kiriting (masalan: 1500000 yoki 0):")
        return PARTIAL_PAY_AMOUNT

    paid_now = int(text)
    code = context.user_data.pop("partial_pay_code", None)
    res = archive_worker_salary(code, paid_now=paid_now) if code else None
    if res == "already_paid":
        await update.message.reply_text(
            "⚠️ Bu xodimga oylik allaqachon berilgan, qayta yopilmadi.",
            reply_markup=get_admin_menu(branch),
        )
        return ConversationHandler.END
    if not res:
        await update.message.reply_text(
            "❌ Xodim topilmadi. Oylik tarqatish menyusidan qaytadan tanlang.",
            reply_markup=get_admin_menu(branch),
        )
        return ConversationHandler.END

    name, paid, next_carry, tg_id, w_days, next_start = res
    await send_payout_notification(context, name, paid, next_carry, tg_id, w_days, next_start)

    if next_carry > 0:
        status_line = f"📦 Keyingi oyga jamg'arma o'tdi: **+{next_carry:,} so'm**"
    elif next_carry < 0:
        status_line = f"⚠️ Keyingi oyga qarz o'tdi: **-{abs(next_carry):,} so'm**"
    else:
        status_line = "✅ Keyingi oyga o'tadigan qoldiq: **0 so'm**"

    kb, rem_cnt, tot_cnt, total_spent = build_payout_workers_keyboard(branch)
    if rem_cnt == 0:
        await update.message.reply_text(
            f"✅ **{md(name)}** oyligini oldi va kunlari 0 dan boshlandi!\n"
            f"💵 Qo'liga berildi: **{paid:,} so'm**\n"
            f"{status_line}\n\n"
            f"🎉 **Barcha {tot_cnt} ta xodimga oylik tarqatildi!**\n"
            f"💰 Oylikda jami ketgan pul: **{total_spent:,} so'm**",
            parse_mode="Markdown",
            reply_markup=_all_paid_keyboard(),
        )
    else:
        await update.message.reply_text(
            f"✅ **{md(name)}** oyligini oldi va kunlari 0 dan boshlandi!\n"
            f"💵 Qo'liga berildi: **{paid:,} so'm**\n"
            f"{status_line}\n\n"
            f"📋 Ro'yxatda qolganlar (**{rem_cnt}/{tot_cnt}**):",
            parse_mode="Markdown",
            reply_markup=kb,
        )
    return ConversationHandler.END


# --- ARXIV VA 1 OYLIK EXCEL (.XLSX) EXPORT ---
async def show_archive_menu(update: Update, context: ContextTypes.DEFAULT_TYPE):
    user_id = update.effective_user.id
    if user_id not in ALL_ADMIN_IDS:
        return ConversationHandler.END

    branch = get_user_branch(user_id, context)
    all_arch = get_archive_by_branch(branch)
    if not all_arch:
        await update.message.reply_text(
            f"📂 **{BRANCH_LABELS[branch]}** arxivi hozircha bo'sh.",
            parse_mode="Markdown",
            reply_markup=get_admin_menu(branch),
        )
        return ConversationHandler.END

    grouped = {}
    for item in all_arch:
        p = item.get("period_month") or item.get("paid_date", "")[:7]
        if p not in grouped:
            grouped[p] = {"count": 0, "total": 0}
        grouped[p]["count"] += 1
        grouped[p]["total"] += int(item.get("paid_amount", 0))

    buttons = [
        [
            InlineKeyboardButton(
                f"📅 {p} | {info['count']} kishi | Jami: {info['total']:,} so'm",
                callback_data=f"arch_view_{p}",
            )
        ]
        for p, info in sorted(grouped.items(), reverse=True)
    ]

    await update.message.reply_text(
        f"📂 **OYLIKLAR ARXIVI ({BRANCH_LABELS[branch]})**\nBatafsil ko'rish va 1 oylik Excel (.xlsx) yuklash uchun oyni tanlang:",
        parse_mode="Markdown",
        reply_markup=InlineKeyboardMarkup(buttons),
    )
    return ConversationHandler.END


def build_archive_month_excel(branch, period, all_arch=None):
    """Filialning bitta oy (period_month) bo'yicha oylik tarqatish arxivi Excel fayli."""
    if all_arch is None:
        all_arch = get_archive_by_branch(branch)
    rows = [
        item
        for item in all_arch
        if (item.get("period_month") or item.get("paid_date", "")[:7]) == period
    ]

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = f"{period} Oylik"

    headers = [
        "Filial",
        "Davr (Oy)",
        "Xodim Ismi",
        "100% Stavka",
        "O'tgan Qoldiq",
        "Bonus",
        "Olingan Avans",
        "Jarima",
        "Qo'liga Berildi",
        "Keyingi Oyga O'tdi",
        "Izoh",
        "Sana",
    ]
    ws.append(headers)

    header_fill = PatternFill(start_color="1D4ED8", end_color="1D4ED8", fill_type="solid")
    header_font = Font(bold=True, color="FFFFFF")

    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")

    sum_bonus = 0
    sum_taken = 0
    sum_penalty = 0
    sum_paid = 0

    for item in rows:
        b_val = int(item.get("total_bonus", 0))
        t_val = int(item.get("total_taken", 0))
        pen_val = int(item.get("total_penalty", 0))
        p_val = int(item.get("paid_amount", 0))
        sum_bonus += b_val
        sum_taken += t_val
        sum_penalty += pen_val
        sum_paid += p_val

        ws.append(
            [
                BRANCH_LABELS[item.get("branch") or "labzak"],
                period,
                item.get("worker_name", ""),
                int(item.get("base_salary", 0)),
                int(item.get("prev_carryover", 0)),
                b_val,
                t_val,
                pen_val,
                p_val,
                int(item.get("next_carryover", 0)),
                item.get("note", ""),
                item.get("paid_date", ""),
            ]
        )

    ws.append(
        [
            BRANCH_LABELS[branch],
            period,
            "JAMI (1 OYLIK)",
            "",
            "",
            sum_bonus,
            sum_taken,
            sum_penalty,
            sum_paid,
            "",
            f"{len(rows)} nafar xodim",
            "",
        ]
    )
    total_row_idx = ws.max_row
    total_fill = PatternFill(start_color="DBEAFE", end_color="DBEAFE", fill_type="solid")
    total_font = Font(bold=True, color="1E3A8A")
    for cell in ws[total_row_idx]:
        cell.fill = total_fill
        cell.font = total_font

    for col in ws.columns:
        max_len = 0
        col_letter = col[0].column_letter
        for cell in col:
            val_len = len(str(cell.value or ""))
            if val_len > max_len:
                max_len = val_len
        ws.column_dimensions[col_letter].width = max_len + 4

    bio = io.BytesIO()
    wb.save(bio)
    bio.seek(0)
    return bio, len(rows)


async def handle_archive_view(update: Update, context: ContextTypes.DEFAULT_TYPE):
    query = update.callback_query
    user_id = query.from_user.id
    if user_id not in ALL_ADMIN_IDS:
        return
    await query.answer()

    branch = get_user_branch(user_id, context)
    all_arch = get_archive_by_branch(branch)

    if query.data.startswith("arch_excel_"):
        period = query.data.replace("arch_excel_", "")
        bio, _ = build_archive_month_excel(branch, period, all_arch)
        file_name = f"Oylik_{BRANCH_LABELS[branch]}_{period}.xlsx"

        await query.message.reply_document(
            document=bio,
            filename=file_name,
            caption=f"📊 **{BRANCH_LABELS[branch]}** filiali — **{period}** oyi uchun 1 oylik Excel (.xlsx) hisoboti.",
            parse_mode="Markdown",
        )
        return

    if query.data == "arch_back":
        grouped = {}
        for item in all_arch:
            p = item.get("period_month") or item.get("paid_date", "")[:7]
            if p not in grouped:
                grouped[p] = {"count": 0, "total": 0}
            grouped[p]["count"] += 1
            grouped[p]["total"] += int(item.get("paid_amount", 0))

        buttons = [
            [
                InlineKeyboardButton(
                    f"📅 {p} | {info['count']} kishi | Jami: {info['total']:,} so'm",
                    callback_data=f"arch_view_{p}",
                )
            ]
            for p, info in sorted(grouped.items(), reverse=True)
        ]
        await query.edit_message_text(
            f"📂 **OYLIKLAR ARXIVI ({BRANCH_LABELS[branch]})**\nBatafsil ko'rish va 1 oylik Excel (.xlsx) yuklash uchun oyni tanlang:",
            parse_mode="Markdown",
            reply_markup=InlineKeyboardMarkup(buttons),
        )
        return

    period = query.data.replace("arch_view_", "")
    rows = [
        item
        for item in all_arch
        if (item.get("period_month") or item.get("paid_date", "")[:7]) == period
    ]

    msg = f"📂 **ARXIV ({BRANCH_LABELS[branch]}): {period}**\n\n"
    grand_total_paid = 0
    grand_total_taken = 0

    for item in rows:
        paid = int(item.get("paid_amount", 0))
        taken = int(item.get("total_taken", 0))
        pen = int(item.get("total_penalty", 0))
        grand_total_paid += paid
        grand_total_taken += taken
        msg += (
            f"👤 **{md(item.get('worker_name'))}** ({item.get('paid_date', '')[:10]})\n"
            f"   Stavka: {int(item.get('base_salary', 0)):,} | Bonus: {int(item.get('total_bonus', 0)):,} | Olgan: {taken:,} | Jarima: {pen:,}\n"
            f"   💵 **Qo'liga berildi:** {paid:,} so'm ({md(item.get('note', ''))})\n\n"
        )

    msg += (
        f"━━━━━━━━━━━━━━\n"
        f"💸 **Oylik gacha olingan jami avans:** {grand_total_taken:,} so'm\n"
        f"💰 **Oylik tarqatishda berilgan pul:** {grand_total_paid:,} so'm\n"
        f"🏦 **Umumiy jami sarflangan:** {(grand_total_paid + grand_total_taken):,} so'm"
    )

    kb = InlineKeyboardMarkup(
        [
            [
                InlineKeyboardButton(
                    f"📥 {period} oyini Excel (.xlsx) yuklash",
                    callback_data=f"arch_excel_{period}",
                )
            ],
            [InlineKeyboardButton("🔙 Orqaga", callback_data="arch_back")],
        ]
    )
    await query.edit_message_text(truncate_message(msg), parse_mode="Markdown", reply_markup=kb)


async def list_workers(update: Update, context: ContextTypes.DEFAULT_TYPE):
    user_id = update.effective_user.id
    if user_id not in ALL_ADMIN_IDS:
        return ConversationHandler.END
    branch = get_user_branch(user_id, context)
    summaries = get_branch_summaries(branch)
    if not summaries:
        await update.message.reply_text(
            f"{BRANCH_LABELS[branch]} filialida hozircha ishchilar yo'q.",
            reply_markup=get_admin_menu(branch),
        )
        return ConversationHandler.END

    today_str = now_uz().strftime("%Y-%m-%d")
    msg = f"📋 **{BRANCH_LABELS[branch]} — Ishchilar ro'yxati (`{today_str}`):**\n\n"
    for s in summaries:
        bal = s["current_balance"]
        status_icon = "⏸" if s["is_paused"] else "🟢"
        paid_tag = " [✅ Oylik olgan]" if s["is_paid_current"] else ""
        tg_badge = "🔔" if s["tg_user_id"] else "🔕"
        holat = f"Jami qoldiq: {bal:,}" if bal >= 0 else f"Jami qarz: {abs(bal):,}"
        carry_txt = ""
        if s["carryover_balance"] > 0:
            carry_txt = f" | 📦 Jamg'arma: +{s['carryover_balance']:,}"
        elif s["carryover_balance"] < 0:
            carry_txt = f" | ⚠️ O'tgan qarz: -{abs(s['carryover_balance']):,}"

        pen_txt = f" | Jarima: {s['total_penalty']:,}" if s["total_penalty"] > 0 else ""

        msg += (
            f"{status_icon} **{md(s['name'])}**{paid_tag} {tg_badge} | ID: `{s['code']}`\n"
            f"   Boshlagan: `{s['start_date']}` | Ishladi: {s['worked_days_cur']} kun (Pauza: {s['paused_days_cur']} kun)\n"
            f"   Stavka: {s['base_salary']:,} | Yig'ildi ({s['percent_cur']}%): {s['earned_salary_cur']:,}{carry_txt}\n"
            f"   Olgan: {s['total_taken']:,}{pen_txt} | 👉 {holat} so'm\n"
            f"{format_late_periods(s['late'], '   ')}\n"
        )

    await reply_long(update.message, msg, parse_mode="Markdown", reply_markup=get_admin_menu(branch))
    return ConversationHandler.END


async def worker_id_without_start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Bot qayta ishga tushgandan keyin xodim /start bosmasdan ID yuborsa ham javob beramiz."""
    if update.effective_user.id in ALL_ADMIN_IDS:
        return
    return await check_worker_stats(update, context)


async def stale_callback(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Eskirgan (bot qayta ishga tushganidan oldingi) tugmalar uchun javob."""
    query = update.callback_query
    try:
        await query.answer("Bu tugma eskirgan. Menyudan qaytadan tanlang.", show_alert=True)
    except Exception:
        pass


async def error_handler(update: object, context: ContextTypes.DEFAULT_TYPE):
    logging.error("Handler xatosi:", exc_info=context.error)
    try:
        if isinstance(update, Update) and update.effective_message and update.effective_user \
                and update.effective_user.id in ALL_ADMIN_IDS:
            await update.effective_message.reply_text("⚠️ Xatolik yuz berdi, amal bajarilmagan bo'lishi mumkin. Qayta urinib ko'ring.")
    except Exception:
        pass


# --- APPLICATION YARATISH ---
def build_application():
    if not TELEGRAM_TOKEN:
        raise ValueError("BOT_TOKEN environment variable topilmadi!")

    app = Application.builder().token(TELEGRAM_TOKEN).build()

    menu_fallbacks = [
        CommandHandler("start", start),
        MessageHandler(filters.Regex("^🏢 Filial:"), switch_branch_handler),
        MessageHandler(filters.Regex("^➕ Ishchi qo'shish$"), start_add_worker),
        MessageHandler(filters.Regex("^🗑 Ishchini o'chirish$"), start_del_worker),
        MessageHandler(filters.Regex("^💸 Pul berish \\(Avans/Bonus/Jarima\\)$"), start_transaction),
        MessageHandler(filters.Regex("^✏️ Stavkani tahrirlash$"), start_edit_salary),
        MessageHandler(filters.Regex("^⏸ Pauza / Ishga qaytarish$"), pause_menu),
        MessageHandler(filters.Regex("^📋 Ishchilar ro'yxati$"), list_workers),
        MessageHandler(filters.Regex("^💰 Oylik tarqatish$"), distribute_salary_menu),
        MessageHandler(filters.Regex("^🗄 Ma'lumotlar bazasi$"), show_database_menu),
        MessageHandler(filters.Regex("^📂 Arxiv$"), show_archive_menu),
        MessageHandler(filters.Regex("^🌐 Panelni ochish$"), open_webapp_handler),
        CommandHandler("panel", open_webapp_handler),
    ]

    conv_handler = ConversationHandler(
        entry_points=[
            CommandHandler("start", start),
            MessageHandler(filters.Regex("^🏢 Filial:"), switch_branch_handler),
            MessageHandler(filters.Regex("^➕ Ishchi qo'shish$"), start_add_worker),
            MessageHandler(filters.Regex("^🗑 Ishchini o'chirish$"), start_del_worker),
            MessageHandler(filters.Regex("^💸 Pul berish \\(Avans/Bonus/Jarima\\)$"), start_transaction),
            MessageHandler(filters.Regex("^✏️ Stavkani tahrirlash$"), start_edit_salary),
            MessageHandler(filters.Regex("^🔍 Hisobimni tekshirish$"), check_worker_stats),
            CallbackQueryHandler(
                handle_payout_callbacks,
                pattern="^(confirm_payout|cancel_payout|start_new_month|pay_full_|pay_part_)",
            ),
        ],
        states={
            ADD_NAME: [
                MessageHandler(filters.TEXT & ~filters.COMMAND & ~filters.Regex(ADMIN_MENU_REGEX), get_worker_name)
            ],
            ADD_SALARY: [
                MessageHandler(filters.TEXT & ~filters.COMMAND & ~filters.Regex(ADMIN_MENU_REGEX), get_worker_salary)
            ],
            DEL_ID: [
                MessageHandler(filters.TEXT & ~filters.COMMAND & ~filters.Regex(ADMIN_MENU_REGEX), finish_del_worker)
            ],
            TRANS_TYPE: [
                CallbackQueryHandler(tr_worker_selected, pattern="^tr_(sel_|cancel)"),
                MessageHandler(filters.TEXT & ~filters.COMMAND & ~filters.Regex(ADMIN_MENU_REGEX), get_trans_type),
            ],
            TRANS_AMOUNT: [
                MessageHandler(filters.TEXT & ~filters.COMMAND & ~filters.Regex(ADMIN_MENU_REGEX), get_trans_amount)
            ],
            TRANS_DATE: [
                MessageHandler(filters.TEXT & ~filters.COMMAND & ~filters.Regex(ADMIN_MENU_REGEX), get_trans_date)
            ],
            TRANS_NOTE: [
                MessageHandler(filters.TEXT & ~filters.COMMAND & ~filters.Regex(ADMIN_MENU_REGEX), finish_transaction)
            ],
            EDIT_SAL_AMOUNT: [
                CallbackQueryHandler(edit_salary_selected, pattern="^editsal_"),
                MessageHandler(filters.TEXT & ~filters.COMMAND & ~filters.Regex(ADMIN_MENU_REGEX), finish_edit_salary),
            ],
            WORKER_CHECK_ID: [
                MessageHandler(filters.TEXT & ~filters.COMMAND, check_worker_stats)
            ],
            PARTIAL_PAY_AMOUNT: [
                MessageHandler(filters.TEXT & ~filters.COMMAND & ~filters.Regex(ADMIN_MENU_REGEX), finish_partial_payout)
            ],
        },
        fallbacks=menu_fallbacks,
        allow_reentry=True,
    )

    app.add_handler(
        CallbackQueryHandler(
            handle_delete_tx_callback,
            pattern="^deltx_",
        )
    )
    app.add_handler(
        CallbackQueryHandler(
            handle_database_callback,
            pattern="^(db_worker_|db_back|db_excel_|db_unbind_)",
        )
    )
    app.add_handler(
        CallbackQueryHandler(
            handle_archive_view,
            pattern="^(arch_view_|arch_back|arch_excel_)",
        )
    )
    app.add_handler(
        CallbackQueryHandler(
            handle_pause_callback, pattern="^(toggle_pause_|pause_close)"
        )
    )
    app.add_handler(CommandHandler("xamir", dough_status))
    app.add_handler(CommandHandler("xamir_kalit", dough_show_key))
    app.add_handler(conv_handler)
    app.add_handler(MessageHandler(filters.Regex("^🏢 Filial:"), switch_branch_handler))
    app.add_handler(MessageHandler(filters.Regex("^⏸ Pauza / Ishga qaytarish$"), pause_menu))
    app.add_handler(MessageHandler(filters.Regex("^📋 Ishchilar ro'yxati$"), list_workers))
    app.add_handler(MessageHandler(filters.Regex("^💰 Oylik tarqatish$"), distribute_salary_menu))
    app.add_handler(MessageHandler(filters.Regex("^🗄 Ma'lumotlar bazasi$"), show_database_menu))
    app.add_handler(MessageHandler(filters.Regex("^📂 Arxiv$"), show_archive_menu))
    app.add_handler(MessageHandler(filters.Regex("^🌐 Panelni ochish$"), open_webapp_handler))
    app.add_handler(CommandHandler("panel", open_webapp_handler))
    app.add_handler(MessageHandler(filters.Regex(r"^\s*\d{7}\s*$"), worker_id_without_start))
    app.add_handler(CallbackQueryHandler(stale_callback))
    app.add_error_handler(error_handler)
    return app


# --- UPTIMEROBOT UCHUN AIOHTTP VEB-SERVER VA TELEGRAM POLLING ---
def load_page(filename):
    """Sahifani GitHub'dan oladi va xotirada saqlaydi. GitHub javob bermasa, oxirgi nusxa ishlaydi."""
    cached = _pages_cache.get(filename)
    if cached and time.time() - cached[0] < PAGES_CACHE_TTL:
        return cached[1]
    try:
        resp = requests.get(PAGES_SOURCE_URL + filename, timeout=10)
        resp.raise_for_status()
        html = resp.content.decode("utf-8")
        if "</html>" not in html:
            raise ValueError("sahifa to'liq kelmadi")
        _pages_cache[filename] = (time.time(), html)
        return html
    except Exception as e:
        logging.warning(f"Panel sahifasi olinmadi ({filename}): {e}")
        return cached[1] if cached else None


async def serve_page(filename):
    html = await asyncio.to_thread(load_page, filename)
    if html is None:
        raise web.HTTPFound(PAGES_FALLBACK_URL + filename)
    return web.Response(text=html, content_type="text/html", headers={"Cache-Control": "no-cache"})


async def admin_page(request):
    return await serve_page("index.html")


async def worker_page(request):
    return await serve_page("worker.html")


async def health_check(request):
    return web.Response(text="Ishchilar Nazorati Boti (Himoyalangan API) 24/7 online!", status=200)


async def run_bot_and_server():
    bot_app = build_application()
    await bot_app.initialize()

    web_app = web.Application()
    web_app["bot"] = bot_app.bot
    web_app.router.add_get("/", health_check)
    web_app.router.add_get("/health", health_check)
    web_app.router.add_get("/panel", admin_page)
    web_app.router.add_get("/hisobim", worker_page)
    web_app.router.add_route("OPTIONS", "/api/state", api_options)
    web_app.router.add_route("OPTIONS", "/api/action", api_options)
    web_app.router.add_get("/api/state", api_get_state)
    web_app.router.add_post("/api/action", api_action)
    web_app.router.add_route("OPTIONS", "/api/me", api_options)
    web_app.router.add_get("/api/me", api_worker_me)
    web_app.router.add_post("/api/dough", api_dough)

    runner = web.AppRunner(web_app)
    await runner.setup()
    site = web.TCPSite(runner, "0.0.0.0", PORT)
    await site.start()
    logging.info(f"Aiohttp veb-server {PORT}-portda ishga tushdi.")

    await bot_app.start()
    await bot_app.bot.delete_webhook(drop_pending_updates=True)
    try:
        await bot_app.bot.set_chat_menu_button(menu_button=MenuButtonDefault())
    except Exception:
        pass
    # Adminlarga /start bosmasdan ham pastki "Panel" tugmasi ko'rinsin
    for admin_id in ALL_ADMIN_IDS:
        await set_admin_menu_button(bot_app.bot, admin_id)
    asyncio.create_task(set_worker_menu_buttons_for_bound(bot_app.bot))
    await bot_app.updater.start_polling(allowed_updates=Update.ALL_TYPES)
    logging.info("Telegram bot polling rejimida ishga tushdi!")

    reminder_task = asyncio.create_task(monthly_reminder_loop(bot_app))

    try:
        while True:
            await asyncio.sleep(3600)
    finally:
        reminder_task.cancel()
        await bot_app.updater.stop()
        await bot_app.stop()
        await bot_app.shutdown()
        await runner.cleanup()


if __name__ == "__main__":
    asyncio.run(run_bot_and_server())
