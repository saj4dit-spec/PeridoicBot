import logging
import inspect
import re
from datetime import datetime, timedelta
import pytz
import asyncio
from telegram import Update
from telegram.ext import ApplicationBuilder, CommandHandler, MessageHandler, filters, ContextTypes, Application
import pandas as pd
from openpyxl.styles import PatternFill, Alignment
from openpyxl import Workbook
from io import BytesIO
import os
import json
import copy
import shutil
import tempfile
import unicodedata
import zipfile
from contextlib import asynccontextmanager
from pathlib import Path

# إعداد السجل. الافتراضي INFO حتى لا يظهر توكن البوت في السجل.
# لتشخيص أعمق مؤقتاً: شغّل البوت مع LOG_LEVEL=DEBUG
LOG_LEVEL = os.getenv("LOG_LEVEL", "INFO").upper()
logging.basicConfig(
    format='%(asctime)s - %(name)s - %(levelname)s - %(message)s',
    level=getattr(logging, LOG_LEVEL, logging.INFO),
)
logger = logging.getLogger(__name__)

# قاموس لتخزين الملاحظات المجمعة لكل مجموعة
group_notes = {}
group_keys = {}
start_time_data = {}

# قاموس لتخزين الملاحظات المرتبة لفرزها (P و H) مع message_id
sorted_notes = {}  # {chat_id: {'P': {note: {key_id: set(message_ids)}}, 'H': {note: {key_id: set(message_ids)}}}}

# قاموس لتخزين بيانات HH و P لكل محادثة
chat_data = {}

# الكلمات التي يجب تجاهلها
ignore_words = [
    "LM", "lm", "OTDR", "otdr",
    "Site", "site", "سايت",
]

# إضافة معرف المستخدم الخاص بك
YOUR_USER_ID = "6600885643"  # استبدل هذا بمعرفك العددي


# =====================================================================
# ================== إضافة إدارة قوائم الصور ==========================
# =====================================================================

# مجلد حفظ الصور. يمكن تغييره بمتغير البيئة MEDIA_DATA_DIR
# مثال على Fly.io: MEDIA_DATA_DIR=/data/media
MEDIA_DIR = Path(os.getenv("MEDIA_DATA_DIR", "media_data"))
try:
    MEDIA_DIR.mkdir(parents=True, exist_ok=True)
except OSError:
    logger.exception("تعذر إنشاء مجلد حفظ الصور: %s", MEDIA_DIR)

# الحذف التلقائي لصور ومجلدات media_data.
# MEDIA_CLEANUP_HOURS=4  -> كل 4 ساعات
# MEDIA_CLEANUP_HOURS=0  -> تعطيل الحذف التلقائي
# MEDIA_CLEANUP_MODE=all -> مسح كل الصور والسجل عند كل دورة
# MEDIA_CLEANUP_MODE=age -> حذف الصور الأقدم من MEDIA_CLEANUP_HOURS فقط
try:
    MEDIA_CLEANUP_HOURS = float(os.getenv("MEDIA_CLEANUP_HOURS", "4"))
except ValueError:
    MEDIA_CLEANUP_HOURS = 4.0
MEDIA_CLEANUP_MODE = os.getenv("MEDIA_CLEANUP_MODE", "all").strip().lower()
if MEDIA_CLEANUP_MODE not in ("all", "age"):
    MEDIA_CLEANUP_MODE = "all"
MEDIA_CLEANUP_MARKER = MEDIA_DIR / ".last_media_cleanup"

# تلجرام يسمح للبوت برفع ملف واحد حتى 50MB عبر السيرفر السحابي.
# نستخدم هامشاً بسيطاً، ونضغط نسخة واحدة تلقائياً إذا تجاوز الملف الحد.
try:
    ZIP_UPLOAD_LIMIT_MB = float(os.getenv("ZIP_UPLOAD_LIMIT_MB", "49"))
except ValueError:
    ZIP_UPLOAD_LIMIT_MB = 49.0
ZIP_UPLOAD_LIMIT_BYTES = int(ZIP_UPLOAD_LIMIT_MB * 1024 * 1024)
ZIP_COMPRESS_FALLBACK = os.getenv("ZIP_COMPRESS_FALLBACK", "1").strip().lower() not in (
    "0", "false", "no", "off"
)
# درجات الضغط: (أقصى بُعد بالبكسل، جودة JPEG)
ZIP_COMPRESS_PRESETS = ((2048, 85), (1600, 80), (1280, 75), (1024, 70), (800, 65))

# أسماء القوائم كما طلبتها. الترتيب هنا هو ترتيب الظهور في /lists والملف النهائي
CATEGORIES = {
    "1.1": "دكت الكيبلات الضوئية غير ظاهر ضمن المسار",
    "2.1": "لا يوجد ضرر بالاعمدة يستوجب استبدال العامود و لا يوجد ستد بدون برغي مع واشر في قاعدة العامود",
    "2.2": "الغطاء المعدني المغلون للهاندهولة لا يحتوي على ضرر و مثبت بصورة جيدة بواسطة أربع براغي بالصبة الكونكريتية",
    "2.3": "الصبة الكونكريتية للعمود لا تحتوي على أي ضرر يوثر على استقراية العمود و الكيبلات الضوئية المارة خلاله",
    "2.4": "في حالة وجود ال U-guard يجب ان لا توجد رخاوة في تثبيت كل من ال U-guard و S-TYPE للعمود و الكيبل تري Cable tray مثبت بشكل محكم و لا يحتوي على أجزاء يظهر منها الكيبل و يجب أن لا يوجد ضرر في كل منهما.",
    "2.5": "لا توجد حفر حول قاعدة العمود وهاندهولة العامود ظاهرة بشكل يسهل معه اعمال الصيانة.",
    "2.6": "لا يوجد أي تماس بين العمود و أسلاك الكهرباء الوطنية او المولدة يستوجب العزل او الابعاد.",
    "2.7": "رمز FAT موجود بوضوح على صندوق",
    "2.8": "لاتوجد كيبلات مكشوفة خارج الهاندهولة الخاصة بالعامود",
    "3.1": "غطاء الهاندهول مغلق بأحكام (وباستخدام البراغي في حال PVC)",
    "3.2": "غطاء الهاندهول ظاهر وغير مدفون ولا يحتوي على فتحات كبيرة ناتجه عن التكسر.",
    "3.3": "جسم الهاندهول مدفون ضمن مستوى الأرض الطبيعية والمنطقة المحيطة نظيفة والانهاءات حول الغطاء مطابقة للمواصفات",
    "3.4": "لاتوجد كيبلات مكشوفة خارج الهاندهولة",
    "4.1": "FDT / FDH",
    "4.6": "لاتوجد كيبلات مكشوفة خارج الهاندهولة الخاصة بالكابينة",
    "5.1": "جيمع كيبلات المستخدمين ضمن نطاق FAT",
    "5.2": "بوابة الصندوق مغلق بأحكام",
    "5.3": "لفات كيبل اضافية",
    "5.4": "كيبل المستخدم مثبت على العامود بواسطة علاقات مخصصة لها",
    "5.5": "تجاوز على العامود",
}
UNSORTED_CODE = "0.0"
UNSORTED_TITLE = "غير مصنف"
CATEGORY_ORDER = {code: index for index, code in enumerate(CATEGORIES)}
CATEGORY_ORDER[UNSORTED_CODE] = len(CATEGORY_ORDER)

# قوائم قديمة تم دمجها في قائمة FDT / FDH
LEGACY_CATEGORY_MAP = {
    "4.2": "4.1",
    "4.3": "4.1",
    "4.4": "4.1",
    "4.5": "4.1",
}

# تخزين مؤقت لبيانات الصور: {chat_id: {"title": ..., "photos": {...}, ...}}
media_db = {}
media_locks = {}

ARABIC_DIGITS = str.maketrans("٠١٢٣٤٥٦٧٨٩", "0123456789")


def get_media_lock(chat_id):
    """قفل لكل مجموعة لمنع تعارض عمليات الحفظ عند وصول عدة صور بنفس الوقت."""
    lock = media_locks.get(chat_id)
    if lock is None:
        lock = asyncio.Lock()
        media_locks[chat_id] = lock
    return lock


class MediaLockTimeout(Exception):
    """انتهت مهلة انتظار قفل المجموعة."""


@asynccontextmanager
async def media_guard(chat_id, timeout=45):
    """
    استخدام قفل المجموعة مع مهلة زمنية.
    يمنع أن يعلق البوت للأبد إذا تأخر تحميل صورة أو عملية سابقة.
    """
    lock = get_media_lock(chat_id)
    try:
        await asyncio.wait_for(lock.acquire(), timeout=timeout)
    except asyncio.TimeoutError:
        logger.error("انتهت مهلة انتظار قفل الصور للمجموعة %s", chat_id)
        raise MediaLockTimeout(chat_id) from None
    try:
        yield
    finally:
        if lock.locked():
            lock.release()


def get_chat_dir(chat_id):
    return MEDIA_DIR / str(chat_id)


def get_chat_title(chat):
    if chat is None:
        return "المجموعة"
    return chat.title or getattr(chat, "full_name", None) or str(chat.id)


def load_media_db(chat_id):
    """تحميل ملف manifest.json الخاص بالمجموعة من القرص عند الحاجة."""
    if chat_id in media_db:
        return media_db[chat_id]

    directory = get_chat_dir(chat_id)
    manifest_path = directory / "manifest.json"
    data = {}
    if manifest_path.is_file():
        try:
            data = json.loads(manifest_path.read_text(encoding="utf-8"))
        except (OSError, ValueError):
            logger.exception("تعذر قراءة manifest للمجموعة %s", chat_id)
            data = {}

    if not isinstance(data, dict):
        data = {}
    data.setdefault("title", str(chat_id))
    data.setdefault("photos", {})
    if not isinstance(data["photos"], dict):
        data["photos"] = {}
    media_db[chat_id] = data
    return data


def save_media_db(chat_id):
    """حفظ بيانات الصور بشكل آمن (ملف مؤقت ثم استبدال)."""
    data = media_db.get(chat_id)
    if data is None:
        return
    directory = get_chat_dir(chat_id)
    directory.mkdir(parents=True, exist_ok=True)
    manifest_path = directory / "manifest.json"
    temp_path = directory / "manifest.json.tmp"
    temp_path.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
    os.replace(temp_path, manifest_path)


def normalize_ar(text):
    """توحيد النص العربي والإنجليزي لتسهيل مطابقة الكلمات المفتاحية."""
    if not text:
        return ""
    text = str(text).translate(ARABIC_DIGITS)
    text = unicodedata.normalize("NFKC", text)
    # توحيد الفاصلة العشرية: 2,7 و 2٫7 تصبح 2.7
    text = re.sub(r"(?<=\d)[,،٫](?=\d)", ".", text)
    text = text.lower()
    # إزالة التشكيل والتطويل
    text = re.sub(r"[\u064B-\u065F\u0670\u0640]", "", text)
    text = (
        text.replace("أ", "ا")
        .replace("إ", "ا")
        .replace("آ", "ا")
        .replace("ى", "ي")
        .replace("ة", "ه")
    )
    return text


def has_arabic_word(text, word):
    """مطابقة كلمة عربية مع السماح بوجود (ال) التعريف قبلها."""
    pattern = r"(?<![\u0621-\u064a])(?:ال)?" + re.escape(word) + r"(?![\u0621-\u064a])"
    return re.search(pattern, text) is not None


FDT_FDH_KEY_PATTERNS = [
    (r"fdt\s*hh", "FDT HH"),
    (r"fdh\s*hh", "FDH HH"),
    (r"fdhh", "FDH HH"),   # كتابة مختصرة لـ FDH HH
    (r"fdt", "FDT"),
    (r"fdh", "FDH"),
]


def extract_fdt_fdh_key(text):
    """
    استخراج كلمة مفتاحية خاصة بالكابينة:
    FDT, FDH, FDT HH, FDH HH (وتقبل FDTHH و FDHH بدون مسافة).
    تُرجع الشكل الموحد أو None.
    """
    if not text:
        return None
    for pattern, key in FDT_FDH_KEY_PATTERNS:
        if re.search(
            rf"(?<![A-Za-z0-9]){pattern}(?![A-Za-z0-9])",
            str(text),
            re.IGNORECASE,
        ):
            return key
    return None


def detect_categories(caption):
    """
    تحديد كل القوائم المطابقة من كابشن الصورة.

    يدعم تعدد القوائم في نفس الكابشن، مثل:
    P1
    بليت
    5.1
    5.4
    => ["2.2", "5.1", "5.4"]

    كما يدعم الكلمات المفتاحية والرموز الصريحة معاً.
    """
    if not caption or not str(caption).strip():
        return []

    text = normalize_ar(caption)
    found = []

    def add(code):
        code = LEGACY_CATEGORY_MAP.get(code, code)
        if code in CATEGORIES and code not in found:
            found.append(code)

    # 1) أرقام القوائم الصريحة مثل 1.1 ... 5.5 و 2.7 و 2.8 و 4.6
    for match in re.finditer(r"(?<![\d.])([1-5]\.\d{1,2})(?![\d.])", text):
        add(match.group(1))

    # 2) FDT / FDH / FDT HH / FDH HH -> 4.1 (قائمة FDT / FDH الموحدة)
    fdt_fdh_key = extract_fdt_fdh_key(text)
    is_fdt_fdh = fdt_fdh_key is not None
    if is_fdt_fdh:
        add("4.1")

    # 3) الكلمات المفتاحية العربية
    keyword_rules = [
        ("برغي", "3.1"),
        ("مدفونه", "3.2"),
        ("مرتفعه", "3.3"),
        ("بليت", "2.2"),
        ("حفر", "2.5"),
        ("عزل", "2.6"),
        ("رمز", "2.7"),
    ]
    for word, code in keyword_rules:
        # إذا كان المفتاح FDT/FDH فإن "رمز" يتعلق بالكابينة نفسها، فيُحفظ في FDT/FDH فقط
        if word == "رمز" and is_fdt_fdh:
            continue
        if word in text:
            add(code)

    # كلمة "نت" (أو "النت") -> 2.1، بمطابقة كلمة كاملة
    if has_arabic_word(text, "نت"):
        add("2.1")

    # 4) كيبلات حسب المفتاح:
    #    H5 + كيبلات -> 3.4
    #    P3 + كيبلات -> 2.8
    #    FDT/FDH + كيبلات -> 4.1 (تمت معالجتها أعلاه)
    if "كيبلات" in text and not is_fdt_fdh:
        key = extract_media_key(caption)
        if key and key.upper().startswith("H"):
            add("3.4")
        else:
            add("2.8")

    # 5) دير / دكت / داكت / duct -> 1.1
    if (
        has_arabic_word(text, "دير")
        or has_arabic_word(text, "دكت")
        or has_arabic_word(text, "داكت")
        or re.search(r"\bducts?\b", text)
    ):
        add("1.1")

    # ترتيب حسب رقم القائمة
    found.sort(key=lambda code: CATEGORY_ORDER.get(code, 999))
    return found


def detect_category(caption):
    """توافق قديم: إرجاع أول قائمة مطابقة فقط."""
    categories = detect_categories(caption)
    return categories[0] if categories else None


def extract_media_key(caption, message_id=None):
    """
    استخراج مفتاح الصورة من الكابشن مثل P1 أو p2 أو H1.
    يُرجع المفتاح بأحرف كبيرة، أو None إذا لم يوجد.
    """
    if not caption:
        return None

    text = str(caption).translate(ARABIC_DIGITS)

    # أولاً: مفاتيح الكابينة FDT / FDH / FDT HH / FDH HH
    fdt_fdh_key = extract_fdt_fdh_key(text)
    if fdt_fdh_key:
        return fdt_fdh_key

    # ثانياً: سطر كامل يحتوي على المفتاح فقط (وهو الشكل المطلوب)
    for line in text.splitlines():
        token = line.strip()
        match = re.fullmatch(r"([A-Za-z]{1,6}\d{1,4})", token)
        if match:
            return match.group(1).upper()

    # ثانياً: أي رمز يشبه P1 داخل الكابشن
    for match in re.finditer(r"(?<![A-Za-z0-9])([A-Za-z]{1,6}\d{1,4})(?![A-Za-z0-9])", text):
        token = match.group(1).upper()
        if token not in {"FAT", "FDT", "FDH", "PVC", "OTDR"}:
            return token

    return None


def sanitize_component(value, max_bytes=180):
    """تنظيف اسم مجلد أو ملف من الرموز غير المسموحة وتقييد طوله."""
    value = str(value)
    value = re.sub(r"[\x00-\x1f\x7f]", "", value)
    value = re.sub(r'[\\/:*?"<>|]', "-", value)
    value = re.sub(r"\s+", " ", value).strip().rstrip(".")
    if not value:
        value = "بدون-اسم"
    raw = value.encode("utf-8")
    if len(raw) > max_bytes:
        value = raw[:max_bytes].decode("utf-8", "ignore")
        # القص عند آخر مسافة حتى لا تُقطع الكلمة في منتصفها،
        # لكن دون أن يصبح الاسم قصيراً جداً
        if " " in value:
            candidate = value.rsplit(" ", 1)[0]
            if len(candidate.encode("utf-8")) >= max_bytes * 0.6:
                value = candidate
        value = value.rstrip()
    return value


def category_folder_name(code):
    """اسم المجلد داخل ملف ZIP، مثل: 2.2 - الغطاء المعدني..."""
    if code == UNSORTED_CODE:
        return f"{UNSORTED_CODE} - {UNSORTED_TITLE}"
    title = CATEGORIES.get(code, "غير معروف")
    return sanitize_component(f"{code} - {title}", max_bytes=180)


def natural_key(value):
    """فرز طبيعي للمفاتيح: P1, P2, P10 بدل P1, P10, P2."""
    value = str(value)
    match = re.match(r"([A-Za-z]*)(\d+)", value)
    if match:
        return (match.group(1).upper(), int(match.group(2)), value.upper())
    return (value.upper(), 0, value.upper())


def normalize_category_arg(value):
    value = str(value).strip().translate(ARABIC_DIGITS)
    value = value.replace("–", "-").replace("—", "-")
    value = re.sub(r"(?<=\d)[,،٫](?=\d)", ".", value)
    if value.lower() in ("fdt", "fdh"):
        return "4.1"
    return LEGACY_CATEGORY_MAP.get(value, value)


def normalize_key_arg(value):
    value = str(value).strip().upper()
    if re.fullmatch(r"[A-Za-z0-9_-]{1,30}", value):
        return value
    return None


def remove_media_file(chat_id, entry, category=None):
    """حذف ملف/ملفات صورة من القرص مع تجاهل عدم وجودها. يرجع عدد الملفات المحذوفة."""
    entry = migrate_media_entry(entry)
    files = entry.get("files", {})
    rel_paths = []
    if category:
        rel = files.get(category)
        if rel:
            rel_paths = [rel]
    else:
        rel_paths = list(files.values()) if isinstance(files, dict) else []
        # توافق قديم
        if not rel_paths and entry.get("file"):
            rel_paths = [entry.get("file")]

    removed = 0
    for rel_path in rel_paths:
        try:
            path = get_chat_dir(chat_id) / rel_path
            if path.is_file():
                path.unlink()
                removed += 1
                cleanup_empty_dirs(chat_id, path.parent)
        except OSError:
            logger.exception("تعذر حذف ملف الصورة: %s", rel_path)
    return removed


def cleanup_empty_dirs(chat_id, start_path):
    """حذف المجلدات الفارغة بعد نقل/حذف الصور."""
    try:
        root = get_chat_dir(chat_id)
        current = Path(start_path)
        while current != root and current.is_dir():
            if any(current.iterdir()):
                break
            current.rmdir()
            current = current.parent
    except OSError:
        pass


def migrate_media_entry(entry):
    """توحيد سجل الصورة (الوضع الجديد: file_id فقط، مع توافق للسجلات القديمة)."""
    if not isinstance(entry, dict):
        return {}

    raw_categories = entry.get("categories")
    categories = []
    if isinstance(raw_categories, list):
        for code in raw_categories:
            code = LEGACY_CATEGORY_MAP.get(str(code), str(code))
            if (code in CATEGORIES or code == UNSORTED_CODE) and code not in categories:
                categories.append(code)

    # توافق قديم: ملفات محلية محفوظة سابقاً في media_data
    files = {}
    raw_files = entry.get("files")
    if isinstance(raw_files, dict):
        for code, rel in raw_files.items():
            code = LEGACY_CATEGORY_MAP.get(str(code), str(code))
            if (code in CATEGORIES or code == UNSORTED_CODE) and code not in files:
                if isinstance(rel, str) and rel.strip():
                    files[code] = rel
    elif isinstance(entry.get("file"), str) and entry.get("file").strip():
        old_category = LEGACY_CATEGORY_MAP.get(str(entry.get("category") or ""), str(entry.get("category") or ""))
        code = old_category if (old_category in CATEGORIES or old_category == UNSORTED_CODE) else UNSORTED_CODE
        files[code] = entry["file"]

    if not categories:
        if files:
            categories = sorted(files.keys(), key=lambda c: CATEGORY_ORDER.get(c, 999))
        else:
            old_category = LEGACY_CATEGORY_MAP.get(str(entry.get("category") or ""), str(entry.get("category") or ""))
            if old_category in CATEGORIES or old_category == UNSORTED_CODE:
                categories = [old_category]

    categories = sorted(categories, key=lambda c: CATEGORY_ORDER.get(c, 999))
    entry["categories"] = categories
    if categories:
        entry["category"] = categories[0]
    elif entry.get("category"):
        entry["category"] = LEGACY_CATEGORY_MAP.get(str(entry.get("category")), str(entry.get("category")))

    if files:
        entry["files"] = files
    else:
        entry.pop("files", None)
    entry.pop("file", None)
    return entry


def get_entry_categories(entry):
    entry = migrate_media_entry(entry)
    categories = entry.get("categories")
    if isinstance(categories, list) and categories:
        return categories
    files = entry.get("files", {})
    if isinstance(files, dict) and files:
        return sorted(files.keys(), key=lambda code: CATEGORY_ORDER.get(code, 999))
    category = entry.get("category")
    return [category] if category else []


def get_entry_file(entry, category=None):
    """مسار ملف محلي قديم إن وُجد (للتوافق فقط)."""
    entry = migrate_media_entry(entry)
    files = entry.get("files", {})
    if isinstance(files, dict) and files:
        if category and category in files:
            return files[category]
        first = get_entry_categories(entry)
        if first:
            return files.get(first[0])
        return next(iter(files.values()), None)
    return None


async def save_media_photo(context, message):
    """
    حفظ صورة جديدة أو تحديث صورة موجودة بعد تعديل الكابشن.

    الوضع الافتراضي: لا يتم تنزيل الصورة إلى القرص، بل يُحفظ file_id فقط
    داخل manifest.json. يتم تنزيل الصور مؤقتاً فقط عند تنفيذ /sendfile.
    """
    caption = (message.caption or "").strip()
    if not caption or not message.photo:
        return

    chat = message.chat
    chat_id = chat.id
    chat_title = get_chat_title(chat)
    message_id = str(message.message_id)
    photo = message.photo[-1]
    file_id = photo.file_id
    file_unique_id = getattr(photo, "file_unique_id", None)

    categories = detect_categories(caption)
    key = extract_media_key(caption, message.message_id)

    async with media_guard(chat_id, timeout=30):
        db = load_media_db(chat_id)
        photos = db.setdefault("photos", {})
        had_photos = bool(photos)
        raw_existing = photos.get(message_id)
        existing = migrate_media_entry(raw_existing or {})

        # تجاهل الصور التي لا تحمل مفتاحاً ولا كلمة مفتاحية معروفة
        if not categories and key is None and not raw_existing:
            return

        # عند تعديل الكابشن وحذف المفتاح منه، نُبقي المفتاح القديم
        if key is None:
            key = existing.get("key") if existing else f"IMG_{message.message_id}"
        if not key:
            key = f"IMG_{message.message_id}"

        if not categories:
            existing_categories = get_entry_categories(existing)
            categories = existing_categories or [UNSORTED_CODE]

        now = datetime.now(pytz.timezone("Asia/Baghdad")).isoformat()
        photos[message_id] = {
            "key": key,
            "categories": sorted(categories, key=lambda c: CATEGORY_ORDER.get(c, 999)),
            "file_id": file_id,
            "file_unique_id": file_unique_id or existing.get("file_unique_id"),
            "caption": caption,
            "created_at": existing.get("created_at", now) if existing else now,
            "updated_at": now,
        }
        db["title"] = chat_title
        db["updated_at"] = now
        save_media_db(chat_id)

        # أول صورة في المجموعة تبدأ عدّاد الحذف من الآن.
        # وإذا كان العدّاد مفقوداً (نسخة قديمة) نبدأه أيضاً.
        start_group_cleanup_timer(chat_id, restart=not had_photos)

        logger.info(
            "Media saved: chat=%s message=%s key=%s categories=%s (metadata only)",
            chat_id, message_id, key, photos[message_id]["categories"]
        )


async def send_text_chunks(message, text, max_length=4000):
    """تقسيم الرسائل الطويلة حتى لا تتجاوز حد تلجرام."""
    lines = str(text).splitlines()
    chunk = ""
    for line in lines:
        candidate = f"{chunk}\n{line}" if chunk else line
        if len(candidate) > max_length:
            if chunk:
                await message.reply_text(chunk)
            chunk = line
        else:
            chunk = candidate
    if chunk:
        await message.reply_text(chunk)


def compress_image_to_bytes(path, max_dimension, quality):
    """ضغط صورة إلى JPEG بأقصى بُعد وجودة محددين. يرجع None عند الفشل."""
    try:
        from PIL import Image
    except ImportError:
        return None
    try:
        with Image.open(path) as image:
            image = image.convert("RGB")
            resample = getattr(Image, "Resampling", Image).LANCZOS
            image.thumbnail((max_dimension, max_dimension), resample)
            output = BytesIO()
            image.save(output, format="JPEG", quality=quality, optimize=True)
            return output.getvalue()
    except Exception:
        logger.exception("تعذر ضغط الصورة: %s", path)
        return None


async def resolve_media_download(bot, chat_id, entry):
    """
    إيجاد مصدر تنزيل الصورة.
    الأولوية: ملف محلي قديم (توافق)، ثم file_id من تلجرام.
    يرجع (source_path, cleanup_path, error).
    """
    entry = migrate_media_entry(entry)
    chat_dir = get_chat_dir(chat_id)

    rel = get_entry_file(entry)
    if rel:
        local = chat_dir / rel
        if local.is_file():
            return local, None, None

    file_id = entry.get("file_id")
    if not file_id:
        return None, None, "لا يوجد file_id"

    temp_dir = chat_dir / ".tmp-downloads"
    temp_dir.mkdir(parents=True, exist_ok=True)
    fd, temp_path = tempfile.mkstemp(prefix=".photo-", suffix=".bin", dir=str(temp_dir))
    os.close(fd)
    temp = Path(temp_path)
    try:
        telegram_file = await asyncio.wait_for(bot.get_file(file_id), timeout=30)
        file_path = getattr(telegram_file, "file_path", "") or ""
        suffix = Path(file_path).suffix.lower()
        if suffix in (".jpg", ".jpeg", ".png", ".webp"):
            better = temp.with_suffix(suffix)
            temp.rename(better)
            temp = better
        await asyncio.wait_for(telegram_file.download_to_drive(custom_path=str(temp)), timeout=180)
        if not temp.exists() or temp.stat().st_size <= 0:
            raise OSError("empty downloaded file")
        return temp, temp, None
    except Exception as exc:
        try:
            if temp.exists():
                temp.unlink()
        except OSError:
            pass
        return None, None, str(exc)


def _build_media_zip_from_sources(title, items, target, max_dimension=None, jpeg_quality=None):
    """بناء ZIP من ملفات مصدر محلية/مؤقتة (تشغيل داخل thread)."""
    counts = {}
    used_names = set()
    added = 0
    missing = []

    with zipfile.ZipFile(target, "w", zipfile.ZIP_STORED) as archive:
        for code, entry, source in items:
            if not source or not Path(source).is_file():
                missing.append(f"{entry.get('key', '?')} ({code})")
                continue
            source = Path(source)
            folder = category_folder_name(code)
            base = sanitize_component(entry.get("key") or source.stem or "photo", max_bytes=100)
            suffix = source.suffix or ".jpg"
            if suffix.lower() not in (".jpg", ".jpeg", ".png", ".webp", ".bin"):
                suffix = ".jpg"

            compressed_data = None
            if max_dimension:
                compressed_data = compress_image_to_bytes(source, max_dimension, jpeg_quality or 80)

            arc_name = f"{folder}/{base}.jpg" if compressed_data is not None else f"{folder}/{base}{suffix}"
            counter = 2
            while arc_name in used_names:
                arc_name = (
                    f"{folder}/{base}_{counter}.jpg"
                    if compressed_data is not None
                    else f"{folder}/{base}_{counter}{suffix}"
                )
                counter += 1
            used_names.add(arc_name)

            if compressed_data is not None:
                archive.writestr(arc_name, compressed_data)
            else:
                archive.write(source, arc_name)
            counts[code] = counts.get(code, 0) + 1
            added += 1

        readme_lines = [
            f"المجموعة: {title}",
            f"تاريخ التصدير: {datetime.now(pytz.timezone('Asia/Baghdad')).strftime('%Y-%m-%d %H:%M')}",
            f"عدد الصور: {added}",
            "",
            "القوائم:",
        ]
        for code in CATEGORIES:
            if counts.get(code):
                readme_lines.append(f"{code} - {CATEGORIES[code]}: {counts[code]}")
        if counts.get(UNSORTED_CODE):
            readme_lines.append(f"{UNSORTED_CODE} - {UNSORTED_TITLE}: {counts[UNSORTED_CODE]}")
        if max_dimension:
            readme_lines.extend([
                "",
                f"ملاحظة: الصور داخل هذا الملف مضغوطة (أقصى بُعد {max_dimension}px) "
                "لتقليل حجم الملف وإرساله كملف واحد.",
            ])
        if missing:
            readme_lines.extend(["", "صور لم يتوفر ملفها:", *missing[:200]])
        archive.writestr("00 - README.txt", "\n".join(readme_lines))

    return {"added": added, "counts": counts, "missing": missing}


async def build_media_zip_from_telegram(bot, chat_id, title, items, target, max_dimension=None, jpeg_quality=None):
    """
    تنزيل الصور مؤقتاً وقت التصدير فقط، بناء ZIP واحد، ثم حذف الملفات المؤقتة.
    لا يبقى شيء بعد الإرسال (إلا manifest.json).
    """
    downloaded = []
    missing = []
    resolved = []
    try:
        for code, entry in items:
            source, cleanup_path, error = await resolve_media_download(bot, chat_id, entry)
            if source is None:
                missing.append(f"{entry.get('key', '?')} ({code})")
                logger.warning("sendfile: تعذر تجهيز صورة %s/%s: %s", code, entry.get('key'), error)
                resolved.append((code, entry, None))
                continue
            if cleanup_path is not None:
                downloaded.append(cleanup_path)
            resolved.append((code, entry, source))

        result = await asyncio.to_thread(
            _build_media_zip_from_sources, title, resolved, target, max_dimension, jpeg_quality
        )
        # merge missing from resolution phase
        existing_missing = set(result.get("missing", []))
        for item in missing:
            if item not in existing_missing:
                result.setdefault("missing", []).append(item)
        return result
    finally:
        for path in downloaded:
            try:
                if path.exists():
                    path.unlink()
            except OSError:
                pass
        # clean temp dir if empty
        temp_dir = get_chat_dir(chat_id) / ".tmp-downloads"
        try:
            if temp_dir.is_dir() and not any(temp_dir.iterdir()):
                temp_dir.rmdir()
        except OSError:
            pass


async def build_compressed_media_zip_from_telegram(bot, chat_id, title, items, target, limit_bytes):
    """إعادة بناء ZIP واحد بصور مضغوطة حتى يصبح حجمه ضمن حد تلجرام."""
    try:
        import PIL  # noqa: F401
    except ImportError:
        logger.warning("Pillow غير مثبت، لا يمكن ضغط ملف الصور تلقائياً")
        return None, None

    # تنزيل مرة واحدة ثم إعادة الضغط محلياً من الملفات المؤقتة
    downloaded = []
    resolved = []
    missing = []
    try:
        for code, entry in items:
            source, cleanup_path, error = await resolve_media_download(bot, chat_id, entry)
            if source is None:
                missing.append(f"{entry.get('key', '?')} ({code})")
                resolved.append((code, entry, None))
                continue
            if cleanup_path is not None:
                downloaded.append(cleanup_path)
            resolved.append((code, entry, source))

        last_result = None
        for max_dimension, quality in ZIP_COMPRESS_PRESETS:
            try:
                result = await asyncio.to_thread(
                    _build_media_zip_from_sources, title, resolved, target, max_dimension, quality
                )
            except Exception:
                logger.exception("تعذر إنشاء نسخة مضغوطة (بُعد=%s جودة=%s)", max_dimension, quality)
                continue
            existing_missing = set(result.get("missing", []))
            for item in missing:
                if item not in existing_missing:
                    result.setdefault("missing", []).append(item)
            last_result = result
            size = os.path.getsize(target)
            logger.info("Compressed ZIP: dimension=%s quality=%s size=%.1fMB", max_dimension, quality, size / 1024 / 1024)
            if size <= limit_bytes:
                return (max_dimension, quality, size), result
        return None, last_result
    finally:
        for path in downloaded:
            try:
                if path.exists():
                    path.unlink()
            except OSError:
                pass
        temp_dir = get_chat_dir(chat_id) / ".tmp-downloads"
        try:
            if temp_dir.is_dir() and not any(temp_dir.iterdir()):
                temp_dir.rmdir()
        except OSError:
            pass


def make_temp_zip_path(chat_id):
    """إنشاء مسار مؤقت لملف ZIP داخل مجلد المجموعة."""
    directory = get_chat_dir(chat_id)
    directory.mkdir(parents=True, exist_ok=True)
    fd, path = tempfile.mkstemp(prefix=".export-", suffix=".zip", dir=str(directory))
    os.close(fd)
    return path


def cleanup_old_exports(chat_id, max_age_seconds=3600):
    """حذف ملفات التصدير المؤقتة القديمة التي بقيت بعد انقطاع."""
    directory = get_chat_dir(chat_id)
    if not directory.is_dir():
        return
    now = datetime.now().timestamp()
    for path in directory.glob(".export-*.zip"):
        try:
            if now - path.stat().st_mtime > max_age_seconds:
                path.unlink()
        except OSError:
            pass


def parse_media_timestamp(value):
    """تحويل وقت محفوظ في السجل إلى datetime واعٍ بالمنطقة الزمنية."""
    if not value:
        return None
    try:
        parsed = datetime.fromisoformat(str(value))
    except (TypeError, ValueError):
        return None
    if parsed.tzinfo is None:
        parsed = pytz.timezone("Asia/Baghdad").localize(parsed)
    return parsed


GROUP_CLEANUP_DUE_FILE = ".cleanup_due"


def get_group_cleanup_due_path(chat_id):
    """مسار ملف موعد الحذف التلقائي الخاص بالمجموعة."""
    return get_chat_dir(chat_id) / GROUP_CLEANUP_DUE_FILE


def set_group_cleanup_due(chat_id, due=None):
    """تحديد موعد حذف صور المجموعة، والافتراضي بعد MEDIA_CLEANUP_HOURS ساعة."""
    if MEDIA_CLEANUP_HOURS <= 0:
        return None
    tz = pytz.timezone("Asia/Baghdad")
    when = due or (datetime.now(tz) + timedelta(hours=MEDIA_CLEANUP_HOURS))
    path = get_group_cleanup_due_path(chat_id)
    try:
        path.parent.mkdir(parents=True, exist_ok=True)
        temp_path = path.with_name(path.name + ".tmp")
        temp_path.write_text(when.isoformat(), encoding="utf-8")
        os.replace(temp_path, path)
    except OSError:
        logger.exception("تعذر حفظ موعد حذف صور المجموعة %s", chat_id)
        return None
    return when


def get_group_cleanup_due(chat_id):
    """قراءة موعد الحذف المحفوظ للمجموعة."""
    path = get_group_cleanup_due_path(chat_id)
    try:
        raw = path.read_text(encoding="utf-8").strip()
    except OSError:
        return None
    return parse_media_timestamp(raw)


def clear_group_cleanup_due(chat_id):
    """إزالة موعد الحذف بعد تنفيذه أو عند إيقاف العدّاد."""
    path = get_group_cleanup_due_path(chat_id)
    try:
        path.unlink()
    except FileNotFoundError:
        pass
    except OSError:
        logger.exception("تعذر حذف ملف موعد التنظيف للمجموعة %s", chat_id)


def start_group_cleanup_timer(chat_id, restart=False):
    """
    بدء عدّاد الحذف لمجموعة.
    restart=True  -> يبدأ من الآن (عند أول صورة).
    restart=False -> يبدأ فقط إذا لم يكن هناك عدّاد.
    """
    if MEDIA_CLEANUP_HOURS <= 0 or MEDIA_CLEANUP_MODE != "all":
        return None
    if restart or get_group_cleanup_due(chat_id) is None:
        return set_group_cleanup_due(chat_id)
    return get_group_cleanup_due(chat_id)


async def cleanup_chat_media(chat_id):
    """
    تنظيف سجل صور مجموعة واحدة.
    - all: تفريغ السجل بالكامل (لا توجد ملفات صور دائمة في الوضع الجديد).
    - age: حذف السجلات الأقدم من MEDIA_CLEANUP_HOURS فقط.
    يرجع (عدد السجلات المحذوفة، عدد الملفات المحذوفة).
    """
    directory = get_chat_dir(chat_id)
    if not directory.is_dir():
        return 0, 0

    removed_entries = 0
    removed_files = 0

    async with media_guard(chat_id, timeout=60):
        db = load_media_db(chat_id)
        photos = db.get("photos")
        if not isinstance(photos, dict):
            photos = {}
            db["photos"] = photos

        if MEDIA_CLEANUP_MODE == "age":
            cutoff = datetime.now(pytz.timezone("Asia/Baghdad")) - timedelta(
                hours=MEDIA_CLEANUP_HOURS
            )
            kept = {}
            for message_id, raw_entry in list(photos.items()):
                entry = migrate_media_entry(raw_entry)
                stamp = parse_media_timestamp(
                    entry.get("updated_at") or entry.get("created_at")
                )
                if stamp is not None and stamp >= cutoff:
                    kept[message_id] = entry
                else:
                    removed_entries += 1
                    removed_files += remove_media_file(chat_id, entry)
            photos.clear()
            photos.update(kept)
        else:
            removed_entries = len(photos)
            for entry in list(photos.values()):
                removed_files += remove_media_file(chat_id, migrate_media_entry(entry))
            photos.clear()

        # تنظيف أي ملفات قديمة/مؤقتة متبقية (توافق مع النسخ السابقة)
        referenced = set()
        for entry in photos.values():
            entry = migrate_media_entry(entry)
            for rel in (entry.get("files") or {}).values():
                referenced.add(str(rel))
        for path in list(directory.rglob("*")):
            if not path.is_file() or path.name in ("manifest.json", GROUP_CLEANUP_DUE_FILE):
                continue
            rel = str(path.relative_to(directory))
            if rel in referenced:
                continue
            try:
                path.unlink()
                removed_files += 1
            except OSError:
                pass

        db["updated_at"] = datetime.now(pytz.timezone("Asia/Baghdad")).isoformat()
        save_media_db(chat_id)

        # بعد مسح كل الصور تنتهي دورة المجموعة، وأول صورة جديدة تبدأ عدّاداً جديداً
        if MEDIA_CLEANUP_MODE == "all":
            clear_group_cleanup_due(chat_id)

    # إزالة المجلدات الفارغة
    try:
        directories = sorted(
            [path for path in directory.rglob("*") if path.is_dir()],
            key=lambda path: len(path.parts),
            reverse=True,
        )
        for path in directories:
            try:
                path.rmdir()
            except OSError:
                pass
    except OSError:
        pass

    return removed_entries, removed_files


async def cleanup_all_media():
    """تنظيف كل مجلدات المجموعات داخل MEDIA_DIR."""
    if MEDIA_CLEANUP_HOURS <= 0 or not MEDIA_DIR.is_dir():
        return

    total_entries = 0
    total_files = 0
    cleaned_chats = 0

    for directory in list(MEDIA_DIR.iterdir()):
        if not directory.is_dir():
            continue
        try:
            chat_id = int(directory.name)
        except ValueError:
            continue

        try:
            entries, files = await cleanup_chat_media(chat_id)
        except MediaLockTimeout:
            logger.warning("تأخر تنظيف المجموعة %s بسبب قفل الحفظ", chat_id)
            continue
        except Exception:
            logger.exception("تعذر تنظيف صور المجموعة %s", chat_id)
            continue

        if entries or files:
            cleaned_chats += 1
            total_entries += entries
            total_files += files

    if total_entries or total_files:
        logger.info(
            "Media cleanup (%s): chats=%s entries=%s files=%s",
            MEDIA_CLEANUP_MODE,
            cleaned_chats,
            total_entries,
            total_files,
        )
    else:
        logger.debug("Media cleanup (%s): no files to delete", MEDIA_CLEANUP_MODE)


def get_media_cleanup_wait():
    """حساب الانتظار حتى الدورة القادمة مع تعويض وقت التوقف."""
    interval = MEDIA_CLEANUP_HOURS * 3600
    try:
        last_run = MEDIA_CLEANUP_MARKER.stat().st_mtime
    except OSError:
        try:
            MEDIA_CLEANUP_MARKER.write_text(
                datetime.now(pytz.timezone("Asia/Baghdad")).isoformat(),
                encoding="utf-8",
            )
        except OSError:
            pass
        return interval

    elapsed = max(0.0, datetime.now().timestamp() - last_run)
    return max(0.0, interval - elapsed)


def manifest_has_photos(directory):
    """هل سجل المجموعة يحتوي صوراً محفوظة؟"""
    manifest = directory / "manifest.json"
    if not manifest.is_file():
        return False
    try:
        data = json.loads(manifest.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return False
    photos = data.get("photos") if isinstance(data, dict) else None
    return bool(photos)


async def run_due_cleanups_once():
    """
    فحص المجموعات التي حان موعد حذفها في الوضع all.
    كل مجموعة لها عدّاد مستقل يبدأ عند إضافتها أو عند أول صورة.
    """
    if MEDIA_CLEANUP_HOURS <= 0 or MEDIA_CLEANUP_MODE != "all" or not MEDIA_DIR.is_dir():
        return 0, 0

    tz = pytz.timezone("Asia/Baghdad")
    now = datetime.now(tz)
    total_entries = 0
    total_files = 0
    cleaned_chats = 0

    for directory in list(MEDIA_DIR.iterdir()):
        if not directory.is_dir():
            continue
        try:
            chat_id = int(directory.name)
        except ValueError:
            continue

        due = get_group_cleanup_due(chat_id)
        if due is None:
            # مجموعة قديمة أو أُضيف لها البوت قبل هذا التحديث: نبدأ لها عدّاداً
            # فقط إذا كانت تحتوي صوراً، حتى لا نمسح شيئاً فوراً.
            if manifest_has_photos(directory):
                start_group_cleanup_timer(chat_id)
            continue
        if now < due:
            continue

        try:
            entries, files = await cleanup_chat_media(chat_id)
        except MediaLockTimeout:
            logger.warning("تأخر تنظيف المجموعة %s بسبب قفل الحفظ", chat_id)
            continue
        except Exception:
            logger.exception("تعذر تنظيف صور المجموعة %s", chat_id)
            continue

        if entries or files:
            cleaned_chats += 1
            total_entries += entries
            total_files += files

    if cleaned_chats:
        logger.info(
            "Media cleanup (all): chats=%s entries=%s files=%s",
            cleaned_chats,
            total_entries,
            total_files,
        )
    return total_entries, total_files


async def all_mode_cleanup_loop():
    """الوضع all: فحص مواعيد المجموعات كل 30 ثانية."""
    logger.info(
        "الحذف التلقائي (all) مفعل: عدّاد لكل مجموعة، المدة %s ساعة",
        MEDIA_CLEANUP_HOURS,
    )
    while True:
        try:
            await run_due_cleanups_once()
        except asyncio.CancelledError:
            raise
        except Exception:
            logger.exception("خطأ في حلقة الحذف التلقائي (all)")
        await asyncio.sleep(30)


async def age_mode_cleanup_loop():
    """الوضع age: حذف الصور الأقدم من المدة كل دورة."""
    logger.info(
        "الحذف التلقائي (age) مفعل: حذف الأقدم من %s ساعة",
        MEDIA_CLEANUP_HOURS,
    )
    wait_seconds = get_media_cleanup_wait()

    while True:
        try:
            await asyncio.sleep(wait_seconds)
            await cleanup_all_media()
            try:
                MEDIA_CLEANUP_MARKER.write_text(
                    datetime.now(pytz.timezone("Asia/Baghdad")).isoformat(),
                    encoding="utf-8",
                )
            except OSError:
                pass
            wait_seconds = MEDIA_CLEANUP_HOURS * 3600
        except asyncio.CancelledError:
            raise
        except Exception:
            logger.exception("خطأ في حلقة التنظيف التلقائي للصور (age)")
            wait_seconds = MEDIA_CLEANUP_HOURS * 3600


async def media_cleanup_loop():
    """حلقة التنظيف بالخلفية حسب الوضع المحدد."""
    if MEDIA_CLEANUP_HOURS <= 0:
        logger.info("التنظيف التلقائي للصور معطل (MEDIA_CLEANUP_HOURS=0)")
        return

    if MEDIA_CLEANUP_MODE == "all":
        await all_mode_cleanup_loop()
    else:
        await age_mode_cleanup_loop()


async def start_media_cleanup(application):
    """تشغيل حلقة التنظيف عند إقلاع البوت."""
    application.create_task(media_cleanup_loop())


async def send_zip_document(bot, chat_id, zip_path, filename, caption):
    """إرسال ملف ZIP من القرص دون تحميله كاملاً في الذاكرة."""
    with open(zip_path, "rb") as document:
        await bot.send_document(
            chat_id=chat_id,
            document=document,
            filename=filename,
            caption=caption,
            connect_timeout=30,
            read_timeout=600,
            write_timeout=900,
        )


def parse_sendfile_args(args):
    """
    تحويل أوامر /sendfile إلى قائمة أرقام قوائم.
    يرجع (ok, codes) حيث codes=None تعني كل القوائم.
    """
    if not args:
        return True, None

    codes = []
    for raw in args:
        for part in re.split(r"[,،\s]+", str(raw).strip()):
            if not part:
                continue
            normalized = normalize_category_arg(part)
            if normalized.lower() == "all":
                return True, None
            if normalized in CATEGORIES or normalized == UNSORTED_CODE:
                if normalized not in codes:
                    codes.append(normalized)
            else:
                return False, None
    return True, (codes or None)


async def send_media_file(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    """/sendfile - إرسال ملف ZIP رئيسي باسم المجموعة أو قوائم محددة."""
    message = update.effective_message or update.message
    chat = update.effective_chat
    if message is None or chat is None:
        logger.error("sendfile: لا توجد رسالة أو محادثة في التحديث")
        return

    chat_id = chat.id
    title = get_chat_title(chat)

    # الرد فوراً حتى لا يبدو البوت متوقفاً أثناء تجهيز الملف
    try:
        status = await message.reply_text("⏳ وصلني أمر /sendfile، جاري تجهيز الملف...")
    except Exception:
        logger.exception("sendfile: تعذر إرسال رسالة البدء")
        status = None

    async def say(text):
        if status is not None:
            try:
                await status.edit_text(text)
                return
            except Exception:
                logger.exception("sendfile: تعذر تعديل رسالة الحالة")
        try:
            await message.reply_text(text)
        except Exception:
            logger.exception("sendfile: تعذر إرسال الرد")

    try:
        cleanup_old_exports(chat_id)

        ok, codes = parse_sendfile_args(context.args or [])
        if not ok:
            valid = "، ".join(list(CATEGORIES.keys()) + [UNSORTED_CODE])
            await say(f"أرقام القوائم غير صحيحة.\nالأرقام المتاحة: {valid}")
            return

        photos_snapshot = {}
        try:
            async with media_guard(chat_id, timeout=20):
                db = load_media_db(chat_id)
                db["title"] = title
                db["updated_at"] = datetime.now(pytz.timezone("Asia/Baghdad")).isoformat()
                save_media_db(chat_id)
                photos_snapshot = copy.deepcopy(db.get("photos", {}))
        except MediaLockTimeout:
            # لا نُعلّق الأمر: نقرأ آخر نسخة متاحة ونكمل
            db = load_media_db(chat_id)
            photos_snapshot = copy.deepcopy(db.get("photos", {}))
            await say("⚠️ يوجد حفظ صور قيد التنفيذ، سأستخدم آخر نسخة محفوظة...")

        if not photos_snapshot:
            await say(
                "لا توجد صور محفوظة لهذه المجموعة بعد.\n"
                "أرسل صورة مع كابشن مثل:\nP1\nبليت"
            )
            return

        items = []
        for entry in photos_snapshot.values():
            entry = migrate_media_entry(entry)
            entry_categories = get_entry_categories(entry)
            selected = [code for code in entry_categories if codes is None or code in codes]
            if not selected:
                continue
            for code in selected:
                item_entry = dict(entry)
                item_entry["category"] = code
                items.append((code, item_entry))

        if not items:
            await say("لا توجد صور مطابقة للقوائم المطلوبة.")
            return

        items.sort(
            key=lambda item: (
                CATEGORY_ORDER.get(item[0], 999),
                natural_key(item[1].get("key", "")),
                str(item[1].get("message_id", "")),
            )
        )

        await say(f"⏳ جاري تجهيز {len(items)} صورة في ملف واحد...")

        zip_path = make_temp_zip_path(chat_id)
        compressed = None
        result = {"added": 0, "missing": []}
        try:
            result = await build_media_zip_from_telegram(
                context.bot, chat_id, title, items, zip_path
            )
            zip_size = os.path.getsize(zip_path) if os.path.exists(zip_path) else 0

            # ملف واحد فقط. إذا تجاوز الحد نضغط نسخة مؤقتة داخل ZIP.
            if zip_size > ZIP_UPLOAD_LIMIT_BYTES and ZIP_COMPRESS_FALLBACK:
                size_mb = zip_size / 1024 / 1024
                await say(
                    f"⏳ حجم الملف {size_mb:.1f} MB أكبر من حد تلجرام، "
                    "جاري ضغط نسخة واحدة..."
                )
                compressed, compressed_result = await build_compressed_media_zip_from_telegram(
                    context.bot, chat_id, title, items, zip_path, ZIP_UPLOAD_LIMIT_BYTES
                )
                if compressed_result:
                    result = compressed_result
                if compressed:
                    zip_size = os.path.getsize(zip_path)

            if zip_size > ZIP_UPLOAD_LIMIT_BYTES:
                size_mb = zip_size / 1024 / 1024
                await say(
                    f"❌ حجم الملف النهائي {size_mb:.1f} MB وما زال أكبر من "
                    f"حد تلجرام للملف الواحد ({ZIP_UPLOAD_LIMIT_MB:g} MB).\n\n"
                    "تلجرام لا يسمح للبوت بإرسال ملف واحد أكبر من 50MB عن طريق "
                    "السيرفر السحابي، ولا يمكن تجاوز ذلك بالتقسيم لأنك تريد ملفاً واحداً.\n\n"
                    "الحلول:\n"
                    "• تقليل عدد الصور أو حذف بعضها ثم إعادة /sendfile.\n"
                    "• تثبيت Pillow على الخادم ليتم ضغط الصور تلقائياً:\n"
                    "  pip install Pillow\n"
                    "• استخدام Telegram Bot API محلي (Local Bot API Server) "
                    "لرفع ملفات حتى 2GB."
                )
                return

            if result.get("added", 0) <= 0:
                await say(
                    "❌ لم أستطع تنزيل أي صورة من تلجرام.\n"
                    "قد تكون الصور قديمة جداً أو حُذفت من سيرفرات تلجرام."
                )
                return

            if codes:
                base_name = f"{title} - {'_'.join(codes)}"
            else:
                base_name = title
            if compressed:
                base_name += " - مضغوط"
            filename = sanitize_component(base_name, max_bytes=180) + ".zip"

            caption = f"ملف صور المجموعة: {title} ({result.get('added', 0)} صورة)"
            if compressed:
                caption += " - نسخة مضغوطة"

            await say("📤 جاري رفع الملف إلى تلجرام...")
            try:
                await send_zip_document(
                    context.bot, chat_id, zip_path, filename, caption
                )
            except Exception as exc:
                error_text = str(exc).lower()
                if "too large" in error_text or "too big" in error_text or "entity too large" in error_text:
                    await say(
                        "❌ رفض تلجرام الملف لأنه يتجاوز حد 50MB للملف الواحد. "
                        "قلّل عدد الصور أو ثبّت Pillow ليتم ضغطها تلقائياً."
                    )
                    return
                raise
        finally:
            try:
                os.unlink(zip_path)
            except OSError:
                pass

        missing_items = result.get("missing") or []
        await say(f"✅ تم إرسال ملف الصور ({result.get('added', 0)} صورة).")

        if missing_items:
            sample = "، ".join(missing_items[:10])
            more = "" if len(missing_items) <= 10 else f" ... (+{len(missing_items)-10})"
            await message.reply_text(
                f"ملاحظة: {len(missing_items)} صورة لم أستطع تنزيلها من تلجرام وتم تجاهلها: {sample}{more}"
            )
    except MediaLockTimeout:
        await say("⚠️ البوت مشغول بعملية صور أخرى. انتظر قليلاً ثم أعد /sendfile.")
    except Exception as exc:
        logger.exception("خطأ أثناء إرسال ملف الصور")
        await say(f"❌ حدث خطأ أثناء تجهيز الملف: {exc}")


async def list_media(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    """/lists - عرض القوائم وعدد الصور والمفاتيح في كل قائمة."""
    chat = update.effective_chat
    chat_id = chat.id
    title = get_chat_title(chat)

    async with media_guard(chat_id):
        db = load_media_db(chat_id)
        db["title"] = title
        save_media_db(chat_id)
        photos = copy.deepcopy(db.get("photos", {}))

    if not photos:
        await update.message.reply_text(
            "لا توجد صور محفوظة بعد.\n"
            "أرسل صورة مع كابشن مثل:\nP1\nبليت"
        )
        return

    lines = [f"📁 قوائم الصور — {title}", ""]
    total = 0

    for code, category_title in CATEGORIES.items():
        entries = []
        for entry in photos.values():
            entry = migrate_media_entry(entry)
            if code in get_entry_categories(entry):
                entries.append(entry)
        if not entries:
            continue
        keys = sorted({entry.get("key", "?") for entry in entries}, key=natural_key)
        lines.append(f"{code} - {category_title}")
        lines.append(f"   الصور: {len(entries)} | {', '.join(keys)}")
        total += len(entries)

    unsorted_entries = []
    for entry in photos.values():
        entry = migrate_media_entry(entry)
        if UNSORTED_CODE in get_entry_categories(entry):
            unsorted_entries.append(entry)
    if unsorted_entries:
        keys = sorted({entry.get("key", "?") for entry in unsorted_entries}, key=natural_key)
        lines.append(f"{UNSORTED_CODE} - {UNSORTED_TITLE}")
        lines.append(f"   الصور: {len(unsorted_entries)} | {', '.join(keys)}")
        total += len(unsorted_entries)

    lines.extend([
        "",
        f"المجموع: {total} صورة في القوائم ({len(photos)} صورة فريدة)",
    ])
    await send_text_chunks(update.message, "\n".join(lines))


async def delete_media_photo(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    """/delphoto - حذف صورة بالرد عليها، أو حذف كل صور مفتاح معين."""
    chat = update.effective_chat
    chat_id = chat.id
    reply = update.message.reply_to_message
    args = context.args or []

    async with media_guard(chat_id):
        db = load_media_db(chat_id)
        photos = db.setdefault("photos", {})

        if reply is not None:
            message_id = str(reply.message_id)
            entry = photos.pop(message_id, None)
            if not entry:
                await update.message.reply_text("لم أجد صورة محفوظة مرتبطة بالرسالة التي رددت عليها.")
                return
            entry = migrate_media_entry(entry)
            remove_media_file(chat_id, entry)
            save_media_db(chat_id)
            cats = ", ".join(get_entry_categories(entry)) or entry.get("category")
            await update.message.reply_text(
                f"🗑️ تم حذف الصورة {entry.get('key')} من القوائم: {cats}."
            )
            return

        if not args:
            await update.message.reply_text(
                "طريقة الحذف:\n"
                "• ردّ على الصورة وأرسل: /delphoto\n"
                "• أو أرسل: /delphoto P1  (لحذف كل الصور بالمفتاح P1)\n"
                "• أو أرسل: /delphoto 2.2 P1  (لحذف P1 من القائمة 2.2 فقط)"
            )
            return

        category = None
        first = normalize_category_arg(args[0])
        if len(args) >= 2 and (first in CATEGORIES or first == UNSORTED_CODE):
            category = first
            key = normalize_key_arg(args[1])
        else:
            key = normalize_key_arg(args[0])

        if not key:
            await update.message.reply_text("اسم المفتاح غير صحيح. مثال: P1")
            return

        deleted = 0
        for message_id, raw_entry in list(photos.items()):
            entry = migrate_media_entry(raw_entry)
            if str(entry.get("key", "")).upper() != key:
                continue
            entry_categories = get_entry_categories(entry)
            if category is None:
                remove_media_file(chat_id, entry)
                photos.pop(message_id, None)
                deleted += 1
            else:
                if category not in entry_categories:
                    continue
                remove_media_file(chat_id, entry, category=category)
                files = entry.get("files", {})
                files.pop(category, None)
                entry["files"] = files
                remaining = get_entry_categories(entry)
                if remaining:
                    entry["categories"] = remaining
                    entry["category"] = remaining[0]
                    entry["file"] = files.get(remaining[0])
                    photos[message_id] = entry
                else:
                    photos.pop(message_id, None)
                deleted += 1

        if not deleted:
            await update.message.reply_text("لم أجد صوراً مطابقة للحذف.")
            return

        save_media_db(chat_id)
        where = f" من القائمة {category}" if category else ""
        await update.message.reply_text(f"🗑️ تم حذف {deleted} صورة بالمفتاح {key}{where}.")


async def rename_media_entry(context, chat_id, message_id, entry, new_key):
    """تعديل مفتاح صورة واحدة في السجل (بدون حاجة لملفات محلية)."""
    entry = migrate_media_entry(entry)
    old_key = str(entry.get("key", ""))
    entry["key"] = new_key
    entry["updated_at"] = datetime.now(pytz.timezone("Asia/Baghdad")).isoformat()
    if old_key and entry.get("caption"):
        entry["caption"] = re.sub(
            r"(?<![A-Za-z0-9])" + re.escape(old_key) + r"(?![A-Za-z0-9])",
            new_key,
            entry["caption"],
            flags=re.IGNORECASE,
        )
    return True


async def rename_media(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    """/rename - تعديل اسم صورة بالرد عليها، أو تعديل كل صور مفتاح قديم."""
    chat = update.effective_chat
    chat_id = chat.id
    reply = update.message.reply_to_message
    args = context.args or []

    async with media_guard(chat_id):
        db = load_media_db(chat_id)
        photos = db.setdefault("photos", {})

        if reply is not None:
            if not args:
                await update.message.reply_text("أرسل الأمر بالشكل: /rename P5")
                return
            new_key = normalize_key_arg(args[0])
            if not new_key:
                await update.message.reply_text("الاسم الجديد غير صحيح. مثال: P5")
                return
            message_id = str(reply.message_id)
            entry = photos.get(message_id)
            if not entry:
                await update.message.reply_text("لم أجد صورة محفوظة مرتبطة بالرسالة التي رددت عليها.")
                return
            old_key = entry.get("key")
            await rename_media_entry(context, chat_id, message_id, entry, new_key)
            save_media_db(chat_id)
            await update.message.reply_text(f"✏️ تم تعديل اسم الصورة من {old_key} إلى {new_key}.")
            return

        if len(args) < 2:
            await update.message.reply_text(
                "طريقة تعديل الاسم:\n"
                "• ردّ على الصورة وأرسل: /rename P5\n"
                "• أو أرسل: /rename P1 P5  (لتعديل كل الصور بالمفتاح P1)"
            )
            return

        old_key = normalize_key_arg(args[0])
        new_key = normalize_key_arg(args[1])
        if not old_key or not new_key:
            await update.message.reply_text("الاسم القديم أو الجديد غير صحيح. مثال: /rename P1 P5")
            return

        matches = [
            (message_id, entry)
            for message_id, entry in photos.items()
            if str(entry.get("key", "")).upper() == old_key
        ]
        if not matches:
            await update.message.reply_text(f"لم أجد صوراً بالمفتاح {old_key}.")
            return

        for message_id, entry in matches:
            await rename_media_entry(context, chat_id, message_id, entry, new_key)

        save_media_db(chat_id)
        await update.message.reply_text(
            f"✏️ تم تعديل اسم {len(matches)} صورة من {old_key} إلى {new_key}."
        )


async def delete_media_list(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    """/dellist - حذف قائمة كاملة (مجلدها وكل صورها) مع طلب تأكيد."""
    chat = update.effective_chat
    chat_id = chat.id
    args = context.args or []

    if not args:
        await update.message.reply_text(
            "أرسل رقم القائمة للحذف، مثال:\n/dellist 2.2 confirm\n"
            "ولحذف كل صور المجموعة:\n/dellist all confirm"
        )
        return

    code = normalize_category_arg(args[0])
    if code.lower() == "all":
        code = "all"
    elif code not in CATEGORIES and code != UNSORTED_CODE:
        await update.message.reply_text(
            "رقم القائمة غير صحيح.\n"
            "الأرقام المتاحة: " + "، ".join(list(CATEGORIES.keys()) + [UNSORTED_CODE])
        )
        return

    if len(args) < 2 or args[1].strip().lower() not in {"confirm", "تاكيد", "تأكيد", "نعم"}:
        await update.message.reply_text(
            f"⚠️ سيتم حذف كل صور القائمة {code} نهائياً.\n"
            f"للتأكيد أرسل: /dellist {code} confirm"
        )
        return

    async with media_guard(chat_id):
        db = load_media_db(chat_id)
        photos = db.setdefault("photos", {})

        if code == "all":
            count = len(photos)
            for entry in list(photos.values()):
                remove_media_file(chat_id, migrate_media_entry(entry))
            photos.clear()
            for category_code in list(CATEGORIES.keys()) + [UNSORTED_CODE]:
                shutil.rmtree(
                    get_chat_dir(chat_id) / category_folder_name(category_code),
                    ignore_errors=True,
                )
            save_media_db(chat_id)
            await update.message.reply_text(f"🗑️ تم حذف جميع صور المجموعة ({count} صورة).")
            return

        deleted = 0
        for message_id, raw_entry in list(photos.items()):
            entry = migrate_media_entry(raw_entry)
            files = dict(entry.get("files", {}))
            if code not in files:
                continue
            remove_media_file(chat_id, entry, category=code)
            files.pop(code, None)
            deleted += 1
            remaining = sorted(files.keys(), key=lambda c: CATEGORY_ORDER.get(c, 999))
            if remaining:
                entry["files"] = files
                entry["categories"] = remaining
                entry["category"] = remaining[0]
                entry["file"] = files.get(remaining[0])
                photos[message_id] = entry
            else:
                photos.pop(message_id, None)

        shutil.rmtree(
            get_chat_dir(chat_id) / category_folder_name(code),
            ignore_errors=True,
        )
        save_media_db(chat_id)
        await update.message.reply_text(f"🗑️ تم حذف القائمة {code} وكل صورها ({deleted} صورة).")


async def media_help(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    """/filehelp - شرح مختصر لقواعد حفظ الصور والأوامر."""
    text = """🗂️ قواعد حفظ الصور في القوائم

أرسل الصورة مع كابشن بهذا الشكل:
P1
بليت

سيتم حفظ الصورة باسم P1 داخل قائمة 2.2.
ويمكن إرسال P2, P3, p1, p2... وكلها تعمل.

الكلمات المفتاحية:
• دير أو دكت → 1.1
• نت (أو النت) → 2.1
• بليت → 2.2
• حفر → 2.5
• عزل → 2.6
• رمز → 2.7
• كيبلات مع H1, H2, H5... → 3.4
• كيبلات مع P1, P2, P3... → 2.8
• كيبلات بدون مفتاح → 2.8
• برغي → 3.1
• مدفونة → 3.2
• مرتفعة → 3.3
• FDT → 4.1 (FDT / FDH) واسم الصورة FDT
• FDH → 4.1 (FDT / FDH) واسم الصورة FDH
• FDT HH → 4.1 (FDT / FDH) واسم الصورة FDT HH
• FDH HH → 4.1 (FDT / FDH) واسم الصورة FDH HH
• 5.1 → 5.1
• 5.2 → 5.2
• 5.3 → 5.3
• 5.4 → 5.4
• 5.5 → 5.5

يمكن كتابة أكثر من كلمة/رقم في نفس الكابشن،
فتُحفظ نفس الصورة في أكثر من قائمة تلقائياً.

كما يمكن كتابة رقم القائمة مباشرة في الكابشن مثل 2.3 أو 2.7 أو 4.6.
ويمكن دمج أكثر من قائمة/كلمة في نفس الكابشن:
P1
بليت
2.2
2.7
فتُحفظ نفس الصورة باسم P1 في القوائم 2.2 و 2.7، إضافة إلى التسميات القديمة.

مثال الكابينة:
FDH HH
كيبلات
فتُحفظ الصورة باسم FDH HH داخل قائمة 4.1 (FDT / FDH).
وFDT أو FDT HH أو FDH أو FDH HH كلها تعمل بنفس الطريقة.

الأوامر:
• /sendfile — إرسال ملف ZIP رئيسي باسم المجموعة (ملف واحد دائماً)
• /sendfile 2.2 — إرسال قائمة محددة فقط
• يمكن تكرار /sendfile في أي وقت: كل مرة يرسل جميع الصور
• لا يقسّم البوت الملف: إذا تجاوز 50MB يضغط نسخة مؤقتة داخل ZIP ليبقى ملفاً واحداً
  المسجلة، بما فيها التي أضفتها بعد الإرسال السابق
• /lists — عرض القوائم وعدد الصور
• /delphoto — حذف صورة بالرد عليها
• /delphoto P1 — حذف كل صور المفتاح P1
• /delphoto 2.2 P1 — حذف P1 من قائمة محددة
• /rename P5 — تعديل اسم الصورة بالرد عليها
• /rename P1 P5 — تعديل كل صور المفتاح P1
• /dellist 2.2 confirm — حذف قائمة كاملة
• /dellist all confirm — حذف كل صور المجموعة
• /diag — عرض حالة الحفظ وعدد الصور وحالة المجلد

التخزين:
• البوت لا يحفظ ملفات الصور على القرص/الاستضافة.
• يحفظ فقط بيانات الصورة (file_id + المفتاح + القائمة) في manifest.json.
• عند /sendfile يتم تنزيل الصور مؤقتاً لبناء ZIP ثم تُحذف فوراً.

الحذف التلقائي:
• كل مجموعة لها عدّاد مستقل يبدأ عند إضافتها أو عند أول صورة.
• بعد 4 ساعات يُمسح سجل تلك المجموعة (MEDIA_CLEANUP_HOURS=4).
• يمكن تغيير المدة أو تعطيلها: MEDIA_CLEANUP_HOURS=0
• للحذف حسب عمر الصورة بدل مسح الكل: MEDIA_CLEANUP_MODE=age

عند تعديل كابشن صورة موجودة يتم تحديث قوائمها تلقائياً (إضافة/حذف/نقل)،
مثلاً من:
P1
بليت
5.1
5.4
إلى:
P1
بليت
حفر
5.2
5.3
فتُزال من 5.1 و5.4 وتُضاف إلى 2.5 و5.2 و5.3 مع بقاء 2.2."""

    await send_text_chunks(update.message, text)


async def on_chat_title_changed(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    """تحديث اسم المجموعة المحفوظ عند تغيير اسم المجموعة في تلجرام."""
    message = update.message
    if not message or not message.chat:
        return
    chat_id = message.chat.id
    new_title = get_chat_title(message.chat)

    try:
        async with media_guard(chat_id, timeout=30):
            db = load_media_db(chat_id)
            db["title"] = new_title
            db["updated_at"] = datetime.now(pytz.timezone("Asia/Baghdad")).isoformat()
            save_media_db(chat_id)
    except MediaLockTimeout:
        logger.warning("تأخر تحديث اسم المجموعة %s بسبب قفل الحفظ", chat_id)
        return

    await message.reply_text(f"✅ تم تحديث اسم ملف المجموعة إلى: {new_title}")


# =====================================================================
# ================== نهاية إضافة إدارة الصور ==========================
# =====================================================================


# دالة update_notes مع تقييد الحجم إلى 1000 ملاحظة
def update_notes(chat_id, caption, message_id):
    logger.debug(f"Updating notes for chat_id: {chat_id}, message_id: {message_id}, caption: {caption}")
    if chat_id not in group_notes:
        group_notes[chat_id] = {}
        group_keys[chat_id] = {"P": set(), "H": set()}

    if len(group_notes[chat_id]) > 100000000000000000000000000000000:
        oldest_key = next(iter(group_notes[chat_id]))
        del group_notes[chat_id][oldest_key]
        group_keys[chat_id][oldest_key[0]].discard(oldest_key)
        logger.debug(f"Removed oldest key {oldest_key} due to size limit")

    special_match = re.match(r'\b([Hh]\d+\s[Cc]\d+)\b', caption)
    if special_match:
        keys = special_match.group(1).upper()
        notes_content = caption

        for old_key in list(group_notes[chat_id]):
            if message_id in group_notes[chat_id][old_key]:
                del group_notes[chat_id][old_key][message_id]
                if not group_notes[chat_id][old_key]:
                    del group_notes[chat_id][old_key]
                    if old_key[0] in group_keys[chat_id]:
                        group_keys[chat_id][old_key[0]].discard(old_key)
                logger.debug(f"Removed message_id {message_id} from old_key {old_key}")

        if keys in group_notes[chat_id]:
            group_notes[chat_id][keys][message_id] = notes_content
        else:
            group_notes[chat_id][keys] = {message_id: notes_content}
        group_keys[chat_id]["H"].add(keys)
        return

    matches = re.findall(r'^(?:[^\n]*?\b([Pp]\d+|[Hh]\d+|[Cc]\d+)\b)', caption)
    keys = " ".join(matches).upper()

    notes_content = caption

    for old_key in list(group_notes[chat_id]):
        if message_id in group_notes[chat_id][old_key]:
            del group_notes[chat_id][old_key][message_id]
            if not group_notes[chat_id][old_key]:
                del group_notes[chat_id][old_key]
                if old_key[0] in group_keys[chat_id]:
                    group_keys[chat_id][old_key[0]].discard(old_key)
            logger.debug(f"Removed message_id {message_id} from old_key {old_key}")

    if keys:
        main_keys = [key for key in keys.split() if not key.startswith('C')]
        c_keys = [key for key in keys.split() if key.startswith('C')]
        c_string = " ".join(c_keys)

        for sub_key in main_keys:
            sub_key = sub_key.strip()
            if sub_key:
                full_key = f"{sub_key} {c_string}".strip()

                if full_key in group_notes[chat_id]:
                    if message_id not in group_notes[chat_id][full_key]:
                        existing_notes = "\n".join(dict.fromkeys(group_notes[chat_id][full_key].values()))
                        notes_content = f"{existing_notes}\n{notes_content}"
                    group_notes[chat_id][full_key][message_id] = notes_content
                else:
                    group_notes[chat_id][full_key] = {message_id: notes_content}

                if sub_key.startswith('H'):
                    group_keys[chat_id]["H"].add(full_key)
                elif sub_key.startswith('P'):
                    group_keys[chat_id]["P"].add(full_key)
    elif notes_content:
        if "NOTES" not in group_notes[chat_id]:
            group_notes[chat_id]["NOTES"] = {}
        group_notes[chat_id]["NOTES"][message_id] = notes_content

async def start(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    logger.debug(f"Start command received for chat_id: {update.message.chat_id}")
    start_group_cleanup_timer(update.message.chat_id)
    await update.message.reply_text('البوت الآن يعمل! أرسل الصور مع التسمية التوضيحية وسأقوم بجمع الملاحظات.')

async def stop(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    chat_id = update.message.chat_id
    logger.debug(f"Stop command received for chat_id: {chat_id}")
    group_notes.pop(chat_id, None)
    group_keys.pop(chat_id, None)
    start_time_data.pop(chat_id, None)
    chat_data.pop(chat_id, None)
    sorted_notes.pop(chat_id, None)
    await update.message.reply_text('تم إيقاف البوت لهذه المجموعة وإعادة تعيين الملاحظات.')

async def reset(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    chat_id = update.message.chat_id
    logger.debug(f"Reset command received for chat_id: {chat_id}")
    group_notes[chat_id] = {}
    group_keys[chat_id] = {"P": set(), "H": set()}
    sorted_notes[chat_id] = {"P": {}, "H": {}}
    start_time_data.pop(chat_id, None)
    chat_data.pop(chat_id, None)
    await update.message.reply_text('تم إعادة تعيين الملاحظات إلى الصفر.')

async def collect_photos(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    message = update.message or update.edited_message
    if not message or not message.photo:
        logger.debug(f"No photo found in message for chat_id: {message.chat_id if message else 'unknown'}")
        return

    chat_id = message.chat_id
    text = message.caption if message.caption else ""
    logger.debug(f"Photo received in chat_id: {chat_id}, caption: {text}")

    # حفظ الصورة في قوائم الصور (يعمل مع الرسائل الجديدة والمعدلة)
    if text.strip():
        try:
            await save_media_photo(context, message)
        except Exception:
            logger.exception("خطأ أثناء حفظ الصورة في قوائم الصور")

    if text and not any(word in text for word in ignore_words):
        ignore_patterns = [
            r'\b\d+l\b',
            r'\b\d+L\b',
            r'\b\d+D\b',
            r'\b\d+d\b',
            r'\b\d+\*\d+\b',
            r'\b\d+x\d+\b'
        ]

        for pattern in ignore_patterns:
            text = re.sub(pattern, '', text)

        lines = text.splitlines()
        filtered_lines = [line for line in lines if line.strip()]
        if filtered_lines:
            update_notes(chat_id, "\n".join(filtered_lines), message.message_id)
            logger.debug(f"Notes updated for chat_id: {chat_id}, message_id: {message.message_id}")

            # معالجة الملاحظات لفرزها تحت P و H
            if chat_id not in sorted_notes:
                sorted_notes[chat_id] = {"P": {}, "H": {}}

            # إزالة الملاحظات القديمة المرتبطة بـ message_id
            for key_type in ["P", "H"]:
                for note in list(sorted_notes[chat_id][key_type]):
                    for key_id in list(sorted_notes[chat_id][key_type][note]):
                        if message.message_id in sorted_notes[chat_id][key_type][note][key_id]:
                            sorted_notes[chat_id][key_type][note][key_id].discard(message.message_id)
                            if not sorted_notes[chat_id][key_type][note][key_id]:
                                del sorted_notes[chat_id][key_type][note][key_id]
                            if not sorted_notes[chat_id][key_type][note]:
                                del sorted_notes[chat_id][key_type][note]

            current_key = None
            current_type = None
            for line in filtered_lines:
                line = line.strip()
                if re.match(r'^[Pp]\d+$', line, re.IGNORECASE):
                    current_key = int(re.search(r'\d+', line).group())
                    current_type = "P"
                elif re.match(r'^[Hh]\d+$', line, re.IGNORECASE):
                    current_key = int(re.search(r'\d+', line).group())
                    current_type = "H"
                elif current_type and line:
                    if line not in sorted_notes[chat_id][current_type]:
                        sorted_notes[chat_id][current_type][line] = {}
                    if current_key not in sorted_notes[chat_id][current_type][line]:
                        sorted_notes[chat_id][current_type][line][current_key] = set()
                    sorted_notes[chat_id][current_type][line][current_key].add(message.message_id)
        
        if chat_id not in start_time_data:
            start_time_data[chat_id] = message.date.astimezone(pytz.timezone('Asia/Baghdad'))
            logger.debug(f"Set start_time for chat_id: {chat_id}")

async def auto_clear(chat_id, context):
    logger.debug(f"Auto-clear triggered for chat_id: {chat_id}")
    await asyncio.sleep(16 * 60 * 60)  # الانتظار لمدة 16 ساعة
    if chat_id in group_notes:
        group_notes[chat_id] = {}
        group_keys[chat_id] = {"P": set(), "H": set()}
        start_time_data.pop(chat_id, None)
        sorted_notes[chat_id] = {"P": {}, "H": {}}
        logger.debug(f"Cleared group_notes, group_keys, and sorted_notes for chat_id: {chat_id}")
    if chat_id in chat_data:
        chat_data[chat_id] = {
            'hh_data': {},
            'p_data': {},
            'last_update': None,
            'used_hh_ids': set(),
            'used_closures': set(),
            'used_p_ids': set()
        }
        logger.debug(f"Cleared chat_data for chat_id: {chat_id}")

async def send_totals(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    chat_id = update.message.chat_id
    logger.debug(f"Send totals command received for chat_id: {chat_id}")
    group_name = update.message.chat.title if update.message.chat.title else "اسم المجموعة غير معروف"

    if chat_id not in group_keys:
        logger.debug(f"No group_keys found for chat_id: {chat_id}")
        await update.message.reply_text('لا توجد إحصائيات لهذه المجموعة.')
        return

    p_keys = sorted(group_keys[chat_id]["P"], key=lambda k: int(re.search(r'\d+', k).group()))
    h_keys = sorted(group_keys[chat_id]["H"], key=lambda k: int(re.search(r'\d+', k).group()))

    count_p = len(p_keys)
    count_h = len(h_keys)

    total_message = f"إحصائيات المجموعة: {group_name}\n\nالإجمالي:\nP: {count_p}\n" + "\n".join(p_keys) + f"\n\nH: {count_h}\n" + "\n".join(h_keys)
    await update.message.reply_text(total_message)

    context.application.create_task(auto_clear(chat_id, context))

async def send_notes(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    chat_id = update.message.chat_id
    logger.debug(f"Send notes command received for chat_id: {chat_id}")
    group_name = update.message.chat.title if update.message.chat.title else "اسم المجموعة غير معروف"

    if chat_id not in group_notes or not group_notes[chat_id]:
        logger.debug(f"No notes found for chat_id: {chat_id}")
        await update.message.reply_text('لا توجد ملاحظات لإرسالها.')
        return

    if chat_id in start_time_data:
        start_time = start_time_data[chat_id]
        current_time = datetime.now(pytz.timezone('Asia/Baghdad'))
        formatted_time = f"From - {start_time.strftime('%Y-%m-%d (%I:%M %p)')} \nTo      - {current_time.strftime('%Y-%m-%d (%I:%M %p')}"
    else:
        formatted_time = "N/A"

    header = f"ملاحظات المجموعة: {group_name}\n\nمجموع الوقت المستغرق:\n{formatted_time}\n\n"

    blocks = []

    for key_type in ["P", "H"]:
        keys = sorted(group_keys[chat_id][key_type], key=lambda k: int(re.search(r'\d+', k).group()))

        for key in keys:
            if key in group_notes[chat_id]:
                notes_content = "\n".join(dict.fromkeys(group_notes[chat_id][key].values()))
                unique_notes = "\n".join(line for line in dict.fromkeys(notes_content.splitlines()) if line.strip().upper() != key.upper())

                if re.search(r'\b(clear|c)\b', unique_notes, re.IGNORECASE):
                    continue

                if unique_notes.strip():
                    block = f"{key}:\n{unique_notes}\n\n"
                    blocks.append(block)

    if "NOTES" in group_notes[chat_id]:
        all_notes = [note for note in dict.fromkeys(group_notes[chat_id]["NOTES"].values()) if isinstance(note, str) and not re.search(r'\b(clear|c)\b', note, re.IGNORECASE)]
        if all_notes:
            unique_general_notes = "\n".join(dict.fromkeys(all_notes))
            block = "ملاحظات عامة:\n" + unique_general_notes + "\n"
            blocks.append(block)

    if not blocks:
        await update.message.reply_text('لا توجد ملاحظات لإرسالها.')
        return

    notes_content = ''.join(blocks)
    full_message = header + notes_content

    max_length = 4096
    if len(full_message) <= max_length:
        await update.message.reply_text(full_message)
    else:
        messages = []
        current_message = header
        for block in blocks:
            if len(current_message) + len(block) > max_length:
                messages.append(current_message)
                current_message = ""
            current_message += block
        if current_message:
            messages.append(current_message)

        for msg in messages:
            await update.message.reply_text(msg)

    context.application.create_task(auto_clear(chat_id, context))

# دالة فرز الملاحظات مع العنوان المطلوب
async def sort_note(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    chat_id = update.message.chat_id
    logger.debug(f"Sort note command received for chat_id: {chat_id}")
    group_name = update.message.chat.title if update.message.chat.title else "اسم المجموعة غير معروف"

    if chat_id not in sorted_notes or not (sorted_notes[chat_id]["P"] or sorted_notes[chat_id]["H"]):
        logger.debug(f"No sorted notes found for chat_id: {chat_id}")
        await update.message.reply_text('لا توجد ملاحظات لفرزها.')
        return

    if chat_id in start_time_data:
        start_time = start_time_data[chat_id]
        current_time = datetime.now(pytz.timezone('Asia/Baghdad'))
        formatted_time = f"From - {start_time.strftime('%Y-%m-%d (%I:%M %p)')} \nTo      - {current_time.strftime('%Y-%m-%d (%I:%M %p')}"
    else:
        formatted_time = "N/A"

    header = f"ملاحظات المجموعة المفرزة: {group_name}\n\nمجموع الوقت المستغرق:\n{formatted_time}\n\n"

    blocks = []

    for key_type in ["P", "H"]:
        block = f"{'ملاحظات الأعمدة Poles' if key_type == 'P' else 'هاندهولات HandHoles'}:\n\n"
        notes_data_text = []
        notes_data_numeric = []
        for note, keys in sorted_notes[chat_id][key_type].items():
            key_list = sorted(keys.keys())
            count = len(key_list)
            key_str = ",".join(str(k) for k in key_list)
            if re.match(r'^\d+\.\d+$', note):
                try:
                    numeric_value = float(note)
                    notes_data_numeric.append((note, key_str, count, numeric_value))
                except ValueError:
                    notes_data_text.append((note, key_str, count))
            else:
                notes_data_text.append((note, key_str, count))
        
        notes_data_text.sort(key=lambda x: (-x[2], x[0]))
        notes_data_numeric.sort(key=lambda x: (-x[2], x[3]))
        
        for note, key_str, count in notes_data_text:
            block += f"{note}\n{key_type}({key_str})\n{count} مرات\n\n"
        for note, key_str, count, _ in notes_data_numeric:
            block += f"{note}\n{key_type}({key_str})\n{count} مرات\n\n"
        
        if notes_data_text or notes_data_numeric:
            blocks.append(block)

    if not blocks:
        await update.message.reply_text('لا توجد ملاحظات لفرزها.')
        return

    full_message = header + "".join(blocks)

    max_length = 4096
    if len(full_message) <= max_length:
        await update.message.reply_text(full_message)
    else:
        messages = []
        current_message = header
        for block in blocks:
            if len(current_message) + len(block) > max_length:
                messages.append(current_message)
                current_message = ""
            current_message += block
        if current_message:
            messages.append(current_message)

        for msg in messages:
            await update.message.reply_text(msg)

    context.application.create_task(auto_clear(chat_id, context))

async def welcome_message(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    logger.debug(f"Welcome message triggered for chat_id: {update.message.chat_id}")
    for new_member in update.message.new_chat_members:
        if new_member.id == context.bot.id:
            group_name = update.message.chat.title if update.message.chat.title else "اسم المجموعة غير معروف"
            group_id = update.message.chat_id
            # يبدأ العدّاد بمجرد إضافة البوت إلى المجموعة
            start_group_cleanup_timer(group_id)
            added_by = update.message.from_user
            added_by_name = added_by.username if added_by.username else f"{added_by.first_name} {added_by.last_name or ''}".strip() or "مجهول"
            added_by_id = added_by.id
            added_by_phone = ""

            try:
                logger.debug(f"Sending notification to YOUR_USER_ID: {YOUR_USER_ID}")
                await context.bot.send_message(
                    chat_id=YOUR_USER_ID,
                    text=f"تم إضافة البوت إلى مجموعة جديدة:\nاسم المجموعة: {group_name}\nمعرف المجموعة: {group_id}\nأُضيف بواسطة: {added_by_name} (ID: {added_by_id})\nرقم الهاتف: {added_by_phone if added_by_phone else 'غير متاح'}"
                )
            except Exception as e:
                logger.error(f"Error sending welcome notification: {str(e)}")
            
            welcome_text = """مرحباً انا @FTTHQCBOT  وظيفتي هي مساعدتكم في جمع الملاحظات، متابعة الإحصائيات، وإدارة بيانات HandHoles و Poles بسهولة. يجب إضافة البوت قبل البدء بعملية إرسال الصور أو النصوص.

📌 فوائد البوت:
- جمع الملاحظات المرسلة مع الصور.
- حساب الإحصائيات المتعلقة بالمجموعة.
- إدارة الملاحظات وتنظيمها بشكل تلقائي.
- عمل ملف شيت اكسل HandHoles و Poles  بنائاً على رسائل المرسلة بدون صور.
- حفظ صور القوائم وتنظيمها حسب الكلمات المفتاحية وإرسالها كملف باسم المجموعة.

⚙️ أوامر البوت:
- /start - تفعيل البوت.
- /stop - إيقاف البوت وإعادة تعيين الملاحظات.
- /clear - إعادة تعيين جميع الملاحظات.
- /total - عرض الإحصائيات.
- /sendnote - إرسال جميع الملاحظات.
- /sortnote - فرز الملاحظات حسب Poles و HandHoles.
- /exportHH - تصدير بيانات HandHoles إلى Excel.
- /exportP - تصدير بيانات Poles إلى Excel.
- /sendfile - إرسال ملف صور القوائم (ZIP) باسم المجموعة، ملف واحد دائماً.
- /sendfile 2.2 - إرسال قائمة محددة فقط.
- يمكن تكرار /sendfile: كل مرة يضم جميع الصور المسجلة والجديدة.
- إذا زاد الملف عن حد تلجرام يضغط البوت نسخة مؤقتة ليبقى ملفاً واحداً.
- البوت لا يحفظ ملفات الصور على الاستضافة؛ يحفظ فقط file_id وينزّلها مؤقتاً عند /sendfile.
- /lists - عرض قوائم الصور وعددها.
- /delphoto - حذف صورة بالرد عليها.
- /rename - تعديل اسم صورة.
- /dellist - حذف قائمة كاملة.
- /diag - معلومات تشخيص حفظ الصور.
- /filehelp - شرح كلمات حفظ الصور.

🚀 كيفية الاستخدام:
1. أرسل صورة مع تسمية توضيحية (Caption) تحتوي على الملاحظات.
2. أرسل رسائل نصية تحتوي على بيانات HandHoles أو Poles بالتنسيق المحدد.
3. استخدم الأوامر المذكورة أعلاه لإدارة الملاحظات، الإحصائيات، وبيانات HandHoles و Poles.

🖼️ حفظ الصور في القوائم:
أرسل الصورة مع كابشن مثل:
P1
بليت
فتُحفظ الصورة باسم P1 في قائمة 2.2.
ويمكن وضع أكثر من كلمة/رقم في نفس الكابشن:
P1
بليت
5.1
5.4
فتُحفظ نفس الصورة باسم P1 في القوائم 2.2 و 5.1 و 5.4.
وإذا عدّلت الكابشن إلى:
P1
بليت
حفر
5.2
5.3
سيتم تحديث القوائم تلقائياً (إضافة/حذف/نقل) حسب الكابشن الجديد.
لا يهم أن يكون الحرف كبيراً أو صغيراً: p1 أو P1.
ملاحظة: لا يتم حفظ ملفات الصور على الاستضافة؛ يُحفظ فقط file_id وتُجهّز الصور مؤقتاً عند /sendfile.

4. سيتم مسح الملاحظات وبيانات HandHoles و Poles تلقائيًا بعد مرور 16 ساعة.

ملاحظة هامة‼️‼️
التنسيق المطلوب لعمل شيت اكسل خاص ب HandHoles ارسل كلاتي مثلاً
بنسبة الى كلوجر
H1 C1
48F1 in out
6l
25

36F6 out
8l
28

24F3 pass
8l
27

بنسبة الى باس ثرو
H2
24F1
7l
25

36F6
8l
25

بنسبة الى FDH HH, FDT HH
FDH HH
48F1 
7l
25

48F2
8l
25

48F3
7l
29

التنسيق المطلوب لعمل شيت اكسل خاص ب Poles ارسل كلاتي مثلاً
P1
36F6
6l
26

بعد انتهاء من ارسال جميع البيانات الخاصة ب HandHoles و Poles
فقط ارسل امر /exportHH للهاندهول و /exportP للأعمدة
ملاحظة‼️‼️
لا يهم ان كانت حروف صغيرة او كبيرة

Powered by @SajadFTTH ⚠️
"""
            await update.message.reply_text(welcome_text)

def calculate_loop_length(diameter_cm, loops):
    logger.debug(f"Calculating loop length with diameter: {diameter_cm}, loops: {loops}")
    return (diameter_cm * loops * 3.14) / 100

async def handle_message(update: Update, context):
    message = update.message or update.edited_message
    if not message or not message.text:
        logger.debug(f"No text found in message for chat_id: {message.chat_id}")
        return

    chat_id = message.chat.id
    message_id = message.message_id
    message_text = message.text.strip()
    chat_title = message.chat.title or "test"
    update_time = message.date
    logger.debug(f"Handling message in chat_id: {chat_id}, message_id: {message_id}, text: {message_text}")

    if 'f' not in message_text.lower():
        logger.debug("No 'f' in message, ignoring as notes list")
        return

    lines = [line.strip() for line in message_text.split('\n') if line.strip()]
    if not lines:
        return

    first_line = lines[0]
    if not re.match(r'^(h|H)\d+(?:\s+(c|C)\d+)?$|^(FDH|FDT)\s+HH$|^(p|P)\d+$', first_line, re.IGNORECASE):
        logger.debug(f"Invalid format for first line: {first_line}")
        return

    if chat_id not in chat_data:
        chat_data[chat_id] = {
            'hh_data': {},
            'p_data': {},
            'last_update': None,
            'used_hh_ids': set(),
            'used_closures': set(),
            'used_p_ids': set()
        }
        logger.debug(f"Initialized chat_data for chat_id: {chat_id}")

    chat_data[chat_id]['last_update'] = update_time

    is_update = update.edited_message is not None
    old_hh = None
    old_closure = None
    old_p = None
    old_type = None
    if is_update:
        if message_id in chat_data[chat_id]['hh_data']:
            old_type = 'hh'
            old_data = chat_data[chat_id]['hh_data'][message_id][0]
            old_hh = old_data['H.H ID']
            old_closure = old_data['NO.OF CLOSURE']
            del chat_data[chat_id]['hh_data'][message_id]
            chat_data[chat_id]['used_hh_ids'].discard(old_hh)
            if old_closure:
                chat_data[chat_id]['used_closures'].discard(old_closure)
        elif message_id in chat_data[chat_id]['p_data']:
            old_type = 'p'
            old_data = chat_data[chat_id]['p_data'][message_id][0]
            old_p = old_data['P ID']
            del chat_data[chat_id]['p_data'][message_id]
            chat_data[chat_id]['used_p_ids'].discard(old_p)

    current_hh = None
    current_closure = None
    current_p = None
    line_index = -1
    temp_data = []
    has_error = False
    data_type = None

    for i, line in enumerate(lines):
        line_index = i
        line = line.strip()

        if re.match(r'^(h|H)\d+(?:\s+(c|C)\d+)?$|^(FDH|FDT)\s+HH$', line, re.IGNORECASE):
            data_type = 'hh'
            parts = line.split()
            if len(parts) == 2 and (parts[0].lower().startswith('h') and parts[1].lower().startswith('c')):
                current_hh = parts[0].upper()
                current_closure = parts[1].upper()
                if current_hh in chat_data[chat_id]['used_hh_ids']:
                    await message.reply_text(f"H.H ID '{current_hh}' تم ذكره سابقًا.")
                    has_error = True
                if current_closure in chat_data[chat_id]['used_closures']:
                    await message.reply_text(f"NO.OF CLOSURE '{current_closure}' تم ذكره سابقًا.")
                    has_error = True
            elif len(parts) == 2 and parts[0].lower() in ['fdh', 'fdt'] and parts[1].lower() == 'hh':
                current_hh = f"{parts[0].upper()} HH"
                current_closure = None
                if current_hh in chat_data[chat_id]['used_hh_ids']:
                    await message.reply_text(f"H.H ID '{current_hh}' تم ذكره سابقًا.")
                    has_error = True
            elif parts[0].lower().startswith('h') and len(parts) == 1:
                current_hh = parts[0].upper()
                current_closure = None
                if current_hh in chat_data[chat_id]['used_hh_ids']:
                    await message.reply_text(f"H.H ID '{current_hh}' تم ذكره سابقًا.")
                    has_error = True
            continue
        elif re.match(r'^(p|P)\d+$', line, re.IGNORECASE):
            data_type = 'p'
            current_p = line.upper()
            if current_p in chat_data[chat_id]['used_p_ids']:
                await message.reply_text(f"P ID '{current_p}' تم ذكره سابقًا.")
                has_error = True
            continue
        elif line.startswith(('h', 'H', 'FDH', 'FDT', 'p', 'P')) and not has_error:
            await message.reply_text("تنسيق ID غير صحيح. يجب أن يكون على شكل H[رقم] [C[رقم] اختياري] أو FDH HH أو FDT HH أو P[رقم].")
            has_error = True
            continue

        if 'f' in line.lower() and not has_error:
            try:
                line_lower = line.lower()
                cable_type_match = re.match(r'^\d+', line_lower)
                if not cable_type_match:
                    raise ValueError("تنسيق Cable Type غير صحيح. يجب أن يبدأ بأرقام متبوعة بـ 'f'.")
                cable_type = cable_type_match.group(0)

                fiber_parts = line_lower.split('f')
                fiber = 'F' + ''.join(filter(str.isdigit, fiber_parts[1].split()[0])) if len(fiber_parts) > 1 else 'F1'

                if data_type == 'hh':
                    status_list = ['PASS']
                    if current_hh and current_hh.lower() in ['fdh hh', 'fdt hh']:
                        status_list = ['OUT']
                    elif any(x in line_lower for x in ['in', 'out', 'pass']):
                        if 'in out' in line_lower:
                            status_list = ['IN', 'OUT']
                        elif 'in' in line_lower:
                            status_list = ['IN']
                        elif 'out' in line_lower:
                            status_list = ['OUT']
                        elif 'pass' in line_lower:
                            status_list = ['PASS']
                    if not current_hh:
                        current_hh = 'H2'
                        status_list = ['PASS']
                else:
                    if not current_p:
                        await message.reply_text("لم يتم تحديد P ID قبل البيانات.")
                        has_error = True
                        continue
                    status_list = []

                loops = 0
                diameter = 0
                if line_index + 1 < len(lines):
                    next_line = lines[line_index + 1].strip()
                    if next_line.lower().endswith('l'):
                        loops = int(''.join(filter(str.isdigit, next_line)))
                        if line_index + 2 < len(lines):
                            diameter_line = lines[line_index + 2].strip()
                            if diameter_line.isdigit():
                                diameter = int(diameter_line)
                            else:
                                raise ValueError("قطر الكابل يجب أن يكون رقمًا صحيحًا.")
                    else:
                        raise ValueError("عدد الحلقات يجب أن ينتهي بـ 'l'.")
                else:
                    raise ValueError("بيانات غير كاملة: يجب توفير عدد الحلقات وقطر الكابل.")

                loop_length = calculate_loop_length(diameter, loops)

                if data_type == 'hh':
                    for status in status_list:
                        data_entry = {
                            'H.H ID': current_hh,
                            'NO.OF CLOSURE': current_closure,
                            'Cable Type': cable_type,
                            'NO.OF (F)': fiber,
                            'IN/OUT /PASS': status,
                            'Cable Loop Diameter (cm)': diameter,
                            'No. of loops': loops,
                            'Actual cable loop length (m)': loop_length,
                            'message_id': message_id
                        }
                        temp_data.append(data_entry)
                elif data_type == 'p':
                    data_entry = {
                        'P ID': current_p,
                        'Cable Type': cable_type,
                        'NO.OF (F)': fiber,
                        'Cable Loop Diameter (cm)': diameter,
                        'No. of loops': loops,
                        'Actual cable loop length (m)': loop_length,
                        'message_id': message_id
                    }
                    temp_data.append(data_entry)
            except (ValueError, IndexError) as e:
                await message.reply_text(f"خطأ في تنسيق البيانات: {str(e)}. الرجاء التحقق من البيانات وتعديلها.")
                has_error = True
                continue

    if temp_data and not has_error:
        try:
            if data_type == 'hh':
                chat_data[chat_id]['hh_data'][message_id] = temp_data
                chat_data[chat_id]['used_hh_ids'].add(current_hh)
                if current_closure:
                    chat_data[chat_id]['used_closures'].add(current_closure)
            elif data_type == 'p':
                chat_data[chat_id]['p_data'][message_id] = temp_data
                chat_data[chat_id]['used_p_ids'].add(current_p)
            logger.info(f"{'Updated' if is_update else 'Added'} data with message_id: {message_id}")
        except Exception as e:
            logger.error(f"Error processing data for message_id {message_id}: {str(e)}")
            await message.reply_text("حدث خطأ داخلي أثناء معالجة البيانات، حاول مرة أخرى لاحقًا.")
    elif is_update and has_error:
        pass
    elif has_error:
        await message.reply_text("تم تجاهل الإدخال بسبب أخطاء في التنسيق أو تكرار القيم. استخدم /exportHH أو /exportP لتصدير البيانات الصحيحة السابقة إذا وجدت.")

async def export_excel(update: Update, context, data_type='hh'):
    chat_id = update.effective_chat.id
    logger.debug(f"Export Excel triggered for chat_id: {chat_id}, data_type: {data_type}")
    data_key = 'hh_data' if data_type == 'hh' else 'p_data'
    if chat_id not in chat_data or not any(chat_data[chat_id][data_key].values()):
        logger.debug(f"No data found for {data_type} in chat_id: {chat_id}")
        await update.message.reply_text(f"لا توجد بيانات {'HH' if data_type == 'hh' else 'P'} للتصدير. من فضلك أرسل البيانات أولاً.")
        return

    chat_title = update.effective_chat.title or "test"
    all_data = []

    for message_id in chat_data[chat_id][data_key]:
        all_data.extend(chat_data[chat_id][data_key][message_id])

    df = pd.DataFrame(all_data)

    if data_type == 'hh':
        df['sort_key'] = df['H.H ID'].apply(
            lambda x: (
                0 if x.lower() in ['fdh hh', 'fdt hh'] else 1,
                int(re.search(r'\d+', x).group(0)) if re.search(r'\d+', x) else 0
            )
        )
        df_sorted = df.sort_values(by='sort_key').drop(columns=['sort_key', 'message_id'])
    else:
        df['sort_key'] = df['P ID'].apply(
            lambda x: int(re.search(r'\d+', x).group(0)) if re.search(r'\d+', x) else 0
        )
        df_sorted = df.sort_values(by='sort_key').drop(columns=['sort_key', 'message_id'])

    wb = Workbook()
    ws = wb.active

    columns_count = 8 if data_type == 'hh' else 6
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=columns_count)
    header_cell = ws.cell(row=1, column=1, value=chat_title.upper())
    header_cell.fill = PatternFill(start_color="70AD47", end_color="70AD47", fill_type="solid")
    header_cell.alignment = Alignment(horizontal='center', vertical='center')

    if data_type == 'hh':
        headers = ['H.H ID', 'NO.OF CLOSURE', 'Cable Type', 'NO.OF (F)', 'IN/OUT /PASS', 
                   'Cable Loop Diameter (cm)', 'No. of loops', 'Actual cable loop length (m)']
    else:
        headers = ['P ID', 'Cable Type', 'NO.OF (F)', 
                   'Cable Loop Diameter (cm)', 'No. of loops', 'Actual cable loop length (m)']

    for col, header in enumerate(headers, 1):
        cell = ws.cell(row=2, column=col, value=header)
        cell.fill = PatternFill(
            start_color="FFC000" if col <= (5 if data_type == 'hh' else 3) else "8EAADB",
            end_color="FFC000" if col <= (5 if data_type == 'hh' else 3) else "8EAADB",
            fill_type="solid"
        )

    previous_hh_id = None
    previous_closure = None

    for row_idx, row in enumerate(df_sorted.itertuples(index=False), start=3):
        for col_idx, value in enumerate(row, 1):
            if data_type == 'hh':
                if col_idx == 1:
                    if value == previous_hh_id:
                        value = None
                    else:
                        previous_hh_id = value
                elif col_idx == 2:
                    if value == previous_closure:
                        value = None
                    else:
                        previous_closure = value
            else:
                if col_idx == 1:
                    if value == previous_hh_id:
                        value = None
                    else:
                        previous_hh_id = value
            cell = ws.cell(row=row_idx, column=col_idx, value=value)
            if col_idx == columns_count:
                cell.fill = PatternFill(start_color="70AD47", end_color="70AD47", fill_type="solid")

    for col_idx in range(1, columns_count + 1):
        max_length = 0
        column = chr(64 + col_idx)
        for cell in ws[column]:
            try:
                if cell.value:
                    max_length = max(max_length, len(str(cell.value)))
            except AttributeError:
                pass
        adjusted_width = max_length + 5
        ws.column_dimensions[column].width = adjusted_width

    output = BytesIO()
    wb.save(output)
    output.seek(0)

    excel_filename = (f"{chat_title} - (Holes) LM Loop length sheet.xlsx" if data_type == 'hh' 
                      else f"{chat_title} - (Poles) LM Loop length sheet.xlsx")
    
    try:
        await context.bot.send_document(
            chat_id=chat_id,
            document=output,
            filename=excel_filename
        )
        if data_type == 'hh':
            await update.message.reply_text("تم تصدير ملف Excel لـ HandHoles.")
        else:
            await update.message.reply_text("تم تصدير ملف Excel لـ Poles.")
    except Exception as e:
        logger.error(f"Error sending Excel file: {str(e)}")
        await update.message.reply_text("حدث خطأ أثناء تصدير الملف، حاول مرة أخرى لاحقًا.")

async def export_hh(update: Update, context):
    await export_excel(update, context, data_type='hh')

async def export_p(update: Update, context):
    await export_excel(update, context, data_type='p')

async def notify_usage(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    """إشعار بسيط عن استخدام البوت، لا يجب أن يمنع تنفيذ أي أمر."""
    try:
        message = update.effective_message or update.message
        if message is None:
            return
        chat = update.effective_chat or message.chat
        group_name = get_chat_title(chat)
        group_id = chat.id if chat else message.chat_id
        user = message.from_user
        if user is None:
            username = "مجهول"
            user_id = "-"
        else:
            username = user.username or user.first_name or "مجهول"
            user_id = user.id
        logger.debug(f"Command used by {username} (ID: {user_id}) in chat_id: {group_id}")

        await context.bot.send_message(
            chat_id=YOUR_USER_ID,
            text=f"تم استخدام البوت في المجموعة:\nاسم المجموعة: {group_name}\nمعرف المجموعة: {group_id}\nالمستخدم: {username} (ID: {user_id})\nرقم الهاتف: غير متاح"
        )
    except Exception:
        logger.exception("تعذر إرسال إشعار الاستخدام")


async def reply_safe(update: Update, text: str) -> None:
    """إرسال رد بأمان حتى لو كان التحديث ناقصاً."""
    try:
        message = update.effective_message or getattr(update, "message", None)
        if message is not None:
            await message.reply_text(text)
    except Exception:
        logger.exception("تعذر إرسال الرد")


async def file_diag(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    """/diag - معلومات تساعد في تشخيص مشاكل الحفظ و /sendfile."""
    message = update.effective_message or update.message
    chat = update.effective_chat
    if message is None or chat is None:
        return

    chat_id = chat.id
    title = get_chat_title(chat)
    chat_dir = get_chat_dir(chat_id)

    try:
        lock = get_media_lock(chat_id)
        lock_state = "محجوز (توجد عملية حفظ جارية)" if lock.locked() else "حر"
    except Exception:
        lock_state = "غير معروف"

    if MEDIA_CLEANUP_HOURS > 0:
        cleanup_state = f"{MEDIA_CLEANUP_MODE} كل {MEDIA_CLEANUP_HOURS:g} ساعة"
    else:
        cleanup_state = "معطل"

    lines = [
        "🔧 معلومات التشخيص",
        f"معرف المجموعة: {chat_id}",
        f"اسم المجموعة: {title}",
        f"مجلد البيانات: {MEDIA_DIR}",
        f"مجلد هذه المجموعة: {chat_dir}",
        f"حالة قفل الحفظ: {lock_state}",
        f"وضع التخزين: file_id فقط (بدون حفظ ملفات الصور على القرص)",
        f"الحذف التلقائي للسجل: {cleanup_state}",
    ]

    if MEDIA_CLEANUP_MODE == "all" and MEDIA_CLEANUP_HOURS > 0:
        due = get_group_cleanup_due(chat_id)
        if due is None:
            lines.append("موعد حذف سجل هذه المجموعة: لم يبدأ بعد")
        else:
            remaining = (due - datetime.now(pytz.timezone("Asia/Baghdad"))).total_seconds()
            if remaining > 0:
                hours_left = int(remaining // 3600)
                minutes_left = int((remaining % 3600) // 60)
                lines.append(
                    f"موعد حذف سجل هذه المجموعة: بعد {hours_left} ساعة و{minutes_left} دقيقة"
                )
            else:
                lines.append("موعد حذف سجل هذه المجموعة: حان الآن (ينفذ في الدورة القادمة)")

    try:
        db = load_media_db(chat_id)
        photos = db.get("photos", {}) if isinstance(db, dict) else {}
        lines.append(f"عدد الصور المسجلة: {len(photos)}")

        files = 0
        total = 0
        if chat_dir.is_dir():
            for path in chat_dir.rglob("*"):
                if path.is_file() and path.suffix.lower() in (".jpg", ".jpeg", ".png", ".webp"):
                    files += 1
                    try:
                        total += path.stat().st_size
                    except OSError:
                        pass
        lines.append(f"ملفات صور متبقية على القرص (توافق قديم): {files}")
        lines.append(f"حجم ملفات الصور المتبقية: {total / 1024 / 1024:.1f} MB")
        manifest = chat_dir / "manifest.json"
        lines.append(f"ملف السجل: {'موجود' if manifest.is_file() else 'غير موجود'}")

        try:
            chat_dir.mkdir(parents=True, exist_ok=True)
            test_path = chat_dir / ".write-test"
            test_path.write_bytes(b"x")
            test_path.unlink()
            lines.append("الكتابة على مجلد البيانات: تعمل")
        except OSError as exc:
            lines.append(f"الكتابة على مجلد البيانات: فاشلة ({exc})")
    except Exception as exc:
        lines.append(f"خطأ أثناء القراءة: {exc}")

    await reply_safe(update, "\n".join(lines))


def wrap_command_handler(handler):
    async def wrapped(update: Update, context: ContextTypes.DEFAULT_TYPE):
        try:
            await notify_usage(update, context)
        except Exception:
            logger.exception("تعذر إرسال إشعار الاستخدام")

        try:
            await handler(update, context)
        except MediaLockTimeout:
            logger.error("انتهت مهلة قفل الصور أثناء تنفيذ الأمر")
            await reply_safe(
                update,
                "⚠️ البوت مشغول بعملية صور أخرى. انتظر قليلاً ثم أعد المحاولة.",
            )
        except Exception as exc:
            logger.exception("خطأ غير متوقع أثناء تنفيذ الأمر")
            await reply_safe(update, f"❌ حدث خطأ غير متوقع: {exc}")

    return wrapped

def build_application(token):
    """إنشاء التطبيق مع دعم البروكسي ومهل شبكة أطول."""
    builder = ApplicationBuilder().token(token)
    try:
        from telegram.request import HTTPXRequest

        proxy = (
            os.getenv("TELEGRAM_PROXY")
            or os.getenv("HTTPS_PROXY")
            or os.getenv("HTTP_PROXY")
        )
        connect_timeout = float(os.getenv("TELEGRAM_CONNECT_TIMEOUT", "30"))
        read_timeout = float(os.getenv("TELEGRAM_READ_TIMEOUT", "60"))
        write_timeout = float(os.getenv("TELEGRAM_WRITE_TIMEOUT", "120"))

        def make_request(polling=False):
            kwargs = {
                "connect_timeout": connect_timeout,
                "read_timeout": read_timeout,
                "write_timeout": write_timeout,
            }
            if proxy:
                kwargs["proxy"] = proxy
            # توافق مع إصدارات PTB المختلفة
            accepted = set(inspect.signature(HTTPXRequest).parameters)
            clean = {key: value for key, value in kwargs.items() if key in accepted}
            if proxy and "proxy" in kwargs and "proxy" not in accepted:
                if "proxy_url" in accepted:
                    clean["proxy_url"] = proxy
            return HTTPXRequest(**clean)

        builder = builder.request(make_request())
        if hasattr(builder, "get_updates_request"):
            builder = builder.get_updates_request(make_request(polling=True))
        if proxy:
            logger.info("تم ضبط البروكسي من متغير البيئة TELEGRAM_PROXY/HTTPS_PROXY")
    except Exception:
        logger.exception("تعذر ضبط إعدادات الشبكة، سيتم استخدام الإعدادات الافتراضية")

    if hasattr(builder, "post_init"):
        builder = builder.post_init(start_media_cleanup)
    return builder.build()


if __name__ == "__main__":
    API_TOKEN = os.getenv("BOT_TOKEN")
    if not API_TOKEN:
        raise RuntimeError("BOT_TOKEN not found. Add it as an environment variable or Fly secret.")

    application = build_application(API_TOKEN)

    application.add_handler(CommandHandler("start", wrap_command_handler(start)))
    application.add_handler(CommandHandler("stop", wrap_command_handler(stop)))
    application.add_handler(CommandHandler("clear", wrap_command_handler(reset)))
    application.add_handler(CommandHandler("total", wrap_command_handler(send_totals)))
    application.add_handler(CommandHandler("sendnote", wrap_command_handler(send_notes)))
    application.add_handler(CommandHandler("sortnote", wrap_command_handler(sort_note)))  # تغيير هنا
    application.add_handler(CommandHandler("exportHH", wrap_command_handler(export_hh)))
    application.add_handler(CommandHandler("exportP", wrap_command_handler(export_p)))
    # أوامر قوائم الصور الجديدة
    application.add_handler(CommandHandler("sendfile", wrap_command_handler(send_media_file)))
    application.add_handler(CommandHandler(["lists", "listmedia"], wrap_command_handler(list_media)))
    application.add_handler(CommandHandler(["delphoto", "deletephoto"], wrap_command_handler(delete_media_photo)))
    application.add_handler(CommandHandler("rename", wrap_command_handler(rename_media)))
    application.add_handler(CommandHandler(["dellist", "delfile"], wrap_command_handler(delete_media_list)))
    application.add_handler(CommandHandler(["filehelp", "mediahelp"], wrap_command_handler(media_help)))
    application.add_handler(CommandHandler(["diag", "fileinfo"], wrap_command_handler(file_diag)))
    new_chat_title_filter = getattr(filters.StatusUpdate, "NEW_CHAT_TITLE", None)
    if new_chat_title_filter is not None:
        application.add_handler(MessageHandler(new_chat_title_filter, on_chat_title_changed))
    application.add_handler(MessageHandler(filters.PHOTO, collect_photos))
    application.add_handler(MessageHandler(filters.StatusUpdate.NEW_CHAT_MEMBERS, welcome_message))
    application.add_handler(MessageHandler(filters.TEXT & ~filters.COMMAND, handle_message))

    async def error_handler(update: Update, context):
        logger.error(f"Occurred error: {str(context.error)} with update: {update}")
        if update and update.effective_message:
            await update.effective_message.reply_text("حدث خطأ غير متوقع، حاول مرة أخرى لاحقاً.")
    
    application.add_error_handler(error_handler)

    run_kwargs = {"allowed_updates": Update.ALL_TYPES}
    try:
        if "bootstrap_retries" in inspect.signature(application.run_polling).parameters:
            run_kwargs["bootstrap_retries"] = int(os.getenv("TELEGRAM_BOOTSTRAP_RETRIES", "5"))
    except Exception:
        pass

    try:
        application.run_polling(**run_kwargs)
    except Exception as exc:
        network_errors = ()
        try:
            from telegram.error import NetworkError, TimedOut
            network_errors = (NetworkError, TimedOut)
        except Exception:
            pass

        if isinstance(exc, network_errors):
            logger.error(
                "تعذر الاتصال بخوادم تلجرام (api.telegram.org).\n"
                "هذا ليس خطأ في الكود: جهازك لا يستطيع الوصول إلى تلجرام.\n"
                "الحل: استخدم VPN/بروكسي، أو شغّل البوت على خادم يصل إلى تلجرام.\n"
                "ويمكن ضبط بروكسي بهذه المتغيرات:\n"
                "  TELEGRAM_PROXY=http://127.0.0.1:8080\n"
                "  أو HTTPS_PROXY=http://127.0.0.1:8080\n"
                "ثم أعد تشغيل البوت."
            )
            raise SystemExit(1)
        logger.exception("توقف البوت بسبب خطأ غير متوقع")
        raise
