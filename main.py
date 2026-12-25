import asyncio
import html
import io
import logging
import math
import os
import re
import sys
from contextlib import asynccontextmanager
from datetime import datetime
from zoneinfo import ZoneInfo

from fastapi import FastAPI, HTTPException, Request, Response
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from psycopg.rows import dict_row
from psycopg.types.json import Jsonb
from psycopg_pool import AsyncConnectionPool
from telegram import InlineKeyboardButton, InlineKeyboardMarkup, InputFile, Update
from telegram.constants import ParseMode
from telegram.ext import (
    Application,
    CallbackQueryHandler,
    CommandHandler,
    ContextTypes,
    MessageHandler,
    filters,
)

# ==========================================
# تنظیمات اصلی (از Environment Variables خوانده می‌شود)
# ==========================================
logging.basicConfig(
    format="%(asctime)s - %(name)s - %(levelname)s - %(message)s",
    level=logging.INFO,
)
logger = logging.getLogger(__name__)

BOT_TOKEN = os.environ["BOT_TOKEN"]
DATABASE_URL = os.environ["DATABASE_URL"]
ADMIN_IDS = {
    int(x.strip())
    for x in os.environ.get("ADMIN_IDS", "").split(",")
    if x.strip().isdigit()
}
WEBHOOK_SECRET = os.environ.get("WEBHOOK_SECRET", "")
BASE_URL = (
    os.environ.get("WEBHOOK_URL") or os.environ.get("RENDER_EXTERNAL_URL") or ""
).rstrip("/")
TEHRAN_TZ = ZoneInfo("Asia/Tehran")

# حداقل درصد BV مجاز طبق سیاست اکووین ایونت (بالای ۷ درصد)
MIN_BV_PERCENT = 7.0

POLICY_TEXT = (
    "سلام! به ربات ثبت‌نام غرفه‌داران <b>اکووین ایونت</b> خوش آمدید.\n\n"
    "⚠️ <b>قانون مهم پیش از تکمیل فرم:</b>\n"
    "طبق سیاست اکووین ایونت، فقط محصولاتی که <b>بالای ۷ درصد</b> از قیمت کل آن‌ها <b>BV</b> باشد اجازه حضور در ایونت را دارند.\n\n"
    "بنابراین اگر امکان قرار دادن این شرط را روی بعضی از محصولاتتان ندارید، لطفاً از همین ابتدا اسم آن‌ها را حذف کرده و در لیست وارد نکنید."
)

# وضعیت‌های ماشین حالت (State Machine)
ST_POLICY = "POLICY"
ST_FULL_NAME = "AWAIT_FULL_NAME"
ST_PHONE = "AWAIT_PHONE"
ST_STORE_NAME = "AWAIT_STORE_NAME"
ST_PRODUCT_NAMES = "AWAIT_PRODUCT_NAMES"
ST_PRODUCT_BV = "AWAIT_PRODUCT_BV"
ST_PRODUCT_SV = "AWAIT_PRODUCT_SV"
ST_CONFIRM = "AWAIT_CONFIRM"

db_pool: AsyncConnectionPool | None = None
ptb_app: Application | None = None


# ==========================================
# توابع کمکی اعداد، درصد BV و تاریخ
# ==========================================
PERSIAN_ARABIC_TRANS = str.maketrans("۰۱۲۳۴۵۶۷۸۹٠١٢٣٤٥٦٧٨٩", "01234567890123456789")


def normalize_digits(text: str) -> str:
    return text.translate(PERSIAN_ARABIC_TRANS).strip()


def parse_number(text: str) -> float | None:
    cleaned = normalize_digits(text)
    cleaned = (
        cleaned.replace(",", "")
        .replace("٬", "")
        .replace("_", "")
        .replace(" ", "")
        .replace("٫", ".")
        .replace("/", ".")
    )
    try:
        val = float(cleaned)
    except ValueError:
        return None
    if math.isnan(val) or math.isinf(val) or val < 0:
        return None
    return val


def format_num(val: float | int | None) -> str:
    if val is None:
        return "—"
    if float(val).is_integer():
        return f"{int(val):,}"
    return f"{val:,.2f}".rstrip("0").rstrip(".")


def validate_phone(text: str) -> str | None:
    cleaned = re.sub(r"[\s\-\(\)]", "", normalize_digits(text))
    if re.fullmatch(r"(\+98|0098|98|0)?9\d{9}", cleaned):
        if cleaned.startswith("+98"):
            return "0" + cleaned[3:]
        if cleaned.startswith("0098"):
            return "0" + cleaned[4:]
        if cleaned.startswith("98") and len(cleaned) == 12:
            return "0" + cleaned[2:]
        if cleaned.startswith("9") and len(cleaned) == 10:
            return "0" + cleaned
        return cleaned
    return None


def calc_bv_percent(bv: float, sv: float) -> float:
    """
    درصد BV نسبت به قیمت کل.
    در این فرمول قیمت کل = BV + SV در نظر گرفته شده است.
    اگر در سیستم شما SV خودِ قیمت کل است، خط total را به total = sv تغییر دهید.
    """
    total = bv + sv
    if total <= 0:
        return 0.0
    return (bv / total) * 100.0


def format_tehran_time(dt: datetime) -> str:
    return dt.astimezone(TEHRAN_TZ).strftime("%Y-%m-%d %H:%M")


def find_next_incomplete_product(products: list[dict]) -> int | None:
    for idx, prod in enumerate(products):
        if prod.get("bv") is None or prod.get("sv") is None:
            return idx
    return None


# ==========================================
# لایه دیتابیس (Neon PostgreSQL)
# ==========================================
async def init_db() -> None:
    async with db_pool.connection() as conn:
        async with conn.cursor() as cur:
            await cur.execute(
                """
                CREATE TABLE IF NOT EXISTS vendor_sessions (
                    user_id BIGINT PRIMARY KEY,
                    state TEXT NOT NULL,
                    data JSONB NOT NULL DEFAULT '{}'::jsonb,
                    updated_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
                );
                """
            )
            await cur.execute(
                """
                CREATE TABLE IF NOT EXISTS vendor_registrations (
                    id SERIAL PRIMARY KEY,
                    user_id BIGINT NOT NULL,
                    username TEXT,
                    telegram_name TEXT,
                    full_name TEXT NOT NULL,
                    phone TEXT NOT NULL,
                    store_name TEXT NOT NULL,
                    products JSONB NOT NULL,
                    submitted_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
                );
                """
            )
        await conn.commit()


async def get_session(user_id: int) -> dict | None:
    async with db_pool.connection() as conn:
        async with conn.cursor(row_factory=dict_row) as cur:
            await cur.execute(
                "SELECT user_id, state, data FROM vendor_sessions WHERE user_id = %s",
                (user_id,),
            )
            return await cur.fetchone()


async def save_session(user_id: int, state: str, data: dict) -> None:
    async with db_pool.connection() as conn:
        async with conn.cursor() as cur:
            await cur.execute(
                """
                INSERT INTO vendor_sessions (user_id, state, data, updated_at)
                VALUES (%s, %s, %s, NOW())
                ON CONFLICT (user_id) DO UPDATE
                SET state = EXCLUDED.state,
                    data = EXCLUDED.data,
                    updated_at = NOW();
                """,
                (user_id, state, Jsonb(data)),
            )
        await conn.commit()


async def delete_session(user_id: int) -> None:
    async with db_pool.connection() as conn:
        async with conn.cursor() as cur:
            await cur.execute(
                "DELETE FROM vendor_sessions WHERE user_id = %s", (user_id,)
            )
        await conn.commit()


async def save_registration(
    user_id: int,
    username: str,
    telegram_name: str,
    full_name: str,
    phone: str,
    store_name: str,
    products: list[dict],
) -> dict:
    async with db_pool.connection() as conn:
        async with conn.cursor(row_factory=dict_row) as cur:
            await cur.execute(
                """
                INSERT INTO vendor_registrations
                    (user_id, username, telegram_name, full_name, phone, store_name, products, submitted_at)
                VALUES (%s, %s, %s, %s, %s, %s, %s, NOW())
                RETURNING id, submitted_at;
                """,
                (
                    user_id,
                    username,
                    telegram_name,
                    full_name,
                    phone,
                    store_name,
                    Jsonb(products),
                ),
            )
            row = await cur.fetchone()
        await conn.commit()
    return row


async def get_registration_by_id(reg_id: int) -> dict | None:
    async with db_pool.connection() as conn:
        async with conn.cursor(row_factory=dict_row) as cur:
            await cur.execute(
                "SELECT * FROM vendor_registrations WHERE id = %s", (reg_id,)
            )
            return await cur.fetchone()


async def get_all_registrations() -> list[dict]:
    async with db_pool.connection() as conn:
        async with conn.cursor(row_factory=dict_row) as cur:
            await cur.execute("SELECT * FROM vendor_registrations ORDER BY id ASC")
            return await cur.fetchall()


async def get_recent_registrations(limit: int = 8) -> list[dict]:
    async with db_pool.connection() as conn:
        async with conn.cursor(row_factory=dict_row) as cur:
            await cur.execute(
                "SELECT id, full_name, store_name, products, submitted_at "
                "FROM vendor_registrations ORDER BY id DESC LIMIT %s",
                (limit,),
            )
            return await cur.fetchall()


# ==========================================
# ساخت فایل اکسل دو شیتی در حافظه رم (BytesIO)
# ==========================================
def build_excel_bytes(rows: list[dict]) -> io.BytesIO:
    wb = Workbook()

    header_font = Font(name="Tahoma", size=11, bold=True, color="FFFFFF")
    body_font = Font(name="Tahoma", size=10)
    header_fill = PatternFill(
        start_color="1F4E78", end_color="1F4E78", fill_type="solid"
    )
    ok_fill = PatternFill(start_color="E6F4EA", end_color="E6F4EA", fill_type="solid")
    warn_fill = PatternFill(start_color="FCE8E6", end_color="FCE8E6", fill_type="solid")
    center_align = Alignment(horizontal="center", vertical="center", wrap_text=True)
    right_align = Alignment(horizontal="right", vertical="center", wrap_text=True)

    # --- شیت ۱: لیست غرفه‌ها ---
    ws1 = wb.active
    ws1.title = "لیست غرفه‌ها"
    ws1.views.sheetView[0].rightToLeft = True

    headers_s1 = [
        "کد ثبت",
        "نام فروشگاه در اکووین",
        "نام و نام خانوادگی غرفه‌دار",
        "شماره تماس",
        "یوزرنیم تلگرام",
        "آیدی عددی",
        "تعداد کل محصولات",
        "تعداد محصولات زیر ۷٪",
        "زمان ثبت (تهران)",
    ]
    ws1.append(headers_s1)
    for c in range(1, len(headers_s1) + 1):
        cell = ws1.cell(row=1, column=c)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = center_align
    ws1.row_dimensions[1].height = 28

    # --- شیت ۲: لیست محصولات و ممیزی BV/SV ---
    ws2 = wb.create_sheet(title="محصولات و ممیزی BV")
    ws2.views.sheetView[0].rightToLeft = True

    headers_s2 = [
        "کد غرفه",
        "نام فروشگاه در اکووین",
        "نام غرفه‌دار",
        "شماره تماس",
        "ردیف محصول",
        "نام محصول",
        "BV",
        "SV",
        "جمع کل (BV+SV)",
        "درصد BV",
        "وضعیت شرط ۷٪",
    ]
    ws2.append(headers_s2)
    for c in range(1, len(headers_s2) + 1):
        cell = ws2.cell(row=1, column=c)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = center_align
    ws2.row_dimensions[1].height = 28

    for reg in rows:
        products = reg.get("products") or []
        below_count = 0

        for idx, prod in enumerate(products, start=1):
            bv = float(prod.get("bv") or 0)
            sv = float(prod.get("sv") or 0)
            total = bv + sv
            pct = calc_bv_percent(bv, sv)
            is_ok = pct > MIN_BV_PERCENT
            if not is_ok:
                below_count += 1

            status_text = "مجاز (بالای ۷٪)" if is_ok else "نیاز به بررسی (۷٪ یا کمتر)"
            ws2.append(
                [
                    reg["id"],
                    reg["store_name"],
                    reg["full_name"],
                    reg["phone"],
                    idx,
                    prod["name"],
                    bv,
                    sv,
                    total,
                    round(pct, 2),
                    status_text,
                ]
            )
            r_num = ws2.max_row
            row_fill = ok_fill if is_ok else warn_fill
            for c in range(1, len(headers_s2) + 1):
                cell = ws2.cell(row=r_num, column=c)
                cell.font = body_font
                cell.alignment = right_align if c in (2, 3, 6) else center_align
                if c in (10, 11):
                    cell.fill = row_fill

        ws1.append(
            [
                reg["id"],
                reg["store_name"],
                reg["full_name"],
                reg["phone"],
                f"@{reg['username']}" if reg.get("username") else "—",
                reg["user_id"],
                len(products),
                below_count,
                format_tehran_time(reg["submitted_at"]),
            ]
        )
        r1 = ws1.max_row
        for c in range(1, len(headers_s1) + 1):
            cell = ws1.cell(row=r1, column=c)
            cell.font = body_font
            cell.alignment = right_align if c in (2, 3) else center_align
            if c == 8 and below_count > 0:
                cell.fill = warn_fill

    for ws in (ws1, ws2):
        for col in ws.columns:
            max_len = max(len(str(c.value or "")) for c in col)
            ws.column_dimensions[col[0].column_letter].width = min(
                max(max_len + 5, 14), 45
            )

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf


# ==========================================
# سازنده‌های متن و دکمه‌های مراحل فرم
# ==========================================
def build_product_list_text(products: list[dict]) -> str:
    if not products:
        return "هنوز محصولی اضافه نشده است."
    lines = ["📦 <b>لیست محصولات واردشده تا این لحظه:</b>"]
    for idx, prod in enumerate(products, start=1):
        lines.append(f"{idx}. {html.escape(prod['name'])}")
    return "\n".join(lines)


def build_product_entry_markup(has_products: bool) -> InlineKeyboardMarkup | None:
    if not has_products:
        return None
    return InlineKeyboardMarkup(
        [
            [
                InlineKeyboardButton(
                    text="✅ اتمام لیست محصولات و ورود BV و SV",
                    callback_data="prod:done_names",
                )
            ],
            [
                InlineKeyboardButton(
                    text="🗑 حذف آخرین محصول",
                    callback_data="prod:pop",
                )
            ],
        ]
    )


def build_summary_view(data: dict) -> tuple[str, InlineKeyboardMarkup]:
    products = data.get("products") or []
    lines = [
        "📋 <b>این‌ها تمام اطلاعاتی بوده که وارد کردید:</b>\n",
        f"👤 <b>نام و نام خانوادگی:</b> {html.escape(data.get('full_name', '—'))}",
        f"📞 <b>شماره تماس:</b> <code>{html.escape(data.get('phone', '—'))}</code>",
        f"🏪 <b>نام فروشگاه در اکووین:</b> {html.escape(data.get('store_name', '—'))}",
        "",
        f"📦 <b>لیست محصولات ({len(products)} مورد):</b>",
    ]
    has_low_bv = False
    for idx, prod in enumerate(products, start=1):
        bv = float(prod.get("bv") or 0)
        sv = float(prod.get("sv") or 0)
        pct = calc_bv_percent(bv, sv)
        warn = ""
        if pct <= MIN_BV_PERCENT:
            has_low_bv = True
            warn = f" ⚠️ (نسبت BV: {pct:.1f}%)"
        lines.append(
            f"{idx}. <b>{html.escape(prod['name'])}</b> — "
            f"BV: <code>{format_num(bv)}</code> | SV: <code>{format_num(sv)}</code>{warn}"
        )

    if has_low_bv:
        lines.append(
            "\n⚠️ <i>توجه: یک یا چند محصول شما نسبت BV کمتر یا مساوی ۷ درصد دارند. در صورت تمایل می‌توانید از دکمه ویرایش آن‌ها را اصلاح یا حذف کنید.</i>"
        )

    lines.append("\nآیا اطلاعات بالا مورد تایید است؟")

    markup = InlineKeyboardMarkup(
        [
            [
                InlineKeyboardButton(text="✅ تایید نهایی", callback_data="confirm:ok"),
                InlineKeyboardButton(text="✏️ ویرایش", callback_data="confirm:edit"),
            ]
        ]
    )
    return "\n".join(lines), markup


def build_edit_menu_markup() -> InlineKeyboardMarkup:
    return InlineKeyboardMarkup(
        [
            [
                InlineKeyboardButton(
                    text="👤 ویرایش نام و نام خانوادگی", callback_data="edit:full_name"
                )
            ],
            [
                InlineKeyboardButton(
                    text="📞 ویرایش شماره تماس", callback_data="edit:phone"
                )
            ],
            [
                InlineKeyboardButton(
                    text="🏪 ویرایش نام فروشگاه", callback_data="edit:store_name"
                )
            ],
            [
                InlineKeyboardButton(
                    text="➕ افزودن محصول جدید", callback_data="edit:add_prod"
                )
            ],
            [
                InlineKeyboardButton(
                    text="📦 ویرایش BV/SV یا حذف محصول", callback_data="edit:list_prods"
                )
            ],
            [
                InlineKeyboardButton(
                    text="🔄 شروع مجدد کل فرم", callback_data="edit:restart"
                )
            ],
            [
                InlineKeyboardButton(
                    text="🔙 بازگشت به صفحه تایید", callback_data="edit:back"
                )
            ],
        ]
    )


def format_admin_detail_chunks(reg: dict) -> list[str]:
    products = reg.get("products") or []
    username_str = f"@{reg['username']}" if reg.get("username") else "ندارد"
    header = (
        f"📋 <b>جزئیات کامل ثبت‌نام غرفه (کد #{reg['id']})</b>\n"
        f"🏪 فروشگاه اکووین: <b>{html.escape(reg['store_name'])}</b>\n"
        f"👤 غرفه‌دار: <b>{html.escape(reg['full_name'])}</b>\n"
        f"📞 تماس: <code>{html.escape(reg['phone'])}</code>\n"
        f"💬 تلگرام: {html.escape(reg.get('telegram_name') or '—')} ({html.escape(username_str)})\n"
        f"🕒 زمان ثبت: {format_tehran_time(reg['submitted_at'])}\n"
        f"{'─' * 26}\n"
        f"📦 <b>محصولات ({len(products)} مورد):</b>\n"
    )

    chunks: list[str] = []
    current = header
    for idx, prod in enumerate(products, start=1):
        bv = float(prod.get("bv") or 0)
        sv = float(prod.get("sv") or 0)
        pct = calc_bv_percent(bv, sv)
        icon = "🟢" if pct > MIN_BV_PERCENT else "🔴"
        line = (
            f"{icon} <b>{idx}. {html.escape(prod['name'])}</b>\n"
            f"   BV: <code>{format_num(bv)}</code> | SV: <code>{format_num(sv)}</code> "
            f"| نسبت BV: <b>{pct:.1f}%</b>\n"
        )
        if len(current) + len(line) > 3800:
            chunks.append(current)
            current = line
        else:
            current += line
    if current:
        chunks.append(current)
    return chunks


async def notify_admins(
    context: ContextTypes.DEFAULT_TYPE,
    reg_id: int,
    submitted_at: datetime,
    data: dict,
) -> None:
    products = data.get("products") or []
    below_7 = sum(
        1
        for p in products
        if calc_bv_percent(float(p.get("bv") or 0), float(p.get("sv") or 0))
        <= MIN_BV_PERCENT
    )
    audit_line = (
        f"🔴 محصولات ۷٪ یا کمتر: <b>{below_7}</b> مورد"
        if below_7 > 0
        else "🟢 همه محصولات بالای ۷٪ BV هستند"
    )

    text = (
        f"🔔 <b>ثبت‌نام غرفه جدید (کد #{reg_id})</b>\n\n"
        f"🏪 فروشگاه: <b>{html.escape(data['store_name'])}</b>\n"
        f"👤 غرفه‌دار: <b>{html.escape(data['full_name'])}</b>\n"
        f"📞 تماس: <code>{html.escape(data['phone'])}</code>\n"
        f"📦 تعداد محصولات: <b>{len(products)}</b> مورد\n"
        f"{audit_line}\n"
        f"🕒 زمان: {format_tehran_time(submitted_at)}"
    )
    markup = InlineKeyboardMarkup(
        [
            [
                InlineKeyboardButton(
                    text="📄 نمایش جزئیات و لیست محصولات",
                    callback_data=f"admin_view:{reg_id}",
                )
            ],
            [
                InlineKeyboardButton(
                    text="📊 دریافت فایل اکسل کل غرفه‌ها",
                    callback_data="admin_excel",
                )
            ],
        ]
    )

    for admin_id in ADMIN_IDS:
        try:
            await context.bot.send_message(
                chat_id=admin_id,
                text=text,
                parse_mode=ParseMode.HTML,
                reply_markup=markup,
            )
        except Exception as exc:
            logger.error("ارسال نوتیفیکیشن به ادمین %s ناموفق بود: %s", admin_id, exc)


# ==========================================
# هندلرهای تلگرام
# ==========================================
async def cmd_start(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    user = update.effective_user
    await save_session(
        user.id,
        ST_POLICY,
        {
            "full_name": "",
            "phone": "",
            "store_name": "",
            "products": [],
            "current_idx": 0,
            "return_to_confirm": False,
        },
    )
    markup = InlineKeyboardMarkup(
        [
            [
                InlineKeyboardButton(
                    text="✅ متوجه شدم، شروع ثبت‌نام غرفه",
                    callback_data="reg:start",
                )
            ]
        ]
    )
    await update.message.reply_text(
        POLICY_TEXT, parse_mode=ParseMode.HTML, reply_markup=markup
    )


async def cmd_admin(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    if update.effective_user.id not in ADMIN_IDS:
        await update.message.reply_text("شما دسترسی مدیریت ندارید.")
        return

    rows = await get_all_registrations()
    total_vendors = len(rows)
    total_products = sum(len(r.get("products") or []) for r in rows)
    low_bv_products = sum(
        1
        for r in rows
        for p in (r.get("products") or [])
        if calc_bv_percent(float(p.get("bv") or 0), float(p.get("sv") or 0))
        <= MIN_BV_PERCENT
    )

    text = (
        "🛠 <b>پنل مدیریت اکووین ایونت</b>\n\n"
        f"🏪 تعداد کل غرفه‌های ثبت‌نام‌شده: <b>{total_vendors}</b>\n"
        f"📦 تعداد کل محصولات: <b>{total_products}</b>\n"
        f"🔴 محصولات ۷٪ یا کمتر (نیاز به بررسی): <b>{low_bv_products}</b>"
    )
    markup = InlineKeyboardMarkup(
        [
            [
                InlineKeyboardButton(
                    text="📊 دریافت فایل اکسل کل غرفه‌ها و محصولات",
                    callback_data="admin_excel",
                )
            ],
            [
                InlineKeyboardButton(
                    text="🕒 مشاهده غرفه‌های اخیر",
                    callback_data="admin_recent",
                )
            ],
        ]
    )
    await update.message.reply_text(
        text, parse_mode=ParseMode.HTML, reply_markup=markup
    )


async def send_summary(target_message, data: dict, edit: bool = False) -> None:
    text, markup = build_summary_view(data)
    if edit and len(text) <= 4000:
        await target_message.edit_text(
            text, parse_mode=ParseMode.HTML, reply_markup=markup
        )
    else:
        await target_message.reply_text(
            text[:4000], parse_mode=ParseMode.HTML, reply_markup=markup
        )


async def handle_text_message(
    update: Update, context: ContextTypes.DEFAULT_TYPE
) -> None:
    user = update.effective_user
    session = await get_session(user.id)
    if not session:
        await update.message.reply_text(
            "برای شروع ثبت‌نام غرفه دستور /start را ارسال کنید."
        )
        return

    state = session["state"]
    data = dict(session["data"] or {})
    text = (update.message.text or "").strip()

    if state == ST_POLICY:
        await update.message.reply_text(
            "لطفاً ابتدا دکمه «✅ متوجه شدم، شروع ثبت‌نام غرفه» در پیام بالا را بزنید."
        )
        return

    # --- مرحله ۱ الف: نام و نام خانوادگی ---
    if state == ST_FULL_NAME:
        if len(text) < 3:
            await update.message.reply_text(
                "لطفاً نام و نام خانوادگی کامل خود را وارد کنید:"
            )
            return
        data["full_name"] = text
        if data.get("return_to_confirm"):
            data["return_to_confirm"] = False
            await save_session(user.id, ST_CONFIRM, data)
            await send_summary(update.message, data)
        else:
            await save_session(user.id, ST_PHONE, data)
            await update.message.reply_text(
                "<b>مرحله ۲ از ۴ — شماره تماس غرفه‌دار</b>\n\n"
                "شماره موبایل خود را وارد کنید (نتیجه تایید از طریق پیامک به همین شماره ارسال می‌شود):\n"
                "مثال: <code>09123456789</code>",
                parse_mode=ParseMode.HTML,
            )
        return

    # --- مرحله ۱ ب: شماره تماس ---
    if state == ST_PHONE:
        phone = validate_phone(text)
        if not phone:
            await update.message.reply_text(
                "شماره موبایل معتبر نیست. لطفاً شماره ۱۱ رقمی خود را وارد کنید (مثلاً <code>09123456789</code>):",
                parse_mode=ParseMode.HTML,
            )
            return
        data["phone"] = phone
        if data.get("return_to_confirm"):
            data["return_to_confirm"] = False
            await save_session(user.id, ST_CONFIRM, data)
            await send_summary(update.message, data)
        else:
            await save_session(user.id, ST_STORE_NAME, data)
            await update.message.reply_text(
                "<b>مرحله ۳ از ۴ — نام دقیق فروشگاه در اکووین</b>\n\n"
                "نام دقیق فروشگاه خود را همان‌طور که داخل اکووین ثبت شده بنویسید:",
                parse_mode=ParseMode.HTML,
            )
        return

    # --- مرحله ۲: نام دقیق فروشگاه ---
    if state == ST_STORE_NAME:
        if len(text) < 2:
            await update.message.reply_text("لطفاً نام دقیق فروشگاه خود را وارد کنید:")
            return
        data["store_name"] = text
        if data.get("return_to_confirm"):
            data["return_to_confirm"] = False
            await save_session(user.id, ST_CONFIRM, data)
            await send_summary(update.message, data)
        else:
            await save_session(user.id, ST_PRODUCT_NAMES, data)
            await update.message.reply_text(
                "<b>مرحله ۴ از ۴ — ورود اسم تک‌تک محصولات</b>\n\n"
                "اسم محصولاتی که قصد عرضه در ایونت را دارید بنویسید "
                "(می‌توانید هر محصول را در یک پیام جدا بفرستید، یا چند محصول را در خط‌های جداگانه وارد کنید).\n"
                "پس از وارد کردن همه محصولات، دکمه <b>«اتمام لیست محصولات»</b> را بزنید:",
                parse_mode=ParseMode.HTML,
            )
        return

    # --- مرحله ۳: ورود اسم محصولات ---
    if state == ST_PRODUCT_NAMES:
        new_names = [line.strip() for line in text.splitlines() if line.strip()]
        if not new_names:
            await update.message.reply_text("لطفاً نام محصول را به صورت متن ارسال کنید.")
            return

        products = list(data.get("products") or [])
        for name in new_names:
            products.append({"name": name, "bv": None, "sv": None})
        data["products"] = products
        await save_session(user.id, ST_PRODUCT_NAMES, data)

        list_txt = build_product_list_text(products)
        await update.message.reply_text(
            f"{list_txt}\n\nمحصول بعدی را بنویسید یا اگر لیست کامل است دکمه زیر را بزنید:",
            parse_mode=ParseMode.HTML,
            reply_markup=build_product_entry_markup(True),
        )
        return

    # --- مرحله ۴ الف: ورود BV برای محصول فعلی ---
    if state == ST_PRODUCT_BV:
        val = parse_number(text)
        if val is None:
            await update.message.reply_text(
                "لطفاً مقدار <b>BV</b> را فقط به صورت عدد وارد کنید (مثلاً 150 یا 250000):",
                parse_mode=ParseMode.HTML,
            )
            return

        products = list(data.get("products") or [])
        idx = int(data.get("current_idx", 0))
        products[idx]["bv"] = val
        data["products"] = products
        await save_session(user.id, ST_PRODUCT_SV, data)

        prod_name = html.escape(products[idx]["name"])
        await update.message.reply_text(
            f"✅ مقدار BV برای <b>«{prod_name}»</b> ثبت شد ({format_num(val)}).\n\n"
            f"حالا مقدار <b>SV</b> محصول شماره <b>{idx + 1} ({prod_name})</b> را وارد کنید:",
            parse_mode=ParseMode.HTML,
        )
        return

    # --- مرحله ۴ ب: ورود SV برای محصول فعلی ---
    if state == ST_PRODUCT_SV:
        val = parse_number(text)
        if val is None:
            await update.message.reply_text(
                "لطفاً مقدار <b>SV</b> را فقط به صورت عدد وارد کنید:",
                parse_mode=ParseMode.HTML,
            )
            return

        products = list(data.get("products") or [])
        idx = int(data.get("current_idx", 0))
        bv = float(products[idx]["bv"])
        if bv + val <= 0:
            await update.message.reply_text(
                "جمع BV و SV نمی‌تواند صفر باشد. لطفاً مقدار صحیح SV را وارد کنید:"
            )
            return

        products[idx]["sv"] = val
        data["products"] = products

        pct = calc_bv_percent(bv, val)
        feedback_note = ""
        if pct <= MIN_BV_PERCENT:
            feedback_note = (
                f"\n⚠️ <i>تذکر: نسبت BV این محصول ({pct:.1f}%) کمتر یا مساوی ۷ درصد است. "
                "در مرحله پایانی می‌توانید آن را ویرایش یا حذف کنید.</i>\n"
            )

        if data.get("return_to_confirm"):
            data["return_to_confirm"] = False
            await save_session(user.id, ST_CONFIRM, data)
            if feedback_note:
                await update.message.reply_text(feedback_note, parse_mode=ParseMode.HTML)
            await send_summary(update.message, data)
            return

        next_idx = find_next_incomplete_product(products)
        if next_idx is not None:
            data["current_idx"] = next_idx
            await save_session(user.id, ST_PRODUCT_BV, data)
            next_name = html.escape(products[next_idx]["name"])
            await update.message.reply_text(
                f"✅ اطلاعات محصول <b>{idx + 1}</b> ثبت شد.{feedback_note}\n"
                f"📌 <b>محصول {next_idx + 1} از {len(products)}: {next_name}</b>\n"
                f"لطفاً مقدار <b>BV</b> این محصول را وارد کنید:",
                parse_mode=ParseMode.HTML,
            )
        else:
            await save_session(user.id, ST_CONFIRM, data)
            if feedback_note:
                await update.message.reply_text(feedback_note, parse_mode=ParseMode.HTML)
            await send_summary(update.message, data)
        return

    if state == ST_CONFIRM:
        await update.message.reply_text(
            "لطفاً از دکمه‌های «تایید نهایی» یا «ویرایش» در پیام قبلی استفاده کنید."
        )


async def handle_callback(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    query = update.callback_query
    user = update.effective_user
    cb = query.data or ""

    # --- بخش مدیریتی ---
    if cb.startswith("admin_"):
        if user.id not in ADMIN_IDS:
            await query.answer("دسترسی غیرمجاز", show_alert=True)
            return

        if cb == "admin_excel":
            await query.answer("در حال ساخت فایل اکسل...")
            rows = await get_all_registrations()
            if not rows:
                await query.message.reply_text("هنوز هیچ غرفه‌ای ثبت‌نام نکرده است.")
                return

            excel_buf = build_excel_bytes(rows)
            filename = f"ecowin_event_vendors_{datetime.now(TEHRAN_TZ).strftime('%Y%m%d_%H%M')}.xlsx"
            await query.message.reply_document(
                document=InputFile(excel_buf, filename=filename),
                caption=(
                    f"📊 خروجی اکسل غرفه‌داران اکووین ایونت ({len(rows)} غرفه)\n"
                    "شیت ۱: لیست غرفه‌ها | شیت ۲: محصولات و وضعیت شرط ۷٪ BV"
                ),
            )
            return

        if cb.startswith("admin_view:"):
            await query.answer()
            reg_id = int(cb.split(":")[1])
            reg = await get_registration_by_id(reg_id)
            if not reg:
                await query.message.reply_text("رکورد مورد نظر یافت نشد.")
                return
            for chunk in format_admin_detail_chunks(reg):
                await query.message.reply_text(chunk, parse_mode=ParseMode.HTML)
            return

        if cb == "admin_recent":
            await query.answer()
            recent = await get_recent_registrations(8)
            if not recent:
                await query.message.reply_text("هنوز غرفه‌ای ثبت نشده است.")
                return
            btns = [
                [
                    InlineKeyboardButton(
                        text=f"#{r['id']} | {r['store_name']} ({len(r.get('products') or [])} محصول)",
                        callback_data=f"admin_view:{r['id']}",
                    )
                ]
                for r in recent
            ]
            await query.message.reply_text(
                "برای مشاهده جزئیات و لیست محصولات هر غرفه روی آن کلیک کنید:",
                reply_markup=InlineKeyboardMarkup(btns),
            )
            return

    # --- بخش غرفه‌دار ---
    session = await get_session(user.id)
    if not session:
        await query.answer(
            "نشست شما پایان یافته است. لطفاً /start را بزنید.", show_alert=True
        )
        return

    data = dict(session["data"] or {})

    # شروع پس از مطالعه قانون ۷ درصد
    if cb == "reg:start":
        await query.answer()
        await save_session(user.id, ST_FULL_NAME, data)
        await query.edit_message_text(
            "<b>مرحله ۱ از ۴ — مشخصات غرفه‌دار</b>\n\n"
            "لطفاً <b>نام و نام خانوادگی</b> خود را وارد کنید:",
            parse_mode=ParseMode.HTML,
        )
        return

    # حذف آخرین محصول در مرحله ورود اسامی
    if cb == "prod:pop":
        products = list(data.get("products") or [])
        if not products:
            await query.answer("لیست خالی است.")
            return
        removed = products.pop()
        data["products"] = products
        await save_session(user.id, ST_PRODUCT_NAMES, data)
        await query.answer(f"«{removed['name']}» حذف شد.")
        await query.edit_message_text(
            f"{build_product_list_text(products)}\n\nمحصول بعدی را بنویسید یا دکمه اتمام را بزنید:",
            parse_mode=ParseMode.HTML,
            reply_markup=build_product_entry_markup(bool(products)),
        )
        return

    # پایان ورود اسامی محصولات -> نمایش لیست کامل و شروع ورود ترتیبی BV و SV
    if cb == "prod:done_names":
        products = list(data.get("products") or [])
        if not products:
            await query.answer("ابتدا حداقل یک محصول وارد کنید.", show_alert=True)
            return

        next_idx = find_next_incomplete_product(products)
        if next_idx is None:
            await query.answer()
            await save_session(user.id, ST_CONFIRM, data)
            await send_summary(query.message, data, edit=True)
            return

        data["current_idx"] = next_idx
        await save_session(user.id, ST_PRODUCT_BV, data)
        await query.answer()

        list_txt = build_product_list_text(products)
        first_name = html.escape(products[next_idx]["name"])
        await query.edit_message_text(
            f"{list_txt}\n\n"
            "حالا به ترتیب <b>BV</b> و <b>SV</b> هر محصول را وارد کنید.\n\n"
            f"📌 <b>محصول {next_idx + 1} از {len(products)}: {first_name}</b>\n"
            "لطفاً مقدار <b>BV</b> این محصول را وارد کنید:",
            parse_mode=ParseMode.HTML,
        )
        return

    # تایید نهایی و ذخیره در دیتابیس
    if cb == "confirm:ok":
        products = list(data.get("products") or [])
        if not products or find_next_incomplete_product(products) is not None:
            await query.answer("اطلاعات محصولات ناقص است.", show_alert=True)
            return

        await query.answer("در حال ثبت نهایی...")
        saved = await save_registration(
            user_id=user.id,
            username=user.username or "",
            telegram_name=user.full_name or "",
            full_name=data["full_name"],
            phone=data["phone"],
            store_name=data["store_name"],
            products=products,
        )
        await delete_session(user.id)

        await query.edit_message_text(
            f"✅ <b>سپاس از ثبت‌نام شما!</b>\n\n"
            f"اطلاعات غرفه <b>«{html.escape(data['store_name'])}»</b> و لیست {len(products)} محصول شما با کد رهگیری <b>#{saved['id']}</b> با موفقیت ثبت شد.\n\n"
            "📩 <b>نتیجه بررسی از طریق پیامک به شما اعلام خواهد شد.</b>",
            parse_mode=ParseMode.HTML,
        )
        await notify_admins(context, saved["id"], saved["submitted_at"], data)
        return

    # باز کردن منوی ویرایش
    if cb == "confirm:edit":
        await query.answer()
        await query.edit_message_text(
            "✏️ کدام بخش از اطلاعات را می‌خواهید ویرایش کنید؟",
            reply_markup=build_edit_menu_markup(),
        )
        return

    if cb == "edit:back":
        await query.answer()
        await save_session(user.id, ST_CONFIRM, data)
        await send_summary(query.message, data, edit=True)
        return

    if cb == "edit:full_name":
        await query.answer()
        data["return_to_confirm"] = True
        await save_session(user.id, ST_FULL_NAME, data)
        await query.edit_message_text("نام و نام خانوادگی جدید را وارد کنید:")
        return

    if cb == "edit:phone":
        await query.answer()
        data["return_to_confirm"] = True
        await save_session(user.id, ST_PHONE, data)
        await query.edit_message_text("شماره تماس جدید را وارد کنید:")
        return

    if cb == "edit:store_name":
        await query.answer()
        data["return_to_confirm"] = True
        await save_session(user.id, ST_STORE_NAME, data)
        await query.edit_message_text("نام دقیق جدید فروشگاه در اکووین را وارد کنید:")
        return

    if cb == "edit:add_prod":
        await query.answer()
        data["return_to_confirm"] = False
        await save_session(user.id, ST_PRODUCT_NAMES, data)
        await query.edit_message_text(
            f"{build_product_list_text(data.get('products') or [])}\n\n"
            "نام محصول یا محصولات جدید را بنویسید و در پایان دکمه زیر را بزنید:",
            parse_mode=ParseMode.HTML,
            reply_markup=build_product_entry_markup(True),
        )
        return

    if cb == "edit:list_prods":
        await query.answer()
        products = data.get("products") or []
        if not products:
            await query.edit_message_text(
                "لیست محصولات خالی است.", reply_markup=build_edit_menu_markup()
            )
            return
        btns = []
        for idx, prod in enumerate(products):
            btns.append(
                [
                    InlineKeyboardButton(
                        text=f"✏️ {idx + 1}. {prod['name'][:25]}",
                        callback_data=f"edit_prod:{idx}",
                    ),
                    InlineKeyboardButton(
                        text="🗑 حذف",
                        callback_data=f"del_prod:{idx}",
                    ),
                ]
            )
        btns.append(
            [InlineKeyboardButton(text="🔙 بازگشت", callback_data="confirm:edit")]
        )
        await query.edit_message_text(
            "برای اصلاح BV و SV روی نام محصول و برای حذف آن روی «حذف» بزنید:",
            reply_markup=InlineKeyboardMarkup(btns),
        )
        return

    if cb.startswith("edit_prod:"):
        idx = int(cb.split(":")[1])
        products = list(data.get("products") or [])
        if idx >= len(products):
            await query.answer("محصول یافت نشد.")
            return
        await query.answer()
        data["current_idx"] = idx
        data["return_to_confirm"] = True
        await save_session(user.id, ST_PRODUCT_BV, data)
        prod_name = html.escape(products[idx]["name"])
        await query.edit_message_text(
            f"✏️ ویرایش محصول <b>«{prod_name}»</b>\n\nمقدار جدید <b>BV</b> را وارد کنید:",
            parse_mode=ParseMode.HTML,
        )
        return

    if cb.startswith("del_prod:"):
        idx = int(cb.split(":")[1])
        products = list(data.get("products") or [])
        if idx >= len(products):
            await query.answer("محصول یافت نشد.")
            return
        removed = products.pop(idx)
        data["products"] = products
        await query.answer(f"«{removed['name']}» حذف شد.")

        if not products:
            data["return_to_confirm"] = False
            await save_session(user.id, ST_PRODUCT_NAMES, data)
            await query.edit_message_text(
                "تمام محصولات حذف شدند. لطفاً حداقل یک محصول جدید وارد کنید:"
            )
            return

        await save_session(user.id, ST_CONFIRM, data)
        await send_summary(query.message, data, edit=True)
        return

    if cb == "edit:restart":
        await query.answer("فرم از ابتدا شروع شد.")
        await save_session(
            user.id,
            ST_FULL_NAME,
            {
                "full_name": "",
                "phone": "",
                "store_name": "",
                "products": [],
                "current_idx": 0,
                "return_to_confirm": False,
            },
        )
        await query.edit_message_text(
            "<b>شروع مجدد ثبت‌نام</b>\n\nلطفاً <b>نام و نام خانوادگی</b> خود را وارد کنید:",
            parse_mode=ParseMode.HTML,
        )
        return


# ==========================================
# راه‌اندازی FastAPI و Webhook
# ==========================================
@asynccontextmanager
async def lifespan(_: FastAPI):
    global db_pool, ptb_app

    db_pool = AsyncConnectionPool(
        conninfo=DATABASE_URL,
        min_size=0,
        max_size=5,
        open=False,
        check=AsyncConnectionPool.check_connection,
    )
    await db_pool.open()
    await init_db()
    logger.info("اتصال به Neon PostgreSQL برقرار شد و جدول‌های غرفه‌داران آماده هستند.")

    ptb_app = Application.builder().token(BOT_TOKEN).updater(None).build()
    ptb_app.add_handler(CommandHandler("start", cmd_start))
    ptb_app.add_handler(CommandHandler("admin", cmd_admin))
    ptb_app.add_handler(CallbackQueryHandler(handle_callback))
    ptb_app.add_handler(
        MessageHandler(filters.TEXT & ~filters.COMMAND, handle_text_message)
    )

    await ptb_app.initialize()
    await ptb_app.start()

    if BASE_URL:
        webhook_target = f"{BASE_URL}/webhook"
        await ptb_app.bot.set_webhook(
            url=webhook_target,
            secret_token=WEBHOOK_SECRET or None,
            allowed_updates=Update.ALL_TYPES,
        )
        logger.info("Webhook روی %s تنظیم شد.", webhook_target)
    else:
        logger.warning("متغیر RENDER_EXTERNAL_URL یا WEBHOOK_URL تنظیم نشده است.")

    yield

    await ptb_app.stop()
    await ptb_app.shutdown()
    await db_pool.close()


app = FastAPI(lifespan=lifespan)


@app.get("/")
@app.get("/health")
async def health_check() -> dict:
    return {"status": "ok"}


@app.post("/webhook")
async def telegram_webhook(request: Request) -> Response:
    if WEBHOOK_SECRET:
        received_secret = request.headers.get("X-Telegram-Bot-Api-Secret-Token")
        if received_secret != WEBHOOK_SECRET:
            raise HTTPException(status_code=403, detail="Invalid secret token")

    payload = await request.json()
    update = Update.de_json(payload, ptb_app.bot)
    await ptb_app.process_update(update)
    return Response(status_code=200)


if __name__ == "__main__":
    import uvicorn

    if sys.platform == "win32":
        asyncio.set_event_loop_policy(asyncio.WindowsSelectorEventLoopPolicy())

    port = int(os.environ.get("PORT", "8000"))
    uvicorn.run("main:app", host="0.0.0.0", port=port)