"""
🎓 Professional Maktab Test Boti
=================================
Admin: test yaratish, guruh tanlash, vaqt belgilash, DOCX yuklash, bildirishnoma
O'quvchi: ro'yxatdan o'tish, topshiriqlar, test ishlash, natijalar

Formatlar:
  DOCX savol formati:
    1. Savol matni?
    A) Variant bir
    B) To'g'ri variant+
    C) Variant uch
    D) Variant to'rt

  '+' belgisi to'g'ri javobni bildiradi.
"""

import asyncio
import io
import logging
import re
from datetime import datetime

from docx import Document

from aiogram import Bot, Dispatcher, F, Router
from aiogram.filters import Command, CommandStart
from aiogram.fsm.context import FSMContext
from aiogram.fsm.state import State, StatesGroup
from aiogram.fsm.storage.memory import MemoryStorage
from aiogram.types import (
    Message,
    CallbackQuery,
    InlineKeyboardMarkup,
    InlineKeyboardButton,
    ReplyKeyboardMarkup,
    KeyboardButton,
    ReplyKeyboardRemove,
)

import database as db
from config import BOT_TOKEN, ADMIN_IDS, ALLOWED_GROUPS

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(name)s: %(message)s",
)
log = logging.getLogger(__name__)

router = Router()

# ══════════════════════════════════════════════════════════════════
#                         YORDAMCHI FUNKSIYALAR
# ══════════════════════════════════════════════════════════════════

def is_admin(user_id: int) -> bool:
    return user_id in ADMIN_IDS


def progress_bar(current: int, total: int, width: int = 12) -> str:
    if total <= 0:
        return "░" * width + " 0/0"
    filled = max(0, min(width, round((current / total) * width)))
    bar = "▓" * filled + "░" * (width - filled)
    pct = round(current / total * 100)
    return f"{bar} {current}/{total} ({pct}%)"


def grade_emoji(percent: int) -> str:
    if percent >= 90:
        return "🏆 A'lo (5)"
    if percent >= 70:
        return "⭐ Yaxshi (4)"
    if percent >= 50:
        return "👍 Qoniqarli (3)"
    return "📚 Qayta o'rganish kerak (2)"


def medal(rank: int) -> str:
    return {1: "🥇", 2: "🥈", 3: "🥉"}.get(rank, f"{rank}.")


def format_dt(date_str: str, time_str: str) -> str:
    """'2026-08-15' + '09:00' → '15.08.2026 09:00'"""
    try:
        d = datetime.strptime(date_str, "%Y-%m-%d")
        return f"{d.strftime('%d.%m.%Y')} {time_str}"
    except Exception:
        return f"{date_str} {time_str}"


# ══════════════════════════════════════════════════════════════════
#                        KEYBOARD FUNKSIYALARI
# ══════════════════════════════════════════════════════════════════

def kb_admin_main() -> InlineKeyboardMarkup:
    """Admin bosh menyu."""
    return InlineKeyboardMarkup(inline_keyboard=[
        [
            InlineKeyboardButton(text="📋 Test belgilash", callback_data="adm_new_test"),
            InlineKeyboardButton(text="📊 Natijalar",      callback_data="adm_results"),
        ],
        [
            InlineKeyboardButton(text="📄 Testlar ro'yxati", callback_data="adm_tests_list"),
            InlineKeyboardButton(text="👥 O'quvchilar",      callback_data="adm_students"),
        ],
        [
            InlineKeyboardButton(text="❓ Yordam", callback_data="adm_help"),
        ],
    ])


def kb_student_main() -> InlineKeyboardMarkup:
    """O'quvchi bosh menyu."""
    return InlineKeyboardMarkup(inline_keyboard=[
        [
            InlineKeyboardButton(text="📋 Topshiriqlar",   callback_data="std_tasks"),
            InlineKeyboardButton(text="📊 Natijalarim",    callback_data="std_results"),
        ],
        [
            InlineKeyboardButton(text="👤 Profilim",       callback_data="std_profile"),
            InlineKeyboardButton(text="❓ Yordam",         callback_data="std_help"),
        ],
    ])


def kb_back_home() -> InlineKeyboardMarkup:
    return InlineKeyboardMarkup(inline_keyboard=[
        [InlineKeyboardButton(text="🏠 Bosh menyu", callback_data="go_home")]
    ])


def kb_back_home_and_tasks() -> InlineKeyboardMarkup:
    return InlineKeyboardMarkup(inline_keyboard=[
        [
            InlineKeyboardButton(text="📋 Topshiriqlar", callback_data="std_tasks"),
            InlineKeyboardButton(text="🏠 Bosh menyu",   callback_data="go_home"),
        ]
    ])


def kb_group_select(action: str) -> InlineKeyboardMarkup:
    """Guruhlar ro'yxati — inline popup."""
    rows = []
    for i in range(0, len(ALLOWED_GROUPS), 2):
        row_items = []
        for g in ALLOWED_GROUPS[i:i + 2]:
            row_items.append(InlineKeyboardButton(text=f"👥 {g}", callback_data=f"{action}:{g}"))
        rows.append(row_items)
    rows.append([InlineKeyboardButton(text="❌ Bekor qilish", callback_data="go_home")])
    return InlineKeyboardMarkup(inline_keyboard=rows)


def kb_group_register() -> ReplyKeyboardMarkup:
    rows = [[KeyboardButton(text=g)] for g in ALLOWED_GROUPS]
    return ReplyKeyboardMarkup(keyboard=rows, resize_keyboard=True, one_time_keyboard=True)


def kb_test_action(test_id: int) -> InlineKeyboardMarkup:
    return InlineKeyboardMarkup(inline_keyboard=[
        [InlineKeyboardButton(text="✅ Testni boshlash", callback_data=f"start_test:{test_id}")],
        [InlineKeyboardButton(text="🔙 Topshiriqlar",   callback_data="std_tasks")],
    ])


def kb_answers() -> InlineKeyboardMarkup:
    return InlineKeyboardMarkup(inline_keyboard=[
        [
            InlineKeyboardButton(text="🅰️  A", callback_data="ans_A"),
            InlineKeyboardButton(text="🅱️  B", callback_data="ans_B"),
        ],
        [
            InlineKeyboardButton(text="🅲️  C", callback_data="ans_C"),
            InlineKeyboardButton(text="🅳️  D", callback_data="ans_D"),
        ],
    ])


# ══════════════════════════════════════════════════════════════════
#                         DOCX PARSER
# ══════════════════════════════════════════════════════════════════

def parse_docx_questions(file_bytes: bytes) -> list[dict]:
    """
    DOCX faylni o'qib savollarni qaytaradi.

    Qo'llab-quvvatlanadigan formatlar:
    1) Raqam. yoki Raqam) bilan boshlanadigan savollar
    2) A) B) C) D) yoki A. B. C. D. variantlar
    3) To'g'ri javob variantning oxirida '+' belgisi bilan belgilanadi: "B) Toshkent+"
    4) Yoki "Javob: B" / "To'g'ri: B" alohida satrda
    """
    doc = Document(io.BytesIO(file_bytes))
    lines = [p.text.strip() for p in doc.paragraphs if p.text.strip()]

    questions = []
    current_q_text = ""
    current_options = []  # list of (letter, text, is_correct)

    def save_current():
        nonlocal current_q_text, current_options
        if not current_q_text:
            return
        if len(current_options) < 2:
            current_q_text = ""
            current_options = []
            return

        # To'g'ri javobni aniqlash
        correct_letter = None
        for letter, opt_text, is_correct in current_options:
            if is_correct:
                correct_letter = letter
                break

        # Agar '+' topilmasa, alohida "Javob:" qatori uchun emas,
        # standart holatda A deb qabul qilamiz
        if not correct_letter:
            correct_letter = current_options[0][0] if current_options else "A"

        # To'rtta variant bo'lishini ta'minlash
        opts = current_options[:4]
        letters = ["A", "B", "C", "D"]
        result_opts = []
        for i, letter in enumerate(letters):
            if i < len(opts):
                result_opts.append(opts[i][1])
            else:
                result_opts.append("—")

        questions.append({
            "question_text": current_q_text,
            "options": result_opts,
            "correct": correct_letter,
        })
        current_q_text = ""
        current_options = []

    option_pattern = re.compile(r"^([A-Da-d])\s*[)\.\:\-]\s*(.+)$")
    question_num_pattern = re.compile(r"^(\d+)\s*[)\.\:\-]\s*(.+)$")
    javob_pattern = re.compile(r"^(?:To'g'ri|Javob|Answer|Correct)\s*[:\-]?\s*([A-Da-d])\s*$", re.IGNORECASE)

    for line in lines:
        # "Javob: B" yoki "To'g'ri: C" qatori
        javob_match = javob_pattern.match(line)
        if javob_match:
            correct_l = javob_match.group(1).upper()
            # oxirgi savolning to'g'ri javobini yangilaymiz
            updated = []
            for letter, opt_text, _ in current_options:
                updated.append((letter, opt_text, letter == correct_l))
            current_options = updated
            continue

        # Variant qatori: A) matn yoki A) matn+
        opt_match = option_pattern.match(line)
        if opt_match and current_q_text:
            letter = opt_match.group(1).upper()
            text = opt_match.group(2).strip()
            is_correct = text.endswith("+")
            if is_correct:
                text = text[:-1].strip()
            current_options.append((letter, text, is_correct))
            continue

        # Raqamli savol: "1. Savol matni" yoki "1) Savol"
        num_match = question_num_pattern.match(line)
        if num_match:
            save_current()
            current_q_text = num_match.group(2).strip()
            continue

        # Agar oldingi satr savol bo'lib, variant hali boshlanmagan bo'lsa
        # bu satr savolning davomi bo'lishi mumkin
        if current_q_text and not current_options:
            current_q_text += " " + line
            continue

        # Savol sifatida qabul qilish (variant emas, raqam ham emas)
        if not opt_match and not num_match and not current_q_text:
            save_current()
            current_q_text = line

    save_current()
    return questions


# ══════════════════════════════════════════════════════════════════
#                    STATE GURUHLARI
# ══════════════════════════════════════════════════════════════════

class RegisterStates(StatesGroup):
    waiting_group    = State()
    waiting_fullname = State()
    waiting_passport = State()


class NewTestStates(StatesGroup):
    waiting_group      = State()
    waiting_start_date = State()
    waiting_start_time = State()
    waiting_end_date   = State()
    waiting_end_time   = State()
    waiting_file       = State()


class TakeTestStates(StatesGroup):
    answering = State()


# ══════════════════════════════════════════════════════════════════
#                    BOSH MENYU
# ══════════════════════════════════════════════════════════════════

from aiogram.types import FSInputFile


async def safe_edit(message: Message, text: str, **kwargs):
    if message.photo:
        await message.delete()
        return await message.answer(text, **kwargs)
    else:
        return await message.edit_text(text, **kwargs)

async def show_main_menu(target, user_id: int = None, edit: bool = False):
    """Bosh menyuni ko'rsatish — Message yoki CallbackQuery uchun."""
    if user_id is None:
        user_id = target.from_user.id

    if is_admin(user_id):
        text = (
            "🎛️ *Admin Panel*\n"
            "━━━━━━━━━━━━━━━━━━━━\n\n"
            "Assalomu alaykum, *Admin*! 👋\n\n"
            "Quyidagi bo'limlardan birini tanlang:"
        )
        kb = kb_admin_main()
        photo_path = "images/admin_panel.png"
    else:
        student = await asyncio.to_thread(db.get_student, user_id)
        if student:
            text = (
                f"🎓 *Maktab Test Boti*\n"
                f"━━━━━━━━━━━━━━━━━━━━\n\n"
                f"Xush kelibsiz, *{student['full_name']}*! 👋\n"
                f"📚 Guruh: `{student['group_number']}`\n\n"
                f"Quyidagi bo'limlardan birini tanlang:"
            )
        else:
            text = (
                "🎓 *Maktab Test Boti*\n"
                "━━━━━━━━━━━━━━━━━━━━\n\n"
                "Xush kelibsiz! 👋\n\n"
                "Botdan foydalanish uchun avval ro'yxatdan o'ting."
            )
        kb = kb_student_main()
        photo_path = "images/student_panel.png"

    photo = FSInputFile(photo_path)

    if isinstance(target, CallbackQuery):
        msg = target.message
        try:
            if edit:
                await msg.delete()
            await msg.answer_photo(photo, caption=text, parse_mode="Markdown", reply_markup=kb)
        except Exception:
            await msg.answer_photo(photo, caption=text, parse_mode="Markdown", reply_markup=kb)
    else:
        await target.answer_photo(photo, caption=text, parse_mode="Markdown", reply_markup=kb)


# ══════════════════════════════════════════════════════════════════
#                    /START va RO'YXATDAN O'TISH
# ══════════════════════════════════════════════════════════════════

@router.message(CommandStart())
async def cmd_start(message: Message, state: FSMContext):
    await state.clear()
    user_id = message.from_user.id

    if is_admin(user_id):
        await show_main_menu(message, user_id)
        return

    if await asyncio.to_thread(db.is_registered, user_id):
        await show_main_menu(message, user_id)
        return

    # Ro'yxatdan o'tish
    await message.answer(
        "🎓 *Maktab Test Boti*\n"
        "━━━━━━━━━━━━━━━━━━━━\n\n"
        "👋 Xush kelibsiz!\n\n"
        "Botdan foydalanish uchun avval ro'yxatdan o'tishingiz kerak.\n\n"
        "📚 *Guruhingizni tanlang:*",
        parse_mode="Markdown",
        reply_markup=kb_group_register(),
    )
    await state.set_state(RegisterStates.waiting_group)


@router.message(RegisterStates.waiting_group)
async def reg_group(message: Message, state: FSMContext):
    group = message.text.strip()
    if group not in ALLOWED_GROUPS:
        await message.answer(
            "⚠️ Iltimos, quyidagi guruhlardan birini tanlang:",
            reply_markup=kb_group_register(),
        )
        return
    await state.update_data(group_number=group)
    await message.answer(
        "👤 *Ism va familiyangizni to'liq kiriting*\n\n"
        "Masalan: `Aliyev Vali Baxtiyorovich`",
        parse_mode="Markdown",
        reply_markup=ReplyKeyboardRemove(),
    )
    await state.set_state(RegisterStates.waiting_fullname)


@router.message(RegisterStates.waiting_fullname)
async def reg_fullname(message: Message, state: FSMContext):
    name = message.text.strip()
    if len(name) < 5:
        await message.answer("⚠️ Ism familiya kamida 5 ta harf bo'lishi kerak. Qaytadan kiriting:")
        return
    await state.update_data(full_name=name)
    await message.answer(
        "🆔 *Pasport seriya va raqamingizni kiriting*\n\n"
        "Masalan: `AD1234567`",
        parse_mode="Markdown",
    )
    await state.set_state(RegisterStates.waiting_passport)


@router.message(RegisterStates.waiting_passport)
async def reg_passport(message: Message, state: FSMContext):
    data = await state.update_data(passport=message.text.strip())
    await asyncio.to_thread(db.register_student,
        user_id=message.from_user.id,
        group_number=data["group_number"],
        full_name=data["full_name"],
        passport=data["passport"],
    )
    await state.clear()
    await message.answer(
        f"✅ *Ro'yxatdan muvaffaqiyatli o'tdingiz!*\n\n"
        f"👤 *F.I.O:* {data['full_name']}\n"
        f"📚 *Guruh:* {data['group_number']}\n"
        f"🆔 *Pasport:* {data['passport']}\n\n"
        f"📋 Test mavjud bo'lganda *Topshiriqlar* tugmasini bosing!",
        parse_mode="Markdown",
    )
    await show_main_menu(message, message.from_user.id)


# ══════════════════════════════════════════════════════════════════
#                    BOSH MENYU CALLBACK LARI
# ══════════════════════════════════════════════════════════════════

@router.callback_query(F.data == "go_home")
async def cb_go_home(callback: CallbackQuery, state: FSMContext):
    await state.clear()
    await show_main_menu(callback, edit=True)
    await callback.answer()


# ══════════════════════════════════════════════════════════════════
#                    ADMIN: YANGI TEST YARATISH
# ══════════════════════════════════════════════════════════════════

@router.callback_query(F.data == "adm_new_test")
async def adm_new_test(callback: CallbackQuery, state: FSMContext):
    if not is_admin(callback.from_user.id):
        await callback.answer("🚫 Ruxsat yo'q!", show_alert=True)
        return
    await safe_edit(callback.message, 
        "📋 *Test belgilash*\n"
        "━━━━━━━━━━━━━━━━━━━━\n\n"
        "👥 *1-qadam: Guruhni tanlang*\n\n"
        "Quyidagi guruhlardan test o'tkaziladigan guruhni tanlang:",
        parse_mode="Markdown",
        reply_markup=kb_group_select("adm_grp"),
    )
    await state.set_state(NewTestStates.waiting_group)
    await callback.answer()


@router.callback_query(NewTestStates.waiting_group, F.data.startswith("adm_grp:"))
async def adm_pick_group(callback: CallbackQuery, state: FSMContext):
    group = callback.data.split(":", 1)[1]
    if group not in ALLOWED_GROUPS:
        await callback.answer("Bu guruh topilmadi.", show_alert=True)
        return
    await state.update_data(group_number=group)

    today = datetime.now().strftime("%Y-%m-%d")
    await safe_edit(callback.message, 
        f"📋 *Test belgilash*\n"
        f"━━━━━━━━━━━━━━━━━━━━\n\n"
        f"✅ *Guruh:* `{group}`\n\n"
        f"📅 *2-qadam: Boshlanish sanasini kiriting*\n\n"
        f"Format: `YYYY-MM-DD`\n"
        f"Masalan: `{today}`\n\n"
        f"_(Bugungi sana: {datetime.now().strftime('%d.%m.%Y')})_",
        parse_mode="Markdown",
        reply_markup=InlineKeyboardMarkup(inline_keyboard=[
            [InlineKeyboardButton(text=f"📅 Bugun ({today})", callback_data=f"adm_sdate:{today}")],
            [InlineKeyboardButton(text="❌ Bekor qilish", callback_data="go_home")],
        ]),
    )
    await state.set_state(NewTestStates.waiting_start_date)
    await callback.answer()


@router.callback_query(NewTestStates.waiting_start_date, F.data.startswith("adm_sdate:"))
async def adm_quick_start_date(callback: CallbackQuery, state: FSMContext):
    date_val = callback.data.split(":", 1)[1]
    await state.update_data(start_date=date_val)
    await _ask_start_time(callback.message, state, date_val, edit=True)
    await callback.answer()


@router.message(NewTestStates.waiting_start_date)
async def adm_type_start_date(message: Message, state: FSMContext):
    val = message.text.strip()
    if not re.fullmatch(r"\d{4}-\d{2}-\d{2}", val):
        await message.answer(
            "⚠️ Sana noto'g'ri kiritildi.\n"
            "Format: `YYYY-MM-DD`\nMasalan: `2026-08-20`",
            parse_mode="Markdown",
        )
        return
    await state.update_data(start_date=val)
    await _ask_start_time(message, state, val)


async def _ask_start_time(target, state, date_val: str, edit: bool = False):
    data = await state.get_data()
    group = data.get("group_number", "")
    text = (
        f"📋 *Test belgilash*\n"
        f"━━━━━━━━━━━━━━━━━━━━\n\n"
        f"✅ *Guruh:* `{group}`\n"
        f"✅ *Boshlanish sanasi:* `{date_val}`\n\n"
        f"⏰ *3-qadam: Boshlanish VAQTINI kiriting*\n\n"
        f"Format: `HH:MM`\nMasalan: `09:00`"
    )
    kb = InlineKeyboardMarkup(inline_keyboard=[
        [
            InlineKeyboardButton(text="09:00", callback_data="adm_stime:09:00"),
            InlineKeyboardButton(text="11:00", callback_data="adm_stime:11:00"),
            InlineKeyboardButton(text="14:00", callback_data="adm_stime:14:00"),
        ],
        [InlineKeyboardButton(text="❌ Bekor qilish", callback_data="go_home")],
    ])
    if edit and isinstance(target, Message):
        await safe_edit(target, text, parse_mode="Markdown", reply_markup=kb)
    else:
        await target.answer(text, parse_mode="Markdown", reply_markup=kb)
    await state.set_state(NewTestStates.waiting_start_time)


@router.callback_query(NewTestStates.waiting_start_time, F.data.startswith("adm_stime:"))
async def adm_quick_start_time(callback: CallbackQuery, state: FSMContext):
    time_val = callback.data.split(":", 1)[1]
    await state.update_data(start_time=time_val)
    await _ask_end_date(callback.message, state, edit=True)
    await callback.answer()


@router.message(NewTestStates.waiting_start_time)
async def adm_type_start_time(message: Message, state: FSMContext):
    val = message.text.strip()
    if not re.fullmatch(r"\d{2}:\d{2}", val):
        await message.answer("⚠️ Vaqt noto'g'ri. Format: `HH:MM`\nMasalan: `09:00`", parse_mode="Markdown")
        return
    await state.update_data(start_time=val)
    await _ask_end_date(message, state)


async def _ask_end_date(target, state, edit: bool = False):
    data = await state.get_data()
    group = data.get("group_number", "")
    s_date = data.get("start_date", "")
    s_time = data.get("start_time", "")
    text = (
        f"📋 *Test belgilash*\n"
        f"━━━━━━━━━━━━━━━━━━━━\n\n"
        f"✅ *Guruh:* `{group}`\n"
        f"✅ *Boshlanish:* `{format_dt(s_date, s_time)}`\n\n"
        f"📅 *4-qadam: Tugash SANASINI kiriting*\n\n"
        f"Format: `YYYY-MM-DD`\nMasalan: `{s_date}`"
    )
    kb = InlineKeyboardMarkup(inline_keyboard=[
        [InlineKeyboardButton(text=f"📅 Xuddi shu kun ({s_date})", callback_data=f"adm_edate:{s_date}")],
        [InlineKeyboardButton(text="❌ Bekor qilish", callback_data="go_home")],
    ])
    if edit and isinstance(target, Message):
        await safe_edit(target, text, parse_mode="Markdown", reply_markup=kb)
    else:
        await target.answer(text, parse_mode="Markdown", reply_markup=kb)
    await state.set_state(NewTestStates.waiting_end_date)


@router.callback_query(NewTestStates.waiting_end_date, F.data.startswith("adm_edate:"))
async def adm_quick_end_date(callback: CallbackQuery, state: FSMContext):
    date_val = callback.data.split(":", 1)[1]
    await state.update_data(end_date=date_val)
    await _ask_end_time(callback.message, state, edit=True)
    await callback.answer()


@router.message(NewTestStates.waiting_end_date)
async def adm_type_end_date(message: Message, state: FSMContext):
    val = message.text.strip()
    if not re.fullmatch(r"\d{4}-\d{2}-\d{2}", val):
        await message.answer("⚠️ Sana noto'g'ri. Format: `YYYY-MM-DD`", parse_mode="Markdown")
        return
    await state.update_data(end_date=val)
    await _ask_end_time(message, state)


async def _ask_end_time(target, state, edit: bool = False):
    data = await state.get_data()
    group = data.get("group_number", "")
    s_date = data.get("start_date", "")
    s_time = data.get("start_time", "")
    e_date = data.get("end_date", "")
    text = (
        f"📋 *Test belgilash*\n"
        f"━━━━━━━━━━━━━━━━━━━━\n\n"
        f"✅ *Guruh:* `{group}`\n"
        f"✅ *Boshlanish:* `{format_dt(s_date, s_time)}`\n"
        f"✅ *Tugash sanasi:* `{e_date}`\n\n"
        f"⏰ *5-qadam: Tugash VAQTINI kiriting*\n\n"
        f"Format: `HH:MM`\nMasalan: `11:30`"
    )
    kb = InlineKeyboardMarkup(inline_keyboard=[
        [
            InlineKeyboardButton(text="11:00", callback_data="adm_etime:11:00"),
            InlineKeyboardButton(text="13:00", callback_data="adm_etime:13:00"),
            InlineKeyboardButton(text="17:00", callback_data="adm_etime:17:00"),
        ],
        [InlineKeyboardButton(text="❌ Bekor qilish", callback_data="go_home")],
    ])
    if edit and isinstance(target, Message):
        await safe_edit(target, text, parse_mode="Markdown", reply_markup=kb)
    else:
        await target.answer(text, parse_mode="Markdown", reply_markup=kb)
    await state.set_state(NewTestStates.waiting_end_time)


@router.callback_query(NewTestStates.waiting_end_time, F.data.startswith("adm_etime:"))
async def adm_quick_end_time(callback: CallbackQuery, state: FSMContext):
    time_val = callback.data.split(":", 1)[1]
    await state.update_data(end_time=time_val)
    await _ask_docx(callback.message, state, edit=True)
    await callback.answer()


@router.message(NewTestStates.waiting_end_time)
async def adm_type_end_time(message: Message, state: FSMContext):
    val = message.text.strip()
    if not re.fullmatch(r"\d{2}:\d{2}", val):
        await message.answer("⚠️ Vaqt noto'g'ri. Format: `HH:MM`", parse_mode="Markdown")
        return
    await state.update_data(end_time=val)
    await _ask_docx(message, state)


async def _ask_docx(target, state, edit: bool = False):
    data = await state.get_data()
    group    = data.get("group_number", "")
    s_date   = data.get("start_date", "")
    s_time   = data.get("start_time", "")
    e_date   = data.get("end_date", "")
    e_time   = data.get("end_time", "")
    text = (
        f"📋 *Test belgilash*\n"
        f"━━━━━━━━━━━━━━━━━━━━\n\n"
        f"✅ *Guruh:* `{group}`\n"
        f"✅ *Boshlanish:* `{format_dt(s_date, s_time)}`\n"
        f"✅ *Tugash:* `{format_dt(e_date, e_time)}`\n\n"
        f"📄 *6-qadam: DOCX faylni yuboring*\n\n"
        f"Fayl ichidagi format:\n"
        f"```\n"
        f"1. Savol matni?\n"
        f"A) Variant bir\n"
        f"B) To'g'ri variant+\n"
        f"C) Variant uch\n"
        f"D) Variant to'rt\n"
        f"```\n"
        f"To'g'ri javob variantning oxirida `+` belgisi bilan belgilanadi."
    )
    kb = InlineKeyboardMarkup(inline_keyboard=[
        [InlineKeyboardButton(text="❌ Bekor qilish", callback_data="go_home")]
    ])
    if edit and isinstance(target, Message):
        await safe_edit(target, text, parse_mode="Markdown", reply_markup=kb)
    else:
        await target.answer(text, parse_mode="Markdown", reply_markup=kb)
    await state.set_state(NewTestStates.waiting_file)


@router.message(NewTestStates.waiting_file, F.document)
async def adm_receive_docx(message: Message, state: FSMContext, bot: Bot):
    doc = message.document
    if not (doc.file_name or "").lower().endswith(".docx"):
        await message.answer("⚠️ Faqat `.docx` formatidagi fayl yuboring!")
        return

    data = await state.get_data()
    group   = data["group_number"]
    s_date  = data["start_date"]
    s_time  = data["start_time"]
    e_date  = data["end_date"]
    e_time  = data["end_time"]

    # Fayl nomidan fan nomi
    subject = doc.file_name.rsplit(".", 1)[0] if "." in doc.file_name else doc.file_name

    wait_msg = await message.answer("⏳ *Fayl o'qilmoqda...*", parse_mode="Markdown")

    try:
        file_info = await bot.get_file(doc.file_id)
        payload   = await bot.download_file(file_info.file_path)
        questions = await asyncio.to_thread(parse_docx_questions, payload.read())
    except Exception as e:
        log.error(f"DOCX o'qishda xato: {e}")
        await safe_edit(wait_msg, "❌ Faylni o'qishda xato yuz berdi. Qayta urinib ko'ring.")
        return

    if not questions:
        await safe_edit(wait_msg, 
            "⚠️ *Savollar topilmadi!*\n\n"
            "Iltimos, fayl formatini tekshiring:\n"
            "```\n1. Savol?\nA) Variant\nB) To'g'ri+\nC) ...\nD) ...\n```",
            parse_mode="Markdown",
        )
        return

    test_id = await asyncio.to_thread(db.create_test,
        group_number=group,
        title=subject,
        subject=subject,
        test_type="yakuniy",
        start_date=s_date,
        end_date=e_date,
        start_time=s_time,
        end_time=e_time,
    )

    for q in questions:
        opts = (q["options"] + ["—", "—", "—", "—"])[:4]
        await asyncio.to_thread(db.add_question,
            test_id=test_id,
            question_text=q["question_text"],
            a=opts[0], b=opts[1], c=opts[2], d=opts[3],
            correct=q["correct"],
        )

    await state.clear()

    await safe_edit(wait_msg, 
        f"✅ *Test muvaffaqiyatli yuklandi!*\n"
        f"━━━━━━━━━━━━━━━━━━━━\n\n"
        f"📚 *Fan:* {subject}\n"
        f"👥 *Guruh:* {group}\n"
        f"🔢 *Savollar soni:* {len(questions)} ta\n"
        f"⏰ *Boshlanish:* {format_dt(s_date, s_time)}\n"
        f"⏰ *Tugash:* {format_dt(e_date, e_time)}\n"
        f"🆔 *Test ID:* `{test_id}`\n\n"
        f"📢 Endi guruh o'quvchilariga bildirishnoma yuborishni xohlaysizmi?",
        parse_mode="Markdown",
        reply_markup=InlineKeyboardMarkup(inline_keyboard=[
            [InlineKeyboardButton(
                text="📢 Bildirishnoma yuborish",
                callback_data=f"adm_notify:{test_id}"
            )],
            [InlineKeyboardButton(text="🏠 Bosh menyu", callback_data="go_home")],
        ]),
    )


@router.message(NewTestStates.waiting_file)
async def adm_file_wrong_type(message: Message):
    await message.answer("⚠️ Iltimos, faqat `.docx` faylini yuboring!")


# ══════════════════════════════════════════════════════════════════
#              ADMIN: BILDIRISHNOMA YUBORISH
# ══════════════════════════════════════════════════════════════════

@router.callback_query(F.data.startswith("adm_notify:"))
async def adm_send_notification(callback: CallbackQuery, bot: Bot):
    if not is_admin(callback.from_user.id):
        await callback.answer("🚫 Ruxsat yo'q!", show_alert=True)
        return

    test_id = int(callback.data.split(":", 1)[1])
    test = await asyncio.to_thread(db.get_test, test_id)
    if not test:
        await callback.answer("Test topilmadi!", show_alert=True)
        return

    students = await asyncio.to_thread(db.get_students_by_group, test["group_number"])
    if not students:
        await safe_edit(callback.message, 
            "⚠️ Bu guruhda hali ro'yxatdan o'tgan o'quvchilar yo'q.",
            reply_markup=kb_back_home(),
        )
        await callback.answer()
        return

    q_count = len(await asyncio.to_thread(db.get_questions, test_id))
    s_date  = test["start_date"] or test["test_date"] or ""
    e_date  = test["end_date"] or test["test_date"] or ""
    s_time  = test["start_time"] or "00:00"
    e_time  = test["end_time"] or "23:59"

    notif_text = (
        f"🔔 *Yangi test e'lon qilindi!*\n"
        f"━━━━━━━━━━━━━━━━━━━━\n\n"
        f"📚 *Fan:* {test['subject'] or test['title']}\n"
        f"👥 *Guruh:* {test['group_number']}\n"
        f"🔢 *Savollar soni:* {q_count} ta\n"
        f"⏰ *Boshlanish:* {format_dt(s_date, s_time)}\n"
        f"⏰ *Tugash:* {format_dt(e_date, e_time)}\n\n"
        f"📋 Testni ishlash uchun *Topshiriqlar* tugmasini bosing."
    )

    sent = 0
    failed = 0
    for student in students:
        try:
            await bot.send_message(
                student["user_id"],
                notif_text,
                parse_mode="Markdown",
                reply_markup=InlineKeyboardMarkup(inline_keyboard=[
                    [InlineKeyboardButton(text="📋 Topshiriqlarni ko'rish", callback_data="std_tasks")]
                ]),
            )
            sent += 1
            await asyncio.sleep(0.05)  # Flood limit
        except Exception as e:
            log.warning(f"Bildirishnoma yuborilmadi {student['user_id']}: {e}")
            failed += 1

    await safe_edit(callback.message, 
        f"📢 *Bildirishnoma yuborildi!*\n\n"
        f"✅ Yuborildi: *{sent}* ta o'quvchiga\n"
        f"❌ Yuborilmadi: *{failed}* ta (bot bloklamagan)\n\n"
        f"O'quvchilar testni *Topshiriqlar* bo'limida ko'radi.",
        parse_mode="Markdown",
        reply_markup=kb_back_home(),
    )
    await callback.answer("✅ Bildirishnoma yuborildi!")


# ══════════════════════════════════════════════════════════════════
#              ADMIN: NATIJALAR VA TESTLAR RO'YXATI
# ══════════════════════════════════════════════════════════════════

@router.callback_query(F.data == "adm_results")
async def adm_results(callback: CallbackQuery):
    if not is_admin(callback.from_user.id):
        await callback.answer("🚫 Ruxsat yo'q!", show_alert=True)
        return

    tests = await asyncio.to_thread(db.get_all_recent_tests, 10)
    if not tests:
        await safe_edit(callback.message, 
            "📊 *Natijalar*\n\n"
            "Hali hech qanday test yaratilmagan.",
            parse_mode="Markdown",
            reply_markup=kb_back_home(),
        )
        await callback.answer()
        return

    buttons = []
    for t in tests:
        cnt = await asyncio.to_thread(db.get_test_result_count, t["test_id"])
        s_date = t["start_date"] or t["test_date"] or ""
        label = f"📝 {t['subject'] or t['title']} | {s_date} | {cnt} natija"
        buttons.append([InlineKeyboardButton(
            text=label[:60],
            callback_data=f"adm_res_detail:{t['test_id']}"
        )])
    buttons.append([InlineKeyboardButton(text="🏠 Bosh menyu", callback_data="go_home")])

    await safe_edit(callback.message, 
        "📊 *Natijalar — Testlar ro'yxati*\n"
        "━━━━━━━━━━━━━━━━━━━━\n\n"
        "Batafsil ko'rmoqchi bo'lgan testni tanlang:",
        parse_mode="Markdown",
        reply_markup=InlineKeyboardMarkup(inline_keyboard=buttons),
    )
    await callback.answer()


@router.callback_query(F.data.startswith("adm_res_detail:"))
async def adm_result_detail(callback: CallbackQuery):
    if not is_admin(callback.from_user.id):
        await callback.answer("🚫 Ruxsat yo'q!", show_alert=True)
        return

    test_id = int(callback.data.split(":", 1)[1])
    test = await asyncio.to_thread(db.get_test, test_id)
    if not test:
        await callback.answer("Test topilmadi!", show_alert=True)
        return

    results = await asyncio.to_thread(db.get_results_for_test, test_id)
    q_count = len(await asyncio.to_thread(db.get_questions, test_id))

    lines = [
        f"📊 *{test['subject'] or test['title']}*",
        f"━━━━━━━━━━━━━━━━━━━━",
        f"👥 Guruh: `{test['group_number']}`",
        f"📅 Sana: `{test['start_date'] or test['test_date']}`",
        f"🔢 Savollar: {q_count} ta",
        f"📝 Topshirganlar: {len(results)} ta\n",
    ]

    if results:
        lines.append("🏆 *Natijalar (yuqorisidan past):*")
        for i, r in enumerate(results, 1):
            pct = round(r["correct_count"] / r["total_count"] * 100)
            m = medal(i)
            lines.append(f"{m} {r['full_name']} — {r['correct_count']}/{r['total_count']} ({pct}%)")
    else:
        lines.append("_Hali hech kim topshirmadi._")

    text = "\n".join(lines)
    # Telegram 4096 belgi chekovi
    if len(text) > 4000:
        text = text[:4000] + "\n\n_... (ro'yxat qisqartirildi)_"

    await safe_edit(callback.message, 
        text,
        parse_mode="Markdown",
        reply_markup=InlineKeyboardMarkup(inline_keyboard=[
            [InlineKeyboardButton(text="🔙 Natijalar", callback_data="adm_results")],
            [InlineKeyboardButton(text="🏠 Bosh menyu", callback_data="go_home")],
        ]),
    )
    await callback.answer()


@router.callback_query(F.data == "adm_tests_list")
async def adm_tests_list(callback: CallbackQuery):
    if not is_admin(callback.from_user.id):
        await callback.answer("🚫 Ruxsat yo'q!", show_alert=True)
        return

    tests = await asyncio.to_thread(db.get_all_recent_tests, 15)
    if not tests:
        await safe_edit(callback.message, 
            "📄 *Testlar ro'yxati*\n\nHali test yaratilmagan.",
            parse_mode="Markdown",
            reply_markup=kb_back_home(),
        )
        await callback.answer()
        return

    lines = ["📄 *Testlar ro'yxati (oxirgi 15)*", "━━━━━━━━━━━━━━━━━━━━"]
    for t in tests:
        s_date = t["start_date"] or t["test_date"] or ""
        e_date = t["end_date"] or ""
        s_time = t["start_time"] or "—"
        e_time = t["end_time"] or "—"
        status = "🟢 Faol" if t["is_active"] else "🔴 Yopiq"
        q_cnt  = len(await asyncio.to_thread(db.get_questions, t["test_id"]))
        lines.append(
            f"\n{status} *{t['subject'] or t['title']}*\n"
            f"  👥 {t['group_number']}\n"
            f"  ⏰ {format_dt(s_date, s_time)} → {format_dt(e_date, e_time)}\n"
            f"  🔢 {q_cnt} savol | 🆔 ID: `{t['test_id']}`"
        )

    text = "\n".join(lines)
    if len(text) > 4000:
        text = text[:4000] + "\n_..._"

    await safe_edit(callback.message, 
        text,
        parse_mode="Markdown",
        reply_markup=kb_back_home(),
    )
    await callback.answer()


@router.callback_query(F.data == "adm_students")
async def adm_students(callback: CallbackQuery):
    if not is_admin(callback.from_user.id):
        await callback.answer("🚫 Ruxsat yo'q!", show_alert=True)
        return

    total = await asyncio.to_thread(db.get_students_count, )
    lines = [f"👥 *O'quvchilar ro'yxati*", "━━━━━━━━━━━━━━━━━━━━", f"\n📊 Jami: *{total}* ta o'quvchi\n"]
    for g in ALLOWED_GROUPS:
        cnt = await asyncio.to_thread(db.get_students_count, g)
        lines.append(f"  • `{g}`: *{cnt}* ta")

    await safe_edit(callback.message, 
        "\n".join(lines),
        parse_mode="Markdown",
        reply_markup=kb_back_home(),
    )
    await callback.answer()


@router.callback_query(F.data == "adm_help")
async def adm_help(callback: CallbackQuery):
    groups = "\n".join(f"  • `{g}`" for g in ALLOWED_GROUPS)
    await safe_edit(callback.message, 
        "❓ *Admin Yordam*\n"
        "━━━━━━━━━━━━━━━━━━━━\n\n"
        "📋 *Test belgilash* — yangi test yaratish:\n"
        "  1. Guruhni tanlang\n"
        "  2. Boshlanish sanasi va vaqtini kiriting\n"
        "  3. Tugash sanasi va vaqtini kiriting\n"
        "  4. DOCX faylni yuboring\n\n"
        "📄 *DOCX format:*\n"
        "```\n1. Savol?\nA) Variant\nB) To'g'ri+\nC) ...\nD) ...\n```\n"
        "`+` belgisi to'g'ri javobni bildiradi\n\n"
        "📢 *Bildirishnoma* — test yuklanganidan keyin guruh o'quvchilariga xabar yuboriladi\n\n"
        f"👥 *Faol guruhlar:*\n{groups}",
        parse_mode="Markdown",
        reply_markup=kb_back_home(),
    )
    await callback.answer()


# ══════════════════════════════════════════════════════════════════
#              O'QUVCHI: TOPSHIRIQLAR (FAOL TESTLAR)
# ══════════════════════════════════════════════════════════════════

@router.callback_query(F.data == "std_tasks")
async def std_tasks(callback: CallbackQuery):
    user_id = callback.from_user.id
    student = await asyncio.to_thread(db.get_student, user_id)
    if not student:
        await safe_edit(callback.message, 
            "⚠️ Siz hali ro'yxatdan o'tmagansiz.\n/start bosing.",
            reply_markup=kb_back_home(),
        )
        await callback.answer()
        return

    active_tests = await asyncio.to_thread(db.get_active_tests_list_for_group, student["group_number"])

    if not active_tests:
        await safe_edit(callback.message, 
            "📋 *Topshiriqlar*\n"
            "━━━━━━━━━━━━━━━━━━━━\n\n"
            "📭 Hozircha sizning guruhingiz uchun faol test yo'q.\n\n"
            "_Test e'lon qilinganida bildirishnoma olasiz._",
            parse_mode="Markdown",
            reply_markup=kb_back_home(),
        )
        await callback.answer()
        return

    buttons = []
    for t in active_tests:
        already = await asyncio.to_thread(db.has_taken_test, t["test_id"], user_id)
        q_cnt   = len(await asyncio.to_thread(db.get_questions, t["test_id"]))
        s_date  = t["start_date"] or t["test_date"] or ""
        e_time  = t["end_time"] or "23:59"
        e_date  = t["end_date"] or s_date

        status_emoji = "✅" if already else "📝"
        label = f"{status_emoji} {t['subject'] or t['title']} | {q_cnt} savol | tugash: {e_date} {e_time}"
        buttons.append([InlineKeyboardButton(
            text=label[:64],
            callback_data=f"std_task_detail:{t['test_id']}"
        )])

    buttons.append([InlineKeyboardButton(text="🏠 Bosh menyu", callback_data="go_home")])

    await safe_edit(callback.message, 
        "📋 *Topshiriqlar*\n"
        "━━━━━━━━━━━━━━━━━━━━\n\n"
        "Quyida sizning guruhingiz uchun faol testlar ko'rsatilgan.\n"
        "Testni boshlash uchun tanlang:",
        parse_mode="Markdown",
        reply_markup=InlineKeyboardMarkup(inline_keyboard=buttons),
    )
    await callback.answer()


@router.callback_query(F.data.startswith("std_task_detail:"))
async def std_task_detail(callback: CallbackQuery):
    user_id = callback.from_user.id
    test_id = int(callback.data.split(":", 1)[1])
    test    = await asyncio.to_thread(db.get_test, test_id)

    if not test:
        await callback.answer("Test topilmadi!", show_alert=True)
        return

    questions = await asyncio.to_thread(db.get_questions, test_id)
    already   = await asyncio.to_thread(db.has_taken_test, test_id, user_id)
    s_date    = test["start_date"] or test["test_date"] or ""
    e_date    = test["end_date"] or test["test_date"] or ""
    s_time    = test["start_time"] or "00:00"
    e_time    = test["end_time"] or "23:59"

    if already:
        # Natijani ko'rsatamiz
        results = await asyncio.to_thread(db.get_results_for_test, test_id)
        my_result = next((r for r in results if r["user_id"] == user_id), None)
        if my_result:
            pct   = round(my_result["correct_count"] / my_result["total_count"] * 100)
            grade = grade_emoji(pct)
            # Reytingdagi o'rni
            rank  = next((i for i, r in enumerate(results, 1) if r["user_id"] == user_id), "—")
            await safe_edit(callback.message, 
                f"✅ *Siz bu testni topshirgansiz*\n"
                f"━━━━━━━━━━━━━━━━━━━━\n\n"
                f"📚 *Fan:* {test['subject'] or test['title']}\n"
                f"📊 *Natija:* {my_result['correct_count']}/{my_result['total_count']} ({pct}%)\n"
                f"🎓 *Baho:* {grade}\n"
                f"🏆 *Reyting:* {medal(rank) if isinstance(rank, int) else rank} o'rin\n\n"
                f"_Qayta topshirib bo'lmaydi._",
                parse_mode="Markdown",
                reply_markup=kb_back_home_and_tasks(),
            )
        else:
            await safe_edit(callback.message, 
                "✅ Siz bu testni allaqachon topshirgansiz.",
                reply_markup=kb_back_home_and_tasks(),
            )
        await callback.answer()
        return

    await safe_edit(callback.message, 
        f"📝 *{test['subject'] or test['title']}*\n"
        f"━━━━━━━━━━━━━━━━━━━━\n\n"
        f"👥 *Guruh:* {test['group_number']}\n"
        f"🔢 *Savollar:* {len(questions)} ta\n"
        f"⏰ *Boshlanish:* {format_dt(s_date, s_time)}\n"
        f"⏰ *Tugash:* {format_dt(e_date, e_time)}\n\n"
        f"⚠️ *Diqqat!* Test bir marta topshiriladi.\n"
        f"Boshlashga tayyormisiz?",
        parse_mode="Markdown",
        reply_markup=kb_test_action(test_id),
    )
    await callback.answer()


# ══════════════════════════════════════════════════════════════════
#              O'QUVCHI: TESTNI ISHLASH
# ══════════════════════════════════════════════════════════════════

@router.callback_query(F.data.startswith("start_test:"))
async def start_test(callback: CallbackQuery, state: FSMContext):
    user_id = callback.from_user.id
    test_id = int(callback.data.split(":", 1)[1])

    student = await asyncio.to_thread(db.get_student, user_id)
    if not student:
        await callback.answer("Avval ro'yxatdan o'ting: /start", show_alert=True)
        return

    # Vaqt oralig'ini tekshirish
    test = await asyncio.to_thread(db.get_test, test_id)
    if not test:
        await callback.answer("Test topilmadi!", show_alert=True)
        return

    now = datetime.now()
    now_dt = now.strftime("%Y-%m-%d %H:%M")
    s_date = test["start_date"] or test["test_date"] or ""
    e_date = test["end_date"] or test["test_date"] or ""
    s_time = test["start_time"] or "00:00"
    e_time = test["end_time"] or "23:59"
    start_dt = f"{s_date} {s_time}"
    end_dt   = f"{e_date} {e_time}"

    if now_dt < start_dt:
        await callback.answer(
            f"⏰ Test hali boshlanmagan!\nBoshlanish: {format_dt(s_date, s_time)}",
            show_alert=True,
        )
        return

    if now_dt > end_dt:
        await callback.answer(
            f"⏰ Test vaqti o'tib ketdi!\nTugash: {format_dt(e_date, e_time)}",
            show_alert=True,
        )
        return

    if await asyncio.to_thread(db.has_taken_test, test_id, user_id):
        await callback.answer("✅ Siz bu testni allaqachon topshirgansiz!", show_alert=True)
        return

    questions = await asyncio.to_thread(db.get_questions, test_id)
    if not questions:
        await callback.answer("Bu testda hali savollar yo'q.", show_alert=True)
        return

    await state.update_data(
        test_id=test_id,
        questions=[dict(q) for q in questions],
        current_index=0,
        correct_count=0,
    )
    await state.set_state(TakeTestStates.answering)

    await safe_edit(callback.message, 
        f"🚀 *Test boshlandi!*\n\n"
        f"📚 *Fan:* {test['subject'] or test['title']}\n"
        f"🔢 *Savollar:* {len(questions)} ta\n"
        f"⏰ *Tugash vaqti:* {format_dt(e_date, e_time)}\n\n"
        f"Har bir savolni diqqat bilan o'qing.",
        parse_mode="Markdown",
    )
    await _send_question(callback.message, state)
    await callback.answer()


async def _send_question(message: Message, state: FSMContext):
    data = await state.get_data()
    idx = data["current_index"]
    questions = data["questions"]
    q = questions[idx]
    total = len(questions)

    bar = progress_bar(idx + 1, total)

    text = (
        f"❓ *Savol {idx + 1}/{total}*\n"
        f"`{bar}`\n\n"
        f"{q['question_text']}\n\n"
        f"🅰️  {q['option_a']}\n"
        f"🅱️  {q['option_b']}\n"
        f"🅲️  {q['option_c']}\n"
        f"🅳️  {q['option_d']}"
    )

    await message.answer(text, parse_mode="Markdown", reply_markup=kb_answers())


@router.callback_query(TakeTestStates.answering, F.data.startswith("ans_"))
async def take_answer(callback: CallbackQuery, state: FSMContext, bot: Bot):
    chosen = callback.data.split("_")[1]
    data   = await state.get_data()
    idx    = data["current_index"]
    q      = data["questions"][idx]
    correct_count = data["correct_count"]

    is_correct = chosen == q["correct_option"]
    if is_correct:
        correct_count += 1

    idx += 1
    await state.update_data(current_index=idx, correct_count=correct_count)

    # Javob qabul qilindi — eski tugmalarni olib tashlaymiz
    await callback.message.edit_reply_markup(reply_markup=None)

    if is_correct:
        await callback.answer("✅ To'g'ri javob!")
    else:
        correct_letter = q["correct_option"]
        correct_text   = q[f"option_{correct_letter.lower()}"]
        await callback.answer(f"❌ Noto'g'ri! To'g'ri: {correct_letter}) {correct_text}", show_alert=True)

    questions = data["questions"]
    total = len(questions)

    if idx >= total:
        # Test tugadi
        test_id = data["test_id"]
        user_id = callback.from_user.id
        await asyncio.to_thread(db.save_result, test_id, user_id, correct_count, total)

        pct   = round(correct_count / total * 100)
        grade = grade_emoji(pct)
        bar   = progress_bar(correct_count, total)

        # Leaderboard
        leaders = await asyncio.to_thread(db.get_leaderboard_for_test, test_id, 5)
        lb_lines = []
        for i, row in enumerate(leaders, 1):
            p = round(row["correct_count"] / row["total_count"] * 100)
            lb_lines.append(f"{medal(i)} {row['full_name']} — {p}%")
        lb_text = "\n".join(lb_lines) if lb_lines else "_Hali kimdir yo'q_"

        await state.clear()

        await callback.message.answer(
            f"🏁 *Test yakunlandi!*\n"
            f"━━━━━━━━━━━━━━━━━━━━\n\n"
            f"📊 *Natija:* {correct_count}/{total}\n"
            f"`{bar}`\n"
            f"🎓 *Baho:* {grade}\n\n"
            f"🏆 *Guruh reytingi:*\n{lb_text}\n\n"
            f"_Natijangiz saqlandi._",
            parse_mode="Markdown",
            reply_markup=kb_back_home_and_tasks(),
        )

        # Adminga xabar
        student = await asyncio.to_thread(db.get_student, user_id)
        test    = await asyncio.to_thread(db.get_test, test_id)
        for admin_id in ADMIN_IDS:
            try:
                await bot.send_message(
                    admin_id,
                    f"🆕 *Yangi natija!*\n\n"
                    f"👤 {student['full_name']} ({student['group_number']})\n"
                    f"📚 {test['subject'] or test['title']}\n"
                    f"📊 {correct_count}/{total} ({pct}%) — {grade}",
                    parse_mode="Markdown",
                )
            except Exception:
                pass
    else:
        await _send_question(callback.message, state)


# ══════════════════════════════════════════════════════════════════
#              O'QUVCHI: PROFIL VA NATIJALAR
# ══════════════════════════════════════════════════════════════════

@router.callback_query(F.data == "std_profile")
async def std_profile(callback: CallbackQuery):
    student = await asyncio.to_thread(db.get_student, callback.from_user.id)
    if not student:
        await safe_edit(callback.message, 
            "⚠️ Siz hali ro'yxatdan o'tmagansiz. /start bosing.",
            reply_markup=kb_back_home(),
        )
        await callback.answer()
        return

    stats = await asyncio.to_thread(db.get_student_stats, callback.from_user.id)
    await safe_edit(callback.message, 
        f"👤 *Mening profilim*\n"
        f"━━━━━━━━━━━━━━━━━━━━\n\n"
        f"📝 *F.I.O:* {student['full_name']}\n"
        f"🎓 *Guruh:* `{student['group_number']}`\n"
        f"🆔 *Pasport:* `{student['passport']}`\n\n"
        f"━━━━━━━━━━━━━━━━━━━━\n"
        f"📊 *Statistika:*\n"
        f"  🧪 Ishlangan testlar: *{stats['tests_taken']}* ta\n"
        f"  📈 O'rtacha ball: *{stats['avg_percent']}%*\n"
        f"  🏆 Eng yaxshi natija: *{stats['best_percent']}%*\n"
        f"  🕐 So'nggi natija: *{stats['last_percent']}%*",
        parse_mode="Markdown",
        reply_markup=kb_back_home(),
    )
    await callback.answer()


@router.callback_query(F.data == "std_results")
async def std_results(callback: CallbackQuery):
    user_id = callback.from_user.id
    student = await asyncio.to_thread(db.get_student, user_id)
    if not student:
        await safe_edit(callback.message, 
            "⚠️ Siz hali ro'yxatdan o'tmagansiz. /start bosing.",
            reply_markup=kb_back_home(),
        )
        await callback.answer()
        return

    results = await asyncio.to_thread(db.get_student_results, user_id)
    if not results:
        await safe_edit(callback.message, 
            "📊 *Natijalarim*\n\n"
            "Siz hali hech qanday test topshirmagansiz.\n"
            "📋 *Topshiriqlar* bo'limiga o'ting.",
            parse_mode="Markdown",
            reply_markup=kb_back_home_and_tasks(),
        )
        await callback.answer()
        return

    lines = [
        "📊 *Natijalarim*",
        "━━━━━━━━━━━━━━━━━━━━",
    ]
    for i, r in enumerate(results[:10], 1):
        pct = round(r["correct_count"] / r["total_count"] * 100)
        lines.append(
            f"\n{i}. *{r['subject'] or r['title']}*\n"
            f"   📅 {r['test_date']} | {r['correct_count']}/{r['total_count']} ({pct}%)"
        )

    await safe_edit(callback.message, 
        "\n".join(lines),
        parse_mode="Markdown",
        reply_markup=kb_back_home(),
    )
    await callback.answer()


@router.callback_query(F.data == "std_help")
async def std_help(callback: CallbackQuery):
    await safe_edit(callback.message, 
        "❓ *Yordam*\n"
        "━━━━━━━━━━━━━━━━━━━━\n\n"
        "📋 *Topshiriqlar* — faol testlar ro'yxati\n"
        "📊 *Natijalarim* — o'tgan testlaringiz natijalari\n"
        "👤 *Profilim* — shaxsiy ma'lumotlaringiz\n\n"
        "🔔 *Test e'lon qilinganida siz avtomatik bildirishnoma olasiz.*\n\n"
        "⚠️ Har bir test faqat bir marta topshiriladi!\n\n"
        "_Muammo bo'lsa o'qituvchingizga murojaat qiling._",
        parse_mode="Markdown",
        reply_markup=kb_back_home(),
    )
    await callback.answer()


# ══════════════════════════════════════════════════════════════════
#              QO'SHIMCHA BUYRUQLAR
# ══════════════════════════════════════════════════════════════════

@router.message(Command("help"))
async def cmd_help(message: Message):
    if is_admin(message.from_user.id):
        await message.answer(
            "🛠️ *Admin buyruqlari:*\n\n"
            "/start — Bosh menyu\n"
            "/help  — Yordam\n\n"
            "_Barcha amallar inline tugmalar orqali amalga oshiriladi._",
            parse_mode="Markdown",
        )
    else:
        await message.answer(
            "❓ *Yordam:*\n\n"
            "/start — Bosh menyu\n"
            "/help  — Yordam\n\n"
            "_Testlarni ko'rish uchun 📋 Topshiriqlar tugmasini bosing._",
            parse_mode="Markdown",
        )


@router.message()
async def fallback(message: Message):
    """Noma'lum xabarlar uchun."""
    if is_admin(message.from_user.id):
        await show_main_menu(message, message.from_user.id)
    elif await asyncio.to_thread(db.is_registered, message.from_user.id):
        await show_main_menu(message, message.from_user.id)


# ══════════════════════════════════════════════════════════════════
#                    ISHGA TUSHIRISH
# ══════════════════════════════════════════════════════════════════
from aiogram.types import ErrorEvent
import os

@router.errors()
async def global_error_handler(event: ErrorEvent):
    log.error(f"Kutilmagan xatolik yuz berdi: {event.exception}", exc_info=True)


async def main():
    await asyncio.to_thread(db.init_db)
    bot = Bot(token=BOT_TOKEN)
    dp  = Dispatcher(storage=MemoryStorage())
    dp.include_router(router)
    log.info("✅ Bot ishga tushdi!")

    # Render.com yoki boshqa serverda webhook rejimida ishlash
    RENDER_URL = os.environ.get("RENDER_EXTERNAL_URL")
    PORT = int(os.environ.get("PORT", 10000))

    if RENDER_URL:
        # ═══ WEBHOOK REJIMI (Server uchun) ═══
        from aiohttp import web
        from aiogram.webhook.aiohttp_server import SimpleRequestHandler, setup_application

        WEBHOOK_PATH = f"/webhook/{BOT_TOKEN}"
        WEBHOOK_URL  = f"{RENDER_URL}{WEBHOOK_PATH}"

        await bot.set_webhook(
            url=WEBHOOK_URL,
            drop_pending_updates=True,
            allowed_updates=["message", "callback_query"],
        )
        log.info(f"🌐 Webhook o'rnatildi: {WEBHOOK_URL}")

        app = web.Application()
        handler = SimpleRequestHandler(dispatcher=dp, bot=bot)
        handler.register(app, path=WEBHOOK_PATH)
        setup_application(app, dp, bot=bot)

        runner = web.AppRunner(app)
        await runner.setup()
        site = web.TCPSite(runner, host="0.0.0.0", port=PORT)
        await site.start()
        log.info(f"🚀 Web server {PORT}-portda ishga tushdi!")

        # Serverni to'xtatmaslik uchun cheksiz kutish
        await asyncio.Event().wait()
    else:
        # ═══ POLLING REJIMI (Lokal kompyuter uchun) ═══
        await bot.delete_webhook(drop_pending_updates=True)
        await dp.start_polling(bot, allowed_updates=["message", "callback_query"])


if __name__ == "__main__":
    asyncio.run(main())
