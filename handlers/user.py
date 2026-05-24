import os
import re
import glob
from io import BytesIO
from datetime import datetime
from config import ADMINS

from aiogram import Router, F, types, Bot
from aiogram.filters import CommandStart
from aiogram.fsm.context import FSMContext
from aiogram.types import (
    InlineKeyboardMarkup, InlineKeyboardButton,
    ReplyKeyboardMarkup, KeyboardButton, ReplyKeyboardRemove,
)

from PIL import Image, ImageDraw, ImageFont
import qrcode

from database import get_session, User, Parcel, Review, get_setting_value
from keyboards import get_main_kb, get_lang_kb, get_faq_kb, get_review_kb
from states import (
    CalcState, UserAddParcelState, UserMassAddParcelState,
    RegistrationState, EditProfileState, UserChatState,
)

from texts import MESSAGES
import aiohttp # Если нет, установите: pip install aiohttp
from datetime import datetime, timedelta
from states import ClaimParcelState


TOKEN_17TRACK = "3E62ED29EF04382A44C343936CC49988"


router = Router()

# =======================================================
# ⚙️ КОНСТАНТЫ
# =======================================================
DAILY_TRACK_LIMIT = 100   # максимум трек-кодов в сутки

SUBSCRIPTION_LIST = [
    {
        "check_id": "@chillbrojon",
        "button_url": "https://t.me/chillbrojon",
        "name": "📢 Канали хабарҳо",
        "desc": "Хабарҳои муҳим оиди борҳо",
    }
]

IMG_START   = "AgACAgIAAxkBAAICxWlX66GhoYdoUAlsw_bVzB3WSv6rAAIpDmsbl9LASm4oWEIaEWVIAQADAgADeQADOAQ"
IMG_PROFILE = "AgACAgIAAxkBAAIC0WlX7ZwvikXgjXiinsV1CSQvzFm5AAJADmsbl9LAShAxsFLpanpaAQADAgADdwADOAQ"
IMG_CALC    = "AgACAgIAAxkBAAICv2lX64yrbNxvmqmXbhbaIESOIztAAAIgDmsbl9LASkQFF7pojiJGAQADAgADeQADOAQ"
IMG_INFO    = "AgACAgIAAxkBAAICw2lX65xyoDaup4LUVzklWhaH_SDKAAIoDmsbl9LASjFHxjFY8hLkAQADAgADeQADOAQ"

# Список городов (легко расширить)
REGIONS = {
    'tg': {
        "Душанбе": "🏙 Душанбе",
        "НТМ":     "🏛 НТМ",
        "Хатлон":  "🌄 Хатлон",
        "Суғд":    "🏔 Суғд",
        "ВМКБ":    "🏔 ВМКБ",
    },
    'ru': {
        "Душанбе": "🏙 Душанбе",
        "НТМ":     "🏛 РРП",
        "Хатлон":  "🌄 Хатлон",
        "Суғд":    "🏔 Согд",
        "ВМКБ":    "🏔 ГБАО",
    },
}

CITIES_BY_REGION = {
    "Душанбе": ["Душанбе"],
    "НТМ":    ["Ҳисор", "Турсунзода", "Шаҳринав", "Рӯдакӣ", "Ваҳдат"],
    "Хатлон": ["Бохтар", "Кӯлоб", "Данғара", "Ховалинг", "Ёвон", "Восеъ"],
    "Суғд":   ["Хуҷанд", "Истаравшан", "Бӯстон", "Исфара", "Конибодом", "Б.Ғафуров", "Ҷ.Расулов"],
    "ВМКБ":   ["Хоруғ", "Ишкошим", "Рӯшон", "Шуғнон", "Мурғоб"],
}


# =======================================================
# 🗂 EXCEL — СИНХРОНИЗАЦИЯ ПРОФИЛЯ
# =======================================================

def update_user_in_excel(client_code: str, new_phone: str = None,
                         new_city: str = None, new_address: str = None):
    """
    Находит строку пользователя по client_code во всех .xlsx файлах
    и обновляет телефон / город / адрес.
    Ищет колонки по заголовкам (любой язык).
    """
    try:
        import openpyxl
    except ImportError:
        print("⚠️ openpyxl не установлен — Excel не обновлён")
        return False

    PHONE_HEADERS   = {'phone', 'Phone', 'Телефон', 'телефон', 'tel', 'Tel', 'Тел'}
    CITY_HEADERS    = {'city', 'City', 'Шаҳр', 'Город', 'город', 'шаҳр'}
    ADDRESS_HEADERS = {'address', 'Address', 'Адрес', 'адрес', 'Суроға', 'суроға'}

    xlsx_files = glob.glob("*.xlsx") + glob.glob("**/*.xlsx", recursive=True)
    updated_any = False

    for path in xlsx_files:
        try:
            wb = openpyxl.load_workbook(path)
            file_changed = False

            for ws in wb.worksheets:
                # Строим карту заголовков {имя_колонки: индекс}
                headers: dict[str, int] = {}
                for col_idx in range(1, ws.max_column + 1):
                    h = ws.cell(1, col_idx).value
                    if h:
                        headers[str(h).strip()] = col_idx

                # Ищем строку с нашим client_code
                for row_idx in range(2, ws.max_row + 1):
                    for col_idx in range(1, ws.max_column + 1):
                        cell_val = ws.cell(row_idx, col_idx).value
                        if cell_val and str(cell_val).strip() == client_code.strip():
                            # Нашли — обновляем нужные поля
                            for h_name, col_num in headers.items():
                                if new_phone and h_name in PHONE_HEADERS:
                                    ws.cell(row_idx, col_num).value = new_phone
                                    file_changed = True
                                if new_city and h_name in CITY_HEADERS:
                                    ws.cell(row_idx, col_num).value = new_city
                                    file_changed = True
                                if new_address and h_name in ADDRESS_HEADERS:
                                    ws.cell(row_idx, col_num).value = new_address
                                    file_changed = True

            if file_changed:
                wb.save(path)
                updated_any = True
                print(f"✅ Excel обновлён: {path}")

        except Exception as e:
            print(f"⚠️ Ошибка обновления Excel {path}: {e}")

    return updated_any


async def generate_dynamic_banner(title: str, subtitle: str = ""):
    """Генерирует баннер с поддержкой таджикских символов"""
    width, height = 1000, 500
    img = Image.new('RGB', (width, height), color='#121212')
    draw = ImageDraw.Draw(img)
    draw.rectangle([0, 0, 30, height], fill='#FF9800')

    try:
        # Убедитесь, что этот файл шрифта поддерживает таджикские буквы!
        font_path = "font.ttf"
        font_logo = ImageFont.truetype(font_path, 35)
        font_main = ImageFont.truetype(font_path, 75)
        font_sub = ImageFont.truetype(font_path, 45)
    except:
        font_logo = font_main = font_sub = ImageFont.load_default()

    draw.text((60, 40), "KAYON CARGO", font=font_logo, fill="#7f8c8d")
    draw.text((80, 180), title.upper(), font=font_main, fill="white")

    if subtitle:
        draw.text((80, 290), subtitle, font=font_sub, fill="#FF9800")

    draw.line([80, 275, 400, 275], fill="#555555", width=3)
    buf = BytesIO()
    img.save(buf, format="JPEG", quality=90)
    buf.seek(0)
    return buf


async def fetch_17track_info(track_code: str):
    headers = {"17token": TOKEN_17TRACK, "Content-Type": "application/json"}

    # Сначала регистрируем трек (чтобы система начала за ним следить)
    register_url = "https://api.17track.net/track/v2/register"
    data = [{"number": track_code}]

    async with aiohttp.ClientSession() as session:
        # Регистрация (17TRACK проигнорирует, если уже зарегистрирован)
        async with session.post(register_url, headers=headers, json=data) as resp:
            await resp.json()

        # Получаем данные на русском языке
        get_url = "https://api.17track.net/track/v2/get"
        async with session.post(get_url, headers=headers, json=data) as resp:
            result = await resp.json()

            if result.get("code") == 0 and result["data"]["accepted"]:
                track_info = result["data"]["accepted"][0]
                status = track_info.get("track", {}).get("z1", "Маълумот нест")  # Последнее событие

                # Попробуем найти последнее текстовое описание события
                events = track_info.get("track", {}).get("z0", [])
                if events:
                    last_event = events[0].get("z", "Дар роҳ")
                    time_event = events[0].get("a", "")
                    return f"📍 {last_event}\n🕒 Сана: {time_event}"

                return "📦 Бор қабул шуд, интизори маълумот..."
            return "📭 Трек-код ҳанӯз дар базаи Чин пайдо нашудааст."


# =======================================================
# ВСПОМОГАТЕЛЬНЫЕ ФУНКЦИИ
# =======================================================

async def check_subscription(user_id: int, bot: Bot) -> bool:
    for sub in SUBSCRIPTION_LIST:
        channel_id = sub.get("check_id")
        if not channel_id or channel_id == "skip":
            continue
        try:
            member = await bot.get_chat_member(chat_id=channel_id, user_id=user_id)
            if member.status not in ["creator", "administrator", "member"]:
                return False
        except Exception as e:
            print(f"⚠️ [check_subscription] cannot verify {channel_id}: {e}")
            return False
    return True


def get_sub_keyboard_local():
    rows = []
    for sub in SUBSCRIPTION_LIST:
        rows.append([InlineKeyboardButton(text=f"➕ {sub['name']}", url=sub['button_url'])])
    rows.append([InlineKeyboardButton(text="✅ Обуна шудам (Тасдиқ)", callback_data="check_subs")])
    return InlineKeyboardMarkup(inline_keyboard=rows)


def get_progress_bar(status: str) -> str:
    st = status.lower()
    if "склад" in st or "china" in st or "чин" in st:
        return "🇨🇳 [▓▓░░░░░░] 🇹🇯\n📍 <b>Марҳила:</b> Дар склад (Чин)"
    elif "выехал" in st or "роҳ" in st or "way" in st:
        return "🇨🇳 [▓▓▓▓▓░░░] 🇹🇯\n🚚 <b>Марҳила:</b> Дар роҳ"
    elif "душанбе" in st or "dush" in st:
        return "🇨🇳 [▓▓▓▓▓▓▓▓] 🇹🇯\n🏢 <b>Марҳила:</b> Расид ба Душанбе"
    elif "выдан" in st or "done" in st or "супорида" in st:
        return "✅ [БОМУВАФФАҚИЯТ СУПОРИДА ШУД]"
    else:
        return f"🔖 Статус: {status}"


async def check_if_menu_pressed(message: types.Message, state: FSMContext) -> bool:
    menu_icons = ["➕", "📦", "⚖️", "👤", "📍", "ℹ️", "📞"]
    if message.text and any(message.text.startswith(icon) for icon in menu_icons):
        await state.clear()
        await message.answer("🛑 Амалиёт бекор карда шуд. Лутфан тугмаро аз нав пахш кунед.")
        return True
    return False


async def show_main_menu(message: types.Message, lang: str = 'tg'):
    caption = (
        "🚛 <b>Kayon Cargo</b> — интиқоли боэътимод ва тез аз Чин ба Тоҷикистон.\n\n"
        "👇 Барои оғоз кардан аз меню истифода баред:"
    ) if lang == 'tg' else (
        "🚛 <b>Kayon Cargo</b> — надежная и быстрая доставка из Китая в Таджикистан.\n\n"
        "👇 Используйте меню для начала работы:"
    )
    kb = get_main_kb(lang)
    try:
        if isinstance(message, types.CallbackQuery):
            await message.message.answer_photo(photo=IMG_START, caption=caption,
                                               parse_mode="HTML", reply_markup=kb)
        else:
            await message.answer_photo(photo=IMG_START, caption=caption,
                                       parse_mode="HTML", reply_markup=kb)
    except Exception:
        target = message.message if isinstance(message, types.CallbackQuery) else message
        await target.answer(caption, parse_mode="HTML", reply_markup=kb)


def get_today_track_count(user_id: int, session) -> int:
    today_start = datetime.now().replace(hour=0, minute=0, second=0, microsecond=0)
    return session.query(Parcel).filter(
        Parcel.owner_telegram_id == user_id,
        Parcel.updated_at >= today_start,
    ).count()




async def generate_banner(title: str, subtitle: str = ""):
    """Генерирует стильный баннер с заголовком и подзаголовком"""
    width, height = 1000, 500
    # Создаем фон (можно выбрать фирменный цвет Kayon Cargo, например, темно-синий или оранжевый)
    img = Image.new('RGB', (width, height), color='#1a1a1a')  # Темный фон
    draw = ImageDraw.Draw(img)

    # Рисуем декоративную полоску сбоку
    draw.rectangle([0, 0, 20, height], fill='#f39c12')  # Оранжевая полоса

    try:
        font_main = ImageFont.truetype("font.ttf", 80)
        font_sub = ImageFont.truetype("font.ttf", 40)
    except:
        font_main = font_sub = ImageFont.load_default()

    # Рисуем текст
    draw.text((60, 150), title.upper(), font=font_main, fill="white")
    if subtitle:
        draw.text((60, 260), subtitle, font=font_sub, fill="#bdc3c7")

    draw.text((60, 420), "KAYON CARGO", font=font_sub, fill="#7f8c8d")

    buf = BytesIO()
    img.save(buf, format="JPEG")
    buf.seek(0)
    return buf


async def _ask_gender(message: types.Message, state: FSMContext):
    data = await state.get_data()
    lang = data.get('language', 'tg')

    if lang == 'tg':
        text = "👤 <b>Ҷинси худро интихоб кунед:</b>"
        btn_m, btn_f = "👨 Мард", "👩 Зан"
    else:
        text = "👤 <b>Выберите ваш пол:</b>"
        btn_m, btn_f = "👨 Мужчина", "👩 Женщина"

    kb = InlineKeyboardMarkup(inline_keyboard=[
        [InlineKeyboardButton(text=btn_m, callback_data="gender_male")],
        [InlineKeyboardButton(text=btn_f, callback_data="gender_female")],
    ])
    await message.answer(text, reply_markup=kb, parse_mode="HTML")
    await state.set_state(RegistrationState.waiting_for_gender)

# =======================================================
# 1. СТАРТ И РЕГИСТРАЦИЯ
# =======================================================

@router.message(CommandStart())
async def cmd_start(message: types.Message, state: FSMContext):
    await state.clear()

    is_subscribed = await check_subscription(message.from_user.id, message.bot)
    if not is_subscribed:
        user_name = getattr(message.from_user, "first_name", "друг")
        text = (
            f"👋 <b>Салом, {user_name}!</b>\n\n"
            "🔒 Барои истифодаи бот, лутфан ба каналҳои зерин обуна шавед:\n\n"
        )
        for sub in SUBSCRIPTION_LIST:
            text += f"👉 <b>{sub['name']}</b>\n<i>{sub['desc']}</i>\n\n"
        text += "✅ Баъд аз обуна шудан, тугмаи поёнро пахш кунед."
        await message.answer(text, reply_markup=get_sub_keyboard_local(), parse_mode="HTML")
        return

    session = get_session()
    user = session.query(User).filter(User.telegram_id == message.from_user.id).first()

    if user and user.phone_number and user.phone_number != "Не указан":
        if user.is_blocked:
            await message.answer(
                "⛔ Дастрасии шумо маҳдуд карда шудааст. "
                "Барои маълумот бо оператор тамос гиред."
            )
        else:
            await show_main_menu(message, user.language or 'tg')
        session.close()
        return

    session.close()
    await message.answer(MESSAGES['tg']['welcome'], reply_markup=get_lang_kb(), parse_mode="HTML")
    await state.set_state(RegistrationState.waiting_for_language)


@router.callback_query(RegistrationState.waiting_for_language, F.data.startswith("lang_"))
async def process_language(callback: types.CallbackQuery, state: FSMContext):
    lang = "tg" if callback.data == "lang_tg" else "ru"
    await state.update_data(language=lang)
    await callback.message.edit_text(MESSAGES[lang]['lang_selected'], parse_mode="HTML")
    await state.set_state(RegistrationState.waiting_for_fio)
    await callback.answer()


@router.callback_query(F.data == "check_subs")
async def check_subs_callback(callback: types.CallbackQuery, state: FSMContext):
    is_subscribed = await check_subscription(callback.from_user.id, callback.message.bot)
    if is_subscribed:
        try:
            await callback.message.delete()
        except Exception:
            pass
        await cmd_start(callback.message, state)
    else:
        await callback.answer("❌ Шумо ҳанӯз обуна нашудаед! Лутфан аввал обуна шавед.",
                              show_alert=True)


@router.message(RegistrationState.waiting_for_fio)
async def process_fio_ask_phone_type(message: types.Message, state: FSMContext):
    if not message.text:
        return
    await state.update_data(full_name=message.text)
    kb = InlineKeyboardMarkup(inline_keyboard=[
        [InlineKeyboardButton(text="✅ Ҳа, ҳамин рақам", callback_data="phone_is_telegram")],
        [InlineKeyboardButton(text="❌ Не, рақами дигар дорам", callback_data="phone_is_other")],
    ])
    await message.answer(
        "📱 <b>Рақами Telegram-и шумо ҳамон рақамест, ки барои фармоишҳо истифода мебаред?</b>\n\n"
        "<i>Агар ҳа — тугмаи тасдиқро пахш кунед.\n"
        "Агар не — рақами дурустро дастӣ ворид кунед.</i>",
        reply_markup=kb, parse_mode="HTML",
    )
    await state.set_state(RegistrationState.waiting_for_phone)


@router.callback_query(RegistrationState.waiting_for_phone, F.data == "phone_is_telegram")
async def phone_use_telegram(c: types.CallbackQuery, state: FSMContext):
    contact_kb = ReplyKeyboardMarkup(
        keyboard=[[KeyboardButton(text="📱 Рақами телефони ман", request_contact=True)]],
        resize_keyboard=True, one_time_keyboard=True,
    )
    await c.message.answer("📱 Тугмаи <b>«Рақами телефони ман»</b>-ро пахш кунед:",
                           reply_markup=contact_kb, parse_mode="HTML")
    await state.set_state(RegistrationState.waiting_for_phone_contact)
    await c.answer()


@router.callback_query(RegistrationState.waiting_for_phone, F.data == "phone_is_other")
async def phone_enter_manual(c: types.CallbackQuery, state: FSMContext):
    await c.message.answer(
        "✍️ <b>Рақами телефони худро ворид кунед:</b>\nМасалан: <code>+992901234567</code>",
        reply_markup=ReplyKeyboardRemove(), parse_mode="HTML",
    )
    await state.set_state(RegistrationState.waiting_for_phone_manual)
    await c.answer()


@router.message(RegistrationState.waiting_for_phone_contact, F.contact)
async def process_phone_contact(message: types.Message, state: FSMContext):
    if message.contact.user_id != message.from_user.id:
        await message.answer("🚫 Лутфан рақами ХУДРО равон кунед.")
        return
    await state.update_data(phone=message.contact.phone_number)
    await _ask_gender(message, state)


@router.message(RegistrationState.waiting_for_phone_manual)
async def process_phone_manual(message: types.Message, state: FSMContext):
    if not message.text:
        return
    phone = message.text.strip()
    await state.update_data(phone_manual=phone)
    kb = InlineKeyboardMarkup(inline_keyboard=[
        [InlineKeyboardButton(text="✅ Ҳа, дуруст аст", callback_data="phone_manual_yes")],
        [InlineKeyboardButton(text="❌ Не, аз нав нависам", callback_data="phone_manual_no")],
    ])
    await message.answer(
        f"📱 <b>Рақами шумо:</b> <code>{phone}</code>\n\nОё дуруст аст?",
        reply_markup=kb, parse_mode="HTML",
    )
    await state.set_state(RegistrationState.waiting_for_phone_manual_confirm)


@router.callback_query(RegistrationState.waiting_for_phone_manual_confirm, F.data == "phone_manual_no")
async def phone_manual_retry(c: types.CallbackQuery, state: FSMContext):
    await c.message.delete()
    await c.message.answer(
        "✍️ <b>Рақами телефони худро аз нав ворид кунед:</b>\n"
        "Масалан: <code>+992901234567</code>", parse_mode="HTML",
    )
    await state.set_state(RegistrationState.waiting_for_phone_manual)
    await c.answer()


@router.callback_query(RegistrationState.waiting_for_phone_manual_confirm, F.data == "phone_manual_yes")
async def phone_manual_confirmed(c: types.CallbackQuery, state: FSMContext):
    await c.message.delete()
    data = await state.get_data()
    await state.update_data(phone=data["phone_manual"])
    await _ask_gender(c.message, state)
    await c.answer()


@router.message(RegistrationState.waiting_for_phone, F.contact)
async def process_phone_compat(message: types.Message, state: FSMContext):
    if message.contact.user_id != message.from_user.id:
        await message.answer("🚫 Лутфан рақами ХУДРО равон кунед.")
        return
    await state.update_data(phone=message.contact.phone_number)
    await _ask_gender(message, state)


async def _ask_region_registration(message: types.Message, state: FSMContext):
    data = await state.get_data()
    lang = data.get('language', 'tg')

    regions = REGIONS[lang]
    kb_rows = [[InlineKeyboardButton(text=label, callback_data=f"region_{key}")]
               for key, label in regions.items()]

    text = ("🗺 <b>Вилояти худро интихоб кунед:</b>"
            if lang == 'tg' else
            "🗺 <b>Выберите вашу область:</b>")

    await message.answer(text, reply_markup=InlineKeyboardMarkup(inline_keyboard=kb_rows),
                         parse_mode="HTML")
    await state.set_state(RegistrationState.waiting_for_region)

@router.callback_query(RegistrationState.waiting_for_city, F.data.startswith("city_"))
async def process_city_selection(c: types.CallbackQuery, state: FSMContext):
    city = c.data[len("city_"):]
    await state.update_data(city=city)
    await c.message.answer(
        f"📍 Шаҳри интихобшуда: <b>{city}</b>\n\n"
        "✍️ <b>Суроғаи худро нависед (Адрес ва Ориентир):</b>",
        reply_markup=ReplyKeyboardRemove(), parse_mode="HTML",
    )
    await state.set_state(RegistrationState.waiting_for_address)
    await c.answer()


@router.message(RegistrationState.waiting_for_address)
async def process_address(message: types.Message, state: FSMContext):
    if not message.text:
        return
    await state.update_data(address=message.text)
    data = await state.get_data()
    city = data.get('city', '')
    lang = data.get('language', 'tg')  # ← добавить

    kb = InlineKeyboardMarkup(inline_keyboard=[
        [InlineKeyboardButton(text="✅ Дуруст аст" if lang == 'tg' else "✅ Верно",
                              callback_data="confirm_addr_yes")],
        [InlineKeyboardButton(text="❌ Аз нав навиштан" if lang == 'tg' else "❌ Заново",
                              callback_data="confirm_addr_no")],
    ])

    text = (
        f"🏙 <b>Шаҳр:</b> {city}\n🏠 <b>Суроғаи шумо:</b>\n<code>{message.text}</code>\n\nОё маълумот дуруст аст?"
        if lang == 'tg' else
        f"🏙 <b>Город:</b> {city}\n🏠 <b>Ваш адрес:</b>\n<code>{message.text}</code>\n\nВсё верно?"
    )
    await message.answer(text, reply_markup=kb, parse_mode="HTML")
    await state.set_state(RegistrationState.waiting_for_address_confirm)


@router.callback_query(RegistrationState.waiting_for_address_confirm)
async def process_address_confirm(callback: types.CallbackQuery, state: FSMContext):
    if callback.data == "confirm_addr_no":
        await callback.message.delete()
        await callback.message.answer("📍 Лутфан суроғаи худро аз нав нависед:")
        await state.set_state(RegistrationState.waiting_for_address)
        return

    if callback.data == "confirm_addr_yes":
        data = await state.get_data()
        session = get_session()
        user = session.query(User).filter(User.telegram_id == callback.from_user.id).first()
        client_code = f"KGO-{str(callback.from_user.id)[-5:]}"
        lang = data.get('language', 'tg')
        if user:
            user.full_name    = data['full_name']
            user.gender = data.get('gender')
            user.phone_number = data['phone']
            user.client_code  = client_code
            user.address      = data['address']
            user.city         = data.get('city', '')

            user.language     = lang
        else:
            session.add(User(
                telegram_id=callback.from_user.id,
                full_name=data['full_name'],
                phone_number=data['phone'],
                gender=data.get('gender'),
                client_code=client_code,
                address=data['address'],
                city=data.get('city', ''),
                language=lang,
            ))
        try:
            session.commit()
            session.close()
            await callback.message.delete()
            success_msg = "✅ <b>Ба қайд гирифта шудед!</b>" if lang == 'tg' else "✅ <b>Успешно зарегистрированы!</b>"
            await callback.message.answer(success_msg, reply_markup=get_main_kb(lang), parse_mode="HTML")
            await show_main_menu(callback.message, lang)
            await state.clear()
        except Exception as e:
            session.rollback()
            session.close()
            await callback.message.answer(
                "⚠️ Хатогӣ рух дод. Лутфан /start-ро пахш кунед." if lang == 'tg'
                else "⚠️ Произошла ошибка. Нажмите /start.",
                parse_mode="HTML",
            )
            await state.clear()


# =======================================================
# 2. ПРОФИЛЬ + РЕДАКТИРОВАНИЕ
# =======================================================

@router.message(F.text.in_([MESSAGES['tg']['btn_profile'], MESSAGES['ru']['btn_profile']]))
async def show_profile(message: types.Message, state: FSMContext):
    await state.clear()
    session = get_session()
    user = session.query(User).filter(User.telegram_id == message.from_user.id).first()
    session.close()
    if not user: return

    lang = user.language or 'tg'

    # Текст для баннера в зависимости от языка
    banner_title = "ПРОФИЛИ МАН" if lang == 'tg' else "МОЙ ПРОФИЛЬ"
    banner_subtitle = f"{user.full_name} | {user.client_code}"
    gender_text = "👨 Мард" if user.gender == "male" else ("👩 Зан" if user.gender == "female" else "—")

    image_buffer = await generate_dynamic_banner(banner_title, banner_subtitle)

    # Текст сообщения
    if lang == 'tg':
        text = (
            f"👤 <b>Кабинети шахсӣ</b>\n━━━━━━━━━━━━━━━━\n"
            f"🆔 Коди шумо: <code>{user.client_code}</code>\n"
            f"👤 Ном: <b>{user.full_name}</b>\n"
            f"⚧ Ҷинс: <b>{gender_text}</b>\n"
            f"📱 Тел: <code>{user.phone_number}</code>\n"
            f"🏙 Шаҳр: <b>{user.city or '—'}</b>\n"
            f"🏠 Суроға: <code>{user.address or '—'}</code>\n━━━━━━━━━━━━━━━━"
        )
    else:
        text = (
            f"👤 <b>Личный кабинет</b>\n━━━━━━━━━━━━━━━━\n"
            f"🆔 Ваш код: <code>{user.client_code}</code>\n"
            f"👤 Имя: <b>{user.full_name}</b>\n"
            f"⚧ Пол: <b>{gender_text}</b>\n"
            f"📱 Тел: <code>{user.phone_number}</code>\n"
            f"🏙 Город: <b>{user.city or '—'}</b>\n"
            f"🏠 Адрес: <code>{user.address or '—'}</code>\n━━━━━━━━━━━━━━━━"
        )

    kb = InlineKeyboardMarkup(inline_keyboard=[
        [InlineKeyboardButton(text="🏷 Этикетка (JPG)", callback_data="get_label")],
        [InlineKeyboardButton(text=MESSAGES[lang]['edit_profile_choose'], callback_data="edit_profile")],
        #[InlineKeyboardButton(text=MESSAGES[lang]['courier_apply_btn'], callback_data="apply_courier")]
    ])

    file = types.BufferedInputFile(image_buffer.read(), filename="profile.jpg")
    await message.answer_photo(photo=file, caption=text, reply_markup=kb, parse_mode="HTML")



# ── Кнопка «Изменить данные» ──────────────────────────────

@router.callback_query(F.data == "edit_profile")
async def edit_profile_start(c: types.CallbackQuery, state: FSMContext):
    session = get_session()
    user = session.query(User).filter(User.telegram_id == c.from_user.id).first()
    lang = user.language if user else 'tg'
    session.close()

    # Формируем кнопки
    if lang == 'tg':
        kb = InlineKeyboardMarkup(inline_keyboard=[
            [InlineKeyboardButton(text="📱 Рақами телефон", callback_data="editfield_phone")],
            [InlineKeyboardButton(text="🏙 Шаҳр", callback_data="editfield_city")],
            [InlineKeyboardButton(text="🏠 Суроға", callback_data="editfield_address")],
            [InlineKeyboardButton(text="❌ Бекор кардан", callback_data="editfield_cancel")],
        ])
    else:
        kb = InlineKeyboardMarkup(inline_keyboard=[
            [InlineKeyboardButton(text="📱 Номер телефона", callback_data="editfield_phone")],
            [InlineKeyboardButton(text="🏙 Город", callback_data="editfield_city")],
            [InlineKeyboardButton(text="🏠 Адрес", callback_data="editfield_address")],
            [InlineKeyboardButton(text="❌ Отмена", callback_data="editfield_cancel")],
        ])

    # 1. Удаляем старое сообщение с фото
    try:
        await c.message.delete()
    except Exception:
        pass

    # 2. Отправляем НОВОЕ текстовое сообщение (здесь HTML сработает идеально)
    await c.message.answer(
        text=MESSAGES[lang]['edit_profile_choose'],
        reply_markup=kb,
        parse_mode="HTML"
    )

    await state.set_state(EditProfileState.choosing_field)
    await c.answer()


@router.callback_query(EditProfileState.choosing_field, F.data == "editfield_cancel")
async def editfield_cancel(c: types.CallbackQuery, state: FSMContext):
    await state.clear()
    await c.message.delete()
    await c.answer()


# ── Телефон ───────────────────────────────────────────────

@router.callback_query(EditProfileState.choosing_field, F.data == "editfield_phone")
async def editfield_phone(c: types.CallbackQuery, state: FSMContext):
    session = get_session()
    user = session.query(User).filter(User.telegram_id == c.from_user.id).first()
    lang = user.language if user else 'tg'
    session.close()

    await c.message.answer(MESSAGES[lang]['edit_phone_prompt'], parse_mode="HTML")
    await state.set_state(EditProfileState.waiting_for_phone)
    await c.answer()


@router.message(EditProfileState.waiting_for_phone)
async def editfield_phone_input(message: types.Message, state: FSMContext):
    if not message.text:
        return
    phone = message.text.strip()
    await state.update_data(new_phone=phone)

    session = get_session()
    user = session.query(User).filter(User.telegram_id == message.from_user.id).first()
    lang = user.language if user else 'tg'
    session.close()

    kb = InlineKeyboardMarkup(inline_keyboard=[
        [InlineKeyboardButton(text="✅ Ҳа" if lang == 'tg' else "✅ Да",
                              callback_data="editphone_yes")],
        [InlineKeyboardButton(text="❌ Аз нав" if lang == 'tg' else "❌ Заново",
                              callback_data="editphone_no")],
    ])
    await message.answer(
        MESSAGES[lang]['edit_phone_confirm'].format(phone=phone),
        reply_markup=kb, parse_mode="HTML",
    )
    await state.set_state(EditProfileState.waiting_for_phone_confirm)


@router.callback_query(EditProfileState.waiting_for_phone_confirm, F.data == "editphone_no")
async def editphone_retry(c: types.CallbackQuery, state: FSMContext):
    await c.message.delete()
    session = get_session()
    user = session.query(User).filter(User.telegram_id == c.from_user.id).first()
    lang = user.language if user else 'tg'
    session.close()
    await c.message.answer(MESSAGES[lang]['edit_phone_prompt'], parse_mode="HTML")
    await state.set_state(EditProfileState.waiting_for_phone)
    await c.answer()


@router.callback_query(EditProfileState.waiting_for_phone_confirm, F.data == "editphone_yes")
async def editphone_save(c: types.CallbackQuery, state: FSMContext):
    await c.message.delete()
    data = await state.get_data()
    new_phone = data.get("new_phone", "")
    await state.clear()

    session = get_session()
    user = session.query(User).filter(User.telegram_id == c.from_user.id).first()
    lang = user.language if user else 'tg'
    client_code = user.client_code if user else ""

    if user:
        user.phone_number = new_phone
        session.commit()
    session.close()

    # Обновляем Excel
    excel_updated = update_user_in_excel(client_code, new_phone=new_phone)
    suffix = MESSAGES[lang]['edit_excel_updated'] if excel_updated else ""
    await c.message.answer(MESSAGES[lang]['edit_success'] + suffix, parse_mode="HTML")
    await c.answer()


# ── Город ─────────────────────────────────────────────────

@router.callback_query(EditProfileState.choosing_field, F.data == "editfield_city")
async def editfield_city(c: types.CallbackQuery, state: FSMContext):
    session = get_session()
    user = session.query(User).filter(User.telegram_id == c.from_user.id).first()
    lang = user.language if user else 'tg'
    session.close()

    regions = REGIONS[lang]
    kb_rows = [[InlineKeyboardButton(text=label, callback_data=f"editregion_{key}")]
               for key, label in regions.items()]
    kb_rows.append([InlineKeyboardButton(
        text="❌ Бекор кардан" if lang == 'tg' else "❌ Отмена",
        callback_data="editfield_cancel"
    )])

    await c.message.answer(
        MESSAGES[lang]['edit_city_prompt'],
        reply_markup=InlineKeyboardMarkup(inline_keyboard=kb_rows),
        parse_mode="HTML"
    )
    await state.set_state(EditProfileState.waiting_for_region)
    await c.answer()



@router.callback_query(EditProfileState.waiting_for_region, F.data.startswith("editregion_"))
async def edit_region_selected(c: types.CallbackQuery, state: FSMContext):
    region = c.data[len("editregion_"):]
    session = get_session()
    user = session.query(User).filter(User.telegram_id == c.from_user.id).first()
    lang = user.language if user else 'tg'
    session.close()

    cities = CITIES_BY_REGION.get(region, [])
    kb_rows = []
    for i in range(0, len(cities), 2):
        row = [InlineKeyboardButton(text=f"📍 {cities[i]}", callback_data=f"editcity_{cities[i]}")]
        if i + 1 < len(cities):
            row.append(InlineKeyboardButton(text=f"📍 {cities[i+1]}", callback_data=f"editcity_{cities[i+1]}"))
        kb_rows.append(row)

    await c.message.edit_text(
        f"🏙 {'Шаҳрро интихоб кунед' if lang == 'tg' else 'Выберите город'} ({region}):",
        reply_markup=InlineKeyboardMarkup(inline_keyboard=kb_rows),
        parse_mode="HTML"
    )
    await state.set_state(EditProfileState.waiting_for_city)
    await c.answer()


@router.callback_query(EditProfileState.waiting_for_city, F.data.startswith("editcity_"))
async def editcity_save(c: types.CallbackQuery, state: FSMContext):
    new_city = c.data[len("editcity_"):]
    await state.clear()

    session = get_session()
    user = session.query(User).filter(User.telegram_id == c.from_user.id).first()
    lang = user.language if user else 'tg'
    client_code = user.client_code if user else ""

    if user:
        user.city = new_city
        session.commit()
    session.close()

    excel_updated = update_user_in_excel(client_code, new_city=new_city)
    suffix = MESSAGES[lang]['edit_excel_updated'] if excel_updated else ""
    await c.message.answer(
        MESSAGES[lang]['edit_success'] + f"\n🏙 {new_city}" + suffix,
        parse_mode="HTML",
    )
    await c.answer()


# ── Адрес ─────────────────────────────────────────────────

@router.callback_query(EditProfileState.choosing_field, F.data == "editfield_address")
async def editfield_address(c: types.CallbackQuery, state: FSMContext):
    session = get_session()
    user = session.query(User).filter(User.telegram_id == c.from_user.id).first()
    lang = user.language if user else 'tg'
    session.close()

    await c.message.answer(MESSAGES[lang]['edit_address_prompt'], parse_mode="HTML")
    await state.set_state(EditProfileState.waiting_for_address)
    await c.answer()


@router.message(EditProfileState.waiting_for_address)
async def editaddress_input(message: types.Message, state: FSMContext):
    if not message.text:
        return
    address = message.text.strip()
    await state.update_data(new_address=address)

    session = get_session()
    user = session.query(User).filter(User.telegram_id == message.from_user.id).first()
    lang = user.language if user else 'tg'
    session.close()

    kb = InlineKeyboardMarkup(inline_keyboard=[
        [InlineKeyboardButton(text="✅ Ҳа" if lang == 'tg' else "✅ Да",
                              callback_data="editaddr_yes")],
        [InlineKeyboardButton(text="❌ Аз нав" if lang == 'tg' else "❌ Заново",
                              callback_data="editaddr_no")],
    ])
    await message.answer(
        MESSAGES[lang]['edit_address_confirm'].format(address=address),
        reply_markup=kb, parse_mode="HTML",
    )
    await state.set_state(EditProfileState.waiting_for_address_confirm)


@router.callback_query(EditProfileState.waiting_for_address_confirm, F.data == "editaddr_no")
async def editaddress_retry(c: types.CallbackQuery, state: FSMContext):
    await c.message.delete()
    session = get_session()
    user = session.query(User).filter(User.telegram_id == c.from_user.id).first()
    lang = user.language if user else 'tg'
    session.close()
    await c.message.answer(MESSAGES[lang]['edit_address_prompt'], parse_mode="HTML")
    await state.set_state(EditProfileState.waiting_for_address)
    await c.answer()


@router.callback_query(EditProfileState.waiting_for_address_confirm, F.data == "editaddr_yes")
async def editaddress_save(c: types.CallbackQuery, state: FSMContext):
    await c.message.delete()
    data = await state.get_data()
    new_address = data.get("new_address", "")
    await state.clear()

    session = get_session()
    user = session.query(User).filter(User.telegram_id == c.from_user.id).first()
    lang = user.language if user else 'tg'
    client_code = user.client_code if user else ""

    if user:
        user.address = new_address
        session.commit()
    session.close()

    excel_updated = update_user_in_excel(client_code, new_address=new_address)
    suffix = MESSAGES[lang]['edit_excel_updated'] if excel_updated else ""
    await c.message.answer(MESSAGES[lang]['edit_success'] + suffix, parse_mode="HTML")
    await c.answer()


# ── Этикетка ──────────────────────────────────────────────

@router.callback_query(F.data == "get_label")
async def send_label(callback: types.CallbackQuery):
    session = get_session()
    user = session.query(User).filter(User.telegram_id == callback.from_user.id).first()
    session.close()
    if user:
        await callback.message.answer("⏳ Этикеткаи Шуморо сохта истодаам...")
        name_for_label = user.full_name or getattr(callback.from_user, "first_name", "Client")
        image_buffer = await generate_label_image(user.client_code, name_for_label)
        file = types.BufferedInputFile(image_buffer.read(), filename=f"Label_{user.client_code}.jpg")
        await callback.message.answer_photo(
            photo=file,
            caption="✅ <b>Этикеткаи Шумо таёр аст!</b>\nИн расмро ба фурӯшанда дар Чин фиристед.",
            parse_mode="HTML",
        )
    await callback.answer()


async def generate_label_image(client_code, fullname):
    width, height = 1240, 1748
    img  = Image.new('RGB', (width, height), color='white')
    draw = ImageDraw.Draw(img)
    draw.rectangle([40, 40, width - 40, height - 40], outline="black", width=10)

    try:
        font_large  = ImageFont.truetype("font.ttf", 150)
        font_medium = ImageFont.truetype("font.ttf", 100)
        font_small  = ImageFont.truetype("font.ttf", 60)
    except OSError:
        try:
            font_large  = ImageFont.truetype("Arial.ttf", 150)
            font_medium = ImageFont.truetype("Arial.ttf", 100)
            font_small  = ImageFont.truetype("Arial.ttf", 60)
        except Exception:
            font_large = font_medium = font_small = ImageFont.load_default()

    def draw_centered(text, font, y):
        bbox = draw.textbbox((0, 0), text, font=font)
        draw.text(((width - (bbox[2] - bbox[0])) / 2, y), text, font=font, fill="black")

    draw_centered("Kayon Cargo", font_medium, 150)
    draw_centered(client_code,   font_large,  350)
    draw_centered(f"Client: {fullname}", font_small, 600)

    qr = qrcode.QRCode(box_size=30, border=2)
    qr.add_data(client_code)
    qr.make(fit=True)
    qr_img      = qr.make_image(fill_color='black', back_color='white').convert('RGB')
    qr_w, qr_h = qr_img.size
    qr_y = 800
    img.paste(qr_img, (int((width - qr_w) / 2), qr_y))
    draw_centered("Scan this code at warehouse", font_small, qr_y + qr_h + 50)

    buf = BytesIO()
    img.save(buf, format="JPEG", quality=95)
    buf.seek(0)
    return buf


# =======================================================
# 3. ДОБАВЛЕНИЕ ТРЕК-КОДА — ВЫБОР РЕЖИМА
# =======================================================

@router.message(F.text == "➕ Иловаи трек-код")
async def user_add_track_start(message: types.Message, state: FSMContext):
    await state.clear()
    kb = InlineKeyboardMarkup(inline_keyboard=[
        [InlineKeyboardButton(text="1️⃣ Як трек-код",     callback_data="add_single")],
        [InlineKeyboardButton(text="📋 Якчанд трек-код", callback_data="add_mass")],
    ])
    await message.answer("📦 <b>Чанд трек-код илова кардан мехоҳед?</b>",
                         reply_markup=kb, parse_mode="HTML")


# ── ОДИНОЧНЫЙ ─────────────────────────────────────────────

@router.callback_query(F.data == "add_single")
async def add_single_start(c: types.CallbackQuery, state: FSMContext):
    session = get_session()
    user = session.query(User).filter(User.telegram_id == c.from_user.id).first()
    lang = user.language if user else 'tg'
    session.close()
    msg = "✍️ <b>Рамзи трек-кодро ворид кунед:</b>" if lang == 'tg' else "✍️ <b>Введите трек-код:</b>"
    await c.message.edit_text(msg, parse_mode="HTML")
    await state.set_state(UserAddParcelState.waiting_for_track)
    await c.answer()


@router.message(UserAddParcelState.waiting_for_track)
async def user_add_track_code(message: types.Message, state: FSMContext):
    if await check_if_menu_pressed(message, state):
        return
    session = get_session()
    user = session.query(User).filter(User.telegram_id == message.from_user.id).first()
    lang = user.language if user else 'tg'
    today_count = get_today_track_count(message.from_user.id, session)
    session.close()

    if today_count >= DAILY_TRACK_LIMIT:
        await message.answer(MESSAGES[lang]['daily_limit_reached'], parse_mode="HTML")
        await state.clear()
        return

    code = message.text.strip().upper()
    await state.update_data(track_code=code)
    msg = ("📦 <b>Тавсифи кӯтоҳро ворид кунед:</b>\n(Дар дарун чист? Масалан: Телефон, Либос)"
           if lang == 'tg' else
           "📦 <b>Введите краткое описание:</b>\n(Что внутри? Например: Телефон, Одежда)")
    await message.answer(msg, parse_mode="HTML")
    await state.set_state(UserAddParcelState.waiting_for_description)


@router.message(UserAddParcelState.waiting_for_description)
async def user_add_track_finish(message: types.Message, state: FSMContext):
    if await check_if_menu_pressed(message, state):
        return
    description = message.text
    data        = await state.get_data()
    track_code  = data['track_code']
    user_id     = message.from_user.id
    session     = get_session()
    try:
        existing = session.query(Parcel).filter(Parcel.track_code == track_code).first()
        if existing:
            if existing.owner_telegram_id == user_id:
                await message.answer("⚠️ Шумо аллакай ин трек кодро илова кардаед.")
                session.close()
                await state.clear()

            elif existing.owner_telegram_id is None:
                # БЕСХОЗНЫЙ — запрашиваем скриншот
                session.close()
                await state.update_data(claim_track=track_code, claim_description=description)
                lang = data.get('language', 'tg')
                if lang == 'tg':
                    text = (
                        "📋 <b>Ин бор дар базаи мо мавҷуд аст, аммо соҳиб надорад.</b>\n\n"
                        "Барои тасдиқ, лутфан <b>скриншоти фармоиши худро</b> аз Taobao/1688 равон кунед.\n"
                        "<i>(Дар скриншот бояд трек-код дида шавад)</i>"
                    )
                else:
                    text = (
                        "📋 <b>Этот груз есть в базе, но без владельца.</b>\n\n"
                        "Для подтверждения отправьте <b>скриншот вашего заказа</b> с Taobao/1688.\n"
                        "<i>(На скриншоте должен быть виден трек-код)</i>"
                    )
                await message.answer(text, parse_mode="HTML")
                await state.set_state(ClaimParcelState.waiting_for_screenshot)

            else:
                await message.answer("❌ Трек код банд аст.")
                session.close()
                await state.clear()

        else:
            session.add(Parcel(track_code=track_code, description=description,
                               status="Интизор аст", owner_telegram_id=user_id))
            session.commit()
            session.close()
            lang = data.get('language', 'tg')
            await message.answer(
                (f"✅ <b>Қабул шуд!</b>\nТрек: <code>{track_code}</code>\n"
                 "Вақте ки бор ба склад мерасад, мо хабар медиҳем.")
                if lang == 'tg' else
                (f"✅ <b>Принято!</b>\nТрек: <code>{track_code}</code>\n"
                 "Когда груз прибудет на склад, мы уведомим вас."),
                parse_mode="HTML",
            )
            await state.clear()

    except Exception as e:
        await message.answer(f"Ошибка: {e}")
        session.close()
        await state.clear()


# ── МАССОВЫЙ ──────────────────────────────────────────────

@router.callback_query(F.data == "add_mass")
async def add_mass_start(c: types.CallbackQuery, state: FSMContext):
    session = get_session()
    user = session.query(User).filter(User.telegram_id == c.from_user.id).first()
    lang = user.language if user else 'tg'
    session.close()
    if lang == 'tg':
        msg = (
            "📋 <b>Вуруди якчанд трек-код</b>\n\n"
            "Ҳар трек-кодро аз <b>сатри нав</b> нависед:\n\n"
            "<i>Мисол:\nYT2345678901\nSF1234567890\nJT9876543210</i>\n\n"
            "⬇️ Рӯйхатро нависед:"
        )
    else:
        msg = (
            "📋 <b>Массовый ввод трек-кодов</b>\n\n"
            "Каждый трек-код с <b>новой строки</b>:\n\n"
            "<i>Пример:\nYT2345678901\nSF1234567890\nJT9876543210</i>\n\n"
            "⬇️ Отправьте список:"
        )
    await c.message.edit_text(msg, parse_mode="HTML")
    await state.set_state(UserMassAddParcelState.waiting_for_tracks)
    await c.answer()


@router.message(UserMassAddParcelState.waiting_for_tracks)
async def mass_tracks_received(message: types.Message, state: FSMContext):
    if await check_if_menu_pressed(message, state):
        return

    raw    = message.text or ""
    tokens = re.split(r"[\s,;]+", raw.strip())
    codes  = [t.strip().upper() for t in tokens if len(t.strip()) >= 4]

    session = get_session()
    user = session.query(User).filter(User.telegram_id == message.from_user.id).first()
    lang = user.language if user else 'tg'
    today_count = get_today_track_count(message.from_user.id, session)
    session.close()

    limit = DAILY_TRACK_LIMIT - today_count
    if limit <= 0:
        await message.answer(MESSAGES[lang]['daily_limit_reached'], parse_mode="HTML")
        await state.clear()
        return

    if not codes:
        await message.answer(
            "⚠️ Ягон трек-код ёфт нашуд.\nЛутфан ҳар кодро аз сатри нав нависед."
            if lang == 'tg' else
            "⚠️ Ни один трек-код не найден.\nПишите каждый с новой строки."
        )
        return

    if len(codes) > limit:
        await message.answer(
            MESSAGES[lang]['mass_limit_warning'].format(limit=limit), parse_mode="HTML"
        )
        codes = codes[:limit]

    await state.update_data(mass_codes=codes)
    lines = "\n".join(f"  {i+1}. <code>{c}</code>" for i, c in enumerate(codes))
    kb = InlineKeyboardMarkup(inline_keyboard=[
        [InlineKeyboardButton(
            text="✅ Ҳа, дуруст" if lang == 'tg' else "✅ Да, всё верно",
            callback_data="mass_confirm_yes")],
        [InlineKeyboardButton(
            text="❌ Не, аз нав нависам" if lang == 'tg' else "❌ Нет, напишу заново",
            callback_data="mass_confirm_no")],
    ])
    msg = (
        f"📋 <b>Шумо {len(codes)} трек-код ворид кардед:</b>\n\n{lines}\n\nОё ҳама дуруст аст?"
        if lang == 'tg' else
        f"📋 <b>Вы ввели {len(codes)} трек-кодов:</b>\n\n{lines}\n\nВсё верно?"
    )
    await message.answer(msg, reply_markup=kb, parse_mode="HTML")
    await state.set_state(UserMassAddParcelState.waiting_for_confirm)


@router.callback_query(UserMassAddParcelState.waiting_for_confirm, F.data == "mass_confirm_no")
async def mass_confirm_no(c: types.CallbackQuery, state: FSMContext):
    await c.message.delete()  # Удаляем старое сообщение с кнопками

    # ЗДЕСЬ ИСПОЛЬЗУЕМ answer ВМЕСТО edit_text
    await c.message.answer(
        "📋 Хуб, аз нав нависед.\n\nҲар трек-кодро аз <b>сатри нав</b> нависед:",
        parse_mode="HTML",
    )
    await state.set_state(UserMassAddParcelState.waiting_for_tracks)
    await c.answer()


@router.callback_query(UserMassAddParcelState.waiting_for_confirm, F.data == "mass_confirm_yes")
async def mass_confirm_yes(c: types.CallbackQuery, state: FSMContext):
    await c.message.delete()  # Удаляем старое сообщение с кнопками

    # ЗДЕСЬ ТОЖЕ ИСПОЛЬЗУЕМ answer ВМЕСТО edit_text
    await c.message.answer(
        "📝 <b>Тавсифи кӯтоҳро ворид кунед:</b>\n"
        "(Дар дарун чист? Масалан: Либосҳо, Телефон, Лавозимот)",
        parse_mode="HTML",
    )
    await state.set_state(UserMassAddParcelState.waiting_for_description)
    await c.answer()


@router.message(UserMassAddParcelState.waiting_for_description)
async def mass_description_received(message: types.Message, state: FSMContext):
    if await check_if_menu_pressed(message, state):
        return

    description = message.text or ""
    data    = await state.get_data()
    codes   = data.get("mass_codes", [])
    user_id = message.from_user.id
    await state.clear()

    session = get_session()
    added, already, claimed, busy = [], [], [], []

    for track in codes:
        existing = session.query(Parcel).filter(Parcel.track_code == track).first()
        if existing:
            if existing.owner_telegram_id == user_id:
                already.append(track)
            elif existing.owner_telegram_id is None:
                existing.owner_telegram_id = user_id
                existing.description = description
                claimed.append(track)
            else:
                busy.append(track)
        else:
            session.add(Parcel(track_code=track, status="Интизор аст",
                               owner_telegram_id=user_id, description=description))
            added.append(track)

    session.commit()
    session.close()

    lines = [f"📝 Тавсиф: <i>{description}</i>\n"]
    if added:
        lines.append(f"✅ <b>Илова шуд ({len(added)} дона):</b>")
        lines += [f"  • <code>{t}</code>" for t in added]
    if claimed:
        lines.append(f"\n🔗 <b>Бори бесоҳиб ба шумо пайваст шуд ({len(claimed)} дона):</b>")
        lines += [f"  • <code>{t}</code>" for t in claimed]
    if already:
        lines.append(f"\n⚠️ <b>Аллакай илова шуда буд ({len(already)} дона):</b>")
        lines += [f"  • <code>{t}</code>" for t in already]
    if busy:
        lines.append(f"\n❌ <b>Дар дасти дигар мизоҷ аст ({len(busy)} дона):</b>")
        lines += [f"  • <code>{t}</code>" for t in busy]

    await message.answer("\n".join(lines), parse_mode="HTML")


# =======================================================
# 4. МОИ ГРУЗЫ
# =======================================================

@router.message(F.text.in_([MESSAGES['tg']['btn_my_parcels'], MESSAGES['ru']['btn_my_parcels']]))
async def my_parcels(message: types.Message, state: FSMContext):
    await state.clear()
    session = get_session()
    user = session.query(User).filter(User.telegram_id == message.from_user.id).first()
    lang = user.language if user else 'tg'

    # Получаем список активных посылок пользователя
    parcels = (
        session.query(Parcel)
        .filter(Parcel.owner_telegram_id == message.from_user.id)
        .order_by(Parcel.updated_at.desc())
        .all()
    )
    session.close()

    if not parcels:
        msg = "📭 Бор нест." if lang == 'tg' else "📭 Нет грузов."
        await message.answer(msg, parse_mode="HTML")
        return

    # --- 1. ОБЩАЯ КАРТА ДЛЯ ВСЕХ ПОСЫЛОК ---
    if len(parcels) > 1:
        all_codes = ",".join([p.track_code for p in parcels])
        # Формируем ссылку для всех треков сразу
        all_tracking_url = f"https://www.17track.net/ru/track?nums={all_codes}"

        summary_text = MESSAGES[lang]['china_summary_text'].format(count=len(parcels))
        kb_all = InlineKeyboardMarkup(inline_keyboard=[
            [InlineKeyboardButton(text=MESSAGES[lang]['china_track_all_btn'], url=all_tracking_url)]
        ])
        await message.answer(summary_text, reply_markup=kb_all, parse_mode="HTML")

    # --- 2. КАРТОЧКА ДЛЯ КАЖДОЙ ПОСЫЛКИ ОТДЕЛЬНО ---
    for p in parcels:
        progress = get_progress_bar(p.status)
        text = (
            f"📦 <b>{p.track_code}</b> ({p.description or ''})\n"
            f"{progress}\n"
            f"🕒 {p.updated_at.strftime('%d.%m %H:%M')}"
        )

        kb = InlineKeyboardMarkup(inline_keyboard=[
            [InlineKeyboardButton(text="🔍 Ҳолати бор дар Чин", callback_data=f"track_china:{p.track_code}")],
            [InlineKeyboardButton(text="🗺 Харита", url=f"https://www.17track.net/ru/track?nums={p.track_code}")]
        ])
        await message.answer(text, reply_markup=kb, parse_mode="HTML")


# =======================================================
# 5. АДРЕСА
# =======================================================

@router.message(F.text.in_([MESSAGES['tg']['btn_addresses'], MESSAGES['ru']['btn_addresses']]))
async def show_addresses(message: types.Message, state: FSMContext):
    await state.clear()
    session = get_session()
    user = session.query(User).filter(User.telegram_id == message.from_user.id).first()
    session.close()

    fullname    = user.full_name    if user and user.full_name    else "Client"
    user_city   = user.city         if user and user.city         else "—"
    client_code = user.client_code  if user                       else "KGO-XXXX"
    user_phone  = user.phone_number if user and user.phone_number else "—"
    user_address= user.address      if user and user.address      else "—"
    lang        = user.language     if user                       else 'tg'

    # Определяем регион пользователя
    user_region = None
    for region, cities in CITIES_BY_REGION.items():
        if user_city in cities:
            user_region = region
            break

    ID_PHOTO_GENERAL = "AgACAgIAAxkBAAIDTmnKWatvAAFckVZI4BPaYwHEjTQ3kwACiBxrGxcuWUpQfViU_70flgEAAwIAA3kAAzoE"
    ID_PHOTO_SOGD = "AgACAgIAAxkBAAIDUmnKWuJGVr-4muJHL2hsIwpOnyRiAAKNHGsbFy5ZSuYOyGduE5m9AQADAgADeQADOgQ"

    # ── Адрес Китая зависит от региона ──────────────────────────────────────
    if user_region == "Суғд":
        photo_to_send = ID_PHOTO_SOGD
        if lang == 'tg':
            header_text = "🇨🇳 <b>СУРОҒА ДАР ЧИН (КИТАЙ) — Суғд:</b>\n<i>(Барои нусхабардорӣ рӯи текст пахш кунед)</i>"
        else:
            header_text = "🇨🇳 <b>АДРЕС В КИТАЕ — Согд:</b>\n<i>(Нажмите на текст для копирования)</i>"

        address_text = (
            f"<code>收货人: KAYONCARGO\n"
            f"电话：13093628275\n"
            f"浙江省 金华市 义乌市 阳光大道1518号福田物流A8栋156号 路军物流 шаҳр ном ракам</code>"
        )
    else:
        photo_to_send = ID_PHOTO_GENERAL
        if lang == 'tg':
            header_text = "🇨🇳 <b>СУРОҒА ДАР ЧИН (КИТАЙ):</b>\n<i>(Барои нусхабардорӣ рӯи текст пахш кунед)</i>"
        else:
            header_text = "🇨🇳 <b>АДРЕС В КИТАЕ:</b>\n<i>(Нажмите на текст для копирования)</i>"

        address_text = (
            f"<code>收货人: KAYONCARGO\n"
            f"电话: 13093628275\n"
            f"浙江省 金华市 义乌市 福田中心A6幢123号 шаҳр ном ракам</code>"
        )



    try:
        await message.answer_photo(photo=photo_to_send, caption=header_text, parse_mode="HTML")
    except Exception:
        await message.answer(header_text, parse_mode="HTML")


        # Отправляем сам китайский адрес ОТДЕЛЬНЫМ сообщением (только код)
    await message.answer(address_text, parse_mode="HTML")



# =======================================================
# 6. КАЛЬКУЛЯТОРЫ
# =======================================================

@router.message(F.text.in_([MESSAGES['tg']['btn_calc_weight'], MESSAGES['ru']['btn_calc_weight']]))
async def start_calc_weight(message: types.Message, state: FSMContext):
    await state.clear()
    session = get_session()
    user = session.query(User).filter(User.telegram_id == message.from_user.id).first()
    lang = user.language if user else 'tg'
    session.close()
    msg = "⚖️ <b>Вазнро ворид кунед (кг):</b>" if lang == 'tg' else "⚖️ <b>Введите вес (кг):</b>"
    try:
        await message.answer_photo(photo=IMG_CALC, caption=msg, parse_mode="HTML")
    except Exception:
        await message.answer(msg, parse_mode="HTML")
    await state.set_state(CalcState.waiting_for_weight)



@router.message(CalcState.waiting_for_weight)
async def process_calc_weight(message: types.Message, state: FSMContext):
    if await check_if_menu_pressed(message, state):
        return
    session = get_session()
    user = session.query(User).filter(User.telegram_id == message.from_user.id).first()
    lang = user.language if user else 'tg'
    session.close()
    try:
        weight   = float(message.text.replace(',', '.'))
        rate_kg  = get_setting_value("rate_kg")
        # Убрали умножение на курс, так как rate_kg теперь сразу в сомони
        cost_tjs = weight * rate_kg
        text = (
            f"📊 <b>Натиҷа:</b>\n\n⚖️ Вазн: {weight} кг\n💵 Тариф: {rate_kg} TJS/кг\n"
            f"💰 <b>Ҷамъ: {cost_tjs:.2f} TJS</b>"
            if lang == 'tg' else
            f"📊 <b>Результат:</b>\n\n⚖️ Вес: {weight} кг\n💵 Тариф: {rate_kg} TJS/кг\n"
            f"💰 <b>Итого: {cost_tjs:.2f} TJS</b>"
        )
        await message.answer(text, parse_mode="HTML")
        await state.clear()
    except Exception:
        await message.answer("Рақам нависед!" if lang == 'tg' else "Введите число!")


@router.message(F.text.in_([MESSAGES['tg']['btn_calc_cbm'], MESSAGES['ru']['btn_calc_cbm']]))
async def start_calc_volume(message: types.Message, state: FSMContext):
    await state.clear()
    session = get_session()
    user = session.query(User).filter(User.telegram_id == message.from_user.id).first()
    lang = user.language if user else 'tg'
    session.close()
    msg = (
        "📦 <b>Андозаро нависед (см) (Д Б Б):</b>\nМасалан: <code>60 40 30</code>"
        if lang == 'tg' else
        "📦 <b>Введите размеры (см) (Д Ш В):</b>\nНапример: <code>60 40 30</code>"
    )
    try:
        await message.answer_photo(photo=IMG_CALC, caption=msg, parse_mode="HTML")
    except Exception:
        await message.answer(msg, parse_mode="HTML")
    await state.set_state(CalcState.waiting_for_dimensions)


@router.message(CalcState.waiting_for_dimensions)
async def process_calc_volume(message: types.Message, state: FSMContext):
    if await check_if_menu_pressed(message, state):
        return
    session = get_session()
    user = session.query(User).filter(User.telegram_id == message.from_user.id).first()
    lang = user.language if user else 'tg'
    session.close()
    try:
        dims = list(map(float, message.text.replace(',', '.').split()))
        if len(dims) == 3:
            # Переводим см → м
            cbm = (dims[0] / 100) * (dims[1] / 100) * (dims[2] / 100)

            # Нархро аз база мегирем
            rate_kub = get_setting_value("rate_kub")
            if rate_kub == 0:  # Агар база холӣ бошад, стандарти 2900-ро мемонем
                rate_kub = 2900.0

            cost = cbm * rate_kub
            text = (
                f"📊 <b>Натиҷа:</b>\n\n"
                f"📦 Андоза: {dims[0]:.0f} × {dims[1]:.0f} × {dims[2]:.0f} см\n"
                f"📐 Ҳаҷм: {cbm:.4f} м³\n"
                f"💵 Тариф: <b>{rate_kub} сомонӣ / м³</b>\n"
                f"💰 <b>Ҷамъ: {cost:.2f} сомонӣ</b>"
                if lang == 'tg' else
                f"📊 <b>Результат:</b>\n\n"
                f"📦 Размеры: {dims[0]:.0f} × {dims[1]:.0f} × {dims[2]:.0f} см\n"
                f"📐 Объём: {cbm:.4f} м³\n"
                f"💵 Тариф: <b>{rate_kub} сомони / м³</b>\n"
                f"💰 <b>Итого: {cost:.2f} сомони</b>"
            )
            await message.answer(text, parse_mode="HTML")
            await state.clear()
        else:
            await message.answer(
                "⚠️ Се рақам нависед (дарозӣ, бар, баландӣ)" if lang == 'tg'
                else "⚠️ Введите три числа (длина, ширина, высота)"
            )
    except Exception:
        await message.answer("Се рақам нависед." if lang == 'tg' else "Введите три числа.")


# =======================================================
# 7. МАЪЛУМОТ / FAQ / АЛОҚА
# =======================================================

@router.message(F.text.in_([MESSAGES['tg']['btn_info'], MESSAGES['ru']['btn_info']]))
async def show_company_info(message: types.Message, state: FSMContext):
    await state.clear()
    session = get_session()
    user = session.query(User).filter(User.telegram_id == message.from_user.id).first()
    lang = user.language if user else 'tg'
    session.close()

    rate_kg = get_setting_value("rate_kg")
    rate_kub = get_setting_value("rate_kub")

    if lang == 'tg':
        info_text = (
            f"🏢 <b>Kayon Cargo</b>\n\n📉 <b>Тарифҳои имрӯза:</b>\n"
            f"• 1 кг = <b>{rate_kg} TJS</b>\n"
            f"• Дигар барои ҳаҷми бор (куб) пул намесупоред танҳо вазни соф, 29 сомонӣ барои 1 кг. Мо мехоҳем, ки тиҷорати шумо фоидаи бештар гирад! Барои хамин мо кубро нест кардем.\n\n"
        )
    else:
        info_text = (
            f"🏢 <b>Kayon Cargo</b>\n\n📉 <b>Текущие тарифы:</b>\n"
            f"• 1 кг = <b>{rate_kg} TJS</b>\n"
        )
    try:
        await message.answer_photo(photo=IMG_INFO, caption=info_text, parse_mode="HTML")
    except Exception:
        await message.answer(info_text, parse_mode="HTML")


@router.message(F.text.in_([MESSAGES['tg']['btn_support'], MESSAGES['ru']['btn_support']]))
async def contact_support(message: types.Message, state: FSMContext):
    await state.clear()
    session = get_session()
    user = session.query(User).filter(User.telegram_id == message.from_user.id).first()
    lang = user.language if user else 'tg'
    session.close()
    await message.answer(
        "👨‍💻 <b>Менеҷер:</b> +8613289218190\n👨‍💻 <b>Менеҷер барои Вилояти Сугд:</b> +992918969018" if lang == 'tg'
        else "👨‍💻 <b>Менеджер:</b> +8613289218190\n👨‍💻 <b>Менеджер для Согдийской Области:</b> +992918969018",
        parse_mode="HTML",
    )


@router.message(F.text.in_([MESSAGES['tg']['btn_faq'], MESSAGES['ru']['btn_faq']]))
async def faq_menu(message: types.Message, state: FSMContext):
    session = get_session()
    user = session.query(User).filter(User.telegram_id == message.from_user.id).first()
    lang = user.language if user else 'tg'
    session.close()

    banner_title = "САВОЛҲО" if lang == 'tg' else "ВОПРОСЫ"
    image_buffer = await generate_dynamic_banner(banner_title, "Help Center / Маркази кумак")

    file = types.BufferedInputFile(image_buffer.read(), filename="faq.jpg")
    await message.answer_photo(
        photo=file,
        caption=MESSAGES[lang]['faq_text'],
        reply_markup=get_faq_kb(lang),
        parse_mode="HTML"
    )

@router.callback_query(F.data.startswith("faq_"))
async def faq_callback(callback: types.CallbackQuery, state: FSMContext):
    session = get_session()
    user = session.query(User).filter(User.telegram_id == callback.from_user.id).first()
    lang = user.language if user else 'tg'
    session.close()
    if callback.data == "faq_time":
        await callback.message.answer(MESSAGES[lang]['faq_delivery_time_text'], parse_mode="HTML")
    elif callback.data == "faq_pack":
        await callback.message.answer(MESSAGES[lang]['faq_packing_text'], parse_mode="HTML")
    elif callback.data == "faq_price":
        await callback.message.answer(MESSAGES[lang]['faq_prices_text'], parse_mode="HTML")
    await callback.answer()


# =======================================================
# 8. ЧАТ С ОПЕРАТОРОМ
# =======================================================

@router.callback_query(F.data == "user_reply")
async def user_reply_prompt(c: types.CallbackQuery, state: FSMContext):
    from handlers.admin import active_chats
    admin_tg_id = active_chats.get(c.from_user.id)
    if not admin_tg_id:
        await c.answer("⚠️ Диалог тамом шуд.", show_alert=True)
        return
    await state.update_data(reply_to_admin=admin_tg_id)
    await c.message.answer("✍️ Ҷавоби худро нависед:")
    await state.set_state(UserChatState.waiting_for_reply)
    await c.answer()


@router.message(UserChatState.waiting_for_reply)
async def user_send_reply(m: types.Message, state: FSMContext):
    d = await state.get_data()
    admin_tg_id = d.get("reply_to_admin")
    session = get_session()
    user = session.query(User).filter(User.telegram_id == m.from_user.id).first()
    session.close()
    name        = user.full_name    if user else "Мизоҷ"
    client_code = user.client_code  if user else "—"
    kb = InlineKeyboardMarkup(inline_keyboard=[
        [InlineKeyboardButton(text="📩 Ҷавоб додан", callback_data=f"admin_reply:{m.from_user.id}")],
        [InlineKeyboardButton(text="🔴 Диалогро пӯшидан", callback_data=f"close_chat:{m.from_user.id}")],
    ])
    try:
        await m.bot.send_message(
            admin_tg_id,
            f"💬 <b>Ҷавоби мизоҷ:</b>\n👤 {name} (<code>{client_code}</code>)\n\n{m.text}",
            parse_mode="HTML", reply_markup=kb,
        )
        await m.answer("✅ Паёми шумо фиристода шуд!")
    except Exception:
        await m.answer("⚠️ Хатогӣ рух дод.")
    await state.clear()


# =======================================================
# 9. ОТЗЫВЫ
# =======================================================

@router.callback_query(F.data.startswith("rev_"))
async def handle_review(c: types.CallbackQuery):
    parts = c.data.split("_", 2)
    rating = int(parts[1])
    track = parts[2]

    session = get_session()
    # Находим пользователя по Telegram ID
    user = session.query(User).filter(User.telegram_id == c.from_user.id).first()

    if not user:
        session.close()
        await c.answer("Хатогӣ: Мизоҷ ёфт нашуд.")
        return

    lang = user.language if user else 'tg'

    # Проверяем, нет ли уже отзыва на этот трек
    existing = session.query(Review).filter(Review.track_code == track).first()
    if not existing:
        # ЗАПИСЫВАЕМ ВНУТРЕННИЙ user.id, А НЕ ТЕЛЕГРАМ ID
        session.add(Review(user_id=user.id, track_code=track, rating=rating))
        session.commit()

    session.close()

    try:
        await c.message.edit_text(MESSAGES[lang]['review_thanks'], parse_mode="HTML")
    except Exception:
        pass
    await c.answer("Ташаккур! / Спасибо!")


@router.callback_query(F.data == "apply_courier")
async def apply_courier_start(c: types.CallbackQuery):
    session = get_session()
    user = session.query(User).filter(User.telegram_id == c.from_user.id).first()

    if user.is_courier:
        await c.answer("✅ Шумо аллакай курьер ҳастед!", show_alert=True)
        session.close()
        return

    session.close()

    text = (
        "🛵 <b>Дархост барои курьер шудан</b>\n\n"
        "Дар айни замон мо танҳо дар шаҳри <b>Душанбе</b> курьер қабул мекунем.\n\n"
        "Оё шумо мехоҳед дархост фиристед? Админ маълумоти шуморо тафтиш мекунад."
    )

    kb = InlineKeyboardMarkup(inline_keyboard=[
        [InlineKeyboardButton(text="✅ Бале, фиристодан", callback_data="confirm_courier_app")],
        [InlineKeyboardButton(text="❌ Бекор кардан", callback_data="close_admin")]
    ])

    await c.message.answer(text, reply_markup=kb, parse_mode="HTML")
    await c.answer()


@router.callback_query(F.data == "confirm_courier_app")
async def confirm_app(c: types.CallbackQuery):
    session = get_session()
    user = session.query(User).filter(User.telegram_id == c.from_user.id).first()

    # Текст уведомления для админа
    admin_text = (
        "🔔 <b>ДАРХОСТИ НАВ БАРОИ КУРЬЕР!</b>\n\n"
        f"👤 ФИО: {user.full_name}\n"
        f"🆔 Код: <code>{user.client_code}</code>\n"
        f"📱 Тел: <code>{user.phone_number}</code>\n"
        f"📍 Шаҳр: <b>Душанбе</b>\n"
        f"🆔 TG ID: <code>{user.telegram_id}</code>"
    )

    # Кнопки для админа
    from config import ADMINS
    kb_admin = InlineKeyboardMarkup(inline_keyboard=[
        [
            InlineKeyboardButton(text="✅ Одобрить", callback_data=f"approve_cour:{user.id}"),
            InlineKeyboardButton(text="❌ Отклонить", callback_data=f"reject_cour:{user.id}")
        ]
    ])

    # Отправляем всем админам
    for admin_id in ADMINS:
        try:
            await c.message.bot.send_message(admin_id, admin_text, reply_markup=kb_admin, parse_mode="HTML")
        except:
            pass

    session.close()
    await c.message.edit_text("✅ <b>Дархости шумо фиристода шуд!</b>\nПас аз тафтиши админ ба шумо паём мерасад.",
                              parse_mode="HTML")


@router.callback_query(F.data.startswith("track_china:"))
async def track_china_callback(c: types.CallbackQuery):
    track_code = c.data.split(":")[1]

    # Показываем уведомление, что бот "думает"
    await c.answer("⏳ Дархост ба Чин...")

    session_db = get_session()
    parcel = session_db.query(Parcel).filter(Parcel.track_code == track_code).first()

    now = datetime.now()
    # Проверка кэша (4 часа), чтобы экономить квоты
    if parcel and parcel.china_status_cache and parcel.china_status_updated_at:
        if now - parcel.china_status_updated_at < timedelta(hours=4):
            await c.message.answer(
                f"🇨🇳 <b>Маълумот аз Чин (Кэш):</b>\n📦 {track_code}\n\n{parcel.china_status_cache}",
                parse_mode="HTML"
            )
            session_db.close()
            return

    # Если в кэше нет — идем в API
    china_data = await fetch_17track_info(track_code)

    # Сохраняем в кэш
    if parcel:
        parcel.china_status_cache = china_data
        parcel.china_status_updated_at = now
        session_db.commit()

    session_db.close()

    await c.message.answer(
        f"🇨🇳 <b>Маълумоти нав аз Чин:</b>\n📦 {track_code}\n\n{china_data}",
        parse_mode="HTML"
    )

@router.callback_query(RegistrationState.waiting_for_gender, F.data.startswith("gender_"))
async def process_gender(c: types.CallbackQuery, state: FSMContext):
    gender = "male" if c.data == "gender_male" else "female"
    await state.update_data(gender=gender)
    await c.answer()
    # Переходим к выбору города
    await _ask_region_registration(c.message, state)


@router.callback_query(RegistrationState.waiting_for_region, F.data.startswith("region_"))
async def process_region_selection(c: types.CallbackQuery, state: FSMContext):
    region = c.data[len("region_"):]
    await state.update_data(region=region)
    data = await state.get_data()
    lang = data.get('language', 'tg')

    cities = CITIES_BY_REGION.get(region, [])
    kb_rows = []
    for i in range(0, len(cities), 2):
        row = [InlineKeyboardButton(text=f"📍 {cities[i]}", callback_data=f"city_{cities[i]}")]
        if i + 1 < len(cities):
            row.append(InlineKeyboardButton(text=f"📍 {cities[i+1]}", callback_data=f"city_{cities[i+1]}"))
        kb_rows.append(row)
    # Кнопка назад
    kb_rows.append([InlineKeyboardButton(
        text="◀️ Ба қафо" if lang == 'tg' else "◀️ Назад",
        callback_data="back_to_regions"
    )])

    text = (f"🏙 <b>Шаҳри худро интихоб кунед ({region}):</b>"
            if lang == 'tg' else
            f"🏙 <b>Выберите город ({region}):</b>")

    await c.message.edit_text(text, reply_markup=InlineKeyboardMarkup(inline_keyboard=kb_rows),
                              parse_mode="HTML")
    await state.set_state(RegistrationState.waiting_for_city)
    await c.answer()


@router.callback_query(F.data == "back_to_regions")
async def back_to_regions(c: types.CallbackQuery, state: FSMContext):
    await _ask_region_registration(c.message, state)
    await c.answer()


@router.message(ClaimParcelState.waiting_for_screenshot, F.photo)
async def claim_screenshot_received(message: types.Message, state: FSMContext):
    data = await state.get_data()
    track_code = data.get('claim_track')

    session = get_session()
    user = session.query(User).filter(User.telegram_id == message.from_user.id).first()
    session.close()

    # Отправляем запрос всем админам
    from config import ADMINS
    kb = InlineKeyboardMarkup(inline_keyboard=[
        [
            InlineKeyboardButton(text="✅ Тасдиқ кардан",
                                 callback_data=f"claim_yes:{track_code}:{message.from_user.id}"),
            InlineKeyboardButton(text="❌ Рад кардан", callback_data=f"claim_no:{track_code}:{message.from_user.id}"),
        ]
    ])
    for admin_id in ADMINS:
        try:
            await message.bot.send_photo(
                admin_id,
                message.photo[-1].file_id,
                caption=(
                    f"📋 <b>Дархости тасдиқи бор</b>\n\n"
                    f"👤 {user.full_name} (<code>{user.client_code}</code>)\n"
                    f"📦 Трек: <code>{track_code}</code>\n"
                    f"📱 Тел: <code>{user.phone_number}</code>"
                ),
                parse_mode="HTML",
                reply_markup=kb
            )
        except Exception:
            pass

    await message.answer(
        "✅ <b>Дархости шумо фиристода шуд!</b>\n"
        "Пас аз тасдиқи админ ба шумо паём мерасад.",
        parse_mode="HTML"
    )
    await state.clear()


@router.message(ClaimParcelState.waiting_for_screenshot)
async def claim_no_photo(message: types.Message, state: FSMContext):
    await message.answer("📸 Лутфан <b>расм</b> равон кунед (скриншот).", parse_mode="HTML")


# =======================================================
# 8. БАЛАНС И ФИНАНСЫ (КЛИЕНТ)
# =======================================================

@router.message(F.text.in_([MESSAGES['tg']['btn_balance'], MESSAGES['ru']['btn_balance']]))
async def show_balance(message: types.Message, state: FSMContext):
    """Показывает баланс и долг клиента"""
    await state.clear()
    session = get_session()
    user = session.query(User).filter(User.telegram_id == message.from_user.id).first()
    lang = user.language if user else 'tg'
    t = MESSAGES.get(lang, MESSAGES['tg'])

    if not user:
        await message.answer("❌ Пользователь не найден")
        return

    # Получаем баланс из таблицы Balance
    from database import Balance
    balance = session.query(Balance).filter(Balance.user_id == user.id).first()
    session.close()

    if not balance or balance.amount == 0:
        await message.answer(t['balance_title'] + "\n\n" + t['balance_no_debt'], parse_mode="HTML")
    else:
        text = f"{t['balance_title']}\n\n{t['balance_debt'].format(amount=balance.amount)}"
        await message.answer(text, parse_mode="HTML")


@router.message(F.text.in_([MESSAGES['tg']['btn_history'], MESSAGES['ru']['btn_history']]))
async def show_payment_history(message: types.Message, state: FSMContext):
    """Показывает историю платежей клиента"""
    await state.clear()
    session = get_session()
    user = session.query(User).filter(User.telegram_id == message.from_user.id).first()
    lang = user.language if user else 'tg'
    t = MESSAGES.get(lang, MESSAGES['tg'])

    if not user:
        await message.answer("❌ Пользователь не найден")
        return

    from database import Payment
    payments = session.query(Payment).filter(Payment.user_id == user.id).order_by(Payment.created_at.desc()).limit(20).all()
    session.close()

    if not payments:
        await message.answer(t['payment_history_title'] + "\n\n" + t['payment_history_empty'], parse_mode="HTML")
        return

    text = f"{t['payment_history_title']}\n\n"
    for p in payments:
        payment_type = "➕ Начисление" if p.payment_type == "charge" else "✅ Оплата"
        if lang == 'tg':
            payment_type = "➕ Бадл" if p.payment_type == "charge" else "✅ Пардохт"
        
        text += (
            f"{payment_type}: {p.amount} TJS\n"
            f"📝 {p.description or '—'}\n"
            f"🕒 {p.created_at.strftime('%d.%m.%Y %H:%M')}\n\n"
        )

    # Отправляем текст (если длинный, разобьем)
    if len(text) > 4096:
        for chunk in [text[i:i+4096] for i in range(0, len(text), 4096)]:
            await message.answer(chunk, parse_mode="HTML")
    else:
        await message.answer(text, parse_mode="HTML")


@router.message(F.text.in_([MESSAGES['tg']['btn_stats'], MESSAGES['ru']['btn_stats']]))
async def show_my_stats(message: types.Message, state: FSMContext):
    """Показывает статистику клиента"""
    await state.clear()
    session = get_session()
    user = session.query(User).filter(User.telegram_id == message.from_user.id).first()
    lang = user.language if user else 'tg'
    t = MESSAGES.get(lang, MESSAGES['tg'])

    if not user:
        await message.answer("❌ Пользователь не найден")
        return

    # Получаем все посылки пользователя
    all_parcels = session.query(Parcel).filter(Parcel.owner_telegram_id == user.telegram_id).all()
    
    # Получаем доставленные посылки
    delivered_parcels = session.query(Parcel).filter(
        Parcel.owner_telegram_id == user.telegram_id,
        Parcel.status.in_(["Дода шуд", "Доставлено", "Delivered"])
    ).all()

    # Вычисляем сумму за последний месяц
    from datetime import timedelta
    month_ago = datetime.utcnow() - timedelta(days=30)
    month_parcels = session.query(Parcel).filter(
        Parcel.owner_telegram_id == user.telegram_id,
        Parcel.updated_at >= month_ago
    ).all()
    
    total_cost_month = sum(p.cost_tjs or 0 for p in month_parcels)
    
    session.close()

    total_parcels = len(all_parcels)
    delivered_count = len(delivered_parcels)
    active_count = total_parcels - delivered_count

    text = (
        f"{t['my_stats_title']}\n\n"
        f"📦 <b>Ҳама борҳо:</b> {total_parcels}\n"
        f"✅ <b>Дода шуда:</b> {delivered_count}\n"
        f"🔄 <b>Дар раҳ:</b> {active_count}\n"
        f"💰 <b>Қиммати як моҳ охир:</b> {total_cost_month:.2f} TJS\n"
    )

    if lang == 'ru':
        text = (
            f"{t['my_stats_title']}\n\n"
            f"📦 <b>Всего грузов:</b> {total_parcels}\n"
            f"✅ <b>Доставлено:</b> {delivered_count}\n"
            f"🔄 <b>В пути:</b> {active_count}\n"
            f"💰 <b>Стоимость за последний месяц:</b> {total_cost_month:.2f} TJS\n"
        )

    await message.answer(text, parse_mode="HTML")