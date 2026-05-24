from datetime import datetime, timezone, timedelta
# handlers/admin.py
import os
import re
from io import BytesIO
import numpy as np
import cv2
import pandas as pd
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
from aiogram.exceptions import TelegramBadRequest
from openpyxl.utils import get_column_letter
from openpyxl.styles import Alignment

from aiogram import Router, types, F
from aiogram.filters import Command, StateFilter
from aiogram.fsm.context import FSMContext
from aiogram.types import InlineKeyboardMarkup, InlineKeyboardButton, FSInputFile
from PIL import Image
from sqlalchemy.orm import session
from database import get_session, Parcel, User, Review, set_setting_value, get_setting_value
from openpyxl.styles import Alignment, Font # Добавьте Font сюда

from openpyxl.styles import Alignment, Font
from openpyxl.utils import get_column_letter
import os
from sqlalchemy.orm import joinedload
from states import CalcState, AdminState, FinanceAdminState


active_chats: dict[int, int] = {}  # user_telegram_id -> admin_telegram_id
admin_messages_for_user: dict[int, list[int]] = {} # NEW: user_telegram_id -> list of message_ids

try:
    from pyzbar.pyzbar import decode as pyzbar_decode
except ImportError:
    pyzbar_decode = None

from database import get_session, Parcel, User, set_setting_value, get_setting_value
from config import ADMINS, DB_NAME

router = Router()

BASE_DIR = os.path.dirname(os.path.abspath(__file__))

ARCHIVE_FILE = os.path.join(BASE_DIR, "archive_delivered.xlsx")
TJ_TZ = timezone(timedelta(hours=5))


# --- ДОБАВИТЬ ЭТУ ФУНКЦИЮ В handlers/admin.py ---
async def notify_all_about_ownerless(bot, count: int, tracks: list):
    """Рассылает всем пользователям уведомление, что найдены грузы без хозяина."""
    import asyncio
    s = get_session()
    users = s.query(User).all()
    s.close()

    if count == 1:
        txt = (
            f"⚠️ <b>ДИҚҚАТ! Бори бесоҳиб!</b>\n\n"
            f"Мо ба склад бори наверо қабул кардем, ки соҳибаш номаълум аст:\n"
            f"📦 <code>{tracks[0]}</code>\n\n"
            f"Лутфан, профили худро санҷед ва агар ин бори шумо бошад, онро тавассути тугмаи «➕ Иловаи трек-код» ба қайд гиред!"
        )
    else:
        tr_list = "\n".join([f"• <code>{t}</code>" for t in tracks[:20]])
        if count > 20:
            tr_list += f"\n...ва боз {count - 20} тои дигар."
        txt = (
            f"⚠️ <b>ДИҚҚАТ! {count} Бори бесоҳиб!</b>\n\n"
            f"Мо ба склад борҳои наверо қабул кардем, ки соҳибашон номаълум аст:\n"
            f"{tr_list}\n\n"
            f"Лутфан, профили худро санҷед ва трек-кодҳоятонро ворид кунед, то борҳоятон гум нашаванд!"
        )

    for u in users:
        try:
            await bot.send_message(u.telegram_id, txt, parse_mode="HTML")
            await asyncio.sleep(0.05)  # Пауза чтобы избежать спам-блока от Telegram
        except Exception:
            pass



# ==========================================
# ВСПОМОГАТЕЛЬНАЯ ФУНКЦИЯ: ОТЗЫВЫ И АРХИВ
# ==========================================
async def send_review_prompt(bot, owner_tg: int, track_code: str):
    s = get_session()
    user = s.query(User).filter(User.telegram_id == owner_tg).first()
    lang = user.language if user else 'tg'
    s.close()
    
    from texts import MESSAGES
    from keyboards import get_review_kb
    try:
        await bot.send_message(
            owner_tg,
            MESSAGES[lang]['review_prompt'],
            parse_mode="HTML",
            reply_markup=get_review_kb(track_code)
        )
    except Exception:
        pass


def archive_parcels(parcels: list) -> None:
    """
    Добавляет список грузов в архивный Excel-файл.
    Если файл уже существует — дописывает строки в конец.
    Если нет — создаёт новый.
    Автоматически подстраивает ширину столбцов.
    """
    now = pd.Timestamp.now().strftime("%Y-%m-%d %H:%M")

    rows = []
    for p in parcels:
        if p.owner:
            owner_info = f"{p.owner.full_name} ({p.owner.client_code}, {p.owner.phone_number})"
            city = p.owner.city or "—"
        else:
            owner_info = "Моли бе соҳиб"
            city = "—"
        rows.append({
            "Трек-код":        p.track_code,
            "Тавсиф":          p.description or "",
            "Охирин статус":   p.status,
            "Соҳиби мол":      owner_info,
            "Шаҳр":            city,
            "Сана (доставка)": now,
        })

    new_df = pd.DataFrame(rows)

    if os.path.exists(ARCHIVE_FILE):
        # Файл уже есть — читаем и дописываем
        existing_df = pd.read_excel(ARCHIVE_FILE, engine="openpyxl")
        combined_df = pd.concat([existing_df, new_df], ignore_index=True)
    else:
        combined_df = new_df

    with pd.ExcelWriter(ARCHIVE_FILE, engine="openpyxl") as writer:
        combined_df.to_excel(writer, index=False, sheet_name="Доставлено")
        ws = writer.sheets["Доставлено"]

        for col_idx, col_name in enumerate(combined_df.columns, start=1):
            col_letter = get_column_letter(col_idx)
            max_len = len(str(col_name))
            for cell_value in combined_df[col_name].astype(str):
                line_max = max((len(line) for line in cell_value.split("\n")), default=0)
                if line_max > max_len:
                    max_len = line_max
            final_width = min(max_len + 4, 80)
            ws.column_dimensions[col_letter].width = final_width
            if final_width >= 30:
                for row in ws.iter_rows(min_col=col_idx, max_col=col_idx):
                    for cell in row:
                        cell.alignment = Alignment(wrap_text=True, vertical="top")

        ws.row_dimensions[1].height = 20


# ==========================================
# 1. ГЛАВНОЕ МЕНЮ АДМИНА
# ==========================================
# ==========================================
# 1. ГЛАВНОЕ МЕНЮ АДМИНА
# ==========================================

# Создаем отдельную функцию для отправки панели
async def send_admin_panel(bot, chat_id, user_id):
    if user_id not in ADMINS:
        return


    kg  = get_setting_value("rate_kg")
    kub = get_setting_value("rate_kub")


    text = (
        f"🛠 <b>Саҳифаи идоракунӣ </b>\n\n"
        f"📊 <b>Танзимоти ҷорӣ:</b>\n"
        f"⚖️ Тариф (КГ): <b>{kg} TJS</b>\n"

    )

    kb = InlineKeyboardMarkup(inline_keyboard=[[
            InlineKeyboardButton(text="📥 Гузориш", callback_data="download_db"),
            InlineKeyboardButton(text="💾 БЭКАП", callback_data="get_backup"),
        ],[
            InlineKeyboardButton(text="📦 Архиви доставка", callback_data="download_archive"),
            InlineKeyboardButton(text="👥 Мизоҷон", callback_data="download_users"),
        ],[InlineKeyboardButton(text="⭐ Отзывҳо ва Топ мизоҷон", callback_data="download_reviews")],[
            InlineKeyboardButton(text="📢 Паём ба ҳама", callback_data="broadcast"),
            InlineKeyboardButton(text="🛵 Доставчикҳо", callback_data="manage_couriers"),
        ],[

            InlineKeyboardButton(text="⚖️ Нархи КГ", callback_data="set_kg"),
            InlineKeyboardButton(text="📦 Нархи ҲАҶМ", callback_data="set_kub"),
        ],[
            InlineKeyboardButton(text="➕ Вуруди дастӣ", callback_data="manual_add"),
            InlineKeyboardButton(text="📋 Вуруди омавӣ", callback_data="mass_add"),
        ],[InlineKeyboardButton(text="🔍 Ҷустуҷӯ (KGO)", callback_data="search_tjk")],[InlineKeyboardButton(text="📊 Статистика", callback_data="admin_stats")], [InlineKeyboardButton(text="📋 Бесхозные товары", callback_data="download_ownerless")],
        [InlineKeyboardButton(text="❌ Маҳкам кардан", callback_data="close_admin")],
    ])
    await bot.send_message(chat_id, text, reply_markup=kb, parse_mode="HTML")


@router.message(Command("admin"))
async def open_admin_panel(message: types.Message):
    # Вызов при команде /admin
    await send_admin_panel(message.bot, message.chat.id, message.from_user.id)

@router.callback_query(F.data == "back_to_admin")
async def back_to_admin_panel(callback: types.CallbackQuery):
    # Вызов при нажатии "Ба қафо"
    await callback.message.delete()
    # Передаем правильный ID пользователя (callback.from_user.id)
    await send_admin_panel(callback.bot, callback.message.chat.id, callback.from_user.id)
    await callback.answer()

@router.callback_query(F.data == "close_admin")
async def close_panel(callback: types.CallbackQuery):
    await callback.message.delete()


@router.callback_query(F.data == "admin_stats")
async def show_admin_stats(callback: types.CallbackQuery):
    await callback.message.edit_text("⏳ Ҳисобкунӣ...")
    import io

    s = get_session()
    total_users = s.query(User).count()
    total_parcels = s.query(Parcel).count()

    # Подробная статистика по статусам
    total_delivered = s.query(Parcel).filter(Parcel.status == "Дода шуд").count()
    total_china = s.query(Parcel).filter(Parcel.status == "Дар склад(Хитой)").count()
    total_way = s.query(Parcel).filter(Parcel.status == "Дар роҳ").count()
    total_dush = s.query(Parcel).filter(Parcel.status == "Ба Душанбе омад").count()

    today = datetime.now()
    dates = [(today - timedelta(days=i)).strftime('%m-%d') for i in range(6, -1, -1)]
    counts = []

    for i in range(6, -1, -1):
        day_start = (today - timedelta(days=i)).replace(hour=0, minute=0, second=0, microsecond=0)
        day_end = day_start + timedelta(days=1)
        c = s.query(Parcel).filter(Parcel.updated_at >= day_start, Parcel.updated_at < day_end).count()
        counts.append(c)

    s.close()

    # Улучшенный график высокого качества
    plt.figure(figsize=(9, 6))
    bars = plt.bar(dates, counts, color='#4CAF50', edgecolor='black')
    plt.title("Трек-кодҳои иловашуда (7 рӯзи охир)", fontsize=14, fontweight='bold')
    plt.xlabel("Сана", fontsize=12)
    plt.ylabel("Миқдор", fontsize=12)
    plt.xticks(rotation=45)
    plt.grid(axis='y', linestyle='--', alpha=0.7)

    # Добавляем цифры над столбиками
    for bar in bars:
        yval = bar.get_height()
        plt.text(bar.get_x() + bar.get_width() / 2, yval + (max(counts) * 0.02 if max(counts) > 0 else 0.1),
                 int(yval), ha='center', va='bottom', fontsize=11, fontweight='bold')

    plt.tight_layout()

    buf = io.BytesIO()
    # dpi=300 делает график в высоком разрешении
    plt.savefig(buf, format='png', dpi=300)
    buf.seek(0)
    plt.close()

    stat_text = (
        f"📊 <b>Статистикаи муфассали система:</b>\n\n"
        f"👥 Ҳамаи мизоҷон: <b>{total_users}</b>\n"
        f"📦 Ҳамаи борҳо: <b>{total_parcels}</b>\n\n"
        f"🇨🇳 Дар Чин: <b>{total_china}</b>\n"
        f"🚚 Дар роҳ: <b>{total_way}</b>\n"
        f"🇹🇯 Дар Душанбе: <b>{total_dush}</b>\n"
        f"✅ Дода шуд: <b>{total_delivered}</b>\n\n"
        f"📈 <i>Графики 7 рӯзи охир бо сифати баланд нишон дода шудааст.</i>"
    )


    # Статистика по регионам и городам
    CITIES_BY_REGION_ADMIN = {
        "Душанбе": ["Душанбе"],
        "НТМ": ["Ҳисор", "Турсунзода", "Шаҳринав", "Рӯдакӣ", "Ваҳдат"],
        "Хатлон": ["Бохтар", "Кӯлоб", "Данғара", "Ховалинг", "Ёвон", "Восеъ"],
        "Суғд": ["Хуҷанд", "Истаравшан", "Бӯстон", "Исфара", "Конибодом", "Б.Ғафуров", "Ҷ.Расулов"],
        "ВМКБ": ["Хоруғ", "Ишкошим", "Рӯшон", "Шуғнон", "Мурғоб"],
    }

    s2 = get_session()
    region_stats = ""
    for region, cities in CITIES_BY_REGION_ADMIN.items():
        region_users = s2.query(User).filter(User.city.in_(cities)).count()
        region_parcels = (
            s2.query(Parcel)
            .join(User, Parcel.owner_telegram_id == User.telegram_id)
            .filter(User.city.in_(cities))
            .count()
        )
        # Добавляем регион только если там есть хотя бы 1 пользователь или посылка
        if region_users > 0 or region_parcels > 0:
            region_stats += f"\n🗺 <b>{region}</b> — {region_users} нафар, {region_parcels} бор"
            for city in cities:
                city_users = s2.query(User).filter(User.city == city).count()
                if city_users > 0:
                    city_parcels = (
                        s2.query(Parcel)
                        .join(User, Parcel.owner_telegram_id == User.telegram_id)
                        .filter(User.city == city)
                        .count()
                    )
                    region_stats += f"\n  📍 {city}: {city_users} нафар, {city_parcels} бор"
    s2.close()

    stat_text += f"\n\n📊 <b>Аз рӯи вилоятҳо:</b>{region_stats}"

    file = types.BufferedInputFile(buf.read(), filename="stats_high_res.png")

    try:
        await callback.message.delete()
    except:
        pass

    kb = InlineKeyboardMarkup(inline_keyboard=[[InlineKeyboardButton(text="◀️ Ба қафо", callback_data="back_to_admin")]
                                               ])
    await callback.message.answer_photo(photo=file, caption=stat_text, parse_mode="HTML", reply_markup=kb)

# --- ПОИСК КЛИЕНТА ПО TJK ---
@router.callback_query(F.data == "search_tjk")
async def ask_search_tjk(c: types.CallbackQuery, state: FSMContext):
    await c.message.answer("✍️ Коди муштариро нависед (масалан: <code>KGO-1234</code>):", parse_mode="HTML")
    await state.set_state(AdminState.waiting_for_search_tjk)
    await c.answer()


@router.message(AdminState.waiting_for_search_tjk)
async def process_search_tjk(m: types.Message, state: FSMContext):
    code = m.text.strip().upper()
    if code.startswith("KGO-"):
        await show_client_bulk_menu(m, code, m.bot)
    else:
        await m.answer("⚠️ Код бояд бо KGO- сар шавад.")
    await state.clear()


# ==========================================
# 2. БЭКАП И ОТЧЕТЫ
# ==========================================
@router.callback_query(F.data == "get_backup")
async def send_backup(callback: types.CallbackQuery):
    db_file_path = DB_NAME.replace("sqlite:///", "")
    if os.path.exists(db_file_path):
        await callback.message.answer_document(
            FSInputFile(db_file_path),
            caption=f"💾 <b>Резервная копия</b>\nСана: {pd.Timestamp.now().strftime('%d.%m.%Y %H:%M')}",
            parse_mode="HTML",
        )
    else:
        await callback.message.answer("❌ Файл ёфт нашуд.")
    await callback.answer()


@router.callback_query(F.data == "download_archive")
async def download_archive(callback: types.CallbackQuery):
    if not os.path.exists(ARCHIVE_FILE):
        await callback.message.answer("📭 Архив ҳанӯз холи аст — ягон бор дода нашудааст.")
        await callback.answer()
        return

    await callback.message.answer("⏳ Таҳияи архиви муфассал аз рӯи шаҳрҳо...")

    try:
        # Читаем общую базу архива
        df_all = pd.read_excel(ARCHIVE_FILE, engine="openpyxl")

        # Создаем временный файл для отправки
        export_path = os.path.join(BASE_DIR, "archive_export.xlsx")

        with pd.ExcelWriter(export_path, engine="openpyxl") as writer:
            # 1. ОБЩАЯ ТАБЛИЦА (Все города)
            df_all.to_excel(writer, index=False, sheet_name="Ҳамаи борҳо")
            ws_all = writer.sheets["Ҳамаи борҳо"]

            # Вспомогательная функция для красоты Excel
            def format_sheet(ws, df):
                for col_idx, col_name in enumerate(df.columns, start=1):
                    col_letter = get_column_letter(col_idx)
                    max_len = len(str(col_name))
                    for cell_value in df[col_name].astype(str):
                        line_max = max((len(line) for line in cell_value.split("\n")), default=0)
                        if line_max > max_len:
                            max_len = line_max
                    final_width = min(max_len + 4, 60)
                    ws.column_dimensions[col_letter].width = final_width

                    # Жирный заголовок
                    ws[f"{col_letter}1"].font = Font(bold=True)
                    ws[f"{col_letter}1"].alignment = Alignment(horizontal="center", vertical="center")

                    # Перенос текста для широких колонок
                    if final_width >= 30:
                        for row in ws.iter_rows(min_col=col_idx, max_col=col_idx, min_row=2):
                            for cell in row:
                                cell.alignment = Alignment(wrap_text=True, vertical="top")

            format_sheet(ws_all, df_all)

            # 2. РАЗБИВКА ПО ГОРОДАМ (Отдельные листы)
            if "Шаҳр" in df_all.columns:
                # Получаем список всех уникальных городов в архиве
                cities = df_all["Шаҳр"].dropna().unique()

                for city in cities:
                    # Имя листа в Excel не может быть длиннее 31 символа
                    safe_city_name = str(city)[:30].replace("/", "").replace("\\", "")

                    # Фильтруем данные только для этого города
                    df_city = df_all[df_all["Шаҳр"] == city]

                    # Создаем лист для города
                    df_city.to_excel(writer, index=False, sheet_name=safe_city_name)
                    format_sheet(writer.sheets[safe_city_name], df_city)

        # Отправляем готовый файл
        await callback.message.answer_document(
            FSInputFile(export_path),
            caption=(
                f"📦 <b>Архиви борҳои дода шуда</b>\n"
                f"Сана: {pd.Timestamp.now(tz=TJ_TZ).strftime('%d.%m.%Y %H:%M')}\n\n"
                f"<i>Файл дорои саҳифаи умумӣ ва саҳифаҳо барои ҳар як шаҳр мебошад.</i>"
            ),
            parse_mode="HTML",
        )

        # Удаляем временный файл после отправки
        if os.path.exists(export_path):
            os.remove(export_path)

    except Exception as e:
        await callback.message.answer(f"⚠️ Хатогӣ ҳангоми сохтани архив: {e}")

    await callback.answer()


@router.callback_query(F.data == "download_users")
async def export_users(callback: types.CallbackQuery):
    await callback.message.answer("⏳ Таҳияи рӯйхати мизоҷон...")
    session = get_session()
    users = session.query(User).order_by(User.id).all()

    if not users:
        await callback.message.answer("❌ Ягон мизоҷ ёфт нашуд.")
        session.close()
        return

    data = []
    for u in users:
        data.append({
            "ID": u.id,
            "ФИО": u.full_name or "",
            "Рақами телефон": u.phone_number or "",
            "Коди мизоҷ": u.client_code or "",
            "Шаҳр": u.city or "—",
            "Суроға": u.address or "",
            "Борҳои фаъол": len(u.parcels),
        })
    session.close()

    df = pd.DataFrame(data)
    file_path = os.path.join(BASE_DIR, "users_report.xlsx")

    with pd.ExcelWriter(file_path, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Мизоҷон")
        ws = writer.sheets["Мизоҷон"]

        for col_idx, col_name in enumerate(df.columns, start=1):
            col_letter = get_column_letter(col_idx)
            # Вычисляем максимальную длину в колонке
            max_len = max(df[col_name].astype(str).map(len).max(), len(str(col_name)))
            ws.column_dimensions[col_letter].width = min(max_len + 4, 50)

            # Стили заголовка
            ws[f"{col_letter}1"].font = Font(bold=True)
            ws[f"{col_letter}1"].alignment = Alignment(horizontal="center")

    await callback.message.answer_document(
        FSInputFile(file_path),
        caption=f"👥 <b>Рӯйхати мизоҷон</b>\n📊 Ҷамъ: <b>{len(users)} нафар</b>",
        parse_mode="HTML"
    )
    await callback.answer()


@router.callback_query(F.data == "download_reviews")
async def export_reviews(callback: types.CallbackQuery):
    await callback.message.answer("⏳ Таҳияи гузориш...")

    session = get_session()
    try:
        all_reviews = (
            session.query(Review)
            .options(joinedload(Review.user))
            .order_by(Review.created_at.desc())
            .all()
        )

        review_data = []
        user_stats = {}

        for r in all_reviews:
            u = r.user

            if not u:
                if getattr(r, "user_id", None):
                    u = session.query(User).filter(User.id == r.user_id).first()
                elif getattr(r, "telegram_id", None):
                    u = session.query(User).filter(User.telegram_id == r.telegram_id).first()

            client_code = u.client_code if u and u.client_code else "—"
            full_name = u.full_name if u and u.full_name else "—"
            phone = u.phone_number if u and u.phone_number else "—"

            rating_val = r.rating if r.rating is not None else 0
            try:
                rating_val = int(rating_val)
            except Exception:
                rating_val = 0

            created_text = "—"
            if getattr(r, "created_at", None):
                try:
                    created_text = r.created_at.strftime("%Y-%m-%d %H:%M")
                except Exception:
                    created_text = str(r.created_at)

            review_data.append({
                "Трек-код": getattr(r, "track_code", "—") or "—",
                "Баҳо (Ситора)": rating_val if rating_val > 0 else "—",
                "Коди мизоҷ": client_code,
                "ФИО": full_name,
                "Сана": created_text,
            })

            if u:
                if u.id not in user_stats:
                    active_count = len(u.parcels) if getattr(u, "parcels", None) is not None else 0
                    user_stats[u.id] = {
                        "Коди мизоҷ": client_code,
                        "ФИО": full_name,
                        "Телефон": phone,
                        "Борҳои фаъол": active_count,
                        "rating_sum": 0,
                        "review_count": 0
                    }

                user_stats[u.id]["rating_sum"] += rating_val
                user_stats[u.id]["review_count"] += 1

        # Добавляем пользователей без отзывов, но с активными посылками
        users = session.query(User).all()
        for u in users:
            active_parcels = len(u.parcels) if getattr(u, "parcels", None) is not None else 0
            if u.id not in user_stats and active_parcels > 0:
                user_stats[u.id] = {
                    "Коди мизоҷ": u.client_code or "—",
                    "ФИО": u.full_name or "—",
                    "Телефон": u.phone_number or "—",
                    "Борҳои фаъол": active_parcels,
                    "rating_sum": 0,
                    "review_count": 0
                }

    finally:
        session.close()

    user_data = []
    for _, stats in user_stats.items():
        avg_rating = stats["rating_sum"] / stats["review_count"] if stats["review_count"] > 0 else 0
        user_data.append({
            "Коди мизоҷ": stats["Коди мизоҷ"],
            "ФИО": stats["ФИО"],
            "Телефон": stats["Телефон"],
            "Борҳои фаъол": stats["Борҳои фаъол"],
            "Миқдори отзывҳо": stats["review_count"],
            "Баҳои миёна": round(avg_rating, 2) if avg_rating > 0 else "—"
        })

    user_data.sort(key=lambda x: (x["Миқдори отзывҳо"], x["Борҳои фаъол"]), reverse=True)

    df_users = pd.DataFrame(
        user_data,
        columns=["Коди мизоҷ", "ФИО", "Телефон", "Борҳои фаъол", "Миқдори отзывҳо", "Баҳои миёна"]
    )
    df_reviews = pd.DataFrame(
        review_data,
        columns=["Трек-код", "Баҳо (Ситора)", "Коди мизоҷ", "ФИО", "Сана"]
    )

    file_path = os.path.join(BASE_DIR, "reviews_top_users.xlsx")

    with pd.ExcelWriter(file_path, engine="openpyxl") as writer:
        df_users.to_excel(writer, index=False, sheet_name="Топ Мизоҷон")
        df_reviews.to_excel(writer, index=False, sheet_name="Ҳамаи Отзывҳо")

        for sheet_name, df in [
            ("Топ Мизоҷон", df_users),
            ("Ҳамаи Отзывҳо", df_reviews),
        ]:
            ws = writer.sheets[sheet_name]
            ws.freeze_panes = "A2"
            ws.row_dimensions[1].height = 22

            # Заголовок
            for cell in ws[1]:
                cell.font = Font(bold=True)
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

            # Ширина столбцов
            for col_idx, col_name in enumerate(df.columns, start=1):
                col_letter = get_column_letter(col_idx)
                max_len = len(str(col_name))

                if not df.empty and col_name in df.columns:
                    for value in df[col_name].astype(str):
                        if value:
                            max_len = max(max_len, max(len(line) for line in value.split("\n")))

                ws.column_dimensions[col_letter].width = min(max_len + 4, 45)

            # Выравнивание данных
            for row in ws.iter_rows(min_row=2):
                for cell in row:
                    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

            # Автофильтр
            ws.auto_filter.ref = ws.dimensions

    await callback.message.answer_document(
        FSInputFile(file_path),
        caption=(
            "⭐ <b>Гузориши отзывҳо ва Топ мизоҷон</b>\n\n"
            "Дар файл 2 саҳифа мавҷуд аст:\n"
            "1. Топ мизоҷон\n"
            "2. Ҳамаи отзывҳо"
        ),
        parse_mode="HTML"
    )
    await callback.answer()


@router.callback_query(F.data == "download_db")
async def export_database(callback: types.CallbackQuery):
    await callback.message.answer("⏳ Таҳияи гузоришҳо аз рӯи шаҳрҳо...")
    session = get_session()
    parcels = session.query(Parcel).all()

    city_data = {}
    ownerless_data = []

    for p in parcels:
        if p.owner:
            city = p.owner.city or "Номаълум"
            owner_info = f"{p.owner.full_name} ({p.owner.client_code}, {p.owner.phone_number})"
        else:
            city = "Бе соҳиб"
            owner_info = "Моли бе соҳиб"

        row = {
            "Трек-код": p.track_code,
            "Тавсиф": p.description or "",
            "Статус": p.status,
            "Соҳиби мол": owner_info,
            "Сана": p.updated_at.strftime("%Y-%m-%d %H:%M") if p.updated_at else "",
        }

        if city == "Бе соҳиб":
            ownerless_data.append(row)
        else:
            if city not in city_data: city_data[city] = []
            city_data[city].append(row)
    session.close()

    if not city_data and not ownerless_data:
        await callback.message.answer("❌ База холи аст.")
        return

    def save_excel(data, city_name):
        file_path = os.path.join(BASE_DIR, f"report_{city_name}.xlsx")
        df = pd.DataFrame(data)
        with pd.ExcelWriter(file_path, engine="openpyxl") as writer:
            df.to_excel(writer, index=False, sheet_name=city_name)
            ws = writer.sheets[city_name]

            # --- ЛОГИКА ПОДБОРА ШИРИНЫ ---
            for col_idx, col_name in enumerate(df.columns, start=1):
                col_letter = get_column_letter(col_idx)
                # Берем длину заголовка
                max_len = len(str(col_name))
                # Сравниваем с длиной данных в ячейках
                for val in df[col_name].astype(str):
                    max_len = max(max_len, len(val))

                ws.column_dimensions[col_letter].width = min(max_len + 5, 60)

                # Делаем заголовок жирным
                ws[f"{col_letter}1"].font = Font(bold=True)
                ws[f"{col_letter}1"].alignment = Alignment(horizontal="center")
        return file_path

    # 1. Отправляем отчеты по городам
    for city, data in city_data.items():
        path = save_excel(data, city)
        await callback.message.answer_document(FSInputFile(path), caption=f"📊 <b>Шаҳр: {city}</b>", parse_mode="HTML")

    # 2. Отправляем бесхозные товары
    if ownerless_data:
        path = save_excel(ownerless_data, "Be_sohib")
        await callback.message.answer_document(FSInputFile(path), caption=f"⚠️ <b>Борҳои бе соҳиб</b>",
                                               parse_mode="HTML")

    # =====================================================================
    # 3. ДОБАВЛЕННЫЙ БЛОК: Общая таблица всех посылок (GENERAL)
    # =====================================================================
    all_rows = []

    # Собираем данные по городам и добавляем колонку "Шаҳр"
    for city, rows in city_data.items():
        for row in rows:
            row_with_city = dict(row)
            row_with_city["Шаҳр"] = city  # Добавляем город в общий файл
            all_rows.append(row_with_city)

    # Собираем бесхозные товары
    for row in ownerless_data:
        row_with_city = dict(row)
        row_with_city["Шаҳр"] = "Бе соҳиб"
        all_rows.append(row_with_city)

    # Генерируем и отправляем общий файл
    if all_rows:
        general_path = os.path.join(BASE_DIR, "report_GENERAL.xlsx")

        # Переставляем колонку "Шаҳр" в удобное место (например, после Владельца)
        df_all = pd.DataFrame(all_rows)
        cols = ["Трек-код", "Тавсиф", "Статус", "Соҳиби мол", "Шаҳр", "Сана"]
        df_all = df_all[cols]

        with pd.ExcelWriter(general_path, engine="openpyxl") as writer:
            df_all.to_excel(writer, index=False, sheet_name="Ҳамаи борҳо")
            ws = writer.sheets["Ҳамаи борҳо"]
            for col_idx, col_name in enumerate(df_all.columns, start=1):
                col_letter = get_column_letter(col_idx)
                max_len = len(str(col_name))
                for val in df_all[col_name].astype(str):
                    max_len = max(max_len, len(val))
                ws.column_dimensions[col_letter].width = min(max_len + 5, 60)
                ws[f"{col_letter}1"].font = Font(bold=True)
                ws[f"{col_letter}1"].alignment = Alignment(horizontal="center")

        await callback.message.answer_document(
            FSInputFile(general_path),
            caption="📋 <b>Умумӣ — ҳамаи борҳо</b>",
            parse_mode="HTML"
        )
    # =====================================================================

    await callback.answer()

# ==========================================
# 3. НАСТРОЙКИ И РАССЫЛКА
# ==========================================




@router.callback_query(F.data == "set_kg")
async def ask_kg(c: types.CallbackQuery, state: FSMContext):
    await c.message.answer("Нархи нав барои 1 кг (бо сомонӣ TJS):")
    await state.set_state(AdminState.waiting_for_new_kg_rate)
    await c.answer()

@router.message(AdminState.waiting_for_new_kg_rate)
async def set_kg(m: types.Message, state: FSMContext):
    try:
        set_setting_value("rate_kg", str(float(m.text.replace(',', '.'))))
        await m.answer("✅ Тариф нав карда шуд.")
    except Exception:
        await m.answer("❌ Рақам нависед!")
    await state.clear()


@router.callback_query(F.data == "set_kub")
async def ask_kub(c: types.CallbackQuery, state: FSMContext):
    await c.message.answer("Нархи нав барои 1 м³ (бо сомонӣ TJS):")
    await state.set_state(AdminState.waiting_for_new_kub_rate)
    await c.answer()

@router.message(AdminState.waiting_for_new_kub_rate)
async def set_kub(m: types.Message, state: FSMContext):
    try:
        set_setting_value("rate_kub", str(float(m.text.replace(',', '.'))))
        await m.answer("✅ Тариф барои ҳаҷм (м³) нав карда шуд.")
    except Exception:
        await m.answer("❌ Рақам нависед!")
    await state.clear()




@router.callback_query(F.data == "broadcast")
async def ask_bc(c: types.CallbackQuery, state: FSMContext):
    await c.message.answer("✍️ Тексти паёмро нависед:")
    await state.set_state(AdminState.waiting_for_broadcast_text)
    await c.answer()


@router.message(AdminState.waiting_for_broadcast_text)
async def do_bc(m: types.Message, state: FSMContext):
    s = get_session()
    users = s.query(User).all()
    s.close()
    cnt = 0
    await m.answer(f"🚀 Паём ба {len(users)} нафар равон шуда истодааст...")
    for u in users:
        try:
            await m.send_copy(u.telegram_id)
            cnt += 1
        except Exception:
            pass
    await m.answer(f"✅ Расид: {cnt}")
    await state.clear()


# ==========================================
# 4. МЕНЮ ГРУЗА И КЛИЕНТА
# ==========================================

async def show_track_menu(obj, track_code, bot):
    s = get_session()
    p = s.query(Parcel).filter(Parcel.track_code == track_code).first()
    info = f"📦 <b>{track_code}</b>"
    has_owner = False
    if p:
        info += f"\n🔖 {p.status}"
        if p.owner:
            info += f"\n👤 {p.owner.full_name}"
            has_owner = True
        if p.description:
            info += f" ({p.description})"
    else:
        info += "\n🆕 Бори нав (дар база нест)"
    s.close()

    rows = [
        [
            InlineKeyboardButton(text="🇨🇳 Склад",          callback_data=f"st:china:{track_code}"),
            InlineKeyboardButton(text="🚚 Ба роҳ баромад", callback_data=f"st:way:{track_code}"),
        ],
        [
            InlineKeyboardButton(text="🇹🇯 Душанбе",              callback_data=f"st:dush:{track_code}"),
            InlineKeyboardButton(text="✅ Дода шуд (Удалить)", callback_data=f"st:done:{track_code}"),
        ],
    ]
    if has_owner:
        rows.append([InlineKeyboardButton(text="📷 ФОТО КЛИЕНТУ", callback_data=f"photo:{track_code}")])
    rows.append([InlineKeyboardButton(text="✏️ Бо даст", callback_data=f"man:{track_code}")])
    kb = InlineKeyboardMarkup(inline_keyboard=rows)

    try:
        if isinstance(obj, types.Message):
            await obj.answer(info, reply_markup=kb, parse_mode="HTML")
        else:
            await obj.message.edit_text(info, reply_markup=kb, parse_mode="HTML")
    except TelegramBadRequest:
        pass


async def show_client_bulk_menu(obj, client_code, bot):
    s = get_session()
    user = s.query(User).filter(User.client_code == client_code).first()
    if not user:
        s.close()
        if isinstance(obj, types.Message):
            await obj.answer("❌ Клиент ёфт нашуд!")
        return

    count = len(user.parcels)
    is_blocked = user.is_blocked
    info = (
        f"👤 <b>Мизоҷ:</b> {user.full_name}\n"
        f"🆔 Код: <code>{user.client_code}</code>\n"
        f"📱 Тел: <code>{user.phone_number}</code>\n"
        f"📦 <b>Борҳои фаъол: {count} дона</b>\n"
        f"{'🚫 <b>БАСТА АСТ</b>' if is_blocked else '✅ Фаъол'}\n\n"
        f"Идоракунии умумӣ:"
    )
    s.close()

    rows = []
    if count > 0:
        rows = [
            [InlineKeyboardButton(text=f"🇨🇳 Ҳама ба Склад ({count})",   callback_data=f"bulk:china:{user.id}")],
            [InlineKeyboardButton(text=f"🚚 Ҳама ба Роҳ ({count})",       callback_data=f"bulk:way:{user.id}")],
            [InlineKeyboardButton(text=f"🇹🇯 Ҳама ба Душанбе ({count})", callback_data=f"bulk:dush:{user.id}")],
            [InlineKeyboardButton(text=f"✅ Ҳама дода шуданд (УДАЛИТЬ)", callback_data=f"bulk:done:{user.id}")],
        ]
    # Кнопка блокировки
    block_text = "✅ Кушодан (Разблокировать)" if is_blocked else "🚫 Бастан (Заблокировать)"
    rows.append([InlineKeyboardButton(text=block_text, callback_data=f"toggle_block:{user.id}")])

    rows.append([InlineKeyboardButton(text="📩 Паём ба мизоҷ", callback_data=f"msg_client:{user.id}")])

    if count > 0:
        rows.append([InlineKeyboardButton(text="🛵 Ба доставчик додан", callback_data=f"assign_cour_user:{user.id}")])

    rows.append([InlineKeyboardButton(text="❌ Маҳкам кардан", callback_data="close_admin")])

    kb = InlineKeyboardMarkup(inline_keyboard=rows)

    try:
        if isinstance(obj, types.Message):
            await obj.answer(info, reply_markup=kb, parse_mode="HTML")
        else:
            await obj.message.edit_text(info, reply_markup=kb, parse_mode="HTML")
    except TelegramBadRequest:
        pass


# ==========================================
# 5. ВУРУДИ ОМАВӢ (МАССОВЫЙ ВВОД ТРЕКОВ)
# ==========================================

@router.callback_query(F.data == "mass_add")
async def mass_add_start(c: types.CallbackQuery, state: FSMContext):
    """Шаг 1 — запрашиваем список трек-кодов."""
    await c.message.answer(
        "📋 <b>Вуруди омавӣ</b>\n\n"
        "Ҳамаи трек-кодҳоро нависед.\n"
        "Ҳар код дар як сатр, ё бо фосила/вергул ҷудо кунед:\n\n"
        "<i>Мисол:\n"
        "YT2345678901\n"
        "SF1234567890\n"
        "JT9876543210</i>",
        parse_mode="HTML",
    )
    await state.set_state(AdminState.waiting_for_mass_tracks)
    await c.answer()


@router.message(AdminState.waiting_for_mass_tracks)
async def mass_add_got_codes(m: types.Message, state: FSMContext):
    """Шаг 2 — парсим коды, показываем превью и кнопки выбора статуса."""
    raw    = m.text or ""
    tokens = re.split(r"[\s,;]+", raw.strip())
    codes  = [t.strip().upper() for t in tokens if len(t.strip()) >= 4]

    if not codes:
        await m.answer("⚠️ Ягон трек-код ёфт нашуд. Дубора нависед.")
        return

    await state.update_data(mass_codes=codes)

    # Превью (первые 20)
    preview = "\n".join(f"• <code>{c}</code>" for c in codes[:20])
    if len(codes) > 20:
        preview += f"\n… ва боз <b>{len(codes) - 20}</b> дона"

    kb = InlineKeyboardMarkup(inline_keyboard=[
        [InlineKeyboardButton(text="🇨🇳 Дар склад (Хитой)", callback_data="mass_st:china")],
        [InlineKeyboardButton(text="🚚 Дар роҳ",             callback_data="mass_st:way")],
        [InlineKeyboardButton(text="🇹🇯 Ба Душанбе омад",   callback_data="mass_st:dush")],
        [InlineKeyboardButton(text="✅ Дода шуд (Удалить)", callback_data="mass_st:done")],
        [InlineKeyboardButton(text="❌ Бекор кардан",        callback_data="mass_cancel")],
    ])

    await m.answer(
        f"✅ <b>{len(codes)} трек-код</b> қабул шуд:\n\n{preview}\n\n"
        f"⬇️ Статусро интихоб кунед:",
        reply_markup=kb,
        parse_mode="HTML",
    )


@router.callback_query(F.data == "mass_cancel")
async def mass_cancel(c: types.CallbackQuery, state: FSMContext):
    """Отмена массового ввода."""
    await state.clear()
    await c.message.edit_text("❌ Вуруди омавӣ бекор карда шуд.")
    await c.answer()


@router.callback_query(F.data.startswith("mass_st:"))
async def mass_apply_status(c: types.CallbackQuery, state: FSMContext):
    """
    Шаг 3 — главная логика массового ввода:
      • Если груз уже есть в БД и у него есть владелец → обновляем статус,
        отправляем ОДНО сводное уведомление владельцу (не спамим на каждый трек).
      • Если груза нет → создаём запись без владельца («бори бесоҳиб»).
      • Если у существующего груза нет владельца → оставляем так, добавляем в список бесхозных.
      • После обработки всех кодов:
          - Если есть бесхозные → рассылаем уведомление ВСЕМ пользователям.
    """
    data  = await state.get_data()
    codes = data.get("mass_codes", [])
    await state.clear()

    if not codes:
        await c.answer("Кодҳо ёфт нашуданд.", show_alert=True)
        return

    code_key   = c.data.split(":", 1)[1]
    s_map      = {
        "china": "Дар склад(Хитой)",
        "way":   "Дар роҳ",
        "dush":  "Ба Душанбе омад",
        "done":  "Дода шуд",
    }
    new_status = s_map.get(code_key, code_key)

    progress_msg = await c.message.answer(
        f"⏳ <b>{len(codes)} трек-код</b> коркард мешавад…",
        parse_mode="HTML",
    )
    await c.answer()

    session = get_session()

    # Для группировки уведомлений: owner_telegram_id → [track_code, ...]
    owner_tracks_map: dict[int, list[str]] = {}
    ownerless_codes:  list[str] = []
    updated_count = 0
    created_count = 0
    deleted_count = 0

    # ── Первый проход: собираем данные, меняем статусы / удаляем ──────────────
    for track in codes:
        p = session.query(Parcel).filter(Parcel.track_code == track).first()

        if code_key == "done":
            if p:
                owner_tg = p.owner_telegram_id
                if owner_tg:
                    owner_tracks_map.setdefault(owner_tg, []).append(track)
                else:
                    ownerless_codes.append(track)
                # ── Архивируем перед удалением ──
                try:
                    archive_parcels([p])
                except Exception as e:
                    print(f"⚠️ archive_parcels error: {e}")
                session.delete(p)
                deleted_count += 1
            # Если кода вообще нет в базе — пропускаем
        else:
            if p:
                p.status = new_status
                updated_count += 1
                owner_tg = p.owner_telegram_id
                if owner_tg:
                    owner_tracks_map.setdefault(owner_tg, []).append(track)
                else:
                    ownerless_codes.append(track)
            else:
                # Новый груз — создаём как бесхозный
                session.add(Parcel(track_code=track, status=new_status))
                ownerless_codes.append(track)
                created_count += 1

    session.commit()
    try:
        update_ownerless_excel()
    except Exception as e:
        print(f"⚠️ update_ownerless_excel error: {e}")

    # ── Второй проход: отправляем сводные уведомления владельцам ─────────────
    notified = 0
    for owner_tg, tracks in owner_tracks_map.items():
        if code_key == "done":
            text_owner = (
                f"✅ <b>Борҳои шумо дода шуданд ({len(tracks)} дона):</b>\n"
                + "\n".join(f"📦 <code>{t}</code>" for t in tracks)
                + "\n\nТашаккур барои ҳамкорӣ! 🙏"
            )
        else:
            if len(tracks) == 1:
                text_owner = (
                    f"🔔 <b>Хабари муҳим!</b>\n\n"
                    f"📦 Трек: <code>{tracks[0]}</code>\n"
                    f"➡️ Статус: <b>{new_status}</b>"
                )
            else:
                lines = "\n".join(f"📦 <code>{t}</code>" for t in tracks)
                text_owner = (
                    f"🔔 <b>Хабари муҳим!</b>\n\n"
                    f"Статуси <b>{len(tracks)} бор</b> иваз шуд:\n"
                    f"{lines}\n"
                    f"➡️ <b>{new_status}</b>"
                )
        try:
            await c.message.bot.send_message(owner_tg, text_owner, parse_mode="HTML")
            if code_key == "done" and tracks:
                await send_review_prompt(c.message.bot, owner_tg, tracks[0])
            notified += 1
        except Exception:
            pass

    session.close()

    # ── Итоговый отчёт для админа ─────────────────────────────────────────────
    report_lines = [f"✅ <b>Вуруди омавӣ анҷом ёфт!</b>\n"]
    if updated_count: report_lines.append(f"🔄 Нав карда шуд: <b>{updated_count}</b>")
    if created_count: report_lines.append(f"🆕 Ба база илова шуд: <b>{created_count}</b>")
    if deleted_count: report_lines.append(f"🗑 Аз база нест шуд: <b>{deleted_count}</b>")
    report_lines.append(f"📣 Соҳибон огоҳ карда шуданд: <b>{notified}</b>")

    if ownerless_codes:
        ownerless_preview = "\n".join(f"• <code>{t}</code>" for t in ownerless_codes[:30])
        if len(ownerless_codes) > 30:
            ownerless_preview += f"\n… ва боз {len(ownerless_codes) - 30} дона"
        report_lines.append(
            f"\n⚠️ <b>Бори бесоҳиб: {len(ownerless_codes)} дона</b>\n{ownerless_preview}"
        )

    await progress_msg.edit_text("\n".join(report_lines), parse_mode="HTML")

    # ── Рассылка ВСЕМ пользователям о бесхозных грузах ───────────────────────
    if ownerless_codes:
        session2  = get_session()
        all_users = session2.query(User).all()
        session2.close()

        broadcast_text = (
            f"📢 <b>Огоҳӣ барои ҳамаи мизоҷон!</b>\n\n"
            f"Дар базаи мо <b>{len(ownerless_codes)} бор</b> мавҷуд аст, "
            f"ки соҳибашон ҳанӯз муайян нашудааст.\n\n"
            f"🔍 Лутфан профили худро тафтиш кунед — шояд яке аз борҳо барои шумо бошад!\n"
            f"Дар профил трек-кодро илова кунед, то бор ба шумо пайваст гардад."
        )

        sent = 0
        for u in all_users:
            try:
                await c.message.bot.send_message(u.telegram_id, broadcast_text, parse_mode="HTML")
                sent += 1
            except Exception:
                pass

        await c.message.answer(
            f"📣 Паём дар бораи <b>{len(ownerless_codes)}</b> бори бесоҳиб "
            f"ба <b>{sent}</b> нафар фиристода шуд.",
            parse_mode="HTML",
        )


# ==========================================
# 6. УМНЫЙ СКАНЕР v3.0
# ==========================================

try:
    import zxingcpp
    ZXING_AVAILABLE = True
except ImportError:
    ZXING_AVAILABLE = False

try:
    from pyzbar.pyzbar import decode as pyzbar_decode, ZBarSymbol
    PYZBAR_AVAILABLE = True
except ImportError:
    PYZBAR_AVAILABLE = False


def scan_with_all_engines(img_np: np.ndarray) -> tuple[list, list]:
    barcodes = []
    qr_codes = []

    if ZXING_AVAILABLE:
        try:
            results = zxingcpp.read_barcodes(img_np)
            for r in results:
                text = r.text.strip().upper()
                if len(text) < 4:
                    continue
                fmt = str(r.format).upper()
                if "QR" in fmt:
                    qr_codes.append(text)
                else:
                    barcodes.append(text)
        except Exception:
            pass

    if PYZBAR_AVAILABLE:
        try:
            pil  = Image.fromarray(img_np)
            objs = pyzbar_decode(pil)
            for o in objs:
                text = o.data.decode("utf-8", errors="ignore").strip().upper()
                if len(text) < 4:
                    continue
                if o.type == "QRCODE":
                    qr_codes.append(text)
                else:
                    barcodes.append(text)
        except Exception:
            pass

    try:
        det = cv2.QRCodeDetector()
        res, _, _ = det.detectAndDecode(
            img_np if len(img_np.shape) == 3 else cv2.cvtColor(img_np, cv2.COLOR_GRAY2BGR)
        )
        if res and len(res) > 4:
            qr_codes.append(res.strip().upper())
    except Exception:
        pass

    return list(dict.fromkeys(barcodes)), list(dict.fromkeys(qr_codes))


def find_and_crop_barcode_regions(img_bgr: np.ndarray) -> list[np.ndarray]:
    regions = []
    gray    = cv2.cvtColor(img_bgr, cv2.COLOR_BGR2GRAY)
    h, w    = gray.shape

    grad_x   = cv2.Sobel(gray, cv2.CV_32F, 1, 0, ksize=3)
    grad_y   = cv2.Sobel(gray, cv2.CV_32F, 0, 1, ksize=3)
    gradient = cv2.subtract(cv2.convertScaleAbs(grad_x), cv2.convertScaleAbs(grad_y))
    _, thresh = cv2.threshold(gradient, 50, 255, cv2.THRESH_BINARY)
    kernel   = cv2.getStructuringElement(cv2.MORPH_RECT, (21, 7))
    closed   = cv2.morphologyEx(thresh, cv2.MORPH_CLOSE, kernel)
    closed   = cv2.erode(closed, None, iterations=4)
    closed   = cv2.dilate(closed, None, iterations=4)

    contours, _ = cv2.findContours(closed, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)
    for cnt in sorted(contours, key=cv2.contourArea, reverse=True)[:5]:
        x, y, cw, ch = cv2.boundingRect(cnt)
        if cw > 60 and ch > 20 and cw > ch * 1.5:
            pad  = 20
            crop = img_bgr[max(0, y-pad):min(h, y+ch+pad), max(0, x-pad):min(w, x+cw+pad)]
            if crop.size > 0:
                regions.append(crop)

    for gy in range(3):
        for gx in range(3):
            tile = img_bgr[gy*h//3:(gy+1)*h//3+h//6, gx*w//3:(gx+1)*w//3+w//6]
            if tile.size > 0:
                regions.append(tile)

    return regions


def build_preprocessing_variants(img_bgr: np.ndarray) -> list[np.ndarray]:
    variants = []
    gray     = cv2.cvtColor(img_bgr, cv2.COLOR_BGR2GRAY)
    h, w     = img_bgr.shape[:2]
    clahe    = cv2.createCLAHE(clipLimit=3.0, tileGridSize=(8, 8))

    variants.append(img_bgr)
    variants.append(gray)
    for scale in [2, 3]:
        variants.append(cv2.resize(gray, (w*scale, h*scale), interpolation=cv2.INTER_CUBIC))
    variants.append(clahe.apply(gray))
    variants.append(cv2.adaptiveThreshold(gray, 255, cv2.ADAPTIVE_THRESH_GAUSSIAN_C, cv2.THRESH_BINARY, 11, 2))
    variants.append(cv2.adaptiveThreshold(gray, 255, cv2.ADAPTIVE_THRESH_MEAN_C, cv2.THRESH_BINARY, 15, 3))
    _, otsu = cv2.threshold(gray, 0, 255, cv2.THRESH_BINARY + cv2.THRESH_OTSU)
    variants.append(otsu)
    variants.append(cv2.bitwise_not(otsu))
    variants.append(cv2.filter2D(gray, -1, np.array([[0,-1,0],[-1,5,-1],[0,-1,0]])))
    blurred = cv2.GaussianBlur(gray, (3, 3), 0)
    _, blur_thresh = cv2.threshold(blurred, 0, 255, cv2.THRESH_BINARY + cv2.THRESH_OTSU)
    variants.append(blur_thresh)
    variants.append(cv2.equalizeHist(gray))
    variants.append(cv2.resize(clahe.apply(gray), (w*2, h*2), interpolation=cv2.INTER_CUBIC))

    return variants


def update_ownerless_excel():
    """Генерирует/обновляет Excel файл с бесхозными товарами."""
    session = get_session()
    ownerless = session.query(Parcel).filter(
        Parcel.owner_telegram_id == None
    ).all()
    session.close()

    file_path = os.path.join(BASE_DIR, "ownerless_parcels.xlsx")

    if not ownerless:
        # Если бесхозных нет — удаляем файл
        if os.path.exists(file_path):
            os.remove(file_path)
        return

    rows = [{
        "Трек-код": p.track_code,
        "Тавсиф": p.description or "—",
        "Статус": p.status,
        "Сана": p.updated_at.strftime("%Y-%m-%d %H:%M") if p.updated_at else "—",
    } for p in ownerless]

    df = pd.DataFrame(rows)
    with pd.ExcelWriter(file_path, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Бесхозные")
        ws = writer.sheets["Бесхозные"]
        for col_idx, col_name in enumerate(df.columns, start=1):
            col_letter = get_column_letter(col_idx)
            max_len = max(df[col_name].astype(str).map(len).max(), len(col_name))
            ws.column_dimensions[col_letter].width = min(max_len + 4, 50)
            ws[f"{col_letter}1"].font = Font(bold=True)


@router.message(F.photo, StateFilter(None))
async def scan_handler(m: types.Message):
    if m.from_user.id not in ADMINS:
        return

    status = await m.answer("👀 Кодро меҷӯям...")

    try:
        f    = await m.bot.get_file(m.photo[-1].file_id)
        data = BytesIO()
        await m.bot.download_file(f.file_path, data)

        orig_pil = Image.open(data).convert("RGB")
        orig_bgr = cv2.cvtColor(np.array(orig_pil), cv2.COLOR_RGB2BGR)

        all_barcodes: list[str] = []
        all_qr:       list[str] = []

        def is_valid(code: str) -> bool:
            if len(code) < 5:
                return False
            bad = ["HTTP", "WWW.", "TAOBAO", "ALIEXPRESS", "TMALL", "JD.COM",
                   "ALIPAY", "WEIXIN", "QQ.COM", "YOUKU"]
            return not any(b in code for b in bad)

        def process_image(img_bgr: np.ndarray):
            for variant in build_preprocessing_variants(img_bgr):
                b, q = scan_with_all_engines(variant)
                all_barcodes.extend(b)
                all_qr.extend(q)
                if any(is_valid(c) for c in all_barcodes):
                    return

        rotate_map = {
            90:  cv2.ROTATE_90_CLOCKWISE,
            180: cv2.ROTATE_180,
            270: cv2.ROTATE_90_COUNTERCLOCKWISE,
        }

        for angle in [0, 90, 180, 270]:
            rotated = orig_bgr if angle == 0 else cv2.rotate(orig_bgr, rotate_map[angle])
            process_image(rotated)
            if any(is_valid(c) for c in all_barcodes):
                break

        if not any(is_valid(c) for c in all_barcodes):
            for region in find_and_crop_barcode_regions(orig_bgr):
                for angle in [0, 90, 180, 270]:
                    rot = region if angle == 0 else cv2.rotate(region, rotate_map[angle])
                    process_image(rot)
                if any(is_valid(c) for c in all_barcodes):
                    break

        clean_barcodes = [c for c in dict.fromkeys(all_barcodes) if is_valid(c)]
        clean_qr       = [c for c in dict.fromkeys(all_qr)       if is_valid(c)]
        final_code     = None

        if clean_barcodes:
            tracking = [c for c in clean_barcodes if any(ch.isalpha() for ch in c)]
            final_code = max(tracking or clean_barcodes, key=len)
        elif clean_qr:
            tjk = [c for c in clean_qr if c.startswith("KGO-")]
            if tjk:
                final_code = tjk[0]
            else:
                await status.edit_text(
                    "⚠️ Сканнер танҳо QR-истинодро ёфт (Taobao/реклама).\n"
                    "📌 Штрих-кодро наздиктар гиред."
                )
                return
        else:
            await status.edit_text(
                "❌ Код ёфт нашуд.\n\n"
                "💡 Маслиҳат:\n"
                "• Фақат штрих-кодро акс гиред\n"
                "• Равшаноии хуб бошад\n"
                "• Наздиктар гиред\n"
                "• Камераро рост нигоҳ доред"
            )
            return

        await status.delete()

        if final_code.startswith("KGO-"):
            await show_client_bulk_menu(m, final_code, m.bot)
        else:
            await show_track_menu(m, final_code, m.bot)

    except Exception as e:
        await status.edit_text(f"⚠️ Хатогии техникӣ: {e}")


# ==========================================
# 7. ВУРУДИ ДАСТӢ (РУЧНОЙ ВВОД)
# ==========================================

@router.callback_query(F.data == "manual_add")
async def manual_add(c: types.CallbackQuery, state: FSMContext):
    await c.message.answer("Трек-код ё Коди мизоҷ (KGO-xxxx):")
    await state.set_state(AdminState.waiting_for_track_code)
    await c.answer()


@router.message(AdminState.waiting_for_track_code)
async def manual_code(m: types.Message, state: FSMContext):
    code = m.text.strip().upper()
    if code.startswith("KGO-"):
        await show_client_bulk_menu(m, code, m.bot)
    else:
        await show_track_menu(m, code, m.bot)
    await state.clear()


# ==========================================
# 8. ЛОГИКА ДЕЙСТВИЙ (ФОТО, СТАТУСЫ)
# ==========================================

@router.callback_query(F.data.startswith("photo:"))
async def ask_photo(c: types.CallbackQuery, state: FSMContext):
    track = c.data.split(":", 1)[1]
    await state.update_data(track=track)
    await c.message.answer("📷 Расм равон кунед:")
    await state.set_state(AdminState.waiting_for_parcel_photo)
    await c.answer()


@router.message(AdminState.waiting_for_parcel_photo, F.photo)
async def send_photo_to_user(m: types.Message, state: FSMContext):
    d     = await state.get_data()
    track = d["track"]
    s     = get_session()
    p     = s.query(Parcel).filter(Parcel.track_code == track).first()
    if p and p.owner_telegram_id:
        try:
            await m.bot.send_photo(
                p.owner_telegram_id,
                m.photo[-1].file_id,
                caption=f"📷 <b>Фотоотчет</b>\nГруз: <code>{track}</code>\nСтатус: {p.status}",
                parse_mode="HTML",
            )
            await m.answer("✅ Расм равон шуд!")
        except Exception:
            await m.answer("⚠️ Равон нашуд.")
    else:
        await m.answer("❌ Соҳиб нест.")
    s.close()
    await show_track_menu(m, track, m.bot)
    await state.clear()


@router.callback_query(F.data.startswith("bulk:"))
async def bulk_update(c: types.CallbackQuery):
    parts   = c.data.split(":")
    code    = parts[1]
    user_id = int(parts[2])
    s_map   = {"china": "Дар склад(Хитой)", "way": "Дар роҳ", "dush": "Ба Душанбе омад", "done": "Дода шуд"}
    st      = s_map.get(code, code)

    session = get_session()
    user    = session.query(User).filter(User.id == user_id).first()

    count = 0
    if user:
        if code == "done":
            parcels_to_delete = list(user.parcels)
            count = len(parcels_to_delete)
            # ── Архивируем перед удалением ──
            try:
                archive_parcels(parcels_to_delete)
            except Exception as e:
                print(f"⚠️ archive_parcels error: {e}")
            for p in parcels_to_delete:
                session.delete(p)
            session.commit()
            try:
                await c.message.bot.send_message(
                    user.telegram_id,
                    f"✅ <b>Ҳамаи борҳои шумо ({count} дона) дода шуданд!</b>\nТашаккур барои ҳамкорӣ!",
                    parse_mode="HTML",
                )
                if count > 0:
                    await send_review_prompt(c.message.bot, user.telegram_id, parcels_to_delete[0].track_code)
            except Exception:
                pass
            await c.answer(f"🗑 {count} бор аз база тоза шуд!")
        else:
            targets = list(user.parcels)
            count   = len(targets)
            for p in targets:
                p.status = st
            session.commit()
            if count > 0:
                try:
                    await c.message.bot.send_message(
                        user.telegram_id,
                        f"🔔 <b>Хабари муҳим!</b>\n\nСтатуси <b>{count} бор</b> иваз шуд:\n➡️ <b>{st}</b>",
                        parse_mode="HTML",
                    )
                except Exception:
                    pass
            await c.answer(f"✅ {count} бор нав шуд!")

    session.close()
    await show_client_bulk_menu(c, user.client_code, c.message.bot)


@router.callback_query(F.data.startswith("st:"))
async def status_click(c: types.CallbackQuery):
    parts = c.data.split(":", 2)
    code  = parts[1]
    track = parts[2]
    s_map = {"china": "Дар склад(Хитой)", "way": "Дар роҳ", "dush": "Ба Душанбе омад", "done": "Дода шуд"}
    st    = s_map.get(code, code)

    s = get_session()
    p = s.query(Parcel).filter(Parcel.track_code == track).first()

    if p:
        if code == "done":
            if p.owner_telegram_id:
                try:
                    await c.message.bot.send_message(
                        p.owner_telegram_id,
                        f"✅ <b>Бор дода шуд!</b>\nТрек: <code>{track}</code>",
                        parse_mode="HTML",
                    )
                    await send_review_prompt(c.message.bot, p.owner_telegram_id, track)
                except Exception:
                    pass
            # ── Архивируем перед удалением ──
            try:
                archive_parcels([p])
            except Exception as e:
                print(f"⚠️ archive_parcels error: {e}")
            s.delete(p)
            s.commit()
            s.close()
            await c.message.edit_text(
                f"🗑 <b>Бор {track} дода шуд ва аз база нест карда шуд.</b>",
                reply_markup=None,
                parse_mode="HTML",
            )
            await c.answer("Удалено!")
            return
        else:
            p.status = st
            s.commit()
            if p.owner_telegram_id:
                try:
                    await c.message.bot.send_message(
                        p.owner_telegram_id,
                        f"🔔 <b>{track}</b>\nСтатус: {st}",
                        parse_mode="HTML",
                    )
                except Exception:
                    pass
    else:
        if code != "done":
            s.add(Parcel(track_code=track, status=st))
            s.commit()

    s.close()
    await c.answer(f"✅ {st}")
    await show_track_menu(c, track, c.message.bot)


@router.callback_query(F.data.startswith("man:"))
async def man_click(c: types.CallbackQuery, state: FSMContext):
    track = c.data.split(":", 1)[1]
    await state.update_data(track=track)
    await c.message.answer("Статусро ворид кунед:")
    await state.set_state(AdminState.waiting_for_status)
    await c.answer()


@router.message(AdminState.waiting_for_status)
async def man_save(m: types.Message, state: FSMContext):
    d = await state.get_data()
    s = get_session()
    p = s.query(Parcel).filter(Parcel.track_code == d["track"]).first()
    if p:
        p.status = m.text
        s.commit()
    s.close()
    await m.answer(f"✅ Статус: {m.text}")
    await show_track_menu(m, d["track"], m.bot)
    await state.clear()

@router.callback_query(F.data.startswith("toggle_block:"))
async def toggle_block(c: types.CallbackQuery):
    user_id = int(c.data.split(":")[1])
    session = get_session()
    user = session.query(User).filter(User.id == user_id).first()
    if not user:
        session.close()
        await c.answer("❌ Мизоҷ ёфт нашуд.", show_alert=True)
        return
    user.is_blocked = not user.is_blocked
    session.commit()
    client_code = user.client_code
    status_text = "🚫 Мизоҷ баста шуд!" if user.is_blocked else "✅ Мизоҷ кушода шуд!"
    session.close()
    await c.answer(status_text, show_alert=True)
    await show_client_bulk_menu(c, client_code, c.message.bot)


@router.callback_query(F.data.startswith("msg_client:"))
async def ask_client_message(c: types.CallbackQuery, state: FSMContext):
    user_id = int(c.data.split(":", 1)[1])
    await state.update_data(msg_user_id=user_id)
    await c.message.answer("✍️ Тексти паёмро нависед:")
    await state.set_state(AdminState.waiting_for_client_message)
    await c.answer()


@router.message(AdminState.waiting_for_client_message)
async def send_message_to_client(m: types.Message, state: FSMContext):
    d = await state.get_data()
    user_id = d["msg_user_id"]
    s = get_session()
    user = s.query(User).filter(User.id == user_id).first()
    s.close()

    if not user:
        await m.answer("❌ Мизоҷ ёфт нашуд.")
        await state.clear()
        return

    existing_admin = active_chats.get(user.telegram_id)
    if existing_admin and existing_admin != m.from_user.id:
        await m.answer(
            f"⚠️ Бо ин мизоҷ аллакай диалог кушода аст.\n"
            f"Лутфан интизор шавед то диалог пӯшида шавад."
        )
        await state.clear()
        return

    active_chats[user.telegram_id] = m.from_user.id

    kb = InlineKeyboardMarkup(inline_keyboard=[[InlineKeyboardButton(text="📩 Ҷавоб додан", callback_data="user_reply")]
                                               ])
    try:
        msg = await m.bot.send_message(
            user.telegram_id,
            f"📩 <b>Паём аз Kayon Cargo:</b>\n\n{m.text}",
            parse_mode="HTML",
            reply_markup=kb,
        )
        # Сохраняем ID сообщения, чтобы потом удалить
        admin_messages_for_user.setdefault(user.telegram_id, []).append(msg.message_id)

        await m.answer(f"✅ Паём ба {user.full_name} фиристода шуд!\n\n⏳ Интизори ҷавоб...")
    except Exception:
        await m.answer("⚠️ Паём фиристода нашуд.")
        active_chats.pop(user.telegram_id, None)

    await state.clear()


@router.callback_query(F.data.startswith("admin_reply:"))
async def admin_reply_prompt(c: types.CallbackQuery, state: FSMContext):
    user_tg_id = int(c.data.split(":", 1)[1])
    await state.update_data(reply_to_user_tg=user_tg_id)
    await c.message.answer("✍️ Ҷавоби худро нависед:")
    await state.set_state(AdminState.waiting_for_client_reply)
    await c.answer()


@router.message(AdminState.waiting_for_client_reply)
async def send_reply_to_user(m: types.Message, state: FSMContext):
    d = await state.get_data()
    user_tg_id = d.get("reply_to_user_tg")

    kb = InlineKeyboardMarkup(inline_keyboard=[[InlineKeyboardButton(text="📩 Ҷавоб додан", callback_data="user_reply")],
                                               ])
    try:
        msg = await m.bot.send_message(
            user_tg_id,
            f"📩 <b>Паём аз Kayon Cargo:</b>\n\n{m.text}",
            parse_mode="HTML",
            reply_markup=kb,
        )
        # Сохраняем ID сообщения
        admin_messages_for_user.setdefault(user_tg_id, []).append(msg.message_id)

        await m.answer("✅ Ҷавоб фиристода шуд!")
    except Exception:
        await m.answer("⚠️ Ҷавоб фиристода нашуд.")

    await state.clear()


@router.callback_query(F.data.startswith("close_chat:"))
async def close_chat(c: types.CallbackQuery):
    user_tg_id = int(c.data.split(":", 1)[1])
    active_chats.pop(user_tg_id, None)

    # Удаляем все сообщения админа у пользователя
    msgs_to_delete = admin_messages_for_user.pop(user_tg_id, [])
    for msg_id in msgs_to_delete:
        try:
            await c.message.bot.delete_message(chat_id=user_tg_id, message_id=msg_id)
        except Exception:
            pass

    await c.message.edit_reply_markup(reply_markup=None)
    await c.answer("🔴 Диалог пӯшида шуд!", show_alert=True)


# --- УПРАВЛЕНИЕ КУРЬЕРАМИ ---
@router.callback_query(F.data == "manage_couriers")
async def manage_couriers(c: types.CallbackQuery):
    session = get_session()
    couriers = session.query(User).filter(User.is_courier == True).all()
    session.close()

    text = "🛵 <b>Рӯйхати доставчикҳо:</b>\n\n"
    kb_rows = []

    if couriers:
        for cour in couriers:
            text += f"👤 {cour.full_name} (<code>{cour.client_code}</code>) - {cour.phone_number}\n"
            kb_rows.append(
                [InlineKeyboardButton(text=f"❌ Нест кардани {cour.full_name}", callback_data=f"del_cour:{cour.id}")])
    else:
        text += "<i>Ҳоло ягон доставчик нест.</i>\n"

    kb_rows.append([InlineKeyboardButton(text="➕ Илова кардани доставчик", callback_data="add_courier")])
    kb_rows.append([InlineKeyboardButton(text="◀️ Ба қафо", callback_data="back_to_admin")])

    await c.message.edit_text(text, reply_markup=InlineKeyboardMarkup(inline_keyboard=kb_rows), parse_mode="HTML")


@router.callback_query(F.data.startswith("del_cour:"))
async def delete_courier(c: types.CallbackQuery):
    cour_id = int(c.data.split(":")[1])
    session = get_session()
    user = session.query(User).filter(User.id == cour_id).first()
    if user:
        user.is_courier = False
        session.commit()
    session.close()
    await c.answer("Доставчик нест карда шуд!", show_alert=True)
    await manage_couriers(c)


@router.callback_query(F.data == "add_courier")
async def add_courier_ask(c: types.CallbackQuery, state: FSMContext):
    await c.message.answer(
        "✍️ <b>Коди мизоҷро нависед (масалан: KGO-1234):</b>\n<i>(Шахс бояд дар бот регистрация карда бошад)</i>",
        parse_mode="HTML")
    await state.set_state(AdminState.waiting_for_new_courier)
    await c.answer()


@router.message(AdminState.waiting_for_new_courier)
async def add_courier_save(m: types.Message, state: FSMContext):
    code = m.text.strip().upper()
    session = get_session()
    user = session.query(User).filter(User.client_code == code).first()

    if user:
        user.is_courier = True
        session.commit()
        await m.answer(
            f"✅ <b>{user.full_name}</b> акнун доставчик аст!\nБа ӯ бигӯед, ки фармони /courier -ро пахш кунад.",
            parse_mode="HTML")
    else:
        await m.answer("❌ Ин код ёфт нашуд.")

    session.close()
    await state.clear()


# --- НАЗНАЧЕНИЕ ГРУЗОВ КУРЬЕРУ ---
@router.callback_query(F.data.startswith("assign_cour_user:"))
async def assign_courier_ask(c: types.CallbackQuery):
    user_id = int(c.data.split(":")[1])
    session = get_session()

    # Находим клиента, чтобы узнать его город
    target_user = session.query(User).filter(User.id == user_id).first()
    if not target_user:
        session.close()
        return

    user_city = target_user.city

    # Ищем курьеров ТОЛЬКО в этом городе
    couriers = session.query(User).filter(
        User.is_courier == True,
        User.city == user_city
    ).all()

    session.close()

    if not couriers:
        await c.answer(f"❌ Дар шаҳри {user_city} ягон доставчик ёфт нашуд!", show_alert=True)
        return

    kb_rows = []
    for cour in couriers:
        kb_rows.append(
            [InlineKeyboardButton(text=f"🛵 {cour.full_name}", callback_data=f"set_cour:{cour.id}:{user_id}")])

    kb_rows.append([InlineKeyboardButton(text="❌ Бекор кардан", callback_data="close_admin")])

    await c.message.edit_text(
        f"📍 Мизоҷ дар шаҳри: <b>{user_city}</b>\n"
        f"👇 Доставчикони ин шаҳрро интихоб кунед:",
        reply_markup=InlineKeyboardMarkup(inline_keyboard=kb_rows),
        parse_mode="HTML"
    )

@router.callback_query(F.data.startswith("set_cour:"))
async def assign_courier_do(c: types.CallbackQuery):
    parts = c.data.split(":")
    cour_id = int(parts[1])
    client_id = int(parts[2])

    session = get_session()
    courier = session.query(User).filter(User.id == cour_id).first()
    client = session.query(User).filter(User.id == client_id).first()

    if not courier or not client:
        session.close()
        return

    parcels = list(client.parcels)
    count = len(parcels)

    for p in parcels:
        p.courier_id = courier.id
        p.status = "Дар дасти доставчик"

    session.commit()

    # ВАЖНО: Мы берем данные ДО закрытия сессии
    cour_name = courier.full_name
    cour_tg_id = courier.telegram_id
    client_name = client.full_name
    client_tg_id = client.telegram_id

    # Теперь можно безопасно закрыть сессию
    session.close()

    await c.message.edit_text(f"✅ <b>{count} бор</b> ба доставчик <b>{cour_name}</b> дода шуд!", parse_mode="HTML")

    # Уведомляем клиента
    try:
        await c.message.bot.send_message(
            client_tg_id,
            f"🛵 <b>Хабари муҳим!</b>\n\nБорҳои шумо ({count} дона) ба доставчик дода шуданд.\nИнтизори занг бошед! 📞",
            parse_mode="HTML"
        )
    except Exception:
        pass

    # Уведомляем курьера
    try:
        await c.message.bot.send_message(
            cour_tg_id,
            f"🔔 <b>Фармоиши нав!</b>\n\nБарои шумо <b>{count} бор</b> таъин карда шуд.\nМизоҷ: {client_name}\n\nБарои дидани суроға /courier -ро пахш кунед.",
            parse_mode="HTML"
        )
    except Exception:
        pass


@router.callback_query(F.data.startswith("approve_cour:"))
async def approve_courier(c: types.CallbackQuery):
    user_id = int(c.data.split(":")[1])
    session = get_session()
    user = session.query(User).filter(User.id == user_id).first()

    if user:
        user.is_courier = True
        user.city = "Душанбе"  # Фиксируем город
        session.commit()

        # Уведомляем пользователя
        try:
            await c.message.bot.send_message(
                user.telegram_id,
                "🎉 <b>Табрик!</b>\n\nДархости шумо қабул шуд. Акнун шумо метавонед фармони /courier -ро истифода баред.",
                parse_mode="HTML"
            )
        except:
            pass

        await c.message.edit_text(f"✅ Мизоҷ {user.full_name} курьер таъин шуд!", reply_markup=None)

    session.close()
    await c.answer()


@router.callback_query(F.data.startswith("reject_cour:"))
async def reject_courier(c: types.CallbackQuery):
    user_id = int(c.data.split(":")[1])
    session = get_session()
    user = session.query(User).filter(User.id == user_id).first()

    if user:
        try:
            await c.message.bot.send_message(
                user.telegram_id,
                "❌ <b>Дархости курьерӣ</b>\n\nМутаассифона, дархости шумо рад карда шуд.",
                parse_mode="HTML"
            )
        except:
            pass
        await c.message.edit_text(f"❌ Дархости {user.full_name} рад шуд.", reply_markup=None)

    session.close()
    await c.answer()


@router.callback_query(F.data.startswith("claim_yes:"))
async def claim_approve(c: types.CallbackQuery):
    parts = c.data.split(":")
    track_code = parts[1]
    user_tg_id = int(parts[2])

    session = get_session()
    parcel = session.query(Parcel).filter(Parcel.track_code == track_code).first()
    if parcel and parcel.owner_telegram_id is None:
        parcel.owner_telegram_id = user_tg_id
        session.commit()
        # Обновляем Excel бесхозных
        update_ownerless_excel()
    session.close()

    await c.message.bot.send_message(
        user_tg_id,
        f"✅ <b>Тасдиқ шуд!</b>\nТрек <code>{track_code}</code> ба шумо вобаста карда шуд. 📦",
        parse_mode="HTML"
    )
    await c.message.edit_caption(
        c.message.caption + "\n\n✅ <b>ТАСДИҚ ШУД</b>",
        parse_mode="HTML", reply_markup=None
    )
    await c.answer("✅ Тасдиқ шуд!")


@router.callback_query(F.data.startswith("claim_no:"))
async def claim_reject(c: types.CallbackQuery):
    parts = c.data.split(":")
    track_code = parts[1]
    user_tg_id = int(parts[2])

    await c.message.bot.send_message(
        user_tg_id,
        f"❌ <b>Дархости шумо рад карда шуд.</b>\n"
        f"Трек <code>{track_code}</code> ба шумо вобаста карда нашуд.\n"
        f"Агар хатогӣ бошад, бо оператор тамос гиред.",
        parse_mode="HTML"
    )
    await c.message.edit_caption(
        c.message.caption + "\n\n❌ <b>РАД КАРДА ШУД</b>",
        parse_mode="HTML", reply_markup=None
    )
    await c.answer("❌ Рад карда шуд.")

@router.callback_query(F.data == "download_ownerless")
async def download_ownerless(callback: types.CallbackQuery):
    update_ownerless_excel()
    file_path = os.path.join(BASE_DIR, "ownerless_parcels.xlsx")
    if os.path.exists(file_path):
        await callback.message.answer_document(FSInputFile(file_path), caption="📋 Бесхозные товары")
    else:
        await callback.message.answer("✅ Бесхозных товаров нет.")
    await callback.answer()


# =======================================================
# УПРАВЛЕНИЕ ФИНАНСАМИ (ДОЛГИ И ПЛАТЕЖИ)
# =======================================================

@router.message(Command("debts"))
async def show_all_debts(message: types.Message):
    """Показывает отчёт по всем долгам клиентов"""
    if message.from_user.id not in ADMINS:
        await message.answer("🚫 Только для админов")
        return
    
    session = get_session()
    
    # Получаем всех пользователей с долгом > 0
    from database import Balance
    debts = session.query(User, Balance).join(
        Balance, User.id == Balance.user_id
    ).filter(Balance.amount > 0).all()
    
    session.close()
    
    if not debts:
        await message.answer("✅ Нет должников", parse_mode="HTML")
        return
    
    text = "💳 <b>Отчёт по долгам:</b>\n\n"
    total_debt = 0
    
    for user, balance in debts:
        total_debt += balance.amount
        text += (
            f"👤 {user.full_name} (<code>{user.client_code}</code>)\n"
            f"💳 Долг: <b>{balance.amount:.2f} TJS</b>\n"
            f"📱 {user.phone_number}\n"
            f"🏙 {user.city}\n\n"
        )
    
    text += f"\n<b>Всего задолженности: {total_debt:.2f} TJS</b>"
    
    # Если текст слишком длинный, разобьем его
    if len(text) > 4096:
        for chunk in [text[i:i+4096] for i in range(0, len(text), 4096)]:
            await message.answer(chunk, parse_mode="HTML")
    else:
        await message.answer(text, parse_mode="HTML")


@router.message(Command("add_debt"))
async def start_add_debt(message: types.Message, state: FSMContext):
    """Начало процесса добавления долга клиенту"""
    if message.from_user.id not in ADMINS:
        await message.answer("🚫 Только для админов")
        return
    
    await message.answer(
        "💳 <b>Добавить долг</b>\n\n"
        "Введите код клиента (например: KGO-12345):",
        parse_mode="HTML",
        reply_markup=types.ReplyKeyboardRemove()
    )
    await state.set_state(AdminState.waiting_for_client_message)


@router.message(AdminState.waiting_for_client_message, StateFilter(AdminState.waiting_for_client_message))
async def admin_add_debt_client(message: types.Message, state: FSMContext):
    """Получает код клиента для добавления долга"""
    client_code = message.text.strip().upper()
    
    session = get_session()
    user = session.query(User).filter(User.client_code == client_code).first()
    session.close()
    
    if not user:
        await message.answer(f"❌ Клиент с кодом {client_code} не найден")
        return
    
    await state.update_data(client_code=client_code, user_id=user.id)
    await message.answer(
        f"✅ Клиент найден: <b>{user.full_name}</b>\n\n"
        f"Введите сумму долга (TJS):",
        parse_mode="HTML"
    )
    
    # Переключаемся на состояние финансового админа
    from states import FinanceAdminState
    await state.set_state(FinanceAdminState.waiting_for_charge_amount)


@router.message(FinanceAdminState.waiting_for_charge_amount)
async def admin_charge_amount(message: types.Message, state: FSMContext):
    """Получает сумму долга"""
    try:
        amount = float(message.text)
        if amount <= 0:
            await message.answer("❌ Сумма должна быть больше 0")
            return
    except ValueError:
        await message.answer("❌ Введите корректное число")
        return
    
    await state.update_data(charge_amount=amount)
    await message.answer(
        f"💵 Сумма: <b>{amount} TJS</b>\n\n"
        f"Введите описание (опционально):",
        parse_mode="HTML"
    )
    
    from states import FinanceAdminState
    await state.set_state(FinanceAdminState.waiting_for_charge_description)


@router.message(FinanceAdminState.waiting_for_charge_description)
async def admin_charge_description(message: types.Message, state: FSMContext):
    """Завершает добавление долга"""
    from database import Balance, Payment
    from states import FinanceAdminState
    
    description = message.text if message.text != "." else "Начисление долга"
    data = await state.get_data()
    
    user_id = data.get('user_id')
    amount = data.get('charge_amount')
    
    session = get_session()
    
    # Обновляем баланс
    balance = session.query(Balance).filter(Balance.user_id == user_id).first()
    if balance:
        balance.amount += amount
    else:
        balance = Balance(user_id=user_id, amount=amount)
        session.add(balance)
    
    # Добавляем запись в платежи
    payment = Payment(
        user_id=user_id,
        amount=amount,
        description=description,
        payment_type="charge",  # Начисление
        created_at=datetime.now()
    )
    session.add(payment)
    session.commit()
    
    # Отправляем уведомление клиенту
    user = session.query(User).filter(User.id == user_id).first()
    session.close()
    
    await message.answer(
        f"✅ <b>Долг добавлен!</b>\n\n"
        f"👤 {user.full_name}\n"
        f"💳 Новый долг: {amount} TJS\n"
        f"📝 {description}",
        parse_mode="HTML"
    )
    
    # Уведомляем клиента (если нужно)
    try:
        await message.bot.send_message(
            user.telegram_id,
            f"💳 <b>На ваш счёт начислен долг</b>\n\n"
            f"Сумма: <b>{amount} TJS</b>\n"
            f"Причина: {description}",
            parse_mode="HTML"
        )
    except Exception:
        pass
    
    await state.clear()


@router.message(Command("add_payment"))
async def start_add_payment(message: types.Message, state: FSMContext):
    """Начало процесса добавления платежа (списание долга)"""
    if message.from_user.id not in ADMINS:
        await message.answer("🚫 Только для админов")
        return
    
    await message.answer(
        "✅ <b>Добавить платёж (списание долга)</b>\n\n"
        "Введите код клиента:",
        parse_mode="HTML",
        reply_markup=types.ReplyKeyboardRemove()
    )
    await state.set_state(AdminState.waiting_for_client_message)


@router.message(AdminState.waiting_for_client_message, StateFilter(AdminState.waiting_for_client_message))
async def admin_add_payment_client(message: types.Message, state: FSMContext):
    """Получает код клиента для добавления платежа"""
    client_code = message.text.strip().upper()
    
    session = get_session()
    user = session.query(User).filter(User.client_code == client_code).first()
    session.close()
    
    if not user:
        await message.answer(f"❌ Клиент не найден")
        return
    
    await state.update_data(client_code=client_code, user_id=user.id)
    await message.answer(
        f"✅ Клиент: <b>{user.full_name}</b>\n\n"
        f"Введите сумму платежа (TJS):",
        parse_mode="HTML"
    )
    
    from states import FinanceAdminState
    await state.set_state(FinanceAdminState.waiting_for_payment_amount)


@router.message(FinanceAdminState.waiting_for_payment_amount)
async def admin_payment_amount(message: types.Message, state: FSMContext):
    """Получает сумму платежа"""
    try:
        amount = float(message.text)
        if amount <= 0:
            await message.answer("❌ Сумма должна быть больше 0")
            return
    except ValueError:
        await message.answer("❌ Введите корректное число")
        return
    
    await state.update_data(payment_amount=amount)
    await message.answer(
        f"💵 Сумма платежа: <b>{amount} TJS</b>\n\n"
        f"Введите описание (опционально):",
        parse_mode="HTML"
    )
    
    from states import FinanceAdminState
    await state.set_state(FinanceAdminState.waiting_for_payment_description)


@router.message(FinanceAdminState.waiting_for_payment_description)
async def admin_payment_description(message: types.Message, state: FSMContext):
    """Завершает добавление платежа"""
    from database import Balance, Payment
    from states import FinanceAdminState
    
    description = message.text if message.text != "." else "Платёж"
    data = await state.get_data()
    
    user_id = data.get('user_id')
    amount = data.get('payment_amount')
    
    session = get_session()
    
    # Обновляем баланс (уменьшаем долг)
    balance = session.query(Balance).filter(Balance.user_id == user_id).first()
    if balance:
        balance.amount = max(0, balance.amount - amount)  # Не может быть отрицательным
    
    # Добавляем запись в платежи
    payment = Payment(
        user_id=user_id,
        amount=amount,
        description=description,
        payment_type="payment",  # Платёж
        created_at=datetime.now()
    )
    session.add(payment)
    session.commit()
    
    # Отправляем уведомление клиенту
    user = session.query(User).filter(User.id == user_id).first()
    session.close()
    
    await message.answer(
        f"✅ <b>Платёж добавлен!</b>\n\n"
        f"👤 {user.full_name}\n"
        f"✅ Платёж: {amount} TJS\n"
        f"📝 {description}",
        parse_mode="HTML"
    )
    
    # Уведомляем клиента
    try:
        await message.bot.send_message(
            user.telegram_id,
            f"✅ <b>Ваш платёж получен!</b>\n\n"
            f"Сумма: <b>{amount} TJS</b>\n"
            f"Описание: {description}",
            parse_mode="HTML"
        )
    except Exception:
        pass
    
    await state.clear()