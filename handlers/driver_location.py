# handlers/driver_location.py
"""
Модуль для управления геолокацией водителей (курьеров).
Функции:
1. Водитель начинает рейс и отправляет Live Location
2. Telegram автоматически отправляет обновления через edited_message
3. Координаты сохраняются в таблицу DriverLocation
4. Клиент может просмотреть геолокацию водителя (текст + ссылка на Google Maps)
"""

from datetime import datetime, timedelta
from aiogram import Router, F, types, Bot
from aiogram.filters import Command, StateFilter
from aiogram.fsm.context import FSMContext
from aiogram.types import ReplyKeyboardMarkup, KeyboardButton, ReplyKeyboardRemove, InlineKeyboardMarkup, InlineKeyboardButton
from sqlalchemy.orm import session

from database import get_session, DriverLocation, User, Parcel
from states import DriverLocationState
from texts import MESSAGES
from keyboards import get_main_kb

router = Router()

# ========================================================
# ВСПОМОГАТЕЛЬНЫЕ ФУНКЦИИ
# ========================================================

def get_courier_kb(lang: str = 'tg') -> ReplyKeyboardMarkup:
    """Клавиатура для курьера с кнопками рейса"""
    t = MESSAGES.get(lang, MESSAGES['tg'])
    return ReplyKeyboardMarkup(keyboard=[
        [KeyboardButton(text=t['driver_start_trip']), KeyboardButton(text=t['driver_stop_trip'])],
        [KeyboardButton(text="📞 Главное меню")]
    ], resize_keyboard=True)


async def save_driver_location(driver_tg_id: int, latitude: float, longitude: float):
    """Сохраняет или обновляет геолокацию водителя в БД"""
    s = get_session()
    
    # Проверяем, есть ли уже запись для этого водителя
    existing = s.query(DriverLocation).filter(
        DriverLocation.driver_telegram_id == driver_tg_id
    ).first()
    
    if existing:
        existing.latitude = latitude
        existing.longitude = longitude
        existing.updated_at = datetime.now()
        existing.is_active = True
    else:
        new_location = DriverLocation(
            driver_telegram_id=driver_tg_id,
            latitude=latitude,
            longitude=longitude,
            is_active=True,
            updated_at=datetime.now()
        )
        s.add(new_location)
    
    s.commit()
    s.close()


async def stop_driver_location(driver_tg_id: int):
    """Отключает геолокацию водителя (отмечает офлайн)"""
    s = get_session()
    location = s.query(DriverLocation).filter(
        DriverLocation.driver_telegram_id == driver_tg_id
    ).first()
    
    if location:
        location.is_active = False
        s.commit()
    
    s.close()


def get_driver_location_text(lang: str = 'tg') -> str:
    """Возвращает текст для выбора просмотра локации"""
    t = MESSAGES.get(lang, MESSAGES['tg'])
    return (
        f"{t['driver_location_title']}\n\n"
        f"<b>Выберите опцию:</b>\n"
        f"Нажмите /location чтобы увидеть текущую геолокацию водителя"
    )


# ========================================================
# ОБРАБОТЧИКИ ДЛЯ ВОДИТЕЛЯ (КУРЬЕРА)
# ========================================================

@router.message(Command("start_trip"))
@router.message(F.text.contains("Оғози рейс") | F.text.contains("Начать рейс"))
async def start_driver_trip(message: types.Message, state: FSMContext, bot: Bot):
    """Водитель начинает рейс и отправляет Live Location"""
    s = get_session()
    user = s.query(User).filter(User.telegram_id == message.from_user.id).first()
    s.close()
    
    if not user:
        await message.answer("❌ Пользователь не найден")
        return
    
    lang = user.language
    t = MESSAGES.get(lang, MESSAGES['tg'])
    
    # Проверяем, является ли пользователь курьером
    if not user.is_courier:
        await message.answer(t['courier_not_authorized'], parse_mode="HTML")
        return
    
    # Отправляем инструкцию
    await message.answer(
        t['driver_trip_started'],
        parse_mode="HTML",
        reply_markup=ReplyKeyboardMarkup(keyboard=[
            [KeyboardButton(text="📍 Отправить геолокацию", request_location=True)],
            [KeyboardButton(text=t['driver_stop_trip'])]
        ], resize_keyboard=True)
    )
    
    # Установим состояние, чтобы ожидать локацию
    await state.set_state(DriverLocationState.waiting_for_live_location)


@router.message(DriverLocationState.waiting_for_live_location, F.location)
async def receive_driver_location(message: types.Message, state: FSMContext):
    """Обработчик для получения первоначальной локации от водителя"""
    
    s = get_session()
    user = s.query(User).filter(User.telegram_id == message.from_user.id).first()
    s.close()
    
    if not user:
        await message.answer("❌ Пользователь не найден")
        return
    
    lang = user.language
    t = MESSAGES.get(lang, MESSAGES['tg'])
    
    # Сохраняем локацию в БД
    await save_driver_location(
        message.from_user.id,
        message.location.latitude,
        message.location.longitude
    )
    
    await message.answer(
        t['driver_location_updated'],
        reply_markup=get_courier_kb(lang)
    )
    
    await state.clear()


@router.edited_message(F.location)
async def update_live_location(message: types.Message, bot: Bot):
    """
    Обработчик для обновлений Live Location.
    Telegram автоматически отправляет edited_message каждые ~5 сек
    при активной Live Location.
    """
    
    # Проверяем, принадлежит ли сообщение зарегистрированному курьеру
    s = get_session()
    user = s.query(User).filter(User.telegram_id == message.from_user.id).first()
    s.close()
    
    if not user or not user.is_courier:
        return
    
    # Сохраняем обновлённые координаты
    await save_driver_location(
        message.from_user.id,
        message.location.latitude,
        message.location.longitude
    )
    
    # Логируем для отладки (опционально)
    # print(f"✅ Live Location обновлена для {user.full_name}: {message.location.latitude}, {message.location.longitude}")


@router.message(F.text.contains("Анҷоми рейс") | F.text.contains("Завершить рейс"))
@router.message(Command("stop_trip"))
async def stop_driver_trip(message: types.Message, state: FSMContext):
    """Водитель завершает рейс и отключает геолокацию"""
    
    s = get_session()
    user = s.query(User).filter(User.telegram_id == message.from_user.id).first()
    s.close()
    
    if not user or not user.is_courier:
        await message.answer("❌ Вы не курьер")
        return
    
    lang = user.language
    t = MESSAGES.get(lang, MESSAGES['tg'])
    
    # Отключаем геолокацию
    await stop_driver_location(message.from_user.id)
    
    await message.answer(
        t['driver_trip_stopped'],
        reply_markup=get_courier_kb(lang)
    )
    
    await state.clear()


# ========================================================
# ОБРАБОТЧИКИ ДЛЯ КЛИЕНТА (ПРОСМОТР ЛОКАЦИИ)
# ========================================================

@router.message(F.text.contains("Локатсияи доставчик") | F.text.contains("Геолокация доставщика"))
@router.message(Command("driver_location"))
async def show_driver_location(message: types.Message):
    """Клиент просматривает геолокацию текущего водителя"""
    
    s = get_session()
    user = s.query(User).filter(User.telegram_id == message.from_user.id).first()
    
    if not user:
        s.close()
        await message.answer("❌ Пользователь не найден")
        return
    
    lang = user.language
    t = MESSAGES.get(lang, MESSAGES['tg'])
    
    # Получаем активные заказы клиента с назначенным курьером
    active_parcels = s.query(Parcel).filter(
        Parcel.owner_telegram_id == user.telegram_id,
        Parcel.courier_id.isnot(None),
        Parcel.status.in_(["Дар раҳ аст", "Доставка в пути", "В пути"])
    ).all()
    
    s.close()
    
    if not active_parcels:
        await message.answer(
            t['driver_no_location'],
            reply_markup=get_main_kb(lang)
        )
        return
    
    # Получаем локацию курьера (берем первого активного курьера)
    # На практике может быть несколько, но для простоты возьмем первого
    s = get_session()
    courier_id = active_parcels[0].courier_id
    
    # Ищем юзера по courier_id (это ID в таблице users)
    courier = s.query(User).filter(User.id == courier_id).first()
    
    if not courier:
        s.close()
        await message.answer(t['driver_no_location'], reply_markup=get_main_kb(lang))
        return
    
    # Получаем геолокацию курьера
    driver_location = s.query(DriverLocation).filter(
        DriverLocation.driver_telegram_id == courier.telegram_id
    ).first()
    
    s.close()
    
    if not driver_location or not driver_location.is_active:
        await message.answer(t['driver_offline'], reply_markup=get_main_kb(lang))
        return
    
    # Вычисляем время последнего обновления
    now = datetime.now()
    delta = now - driver_location.updated_at
    
    if delta.total_seconds() < 60:
        time_str = "только что"
    elif delta.total_seconds() < 3600:
        minutes = int(delta.total_seconds() // 60)
        time_str = f"{minutes} мин назад"
    else:
        hours = int(delta.total_seconds() // 3600)
        time_str = f"{hours} ч назад"
    
    # Формируем сообщение
    location_text = (
        f"{t['driver_location_title']}\n\n"
        f"👤 {courier.full_name}\n"
        f"{t['driver_online']}\n"
        f"{t['driver_last_seen'].format(time=time_str)}\n\n"
    )
    
    # Создаем inline-клавиатуру с ссылкой на Google Maps
    maps_button = InlineKeyboardMarkup(inline_keyboard=[
        [InlineKeyboardButton(
            text="📍 Google Maps",
            url=f"https://maps.google.com/?q={driver_location.latitude},{driver_location.longitude}"
        )]
    ])
    
    await message.answer(
        location_text,
        parse_mode="HTML",
        reply_markup=maps_button
    )
    
    # Показываем также главное меню
    await message.answer(
        "Выберите действие:",
        reply_markup=get_main_kb(lang)
    )


# ========================================================
# УПРАВЛЕНИЕ СТАТУСОМ РЕЙСА (ВСПОМОГАТЕЛЬНОЕ)
# ========================================================

@router.message(Command("my_trips"))
async def show_my_trips(message: types.Message):
    """Показывает активные рейсы курьера"""
    
    s = get_session()
    user = s.query(User).filter(User.telegram_id == message.from_user.id).first()
    
    if not user or not user.is_courier:
        await message.answer("❌ Вы не курьер")
        return
    
    lang = user.language
    t = MESSAGES.get(lang, MESSAGES['tg'])
    
    # Получаем заказы, назначенные на этого курьера
    parcels = s.query(Parcel).filter(
        Parcel.courier_id == user.id,
        Parcel.status.in_(["Дар раҳ аст", "Доставка в пути"])
    ).all()
    
    s.close()
    
    if not parcels:
        await message.answer(t['courier_no_tasks'], reply_markup=get_courier_kb(lang))
        return
    
    # Формируем список заказов
    text = f"🛵 <b>Мои активные рейсы ({len(parcels)}):</b>\n\n"
    
    for parcel in parcels:
        s = get_session()
        client = s.query(User).filter(User.telegram_id == parcel.owner_telegram_id).first()
        s.close()
        
        if client:
            text += (
                f"📦 <b>{parcel.track_code}</b>\n"
                f"👤 {client.full_name}\n"
                f"📱 {client.phone_number}\n"
                f"🏠 {client.address or 'нет адреса'}\n"
                f"📊 Статус: {parcel.status}\n\n"
            )
    
    await message.answer(text, parse_mode="HTML", reply_markup=get_courier_kb(lang))
