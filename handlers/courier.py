# handlers/courier.py
from aiogram import Router, types, F
from aiogram.filters import Command
from aiogram.types import InlineKeyboardMarkup, InlineKeyboardButton
from database import get_session, Parcel, User
from handlers.admin import archive_parcels, send_review_prompt

router = Router()

# Отдельная функция для отрисовки панели курьера
async def send_courier_panel(bot, chat_id, user_id):
    session = get_session()
    # Проверяем, является ли пользователь курьером
    courier = session.query(User).filter(User.telegram_id == user_id, User.is_courier == True).first()

    if not courier:
        await bot.send_message(chat_id, "🚫 <b>Хатогӣ:</b> Шумо ҳуқуқи истифодаи ин фармонро надоред.")
        session.close()
        return

    # Ищем все грузы, назначенные этому курьеру
    parcels = session.query(Parcel).join(User, Parcel.owner_telegram_id == User.telegram_id).filter(
        Parcel.courier_id == courier.id,
        User.city == courier.city  # Дополнительная страховка
    ).all()

    if not parcels:
        await bot.send_message(chat_id, "🛵 <b>Панели Доставчик</b>\n\n📭 Дар айни замон барои шумо ягон бор таъин нашудааст.", parse_mode="HTML")
        session.close()
        return

    # Группируем грузы по клиентам
    clients_map = {}
    for p in parcels:
        if p.owner_telegram_id:
            if p.owner_telegram_id not in clients_map:
                clients_map[p.owner_telegram_id] =[]
            clients_map[p.owner_telegram_id].append(p)

    kb_rows =[]
    # Формируем кнопки с именами клиентов ДО закрытия сессии
    for owner_tg, client_parcels in clients_map.items():
        owner = client_parcels[0].owner
        name = owner.full_name if owner else "Мизоҷи номаълум"
        city = owner.city or "—"
        btn_text = f"👤 {name} | 📦 {len(client_parcels)} бор | 📍 {city}"
        kb_rows.append([InlineKeyboardButton(text=btn_text, callback_data=f"cour_client:{owner_tg}")])

    # ВАЖНО: Закрываем сессию только ЗДЕСЬ, когда все данные уже получены
    session.close()

    kb_rows.append([InlineKeyboardButton(text="🔄 Навсозӣ (Обновить)", callback_data="cour_refresh")])
    kb = InlineKeyboardMarkup(inline_keyboard=kb_rows)

    await bot.send_message(
        chat_id,
        f"🛵 <b>Панели Доставчик</b>\n\n"
        f"📦 Борҳои фаъол: <b>{len(parcels)} дона</b>\n"
        f"👥 Мизоҷон: <b>{len(clients_map)} нафар</b>\n\n"
        f"👇 Барои дидани суроға ва супоридани бор, мизоҷро интихоб кунед:",
        reply_markup=kb, parse_mode="HTML"
    )

# Главное меню курьера (вызов по команде)
@router.message(Command("courier"))
async def courier_panel(message: types.Message):
    await send_courier_panel(message.bot, message.chat.id, message.from_user.id)

# Возврат назад (вызов по кнопке)
@router.callback_query(F.data == "cour_refresh")
async def refresh_courier_panel(c: types.CallbackQuery):
    await c.message.delete()
    # Передаем правильный ID (c.from_user.id)
    await send_courier_panel(c.bot, c.message.chat.id, c.from_user.id)
    await c.answer()



# Просмотр деталей клиента курьером
@router.callback_query(F.data.startswith("cour_client:"))
async def courier_client_details(c: types.CallbackQuery):
    owner_tg = int(c.data.split(":")[1])
    session = get_session()
    courier = session.query(User).filter(User.telegram_id == c.from_user.id).first()

    parcels = session.query(Parcel).filter(
        Parcel.courier_id == courier.id,
        Parcel.owner_telegram_id == owner_tg
    ).all()

    if not parcels:
        session.close()
        await c.answer("❌ Борҳои ин мизоҷ ёфт нашуданд ё аллакай дода шудаанд.", show_alert=True)
        await c.message.delete()
        return

    owner = parcels[0].owner
    tracks_text = "\n".join([f"📦 <code>{p.track_code}</code> ({p.description or '—'})" for p in parcels])

    # Генерация ссылки на Google Maps по адресу (если есть)
    address = owner.address or "Суроға навишта нашудааст"
    maps_url = f"https://www.google.com/maps/search/?api=1&query={address.replace(' ', '+')}"

    text = (
        f"👤 <b>Мизоҷ:</b> {owner.full_name}\n"
        f"📱 <b>Телефон:</b> <code>{owner.phone_number}</code>\n"
        f"🏙 <b>Шаҳр:</b> {owner.city or '—'}\n"
        f"🏠 <b>Суроға:</b> {address}\n\n"
        f"📋 <b>Рӯйхати борҳо ({len(parcels)} дона):</b>\n{tracks_text}"
    )
    session.close()

    kb = InlineKeyboardMarkup(inline_keyboard=[[InlineKeyboardButton(text="📍 Дар харита дидан (Карта)", url=maps_url)],
                                               [InlineKeyboardButton(text="✅ ҲАМААШ СУПОРИДА ШУД",
                                                                     callback_data=f"cour_done:{owner_tg}")],
                                               [InlineKeyboardButton(text="◀️ Ба қафо", callback_data="cour_refresh")]
                                               ])

    await c.message.edit_text(text, reply_markup=kb, parse_mode="HTML")


# Выдача груза курьером
@router.callback_query(F.data.startswith("cour_done:"))
async def courier_mark_done(c: types.CallbackQuery):
    owner_tg = int(c.data.split(":")[1])
    session = get_session()
    courier = session.query(User).filter(User.telegram_id == c.from_user.id).first()

    parcels = session.query(Parcel).filter(
        Parcel.courier_id == courier.id,
        Parcel.owner_telegram_id == owner_tg
    ).all()

    if not parcels:
        session.close()
        await c.answer("Хатогӣ: Борҳо ёфт нашуданд.", show_alert=True)
        return

    count = len(parcels)
    track_for_review = parcels[0].track_code

    # Архивируем
    try:
        archive_parcels(parcels)
    except Exception as e:
        print(f"Archive error: {e}")

    # Удаляем из активной базы
    for p in parcels:
        session.delete(p)
    session.commit()
    session.close()

    # Уведомляем курьера
    await c.answer(f"✅ {count} бор бомуваффақият супорида шуд!", show_alert=True)
    await courier_panel(c.message)

    # Уведомляем клиента и просим отзыв
    try:
        await c.message.bot.send_message(
            owner_tg,
            f"✅ <b>Борҳои шумо ({count} дона) аз тарафи доставчик супорида шуданд!</b>\nТашаккур барои ҳамкорӣ!",
            parse_mode="HTML"
        )
        await send_review_prompt(c.message.bot, owner_tg, track_for_review)
    except Exception:
        pass