# main.py
import asyncio
import logging
from aiogram import Bot, Dispatcher
from config import TOKEN
from database import init_db
from handlers import courier

# Импортируем наши роутеры
from handlers import user, admin, driver_location


async def main():
    # Настройка логов (чтобы видеть ошибки)
    logging.basicConfig(level=logging.INFO)

    # Инициализация Базы Данных
    init_db()

    # Создание бота и диспетчера
    bot = Bot(token=TOKEN)
    dp = Dispatcher()

    # Подключаем роутеры (логику)
    dp.include_router(admin.router)  # Сначала админ (важнее)
    dp.include_router(driver_location.router)  # Потом геолокация водителя
    dp.include_router(user.router)  # Потом юзер
    dp.include_router(courier.router)

    print("🚀 Бот Kayon Cargo запускается...")

    # --- ВАЖНОЕ ИСПРАВЛЕНИЕ ---
    # Эта строка удаляет вебхук от Cloudflare и разрешает работу с компьютера
    await bot.delete_webhook(drop_pending_updates=True)
    # --------------------------

    await dp.start_polling(bot)


if __name__ == "__main__":
    try:
        asyncio.run(main())
    except KeyboardInterrupt:
        print("Бот остановлен.")