# database.py
from sqlalchemy import create_engine, Column, Integer, String, DateTime, ForeignKey, Float, inspect, text, Boolean, BigInteger
from sqlalchemy.orm import sessionmaker, relationship, declarative_base
from datetime import datetime
from config import DB_NAME

engine = create_engine(DB_NAME)
Base = declarative_base()
SessionLocal = sessionmaker(bind=engine, expire_on_commit=False)

class User(Base):
    __tablename__ = "users"
    id = Column(Integer, primary_key=True, index=True)
    telegram_id = Column(Integer, unique=True, nullable=False)
    full_name = Column(String)
    phone_number = Column(String)
    address = Column(String, nullable=True)
    city = Column(String, nullable=True)
    language = Column(String, default="tg")
    client_code = Column(String, unique=True, nullable=False)
    registered_at = Column(DateTime, default=datetime.utcnow)
    is_blocked = Column(Boolean, default=False)
    is_courier = Column(Boolean, default=False)
    gender = Column(String, nullable=True)  # 'male' / 'female'

    parcels = relationship("Parcel", back_populates="owner")
    reviews = relationship("Review", back_populates="user")


class Review(Base):
    __tablename__ = "reviews"
    id = Column(Integer, primary_key=True, index=True)
    user_id = Column(Integer, ForeignKey("users.id"), nullable=False, index=True)
    track_code = Column(String, nullable=False, index=True)
    rating = Column(Integer, nullable=False)
    created_at = Column(DateTime, default=datetime.utcnow)

    user = relationship("User", back_populates="reviews")


class Parcel(Base):
    __tablename__ = "parcels"
    id = Column(Integer, primary_key=True, index=True)
    track_code = Column(String, unique=True, nullable=False)
    status = Column(String, default="Дар склад интизор аст")
    description = Column(String, nullable=True)
    weight = Column(Float, nullable=True)
    cost_tjs = Column(Float, nullable=True)
    owner_telegram_id = Column(Integer, ForeignKey("users.telegram_id"), nullable=True)
    courier_id = Column(Integer, nullable=True)

    origin = Column(String, nullable=True, default="Хитой (Китай)")
    destination = Column(String, nullable=True)
    parcel_type = Column(String, nullable=True)  # Либос, Телефон, Техника, Дигар

    china_status_cache = Column(String, nullable=True)
    china_status_updated_at = Column(DateTime, nullable=True)

    owner = relationship("User", back_populates="parcels")
    updated_at = Column(DateTime, default=datetime.now, onupdate=datetime.now)




class Balance(Base):
    __tablename__ = "balances"
    id = Column(Integer, primary_key=True, index=True)
    user_id = Column(Integer, ForeignKey("users.id"), nullable=False, index=True)
    amount = Column(Float, default=0.0)  # Текущий долг (положительное = должен)
    updated_at = Column(DateTime, default=datetime.now, onupdate=datetime.now)

    user = relationship("User", backref="balance_record")


class Payment(Base):
    __tablename__ = "payments"
    id = Column(Integer, primary_key=True, index=True)
    user_id = Column(Integer, ForeignKey("users.id"), nullable=False, index=True)
    amount = Column(Float, nullable=False)  # + пополнение, - списание
    description = Column(String, nullable=True)
    payment_type = Column(String, nullable=False)  # 'charge' (начисление долга) / 'payment' (оплата)
    created_at = Column(DateTime, default=datetime.now)

    user = relationship("User", backref="payments")


class DriverLocation(Base):
    __tablename__ = "driver_locations"
    id = Column(Integer, primary_key=True, index=True)
    driver_telegram_id = Column(BigInteger, nullable=False, index=True)
    latitude = Column(Float, nullable=False)
    longitude = Column(Float, nullable=False)
    is_active = Column(Boolean, default=True)  # Водитель онлайн?
    updated_at = Column(DateTime, default=datetime.now, onupdate=datetime.now)


class Setting(Base):
    __tablename__ = "settings"
    key = Column(String, primary_key=True, index=True)
    value = Column(String)


# --- УМНАЯ ИНИЦИАЛИЗАЦИЯ (АВТО-ИСПРАВЛЕНИЕ ОШИБОК) ---
def init_db():
    # 1. Создаем таблицы если их нет
    Base.metadata.create_all(bind=engine)

    # 2. Проверяем структуру (авто-добавление колонок)
    inspector = inspect(engine)
    columns = [c['name'] for c in inspector.get_columns('users')]



    with engine.connect() as conn:
        # Если в процессе обновлений мы добавили колонки, этот код добавит их в .db файл
        if 'address' not in columns:
            conn.execute(text("ALTER TABLE users ADD COLUMN address TEXT"))
        if 'full_name' not in columns:
            conn.execute(text("ALTER TABLE users ADD COLUMN full_name TEXT"))
        if 'phone_number' not in columns:
            conn.execute(text("ALTER TABLE users ADD COLUMN phone_number TEXT"))
        if 'is_blocked' not in columns:
            conn.execute(text("ALTER TABLE users ADD COLUMN is_blocked BOOLEAN DEFAULT 0"))
        if 'city' not in columns:
            conn.execute(text("ALTER TABLE users ADD COLUMN city TEXT"))
        if 'language' not in columns:
            conn.execute(text("ALTER TABLE users ADD COLUMN language TEXT DEFAULT 'tg'"))
        if 'is_courier' not in columns:
            conn.execute(text("ALTER TABLE users ADD COLUMN is_courier BOOLEAN DEFAULT 0"))

        parcels_columns = [c['name'] for c in inspector.get_columns('parcels')]
        if 'courier_id' not in parcels_columns:
            conn.execute(text("ALTER TABLE parcels ADD COLUMN courier_id INTEGER"))  # НОВОЕ

        if 'china_status_cache' not in parcels_columns:
            conn.execute(text("ALTER TABLE parcels ADD COLUMN china_status_cache TEXT"))
        if 'china_status_updated_at' not in parcels_columns:
            conn.execute(text("ALTER TABLE parcels ADD COLUMN china_status_updated_at TIMESTAMP"))

        if 'gender' not in columns:
            conn.execute(text("ALTER TABLE users ADD COLUMN gender TEXT"))

        # Новые поля для Parcel (ТЗ v2)
        if 'origin' not in parcels_columns:
            conn.execute(text("ALTER TABLE parcels ADD COLUMN origin TEXT DEFAULT 'Хитой (Китай)'"))
        if 'destination' not in parcels_columns:
            conn.execute(text("ALTER TABLE parcels ADD COLUMN destination TEXT"))
        if 'parcel_type' not in parcels_columns:
            conn.execute(text("ALTER TABLE parcels ADD COLUMN parcel_type TEXT"))

        conn.commit()

        # 3. Настройки по умолчанию
        session = SessionLocal()
        defaults = {"rate_kg": "29.0", "rate_kub": "2900.0"}  # Иловаи rate_kub
        for k, v in defaults.items():
            if not session.query(Setting).filter(Setting.key == k).first():
                session.add(Setting(key=k, value=v))
        session.commit()
        session.close()


def get_session():
    return SessionLocal()


def get_setting_value(key: str) -> float:
    session = SessionLocal()
    setting = session.query(Setting).filter(Setting.key == key).first()
    session.close()
    return float(setting.value) if setting else 0.0


def set_setting_value(key: str, value: str):
    session = SessionLocal()
    setting = session.query(Setting).filter(Setting.key == key).first()
    if setting:
        setting.value = value
    else:
        session.add(Setting(key=key, value=value))
    session.commit()
    session.close()