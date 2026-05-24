from aiogram.fsm.state import State, StatesGroup

# Состояния для регистрации пользователя
class RegistrationState(StatesGroup):
    waiting_for_language = State()
    waiting_for_fio = State()
    waiting_for_phone = State()
    waiting_for_phone_contact = State()
    waiting_for_phone_manual = State()
    waiting_for_phone_manual_confirm = State()
    waiting_for_gender = State()
    waiting_for_region = State()
    waiting_for_city = State()
    waiting_for_address = State()
    waiting_for_address_confirm = State()

# Состояния для редактирования профиля
class EditProfileState(StatesGroup):
    choosing_field = State()          # выбор что менять
    waiting_for_phone = State()       # новый номер вручную
    waiting_for_phone_confirm = State()
    waiting_for_region = State()
    waiting_for_city = State()        # новый город
    waiting_for_address = State()     # новый адрес
    waiting_for_address_confirm = State()

# Состояния для калькулятора

class CalcState(StatesGroup):
    waiting_for_weight = State()
    waiting_for_dimensions = State()


# Состояния для трекинга
class TrackState(StatesGroup):
    waiting_for_track = State()

# Состояния для добавления груза клиентом (одиночный)
class UserAddParcelState(StatesGroup):
    waiting_for_track = State()
    waiting_for_description = State()
    waiting_for_parcel_type = State()  # Тип товара (Либос/Телефон/Техника/Дигар)
    waiting_for_proof_photo = State()

# Состояния для добавления НЕСКОЛЬКИХ грузов клиентом
class UserMassAddParcelState(StatesGroup):
    waiting_for_tracks      = State()
    waiting_for_confirm     = State()
    waiting_for_description = State()

# Состояния для Админа
class AdminState(StatesGroup):
    waiting_for_track_code = State()
    waiting_for_status = State()
    waiting_for_new_kg_rate = State()
    waiting_for_broadcast_text = State()
    waiting_for_parcel_photo = State()
    waiting_for_search_tjk = State()
    waiting_for_client_message = State()
    waiting_for_client_reply = State()
    waiting_for_mass_tracks = State()
    waiting_for_new_courier = State()
    waiting_for_new_kub_rate = State()

# Состояния для управления финансами (Админ)
class FinanceAdminState(StatesGroup):
    waiting_for_charge_amount = State()       # Начисление долга — ввод суммы
    waiting_for_charge_description = State()  # Описание начисления
    waiting_for_payment_amount = State()      # Списание долга — ввод суммы
    waiting_for_payment_description = State() # Описание оплаты

# Состояния для геолокации водителя
class DriverLocationState(StatesGroup):
    waiting_for_live_location = State()  # Ожидание отправки локации

class UserChatState(StatesGroup):
    waiting_for_reply = State()

class CourierAppState(StatesGroup):
    confirm = State()

class ClaimParcelState(StatesGroup):
    waiting_for_screenshot = State()