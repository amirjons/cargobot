# handlers/tracking.py
from aiogram import Router, F, types
from aiogram.fsm.context import FSMContext
from database import get_session, Parcel
from states import TrackState

router = Router()

@router.message(F.text == "📦 Пайгирии бор")
async def start_tracking(message: types.Message, state: FSMContext):
    await message.answer("Трек-кодро ворид кунед:")
    await state.set_state(TrackState.waiting_for_track)

@router.message(TrackState.waiting_for_track)
async def process_tracking(message: types.Message, state: FSMContext):
    track_code = message.text.strip().upper()
    session = get_session()
    parcel = session.query(Parcel).filter(Parcel.track_code == track_code).first()
    session.close()

    if parcel:
        await message.answer(
            f"🔎 **Трек:** {track_code}\nСтатус: `{parcel.status}`",
            parse_mode="Markdown"
        )
    else:
        await message.answer("❌ Бор ёфт нашуд.")
    await state.clear()