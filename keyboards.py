# keyboards.py
from aiogram.types import ReplyKeyboardMarkup, KeyboardButton, InlineKeyboardMarkup, InlineKeyboardButton
from texts import MESSAGES

def get_main_kb(lang: str = 'tg') -> ReplyKeyboardMarkup:
    t = MESSAGES.get(lang, MESSAGES['tg'])
    return ReplyKeyboardMarkup(keyboard=[
        [KeyboardButton(text=t['btn_add_track']), KeyboardButton(text=t['btn_my_parcels'])],
        [KeyboardButton(text=t['btn_balance']), KeyboardButton(text=t['btn_history'])],
        [KeyboardButton(text=t['btn_stats']), KeyboardButton(text=t['btn_driver_location'])],
        [KeyboardButton(text=t['btn_calc_weight'])],
        [KeyboardButton(text=t['btn_profile']), KeyboardButton(text=t['btn_addresses'])],
        [KeyboardButton(text=t['btn_info']), KeyboardButton(text=t['btn_support'])],
        [KeyboardButton(text=t['btn_faq'])]
    ], resize_keyboard=True)

def get_faq_kb(lang: str = 'tg') -> InlineKeyboardMarkup:
    t = MESSAGES.get(lang, MESSAGES['tg'])
    return InlineKeyboardMarkup(inline_keyboard=[[InlineKeyboardButton(text=t['faq_delivery_time_btn'], callback_data="faq_time")],[InlineKeyboardButton(text=t['faq_packing_btn'], callback_data="faq_pack")],[InlineKeyboardButton(text=t['faq_prices_btn'], callback_data="faq_price")]
    ])

def get_lang_kb() -> InlineKeyboardMarkup:
    return InlineKeyboardMarkup(inline_keyboard=[
        [
            InlineKeyboardButton(text=MESSAGES['tg']['choose_lang'], callback_data="lang_tg"),
            InlineKeyboardButton(text=MESSAGES['ru']['choose_lang'], callback_data="lang_ru")
        ]
    ])

def get_review_kb(track_code: str) -> InlineKeyboardMarkup:
    return InlineKeyboardMarkup(inline_keyboard=[[
            InlineKeyboardButton(text="⭐", callback_data=f"rev_1_{track_code}"),
            InlineKeyboardButton(text="⭐⭐", callback_data=f"rev_2_{track_code}"),
            InlineKeyboardButton(text="⭐⭐⭐", callback_data=f"rev_3_{track_code}"),
        ],[
            InlineKeyboardButton(text="⭐⭐⭐⭐", callback_data=f"rev_4_{track_code}"),
            InlineKeyboardButton(text="⭐⭐⭐⭐⭐", callback_data=f"rev_5_{track_code}"),
        ]
    ])