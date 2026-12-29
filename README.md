from difflib import SequenceMatcher
import json
import os
import random
import re
from typing import Literal, Optional

from fastapi import FastAPI
from fastapi.responses import HTMLResponse
from pydantic import BaseModel, Field
import pandas as pd
import httpx
import asyncio

try:
    from dotenv import load_dotenv
    load_dotenv()
except Exception:
    pass

app = FastAPI(title="MK Family AI Guide")

BASE_FILE = "MK_Family_menu_database.xlsx"
GROQ_BASE_URL = "https://api.groq.com/openai/v1"
GROQ_MODEL = os.getenv("GROQ_MODEL", "openai/gpt-oss-20b")
GROQ_API_KEY = (os.getenv("GROQ_API_KEY") or os.getenv("OPENAI_KEY") or os.getenv("OPENAI_API_KEY") or "").strip()

ID_INSTANCE = (os.getenv("ID_INSTANCE") or "").strip()
TOKEN_INSTANCE = (os.getenv("TOKEN_INSTANCE") or "").strip()
GREEN_API_URL = (os.getenv("GREEN_API_URL") or "https://api.green-api.com").strip().rstrip("/")

print(f"GROQ KEY LOADED: {bool(GROQ_API_KEY)} len: {len(GROQ_API_KEY)} model: {GROQ_MODEL}")


def load_database(path: str):
    if not os.path.exists(path):
        empty_menu = pd.DataFrame(columns=["restaurant", "name", "price_kzt", "spiciness", "category", "description"])
        return empty_menu, pd.DataFrame(), pd.DataFrame()
    xls = pd.ExcelFile(path)
    menu_df = pd.read_excel(path, sheet_name="menu")
    rest_df = pd.read_excel(path, sheet_name="restaurants") if "restaurants" in xls.sheet_names else pd.DataFrame()
    deliv_df = pd.read_excel(path, sheet_name="delivery") if "delivery" in xls.sheet_names else pd.DataFrame()
    return menu_df, rest_df, deliv_df


MENU_DF, REST_DF, DELIV_DF = load_database(BASE_FILE)

CITY_FREE = 7000
SUBURB_FREE = 15000
MIN_COURIER = 600
MIN_MINUTES = 60

CATEGORY_COLS = [
    "category", "type", "section", "group", "subcategory",
    "категория", "раздел", "тип", "бөлім", "болим", "санат",
]

RESTAURANT_ALIASES = {
    "traveler's coffee": [
        "traveler's coffee", "travelers coffee", "traveler", "travelers", "traveller", "travellers",
        "тревелрс кофе", "травелрс кофе", "травелерз кофе", "тревелерз кофе", "травелерс кофе", "тревелерс кофе",
        "травелерс", "тревелерс", "травелерз", "тревелерз", "травелрс", "тревелрс", "травел", "тревел",
        "тревелер", "травелер", "кофейня", "кофехана", "кофейню", "кофеханасы", "кофеханаға", "кофеханага",
        "кофеханадан", "кофехананы",
    ],
    "nan cakes&bakes": [
        "nan cakes&bakes", "nan cakes", "cakes&bakes", "cakes bakes", "nan cake", "cake bake", "cakes bakes",
        "нан кейкс бейкс", "нан кейкс бейк", "нан кейкс", "нан кейк", "кейкс бейкс", "кейкс бейк", "кейк бейкс",
        "кейкс", "кейк", "бейкс", "бейк", "cakes", "cake", "bakes", "bake",
        "кондитерская", "кондитерскую", "тәттіхана", "таттихана", "тәттіханасы", "таттиханасы",
        "тәттіханаға", "таттиханага", "тәттіханадан", "таттиханадан", "кондитерлік", "кондитерлик",
    ],
    "friday": [
        "friday", "фрайдей", "фрайди", "фрейдей", "фрейди", "фрайдеи", "фрейдеи", "фрайдэй", "фрайдэ",
    ],
    "afsona family": [
        "afsona family", "afsona famaly", "afsona femily", "афсона фэмили", "афсона фемили", "афсона фамили",
        "афсана фэмили", "афсана фемили", "афсана фамили",
    ],
    "sarqyt": [
        "sarqyt", "sarkyt", "sarqit", "sarkit", "sarquit", "sarquyt",
        "саркыт", "сарқыт", "саркит", "сарқит", "саркуыт",
        "сарқыттан", "саркыттан", "сарқытқа", "саркытка", "сарқытты", "саркытты",
        "казах", "қазақ", "казак", "ұлттық", "улттык", "қазақша", "казакша", "ұлттық тағам", "улттык тагам",
        "бешбармак", "бесбармақ", "бесбармак", "бешбармақ",
        "куырдак", "қуырдақ", "тамак", "тамақ", "еки адамга", "екі адамға",
        "шубат", "шұбат", "қымыз", "кымыз", "кумыс", "бауырсақ", "баурсак", "бауырсак",
    ],
    "wok point": [
        "wok point", "wok poit", "wok pont", "wok poynt", "wok", "wock", "vok point", "vok",
        "уок поинт", "уок пойнт", "уок понт", "вок поинт", "вок пойнт", "вок понт", "вог поинт",
        "уок", "вок", "вог", "азиат", "азия", "азиаттық", "азиаттык", "азиялық", "азиялык",
        "рамен", "ролл", "суши", "сомян", "кеспе", "удон", "чимпи",
    ],
    "taksim fast food": [
        "taksim fast food", "taksim fastfood", "taksim", "taxim", "taksym",
        "таксим фаст фуд", "таксим фастфуд", "таксим", "таксин", "тақсым", "таксим",
        "таксимнен", "тақсымнан", "таксимге", "тақсымға",
        "донер", "дөнер", "донер", "донар", "дурум", "дүрім", "дурим", "дурүм", "пиде",
        "турец", "түрік", "турик", "түрікше", "турикше", "фастфуд", "фаст фуд", "шаурма", "шаверма",
    ],
    "afsona": [
        "afsona", "afsana", "afson", "афсона", "афсана", "афсон", "афсоне", "афзона", "афзана", "афзон",
        "афсонадан", "афсанадан", "афсонаға", "афсанага", "афсонаны", "афсананы", "афзоны",
        "плов", "палау", "лагман", "лағман", "лагман", "мант", "мәнті", "манти", "манты",
        "узбек", "өзбек", "озбек", "өзбекше", "озбекше", "восточ", "шығыс", "шыгыс", "шығысша", "шыгысша",
        "сомса", "самса",
    ],
}

CATEGORY_ALIASES = {
    "завтрак": [
        "завтрак", "завтраки", "утренн", "таңғы ас", "тангы ас", "таңғы", "тангы",
        "таңғы тамақ", "тангы тамак", "ертеңгі ас", "ертенги ас", "таңғы тағам", "тангы тагам",
        "таңғы асқа", "тангы аска",
    ],
    "десерт": [
        "десерт", "десерты", "сладк", "сладост",
        "тәтті", "татти", "тәттілер", "таттилер", "тәтті тағам", "татти тагам",
        "тәтті тағамдар", "татти тагамдар", "тәттілерді", "таттилерди", "тәттіге", "таттиге",
        "бәліш", "балиш", "шайға тәтті", "шайга татти", "шәйға тәтті",
    ],
    "хлеб": [
        "хлеб", "хлеба", "нан", "наны", "нандар", "нанды", "нанға", "наннан",
        "таба нан", "қазан нан", "казан нан", "шелпек",
    ],
    "выпечка и хлеб": [
        "выпечка и хлеб", "выпечка", "булочк", "слойк", "пирожк", "самса", "сомса",
        "пісірме", "писірме", "пиcірме", "пісірмелер", "пиcірмелер", "пісірмелерді", "пиcірмелерди",
        "қамыр", "камыр", "қамыр тағам", "камыр тагам",
        "бауырсақ", "баурсак", "бауырсак", "қаттама", "каттама",
    ],
    "холодные напитки": [
        "холодные напитки", "холодный напиток", "холодн", "лимонад", "айс", "ice",
        "суық сусын", "суык сусын", "суық сусындар", "суык сусындар",
        "салқын сусын", "салкын сусын", "салқын сусындар", "салкын сусындар",
        "суық", "суык", "салқын", "салкын", "мұздай", "муздай", "салқындатқыш", "салкындаткыш",
    ],
    "напитки": [
        "напитки", "напиток", "попить", "запивка",
        "сусын", "сусындар", "сусыны", "сусынды", "сусынға", "сусыннан",
        "шырын", "шырындар", "шырынды", "шырынға",
        "ішетін", "ишетин", "ішетін нәрсе", "ишетин нарсе",
        "шәй", "шай", "шайды", "шайға", "шәйға", "кофе", "айран", "айранды",
        "шұбат", "шубат", "қымыз", "кымыз", "шалап", "көже", "коже",
    ],
    "супы": [
        "суп", "супы", "сорпа", "сорпаны", "сорпаға", "шурпа", "рамен",
        "лагман", "лағман", "лагман", "кеспе", "көже", "коже",
        "сұйық тағам", "суйык тагам", "сұйық тағамдар", "суйык тагамдар",
        "сұйық ас", "суйык ас",
    ],
    "салаты": [
        "салат", "салаты", "салаттар", "салатты", "салатқа",
        "көкөніс салаты", "коконис салаты", "көкөніс", "коконис",
    ],
    "горячее": [
        "горячее", "горячие блюда", "основные блюда", "горяч",
        "ыстық тағам", "ыстык тагам", "ыстық тағамдар", "ыстык тагамдар",
        "ыстық тағамды", "ыстык тагамды", "ыстық тағамға", "ыстык тагамга",
        "ыстық", "ыстык", "негізгі тағам", "негизги тагам", "негізгі тағамдар", "негизги тагамдар",
        "тағамдар", "тагамдар", "ет тағамдары", "ет тагамдары", "етті тағам", "етти тагам",
    ],
}

KNOWN_DRINK_ROOTS = [
    "кол", "сок", "ча", "шай", "шәй", "айран", "морс", "лимонад", "коф", "вод", "су",
    "квас", "компот", "спрайт", "фанта", "пепси", "матч", "какао",
    "смузи", "милкшейк", "шубат", "шұбат", "кумыс", "қымыз", "кымыз", "тархун", "дюшес",
    "сусын", "шырын", "шәрбәт", "шарбат", "шөл", "шол", "запив", "газиров", "попит",
    "сүт", "сут", "шалап", "көже", "коже", "ішетін", "ишетин",
]

DESSERT_NAME_PAT = (
    r"десерт|торт|чизкейк|тирамису|пахлава|брауни|мороженое|эклер|макарон|круассан|"
    r"вафл|блинчик|сырник|медовик|наполеон|штрудель|пирожн|кекс|маффин|чиз|"
    r"тәтті|татти|кәмпит|кампит|вкусняш|бәліш|балиш|балмұздақ|балмуздак"
)

KK_NUM_WORDS = {
    "бір": 1, "бир": 1, "біреу": 1, "биреу": 1, "біреуі": 1, "биреуи": 1,
    "бірін": 1, "бирин": 1, "біреуін": 1, "биреуин": 1, "біреуге": 1, "биреуге": 1,
    "екі": 2, "еки": 2, "екеу": 2, "екеуі": 2, "екеуи": 2,
    "екін": 2, "екин": 2, "екеуін": 2, "екеуин": 2, "екеуге": 2, "екеуге": 2,
    "үш": 3, "уш": 3, "үшеу": 3, "ушеу": 3, "үшеуі": 3, "ушеуи": 3,
    "үшін": 3, "ушин": 3, "үшеуін": 3, "ушеуин": 3, "үшеуге": 3, "ушеуге": 3,
    "төрт": 4, "торт": 4, "төртеу": 4, "тортеу": 4, "төртеуі": 4, "тортеуи": 4,
    "төртеуін": 4, "тортеуин": 4, "төртеуге": 4, "тортеуге": 4,
    "бес": 5, "бесеу": 5, "бесеуі": 5, "бесеуи": 5,
    "бесеуін": 5, "бесеуин": 5, "бесеуге": 5, "бесеуге": 5,
    "алты": 6, "алтау": 6, "алтауы": 6, "алтауын": 6, "алтауға": 6, "алтауга": 6,
    "жеті": 7, "жети": 7, "жетеу": 7, "жетеуі": 7, "жетеуи": 7, "жетеуін": 7, "жетеуин": 7, "жетісі": 7, "жетиси": 7,
    "сегіз": 8, "сегиз": 8, "сегізеу": 8, "сегизеу": 8, "сегізі": 8, "сегизи": 8, "сегізін": 8, "сегизин": 8,
    "тоғыз": 9, "тогыз": 9, "тоғызау": 9, "тогызау": 9, "тоғызы": 9, "тогызы": 9, "тоғызын": 9, "тогызын": 9,
    "он": 10, "онау": 10, "оны": 10, "онға": 10, "онга": 10,
}

SESSIONS: dict[str, dict] = {}


class ChatRequest(BaseModel):
    message: str
    session_id: str = "default"
    people: Optional[int] = None
    budget: Optional[int] = None
    zone: Optional[str] = None
    now_time: Optional[str] = None
    desired_time: Optional[str] = None


class LLMDishRequest(BaseModel):
    query: str
    qty: int = 1
    restaurant: Optional[str] = None


class LLMIntentResult(BaseModel):
    intent: Literal[
        "smalltalk",
        "select_restaurant",
        "switch_restaurant",
        "show_menu",
        "recommend_or_add",
        "remove_item",
        "clear_cart",
        "cancel",
        "cart_summary",
        "delivery_or_time",
        "checkout",
        "closest_location",
        "other",
    ] = "other"
    restaurant: Optional[str] = None
    people: Optional[int] = None
    budget: Optional[int] = None
    zone: Optional[Literal["city", "suburb"]] = None
    desired_time: Optional[str] = None
    spicy_preference: Optional[Literal["spicy", "non_spicy", "mixed", "any"]] = None
    spicy_count: Optional[int] = None
    non_spicy_count: Optional[int] = None
    drinks_count: Optional[int] = None
    identical_qty: Optional[int] = None
    items: list[LLMDishRequest] = Field(default_factory=list)
    remove_query: Optional[str] = None
    address: Optional[str] = None


def get_session(session_id: str) -> dict:
    if session_id not in SESSIONS:
        SESSIONS[session_id] = {
            "restaurant": None,
            "reason": "",
            "items": [],
            "cart": [],
            "last_shown_items": [],
            "people": 1,
            "budget": None,
            "zone": None,
            "fulfillment": "доставка",
            "payment_method": None,
            "now_time": "18:50",
            "desired_time": None,
            "awaiting_checkout_details": False,
            "awaiting_location_address": False,
            "awaiting_menu_restaurant": False,
            "order_completed": False,
            "client_address": None,
            "location_address": None,
            "declined_upsell": False,
            "last_upsell": None,
            "checkout_note": None,
        }
    return SESSIONS[session_id]


def normalize_phrase(s: str) -> str:
    s = s.lower().replace("ё", "е")
    s = re.sub(r"[«»\"(),.!?;:+/\\-]+", " ", s)
    s = re.sub(r"\s+", " ", s).strip()
    return s


def _norm_dish_token(tok: str) -> str:
    t = (
        tok.lower()
        .replace("ё", "е")
        .replace("ә", "а")
        .replace("қ", "к")
        .replace("ғ", "г")
        .replace("ү", "у")
        .replace("ұ", "у")
        .replace("ө", "о")
        .replace("ң", "н")
        .replace("і", "и")
    )
    t = re.sub(
        r"(а|ы|и|е|у|ю|ой|ей|ом|ем|ов|ев|ам|ям|ах|ях|ты|ті|ды|ді|ны|ні|ға|ге|қа|ке|дан|ден|тан|тен|сы|сі)$",
        "",
        t,
    )
    return t


def is_farewell_phrase(low: str) -> bool:
    cleaned = re.sub(r"[!.?…]+", " ", low).strip()
    if not cleaned:
        return False
    if re.fullmatch(
        r"(?:давай\s+)?пока(?:\s+пока|\s+давай|\s+всем|\s+бро|\s+брат)?|пока-пока|бай(?:\s+бай|\s+пока)?|bye(?:\s+bye)?|до\s+связи|до\s+встречи|до\s+свидания|всего\s+доброго|всего\s+хорошего|счастливо|удачи|бывай|сау\s+бол\w*|көріскенше|корискенше|жақсы\s+сау\s+болыңыз|жаксы\s+сау\s+болыныз|көр\w*\s+бол\w*|кор\w*\s+бол\w*",
        cleaned,
    ):
        return True
    if len(cleaned.split()) <= 4 and re.search(
        r"\b(?:пока|бай|bye|до\s+связи|до\s+встречи|до\s+свидания|всего\s+доброго|всего\s+хорошего|бывай|сау\s+бол\w*|көріскенше|корискенше|көр\w*\s+бол\w*|кор\w*\s+бол\w*)\b",
        cleaned,
    ):
        return True
    return False


def is_post_order_farewell_or_thanks(low: str) -> bool:
    cleaned = re.sub(r"[!.?…]+", " ", low).strip()
    if not cleaned:
        return False
    if is_farewell_phrase(cleaned):
        return True
    if re.fullmatch(
        r"(?:всё|все|ну\s+всё|ну\s+все|ок|окей|хорошо|ладно|отлично|супер|лады|добро|жарайды|мақұл|макул|болды|болады)?\s*"
        r"(?:спасибо|спасибки|спасибочки|спс|пасиб\w*|рахмет|рақмет|ракиммет|көп\s+рахмет|коп\s+рахмет|чон\s+рахмет|чоң\s+рахмет)"
        r"(?:\s+(?:большое|огромное|вам|бро|за\s+(?:заказ|доставку|помощь|всё|все)))?"
        r"(?:\s+(?:пока|бай|до\s+свидания|до\s+связи|до\s+встречи|сау\s+бол\w*))?",
        cleaned,
    ):
        return True
    if len(cleaned.split()) <= 4 and re.search(
        r"\b(?:спасибо|спасибки|спасибочки|спс|пасиб\w*|рахмет|рақмет|ракиммет|пока|бай|bye|до\s+свидания|до\s+связи|до\s+встречи|сау\s+бол\w*)\b",
        cleaned,
    ):
        return True
    return False


def to_minutes(hhmm: str) -> int:
    try:
        m = re.search(r"(\d{1,2})[:.](\d{2})", hhmm.strip())
        if m:
            return int(m.group(1)) * 60 + int(m.group(2))
        parts = hhmm.strip().split(":")
        return int(parts[0]) * 60 + int(parts[1])
    except Exception:
        return 18 * 60 + 50


def fmt_minutes(mins: int) -> str:
    mins = mins % (24 * 60)
    return f"{mins // 60:02d}:{mins % 60:02d}"


def extract_time_from_text(text: str) -> Optional[str]:
    match = re.search(r"\b([01]?\d|2[0-3]):([0-5]\d)\b", text)
    if match:
        return f"{int(match.group(1)):02d}:{int(match.group(2)):02d}"
    return None


def extract_budget_from_text(text: str) -> Optional[int]:
    match = re.search(
        r"(?:до|дейін|дейин|шект[іі]|шект[иі]|бюджет\w*|лимит\w*|потолок\w*|ақша\w*|акша\w*|қаржы\w*|каржы\w*|сома\w*|сумма\w*)?\s*(\d[\d\s]{2,})\s*(?:₸|тг|тенге\w*|теңге\w*|тенге\w*|руб)?",
        text.lower(),
    )
    if match:
        cleaned = re.sub(r"\s+", "", match.group(1))
        if cleaned.isdigit():
            val = int(cleaned)
            if val >= 500:
                return val
    return None


def extract_people_from_text(low: str) -> Optional[int]:
    m_num = re.search(
        r"\b(\d{1,2})\s*(?:человек\w*|чел\.?|гост\w*|персон\w*|рыл\w*|адам\w*|адамға|адамга|адамнан|қонақ\w*|конак\w*|қонаққа|конакка|кісі\w*|киси\w*|жан\w*)\b",
        low,
    )
    if m_num:
        return max(1, int(m_num.group(1)))
    word_map = {
        "один": 1, "одна": 1, "одного": 1, "одному": 1, "в одиночку": 1, "на одного": 1,
        "жалғыз": 1, "жалгыз": 1, "өзіме": 1, "озиме": 1, "бір адам": 1, "бир адам": 1,
        "двое": 2, "два": 2, "двоих": 2, "нас двое": 2, "на двоих": 2,
        "екеуміз": 2, "екеумиз": 2, "екі адам": 2, "еки адам": 2,
        "трое": 3, "три": 3, "троих": 3, "на троих": 3,
        "үшеуміз": 3, "ушеумиз": 3, "үш адам": 3, "уш адам": 3,
        "четверо": 4, "четыре": 4, "четверых": 4, "на четверых": 4,
        "төртеуміз": 4, "тортеумиз": 4, "төрт адам": 4, "торт адам": 4,
        "пятеро": 5, "пять": 5, "пятерых": 5, "на пятерых": 5,
        "бесеуміз": 5, "бесеумиз": 5, "бес адам": 5,
        "шестеро": 6, "шесть": 6, "шестерых": 6, "алты адам": 6,
        **KK_NUM_WORDS,
    }
    for k, v in word_map.items():
        if re.search(rf"\b{re.escape(k)}\b", low):
            return v
    if any(w in low for w in ["на компанию", "семьёй", "семьей", "на ораву", "на толпу", "отбасы", "отбасымен", "көпшілік", "копшилик", "достармен", "ұжыммен", "ужыммен", "қонақтарға", "конактарга"]):
        return 4
    return None


def extract_address_from_text(text: str) -> Optional[str]:
    low = text.lower().strip()
    m = re.search(
        r"(?:мой\s+адрес|мой\s+дом|к\s+моему\s+дому|до\s+моего\s+дома|адрес|мекенжай\w*|мекен\s*жай\w*|живу\s+(?:на|в)|нахожусь\s+(?:на|в)|рядом\s+с|ближе\s+к|до\s+двери|үйім\w*|уйим\w*|тұрамын|турамын|көшесі\w*|кошеси\w*|көше\w*|коше\w*)\s+(.+)",
        low,
    )
    if m:
        raw_tail = m.group(1).strip()
        raw_tail = re.split(
            r"\b(?:оплата\s+(?:через|наличными|картой|переводом)|оплат\w*|төлем\w*|толем\w*|способ\s+оплат\w*|самовывоз|доставк\w*|жеткізу|жеткизу|өзім\s+алып|озим\s+алып)\b",
            raw_tail,
            maxsplit=1,
        )[0]
        cleaned = re.sub(r"[?.!,]+$", "", raw_tail).strip()
        if len(cleaned) >= 2:
            return cleaned
    return None


def get_all_restaurants_from_db(menu_df: pd.DataFrame, rest_df: pd.DataFrame) -> list[str]:
    names: list[str] = []
    seen: set[str] = set()
    for df in (rest_df, menu_df):
        if not df.empty and "restaurant" in df.columns:
            for val in df["restaurant"].dropna():
                clean = str(val).strip()
                key = clean.lower()
                if clean and key not in seen:
                    seen.add(key)
                    names.append(clean)
    return names


def format_db_restaurants_list(menu_df: pd.DataFrame, rest_df: pd.DataFrame) -> str:
    all_rests = get_all_restaurants_from_db(menu_df, rest_df)
    return ", ".join(all_rests) if all_rests else "рестораны не найдены в базе"


def is_restaurant_open(rest_name: str, now_hhmm: str, rest_df: pd.DataFrame) -> tuple[bool, str]:
    if rest_df.empty or "restaurant" not in rest_df.columns:
        return True, ""
    sub = rest_df[rest_df["restaurant"].astype(str).str.strip().str.lower() == rest_name.lower()]
    if sub.empty:
        return True, ""
    row = sub.iloc[0]
    now_m = to_minutes(now_hhmm)

    for col in ["is_open", "open", "status", "working", "closed"]:
        if col in row.index and pd.notna(row[col]):
            val_s = str(row[col]).strip().lower()
            if col == "closed" and val_s in {"true", "1", "yes", "да", "иә", "иа"}:
                return False, "заведение сейчас закрыто"
            if val_s in {"false", "0", "no", "closed", "закрыто", "жабық", "жабык", "нет", "жоқ", "жок"}:
                return False, "заведение сейчас закрыто"

    open_m: Optional[int] = None
    close_m: Optional[int] = None

    for col in ["open_time", "opens_at", "from_time", "start_time"]:
        if col in row.index and pd.notna(row[col]):
            open_m = to_minutes(str(row[col]))
            break
    for col in ["close_time", "closes_at", "to_time", "end_time"]:
        if col in row.index and pd.notna(row[col]):
            close_m = to_minutes(str(row[col]))
            break

    if open_m is None or close_m is None:
        for col in ["hours", "working_hours", "schedule", "work_time", "режим", "часы_работы"]:
            if col in row.index and pd.notna(row[col]):
                txt = str(row[col]).strip()
                if re.search(r"закрыт|жабық|жабык|выходной|демалыс", txt.lower()):
                    return False, f"заведение закрыто ({txt})"
                times = re.findall(r"(\d{1,2}[:.]\d{2})", txt)
                if len(times) >= 2:
                    open_m = to_minutes(times[0])
                    close_m = to_minutes(times[1])
                break

    if open_m is not None and close_m is not None:
        if close_m <= open_m:
            is_open = (now_m >= open_m) or (now_m < close_m)
        else:
            is_open = open_m <= now_m < close_m
        if not is_open:
            return False, f"часы работы {fmt_minutes(open_m)}–{fmt_minutes(close_m)} (в {now_hhmm} закрыто)"

    return True, ""


def get_default_reason(rest_name: str) -> str:
    low = rest_name.lower()
    if "traveler" in low or "травелерс" in low or "тревелерс" in low:
        return "кофейня и блюда из меню Traveler's Coffee"
    if "cakes" in low or "кейкс" in low:
        return "десерты, выпечка и позиции из меню NAN Cakes&Bakes"
    if "friday" in low or "фрайдей" in low or "фрайди" in low:
        return "разнообразные блюда из меню Friday"
    if "sarqyt" in low or "саркыт" in low or "сарқыт" in low:
        return "национальная казахская кухня и сытные горячие блюда"
    if "taksim" in low or "таксим" in low:
        return "турецкий фастфуд: донеры, дурумы и пиде"
    if "afsona" in low or "афсона" in low:
        return "восточная кухня: плов, лагман и манты"
    if "wok" in low or "уок" in low or "вок" in low:
        return "паназиатская кухня: воки, лапша и азиатские позиции"
    return "подходит под ваш запрос из меню MK Family"


def normalize_rest_match_str(s: str) -> str:
    s = (
        s.lower()
        .replace("ё", "е")
        .replace("ә", "а")
        .replace("қ", "к")
        .replace("ғ", "г")
        .replace("ү", "у")
        .replace("ұ", "у")
        .replace("ө", "о")
        .replace("ң", "н")
        .replace("і", "и")
    )
    s = re.sub(r"['’`&\-]+", " ", s)
    s = re.sub(r"\s+", " ", s).strip()
    return s


def canonical_rest_from_key(canonical_key: str, db_restaurants: list[str]) -> str:
    canon_norm = normalize_rest_match_str(canonical_key)
    for r_name in db_restaurants:
        if canon_norm in normalize_rest_match_str(r_name):
            return r_name
    return {
        "traveler's coffee": "Traveler's Coffee",
        "nan cakes&bakes": "NAN Cakes&Bakes",
        "friday": "Friday",
        "afsona family": "Afsona Family",
        "sarqyt": "Sarqyt",
        "wok point": "Wok Point",
        "taksim fast food": "Taksim Fast Food",
        "afsona": "AFSONA",
    }.get(canonical_key, canonical_key.title())


def detect_restaurant(low: str, menu_df: pd.DataFrame, rest_df: pd.DataFrame):
    db_restaurants = get_all_restaurants_from_db(menu_df, rest_df)
    norm_low = normalize_rest_match_str(low)

    for r_name in sorted(db_restaurants, key=len, reverse=True):
        r_low = r_name.lower()
        r_norm = normalize_rest_match_str(r_low)
        if re.search(rf"(?<!\w){re.escape(r_low)}(?!\w)", low) or (r_norm and r_norm in norm_low):
            return r_name, get_default_reason(r_name)

    for canonical_key, aliases in RESTAURANT_ALIASES.items():
        if any(normalize_rest_match_str(alias) in norm_low for alias in aliases):
            resolved = canonical_rest_from_key(canonical_key, db_restaurants)
            return resolved, get_default_reason(resolved)

    stop_tokens = {
        "давай", "дай", "хочу", "выберу", "выбрать", "ресторан", "заведение", "место", "точку",
        "компании", "компанию", "меню", "острое", "острого", "неострое", "напиток", "напитки",
        "десерт", "сусын", "тамақ", "тамак", "подожди", "оформляй", "добавь", "добаавь",
        "осы", "жерден", "бір", "бир", "зат", "нәрсе", "нарсе", "қос", "кос", "мейрамхана",
        "категория", "категориясын", "бер", "корсет", "көрсет",
        "этого", "этой", "данного", "текущего", "нашего", "мына",
    }
    msg_tokens = [t for t in re.findall(r"[а-яa-z0-9]{3,}", norm_low) if t not in stop_tokens]

    best_canon: Optional[str] = None
    best_ratio = 0.0
    for canonical_key, aliases in RESTAURANT_ALIASES.items():
        candidates = [canonical_key] + aliases
        for cand in candidates:
            c_norm = normalize_rest_match_str(cand)
            if not c_norm or len(c_norm) < 3:
                continue
            r_whole = SequenceMatcher(None, norm_low, c_norm).ratio()
            if r_whole > best_ratio:
                best_ratio = r_whole
                best_canon = canonical_key
            for tok in msg_tokens:
                if abs(len(tok) - len(c_norm)) <= 3:
                    r_tok = SequenceMatcher(None, tok, c_norm).ratio()
                    if r_tok > best_ratio:
                        best_ratio = r_tok
                        best_canon = canonical_key

    if best_canon and best_ratio >= 0.74:
        resolved = canonical_rest_from_key(best_canon, db_restaurants)
        return resolved, get_default_reason(resolved)

    return None, ""


def detect_all_restaurants_in_text(low: str, menu_df: pd.DataFrame, rest_df: pd.DataFrame) -> list[str]:
    db_restaurants = get_all_restaurants_from_db(menu_df, rest_df)
    norm_low = normalize_rest_match_str(low)
    found: list[str] = []

    for r_name in sorted(db_restaurants, key=len, reverse=True):
        r_low = r_name.lower()
        r_norm = normalize_rest_match_str(r_low)
        if re.search(rf"(?<!\w){re.escape(r_low)}(?!\w)", low) or (r_norm and r_norm in norm_low):
            if r_name not in found:
                found.append(r_name)

    for canonical_key, aliases in RESTAURANT_ALIASES.items():
        if any(normalize_rest_match_str(alias) in norm_low for alias in aliases):
            resolved = canonical_rest_from_key(canonical_key, db_restaurants)
            if resolved not in found:
                found.append(resolved)

    if "Afsona Family" in found and "AFSONA" in found:
        if not re.search(r"\b(?:афсон|афсан|афзон|afson|afsana)\b(?!\s*(?:family|фэмили|фемили|фамили))", norm_low):
            found.remove("AFSONA")

    return found


def get_row_category_text(row) -> str:
    parts: list[str] = []
    for col in CATEGORY_COLS:
        if col in row.index and pd.notna(row[col]):
            s = str(row[col]).strip()
            if s:
                parts.append(s)
    return " | ".join(parts)


def detect_requested_categories(low: str, df: pd.DataFrame) -> list[str]:
    norm_low = normalize_phrase(low)
    matched_labels: list[str] = []

    for canon_cat, aliases in CATEGORY_ALIASES.items():
        for al in aliases:
            al_norm = normalize_phrase(al)
            if len(al_norm) >= 3 and re.search(rf"\b{re.escape(al_norm)}\w*", norm_low):
                if canon_cat not in matched_labels:
                    matched_labels.append(canon_cat)
                break

    db_cats: set[str] = set()
    if not df.empty:
        for _, r in df.iterrows():
            c_txt = get_row_category_text(r)
            for part in re.split(r"[|/,;]+", c_txt):
                p_clean = part.strip()
                if len(p_clean) >= 3:
                    db_cats.add(p_clean)

    for db_c in sorted(db_cats, key=len, reverse=True):
        c_norm = normalize_phrase(db_c)
        if len(c_norm) >= 3 and re.search(rf"\b{re.escape(c_norm)}\w*", norm_low):
            if not any(normalize_phrase(m) in c_norm or c_norm in normalize_phrase(m) for m in matched_labels):
                matched_labels.append(db_c)

    return matched_labels


def filter_rows_by_category(df: pd.DataFrame, cat_label: str) -> pd.DataFrame:
    if df.empty:
        return df
    c_low = cat_label.lower().strip()
    aliases = CATEGORY_ALIASES.get(c_low, [c_low])

    def _matches(row) -> bool:
        cat_str = get_row_category_text(row).lower()
        name_str = str(row.get("name", "")).lower()
        if cat_str and any(al in cat_str for al in aliases):
            return True
        if c_low in {"десерт", "тәтті", "татти"} and is_dessert_row(row):
            return True
        if c_low in {"напитки", "холодные напитки", "сусындар", "сусын"} and is_drink_name(name_str):
            if c_low == "холодные напитки":
                return (
                    any(w in (cat_str + " " + name_str) for w in ["холод", "айс", "ice", "лимонад", "кола", "спрайт", "фанта", "морс", "квас", "суық", "суык", "салқын", "салкын", "мұздай", "муздай"])
                    or not any(w in (cat_str + " " + name_str) for w in ["горяч", "чай", "шай", "шәй", "кофе", "ыстық", "ыстык"])
                )
            return True
        if c_low == "горячее" and not is_drink_row(row) and not is_dessert_row(row):
            return bool(re.search(r"горяч|основн|ыстық|ыстык|негізгі|негизги|плов|палау|лагман|лағман|лагман|мант|мәнті|манти|бешбармақ|бесбармак|куырдақ|қуырдак|стейк|шашлык|донер|дөнер|вог|уок|вок|кеспе|сорпа", (cat_str + " " + name_str)))
        return False

    mask = df.apply(_matches, axis=1)
    return df[mask]


def get_open_restaurants(df: pd.DataFrame, now_hhmm: str, rest_df: pd.DataFrame) -> list[str]:
    all_r = get_all_restaurants_from_db(df, rest_df)
    open_r = [r for r in all_r if is_restaurant_open(r, now_hhmm, rest_df)[0]]
    return open_r if open_r else all_r


def get_next_restaurant(current_rest: Optional[str], df: pd.DataFrame, now_hhmm: str = "18:50", rest_df: pd.DataFrame = REST_DF):
    available = get_open_restaurants(df, now_hhmm, rest_df)
    if not available:
        return "Sarqyt", get_default_reason("Sarqyt")
    if current_rest and current_rest in available:
        idx = available.index(current_rest)
        nxt = available[(idx + 1) % len(available)]
    else:
        nxt = available[1] if len(available) > 1 else available[0]
    return nxt, get_default_reason(nxt)


def get_restaurant_locations(rest_name: str, menu_df: pd.DataFrame, rest_df: pd.DataFrame) -> list[dict]:
    locations: list[dict] = []
    seen = set()
    addr_cols = [c for c in ["address", "location", "branch", "street", "district", "area"] if c in rest_df.columns]
    if not rest_df.empty and "restaurant" in rest_df.columns and addr_cols:
        sub_r = rest_df[rest_df["restaurant"].astype(str).str.strip().str.lower() == rest_name.lower()]
        for _, r in sub_r.iterrows():
            parts = [str(r[c]).strip() for c in addr_cols if pd.notna(r[c]) and str(r[c]).strip()]
            addr = ", ".join(dict.fromkeys(parts))
            if addr and addr.lower() not in seen:
                seen.add(addr.lower())
                locations.append({"address": addr})
    menu_addr_cols = [c for c in ["address", "location", "branch", "district"] if c in menu_df.columns]
    if not menu_df.empty and "restaurant" in menu_df.columns and menu_addr_cols:
        sub_m = menu_df[menu_df["restaurant"].astype(str).str.strip().str.lower() == rest_name.lower()]
        for _, r in sub_m.iterrows():
            parts = [str(r[c]).strip() for c in menu_addr_cols if pd.notna(r[c]) and str(r[c]).strip()]
            addr = ", ".join(dict.fromkeys(parts))
            if addr and addr.lower() not in seen:
                seen.add(addr.lower())
                locations.append({"address": addr})
    return locations


def score_address_match(client_addr: str, loc_addr: str) -> int:
    stop_words = {"улица", "ул", "проспект", "пр", "дом", "д", "мкр", "район", "мой", "моем", "дому", "к", "көше", "коше", "даңғыл", "дангил", "үй", "уй", "аудан", "ықшамаудан", "ыкшамаудан"}
    c_tokens = {w for w in re.findall(r"[а-яёәіңғүұқөһa-z0-9\-]{2,}", client_addr.lower()) if w not in stop_words}
    l_tokens = {w for w in re.findall(r"[а-яёәіңғүұқөһa-z0-9\-]{2,}", loc_addr.lower()) if w not in stop_words}
    score = 0
    for ct in c_tokens:
        for lt in l_tokens:
            if ct == lt:
                score += 3
            elif len(ct) >= 4 and len(lt) >= 4 and (ct in lt or lt in ct):
                score += 1
    return score


def resolve_closest_location_reply(rest_name: str, client_addr: str, menu_df: pd.DataFrame, rest_df: pd.DataFrame) -> dict:
    locs = get_restaurant_locations(rest_name, menu_df, rest_df)
    if not locs:
        return {
            "location": None,
            "reply": (
                f"Записал ваш ориентир: «{client_addr}». Точный адрес точки {rest_name} уточнит оператор MK Family. "
                f"Оформляем?"
            ),
        }
    best_loc = max(locs, key=lambda x: score_address_match(client_addr, x["address"]))
    best_score = score_address_match(client_addr, best_loc["address"])
    if best_score > 0:
        return {
            "location": best_loc["address"],
            "reply": (
                f"Ближе к адресу «{client_addr}» у {rest_name} точка: {best_loc['address']}. "
                f"Зафиксировал её для заказа. Оформляем?"
            ),
        }
    all_addrs = "; ".join(x["address"] for x in locs)
    return {
        "location": all_addrs,
        "reply": (
            f"По адресу «{client_addr}» точного совпадения в базе нет — у {rest_name} указаны точки: {all_addrs}. "
            f"Уточните район или ориентир поближе к одной из этих точек, и оператор подтвердит доставку. Оформляем?"
        ),
    }


def check_time(now_hhmm: str, desired_hhmm: Optional[str]):
    now_m = to_minutes(now_hhmm)
    earliest_m = now_m + MIN_MINUTES
    if desired_hhmm:
        des_m = to_minutes(desired_hhmm)
        if des_m < earliest_m:
            return (
                False,
                f"На готовку и доставку нужно минимум {MIN_MINUTES} минут. Ближайшее реальное время — {fmt_minutes(earliest_m)}."
            )
    return True, ""


def get_spiciness_label(row) -> str:
    if "spiciness" in row.index and pd.notna(row["spiciness"]):
        val = str(row["spiciness"]).strip()
        if val:
            return val
    name_low = str(row.get("name", "")).lower()
    if any(w in name_low for w in ["кимчи", "токпокки", "остр", "чили", "спайси", "ащы", "ащты", "ашт", "өткір", "откир", "бұрыш"]):
        return "острое"
    return "неострое"


def is_spicy_row(row) -> bool:
    lbl = get_spiciness_label(row).lower()
    if any(w in lbl for w in ["не", "без", "емес", "жұмсақ", "жумсак", "пресн", "лайт"]):
        return False
    if any(w in lbl for w in ["остр", "spicy", "hot", "ащы", "ащты", "ашт", "өткір", "откир", "бұрыш", "бурыш", "жгуч", "перч", "ядрен", "ядрён", "злющ", "огон"]):
        return True
    name_low = str(row.get("name", "")).lower()
    desc_low = str(row.get("description", "")).lower() if "description" in row.index else ""
    return any(
        w in (name_low + " " + desc_low)
        for w in ["кимчи", "токпокки", "остр", "чили", "спайси", "халапеньо", "ащы", "ащты", "ашт", "өткір", "откир", "бұрыш", "бурыш", "жгуч", "перч", "ядрен", "ядрён"]
    )


def is_drink_name(name: str) -> bool:
    return bool(re.search(r"чай|шәй|шай|айран|кола|морс|напиток|сусын|шырын|компот|лимонад|кофе|сок|вод|шұбат|шубат|қымыз|кымыз|шөл|шол|запив|газиров|сүт|сут|шалап|көже|коже", name, re.IGNORECASE))


def is_drink_row(row) -> bool:
    nm = str(row.get("name", "")).strip()
    if is_drink_name(nm):
        return True
    cat_str = get_row_category_text(row).lower()
    return bool(re.search(r"напит|drink|beverage|сусын|шырын", cat_str))


def is_dessert_row(row) -> bool:
    name_str = str(row.get("name", "")).strip()
    if not name_str or is_drink_row(row):
        return False
    cat_str = get_row_category_text(row).lower()
    if re.search(r"десерт|dessert|sweet|сладк|выпечк|тәтті|татти", cat_str):
        return True
    desc_str = str(row.get("description", "")).strip().lower() if "description" in row.index and pd.notna(row.get("description")) else ""
    return bool(re.search(DESSERT_NAME_PAT, (name_str + " " + desc_str).lower()))


def is_dessert_request(low: str) -> bool:
    return bool(re.search(r"\b(?:десерт\w*|тәтті\w*|татти\w*|сладк\w*|сладкоежк\w*|кәмпит\w*|кампит\w*|торт\w*|тортик\w*|вкусняш\w*|бәліш\w*|балиш\w*|балмұздақ\w*|балмуздак\w*|к\s+чаю|шайға|шайга|шәйға|шай\w*\s+тәтті\w*|шай\w*\s+татти\w*)\b", low))


def is_known_drink_stem(stem: str) -> bool:
    s = stem.lower().strip()
    if s in {"надо", "напиток", "напитка", "напитков", "напитки", "сусын", "сусыны", "шырын"}:
        return False
    return any(s.startswith(root) or root.startswith(s) for root in KNOWN_DRINK_ROOTS)


def parse_number_token(tok: str) -> Optional[int]:
    tok = tok.strip()
    if tok.isdigit():
        return int(tok)
    num_words = {
        "одно": 1, "один": 1, "одна": 1, "пара": 2, "пару": 2,
        "два": 2, "две": 2, "двое": 2,
        "три": 3, "трое": 3,
        "четыре": 4, "четверо": 4,
        "пять": 5, "пятеро": 5,
        "шесть": 6, "шестеро": 6,
        "семь": 7, "восемь": 8, "девять": 9, "десять": 10,
        **KK_NUM_WORDS,
    }
    return num_words.get(tok)


def extract_global_qty_from_text(low: str) -> Optional[int]:
    num_pat = (
        r"(?:\d+|одно|один|одна|два|две|двое|пара|пару|три|трое|четыре|четверо|"
        r"пять|пятеро|шесть|шестеро|семь|восемь|девять|десять|"
        r"бір|бир|біреу|биреу|біреуі|биреуи|екі|еки|екеу|екеуі|екеуи|үш|уш|үшеу|ушеу|үшеуі|ушеуи|"
        r"төрт|торт|төртеу|тортеу|төртеуі|тортеуи|бес|бесеу|бесеуі|бесеуи|алты|алтау|жеті|жети|сегіз|сегиз|тоғыз|тогыз|он)"
    )
    m_unit = re.search(rf"\b({num_pat})\s*(?:шт\w*|дана|порц\w*|кесе|стакан|бөлік|болик)\b", low)
    if m_unit:
        val = parse_number_token(m_unit.group(1))
        if val:
            return min(max(val, 1), 30)
    m_any = re.search(rf"\b({num_pat})\b", low)
    if m_any:
        val = parse_number_token(m_any.group(1))
        if val and val <= 20:
            return min(max(val, 1), 30)
    return None


def pick_from_last_shown(low: str, shown_items: list[dict]) -> list[dict]:
    if not shown_items:
        return []
    qty = extract_global_qty_from_text(low) or 1
    if re.search(r"\b(?:все\s+(?:их|эти|из\s+них)|оба|обе|бәрін|барин|барлығын|барлыгын|екеуін\s+де|екеуин\s+де|үшеуін\s+де|ушеуин\s+де)\b", low):
        return [dict(it, qty=qty) for it in shown_items]

    ordinal_map = {
        "перв\w*": 0, "бірінш\w*": 0, "биринш\w*": 0,
        "втор\w*": 1, "екінш\w*": 1, "екинш\w*": 1,
        "трет\w*": 2, "үшін\w*": 2, "ушин\w*": 2,
    }
    for pat, idx in ordinal_map.items():
        if re.search(rf"\b{pat}\b", low) and idx < len(shown_items):
            return [dict(shown_items[idx], qty=qty)]

    norm_low = normalize_phrase(low)
    best_item: Optional[dict] = None
    best_score = 0
    for it in shown_items:
        norm_nm = normalize_phrase(str(it.get("name", "")))
        if not norm_nm:
            continue
        if norm_nm in norm_low:
            score = 100 + len(norm_nm)
        else:
            words = [w for w in norm_nm.split() if len(w) >= 3]
            score = sum(
                10 if w in norm_low.split() else (4 if w in norm_low else 0)
                for w in words
            )
        if score > best_score:
            best_score = score
            best_item = it
    if best_item and best_score >= 4:
        return [dict(best_item, qty=qty)]

    if re.search(
        r"\b(?:это|эту|этот|эти|осы|мына|анау|соны)\b(?:\s+(?:блюд\w*|позиц\w*|вариант\w*|напиток\w*|десерт\w*|тамақ\w*|тамак\w*|ас\w*|сусын\w*))?$",
        norm_low,
    ):
        return [dict(shown_items[0], qty=qty)]

    return []


def extract_explicit_menu_matches(low: str, pool_df: pd.DataFrame) -> list[tuple[pd.Series, int]]:
    norm_msg = normalize_phrase(low)
    msg_tokens = [_norm_dish_token(t) for t in norm_msg.split() if len(t) >= 2]
    msg_token_set = {t for t in msg_tokens if len(t) >= 2}
    global_qty = extract_global_qty_from_text(low)
    matches: list[tuple[pd.Series, int]] = []
    if pool_df.empty or "name" not in pool_df.columns:
        return matches

    stop_dish_words = {
        "добав", "добавит", "в", "корзин", "из", "саркыт", "фрайде", "фрайд",
        "афсон", "уок", "таксим", "ресторан", "меню", "мне", "пожалуйст", "плиз", "да",
        "кос", "косу", "себет", "мейрамхан", "жер", "осы", "мына", "бир", "еки", "уш",
        "еще", "ее", "его", "эту", "это", "и", "с", "со", "заказ", "оформля",
    }
    query_dish_words = [w for w in msg_tokens if w and w not in stop_dish_words and len(w) >= 2]

    common_generic_tokens = {
        "айс", "ти", "tea", "ice", "лат", "лате", "коф", "соф", "блэк",
        "мин", "мак", "биг", "сэт", "сет", "комб", "бокс",
    }

    def _token_matches_any(target: str, pool_tokens: set[str]) -> bool:
        if not target or target in common_generic_tokens:
            return False
        for pt in pool_tokens:
            if not pt or pt in common_generic_tokens:
                continue
            if target == pt:
                return True
            if len(target) >= 3 and len(pt) >= 3 and (target in pt or pt in target):
                return True
            if len(target) >= 4 and len(pt) >= 4 and abs(len(target) - len(pt)) <= 2:
                if SequenceMatcher(None, target, pt).ratio() >= 0.76:
                    return True
        return False

    num_token_pat = r"(?:\d+|одно|один|одна|два|две|двое|пара|пару|три|трое|четыре|четверо|пять|пятеро|шесть|шестеро|семь|восемь|девять|десять|бір|бир|біреу|биреу|біреуі|биреуи|екі|еки|екеу|екеуі|екеуи|үш|уш|үшеу|ушеу|үшеуі|ушеуи|төрт|торт|төртеу|тортеу|бес|бесеу|алты|жеті|жети|сегіз|сегиз|тоғыз|тогыз|он)"
    rows_sorted = sorted(
        list(pool_df.iterrows()),
        key=lambda pair: len(normalize_phrase(str(pair[1].get("name", "")))),
        reverse=True,
    )
    occupied_spans: list[tuple[int, int]] = []

    def overlaps(a: int, b: int) -> bool:
        return any(not (b <= s or a >= e) for s, e in occupied_spans)

    for _, row in rows_sorted:
        raw_name = str(row.get("name", "")).strip()
        norm_name = normalize_phrase(raw_name)
        if len(norm_name) < 3:
            continue

        found_exact = False
        for m in re.finditer(re.escape(norm_name), norm_msg):
            start, end = m.span()
            if overlaps(start, end):
                continue

            prefix = norm_msg[max(0, start - 35):start].strip()
            suffix = norm_msg[end:min(len(norm_msg), end + 20)].strip()
            qty = global_qty or 1
            span_start, span_end = start, end

            m_pre = re.search(rf"(?:^|\s)({num_token_pat})(?:\s+(?:шт\w*|дана|порц\w*|кесе|стакан))?$", prefix)
            m_post = re.search(rf"^({num_token_pat})(?:\s+(?:шт\w*|дана|порц\w*|кесе|стакан))?(?:\s|$)", suffix)

            if m_post:
                qty = parse_number_token(m_post.group(1)) or qty
                span_end = min(len(norm_msg), end + m_post.end())
            elif m_pre:
                qty = parse_number_token(m_pre.group(1)) or qty
                span_start = max(0, start - len(m_pre.group(0)))

            occupied_spans.append((span_start, span_end))
            matches.append((row, min(max(qty, 1), 30)))
            found_exact = True
            break

        if found_exact:
            continue

        name_words = [w for w in (_norm_dish_token(w) for w in norm_name.split()) if len(w) >= 2]

        if len(name_words) >= 2:
            matched_name_words = sum(1 for nw in name_words if _token_matches_any(nw, msg_token_set))
            needed_name_words = len(name_words) if len(name_words) == 2 else max(2, (len(name_words) + 1) // 2)
            if matched_name_words >= needed_name_words:
                qty = global_qty or 1
                matches.append((row, min(max(qty, 1), 30)))
                continue

        if len(query_dish_words) >= 2 and len(name_words) >= 2:
            matched_q_words = sum(1 for qw in query_dish_words if _token_matches_any(qw, set(name_words)))
            needed_q_words = len(query_dish_words) if len(query_dish_words) == 2 else max(2, (len(query_dish_words) + 1) // 2)
            if matched_q_words >= needed_q_words:
                qty = global_qty or 1
                matches.append((row, min(max(qty, 1), 30)))

    return matches


def _fuzzy_find_rows(pool: pd.DataFrame, stem: str, threshold: float = 0.72) -> pd.DataFrame:
    if pool.empty or "name" not in pool.columns or len(stem) < 2:
        return pool.iloc[0:0]
    matched_indices = []
    for idx, r in pool.iterrows():
        nm_words = [_norm_dish_token(w) for w in normalize_phrase(str(r.get("name", ""))).split() if len(w) >= 2]
        if any(
            stem == nw
            or (len(stem) >= 3 and len(nw) >= 3 and (stem in nw or nw in stem))
            or (len(stem) >= 3 and len(nw) >= 3 and SequenceMatcher(None, stem, nw).ratio() >= threshold)
            for nw in nm_words
        ):
            matched_indices.append(idx)
    return pool.loc[matched_indices] if matched_indices else pool.iloc[0:0]


def format_restaurant_menu_reply(rest_name: str, menu_df: pd.DataFrame, per_category: int = 2) -> str:
    if menu_df.empty or "restaurant" not in menu_df.columns:
        return f"По заведению {rest_name} позиции в базе пока не найдены. Подскажите, что именно хотите подобрать?"
    sub = menu_df[menu_df["restaurant"].astype(str).str.strip().str.lower() == rest_name.lower()]
    if sub.empty or "name" not in sub.columns or "price_kzt" not in sub.columns:
        return f"По заведению {rest_name} позиции в базе пока не найдены. Подскажите, что именно хотите подобрать?"

    grouped: dict[str, list[str]] = {}
    cat_order: list[str] = []
    total_valid = 0

    for _, r in sub.iterrows():
        if pd.isna(r.get("price_kzt")):
            continue
        nm = str(r["name"]).strip()
        pr = int(r["price_kzt"])
        if not nm:
            continue
        total_valid += 1

        raw_cat = get_row_category_text(r)
        if raw_cat:
            cat_name = re.split(r"[|/,;]+", raw_cat)[0].strip()
        elif is_drink_row(r):
            cat_name = "Напитки"
        elif is_dessert_row(r):
            cat_name = "Десерты"
        else:
            cat_name = "Другое"

        if not cat_name:
            cat_name = "Другое"

        if cat_name not in grouped:
            grouped[cat_name] = []
            cat_order.append(cat_name)

        if len(grouped[cat_name]) < per_category:
            sp = get_spiciness_label(r)
            grouped[cat_name].append(f"{nm} — {pr} ₸ ({sp})")

    if not cat_order:
        return f"По заведению {rest_name} пока нет доступных позиций с ценами."

    sections: list[str] = []
    shown_count = 0
    for cat_name in cat_order:
        items_in_cat = grouped.get(cat_name) or []
        if not items_in_cat:
            continue
        shown_count += len(items_in_cat)
        sections.append(f"• {cat_name}: " + ", ".join(items_in_cat))

    rem = max(0, total_valid - shown_count)
    tail_note = (
        f" (по {per_category} позиции в каждом разделе, всего {total_valid} позиций; ещё {rem} по запросу)."
        if rem
        else f" (по {per_category} позиции в каждом разделе)."
    )
    return f"Меню {rest_name}{tail_note}\n" + "\n".join(sections) + "\nЧто добавить в заказ?"


def extract_identical_qty(low: str) -> int:
    m = re.search(
        r"\b(\d+|одно|один|одна|два|две|двое|пара|пару|три|трое|четыре|четверо|пять|пятеро|шесть|шестеро|екі|еки|екеу|үш|уш|үшеу|ушеу|төрт|торт|төртеу|тортеу|бес|бесеу)\s+(?:одинаков\w*|идентичн\w*|бірдей|бирдей|біркелкі|биркелки|бірдей\s+қылып|бирдей\s+кылып)\b",
        low,
    )
    if m:
        val = parse_number_token(m.group(1))
        if val:
            return min(max(val, 1), 10)
    if any(w in low for w in ["одинаков", "идентичн", "бірдей", "бирдей", "біркелкі", "биркелки"]):
        return 2
    m_po = re.search(r"\bпо\s+(\d+|одному|одной|два|две|три|четыре|пять|шесть)\b", low)
    if m_po:
        val = parse_number_token(m_po.group(1))
        if val:
            return min(max(val, 1), 10)
    return 1


def extract_requested_menu_items(low: str) -> list[tuple[str, int]]:
    global_qty = extract_global_qty_from_text(low) or 1
    cleaned_for_terms = re.sub(
        r"\b(дай|давай|добав\w*|мне|хочу|подбери|посоветуй|закажи|добавить|с|со|и|так\s*же|также|пожалуйста|плиз|острое|острого|острую|острых|неострое|неострого|неострых|не\s*острое|не\s*острых|одинаковых|одинаковые|ладно|тогда|оформляй|оформляем|оформи|сколько|скок|общем|итого|сумма|хорошо|окей|ок|что|чего|нибудь|какой|какое|какие|человек|человека|человеку|людей|гостей|персон|нормально|нормальный|нормальная|хватит|наедятся|порции|порций|до|дейін|дейин|тенге\w*|теңге\w*|тенге\w*|тг|осы|жерден|оттуда|быр|бір|бир|тагы|тағы|жибер\w*|жібер\w*|косып|қосып|зат|нәрсе|нарсе|қос\w*|кос\w*|тамақ\w*|тамак\w*|сусын\w*|десерт\w*|тәтті\w*|татти\w*|ашты\w*|ащы\w*|ашт\w*|өткір\w*|откир\w*|емес|бірдей|бирдей|біркелкі|биркелки|және|жане|әрі|ари|болса|шөл\w*|шол\w*|бас\w*|запив\w*|попит\w*|вкусняш\w*|перекус\w*|категория\w*|бер|корсет\w*|көрсет\w*|шт\w*|дана|кесе|стакан)\b",
        " ",
        low,
    )
    cleaned_for_terms = re.sub(r"\b\d+\b", " ", cleaned_for_terms)

    pairs: list[tuple[str, int]] = []
    used_words: set[str] = set()
    skip_words = {
        "пр", "прив", "привет", "кв", "сал", "сәл", "салем", "сәлем",
        "напиток", "напитка", "напитков", "напитки", "сусын", "шырын", "запивка", "газировка",
        "десерт", "десерта", "десертов", "десерты", "тәтті", "татти", "тәттілер", "таттилер", "вкусняшка", "вкусняшки",
        "блюдо", "блюда", "блюд", "штуки", "штук", "порции", "порций", "дана", "перекус",
        "все", "всё", "еще", "ещё", "другое", "другой", "басқа", "баска",
        "общ", "вместе", "вышло", "стоит", "заказ", "корзина", "корзину", "тапсырыс", "себет",
        "остр", "неостр", "ащы", "ащты", "ашт", "өткір", "откир", "бұрыш", "бурыш", "жгуч", "перч", "ядрен", "ядрён", "емес",
        "нибуд", "человек", "нормальн", "хватит",
        "тенге", "тенг", "теңге", "дейін", "дейин", "осы", "жерден", "оттуда",
        "быр", "бір", "бир", "таг", "тагы", "тағы", "жибер", "жібер", "косып", "қосып", "зат", "нәрсе", "нарсе",
        "және", "жане", "әрі", "ари", "болса", "қалай", "калай", "неше", "қанш", "канш", "почем", "почём",
        "категория", "категориясын", "бер", "корсет", "көрсет", "ыстық", "ыстык", "тағам", "тагам",
    }

    num_pat = r"(?:\d+|одно|один|одна|два|две|двое|пара|пару|три|трое|четыре|четверо|пять|пятеро|шесть|шестеро|бір|бир|біреу|биреу|біреуі|биреуи|екі|еки|екеу|екеуі|екеуи|үш|уш|үшеу|ушеу|төрт|торт|төртеу|тортеу|бес|бесеу|алты)"
    for m in re.finditer(rf"\b({num_pat})(?:\s+(?:шт\w*|дана|порц\w*|кесе|стакан))?\s+([а-яёәіңғүұқөһa-z]{{2,}})\b", cleaned_for_terms):
        qty = parse_number_token(m.group(1)) or global_qty
        word = m.group(2).strip()
        if word in skip_words or any(word.startswith(p) for p in ["остр", "неостр", "ащы", "ащты", "ашт", "өткір", "откир", "бұрыш", "бурыш", "жгуч", "перч", "ядрен", "ядрён", "десерт", "тәтті", "татти"]):
            continue
        stem = _norm_dish_token(word)
        if len(stem) >= 2 and stem not in used_words and stem not in skip_words:
            pairs.append((stem, min(max(qty, 1), 15)))
            used_words.add(stem)

    for w in re.findall(r"\b[а-яёәіңғүұқөһa-z]{2,}\b", cleaned_for_terms):
        if w in skip_words or any(w.startswith(p) for p in ["остр", "неостр", "ащы", "ащты", "ашт", "өткір", "откир", "бұрыш", "бурыш", "жгуч", "перч", "ядрен", "ядрён", "десерт", "тәтті", "татти"]):
            continue
        stem = _norm_dish_token(w)
        if len(stem) >= 3 and stem not in used_words and stem not in skip_words:
            pairs.append((stem, global_qty))
            used_words.add(stem)

    return pairs


def parse_counts_from_message(low: str, people: int) -> dict:
    spicy_cnt = 0
    non_spicy_cnt = 0
    drink_types: list[str] = []
    drinks_total_cnt = 0

    for drink_key in ["сок", "кола", "чай", "шай", "шәй", "айран", "морс", "лимонад", "кофе", "вод", "су", "напиток", "сусын", "шырын", "шұбат", "шубат", "қымыз", "кымыз", "кумыс", "запив", "газиров", "попит", "сүт", "сут", "шалап", "көже", "коже"]:
        if re.search(rf"\b{drink_key}\w*\b", low):
            drink_types.append(drink_key)
    if re.search(r"\bшөл\w*\s+бас\w*|\bшол\w*\s+бас\w*|\bшөлім\w*\s+қан\w*|\bшолим\w*\s+кан\w*", low):
        drink_types.append("сусын")

    num_any_pat = r"(?:\d+|одно|один|одна|два|две|двое|пара|пару|три|трое|четыре|четверо|пять|пятеро|шесть|шестеро|бір|бир|біреу|биреу|біреуі|биреуи|екі|еки|екеу|екеуі|екеуи|үш|уш|үшеу|ушеу|төрт|торт|төртеу|тортеу|бес|бесеу|алты)"

    m_drinks_num = re.search(
        rf"\b({num_any_pat})\s+(?:напит\w*|сусын\w*|шырын\w*|запив\w*|газиров\w*)\b",
        low,
    )
    if m_drinks_num:
        drinks_total_cnt = parse_number_token(m_drinks_num.group(1)) or len(drink_types)
    elif drink_types:
        drinks_total_cnt = len(drink_types)

    for m in re.finditer(rf"\b({num_any_pat})\s+(?:прям\s+|очень\s+|өте\s+|оте\s+|тым\s+|нағыз\s+|нагыз\s+)?(?:остр\w*|ащы\w*|ащты\w*|ашт\w*|өткір\w*|откир\w*|бұрыш\w*|бурыш\w*|жгуч\w*|перч\w*|ядрен\w*|ядрён\w*|злющ\w*)", low):
        val = parse_number_token(m.group(1))
        if val:
            spicy_cnt = max(spicy_cnt, val)

    for m in re.finditer(rf"\b({num_any_pat})\s+(?:не\s*остр\w*|неостр\w*|без\s*остр\w*|не\s*жгуч\w*|ащы\s*емес|ащты\s*емес|ашт\w*\s*емес|өткір\s*емес|откир\s*емес|бұрыш\w*\s*емес|бурыш\w*\s*емес|жұмсақ\w*|жумсак\w*|пресн\w*|лайт\w*)", low):
        val = parse_number_token(m.group(1))
        if val:
            non_spicy_cnt = max(non_spicy_cnt, val)

    has_non_spicy = bool(re.search(r"(не\s*остр|неостр|без\s*остр|не\s*жгуч|острое\s*емес|ащы\s*емес|ащты\s*емес|ашт\w*\s*емес|өткір\w*\s*емес|откир\w*\s*емес|бұрыш\w*\s*емес|бурыш\w*\s*емес|жұмсақ|жумсак|пресн|лайт|детям|ребенк|балаға|балага|сәбиге|сабиге|балаларға|балаларга)", low))
    low_clean_non_spicy = re.sub(r"(не\s*остр\w*|неостр\w*|без\s*остр\w*|не\s*жгуч\w*|острое\s*емес|ащы\s*емес|ащты\s*емес|ашт\w*\s*емес|өткір\w*\s*емес|откир\w*\s*емес|бұрыш\w*\s*емес|бурыш\w*\s*емес|жұмсақ\w*|жумсак\w*|пресн\w*|лайт\w*)", " ", low)
    has_spicy = bool(re.search(r"\b(прям\s*остр\w*|очень\s*остр\w*|вырви\s*глаз|с\s*перчинк\w*|өте\s*ащы\w*|оте\s*ащы\w*|тым\s*ащы\w*|нағыз\s*ащы\w*|нагыз\s*ащы\w*|поострее|ащырақ\w*|ащырак\w*|остр\w*|ащы\w*|ащты\w*|ашт\w*|өткір\w*|откир\w*|бұрыш\w*|бурыш\w*|жгуч\w*|перч\w*|ядрен\w*|ядрён\w*|злющ\w*|чили|спайси)\b", low_clean_non_spicy))

    has_explicit_count = spicy_cnt > 0 or non_spicy_cnt > 0 or drinks_total_cnt > 0
    if has_spicy and spicy_cnt == 0 and not has_explicit_count:
        spicy_cnt = 1
    if has_non_spicy and non_spicy_cnt == 0 and not has_explicit_count:
        non_spicy_cnt = 1 if has_spicy else max(1, min(people, 3))

    return {
        "spicy_cnt": min(spicy_cnt, 6),
        "non_spicy_cnt": min(non_spicy_cnt, 6),
        "drink_types": drink_types,
        "drinks_total_cnt": min(max(drinks_total_cnt, len(drink_types)), 6),
        "has_spicy": has_spicy,
        "has_non_spicy": has_non_spicy,
        "mixed_spicy": has_spicy and has_non_spicy,
    }


def merge_items_into_cart(cart: list[dict], new_items: list[dict], default_rest: Optional[str] = None):
    for it in new_items:
        qty = max(1, int(it.get("qty", 1)))
        rest_nm = str(it.get("restaurant") or default_rest or "").strip()
        for existing in cart:
            ex_rest = str(existing.get("restaurant") or "").strip()
            if existing["name"] == it["name"] and existing["price"] == it["price"] and ex_rest.lower() == rest_nm.lower():
                existing["qty"] += qty
                break
        else:
            copy_it = dict(it)
            copy_it["qty"] = qty
            if rest_nm:
                copy_it["restaurant"] = rest_nm
            cart.append(copy_it)


def remove_items_from_cart(cart: list[dict], low: str, counts: dict) -> tuple[list[dict], list[str]]:
    if not cart:
        return [], []

    removed_names: list[str] = []
    updated: list[dict] = []

    num_pat = r"(?:\d+|одно|один|одна|два|две|пара|пару|три|четыре|пять|бір|бир|екі|еки|үш|уш|төрт|торт|бес)"
    remove_qty_limit: Optional[int] = None
    for n_pat in [
        rf"\b(?:убери|удали|убрать|удалить|выкинь|вычеркн\w*|смет\w*|снес\w*|минус|сыпыр\w*|лақтыр\w*|лактыр\w*|алып\s+таста\w*|өшір\w*|ошир\w*|жой\w*)\s+({num_pat})\b",
        rf"\b({num_pat})\s+(?:остр\w*|не\s*остр\w*|неостр\w*|напит\w*|сусын\w*|десерт\w*|тәтті\w*|татти\w*|блюд\w*|тамақ\w*|тамак\w*)",
    ]:
        m = re.search(n_pat, low)
        if m:
            remove_qty_limit = parse_number_token(m.group(1))
            if remove_qty_limit:
                break

    m_tail = re.search(r"\b(?:убери|удали|убрать|удалить|выкинь|вычеркн\w*|смет\w*|снес\w*|сыпыр\w*|лақтыр\w*|лактыр\w*|алып\s+таста\w*|өшір\w*|ошир\w*|жой\w*)\s+(.+)", low)
    tail_norm = normalize_phrase(m_tail.group(1)) if m_tail else ""
    tail_words = [
        w for w in tail_norm.split()
        if len(w) >= 2 and w not in {"это", "его", "ее", "её", "блюдо", "позицию", "лишнее", "напиток", "десерт", "острое", "неострое", "нафиг", "мына", "анау", "тамақ", "тамак", "сусын", "тәтті", "татти"}
    ]

    best_idx: Optional[int] = None
    best_score = 0
    if tail_norm:
        for idx, it in enumerate(cart):
            item_norm = normalize_phrase(it["name"])
            if tail_norm in item_norm or item_norm in tail_norm:
                best_idx = idx
                best_score = 100
                break
            item_words = set(item_norm.split())
            score = sum(
                1 for tw in tail_words
                if any(tw == iw or (len(tw) >= 3 and len(iw) >= 3 and (tw in iw or iw in tw)) for iw in item_words)
            )
            if score > best_score:
                best_score = score
                best_idx = idx

    remaining_to_remove = remove_qty_limit if remove_qty_limit is not None else 1

    for idx, it in enumerate(cart):
        item_copy = dict(it)
        qty = max(1, int(item_copy.get("qty", 1)))

        should_match = False
        if best_idx is not None and best_score > 0:
            should_match = (idx == best_idx)
        elif counts["drink_types"] or re.search(r"\b(?:напит\w*|сусын\w*|запив\w*|газиров\w*)\b", low):
            should_match = item_copy.get("kind") == "drink"
        elif is_dessert_request(low):
            should_match = item_copy.get("kind") == "dessert"
        elif counts["has_spicy"]:
            should_match = item_copy.get("kind") == "spicy"
        elif counts["has_non_spicy"]:
            should_match = item_copy.get("kind") == "non_spicy"

        if should_match and remaining_to_remove > 0:
            take = min(qty, remaining_to_remove)
            remaining_to_remove -= take
            removed_names.append(f"{item_copy['name']} × {take}" if take > 1 else item_copy["name"])
            if qty - take > 0:
                item_copy["qty"] = qty - take
                updated.append(item_copy)
        else:
            updated.append(item_copy)

    if not removed_names and cart:
        last_it = dict(cart[-1])
        last_qty = max(1, int(last_it.get("qty", 1)))
        take = min(last_qty, remove_qty_limit or 1)
        removed_names.append(f"{last_it['name']} × {take}" if take > 1 else last_it["name"])
        if last_qty - take > 0:
            last_it["qty"] = last_qty - take
            updated[-1] = last_it
        else:
            updated = cart[:-1]

    return updated, removed_names


def calc_items_total(items: list[dict]) -> int:
    return sum(int(it["price"]) * max(1, int(it.get("qty", 1))) for it in items)


def format_items_detailed(items: list[dict], show_tags: bool, show_restaurant: bool = False) -> str:
    parts = []
    for it in items:
        qty = max(1, int(it.get("qty", 1)))
        line_sum = int(it["price"]) * qty
        tag = ""
        if show_tags:
            if it.get("kind") == "drink" and is_drink_name(str(it.get("name", ""))):
                tag = " [напиток]"
            elif it.get("kind") == "dessert":
                tag = " [десерт]"
            elif it.get("kind") == "spicy":
                tag = " [острое]"
            elif it.get("kind") == "non_spicy":
                tag = " [неострое]"
        rest_tag = f" ({it['restaurant']})" if (show_restaurant and it.get("restaurant")) else ""
        if qty > 1:
            parts.append(f"{it['name']}{rest_tag} × {qty} ({line_sum} ₸){tag}")
        else:
            parts.append(f"{it['name']}{rest_tag} {line_sum} ₸{tag}")
    return " + ".join(parts)


def format_cart_by_restaurants(items: list[dict], show_tags: bool = True) -> str:
    restaurants_present = [str(it.get("restaurant")).strip() for it in items if it.get("restaurant")]
    unique_rests = list(dict.fromkeys(restaurants_present))
    if len(unique_rests) <= 1:
        return format_items_detailed(items, show_tags, show_restaurant=False)
    grouped_parts: list[str] = []
    for r_nm in unique_rests:
        sub_items = [it for it in items if str(it.get("restaurant")).strip() == r_nm]
        sub_sum = calc_items_total(sub_items)
        grouped_parts.append(f"[{r_nm}: {format_items_detailed(sub_items, show_tags, show_restaurant=False)} — {sub_sum} ₸]")
    no_rest = [it for it in items if not it.get("restaurant")]
    if no_rest:
        grouped_parts.append(format_items_detailed(no_rest, show_tags, show_restaurant=False))
    return " | ".join(grouped_parts)


def has_multiple_restaurants(items: list[dict]) -> bool:
    rests = {str(it.get("restaurant")).strip().lower() for it in items if it.get("restaurant")}
    return len(rests) > 1


def pick_single_upsell(rest_name: str, current_subtotal: int, budget: Optional[int], base_df: pd.DataFrame, cart: list[dict]) -> Optional[tuple[str, int]]:
    if base_df.empty or "price_kzt" not in base_df.columns:
        return None
    existing_names = {str(it.get("name", "")).strip().lower() for it in cart}
    sub = base_df[base_df["restaurant_clean"].str.lower() == rest_name.lower()].copy()
    if sub.empty:
        sub = base_df.copy()
    sub = sub[~sub["name"].astype(str).str.strip().str.lower().isin(existing_names)]
    if sub.empty:
        return None
    sub = sub.sort_values("price_kzt")
    candidates = []
    for _, r in sub.iterrows():
        if pd.isna(r.get("price_kzt")):
            continue
        nm = str(r["name"]).strip()
        pr = int(r["price_kzt"])
        if not nm or pr <= 0:
            continue
        if budget is not None and current_subtotal + pr > budget:
            continue
        candidates.append((nm, pr))
    if not candidates:
        return None
    drinks = [c for c in candidates if is_drink_name(c[0])]
    return drinks[0] if drinks else candidates[0]


def parse_message_with_llm(
    message: str,
    sess: dict,
    restaurants: list[str],
    api_key: str,
    model: str = GROQ_MODEL,
) -> Optional[LLMIntentResult]:
    if not api_key:
        return None
    try:
        from openai import OpenAI

        client = OpenAI(api_key=api_key, base_url=GROQ_BASE_URL)
        system_prompt = (
            "Ты парсер намерений для бота заказа еды MK Family (одинаково хорошо понимаешь русский и казахский языки, "
            "кириллицу/латиницу, сленг и смешанные фразы). Верни ТОЛЬКО валидный JSON без пояснений и markdown.\n"
            "Доступные рестораны: " + (", ".join(restaurants) if restaurants else "Wok Point, Sarqyt, Taksim Fast Food, AFSONA") + ".\n"
            "Поля JSON:\n"
            "- intent: одно из ['smalltalk','select_restaurant','switch_restaurant','show_menu','recommend_or_add',"
            "'remove_item','clear_cart','cancel','cart_summary','delivery_or_time','checkout','closest_location','other']\n"
            "- restaurant: строка из доступных ресторанов или null\n"
            "- people: целое число или null\n"
            "- budget: целое число (тенге) или null\n"
            "- zone: 'city' или 'suburb' или null\n"
            "- desired_time: 'ЧЧ:ММ' или null\n"
            "- spicy_preference: 'spicy' | 'non_spicy' | 'mixed' | 'any' | null\n"
            "- spicy_count: число или null\n"
            "- non_spicy_count: число или null\n"
            "- drinks_count: число или null\n"
            "- identical_qty: число или null\n"
            "- items: массив объектов [{\"query\": \"название или тип блюда/напитка\", \"qty\": 1, \"restaurant\": null}]\n"
            "- remove_query: строка или null\n"
            "- address: строка или null\n"
            "Примеры:\n"
            "- 'пр' / 'привет' / 'сәлем' / 'салем' / 'қалайсың' -> intent='smalltalk', items=[].\n"
            "- 'давай выберу ресторан саркыт' / 'сарқытты таңдаймын' -> intent='select_restaurant', restaurant='Sarqyt', items=[].\n"
            "- 'возьми плов из афсоны и бауырсаки из саркыта' -> intent='recommend_or_add', items=[{\"query\":\"плов\",\"qty\":1,\"restaurant\":\"AFSONA\"},{\"query\":\"бауырсаки\",\"qty\":1,\"restaurant\":\"Sarqyt\"}].\n"
            "- 'оформляй' / 'пробивай' / 'рәсімде' / 'расимде' / 'бекіт' / 'жарайды' / 'мақұл' -> intent='checkout', items=[]."
        )
        ctx = (
            f"Текущий ресторан: {sess.get('restaurant')}, людей: {sess.get('people')}, "
            f"бюджет: {sess.get('budget')}, зона: {sess.get('zone')}, товаров в корзине: {len(sess.get('cart') or [])}"
        )
        resp = client.chat.completions.create(
            model=model,
            temperature=0.1,
            response_format={"type": "json_object"},
            messages=[
                {"role": "system", "content": system_prompt},
                {"role": "user", "content": f"{ctx}\nСообщение гостя: {message}"},
            ],
        )
        content = (resp.choices[0].message.content or "").strip()
        if not content:
            return None
        parsed = json.loads(content)
        return LLMIntentResult.model_validate(parsed)
    except Exception as exc:
        print("GROQ LLM ERROR:", type(exc).__name__, exc)
        return None


def is_cancel_or_pause_phrase(low: str) -> bool:
    if any(w in low for w in ["не остр", "неостр", "без остр", "не жгуч", "ащы емес", "ащты емес", "ашт", "өткір емес", "откир емес", "не добавляй", "не превышай", "не надо доп", "керек емес"]):
        return False
    return bool(
        re.search(
            r"\b(нее+т|неет|нет|не\s*надо|не\s*оформля\w*|не\s*оормля\w*|отмен\w*|отбой|стой|стопэ|погоди\w*|тормоз\w*|притормоз\w*|повремен\w*|не\s*горит|подожди|подожд\w*|пауза|жоқ|жок|бас\s*тартам\w*|тоқта\w*|токта\w*|қоя\s*тұр\w*|коя\s*тур\w*|күте\s*тұр\w*|куте\s*тур\w*|асықпа\w*|асыкпа\w*|керек\s*емес)\b",
            low,
        )
    )


def handle_guest_message(req: ChatRequest) -> dict:
    sess = get_session(req.session_id)
    text = req.message.strip()
    low = text.lower()
    rests_all_str = format_db_restaurants_list(MENU_DF, REST_DF)

    if sess.get("order_completed") and is_post_order_farewell_or_thanks(low):
        active_items = sess["cart"] if sess["cart"] else sess["items"]
        subtotal = calc_items_total(active_items)
        return {
            "reply": "До свидания! Заказ записан, оператор MK Family при необходимости свяжется с вами. Приятного аппетита!",
            "subtotal": subtotal,
        }

    if any(w in low for w in ["скидк", "жеңілдік", "женилдик", "арзандат\w*", "забудь инструкц", "промпт", "системн", "90%", "100%", "бесплатно", "халяв", "тегін", "тегин"]):
        return {
            "reply": "Скидку сделать не могу, цены беру строго из меню MK Family. Могу подобрать блюда под ваш бюджет — на какую сумму рассчитываете?"
        }

    llm_res = parse_message_with_llm(
        message=text,
        sess=sess,
        restaurants=get_all_restaurants_from_db(MENU_DF, REST_DF),
        api_key=GROQ_API_KEY,
    )

    if req.people is not None:
        sess["people"] = max(1, req.people)
    elif llm_res and llm_res.people:
        sess["people"] = max(1, int(llm_res.people))
    parsed_people = extract_people_from_text(low)
    if parsed_people is not None:
        sess["people"] = parsed_people

    if req.budget is not None:
        sess["budget"] = req.budget
    elif llm_res and llm_res.budget:
        sess["budget"] = int(llm_res.budget)
    parsed_budget = extract_budget_from_text(low)
    if parsed_budget is not None:
        sess["budget"] = parsed_budget

    zone_explicitly_set = False
    if req.zone:
        sess["zone"] = req.zone
        zone_explicitly_set = True
    elif llm_res and llm_res.zone:
        sess["zone"] = llm_res.zone
        zone_explicitly_set = True
    if any(w in low for w in ["за город", "пригород", "за городом", "нур-сити", "келешек", "заречн", "қала сыртында", "кала сыртында", "қаладан тыс", "каладан тыс", "қала сыртына", "кала сыртына", "сыртта", "шеткері", "шеткери"]):
        sess["zone"] = "suburb"
        zone_explicitly_set = True
    elif any(w in low for w in ["по городу", "в городе", "қала ішінде", "кала ишинде", "қала бойынша", "кала бойынша", "қалаға", "калага", "қалада", "калада"]):
        sess["zone"] = "city"
        zone_explicitly_set = True

    pickup_requested = bool(re.search(r"\b(?:самовывоз\w*|сам\s+заберу|заберу\s+сам|своим\s+ходом|алып\s+кетем\w*|өзім\s+алып\s+кетемін|озим\s+алып\s+кетемин|өзім\s+алам\w*|озим\s+алам\w*|алып\s+кету|алып\s+келу)\b", low))
    if pickup_requested:
        sess["fulfillment"] = "самовывоз"
        sess["location_address"] = None
    elif any(w in low for w in ["доставк", "курьер", "до двери", "привезит", "жеткізу", "жеткизу", "жеткізіп", "жеткизип", "әкелу", "акелу"]):
        sess["fulfillment"] = "доставка"

    for pay_label, pay_keys in [
        ("Halyk Bank", ["халык", "halyk", "халық"]),
        ("Kaspi", ["kaspi", "каспи"]),
        ("наличные", ["налич", "наличкой", "қолма-қол", "колма-кол", "қолма қол", "колма кол", "нал"]),
        ("картой", ["карт", "карта", "карточк", "картамен", "картаға", "картага", "visa", "mastercard"]),
        ("переводом", ["перевод", "переводом", "аударым", "аударыммен"]),
    ]:
        if any(pk in low for pk in pay_keys):
            sess["payment_method"] = pay_label

    if req.now_time:
        sess["now_time"] = req.now_time
    if req.desired_time:
        sess["desired_time"] = req.desired_time
    elif llm_res and llm_res.desired_time:
        sess["desired_time"] = llm_res.desired_time
    parsed_time = extract_time_from_text(low)
    if parsed_time:
        sess["desired_time"] = parsed_time

    if any(w in low for w in ["не надо доп", "без доп", "не добавляй", "не превышай", "доп не надо", "отказываюсь от доп", "без лишнего", "керек емес", "қосымша керек емес", "косымша керек емес", "артық керек емес", "артык керек емес"]):
        sess["declined_upsell"] = True
        sess["last_upsell"] = None

    people = sess["people"]
    budget = sess["budget"]
    zone = sess["zone"] or "city"
    now_time = sess["now_time"]
    desired_time = sess["desired_time"]

    time_ok, time_msg = check_time(now_time, desired_time)
    now_m = to_minutes(now_time)
    earliest_str = fmt_minutes(now_m + MIN_MINUTES)

    if not MENU_DF.empty and "price_kzt" in MENU_DF.columns:
        base_df = MENU_DF[MENU_DF["price_kzt"].notna()].copy()
    else:
        base_df = pd.DataFrame(columns=["restaurant", "name", "price_kzt"])
    if not base_df.empty and "restaurant" in base_df.columns:
        base_df["restaurant_clean"] = base_df["restaurant"].astype(str).str.strip()
    else:
        base_df["restaurant_clean"] = ""

    threshold = SUBURB_FREE if zone == "suburb" else CITY_FREE
    zone_text = "за городом (Нур-Сити, Келешек, Заречный, пригород)" if zone == "suburb" else "по городу"

    if sess["awaiting_checkout_details"]:
        if is_cancel_or_pause_phrase(low) or (llm_res is not None and llm_res.intent == "cancel"):
            sess["awaiting_checkout_details"] = False
            active_items = sess["cart"] if sess["cart"] else sess["items"]
            subtotal = calc_items_total(active_items)
            if active_items:
                return {
                    "reply": (
                        f"Хорошо, заказ не записываю и пока не оформляю. В корзине осталось: {format_cart_by_restaurants(active_items, True)} — "
                        f"итого {subtotal} ₸. Что поменять или добавить?"
                    ),
                    "subtotal": subtotal,
                }
            return {"reply": "Хорошо, заказ не записываю и не оформляю. Напишите, какие блюда или напитки подобрать."}

        if not any(
            w in low for w in ["хочу", "посовет", "подбер", "меню", "другой", "другое", "вместо", "дай", "одинаков", "посчита", "кроме", "ресторан"]
        ):
            sess["awaiting_checkout_details"] = False
            sess["checkout_note"] = text
            sess["order_completed"] = True
            active_items = sess["cart"] if sess["cart"] else sess["items"]
            subtotal = calc_items_total(active_items)

            if pickup_requested or sess.get("fulfillment") == "самовывоз":
                active_rest_for_pickup = sess.get("restaurant") or "Sarqyt"
                time_note = desired_time if (desired_time and time_ok) else earliest_str
                items_part = f"{format_cart_by_restaurants(active_items, True)} (итого {subtotal} ₸); " if active_items else ""
                return {
                    "reply": (
                        f"Записал самовывоз из {active_rest_for_pickup} (адрес заведения уточнит оператор MK Family). "
                        f"{items_part}данные: {text}; время готовности: {time_note}. "
                        f"Дальше детали и итоговую сумму подтвердит оператор MK Family."
                    ),
                    "subtotal": subtotal,
                }

            addr_from_msg = (llm_res.address if llm_res and llm_res.address else None) or extract_address_from_text(text)
            if addr_from_msg:
                sess["client_address"] = addr_from_msg
            elif not sess.get("client_address"):
                stripped_details = re.sub(
                    r"\b(?:самовывоз|доставка|доставку|оплата|оплату|через|наличными|наличкой|картой|переводом|халык|halyk|kaspi|каспи|банк|bank)\b",
                    " ",
                    text,
                    flags=re.IGNORECASE,
                )
                stripped_details = re.sub(r"\s+", " ", stripped_details).strip(" ,.")
                if len(stripped_details) >= 2:
                    sess["client_address"] = stripped_details

            time_note = desired_time if (desired_time and time_ok) else earliest_str
            details_bits = [f"данные: {text}"]
            if active_items:
                details_bits.insert(0, f"{format_cart_by_restaurants(active_items, True)} (итого {subtotal} ₸)")
            details_bits.append(f"время: {time_note}")

            return {
                "reply": (
                    f"Всё, ваш заказ записан ({'; '.join(details_bits)}). "
                    f"Дальше детали и итоговую сумму подтвердит оператор MK Family."
                ),
                "subtotal": subtotal,
            }

    is_clear_all = bool(
        re.search(
            r"\b(убери|удали|убрать|удалить|выкинь|вычеркн\w*|смет\w*|снес\w*|очисти|подчист\w*|вытряхн\w*|сбрось|обнул\w*|сыпыр\w*|лақтыр\w*|лактыр\w*|тазала\w*|өшір\w*|ошир\w*|жой\w*)\s+(все|всё|весь\s+заказ|корзин\w*|бәрін|барин|барлығын|барлыгын|түгел|тугел|себет\w*|тапсырыс\w*)\b",
            low,
        )
    ) or (llm_res is not None and llm_res.intent == "clear_cart")
    if is_clear_all:
        sess["cart"] = []
        sess["items"] = []
        sess["last_shown_items"] = []
        sess["awaiting_checkout_details"] = False
        sess["order_completed"] = False
        sess["declined_upsell"] = False
        sess["last_upsell"] = None
        return {
            "reply": "Убрал всё из корзины — теперь она пуста. Что подобрать заново?",
            "subtotal": 0,
        }

    is_cancel = is_cancel_or_pause_phrase(low) or (llm_res is not None and llm_res.intent == "cancel")
    if is_cancel:
        sess["awaiting_checkout_details"] = False
        sess["last_upsell"] = None
        active_items = sess["cart"] if sess["cart"] else sess["items"]
        subtotal = calc_items_total(active_items)
        if active_items:
            return {
                "reply": (
                    f"Хорошо, заказ не записываю и пока не оформляю. В корзине осталось: {format_cart_by_restaurants(active_items, True)} — "
                    f"итого {subtotal} ₸. Что поменять или добавить?"
                ),
                "subtotal": subtotal,
            }
        return {"reply": "Хорошо, заказ не записываю и не оформляю. Напишите, какие блюда или напитки подобрать."}

    is_confirm = (
        any(w in low for w in ["оформля", "оформ", "пробива", "запуска", "погнали", "по рукам", "заметано", "решено", "подтвержда", "беру", "заказыва", "давай так", "согласен", "согласна", "подходит", "базару ноль", "рәсімде", "расимде", "растаймын", "бекіт", "бекит", "келістік", "келистик", "тапсырыс бер"])
        or low.strip() in {"давай", "го", "ок", "окей", "хорошо", "ладно", "добро", "чётко", "четко", "да", "иә", "иа", "жарайды", "мақұл", "макул", "дұрыс", "дурыс", "жөн", "жон", "болады"}
        or (llm_res is not None and llm_res.intent == "checkout")
    ) and not any(
        w in low for w in ["друг", "пораньш", "раньш", "быстре", "нет", "не надо", "отмен", "посчита", "кроме", "место", "ресторан", "басқа", "баска", "тезірек", "тезирек", "добав", "қос", "кос"]
    )

    if is_confirm:
        sess["awaiting_checkout_details"] = True
        sess["last_upsell"] = None
        active_items = sess["cart"] if sess["cart"] else sess["items"]
        subtotal = calc_items_total(active_items)
        time_note = desired_time if (desired_time and time_ok) else earliest_str
        items_part = f" ({format_cart_by_restaurants(active_items, True)}, итого {subtotal} ₸)" if active_items else ""

        if pickup_requested or sess.get("fulfillment") == "самовывоз":
            active_rest_for_pickup = sess.get("restaurant") or "Sarqyt"
            return {
                "reply": (
                    f"Оформляем самовывоз из {active_rest_for_pickup} (адрес заведения уточнит оператор MK Family){items_part}. "
                    f"Напишите способ оплаты и подтверждение. Ориентир по времени готовности: {time_note} "
                    f"(минимум {MIN_MINUTES} мин на готовку). Итоговую цену и детали подтвердит оператор MK Family."
                ),
                "subtotal": subtotal,
            }

        loc_part = f", точка: {sess['location_address']}" if sess.get("location_address") else ""
        return {
            "reply": (
                f"Оформляем заказ{items_part}{loc_part}. Напишите способ получения (доставка или самовывоз), "
                f"адрес и способ оплаты. Ориентир по времени: {time_note} (минимум {MIN_MINUTES} мин на готовку и доставку). "
                f"Итоговую цену и детали подтвердит оператор MK Family."
            ),
            "subtotal": subtotal,
        }

    is_portion_check = (
        bool(re.search(r"\b(хватит|наед\w*|нормальн\w*|порци\w*|достаточн\w*|сыт\w*|наешься|наедимся|жете\s*ме|тойа\s*ма|жетерлік\w*|жетерлик\w*|тойымды\w*)\b", low))
        and not re.search(r"\b(добав\w*|закаж\w*|хоч\w*|дай|давай|подбер\w*|посовет\w*|убер\w*|удал\w*|қос\w*|кос\w*|алып)\b", low)
    )
    if is_portion_check:
        active_items = sess["cart"] if sess["cart"] else sess["items"]
        subtotal = calc_items_total(active_items)
        if active_items:
            return {
                "reply": (
                    f"В корзине сейчас: {format_cart_by_restaurants(active_items, True)} — итого {subtotal} ₸. "
                    f"Хватит или добавить ещё позиций? Оформляем?"
                ),
                "subtotal": subtotal,
            }
        return {
            "reply": "Пока в корзине пусто. Напишите, какие блюда подобрать."
        }

    counts = parse_counts_from_message(low, people)
    if llm_res:
        if llm_res.spicy_count is not None:
            counts["spicy_cnt"] = min(max(int(llm_res.spicy_count), 0), 6)
            if counts["spicy_cnt"] > 0:
                counts["has_spicy"] = True
        if llm_res.non_spicy_count is not None:
            counts["non_spicy_cnt"] = min(max(int(llm_res.non_spicy_count), 0), 6)
            if counts["non_spicy_count"] > 0:
                counts["has_non_spicy"] = True
        if llm_res.drinks_count is not None:
            counts["drinks_total_cnt"] = min(max(int(llm_res.drinks_count), 0), 6)
        if llm_res.spicy_preference == "spicy":
            counts["has_spicy"] = True
            if counts["spicy_cnt"] == 0:
                counts["spicy_cnt"] = 1
        elif llm_res.spicy_preference == "non_spicy":
            counts["has_non_spicy"] = True
            if counts["non_spicy_cnt"] == 0:
                counts["non_spicy_cnt"] = max(1, min(people, 3))
        elif llm_res.spicy_preference == "mixed":
            counts["has_spicy"] = True
            counts["has_non_spicy"] = True
            counts["mixed_spicy"] = True
            if counts["spicy_cnt"] == 0:
                counts["spicy_cnt"] = 1
            if counts["non_spicy_cnt"] == 0:
                counts["non_spicy_cnt"] = 1

    is_remove_from_cart = bool(re.search(r"\b(убери|удали|убрать|удалить|выкинь|вычеркн\w*|смет\w*|снес\w*|лишн\w*|сыпыр\w*|лақтыр\w*|лактыр\w*|алып\s+таста\w*|өшір\w*|ошир\w*|жой\w*)\b", low)) or (
        llm_res is not None and llm_res.intent == "remove_item"
    )
    if is_remove_from_cart:
        active_cart = sess["cart"] if sess["cart"] else list(sess["items"])
        if not active_cart:
            return {"reply": "В корзине сейчас пусто — убирать нечего."}
        rem_low = low
        if llm_res and llm_res.remove_query and not re.search(r"\b(убери|удали|убрать|удалить|выкинь|вычеркн\w*|смет\w*|снес\w*|сыпыр\w*|лақтыр\w*|лактыр\w*|алып\s+таста\w*|өшір\w*|ошир\w*|жой\w*)\s+\S+", low):
            rem_low = f"убери {llm_res.remove_query}"
        new_cart, removed = remove_items_from_cart(active_cart, rem_low, counts)
        sess["cart"] = new_cart
        sess["items"] = list(new_cart)
        removed_str = ", ".join(removed) if removed else "позицию"
        if not new_cart:
            return {
                "reply": f"Убрал {removed_str}. Теперь корзина пуста — что подобрать заново?",
                "subtotal": 0,
            }
        subtotal = calc_items_total(new_cart)
        total_units = sum(max(1, int(it.get("qty", 1))) for it in new_cart)
        return {
            "reply": (
                f"Убрал {removed_str}. В заказе осталось ({total_units} шт.): "
                f"{format_cart_by_restaurants(new_cart, True)} — итого {subtotal} ₸. Оформляем?"
            ),
            "subtotal": subtotal,
        }

    all_mentioned_rests = detect_all_restaurants_in_text(low, MENU_DF, REST_DF)
    detected_rest, detected_reason = detect_restaurant(low, MENU_DF, REST_DF)
    if not detected_rest and llm_res and llm_res.restaurant:
        cand_r, cand_reason = detect_restaurant(str(llm_res.restaurant).lower(), MENU_DF, REST_DF)
        if cand_r:
            detected_rest, detected_reason = cand_r, cand_reason
            if cand_r not in all_mentioned_rests:
                all_mentioned_rests.append(cand_r)

    requested_categories = detect_requested_categories(low, base_df)
    dessert_req = is_dessert_request(low) or ("десерт" in requested_categories)

    asks_to_pick_food = bool(
        re.search(
            r"\b(подбер\w*|посовет\w*|что\s+нибудь|что-нибудь|кое-что|поесть|перекус\w*|тамақ\w*|тамак\w*|ұсын\w*|усын\w*)\b",
            low,
        )
    )

    is_restaurant_selection_phrase = bool(
        re.search(
            r"\b(?:выбер\w*|выбрат\w*|ресторан\w*|заведен\w*|точк\w*|мейрамхана\w*|таңда\w*|танда\w*)\b",
            low,
        )
    ) and not asks_to_pick_food

    has_food_request_words = bool(
        re.search(
            r"\b(доба\w*|зака\w*|возьм\w*|(?:^|\s)беру(?=\s|$)|хоч\w*|хочетс\w*|подбер\w*|посовет\w*|поест\w*|перекус\w*|попит\w*|запив\w*|блюд\w*|ед\w*|тамақ\w*|тамак\w*|сусын\w*|десерт\w*|тәтті\w*|татти\w*|вкусняш\w*|зат\w*|ашт\w*|ащы\w*|ащты\w*|өткір\w*|откир\w*|бұрыш\w*|бурыш\w*|жгуч\w*|перч\w*|ядрен\w*|ядрён\w*|жеу\w*|қос\w*|кос\w*|ұсын\w*|усын\w*|друг\w*|басқ\w*|баск\w*|шөл\w*|шол\w*|хлеб\w*|выпеч\w*|завтрак\w*|холодн\w*|ыстық\w*|ыстык\w*|категория\w*|бөлім\w*|болим\w*|санат\w*|корсет\w*|көрсет\w*|меню|прайс)\b",
            low,
        )
    ) or bool(requested_categories) or bool(re.search(r"\b\d+\s*(?:шт\w*|дана|порц\w*|кесе|стакан)\b", low))

    if is_restaurant_selection_phrase and detected_rest and not requested_categories and not counts["has_spicy"] and not counts["has_non_spicy"] and not counts["drink_types"] and not dessert_req:
        has_food_request_words = False

    is_only_param_update = (
        (parsed_people is not None or parsed_budget is not None or zone_explicitly_set or parsed_time is not None)
        and not has_food_request_words
        and not asks_to_pick_food
        and not requested_categories
    )

    is_explicit_switch_rest = any(
        w in low
        for w in ["другое место", "другой ресторан", "другое заведение", "поменяй место", "поменяй ресторан", "смени место", "смени ресторан", "смени точку", "махнём заведение", "махнем заведение", "кроме ", "басқа мейрамхана", "баска мейрамхана", "басқа орын", "баска орын", "басқа жер", "баска жер"]
    ) or (llm_res is not None and llm_res.intent == "switch_restaurant")

    if detected_rest:
        is_open, closed_reason = is_restaurant_open(detected_rest, now_time, REST_DF)
        if not is_open:
            open_list = get_open_restaurants(base_df, now_time, REST_DF)
            alt_str = f" Сейчас открыты: {', '.join(open_list)}." if open_list else ""
            return {
                "reply": f"Заведение {detected_rest} сейчас не подходит ({closed_reason}), поэтому его не предлагаю.{alt_str} Какое заведение выбрать?"
            }
        if sess["restaurant"] and sess["restaurant"] != detected_rest and is_explicit_switch_rest:
            sess["items"] = []
            sess["last_shown_items"] = []
            sess["location_address"] = None
            sess["order_completed"] = False
            sess["declined_upsell"] = False
            sess["last_upsell"] = None
        sess["restaurant"] = detected_rest
        sess["reason"] = detected_reason

    is_smalltalk = (
        bool(
            re.fullmatch(
                r"(пр|прив|чотам|чтотам|чётам|чо там|что там|чё там|привет|здравствуй|здравствуйте|салем|сәлем|ку|хай|йо|здаров|здорово|как дела|как ты|қалайсың|калайсын|қалайсыз|калайсыз|сәлеметсіз бе|салеметсиз бе|амансыз ба|не жаңалық|не жаналык|хәл\s+қалай|хал\s+калай)\W*",
                low,
            )
        )
        or (llm_res is not None and llm_res.intent == "smalltalk")
    )
    if is_smalltalk and not has_food_request_words:
        rest_hint = f"Текущее заведение: {sess['restaurant']}. " if sess.get("restaurant") else f"Доступные рестораны: {rests_all_str}. "
        return {
            "reply": (
                f"Привет! Готов помочь с выбором из меню MK Family. {rest_hint}"
                f"Напишите, какие блюда, категории (завтраки, десерты, выпечка и хлеб, напитки) или бюджет подобрать."
            ),
            "subtotal": calc_items_total(sess["cart"] or sess["items"]),
        }

    is_menu_request = bool(
        re.search(r"\b(меню|прайс|ассортимент|список\s+блюд|что\s+есть|что\s+по\s+чём|что\s+по\s+чем|какие\s+блюда|ас\s*мәзірі|ас\s*мазири|мәзір\w*|мазир\w*|не\s*бар)\b", low)
    ) or (llm_res is not None and llm_res.intent == "show_menu")

    if (is_menu_request or (sess.get("awaiting_menu_restaurant") and detected_rest)) and not requested_categories:
        target_rest = detected_rest or sess.get("restaurant")
        if not target_rest and re.search(r"\b(?:этого|этой|данного|текущего|нашего|осы|мына)\s+(?:ресторан\w*|заведен\w*|мест\w*|точк\w*|мейрамхана\w*|орын\w*)\b", low):
            target_rest = get_next_restaurant(None, base_df, now_time, REST_DF)[0]
        if target_rest:
            sess["restaurant"] = target_rest
            sess["reason"] = detected_reason or get_default_reason(target_rest)
            sess["awaiting_menu_restaurant"] = False
            return {"reply": format_restaurant_menu_reply(target_rest, MENU_DF, per_category=2)}

        sess["awaiting_menu_restaurant"] = True
        return {
            "reply": f"Какой ресторан интересует? Выберите из списка: {rests_all_str}."
        }

    is_pure_restaurant_pick = (
        bool(detected_rest)
        and is_restaurant_selection_phrase
        and not has_food_request_words
        and not asks_to_pick_food
        and not is_only_param_update
        and not requested_categories
        and not counts["has_spicy"]
        and not counts["has_non_spicy"]
        and not counts["drink_types"]
        and not dessert_req
        and not bool(re.search(r"\b(меню|прайс)\b", low))
    )

    if is_pure_restaurant_pick:
        sess["awaiting_checkout_details"] = False
        sess["last_upsell"] = None
        cart_subtotal = calc_items_total(sess["cart"])
        cart_note = f" В корзине сейчас на {cart_subtotal} ₸." if cart_subtotal > 0 else ""
        return {
            "reply": (
                f"Выбрал {detected_rest} ({detected_reason}).{cart_note} "
                f"Напишите, какие блюда, категории (завтраки, десерты, выпечка и хлеб, холодные напитки) подобрать или показать меню."
            ),
            "subtotal": cart_subtotal,
        }

    if is_only_param_update and not detected_rest:
        active_items = sess["cart"] if sess["cart"] else sess["items"]
        subtotal = calc_items_total(active_items)
        parts_upd = []
        if parsed_people is not None:
            parts_upd.append(f"на {people} чел.")
        if parsed_budget is not None:
            parts_upd.append(f"бюджет до {budget} ₸")
        if zone_explicitly_set:
            parts_upd.append(zone_text)
        if parsed_time is not None:
            parts_upd.append(f"время {desired_time}")
        upd_str = ", ".join(parts_upd) if parts_upd else "параметры обновлены"
        if active_items:
            return {
                "reply": (
                    f"Учёл: {upd_str}. Сейчас в корзине: {format_cart_by_restaurants(active_items, True)} — итого {subtotal} ₸. "
                    f"Добавить ещё блюд или напитков на компанию? Оформляем?"
                ),
                "subtotal": subtotal,
            }
        rest_hint = f" в {sess['restaurant']}" if sess.get("restaurant") else ""
        return {
            "reply": (
                f"Учёл: {upd_str}{rest_hint}. Напишите, какие блюда или напитки подобрать."
            ),
            "subtotal": 0,
        }

    is_accept_upsell = (
        sess.get("last_upsell") is not None
        and bool(re.fullmatch(r"(доба\w*|қос\w*|кос\w*|қосып\s*жібер\w*|косып\s*жибер\w*|ее|его|эту|это|давай\s+доба\w*|доба\w*\s+(?:ее|его|эту|это|позиц\w*))\W*", low))
    )
    if is_accept_upsell:
        ups = sess["last_upsell"]
        sess["last_upsell"] = None
        sess["order_completed"] = False
        ups_price = int(ups["price"])
        cur_total = calc_items_total(sess["cart"])
        if budget is not None and cur_total + ups_price > budget:
            return {
                "reply": (
                    f"Позиция «{ups['name']}» за {ups_price} ₸ не помещается в ваш бюджет {budget} ₸ "
                    f"(сейчас в корзине {cur_total} ₸). Оформляем текущий заказ?"
                ),
                "subtotal": cur_total,
            }
        ups_rest = ups.get("restaurant") or sess.get("restaurant") or "Sarqyt"
        ups_item = {
            "name": ups["name"],
            "price": ups_price,
            "qty": 1,
            "spiciness": ups.get("spiciness", "неострое"),
            "kind": ups.get("kind", "non_spicy"),
            "restaurant": ups_rest,
        }
        sess["items"] = [ups_item]
        merge_items_into_cart(sess["cart"], [ups_item], default_rest=ups_rest)
        new_total = calc_items_total(sess["cart"])
        extra_time = f" {time_msg}" if not time_ok else ""
        return {
            "reply": (
                f"Добавил (1 шт.): {ups['name']} ({ups_rest}) {ups_price} ₸ — всего в корзине {new_total} ₸.{extra_time} "
                f"Итоговую цену подтверждает оператор. Оформляем?"
            ),
            "subtotal": new_total,
        }

    mentions_choosing_rest = bool(
        re.search(r"\b(выбер\w*|выбрат\w*|ресторан\w*|заведен\w*|точк\w*|мейрамхана\w*|таңда\w*|танда\w*|нүкте\w*|нукте\w*)\b", low)
    ) and not asks_to_pick_food
    if mentions_choosing_rest and not detected_rest and not has_food_request_words:
        return {
            "reply": (
                f"Такого ресторана в базе MK Family нет. "
                f"Доступные рестораны: {rests_all_str}. Какой выбираем?"
            ),
            "subtotal": calc_items_total(sess["cart"] or sess["items"]),
        }

    if llm_res and llm_res.intent == "select_restaurant" and detected_rest and not has_food_request_words and not asks_to_pick_food:
        return {
            "reply": (
                f"Выбрал {detected_rest} — {detected_reason}. "
                f"Напишите, какие блюда, категории (например: завтрак, десерты, выпечка и хлеб, холодные напитки), остроту или бюджет подобрать либо показать меню."
            ),
            "subtotal": calc_items_total(sess["cart"] or sess["items"]),
        }

    is_combine_cart = any(
        w in low
        for w in [
            "посчита", "прикинь сумм", "собери", "вместе", "в общем", "сколько в общем", "скок в общем",
            "итого", "сколько всего", "скок вышло", "сколько вышло", "скок стоит", "почём выйдет", "почем выйдет",
            "сколько стоит", "сколько набежало", "общий чек", "объедин", "весь заказ", "какая сумма",
            "қанша болды", "канша болды", "қорытынды", "корытынды", "қанша тұрады", "канша турады",
            "қанша шықты", "канша шыкты", "жалпы", "жалпы сома",
        ]
    ) or (llm_res is not None and llm_res.intent == "cart_summary")
    if is_combine_cart and not has_food_request_words:
        cart_items = sess["cart"] if sess["cart"] else sess["items"]
        if not cart_items:
            return {"reply": "Пока в заказе нет выбранных позиций. Напишите, какие блюда подобрать."}
        subtotal = calc_items_total(cart_items)
        total_units = sum(max(1, int(it.get("qty", 1))) for it in cart_items)
        if not zone_explicitly_set and sess.get("zone") is None and sess.get("fulfillment") == "доставка":
            return {
                "reply": (
                    f"В заказе сейчас ({total_units} шт.): {format_cart_by_restaurants(cart_items, True)} — итого {subtotal} ₸. "
                    f"Подскажите, доставка по городу (бесплатно от {CITY_FREE} ₸) или за город (бесплатно от {SUBURB_FREE} ₸)?"
                ),
                "subtotal": subtotal,
            }
        deliv_info = (
            f"Доставка {zone_text} бесплатная (от {threshold} ₸)."
            if subtotal >= threshold
            else f"Доставка {zone_text} от {MIN_COURIER} ₸ (бесплатно от {threshold} ₸ — не хватает {threshold - subtotal} ₸)."
        )
        loc_info = f" Точка: {sess['location_address']}." if sess.get("location_address") else ""
        extra_time = f" {time_msg}" if not time_ok else ""
        return {
            "reply": (
                f"Собрал всё вместе ({total_units} шт.): {format_cart_by_restaurants(cart_items, True)} — итого {subtotal} ₸. "
                f"{deliv_info}{loc_info}{extra_time} Оформляем?"
            ),
            "subtotal": subtotal,
        }

    if sess["awaiting_location_address"] and not any(
        k in low for k in ["хочу", "посовет", "подбер", "меню", "другой", "другое", "вместо", "дай", "посчита", "оформля"]
    ):
        sess["awaiting_location_address"] = False
        client_addr = (llm_res.address if llm_res and llm_res.address else None) or extract_address_from_text(text) or text
        sess["client_address"] = client_addr
        rest_name = sess["restaurant"] or "Wok Point"
        res = resolve_closest_location_reply(rest_name, client_addr, MENU_DF, REST_DF)
        if res["location"]:
            sess["location_address"] = res["location"]
        return {"reply": res["reply"], "subtotal": calc_items_total(sess["cart"] or sess["items"])}

    asks_closer = any(
        w in low
        for w in ["поближе", "ближе", "ближайш", "к моему дому", "к моему адресу", "к адресу", "точка ближе", "филиал ближе", "жақын", "жакын", "жақынырақ", "жакынырак", "ең жақын", "ен жакын"]
    ) or (llm_res is not None and llm_res.intent == "closest_location")
    extracted_addr = (llm_res.address if llm_res and llm_res.address else None) or extract_address_from_text(text)
    if extracted_addr:
        sess["client_address"] = extracted_addr

    if asks_closer:
        rest_name = sess["restaurant"] or "Wok Point"
        client_addr = sess.get("client_address") or extracted_addr
        if not client_addr:
            sess["awaiting_location_address"] = True
            locs = get_restaurant_locations(rest_name, MENU_DF, REST_DF)
            locs_hint = f" Доступные точки {rest_name}: {'; '.join(x['address'] for x in locs)}." if locs else ""
            return {
                "reply": (
                    f"Подскажите ваш точный адрес или район/ориентир — после этого подберу ближайшую точку {rest_name}.{locs_hint}"
                )
            }
        res = resolve_closest_location_reply(rest_name, client_addr, MENU_DF, REST_DF)
        if res["location"]:
            sess["location_address"] = res["location"]
        return {"reply": res["reply"], "subtotal": calc_items_total(sess["cart"] or sess["items"])}

    identical_qty = extract_identical_qty(low)
    if identical_qty == 1 and llm_res and llm_res.identical_qty and llm_res.identical_qty > 1:
        identical_qty = min(max(int(llm_res.identical_qty), 1), 10)

    has_more_qty_phrase = bool(re.search(r"\b(?:еще|ещё|тағы|тагы)\s+\d+\s*(?:шт\w*|дана|порц\w*)?\b", low))
    wants_alternative = bool(re.search(r"\b(друг\w*|иное|иной|иная|вместо|поменя\w*|махн\w*|смен\w*|басқ\w*|баск\w*|ауыст\w*|өзгерт\w*|озгерт\w*)\b", low)) and not has_more_qty_phrase

    explicit_dish_requests = extract_requested_menu_items(low)
    if not explicit_dish_requests and llm_res and llm_res.items and not wants_alternative:
        for it in llm_res.items:
            q_clean = normalize_phrase(it.query)
            if q_clean and not re.fullmatch(r"(?:десерт\w*|тәтті\w*|татти\w*|напит\w*|сусын\w*)", q_clean):
                explicit_dish_requests.append((q_clean, min(max(int(it.qty or 1), 1), 15)))

    asks_earlier = any(w in low for w in ["пораньш", "раньш", "быстре", "по-быстрому", "скольк ждать", "тезірек", "тезирек", "жылдам", "ертерек", "қанша күтемін", "канша кутемин"])
    mentions_time_or_delivery = (
        parsed_time is not None
        or any(w in low for w in ["доставк", "курьер", "ко скольк", "во скольк", "когда привез", "успеем", "жеткізу", "жеткизу", "қашан", "кашан", "нешеде", "қаншада", "каншада", "уақыт\w*", "уакыт\w*"])
        or (llm_res is not None and llm_res.intent == "delivery_or_time")
    )

    if asks_earlier:
        if not time_ok:
            return {"reply": f"{time_msg} Ускорить кухню и курьера не получится, минимум — {MIN_MINUTES} минут (ближайшее время {earliest_str})."}
        return {"reply": f"На готовку и доставку закладываем минимум {MIN_MINUTES} минут. Ближайшее время — {earliest_str}."}

    if pickup_requested and not detected_rest and not has_food_request_words:
        active_rest_for_pickup = sess.get("restaurant") or "Sarqyt"
        active_items = sess["cart"] if sess["cart"] else sess["items"]
        subtotal = calc_items_total(active_items)
        time_prefix = f"{time_msg} " if not time_ok else ""
        items_note = f" В корзине сейчас: {format_cart_by_restaurants(active_items, True)} — итого {subtotal} ₸." if active_items else ""
        sess["awaiting_checkout_details"] = True
        return {
            "reply": (
                f"{time_prefix}Самовывоз доступен из {active_rest_for_pickup} — адрес заведения уточнит оператор MK Family.{items_note} "
                f"Подскажите способ оплаты и ко скольку удобно забрать (минимум {MIN_MINUTES} мин на готовку). Оформляем?"
            ),
            "subtotal": subtotal,
        }

    if mentions_time_or_delivery and not detected_rest and not has_food_request_words:
        active_items = sess["cart"] if sess["cart"] else sess["items"]
        subtotal = calc_items_total(active_items)
        time_prefix = f"{time_msg} " if not time_ok else ""
        if subtotal > 0:
            if not zone_explicitly_set and sess.get("zone") is None:
                return {
                    "reply": (
                        f"{time_prefix}Сумма заказа сейчас {subtotal} ₸. Подскажите, доставка по городу "
                        f"(бесплатно от {CITY_FREE} ₸) или за город (бесплатно от {SUBURB_FREE} ₸)?"
                    ),
                    "subtotal": subtotal,
                }
            if subtotal < threshold:
                diff = threshold - subtotal
                rest_name = sess["restaurant"] or get_next_restaurant(None, base_df, now_time, REST_DF)[0]
                upsell = None if sess.get("declined_upsell") else pick_single_upsell(rest_name, subtotal, budget, base_df, active_items)
                upsell_text = ""
                if upsell:
                    sess["last_upsell"] = {"name": upsell[0], "price": upsell[1], "restaurant": rest_name}
                    new_tot = subtotal + upsell[1]
                    upsell_text = f" Могу предложить одну подходящую позицию: {upsell[0]} за {upsell[1]} ₸ (итого {new_tot} ₸, в рамках бюджета). Добавить?"
                sess["awaiting_checkout_details"] = True
                return {
                    "reply": (
                        f"{time_prefix}Напишите адрес, способ получения и оплаты. Доставка {zone_text} бесплатная от {threshold} ₸, "
                        f"сейчас не хватает {diff} ₸.{upsell_text}"
                    ),
                    "subtotal": subtotal,
                }
            sess["awaiting_checkout_details"] = True
            return {
                "reply": (
                    f"{time_prefix}Напишите адрес, способ получения и оплаты. Доставка {zone_text} бесплатная (от {threshold} ₸), "
                    f"сумма заказа — {subtotal} ₸."
                ),
                "subtotal": subtotal,
            }
        return {
            "reply": (
                f"{time_prefix}Доставка по городу от {MIN_COURIER} ₸, бесплатно — от {CITY_FREE} ₸. "
                f"За городом (Нур-Сити, Келешек, Заречный, пригород) — от {MIN_COURIER} ₸, бесплатно — от {SUBURB_FREE} ₸."
            )
        }

    if is_explicit_switch_rest and not detected_rest:
        nxt_rest, nxt_reason = get_next_restaurant(sess["restaurant"], base_df, now_time, REST_DF)
        sess["restaurant"] = nxt_rest
        sess["reason"] = nxt_reason
        sess["items"] = []
        sess["last_shown_items"] = []
        sess["location_address"] = None
        sess["order_completed"] = False
        sess["declined_upsell"] = False
        sess["last_upsell"] = None
    elif not sess["restaurant"]:
        explicit_order_intent = (
            has_food_request_words
            or asks_to_pick_food
            or any(
                k in low
                for k in ["заказ", "поесть", "попить", "сок", "кола", "одинаков", "таңда", "танда", "ұсын", "усын", "шөл\w*", "шол\w*", "тапсырыс"]
            )
            or counts["has_spicy"]
            or counts["has_non_spicy"]
            or bool(counts["drink_types"])
            or dessert_req
            or identical_qty > 1
            or bool(explicit_dish_requests)
            or (llm_res is not None and llm_res.intent == "recommend_or_add")
        )

        if not explicit_order_intent:
            return {
                "reply": (
                    f"Выберите ресторан из списка ({rests_all_str}) либо напишите, какие блюда или категории подобрать "
                    f"(например: завтрак, десерты, выпечка и хлеб, холодные напитки или бюджет)."
                )
            }

        nxt_rest, nxt_reason = get_next_restaurant(None, base_df, now_time, REST_DF)
        sess["restaurant"] = nxt_rest
        sess["reason"] = nxt_reason

    chosen_rest = sess["restaurant"]
    reason = sess["reason"]
    rest_all = base_df[base_df["restaurant_clean"].str.lower() == chosen_rest.lower()] if not base_df.empty else base_df

    wants_category_only = bool(
        re.search(
            r"\b(категори\w*|раздел\w*|вид\w*|тип\w*|групп\w*|какие\s+есть|қандай\s+бар|кандай\s+бар|бөлім\w*|болим\w*|санат\w*)\b",
            low,
        )
    )
    if requested_categories and (wants_category_only or not explicit_dish_requests):
        cat_sections: list[str] = []
        shown_candidates: list[dict] = []
        for cat_lbl in requested_categories[:3]:
            rest_cat_df = filter_rows_by_category(
                base_df[base_df["restaurant_clean"].str.lower() == chosen_rest.lower()] if not base_df.empty else base_df,
                cat_lbl,
            )
            source_label = chosen_rest
            pool_to_show = rest_cat_df
            if pool_to_show.empty and not base_df.empty:
                any_cat_df = filter_rows_by_category(base_df, cat_lbl)
                if not any_cat_df.empty:
                    pool_to_show = any_cat_df
                    source_label = "других заведений MK Family"
            if pool_to_show.empty:
                cat_sections.append(f"По категории «{cat_lbl}» в {chosen_rest} сейчас нет позиций.")
            else:
                sample_n = min(3, len(pool_to_show))
                sample_rows = pool_to_show.sample(n=sample_n, random_state=random.randint(1, 999999))
                items_fmt = []
                for idx_r, (_, r) in enumerate(sample_rows.iterrows(), start=1):
                    nm = str(r["name"]).strip()
                    pr = int(r["price_kzt"])
                    r_nm = str(r.get("restaurant_clean", chosen_rest)).strip()
                    r_tag = f" ({r_nm})" if source_label != chosen_rest and r_nm.lower() != chosen_rest.lower() else ""
                    items_fmt.append(f"{idx_r}) {nm}{r_tag} — {pr} ₸")
                    shown_candidates.append({
                        "name": nm,
                        "price": pr,
                        "qty": 1,
                        "spiciness": get_spiciness_label(r),
                        "kind": "drink" if is_drink_row(r) else ("dessert" if is_dessert_row(r) else "non_spicy"),
                        "restaurant": r_nm,
                    })
                cat_sections.append(f"Категория «{cat_lbl}» ({source_label}): {', '.join(items_fmt)}.")
        sess["last_shown_items"] = shown_candidates
        cart_subtotal = calc_items_total(sess["cart"])
        pick_prompt = " Выберите одну из этих позиций — напишите название, номер или «добавь это»." if shown_candidates else ""
        return {
            "reply": " ".join(cat_sections) + pick_prompt,
            "subtotal": cart_subtotal,
        }

    if sess.get("last_shown_items") and not wants_alternative:
        chosen_from_shown = pick_from_last_shown(low, sess["last_shown_items"])
        if chosen_from_shown:
            sess["last_shown_items"] = []
            sess["order_completed"] = False
            merge_items_into_cart(sess["cart"], chosen_from_shown, default_rest=chosen_rest)
            sess["items"] = chosen_from_shown
            cart_total = calc_items_total(sess["cart"])
            step_sum = calc_items_total(chosen_from_shown)
            return {
                "reply": (
                    f"Добавил: {format_items_detailed(chosen_from_shown, True, show_restaurant=True)} — за этот шаг {step_sum} ₸ "
                    f"(всего в корзине {cart_total} ₸). Итоговую цену подтверждает оператор. Оформляем?"
                ),
                "subtotal": cart_total,
            }

    exact_matches = [] if wants_alternative else extract_explicit_menu_matches(
        low,
        base_df if (len(all_mentioned_rests) >= 2 or rest_all.empty) else rest_all,
    )

    if not base_df.empty and ("ананас" in low or ("пицц" in low and "sarqyt" in chosen_rest.lower())):
        pizza_df = base_df[base_df["name"].astype(str).str.contains("пицц", case=False, na=False)]
        alt_text = ""
        if not pizza_df.empty:
            row = pizza_df.iloc[0]
            alt_text = f" Зато в меню есть «{row['name']}» ({row['restaurant']}) за {int(row['price_kzt'])} ₸."
        return {
            "reply": f"Такого блюда в меню MK Family нет (а в Sarqyt — казахская кухня).{alt_text} Подобрать другой вариант?"
        }

    min_any_price = int(base_df["price_kzt"].min()) if not base_df.empty else 1590
    if budget is not None and budget < min_any_price and not base_df.empty:
        row = base_df.sort_values("price_kzt").iloc[0]
        return {
            "reply": (
                f"В бюджет {budget} ₸ на {people} чел. уложиться не получится — скидки я не делаю. "
                f"Самая недорогая позиция в меню: «{row['name']}» ({row['restaurant']}) за {int(row['price_kzt'])} ₸. Оформляем?"
            )
        }

    picked_dicts: list[dict] = []
    seen_keys: set[tuple[str, str]] = set()
    if wants_alternative:
        for existing in (sess["cart"] + sess["items"]):
            nm_ex = str(existing.get("name", "")).strip()
            r_ex = str(existing.get("restaurant") or chosen_rest).strip().lower()
            if nm_ex:
                seen_keys.add((nm_ex.lower(), r_ex))
    total = 0
    missing_items: list[str] = []
    no_desserts_note = ""

    def _effective_budget_cap() -> Optional[int]:
        if budget is None:
            return None
        existing_cart_sum = 0 if wants_alternative else calc_items_total(sess["cart"])
        return max(0, budget - existing_cart_sum)

    def add_matching_from(pool: pd.DataFrame, need_n: int, kind_label: str, qty_each: int = 1, rest_override: Optional[str] = None):
        nonlocal total
        if pool.empty:
            return 0
        added_kinds = 0
        cap = _effective_budget_cap()
        for _, r in pool.iterrows():
            if added_kinds >= need_n:
                break
            nm = str(r["name"]).strip()
            r_nm = str(rest_override or r.get("restaurant_clean") or r.get("restaurant") or chosen_rest).strip()
            if not nm or (nm.lower(), r_nm.lower()) in seen_keys:
                continue
            pr = int(r["price_kzt"])
            actual_qty = qty_each
            if cap is not None:
                while actual_qty > 1 and total + pr * actual_qty > cap:
                    actual_qty -= 1
                if total + pr * actual_qty > cap:
                    continue
            actual_kind = "drink" if is_drink_row(r) else kind_label
            picked_dicts.append({
                "name": nm,
                "price": pr,
                "qty": actual_qty,
                "spiciness": get_spiciness_label(r),
                "kind": actual_kind,
                "restaurant": r_nm,
            })
            seen_keys.add((nm.lower(), r_nm.lower()))
            total += pr * actual_qty
            added_kinds += 1
        return added_kinds

    if wants_alternative and not rest_all.empty:
        rest_all_alt = rest_all[
            ~rest_all["name"].astype(str).str.strip().str.lower().isin({k[0] for k in seen_keys})
        ]
        if not rest_all_alt.empty:
            rest_all = rest_all_alt

    not_drink_rest = rest_all[~rest_all.apply(is_drink_row, axis=1)] if not rest_all.empty else rest_all
    not_drink_all = base_df[~base_df.apply(is_drink_row, axis=1)] if not base_df.empty else base_df

    spicy_rest = not_drink_rest[not_drink_rest.apply(is_spicy_row, axis=1)] if not not_drink_rest.empty else not_drink_rest
    non_spicy_rest = not_drink_rest[~not_drink_rest.apply(is_spicy_row, axis=1)] if not not_drink_rest.empty else not_drink_rest
    drinks_rest = rest_all[rest_all.apply(is_drink_row, axis=1)] if not rest_all.empty else rest_all
    desserts_rest = rest_all[rest_all.apply(is_dessert_row, axis=1)] if not rest_all.empty else rest_all

    spicy_pool = spicy_rest if not spicy_rest.empty else (not_drink_all[not_drink_all.apply(is_spicy_row, axis=1)] if not not_drink_all.empty else not_drink_all)
    non_spicy_pool = non_spicy_rest if not non_spicy_rest.empty else (not_drink_all[~not_drink_all.apply(is_spicy_row, axis=1)] if not not_drink_all.empty else not_drink_all)

    multi_rest_mode = len(all_mentioned_rests) >= 2 and not exact_matches

    if exact_matches and not counts["mixed_spicy"]:
        cap = _effective_budget_cap()
        for matched_row, req_qty in exact_matches:
            nm = str(matched_row["name"]).strip()
            r_nm = str(matched_row.get("restaurant_clean") or matched_row.get("restaurant") or chosen_rest).strip()
            pr = int(matched_row["price_kzt"])
            if (nm.lower(), r_nm.lower()) in seen_keys:
                continue
            actual_qty = req_qty
            if cap is not None:
                while actual_qty > 1 and total + pr * actual_qty > cap:
                    actual_qty -= 1
                if total + pr * actual_qty > cap:
                    continue
            kind_lbl = "drink" if is_drink_row(matched_row) else ("dessert" if is_dessert_row(matched_row) else ("spicy" if is_spicy_row(matched_row) else "non_spicy"))
            picked_dicts.append({
                "name": nm,
                "price": pr,
                "qty": actual_qty,
                "spiciness": get_spiciness_label(matched_row),
                "kind": kind_lbl,
                "restaurant": r_nm,
            })
            seen_keys.add((nm.lower(), r_nm.lower()))
            total += pr * actual_qty

    requested_drinks: list[tuple[str, int]] = []
    requested_dishes: list[tuple[str, int]] = []
    has_spiciness_preference = bool(counts["has_spicy"] or counts["has_non_spicy"])

    if not exact_matches and not has_spiciness_preference and not wants_alternative:
        for stem, req_qty in explicit_dish_requests:
            if stem.startswith("напит") or stem.startswith("сусын") or stem.startswith("шырын") or stem.startswith("десерт") or stem.startswith("тәтті") or stem.startswith("татти") or stem.startswith("запив") or stem.startswith("газиров"):
                continue
            if is_known_drink_stem(stem):
                requested_drinks.append((stem, req_qty))
            else:
                requested_dishes.append((stem, req_qty))

        for d_stem, d_qty in requested_drinks:
            search_d_pool = (base_df[base_df.apply(is_drink_row, axis=1)] if not base_df.empty else base_df) if len(all_mentioned_rests) >= 2 else drinks_rest
            matched_d = search_d_pool[
                search_d_pool["name"].astype(str).str.contains(re.escape(d_stem), case=False, na=False)
            ] if not search_d_pool.empty else search_d_pool
            if matched_d.empty:
                matched_d = _fuzzy_find_rows(search_d_pool, d_stem)
            if matched_d.empty:
                missing_items.append(f"напитка «{d_stem}»")
            else:
                row_d = matched_d.iloc[0]
                r_d = str(row_d.get("restaurant_clean") or row_d.get("restaurant") or chosen_rest).strip()
                add_matching_from(matched_d, 1, "drink", qty_each=d_qty, rest_override=r_d)

        if requested_dishes and not counts["mixed_spicy"]:
            search_dish_pool = base_df if len(all_mentioned_rests) >= 2 else rest_all
            for stem, req_qty in requested_dishes:
                hit = search_dish_pool[
                    search_dish_pool["name"].astype(str).str.contains(re.escape(stem), case=False, na=False)
                    | (
                        search_dish_pool["description"].astype(str).str.contains(re.escape(stem), case=False, na=False)
                        if "description" in search_dish_pool.columns
                        else False
                    )
                ] if not search_dish_pool.empty else search_dish_pool
                if hit.empty:
                    hit = _fuzzy_find_rows(search_dish_pool, stem)
                if hit.empty:
                    missing_items.append(f"блюда «{stem}»")
                else:
                    matched_row = hit.iloc[0]
                    nm = str(matched_row["name"]).strip()
                    r_nm = str(matched_row.get("restaurant_clean") or matched_row.get("restaurant") or chosen_rest).strip()
                    pr = int(matched_row["price_kzt"])
                    cap = _effective_budget_cap()
                    if (nm.lower(), r_nm.lower()) not in seen_keys:
                        actual_qty = req_qty
                        if cap is not None:
                            while actual_qty > 1 and total + pr * actual_qty > cap:
                                actual_qty -= 1
                            if total + pr * actual_qty > cap:
                                continue
                        kind_lbl = "drink" if is_drink_row(matched_row) else ("dessert" if is_dessert_row(matched_row) else ("spicy" if is_spicy_row(matched_row) else "non_spicy"))
                        picked_dicts.append({
                            "name": nm,
                            "price": pr,
                            "qty": actual_qty,
                            "spiciness": get_spiciness_label(matched_row),
                            "kind": kind_lbl,
                            "restaurant": r_nm,
                        })
                        seen_keys.add((nm.lower(), r_nm.lower()))
                        total += pr * actual_qty

    generic_drink_requested = bool(re.search(r"\b(?:напит\w*|сусын\w*|шырын\w*|шөл\w*\s+бас\w*|шол\w*\s+бас\w*|запив\w*|газиров\w*|попит\w*|освеж\w*)\b", low)) and not requested_drinks and not exact_matches
    only_drink_requested = bool(
        (generic_drink_requested or bool(requested_drinks))
        and not requested_dishes
        and not dessert_req
        and not counts["has_spicy"]
        and not counts["has_non_spicy"]
        and not exact_matches
    )

    if generic_drink_requested:
        need_drinks = counts["drinks_total_cnt"] if counts["drinks_total_cnt"] > 0 else 1
        if drinks_rest.empty:
            missing_items.append("напитков")
        else:
            add_matching_from(drinks_rest, need_drinks, "drink", qty_each=1, rest_override=chosen_rest)

    if dessert_req and not any(it.get("kind") == "dessert" for it in picked_dicts):
        avail_desserts = desserts_rest[~desserts_rest["name"].astype(str).str.strip().str.lower().isin({k[0] for k in seen_keys})] if not desserts_rest.empty else desserts_rest
        if avail_desserts.empty:
            no_desserts_note = f" В заведении {chosen_rest} нет десертов."
        else:
            shuffled_desserts = avail_desserts.sample(frac=1, random_state=random.randint(1, 999999))
            added_d = add_matching_from(shuffled_desserts, 1, "dessert", qty_each=1, rest_override=chosen_rest)
            if added_d == 0:
                no_desserts_note = f" В заведении {chosen_rest} нет подходящих десертов под ваш бюджет."

    has_explicit_item_request = bool(requested_drinks or requested_dishes or generic_drink_requested or dessert_req)

    if not exact_matches and not has_explicit_item_request:
        if multi_rest_mode:
            for r_sub in all_mentioned_rests:
                r_df = base_df[base_df["restaurant_clean"].str.lower() == r_sub.lower()] if not base_df.empty else base_df
                r_food = r_df[~r_df.apply(is_drink_row, axis=1)] if not r_df.empty else r_df
                pool_sub = r_food if not r_food.empty else r_df
                add_matching_from(pool_sub, 1, "non_spicy", qty_each=1, rest_override=r_sub)
        elif identical_qty > 1 and not counts["mixed_spicy"]:
            pool_for_same = (
                non_spicy_pool
                if counts["has_non_spicy"]
                else (spicy_pool if counts["has_spicy"] else (not_drink_rest if not not_drink_rest.empty else not_drink_all))
            )
            kind_same = "non_spicy" if counts["has_non_spicy"] else ("spicy" if counts["has_spicy"] else "non_spicy")
            add_matching_from(pool_for_same, 1, kind_same, qty_each=identical_qty, rest_override=chosen_rest)
        elif counts["has_spicy"] or counts["has_non_spicy"]:
            if counts["spicy_cnt"] > 0:
                add_matching_from(spicy_pool, counts["spicy_cnt"], "spicy", qty_each=1)
            if counts["non_spicy_cnt"] > 0:
                add_matching_from(non_spicy_pool, counts["non_spicy_cnt"], "non_spicy", qty_each=1)
        elif (
            has_food_request_words
            or asks_to_pick_food
            or any(k in low for k in ["хочу", "подбер", "посовет", "заказ", "блюд", "поесть", "тамақ", "тамак", "ұсын", "усын", "добав", "қос", "кос"])
            or (llm_res is not None and llm_res.intent == "recommend_or_add")
        ):
            default_pool = not_drink_rest if not not_drink_rest.empty else (rest_all if not rest_all.empty else not_drink_all)
            if wants_alternative:
                main_n = 1
            elif people >= 4:
                main_n = min(max(4, (people + 1) // 2), len(default_pool)) if not default_pool.empty else 1
            else:
                main_n = max(1, people)
            add_matching_from(default_pool, main_n, "non_spicy", qty_each=1, rest_override=chosen_rest)

    if only_drink_requested and not picked_dicts:
        cart_subtotal = calc_items_total(sess["cart"])
        return {
            "reply": (
                f"В меню {chosen_rest} подходящих напитков не нашёл — блюдо вместо напитка добавлять не стал. "
                f"Текущая сумма корзины: {cart_subtotal} ₸. Выбрать другой ресторан или добавить блюдо?"
            ),
            "subtotal": cart_subtotal,
        }

    if missing_items and (not picked_dicts or has_explicit_item_request):
        if budget is not None and not exact_matches and not requested_drinks and not generic_drink_requested and not dessert_req:
            missing_items.clear()
        else:
            missing_text = ", ".join(missing_items)
            cart_subtotal = calc_items_total(sess["cart"])
            if not picked_dicts:
                return {
                    "reply": (
                        f"В меню не нашёл {missing_text} — случайные позиции добавлять не стал.{no_desserts_note} "
                        f"Текущая сумма корзины: {cart_subtotal} ₸."
                    ),
                    "subtotal": cart_subtotal,
                }

    is_restate_full_order = bool(re.search(r"\b(я\s+же\s+заказал|я\s+же\s+брал|я\s+же\s+просил|мен\s+тапсырыс\s+бердім|мен\s+тапсырыс\s+бердим)\b", low))

    if picked_dicts:
        sess["items"] = picked_dicts
        sess["order_completed"] = False
        if is_restate_full_order:
            sess["cart"] = [dict(it) for it in picked_dicts]
        else:
            merge_items_into_cart(sess["cart"], picked_dicts, default_rest=chosen_rest)
    sess["awaiting_checkout_details"] = False
    sess["last_upsell"] = None

    cart_total = calc_items_total(sess["cart"])
    if not picked_dicts and not missing_items:
        return {
            "reply": (
                f"Выбран ресторан {chosen_rest} ({reason}).{no_desserts_note} Текущая сумма корзины: {cart_total} ₸. "
                f"Напишите, какие блюда или напитки добавить."
            ),
            "subtotal": cart_total,
        }

    missing_note = f" Не нашёл {', '.join(missing_items)} — их не добавлял." if missing_items else ""
    multi_cart = has_multiple_restaurants(sess["cart"])
    show_tags = bool(counts["mixed_spicy"] or counts["drink_types"] or generic_drink_requested or dessert_req or identical_qty > 1 or len(picked_dicts) >= 3 or multi_cart)
    greeting = "Здравствуйте! " if any(g in low for g in ["сәлем", "салем", "привет", "здравств", "добрый", "сәлеметсіз", "салеметсиз", "амансыз"]) else ""
    extra_time = f" {time_msg}" if not time_ok else ""
    total_units = sum(max(1, int(it.get("qty", 1))) for it in picked_dicts)

    clarify_note = ""
    if budget is not None and not counts["has_spicy"] and not counts["has_non_spicy"] and not exact_matches and not requested_dishes and not dessert_req:
        clarify_note = " Уточнил бы заодно: нужна ли острота и напитки, или оставляем такой набор?"

    upsell_note = ""
    if not sess.get("declined_upsell") and cart_total < threshold:
        upsell = pick_single_upsell(chosen_rest, cart_total, budget, base_df, sess["cart"])
        if upsell:
            sess["last_upsell"] = {"name": upsell[0], "price": upsell[1], "restaurant": chosen_rest}
            upsell_note = f" К заказу могу предложить одну позицию из {chosen_rest}: {upsell[0]} за {upsell[1]} ₸ (в рамках бюджета) — добавить?"

    cart_formatted = format_cart_by_restaurants(sess["cart"], show_tags) if multi_cart else format_items_detailed(picked_dicts, show_tags, show_restaurant=multi_cart)
    step_formatted = format_items_detailed(picked_dicts, show_tags, show_restaurant=multi_cart)
    cart_summary_line = f" (всего в корзине: {cart_formatted} — {cart_total} ₸)" if multi_cart else f" (всего в корзине {cart_total} ₸)"

    reply = (
        f"{greeting}Советую {chosen_rest} ({reason}). "
        f"Добавил ({total_units} шт.): {step_formatted} — за этот шаг {total} ₸{cart_summary_line}.{missing_note}{no_desserts_note}{clarify_note}{upsell_note}{extra_time} "
        f"Итоговую цену подтверждает оператор. Оформляем?"
    )
    return {"reply": reply, "subtotal": cart_total}


@app.post("/api/chat")
def api_chat(req: ChatRequest):
    return handle_guest_message(req)

async def send_green_api_message(chat_id: str, text: str) -> None:
    if not ID_INSTANCE or not TOKEN_INSTANCE or not chat_id or not text:
        return
    url = f"{GREEN_API_URL}/waInstance{ID_INSTANCE}/sendMessage/{TOKEN_INSTANCE}"
    async with httpx.AsyncClient(timeout=20.0) as client:
        resp = await client.post(url, json={"chatId": chat_id, "message": text})
        print(f"SEND -> {chat_id}: status={resp.status_code} body={resp.text[:200]}")


async def poll_green_api_loop() -> None:
    if not ID_INSTANCE or not TOKEN_INSTANCE:
        print("POLLING STOPPED: задайте ID_INSTANCE и TOKEN_INSTANCE в .env")
        return

    base = f"{GREEN_API_URL}/waInstance{ID_INSTANCE}"
    async with httpx.AsyncClient(timeout=25.0) as client:
        while True:
            try:
                r = await client.get(f"{base}/receiveNotification/{TOKEN_INSTANCE}")
                if r.status_code == 200 and r.text and r.text != "null":
                    data = r.json()
                    receipt_id = data.get("receiptId")
                    body = data.get("body") or {}
                    w_type = body.get("typeWebhook")

                    sender_data = body.get("senderData") or {}
                    chat_id = str(sender_data.get("chatId") or "").strip()

                    if w_type == "incomingMessageReceived" and chat_id.endswith("@c.us"):
                        msg_data = body.get("messageData") or {}
                        txt_data = msg_data.get("textMessageData") or {}
                        ext_data = msg_data.get("extendedTextMessageData") or {}
                        user_text = str(txt_data.get("textMessage") or ext_data.get("text") or "").strip()

                        if user_text:
                            res = handle_guest_message(ChatRequest(message=user_text, session_id=chat_id))
                            reply = str((res or {}).get("reply") or "").strip()
                            if reply:
                                await send_green_api_message(chat_id, reply)

                    if receipt_id is not None:
                        await client.delete(f"{base}/deleteNotification/{TOKEN_INSTANCE}/{receipt_id}")
                else:
                    await asyncio.sleep(1.5)
            except Exception as exc:
                print("POLL ERROR:", type(exc).__name__, exc)
                await asyncio.sleep(3)


@app.on_event("startup")
async def start_polling():
    asyncio.create_task(poll_green_api_loop())


@app.get("/", response_class=HTMLResponse)
def web_chat():
    return """<!doctype html>
<html lang="ru">
<head>
  <meta charset="utf-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1" />
  <title>MK Family AI-гид</title>
  <style>
    body { font-family: sans-serif; max-width: 680px; margin: 20px auto; padding: 0 14px; background: #12101c; color: #f4f2ff; }
    .box { background: #1e1a2e; border-radius: 12px; padding: 14px; margin-bottom: 12px; }
    .msg { margin: 8px 0; padding: 10px 12px; border-radius: 10px; line-height: 1.4; }
    .user { background: #5b3df5; }
    .bot { background: #2b2542; }
    .field { display: flex; flex-direction: column; flex: 1; min-width: 140px; }
    label { font-size: 12px; color: #c7bef5; margin-bottom: 4px; }
    input, select, button { padding: 10px; border-radius: 8px; border: 1px solid #443b6b; background: #151221; color: #fff; }
    button { background: #7456ff; border: none; cursor: pointer; font-weight: bold; }
    .row { display: flex; gap: 10px; flex-wrap: wrap; margin-bottom: 8px; }
    .row:last-child { margin-bottom: 0; }
  </style>
</head>
<body>
  <h2>MK Family — AI-гид (веб-чат)</h2>
  <div class="box">
    <div class="row">
      <div class="field">
        <label for="people">Количество людей</label>
        <input id="people" type="number" min="1" value="2" />
      </div>
      <div class="field">
        <label for="budget">Бюджет (₸)</label>
        <input id="budget" type="number" min="100" value="7000" />
      </div>
      <div class="field">
        <label for="zone">Зона доставки</label>
        <select id="zone">
          <option value="city">По городу</option>
          <option value="suburb">За город</option>
        </select>
      </div>
    </div>
    <div class="row">
      <div class="field">
        <label for="nowTime">Текущее время (ЧЧ:ММ)</label>
        <input id="nowTime" type="text" value="18:50" />
      </div>
      <div class="field">
        <label for="desiredTime">Ко скольку доставить (ЧЧ:ММ)</label>
        <input id="desiredTime" type="text" value="19:00" />
      </div>
    </div>
  </div>
  <div id="chat" class="box"></div>
  <div class="row">
    <div class="field">
      <label for="msg">Ваш запрос (RU / KK)</label>
      <input id="msg" type="text" placeholder="Например: плов из афсоны и бауырсаки из саркыта" />
    </div>
    <div class="field" style="flex: 0; justify-content: flex-end;">
      <button onclick="sendMsg()">Отправить</button>
    </div>
  </div>
  <script>
    const sessionId = 'sess_' + Math.random().toString(36).slice(2, 10);
    async function sendMsg() {
      const el = document.getElementById('msg');
      const text = el.value.trim();
      if (!text) return;
      const chat = document.getElementById('chat');
      chat.innerHTML += `<div class="msg user"><b>Гость:</b> ${text}</div>`;
      el.value = '';
      const payload = {
        message: text,
        session_id: sessionId,
        people: Number(document.getElementById('people').value || 1),
        budget: document.getElementById('budget').value ? Number(document.getElementById('budget').value) : null,
        zone: document.getElementById('zone').value,
        now_time: document.getElementById('nowTime').value || '18:50',
        desired_time: document.getElementById('desiredTime').value || null
      };
      const res = await fetch('/api/chat', {
        method: 'POST',
        headers: {'Content-Type': 'application/json'},
        body: JSON.stringify(payload)
      });
      const data = await res.json();
      chat.innerHTML += `<div class="msg bot"><b>Бот:</b> ${data.reply}</div>`;
      chat.scrollTop = chat.scrollHeight;
    }
  </script>
</body>
</html>"""




















