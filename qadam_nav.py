"""
◀️ / ▶️  Barcha xizmatlarda savollar bo'ylab yurish: «Oldingi savol» va «Keyingi savol».

Qanday ishlaydi (xizmat kodlariga tegmasdan):
  • Har bir kiruvchi xabar/tugma bosilishidan OLDIN foydalanuvchining joriy `qadam`i qaraladi. Qadam o'zgargan
    bo'lsa — yangi «kadr» yoziladi: shu qadamga kirilgan paytdagi holat nusxasi + shu savol xabari (matn, tugmalar).
  • Savol xabari — oxirgi kiruvchi xabardan keyin bot yuborgan oxirgi xabar (send_message / send_photo /
    edit_message_text ilmoqlari orqali eslab qolinadi).
  • «◀️ Oldingi savol» — joriy kadr «keyingi» stekka o'tadi, holat oldingi savolga kirilgan paytdagi
    ko'rinishiga qaytariladi va o'sha savol qayta yuboriladi. Foydalanuvchi javobni boshqacha yozadi.
  • «▶️ Keyingi savol» — orqaga qaytgandan keyin hech narsa o'zgartirmasdan oldinga qaytish
    (oldin kiritilgan javoblar saqlanadi). Yangi javob yozilsa — «keyingi» stek tozalanadi.
  • Qadam yo'q bo'lsa (xizmat tugadi yoki bosh menyu) — tarix tozalanadi.
"""
import copy
import logging
import threading
import time

log = logging.getLogger(__name__)

_A: dict = {}
_LOCK = threading.RLock()
_ST: dict = {}          # cid -> {"stack": [kadr], "redo": [kadr], "in_t": float, "out": (t, payload)}
MAX_KADR = 40

BTN = {
    "uz": ("◀️ Oldingi savol", "▶️ Keyingi savol"),
    "ru": ("◀️ Предыдущий вопрос", "▶️ Следующий вопрос"),
    "en": ("◀️ Previous question", "▶️ Next question"),
}
_PREV = {v[0] for v in BTN.values()}
_NEXT = {v[1] for v in BTN.values()}

T = {
    "uz": {"birinchi": "ℹ️ Bu — birinchi savol. Xizmatdan chiqish uchun «🏠 Bosh menyu» ni bosing.",
           "oxirgi": "ℹ️ Oldinga o'tadigan savol yo'q — joriy savolga javob yozing.",
           "yoq": "ℹ️ Hozir savol-javob jarayoni yo'q. Xizmatni menyudan tanlang.",
           "qaytdi": "◀️ Oldingi savolga qaytdingiz — javobni qaytadan yozing.",
           "oldinga": "▶️ Keyingi savolga qaytdingiz — oldingi javoblaringiz saqlangan."},
    "ru": {"birinchi": "ℹ️ Это первый вопрос. Чтобы выйти, нажмите «🏠 Главное меню».",
           "oxirgi": "ℹ️ Следующего вопроса нет — ответьте на текущий вопрос.",
           "yoq": "ℹ️ Сейчас нет активного опроса. Выберите услугу в меню.",
           "qaytdi": "◀️ Вы вернулись к предыдущему вопросу — напишите ответ заново.",
           "oldinga": "▶️ Вы вернулись к следующему вопросу — прежние ответы сохранены."},
    "en": {"birinchi": "ℹ️ This is the first question. To leave, tap «🏠 Main menu».",
           "oxirgi": "ℹ️ There is no next question — answer the current one.",
           "yoq": "ℹ️ No questions in progress. Choose a service from the menu.",
           "qaytdi": "◀️ Back to the previous question — type your answer again.",
           "oldinga": "▶️ Back to the next question — your earlier answers are kept."},
}


def _til(cid) -> str:
    try:
        t = _A["til_of"](cid)
    except Exception:
        t = "uz"
    return t if t in T else "uz"


def tugmalar(til: str) -> tuple:
    return BTN.get(til, BTN["uz"])


def nav_tugmami(text) -> bool:
    t = (text or "").strip()
    return t in _PREV or t in _NEXT


def _st(cid) -> dict:
    s = _ST.get(cid)
    if s is None:
        s = _ST[cid] = {"stack": [], "redo": [], "in_t": 0.0, "out": None}
    return s


def _qadam(cid):
    try:
        return (_A["holat"].get(cid) or {}).get("qadam")
    except Exception:
        return None


def _snap(cid) -> dict:
    h = _A["holat"].get(cid) or {}
    try:
        return copy.deepcopy(dict(h))
    except Exception:
        return {k: v for k, v in dict(h).items()}


# ═══════════════════════════════════════════════
# CHIQUVCHI XABARLARNI ESLAB QOLISH (savol xabari)
# ═══════════════════════════════════════════════
def _eslab(cid, payload) -> None:
    try:
        cid = int(cid)
    except Exception:
        return
    if cid <= 0:
        return
    with _LOCK:
        _st(cid)["out"] = (time.time(), payload)


def _ilmoq(bot) -> None:
    if getattr(bot.send_message, "_nav", False):
        return
    o_msg, o_edit, o_photo = bot.send_message, bot.edit_message_text, bot.send_photo

    def send_message(chat_id, text, *a, **k):
        r = o_msg(chat_id, text, *a, **k)
        try:
            _eslab(chat_id, {"m": "text", "text": text, "pm": k.get("parse_mode"),
                             "kb": k.get("reply_markup"), "dwp": k.get("disable_web_page_preview")})
        except Exception:
            pass
        return r

    def edit_message_text(text, chat_id=None, *a, **k):
        r = o_edit(text, chat_id, *a, **k)
        try:
            if chat_id is not None and k.get("reply_markup") is not None:   # savol tugmalari bilan tahrir
                _eslab(chat_id, {"m": "text", "text": text, "pm": k.get("parse_mode"), "kb": k.get("reply_markup")})
        except Exception:
            pass
        return r

    def send_photo(chat_id, photo, *a, **k):
        r = o_photo(chat_id, photo, *a, **k)
        try:
            if k.get("caption") and getattr(r, "photo", None):
                _eslab(chat_id, {"m": "photo", "fid": r.photo[-1].file_id, "text": k.get("caption"),
                                 "pm": k.get("parse_mode"), "kb": k.get("reply_markup")})
        except Exception:
            pass
        return r

    for f in (send_message, edit_message_text, send_photo):
        f._nav = True
    bot.send_message, bot.edit_message_text, bot.send_photo = send_message, edit_message_text, send_photo


# ═══════════════════════════════════════════════
# KIRUVCHI YANGILANISHLAR: qadam o'zgarishini kuzatish
# ═══════════════════════════════════════════════
def _kuzat(cid, nav: bool) -> None:
    q = _qadam(cid)
    with _LOCK:
        s = _st(cid)
        if not q:
            s["stack"].clear()
            s["redo"].clear()
        else:
            top = s["stack"][-1] if s["stack"] else None
            if top is None or top["qadam"] != q:
                out = s["out"]
                prompt = out[1] if out and out[0] >= s["in_t"] else None
                s["stack"].append({"qadam": q, "snap": _snap(cid), "prompt": prompt})
                del s["stack"][:-MAX_KADR]
                if not nav:
                    s["redo"].clear()
            elif not nav:
                s["redo"].clear()          # shu savolga yangi javob yozilmoqda — oldinga yo'l yopiladi
        s["in_t"] = time.time()


def _yangilanish(u) -> None:
    m = getattr(u, "message", None)
    if m is not None and getattr(m, "chat", None) and m.chat.type == "private":
        _kuzat(m.chat.id, nav_tugmami(getattr(m, "text", None)))
        return
    c = getattr(u, "callback_query", None)
    if c is not None and getattr(c, "message", None) is not None:
        try:
            if c.message.chat.type == "private":
                _kuzat(c.message.chat.id, False)
        except Exception:
            pass


def _updates_ilmog(bot) -> None:
    orig = bot.process_new_updates
    if getattr(orig, "_nav", False):
        return

    def process_new_updates(updates):
        for u in updates or []:
            try:
                _yangilanish(u)
            except Exception as e:
                log.warning(f"[NAV] {e}")
        return orig(updates)

    process_new_updates._nav = True
    bot.process_new_updates = process_new_updates


# ═══════════════════════════════════════════════
# ◀️ / ▶️
# ═══════════════════════════════════════════════
def _savolni_yubor(bot, cid, kadr, izoh: str) -> None:
    p = kadr.get("prompt")
    try:
        bot.send_message(cid, izoh, reply_markup=_A["back_kb"](cid))
    except Exception:
        pass
    if not p:
        return
    try:
        if p.get("m") == "photo":
            bot.send_photo(cid, p["fid"], caption=p.get("text"), parse_mode=p.get("pm"), reply_markup=p.get("kb"))
        else:
            k = {"parse_mode": p.get("pm"), "reply_markup": p.get("kb")}
            if p.get("dwp") is not None:
                k["disable_web_page_preview"] = p["dwp"]
            bot.send_message(cid, p["text"], **k)
    except Exception as e:
        log.warning(f"[NAV] savolni qayta yuborib bo'lmadi [{cid}]: {e}")
        try:
            bot.send_message(cid, p.get("text") or "…")
        except Exception:
            pass


def _tikla(cid, kadr) -> None:
    _A["set_holat"](cid, copy.deepcopy(kadr["snap"]))
    if _A.get("update_holat"):                       # faollik vaqti yangilansin (eski vaqt tamg'asi bilan o'chib ketmasin)
        _A["update_holat"](cid, "qadam", kadr["qadam"])


def orqaga(bot, cid) -> None:
    t = T[_til(cid)]
    with _LOCK:
        s = _st(cid)
        if not _qadam(cid) or not s["stack"]:
            kadr, xabar = None, t["yoq"]
        elif len(s["stack"]) < 2:
            kadr, xabar = None, t["birinchi"]
        else:
            joriy = s["stack"].pop()
            s["redo"].append({"qadam": joriy["qadam"], "snap": _snap(cid), "prompt": joriy["prompt"]})
            kadr, xabar = s["stack"][-1], t["qaytdi"]
            _tikla(cid, kadr)
        s["in_t"] = time.time()
    if kadr is None:
        bot.send_message(cid, xabar)
        return
    _savolni_yubor(bot, cid, kadr, xabar)


def oldinga(bot, cid) -> None:
    t = T[_til(cid)]
    with _LOCK:
        s = _st(cid)
        if not _qadam(cid) or not s["redo"]:
            kadr = None
        else:
            kadr = s["redo"].pop()
            s["stack"].append({"qadam": kadr["qadam"], "snap": copy.deepcopy(kadr["snap"]), "prompt": kadr["prompt"]})
            _tikla(cid, kadr)
        s["in_t"] = time.time()
    if kadr is None:
        bot.send_message(cid, t["oxirgi"] if _qadam(cid) else t["yoq"])
        return
    _savolni_yubor(bot, cid, kadr, t["oldinga"])


def tozala(cid) -> None:
    with _LOCK:
        _ST.pop(cid, None)


# ═══════════════════════════════════════════════
# RO'YXATDAN O'TKAZISH
# ═══════════════════════════════════════════════
def setup(**api) -> None:
    """holat, set_holat, back_kb, til_of, is_banned"""
    _A.update(api)


def register(bot) -> None:
    @bot.message_handler(func=lambda m: getattr(m, "chat", None) is not None and m.chat.type == "private"
                         and nav_tugmami(getattr(m, "text", None)))
    def _nav(msg):
        cid = msg.chat.id
        try:
            if _A.get("is_banned") and _A["is_banned"](cid):
                return
        except Exception:
            pass
        if msg.text.strip() in _PREV:
            orqaga(bot, cid)
        else:
            oldinga(bot, cid)

    # boshqa barcha handlerlardan oldin tekshirilsin (aks holda «◀️» qadam handleriga javob sifatida tushadi)
    h = bot.message_handlers.pop()
    bot.message_handlers.insert(0, h)
    _ilmoq(bot)
    _updates_ilmog(bot)
