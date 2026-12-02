"""
tolov.py — Hisobni to'ldirish (so'mda): summa → karta → chek skrinshoti → admin tasdiqlashi
═══════════════════════════════════════════════════════════════════
Oqim:
  1) «💳 Hisobni to'ldirish» yoki «pul yetmadi» xabaridagi tugma → summa tanlanadi
     (tayyor summalar, yetmayotgan summa, yoki «✍️ Boshqa summa» — o'zi yozadi).
  2) Karta raqami va egasi ko'rsatiladi, aniq summa va bonus aytiladi → foydalanuvchi to'laydi.
  3) Foydalanuvchi FAQAT chek rasmini (skrinshot) yuboradi — matn/boshqa fayl qabul qilinmaydi.
  4) Chek adminga keladi: «✅ Tasdiqlash», «✏️ Boshqa summa», «❌ Rad etish» tugmalari.
     Tasdiqlansa — summa + bonus hisobga tushadi, foydalanuvchiga xabar boradi.
  5) Har bir qadam faoliyat (activities) kanaliga yoziladi: summa tanlash, chek (rasm bilan), qaror.

Xavfsizlik: tasdiqlash idempotent (ikki marta bosilsa ham bir marta qo'shiladi), callback'lar faqat
admin uchun, summa chegaralari, bitta foydalanuvchida bir vaqtda ko'pi bilan 3 ta kutilayotgan chek,
cheklar orasida 30 soniya. Karta raqami .env (CARD_NUMBER/CARD_OWNER) yoki admin /karta buyrug'idan olinadi.
"""
from __future__ import annotations

import html
import logging
import re
import threading
import time
import uuid

from telebot.types import InlineKeyboardButton, InlineKeyboardMarkup

import narxlar
from narxlar import Som, som

log = logging.getLogger(__name__)
esc = lambda t: html.escape(str(t), quote=False)

_A: dict = {}            # bot.py dan beriladigan funksiyalar (setup)
_LOCK = threading.RLock()
MAX_KUTILAYOTGAN = 3
CHEK_ORALIQ = 30         # soniya

# ═══════════════════════════════════════════════════════════════════
# MATNLAR
# ═══════════════════════════════════════════════════════════════════
T = {
    "uz": {
        "menu": ("💳 <b>Hisobni to'ldirish</b>\n\n"
                 "💰 Balansingiz: <b>{bal} so'm</b>\n\n"
                 "<b>Qanday ishlaydi:</b>\n"
                 "1️⃣ Summani tanlang (yoki o'zingiz yozing)\n"
                 "2️⃣ Ko'rsatilgan kartaga shu summani o'tkazing\n"
                 "3️⃣ To'lov chekining skrinshotini shu yerga yuboring\n"
                 "4️⃣ Admin tasdiqlagach, summa hisobingizga tushadi\n\n"
                 "🎁 <b>Bonus:</b> birinchi to'lovga +{b1}%, 50 000 so'mdan +10%, 100 000 so'mdan +20%\n\n"
                 "👇 Summani tanlang:"),
        "yetmaydi": "\n\n⚠️ Xizmat uchun <b>{y} so'm</b> yetmayapti.",
        "b_yetmay": "✅ {s} so'm (yetmayotgan summa)",
        "b_sum": "{s} so'm", "b_sum_bonus": "{s} so'm (+{b})",
        "b_boshqa": "✍️ Boshqa summa", "b_promo": "🎟 Promokod", "b_narx": "📋 Xizmatlar va narxlar",
        "b_admin": "👨‍💼 Adminga yozish",
        "summa_sor": f"✍️ <b>Summani yozing</b> (so'mda, {som(narxlar.TOLDIRISH_MIN)} dan {som(narxlar.TOLDIRISH_MAX)} gacha).\n\n<i>Masalan: 25000</i>",
        "summa_xato": f"⚠️ Summani raqam bilan yozing: {som(narxlar.TOLDIRISH_MIN)} dan {som(narxlar.TOLDIRISH_MAX)} so'mgacha. Masalan: 25000",
        "karta": ("💳 <b>To'lov: {s} so'm</b>{bonus}\n\n"
                  "1️⃣ Quyidagi kartaga aynan <b>{s} so'm</b> o'tkazing:\n\n"
                  "💳 <code>{karta}</code>\n👤 {egasi}\n\n"
                  "<i>(Karta raqamini bosib nusxa olishingiz mumkin)</i>\n\n"
                  "2️⃣ To'lovdan so'ng <b>chek skrinshotini (rasm)</b> shu chatga yuboring.\n"
                  "⏳ Admin tekshirib tasdiqlaydi — odatda tez orada."),
        "karta_yoq": ("💳 <b>To'lov: {s} so'm</b>{bonus}\n\n"
                      "Karta ma'lumotini admin beradi — «👨‍💼 Adminga yozish» tugmasini bosing.\n"
                      "To'lovdan so'ng chek skrinshotini shu chatga yuboring."),
        "bonus_q": "\n🎁 Bonus: <b>+{b} so'm</b> → hisobingizga jami <b>{j} so'm</b> tushadi",
        "b_ozgartir": "✏️ Summani o'zgartirish", "b_bekor": "❌ Bekor qilish",
        "faqat_rasm": "📸 Iltimos, faqat to'lov chekining <b>rasmini (skrinshot)</b> yuboring.\nBekor qilish: «❌ Bekor qilish» yoki /start",
        "qabul": ("✅ <b>Chek qabul qilindi!</b>\n\n💳 Summa: <b>{s} so'm</b>\n🧾 Raqam: <code>{id}</code>\n\n"
                  "Admin tekshirib tasdiqlagach, hisobingizga tushadi va sizga xabar keladi."),
        "kop": "⏳ Sizda tekshirilayotgan {n} ta chek bor. Admin ularni ko'rib chiqqach, yangisini yuboring.",
        "tez": "⏳ Iltimos, biroz kuting va qayta yuboring.",
        "tasdiq": ("✅ <b>To'lovingiz tasdiqlandi!</b>\n\n➕ Hisobingizga <b>{j} so'm</b> qo'shildi{bonus}.\n"
                   "💰 Joriy balans: <b>{bal} so'm</b>\n\nRahmat! Endi xizmatdan foydalanishingiz mumkin 🎓"),
        "tasdiq_bonus": " (shundan {b} so'm — bonus)",
        "rad": ("❌ <b>To'lov tasdiqlanmadi.</b>\n🧾 Raqam: <code>{id}</code>\n{sabab}\n\n"
                "Xato deb hisoblasangiz — «👨‍💼 Adminga yozish» tugmasi orqali murojaat qiling."),
        "sabab": "Sabab: {s}",
        "bekor_ok": "❌ To'lov bekor qilindi.",
    },
    "ru": {
        "menu": ("💳 <b>Пополнение баланса</b>\n\n"
                 "💰 Ваш баланс: <b>{bal} сум</b>\n\n"
                 "<b>Как это работает:</b>\n"
                 "1️⃣ Выберите сумму (или введите свою)\n"
                 "2️⃣ Переведите её на указанную карту\n"
                 "3️⃣ Отправьте сюда скриншот чека\n"
                 "4️⃣ После подтверждения админом сумма поступит на счёт\n\n"
                 "🎁 <b>Бонус:</b> к первому платежу +{b1}%, от 50 000 сум +10%, от 100 000 сум +20%\n\n"
                 "👇 Выберите сумму:"),
        "yetmaydi": "\n\n⚠️ Для услуги не хватает <b>{y} сум</b>.",
        "b_yetmay": "✅ {s} сум (недостающая сумма)",
        "b_sum": "{s} сум", "b_sum_bonus": "{s} сум (+{b})",
        "b_boshqa": "✍️ Другая сумма", "b_promo": "🎟 Промокод", "b_narx": "📋 Услуги и цены",
        "b_admin": "👨‍💼 Написать админу",
        "summa_sor": f"✍️ <b>Введите сумму</b> (в сумах, от {som(narxlar.TOLDIRISH_MIN)} до {som(narxlar.TOLDIRISH_MAX)}).\n\n<i>Например: 25000</i>",
        "summa_xato": f"⚠️ Введите сумму числом: от {som(narxlar.TOLDIRISH_MIN)} до {som(narxlar.TOLDIRISH_MAX)} сум. Например: 25000",
        "karta": ("💳 <b>Оплата: {s} сум</b>{bonus}\n\n"
                  "1️⃣ Переведите ровно <b>{s} сум</b> на карту:\n\n"
                  "💳 <code>{karta}</code>\n👤 {egasi}\n\n"
                  "<i>(Нажмите на номер карты, чтобы скопировать)</i>\n\n"
                  "2️⃣ После оплаты отправьте в этот чат <b>скриншот чека (фото)</b>.\n"
                  "⏳ Админ проверит и подтвердит — обычно быстро."),
        "karta_yoq": ("💳 <b>Оплата: {s} сум</b>{bonus}\n\n"
                      "Реквизиты карты сообщит админ — нажмите «👨‍💼 Написать админу».\n"
                      "После оплаты отправьте скриншот чека в этот чат."),
        "bonus_q": "\n🎁 Бонус: <b>+{b} сум</b> → на счёт поступит <b>{j} сум</b>",
        "b_ozgartir": "✏️ Изменить сумму", "b_bekor": "❌ Отмена",
        "faqat_rasm": "📸 Пожалуйста, отправьте только <b>фото (скриншот)</b> чека.\nОтмена: «❌ Отмена» или /start",
        "qabul": ("✅ <b>Чек принят!</b>\n\n💳 Сумма: <b>{s} сум</b>\n🧾 Номер: <code>{id}</code>\n\n"
                  "После проверки админом сумма поступит на счёт, вы получите уведомление."),
        "kop": "⏳ У вас {n} чека на проверке. Отправьте новый после их рассмотрения.",
        "tez": "⏳ Пожалуйста, подождите немного и отправьте снова.",
        "tasdiq": ("✅ <b>Платёж подтверждён!</b>\n\n➕ На счёт добавлено <b>{j} сум</b>{bonus}.\n"
                   "💰 Текущий баланс: <b>{bal} сум</b>\n\nСпасибо! Можно пользоваться услугами 🎓"),
        "tasdiq_bonus": " (из них {b} сум — бонус)",
        "rad": ("❌ <b>Платёж не подтверждён.</b>\n🧾 Номер: <code>{id}</code>\n{sabab}\n\n"
                "Если это ошибка — нажмите «👨‍💼 Написать админу»."),
        "sabab": "Причина: {s}",
        "bekor_ok": "❌ Оплата отменена.",
    },
    "en": {
        "menu": ("💳 <b>Top up balance</b>\n\n"
                 "💰 Your balance: <b>{bal} UZS</b>\n\n"
                 "<b>How it works:</b>\n"
                 "1️⃣ Choose an amount (or type your own)\n"
                 "2️⃣ Transfer it to the card shown\n"
                 "3️⃣ Send a screenshot of the receipt here\n"
                 "4️⃣ Once the admin confirms, the amount is added to your balance\n\n"
                 "🎁 <b>Bonus:</b> first payment +{b1}%, from 50,000 UZS +10%, from 100,000 UZS +20%\n\n"
                 "👇 Choose an amount:"),
        "yetmaydi": "\n\n⚠️ You are <b>{y} UZS</b> short for this service.",
        "b_yetmay": "✅ {s} UZS (missing amount)",
        "b_sum": "{s} UZS", "b_sum_bonus": "{s} UZS (+{b})",
        "b_boshqa": "✍️ Other amount", "b_promo": "🎟 Promo code", "b_narx": "📋 Services and prices",
        "b_admin": "👨‍💼 Message the admin",
        "summa_sor": f"✍️ <b>Type the amount</b> (UZS, {som(narxlar.TOLDIRISH_MIN)} to {som(narxlar.TOLDIRISH_MAX)}).\n\n<i>For example: 25000</i>",
        "summa_xato": f"⚠️ Type the amount as a number: {som(narxlar.TOLDIRISH_MIN)} to {som(narxlar.TOLDIRISH_MAX)} UZS. E.g. 25000",
        "karta": ("💳 <b>Payment: {s} UZS</b>{bonus}\n\n"
                  "1️⃣ Transfer exactly <b>{s} UZS</b> to this card:\n\n"
                  "💳 <code>{karta}</code>\n👤 {egasi}\n\n"
                  "<i>(Tap the card number to copy it)</i>\n\n"
                  "2️⃣ After paying, send a <b>screenshot of the receipt (photo)</b> to this chat.\n"
                  "⏳ The admin will check and confirm — usually soon."),
        "karta_yoq": ("💳 <b>Payment: {s} UZS</b>{bonus}\n\n"
                      "The admin will share the card details — press «👨‍💼 Message the admin».\n"
                      "After paying, send the receipt screenshot to this chat."),
        "bonus_q": "\n🎁 Bonus: <b>+{b} UZS</b> → <b>{j} UZS</b> will be added",
        "b_ozgartir": "✏️ Change amount", "b_bekor": "❌ Cancel",
        "faqat_rasm": "📸 Please send only a <b>photo (screenshot)</b> of the receipt.\nCancel: «❌ Cancel» or /start",
        "qabul": ("✅ <b>Receipt received!</b>\n\n💳 Amount: <b>{s} UZS</b>\n🧾 Number: <code>{id}</code>\n\n"
                  "Once the admin confirms it, the amount is added and you will be notified."),
        "kop": "⏳ You have {n} receipts under review. Send a new one after they are processed.",
        "tez": "⏳ Please wait a moment and send it again.",
        "tasdiq": ("✅ <b>Your payment is confirmed!</b>\n\n➕ <b>{j} UZS</b> added to your balance{bonus}.\n"
                   "💰 Current balance: <b>{bal} UZS</b>\n\nThank you! You can use the services now 🎓"),
        "tasdiq_bonus": " (incl. {b} UZS bonus)",
        "rad": ("❌ <b>The payment was not confirmed.</b>\n🧾 Number: <code>{id}</code>\n{sabab}\n\n"
                "If this is a mistake — press «👨‍💼 Message the admin»."),
        "sabab": "Reason: {s}",
        "bekor_ok": "❌ Payment cancelled.",
    },
}

RAD_SABAB = {
    "topilmadi": ("To'lov kartaga tushmagan", "Платёж не поступил", "The payment was not received"),
    "summa": ("Summa chekdagidan farq qiladi", "Сумма не совпадает с чеком", "The amount does not match the receipt"),
    "chek": ("Chek o'qilmaydi yoki noto'g'ri", "Чек нечитаемый или неверный", "The receipt is unreadable or invalid"),
}


def _til(cid) -> str:
    t = _A["til_of"](cid) if _A.get("til_of") else "uz"
    return t if t in T else "uz"


def _t(cid, key, **kw):
    v = T[_til(cid)].get(key, T["uz"].get(key, key))
    return v.format(**kw) if kw else v


def _ikb(rows):
    kb = InlineKeyboardMarkup()
    for r in rows:
        if isinstance(r, list):
            kb.row(*[InlineKeyboardButton(t, callback_data=d) for t, d in r])
        else:
            kb.add(InlineKeyboardButton(r[0], callback_data=r[1]))
    return kb


def _db():
    return _A["get_db"]()


def _tolovlar() -> dict:
    return _db().setdefault("tolovlar", {})


def karta() -> tuple[str, str]:
    """(raqam, egasi) — avval admin /karta bilan saqlagani, keyin .env."""
    with _A["db_lock"]:
        k = (_db().get("meta") or {}).get("karta") or {}
    raqam = (k.get("raqam") or _A.get("card_number") or "").strip()
    egasi = (k.get("egasi") or _A.get("card_owner") or "").strip()
    if not re.search(r"\d{4}", raqam):          # .env da haqiqiy karta yo'q (masalan, «Admindan so'rang»)
        return "", egasi
    return raqam, egasi


def _info(uid) -> tuple[str, str]:
    with _A["db_lock"]:
        i = (_db().get("users_info") or {}).get(str(uid), {}) or {}
    return i.get("ism", "—"), i.get("username", "—")


def _log(uid, tur, matn):
    try:
        ism, un = _info(uid)
        _A["log_action"](uid=uid, full_name=ism, username=un, til=_til(uid), action_type=tur, content=matn)
    except Exception as e:
        log.debug(f"[TOLOV] log: {e}")


# ═══════════════════════════════════════════════════════════════════
# 1. MENYU VA SUMMA
# ═══════════════════════════════════════════════════════════════════
def toldirish_menyu(cid, yetmaydi: int = 0):
    bal = _A["get_coins"](cid)
    matn = _t(cid, "menu", bal=bal, b1=narxlar.BIRINCHI_TOLOV_BONUS)
    rows = []
    if yetmaydi > 0:
        matn += _t(cid, "yetmaydi", y=som(yetmaydi))
        s = max(narxlar.TOLDIRISH_MIN, narxlar.yaxlit(yetmaydi, 1000))
        rows.append((_t(cid, "b_yetmay", s=som(s)), f"pay_s_{s}"))
    birinchi = _birinchimi(cid)
    taklif = [s for s in narxlar.TOLDIRISH_TAKLIF if not yetmaydi or s > yetmaydi] or list(narxlar.TOLDIRISH_TAKLIF)
    btn = []
    for s in taklif:
        b = narxlar.bonus_summa(s, birinchi)
        btn.append((_t(cid, "b_sum_bonus", s=som(s), b=som(b)) if b else _t(cid, "b_sum", s=som(s)), f"pay_s_{s}"))
    for i in range(0, len(btn), 2):
        rows.append(btn[i:i + 2])
    rows += [(_t(cid, "b_boshqa"), "pay_boshqa"), [(_t(cid, "b_promo"), "topup_promo"), (_t(cid, "b_narx"), "kat_menu")],
             (_t(cid, "b_admin"), "yd_admin")]
    _A["bot"].send_message(cid, matn, parse_mode="HTML", reply_markup=_ikb(rows))
    _log(cid, "💳 Hisobni to'ldirish oynasi", f"Balans: {bal} so'm" + (f" | yetmayapti: {som(yetmaydi)} so'm" if yetmaydi else ""))


def _birinchimi(cid) -> bool:
    with _A["db_lock"]:
        return not (_db().get("xaridlar_jami") or {}).get(str(cid))


def _karta_xabar(cid, summa: int):
    birinchi = _birinchimi(cid)
    b = narxlar.bonus_summa(summa, birinchi)
    bonus = _t(cid, "bonus_q", b=som(b), j=som(summa + b)) if b else ""
    raqam, egasi = karta()
    _A["update_holat"](cid, "qadam", "tolov_chek")
    _A["update_holat"](cid, "tl_summa", int(summa))
    kb = _ikb([[(_t(cid, "b_ozgartir"), "pay_menu"), (_t(cid, "b_bekor"), "pay_bekor")], (_t(cid, "b_admin"), "yd_admin")])
    if raqam:
        matn = _t(cid, "karta", s=som(summa), bonus=bonus, karta=esc(raqam), egasi=esc(egasi or "—"))
    else:
        matn = _t(cid, "karta_yoq", s=som(summa), bonus=bonus)
    _A["bot"].send_message(cid, matn, parse_mode="HTML", reply_markup=kb)
    _log(cid, "💳 To'lov summasi tanlandi", f"{som(summa)} so'm" + (f" (+{som(b)} bonus)" if b else ""))


def summa_parse(t: str) -> int | None:
    t = (t or "").lower().replace("so'm", "").replace("сум", "").replace("uzs", "")
    t = re.sub(r"[\s,._'’]", "", t)
    m = re.fullmatch(r"(\d{1,9})(k|ming|тыс)?", t)
    if not m:
        return None
    n = int(m.group(1)) * (1000 if m.group(2) else 1)
    if not narxlar.TOLDIRISH_MIN <= n <= narxlar.TOLDIRISH_MAX:
        return None
    return n


# ═══════════════════════════════════════════════════════════════════
# 2. CHEK
# ═══════════════════════════════════════════════════════════════════
def _chek_qabul(msg):
    cid = msg.chat.id
    h = _A["holat"].get(cid, {}) or {}
    summa = int(h.get("tl_summa") or 0)
    if msg.content_type == "text":
        if _A["is_back"](msg) or (msg.text or "").startswith("/"):
            _A["update_holat"](cid, "qadam", None)
            _A["bot"].send_message(cid, _t(cid, "bekor_ok"), reply_markup=_A["main_kb"](cid))
            return
        n = summa_parse(msg.text)
        if n:                                   # summani yozib yuborgan bo'lsa — yangilaymiz
            _karta_xabar(cid, n)
            return
        _A["bot"].send_message(cid, _t(cid, "faqat_rasm"), parse_mode="HTML")
        return
    file_id = None
    if msg.content_type == "photo" and msg.photo:
        file_id, turi = msg.photo[-1].file_id, "photo"
    elif msg.content_type == "document" and msg.document and (msg.document.mime_type or "").startswith("image/") \
            and (msg.document.file_size or 0) <= 10 * 1024 * 1024:
        file_id, turi = msg.document.file_id, "document"
    if not file_id or summa <= 0:
        _A["bot"].send_message(cid, _t(cid, "faqat_rasm"), parse_mode="HTML")
        return
    now = time.time()
    with _A["db_lock"]:
        tl = _tolovlar()
        kut = [p for p in tl.values() if p.get("uid") == cid and p.get("holat") == "kutilmoqda"]
        if len(kut) >= MAX_KUTILAYOTGAN:
            n_kut = len(kut)
        else:
            n_kut = 0
        oxirgi = max([p.get("vaqt", 0) for p in tl.values() if p.get("uid") == cid] or [0])
        if not n_kut and now - oxirgi < CHEK_ORALIQ:
            n_kut = -1
        if not n_kut:
            tid = uuid.uuid4().hex[:8].upper()
            tl[tid] = {"uid": cid, "summa": summa, "holat": "kutilmoqda", "vaqt": int(now), "file_id": file_id,
                       "turi": turi, "birinchi": _birinchimi_nolock(cid)}
            if len(tl) > 3000:                  # eski yozuvlar tozalanadi (kutilayotganlar saqlanadi)
                for k in sorted(tl, key=lambda k: tl[k].get("vaqt", 0))[:500]:
                    if tl[k].get("holat") != "kutilmoqda":
                        tl.pop(k, None)
    if n_kut > 0:
        _A["bot"].send_message(cid, _t(cid, "kop", n=n_kut))
        return
    if n_kut < 0:
        _A["bot"].send_message(cid, _t(cid, "tez"))
        return
    _A["mark_dirty"]()
    _A["update_holat"](cid, "qadam", None)
    _A["bot"].send_message(cid, _t(cid, "qabul", s=som(summa), id=tid), parse_mode="HTML", reply_markup=_A["main_kb"](cid))
    _adminga(tid)
    _log(cid, "🧾 To'lov cheki yuborildi", f"#{tid} | {som(summa)} so'm")


def _birinchimi_nolock(cid) -> bool:
    return not (_db().get("xaridlar_jami") or {}).get(str(cid))


def _admin_kb(tid, summa):
    return _ikb([(f"✅ Tasdiqlash — {som(summa)} so'm", f"tl_ok_{tid}"),
                 [("✏️ Boshqa summa", f"tl_sum_{tid}"), ("❌ Rad etish", f"tl_rad_{tid}")]])


def _adminga(tid):
    with _A["db_lock"]:
        p = dict(_tolovlar().get(tid) or {})
    if not p:
        return
    uid = p["uid"]
    ism, un = _info(uid)
    b = narxlar.bonus_summa(p["summa"], p.get("birinchi"))
    cap = (f"🧾 <b>YANGI TO'LOV CHEKI</b> #{tid}\n"
           f"👤 {esc(ism)} | {esc(un)} | <code>{uid}</code>\n"
           f"💳 Summa: <b>{som(p['summa'])} so'm</b>" + (f" + bonus {som(b)} so'm" if b else "") + "\n"
           f"💰 Hozirgi balans: {_A['get_coins'](uid)} so'm\n"
           f"🕐 {time.strftime('%d.%m.%Y %H:%M', time.localtime(p['vaqt']))}\n\n"
           "Chekni tekshirib, qaror qiling 👇")
    bot = _A["bot"]
    for chat in (_A["admin_id"],):
        try:
            if p.get("turi") == "document":
                bot.send_document(chat, p["file_id"], caption=cap, parse_mode="HTML", reply_markup=_admin_kb(tid, p["summa"]))
            else:
                bot.send_photo(chat, p["file_id"], caption=cap, parse_mode="HTML", reply_markup=_admin_kb(tid, p["summa"]))
        except Exception as e:
            log.error(f"[TOLOV] adminga chek yuborilmadi #{tid}: {e}")
    ch = _A.get("log_channel")
    if ch:
        try:
            if p.get("turi") == "document":
                bot.send_document(ch, p["file_id"], caption=cap.replace("Chekni tekshirib, qaror qiling 👇", "⏳ Admin qarorini kutmoqda"),
                                  parse_mode="HTML")
            else:
                bot.send_photo(ch, p["file_id"], caption=cap.replace("Chekni tekshirib, qaror qiling 👇", "⏳ Admin qarorini kutmoqda"),
                               parse_mode="HTML")
        except Exception as e:
            log.debug(f"[TOLOV] kanal: {e}")


# ═══════════════════════════════════════════════════════════════════
# 3. ADMIN QARORI
# ═══════════════════════════════════════════════════════════════════
def tasdiqla(tid: str, summa: int | None = None) -> tuple[bool, str]:
    """Idempotent: faqat «kutilmoqda» holatidagi chek bir marta tasdiqlanadi."""
    with _A["db_lock"]:
        p = _tolovlar().get(tid)
        if not p:
            return False, "Chek topilmadi"
        if p.get("holat") != "kutilmoqda":
            return False, f"Allaqachon: {p.get('holat')}"
        s = int(summa or p["summa"])
        if not 1 <= s <= 5_000_000:
            return False, "Summa noto'g'ri"
        uid = p["uid"]
        xj = _db().setdefault("xaridlar_jami", {})
        birinchi = not xj.get(str(uid))
        b = int(narxlar.bonus_summa(s, birinchi))
        p.update(holat="tasdiqlandi", tasdiq_summa=s, bonus=b, qaror_vaqt=int(time.time()))
        xj[str(uid)] = int(xj.get(str(uid), 0)) + s
    _A["add_coins"](uid, s + b)
    _A["mark_dirty"]()
    bal = _A["get_coins"](uid)
    try:
        _A["bot"].send_message(uid, _t(uid, "tasdiq", j=som(s + b), bal=bal,
                                       bonus=_t(uid, "tasdiq_bonus", b=som(b)) if b else ""),
                               parse_mode="HTML", reply_markup=_A["main_kb"](uid))
    except Exception as e:
        log.warning(f"[TOLOV] foydalanuvchiga tasdiq yetmadi {uid}: {e}")
    _log(uid, "✅ To'lov tasdiqlandi", f"#{tid} | {som(s)} so'm + bonus {som(b)} | balans {bal} so'm")
    return True, f"✅ Tasdiqlandi: {som(s)} so'm" + (f" + bonus {som(b)}" if b else "") + f". Yangi balans: {bal} so'm"


def rad_et(tid: str, sabab_key: str = "") -> tuple[bool, str]:
    with _A["db_lock"]:
        p = _tolovlar().get(tid)
        if not p:
            return False, "Chek topilmadi"
        if p.get("holat") != "kutilmoqda":
            return False, f"Allaqachon: {p.get('holat')}"
        p.update(holat="rad", sabab=sabab_key, qaror_vaqt=int(time.time()))
        uid = p["uid"]
    _A["mark_dirty"]()
    li = {"uz": 0, "ru": 1, "en": 2}[_til(uid)]
    sabab = RAD_SABAB.get(sabab_key)
    try:
        kb = _ikb([(T[_til(uid)]["b_admin"], "yd_admin")])
        _A["bot"].send_message(uid, _t(uid, "rad", id=tid, sabab=_t(uid, "sabab", s=sabab[li]) if sabab else ""),
                               parse_mode="HTML", reply_markup=kb)
    except Exception as e:
        log.warning(f"[TOLOV] rad xabari yetmadi {uid}: {e}")
    _log(uid, "❌ To'lov rad etildi", f"#{tid} | sabab: {sabab[0] if sabab else '—'}")
    return True, "❌ Rad etildi" + (f" ({sabab[0]})" if sabab else "")


def _admin_izoh(call, matn):
    """Admin xabari ostiga qarorni yozib, tugmalarni olib tashlaydi."""
    try:
        cap = (call.message.caption_html_text if hasattr(call.message, "caption_html_text") else None) or \
              esc(call.message.caption or "")
        _A["bot"].edit_message_caption(cap.split("\n\nChekni tekshirib")[0] + f"\n\n<b>{esc(matn)}</b>",
                                       call.message.chat.id, call.message.message_id, parse_mode="HTML", reply_markup=None)
    except Exception:
        try:
            _A["bot"].edit_message_reply_markup(call.message.chat.id, call.message.message_id, reply_markup=None)
        except Exception:
            pass


# ═══════════════════════════════════════════════════════════════════
# 4. «PUL YETMADI» — har qanday xizmatda
# ═══════════════════════════════════════════════════════════════════
_YETMADI_RE = re.compile(r"(?:Sizda|У вас|You have):\s*<b>([\d\s]+)\s*(?:so'm|сум|UZS)</b>\s*\n\s*"
                         r"(?:Kerak|Нужно|Required):\s*<b>([\d\s]+)\s*(?:so'm|сум|UZS)</b>")


def yetmadi_kb(cid, text: str):
    """«Mablag' yetarli emas» xabaridan yetmayotgan summani olib, to'ldirish tugmalarini quradi."""
    m = _YETMADI_RE.search(text or "")
    if not m:
        return None
    mavjud, kerak = (int(re.sub(r"\D", "", g) or 0) for g in m.groups())
    y = max(0, kerak - mavjud)
    s = max(narxlar.TOLDIRISH_MIN, narxlar.yaxlit(y, 1000))
    _log(cid, "⚠️ Mablag' yetmadi", f"Balans {som(mavjud)} so'm, kerak {som(kerak)} so'm")
    return _ikb([(_t(cid, "b_yetmay", s=som(s)), f"pay_s_{s}"), (_t(cid, "b_boshqa"), "pay_menu_{}".format(y)),
                 (_t(cid, "b_admin"), "yd_admin")])


def install_send_hook(bot):
    """bot.send_message ni o'raydi: «mablag' yetarli emas» xabariga avtomatik to'ldirish tugmalari qo'shiladi."""
    if getattr(bot.send_message, "_tolov_hook", False):
        return
    orig = bot.send_message

    def send_message(chat_id, text, *a, **kw):
        try:
            if isinstance(text, str) and kw.get("reply_markup") is None and not a and \
                    ("mablag' yetarli emas" in text or "Недостаточно средств" in text or "Insufficient balance" in text):
                kb = yetmadi_kb(chat_id, text)
                if kb:
                    kw["reply_markup"] = kb
        except Exception as e:
            log.debug(f"[TOLOV] hook: {e}")
        return orig(chat_id, text, *a, **kw)

    send_message._tolov_hook = True
    bot.send_message = send_message


# ═══════════════════════════════════════════════════════════════════
# RO'YXATDAN O'TKAZISH
# ═══════════════════════════════════════════════════════════════════
def setup(**api):
    _A.update(api)


def register(bot):
    _A["bot"] = bot
    install_send_hook(bot)
    adm = lambda c: c.from_user.id == _A["admin_id"]

    @bot.callback_query_handler(func=lambda c: (c.data or "").startswith("pay_"))
    def _pay_cb(call):
        cid, d = call.message.chat.id, call.data
        try:
            bot.answer_callback_query(call.id)
        except Exception:
            pass
        if _A["is_banned"](cid):
            return
        if d == "pay_menu":
            _A["update_holat"](cid, "qadam", None)
            toldirish_menyu(cid)
        elif d.startswith("pay_menu_"):
            try:
                y = int(d[9:])
            except ValueError:
                y = 0
            _A["update_holat"](cid, "qadam", None)
            toldirish_menyu(cid, yetmaydi=max(0, min(y, narxlar.TOLDIRISH_MAX)))
        elif d == "pay_boshqa":
            _A["update_holat"](cid, "qadam", "tolov_summa")
            bot.send_message(cid, _t(cid, "summa_sor"), parse_mode="HTML", reply_markup=_A["back_kb"](cid))
        elif d == "pay_bekor":
            _A["update_holat"](cid, "qadam", None)
            bot.send_message(cid, _t(cid, "bekor_ok"), reply_markup=_A["main_kb"](cid))
            _log(cid, "💳 To'lov bekor qilindi", "foydalanuvchi bekor qildi")
        else:
            m = re.fullmatch(r"pay_s_(\d{3,9})", d)
            if m and narxlar.TOLDIRISH_MIN <= int(m.group(1)) <= narxlar.TOLDIRISH_MAX:
                _karta_xabar(cid, int(m.group(1)))

    q = _A["q"]

    @bot.message_handler(func=q("tolov_summa"))
    def _summa_msg(msg):
        cid = msg.chat.id
        if _A["is_back"](msg):
            _A["update_holat"](cid, "qadam", None)
            toldirish_menyu(cid)
            return
        n = summa_parse(msg.text)
        if not n:
            bot.send_message(cid, _t(cid, "summa_xato"), parse_mode="HTML")
            return
        _karta_xabar(cid, n)

    @bot.message_handler(func=q("tolov_chek"), content_types=["text", "photo", "document", "video", "audio", "voice", "sticker"])
    def _chek_msg(msg):
        if _A["is_banned"](msg.chat.id):
            return
        _chek_qabul(msg)

    # ── admin qarorlari ──
    @bot.callback_query_handler(func=lambda c: (c.data or "").startswith("tl_"))
    def _tl_cb(call):
        if not adm(call):
            bot.answer_callback_query(call.id, "❌ Faqat admin uchun")
            return
        d = call.data
        m = re.fullmatch(r"tl_(ok|sum|rad|r)_([0-9A-F]{8})(?:_([a-z]+))?", d)
        if not m:
            bot.answer_callback_query(call.id)
            return
        act, tid, sabab = m.groups()
        if act == "ok":
            ok, matn = tasdiqla(tid)
            bot.answer_callback_query(call.id, matn[:190])
            if ok or "Allaqachon" in matn:
                _admin_izoh(call, matn)
        elif act == "sum":
            bot.answer_callback_query(call.id)
            _A["update_holat"](call.from_user.id, "qadam", "tl_admin_summa")
            _A["update_holat"](call.from_user.id, "tl_tid", tid)
            bot.send_message(call.from_user.id, f"✏️ #{tid} uchun haqiqatda tushgan summani yozing (so'mda), masalan 15000.\n"
                                                "Bekor qilish: /start")
        elif act == "rad":
            bot.answer_callback_query(call.id)
            kb = _ikb([(v[0], f"tl_r_{tid}_{k}") for k, v in RAD_SABAB.items()] + [("Sababsiz", f"tl_r_{tid}_x")])
            try:
                bot.edit_message_reply_markup(call.message.chat.id, call.message.message_id, reply_markup=kb)
            except Exception:
                bot.send_message(call.from_user.id, f"#{tid} — rad etish sababi:", reply_markup=kb)
        elif act == "r":
            ok, matn = rad_et(tid, sabab if sabab in RAD_SABAB else "")
            bot.answer_callback_query(call.id, matn[:190])
            _admin_izoh(call, matn)

    @bot.message_handler(func=lambda m: m.chat.id == _A["admin_id"] and (_A["holat"].get(m.chat.id) or {}).get("qadam") == "tl_admin_summa")
    def _admin_summa(msg):
        cid = msg.chat.id
        tid = (_A["holat"].get(cid) or {}).get("tl_tid")
        _A["update_holat"](cid, "qadam", None)
        if (msg.text or "").startswith("/"):
            bot.send_message(cid, "Bekor qilindi.")
            return
        n = re.sub(r"\D", "", msg.text or "")
        if not n or not tid:
            bot.send_message(cid, "⚠️ Summa son bo'lishi kerak. Qaytadan «✏️ Boshqa summa» ni bosing.")
            return
        ok, matn = tasdiqla(tid, int(n))
        bot.send_message(cid, f"#{tid}: {matn}")

    @bot.message_handler(commands=["tolovlar"])
    def _tolovlar_cmd(msg):
        if msg.chat.id != _A["admin_id"]:
            return
        with _A["db_lock"]:
            kut = sorted(((k, dict(p)) for k, p in _tolovlar().items() if p.get("holat") == "kutilmoqda"),
                         key=lambda z: z[1].get("vaqt", 0))
        if not kut:
            bot.send_message(msg.chat.id, "✅ Kutilayotgan to'lov cheki yo'q.")
            return
        bot.send_message(msg.chat.id, f"🧾 Kutilayotgan cheklar: {len(kut)} ta (har biri alohida yuboriladi)")
        for k, _ in kut[:15]:
            _adminga(k)

    @bot.message_handler(commands=["karta"])
    def _karta_cmd(msg):
        """/karta 8600 1234 5678 9012 | Ism Familiya — to'lov kartasini o'rnatish."""
        if msg.chat.id != _A["admin_id"]:
            return
        arg = (msg.text or "").split(maxsplit=1)[1:] or [""]
        raqam, _, egasi = arg[0].partition("|")
        raqam = re.sub(r"[^\d ]", "", raqam).strip()
        if len(re.sub(r"\D", "", raqam)) < 16:
            r, e = karta()
            bot.send_message(msg.chat.id, "💳 Joriy karta: " + (f"<code>{esc(r)}</code> — {esc(e)}" if r else "o'rnatilmagan") +
                             "\n\nO'rnatish: <code>/karta 8600 1234 5678 9012 | Ism Familiya</code>", parse_mode="HTML")
            return
        with _A["db_lock"]:
            _db().setdefault("meta", {})["karta"] = {"raqam": raqam, "egasi": egasi.strip()[:60]}
        _A["mark_dirty"]()
        bot.send_message(msg.chat.id, f"✅ To'lov kartasi saqlandi: <code>{esc(raqam)}</code> — {esc(egasi.strip())}", parse_mode="HTML")
