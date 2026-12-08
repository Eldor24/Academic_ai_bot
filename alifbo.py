"""
alifbo.py — yangi o'zbek lotin alifbosi (Ö, Ğ, Ş, Ç) tanlovi
═══════════════════════════════════════════════════════════════════
O'zbekiston Respublikasining 2026-yil 21-oktabrdagi O'RQ-1184-son Qonuni bilan o'zbek lotin alifbosi
takomillashtirildi: o‘ → ö, g‘ → ğ, sh → ş, ch → ç (Ng birikmasi va tutuq belgisi ’ saqlanadi; 28 harf).
Qonun 2027-yil 22-apreldan kuchga kiradi.

Bot hujjatlarni odatdagidek (joriy alifboda) tayyorlaydi; bu modul:
  • foydalanuvchi /alifbo (yoki Kabinet) orqali «Yangi alifbo»ni tanlagan bo'lsa — unga yuboriladigan har bir
    o'zbekcha Word (.docx) va PowerPoint (.pptx) hujjatni yuborish paytida yangi alifboga o'giradi;
  • tanlamagan bo'lsa — o'zbekcha hujjat ostiga «🔤 Yangi alifboda olish» tugmasini qo'shadi (bepul, bir bosishda).
O'girish faqat o'zbek-lotin abzaslariga tegadi: ruscha/inglizcha abzaslar, kirill yozuvi, URL, e-mail, DOI va
inglizcha so'zlar (w, th, c harflari bor) o'zgarmaydi. Word'dagi formatlash (qalin, kursiv, snoska, jadval) saqlanadi.
"""
from __future__ import annotations

import io
import logging
import os
import re

log = logging.getLogger(__name__)

_APOS = "'‘’ʻʼ`´′‛"
_MAP_OG = {"O": "Ö", "o": "ö", "G": "Ğ", "g": "ğ"}
_HIMOYA = re.compile(r"(https?://\S+|www\.\S+|\S+@\S+\.\S+|\b10\.\d{4,}/\S+)", re.I)
_SOZ = re.compile(rf"[A-Za-z{re.escape(_APOS)}]+")
_XORIJIY = re.compile(r"w|th|c(?!h)|ph|ck|qu", re.I)
_EN_STOP = {"the", "and", "of", "in", "to", "for", "with", "is", "are", "on", "by", "from", "as", "an", "this",
            "that", "which", "be", "at", "or", "was", "were", "has", "have", "its", "their", "between", "into",
            "how", "what", "it", "not", "can", "will", "these", "than", "our"}
_UZ_OXIR = re.compile(r"(lar|ning|dagi|lari|ini|ida|idan|ga|da|dan|ni|lik|chi|gan|moq|di|ish|ib|siz|li|imiz|"
                      r"ingiz|mas|ydi|adi|gani|dir|cha|ka|qa)$")
_OG = re.compile(rf"[OoGg][{re.escape(_APOS)}]")

QONUN = "O‘RQ-1184-son Qonun (21.10.2026), 2027-yil 22-apreldan kuchga kiradi"


# ═══════════════════════════════════════════════
# MATNNI O'GIRISH
# ═══════════════════════════════════════════════
def _himoya(s: str) -> list:
    """O'zgartirilmaydigan belgilar: URL, e-mail, DOI va inglizcha ko'rinishdagi so'zlar."""
    p = [False] * len(s)
    for m in _HIMOYA.finditer(s):
        for i in range(m.start(), m.end()):
            p[i] = True
    for m in _SOZ.finditer(s):
        w = m.group(0).strip(_APOS)
        if w and (_XORIJIY.search(w) or w.lower() in _EN_STOP):
            for i in range(m.start(), m.end()):
                p[i] = True
    return p


def belgilar(s: str) -> list:
    """Har bir kirish belgisi uchun chiqish matni (uzunligi len(s)): digrafning ikkinchi belgisi '' bo'ladi —
    Word'da matn bir necha bo'lakka (run) bo'lingan bo'lsa ham formatlash joyida qoladi."""
    out = list(s)
    if not s:
        return out
    prot = _himoya(s)
    n, i = len(s), 0
    while i < n:
        if prot[i]:
            i += 1
            continue
        ch = s[i]
        nx = s[i + 1] if i + 1 < n else ""
        if ch in _MAP_OG and nx and nx in _APOS and not prot[i + 1]:
            oldin = s[i - 1] if i else ""
            keyin = s[i + 2] if i + 2 < n else ""
            if oldin.isalpha() or keyin.isalpha():
                out[i], out[i + 1] = _MAP_OG[ch], ""
                i += 2
                continue
        if ch in "SsCc" and nx in ("h", "H") and not prot[i + 1]:
            yangi = {"s": "ş", "c": "ç"}[ch.lower()]
            out[i], out[i + 1] = (yangi.upper() if ch.isupper() else yangi), ""
            i += 2
            continue
        i += 1
    return out


def matn(s: str) -> str:
    """Bitta o'zbek-lotin matnini yangi alifboga o'giradi."""
    return "".join(belgilar(s or ""))


_EN_SOZ = {"english", "research", "language", "languages", "study", "studies", "journal", "press", "university",
           "vol", "pp", "approach", "analysis", "new", "york", "london", "oxford", "cambridge", "springer",
           "routledge", "sage", "elsevier", "wiley", "handbook", "review", "theory", "practice", "policy", "economic",
           "economics", "social", "global", "digital", "public", "human", "linguistics", "process", "issues",
           "problems", "role", "use", "using", "based", "case", "evidence", "impact", "effect", "effects", "model",
           "models", "students", "school", "schools", "teacher", "teachers", "history", "culture", "data", "big",
           "smart", "online", "open", "access", "press", "ed", "eds", "et", "al"}
_EN_OXIR = re.compile(r"(tion|tions|sion|ment|ments|ness|ity|ies|ship|ing|ed)$")


def _ball(t: str) -> tuple:
    """(o'zbekcha, inglizcha) so'zlar soni — abzas tilini aniqlash uchun."""
    uz = en = 0
    for w in _SOZ.findall(t):
        wl = w.lower().strip(_APOS)
        if not wl:
            continue
        if wl in _EN_STOP or wl in _EN_SOZ or _XORIJIY.search(wl):
            en += 1
        elif _EN_OXIR.search(wl) and not re.search(r"(ning|ed)$", wl) or re.search(r"[^aeiou]ed$", wl) and len(wl) > 5:
            en += 1
        elif _OG.search(w):
            uz += 2
        elif re.search(r"[qx]|sh|ch", wl) or (len(wl) > 3 and _UZ_OXIR.search(wl)):
            uz += 1
    return uz, en


def _kirill_kop(t: str) -> bool:
    kir = sum(1 for c in t if "Ѐ" <= c <= "ӿ")
    lot = sum(1 for c in t if c.isascii() and c.isalpha())
    return kir > lot


# ═══════════════════════════════════════════════
# WORD / POWERPOINT
# ═══════════════════════════════════════════════
def paket(package, dry: bool = False) -> int:
    """Hujjat paketidagi o'zbek-lotin abzaslarini yangi alifboga o'giradi. O'zgargan harflar sonini qaytaradi
    (dry=True — faqat sanaydi)."""
    import uz_apostrof as U
    from lxml import etree
    ildizlar, blob_qism = list(U._qismlar(package)), []
    for part in package.iter_parts():                # o'qilgan hujjatda snoska/izohlar oddiy (blob) qism bo'ladi
        if getattr(part, "_element", None) is None and str(getattr(part, "content_type", "")).endswith(
                ("footnotes+xml", "endnotes+xml", "comments+xml")):
            try:
                el = etree.fromstring(part.blob)
                ildizlar.append(el)
                blob_qism.append((part, el))
            except Exception:
                pass
    bloklar = [ts for el in ildizlar for ts in U._paragraflar(el)]
    matnlar = ["".join(t.text or "" for t in ts) for ts in bloklar]
    uz_jami = en_jami = 0
    for m in matnlar:
        u, e = _ball(m)
        uz_jami += u > e
        en_jami += e > u
    hujjat_uz = uz_jami > en_jami or U.ozbekchami("".join(matnlar))
    if not hujjat_uz and uz_jami == 0:
        return 0
    n = 0
    for ts, m in zip(bloklar, matnlar):
        if not m or _kirill_kop(m):
            continue
        u, e = _ball(m)
        if not (u > e or (u == e and hujjat_uz)):
            continue
        out = belgilar(m)
        ozg = sum(1 for a, b in zip(m, out) if a != b)
        if not ozg:
            continue
        n += ozg
        if dry:
            continue
        pos = 0
        for t in ts:
            s = t.text or ""
            t.text = "".join(out[pos:pos + len(s)])
            pos += len(s)
    if n and not dry:
        for part, el in blob_qism:
            part._blob = etree.tostring(el, xml_declaration=True, encoding="UTF-8", standalone=True)
    return n


def _ochish(data: bytes, ext: str):
    if ext == ".docx":
        import docx
        d = docx.Document(io.BytesIO(data))
        return d, d.part.package
    if ext == ".pptx":
        import pptx
        p = pptx.Presentation(io.BytesIO(data))
        return p, p.part.package
    raise ValueError(ext)


def fayl(data: bytes, ext: str) -> bytes | None:
    """.docx/.pptx baytlari → yangi alifbodagi nusxa (o'zgarish bo'lmasa None)."""
    obj, pkg = _ochish(data, ext.lower())
    if not paket(pkg):
        return None
    buf = io.BytesIO()
    obj.save(buf)
    return buf.getvalue()


def ozbekchami(data: bytes, ext: str) -> bool:
    """Hujjatda yangi alifboga o'giriladigan o'zbekcha matn yetarlimi (tugma ko'rsatish uchun)."""
    try:
        _, pkg = _ochish(data, ext.lower())
        return paket(pkg, dry=True) >= 5
    except Exception:
        return False


# ═══════════════════════════════════════════════
# FOYDALANUVCHI SOZLAMASI
# ═══════════════════════════════════════════════
_A: dict = {}

T = {
    "uz": dict(
        btn="🔤 Yangi alifboda olish (Ö Ğ Ş Ç)",
        done=("🔤 <b>Yangi o‘zbek alifbosida</b> (Ö, Ğ, Ş, Ç)\n<i>{q}</i>\n\n"
              "Barcha hujjatlar avtomatik shu alifboda kelsin desangiz — /alifbo"),
        menu=("🔤 <b>O‘zbek alifbosi</b>\n\n"
              "Yangi alifbo: <b>o‘ → ö, g‘ → ğ, sh → ş, ch → ç</b> (ng va tutuq belgisi ’ saqlanadi).\n"
              "<i>{q}</i>\n\n"
              "Hozirgi tanlov: <b>{x}</b>\n\n"
              "«Yangi alifbo»ni tanlasangiz, o‘zbekcha Word va PowerPoint hujjatlar (kurs ishi, mustaqil ish, "
              "referat, maqola, tezis, taqdimot va boshqalar) yangi alifboda yuboriladi. Joriy alifboda "
              "qolsangiz ham har bir hujjat ostida «🔤 Yangi alifboda olish» tugmasi bo‘ladi."),
        joriy="Joriy alifbo (O‘ G‘ Sh Ch)", yangi="Yangi alifbo (Ö Ğ Ş Ç)",
        set_yangi="✅ Endi o‘zbekcha hujjatlar yangi alifboda (Ö Ğ Ş Ç) yuboriladi.",
        set_joriy="✅ Hujjatlar joriy alifboda (O‘ G‘ Sh Ch) yuboriladi.",
        yoq="Faylni qayta o‘qib bo‘lmadi. Hujjatni qaytadan yarating.", bosh="O‘zgartiriladigan o‘zbekcha matn topilmadi.",
        kabinet="🔤 Alifbo: {x}"),
    "ru": dict(
        btn="🔤 В новом алфавите (Ö Ğ Ş Ç)",
        done=("🔤 <b>Новый узбекский алфавит</b> (Ö, Ğ, Ş, Ç)\n<i>{q}</i>\n\n"
              "Чтобы все документы приходили в новом алфавите — /alifbo"),
        menu=("🔤 <b>Узбекский алфавит</b>\n\nНовый алфавит: <b>o‘ → ö, g‘ → ğ, sh → ş, ch → ç</b>.\n<i>{q}</i>\n\n"
              "Сейчас выбрано: <b>{x}</b>\n\nПри выборе нового алфавита узбекские документы Word и PowerPoint "
              "будут приходить в новом алфавите. Иначе под каждым документом будет кнопка «🔤 В новом алфавите»."),
        joriy="Текущий (O‘ G‘ Sh Ch)", yangi="Новый (Ö Ğ Ş Ç)",
        set_yangi="✅ Узбекские документы будут приходить в новом алфавите.",
        set_joriy="✅ Документы будут приходить в текущем алфавите.",
        yoq="Не удалось прочитать файл. Создайте документ заново.", bosh="Узбекский текст для замены не найден.",
        kabinet="🔤 Алфавит: {x}"),
    "en": dict(
        btn="🔤 Get in new alphabet (Ö Ğ Ş Ç)",
        done=("🔤 <b>New Uzbek alphabet</b> (Ö, Ğ, Ş, Ç)\n<i>{q}</i>\n\n"
              "To receive all documents in the new alphabet — /alifbo"),
        menu=("🔤 <b>Uzbek alphabet</b>\n\nNew alphabet: <b>o‘ → ö, g‘ → ğ, sh → ş, ch → ç</b>.\n<i>{q}</i>\n\n"
              "Current choice: <b>{x}</b>\n\nWith the new alphabet, Uzbek Word and PowerPoint documents are sent in "
              "the new script. Otherwise every Uzbek document gets a «🔤 Get in new alphabet» button."),
        joriy="Current (O‘ G‘ Sh Ch)", yangi="New (Ö Ğ Ş Ç)",
        set_yangi="✅ Uzbek documents will be sent in the new alphabet.",
        set_joriy="✅ Documents will be sent in the current alphabet.",
        yoq="Could not read the file. Please create the document again.", bosh="No Uzbek text to convert.",
        kabinet="🔤 Alphabet: {x}"),
}
QONUN_T = {"uz": QONUN, "ru": "Закон ЗРУ-1184 от 21.10.2026, вступает в силу 22 апреля 2027 г.",
           "en": "Law No. 1184 of 21.10.2026, in force from 22 April 2027"}


def _til(cid) -> str:
    try:
        t = _A["til_of"](int(cid))
    except Exception:
        t = "uz"
    return t if t in T else "uz"


def _t(cid, k, **kw) -> str:
    return T[_til(cid)][k].format(q=QONUN_T[_til(cid)], **kw)


def tanlov(uid) -> str:
    try:
        return (_A["get_db"]().get("user_alifbo") or {}).get(str(uid), "joriy")
    except Exception:
        return "joriy"


def tanla(uid, qiymat: str) -> None:
    with _A["db_lock"]:
        d = _A["get_db"]().setdefault("user_alifbo", {})
        if qiymat == "yangi":
            d[str(uid)] = "yangi"
        else:
            d.pop(str(uid), None)
    try:
        _A["mark_dirty"]()
    except Exception:
        pass


def kabinet_tugma(uid):
    from telebot.types import InlineKeyboardButton
    x = _t(uid, "yangi" if tanlov(uid) == "yangi" else "joriy")
    return InlineKeyboardButton(_t(uid, "kabinet", x=x.split(" (")[0]), callback_data="alf_menu")


def _menu_kb(uid):
    from telebot.types import InlineKeyboardButton, InlineKeyboardMarkup
    y = tanlov(uid) == "yangi"
    kb = InlineKeyboardMarkup(row_width=1)
    kb.add(InlineKeyboardButton(("✅ " if y else "") + _t(uid, "yangi"), callback_data="alf_set_yangi"),
           InlineKeyboardButton(("✅ " if not y else "") + _t(uid, "joriy"), callback_data="alf_set_joriy"))
    return kb


def menu(cid) -> None:
    x = _t(cid, "yangi" if tanlov(cid) == "yangi" else "joriy")
    _A["bot"].send_message(cid, _t(cid, "menu", x=x), parse_mode="HTML", reply_markup=_menu_kb(cid))


# ═══════════════════════════════════════════════
# YUBORISH ILMOG'I (send_document)
# ═══════════════════════════════════════════════
def _ext(document, k) -> tuple:
    nom = k.get("visible_file_name") or os.path.basename(str(getattr(document, "name", "") or ""))
    return nom, os.path.splitext(nom)[1].lower()


def _tugma_qosh(chat_id, k) -> None:
    from telebot.types import InlineKeyboardButton, InlineKeyboardMarkup
    rm = k.get("reply_markup")
    if rm is None:
        rm = InlineKeyboardMarkup()
    elif not isinstance(rm, InlineKeyboardMarkup):
        return
    if any(getattr(b, "callback_data", "") == "alf_q" for row in rm.keyboard for b in row):
        return
    rm.keyboard.append([InlineKeyboardButton(_t(chat_id, "btn"), callback_data="alf_q")])
    k["reply_markup"] = rm


def _tayyorla(chat_id, document, a, k):
    if a or not hasattr(document, "read") or getattr(document, "_alifbo", False):
        return document
    try:
        if int(chat_id) <= 0:
            return document
    except Exception:
        return document
    nom, ext = _ext(document, k)
    if ext not in (".docx", ".pptx"):
        return document
    pos = document.tell()
    data = document.read()
    document.seek(pos)
    if tanlov(chat_id) == "yangi":
        yangi = fayl(data, ext)
        if not yangi:
            return document
        buf = io.BytesIO(yangi)
        buf.name = nom
        buf._alifbo = True
        k["visible_file_name"] = nom
        return buf
    if _A.get("tugma", True) and ozbekchami(data, ext):
        _tugma_qosh(chat_id, k)
    return document


def install_send_hook(bot) -> None:
    if getattr(bot.send_document, "_alifbo_hook", False):
        return
    orig = bot.send_document

    def send_document(chat_id, document, *a, **k):
        try:
            document = _tayyorla(chat_id, document, a, k)
        except Exception as e:
            log.warning(f"[ALIFBO] {chat_id}: {e}")
        return orig(chat_id, document, *a, **k)

    send_document._alifbo_hook = True
    bot.send_document = send_document


# ═══════════════════════════════════════════════
# RO'YXATDAN O'TKAZISH
# ═══════════════════════════════════════════════
def setup(**api) -> None:
    _A.update(api)


def register(bot) -> None:
    _A["bot"] = bot
    install_send_hook(bot)

    @bot.message_handler(commands=["alifbo", "alphabet"])
    def _cmd(msg):
        menu(msg.chat.id)

    @bot.callback_query_handler(func=lambda c: (c.data or "") in ("alf_menu", "alf_set_yangi", "alf_set_joriy"))
    def _cb_menu(call):
        cid = call.message.chat.id
        try:
            bot.answer_callback_query(call.id)
        except Exception:
            pass
        if call.data == "alf_menu":
            menu(cid)
            return
        q = "yangi" if call.data == "alf_set_yangi" else "joriy"
        tanla(cid, q)
        try:
            bot.edit_message_reply_markup(cid, call.message.message_id, reply_markup=_menu_kb(cid))
        except Exception:
            pass
        bot.send_message(cid, _t(cid, "set_" + q), parse_mode="HTML")
        try:
            _A["log_action"](uid=cid, full_name="", username="", til=_til(cid), action_type="🔤 Alifbo",
                             content=f"Tanlov: {q}")
        except Exception:
            pass

    @bot.callback_query_handler(func=lambda c: (c.data or "") == "alf_q")
    def _cb_q(call):
        cid = call.message.chat.id
        d = getattr(call.message, "document", None)
        if not d:
            try:
                bot.answer_callback_query(call.id, _t(cid, "yoq"), show_alert=True)
            except Exception:
                pass
            return
        try:
            bot.answer_callback_query(call.id, "🔤 ...")
        except Exception:
            pass
        nom = d.file_name or "hujjat.docx"
        stem, ext = os.path.splitext(nom)
        try:
            data = bot.download_file(bot.get_file(d.file_id).file_path)
            yangi = fayl(data, ext.lower())
        except Exception as e:
            log.warning(f"[ALIFBO] {cid} o'girish: {e}")
            bot.send_message(cid, _t(cid, "yoq"))
            return
        if not yangi:
            bot.send_message(cid, _t(cid, "bosh"))
            return
        buf = io.BytesIO(yangi)
        buf._alifbo = True
        stem = re.sub(r"_yangi_alifbo$", "", stem)
        bot.send_document(cid, buf, visible_file_name=f"{stem}_yangi_alifbo{ext}", caption=_t(cid, "done"),
                          parse_mode="HTML", tahrirsiz=True)   # ✏️ tahrir — asl natija ostida (hisob o'sha yerda)
        try:
            _A["log_action"](uid=cid, full_name="", username="", til=_til(cid), action_type="🔤 Yangi alifbo",
                             content=nom)
        except Exception:
            pass
