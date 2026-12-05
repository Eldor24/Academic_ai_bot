"""
kuzatuv.py — foydalanuvchilar holati, kelish manbai va referallar (admin uchun)
═══════════════════════════════════════════════════════════════════
Har bir foydalanuvchi uchun users_db["kuzatuv"][uid] da saqlanadi:
  • oxirgi ism va username (o'zgarsa — tarixi bilan), Telegram tili, Premium, birinchi va oxirgi faollik;
  • holat: faol / bloklagan / o'chirilgan (akkaunt o'chirilgan) / topilmadi / noma'lum;
    bloklagan vaqti — Telegram «my_chat_member» xabaridan aniq vaqt, yoki xabar yuborishda aniqlangan vaqt;
  • kelish manbai: referal (kim taklif qilgan), maxsus havola (start=parametr) yoki oddiy /start.
ID raqam hech qachon o'zgarmaydi — username o'zgarsa ham ma'lumot shu ID bo'yicha yangilanib boradi.

Admin buyruqlari:
  /holatlar            — faol/bloklagan statistikasi, «Hammasini tekshirish», ro'yxatni yuklab olish (CSV/Excel)
  /user <id|@username> — to'liq ma'lumot (eski /userinfo ham shu kartani ko'rsatadi)
  /referallar <id>     — shu foydalanuvchi taklif qilgan odamlar ro'yxati
Yangi foydalanuvchi kelganda adminga batafsil xabar boradi (qayerdan kelgani bilan).
«Hammasini tekshirish» har bir foydalanuvchiga ko'rinmas «yozmoqda...» signalini (sendChatAction) yuboradi:
xabar yuborilmaydi, lekin Telegram bloklaganlarni aniq qaytaradi.
"""
from __future__ import annotations

import csv
import datetime as _dt
import html
import io
import logging
import threading
import time

from telebot.apihelper import ApiTelegramException
from telebot.types import InlineKeyboardButton, InlineKeyboardMarkup

log = logging.getLogger(__name__)
_A: dict = {}
_TZ = _dt.timezone(_dt.timedelta(hours=5))          # Toshkent
_SCAN_LOCK = threading.Lock()

HOLAT_NOM = {
    "faol": "✅ Faol (xabarlarni qabul qiladi)",
    "bloklagan": "⛔ Botni bloklagan",
    "ochirilgan": "🗑 Telegram akkaunti o'chirilgan",
    "topilmadi": "❔ Chat topilmadi (botni hech ishga tushirmagan)",
    "nomalum": "⏳ Noma'lum (hali tekshirilmagan)",
}
HOLAT_QISQA = {"faol": "✅ faol", "bloklagan": "⛔ bloklagan", "ochirilgan": "🗑 o'chirilgan",
               "topilmadi": "❔ topilmadi", "nomalum": "⏳ noma'lum"}


def esc(s) -> str:
    return html.escape(str(s if s is not None else ""), quote=False)


def vaqt(ts) -> str:
    try:
        return _dt.datetime.fromtimestamp(float(ts), _TZ).strftime("%d.%m.%Y %H:%M")
    except Exception:
        return "—"


def oldin(ts) -> str:
    try:
        s = int(time.time() - float(ts))
    except Exception:
        return ""
    if s < 60:
        return "hozirgina"
    if s < 3600:
        return f"{s // 60} daqiqa oldin"
    if s < 86400:
        return f"{s // 3600} soat oldin"
    return f"{s // 86400} kun oldin"


# ═══════════════════════════════════════════════
# MA'LUMOTLAR
# ═══════════════════════════════════════════════
def _db():
    return _A["get_db"]()


def _kz() -> dict:
    return _db().setdefault("kuzatuv", {})


def _rec(uid) -> dict:
    """Yozuvni oladi/yaratadi (chaqiruvchi db_lock ichida bo'lishi kerak)."""
    return _kz().setdefault(str(uid), {"holat": "nomalum"})


def _dirty():
    try:
        _A["mark_dirty"]()
    except Exception:
        pass


def kuzat(user, ts: float | None = None, faol: bool = True) -> None:
    """Kelgan har bir xabar/tugmadan: oxirgi ism, username (tarix bilan), oxirgi faollik."""
    if user is None or getattr(user, "is_bot", False):
        return
    ts = ts or time.time()
    uid = int(user.id)
    ism = " ".join(x for x in (user.first_name, user.last_name) if x).strip() or "Ism yo'q"
    un = f"@{user.username}" if user.username else ""
    with _A["db_lock"]:
        r = _rec(uid)
        r.setdefault("birinchi", ts)
        r["oxirgi"] = ts
        if r.get("ism") != ism:
            if r.get("ism"):
                r.setdefault("ism_tarix", []).append([r["ism"], ts])
                r["ism_tarix"] = r["ism_tarix"][-10:]
            r["ism"] = ism
        if r.get("username", None) != un:
            if "username" in r:
                r.setdefault("un_tarix", []).append([r.get("username") or "—", ts])
                r["un_tarix"] = r["un_tarix"][-10:]
            r["username"] = un
        if getattr(user, "language_code", None):
            r["til_kodi"] = user.language_code
        if getattr(user, "is_premium", None):
            r["premium"] = True
        ui = _db().setdefault("users_info", {}).setdefault(str(uid), {})
        ui["ism"], ui["username"] = ism, (un or "Mavjud emas")     # boshqa admin buyruqlari ham oxirgisini ko'rsin
        if faol and r.get("holat") != "faol":
            if r.get("holat") == "bloklagan":
                r["blokdan_chiqdi"] = ts
            r["holat"], r["holat_vaqt"] = "faol", ts
    _dirty()


def yangila(uid: int) -> bool:
    """Telegram'dan HOZIRGI ism va username'ni so'rab oladi (getChat). Foydalanuvchi botga yozmasa ham
    username o'zgargani ko'rinadi. Holatni o'zgartirmaydi. Muvaffaqiyatli bo'lsa True."""
    try:
        ch = _A["bot"].get_chat(int(uid))
    except ApiTelegramException as e:
        h = xato_holati(e)
        if h in ("ochirilgan", "topilmadi"):
            holat_belgila(int(uid), h, manba="tekshiruv", xato=str(e.description))
        return False
    except Exception:
        return False
    if getattr(ch, "type", "private") != "private":
        return False

    class _U:                                        # kuzat() kutgan ko'rinish
        id = ch.id; is_bot = False; first_name = ch.first_name; last_name = ch.last_name
        username = ch.username; language_code = None; is_premium = None
    with _A["db_lock"]:
        old = dict(_kz().get(str(uid)) or {})
    kuzat(_U, faol=False)
    with _A["db_lock"]:                              # getChat faollik emas — vaqtlarni tiklaymiz
        r = _rec(uid)
        for k in ("oxirgi", "birinchi"):
            if old.get(k):
                r[k] = old[k]
            else:
                r.pop(k, None)
        r["yangilandi"] = time.time()
    return True


def holat_belgila(uid: int, h: str, ts: float | None = None, manba: str = "", xato: str = "") -> str | None:
    """Holatni o'zgartiradi. Oldingi holatni qaytaradi (o'zgarmagan bo'lsa None)."""
    ts = ts or time.time()
    with _A["db_lock"]:
        r = _rec(uid)
        old = r.get("holat", "nomalum")
        r["tekshirildi"] = ts
        if old == h:
            return None
        r["holat"], r["holat_vaqt"] = h, ts
        if h == "bloklagan":
            r["blok_vaqt"], r["blok_manba"] = ts, manba or "aniqlandi"
        elif h == "faol" and old == "bloklagan":
            r["blokdan_chiqdi"] = ts
        if xato:
            r["xato"] = xato[:200]
    _dirty()
    return old


def xato_holati(e: Exception) -> str | None:
    if not isinstance(e, ApiTelegramException):
        return None
    d = str(getattr(e, "description", "") or e).lower()
    if e.error_code == 403:
        if "deactivated" in d:
            return "ochirilgan"
        if "blocked" in d:
            return "bloklagan"
        if "initiate" in d:
            return "topilmadi"
    if e.error_code == 400 and "chat not found" in d:
        return "topilmadi"
    return None


def taklif_qilgan(uid) -> int | None:
    """Kim taklif qilgan: avval saqlangan manba, bo'lmasa referallar ro'yxatidan (eski foydalanuvchilar)."""
    m = (_kz().get(str(uid)) or {}).get("manba") or {}
    if m.get("ref"):
        return int(m["ref"])
    for k, v in (_db().get("referrals") or {}).items():
        if isinstance(v, list) and int(uid) in v:
            try:
                return int(k)
            except Exception:
                return None
    return None


def taklif_qilganlari(uid) -> list:
    return list((_db().get("referrals") or {}).get(str(uid), []) or [])


def _info(uid) -> dict:
    """Ism/username/holat — kuzatuv, bo'lmasa users_info dan."""
    db = _db()
    r = dict((db.get("kuzatuv") or {}).get(str(uid)) or {})
    ui = (db.get("users_info") or {}).get(str(uid)) or {}
    r.setdefault("ism", ui.get("ism") or "Noma'lum")
    if not r.get("username"):
        u = ui.get("username") or ""
        r["username"] = "" if u in ("Mavjud emas", "—") else u
    r.setdefault("holat", "nomalum")
    r["reg_date"] = ui.get("reg_date", "")
    ls = (db.get("last_seen") or {}).get(str(uid))
    if ls and float(ls) > float(r.get("oxirgi") or 0):
        r["oxirgi"] = float(ls)
    return r


def qisqa(uid) -> str:
    i = _info(uid)
    return f"{esc(i['ism'])} ({esc(i['username'] or 'username yo‘q')}, <code>{uid}</code>)"


def uid_top(q: str) -> int | None:
    q = (q or "").strip()
    if q.lstrip("-").isdigit():
        return int(q)
    un = q.lstrip("@").lower()
    if not un:
        return None
    db = _db()
    for k, r in (db.get("kuzatuv") or {}).items():
        if (r.get("username") or "").lstrip("@").lower() == un:
            return int(k)
    for k, r in (db.get("kuzatuv") or {}).items():
        if any((u or "").lstrip("@").lower() == un for u, _ in r.get("un_tarix") or []):
            return int(k)
    for k, r in (db.get("users_info") or {}).items():
        if (r.get("username") or "").lstrip("@").lower() == un:
            return int(k)
    return None


# ═══════════════════════════════════════════════
# YANGI FOYDALANUVCHI XABARI
# ═══════════════════════════════════════════════
def yangi_foydalanuvchi(user, start_param: str = "", ref_uid: int | None = None, ref_ok: bool = False,
                        ref_bonus: int = 0) -> None:
    """/start da yangi foydalanuvchi: manbani saqlaydi va adminga batafsil xabar yuboradi."""
    uid = int(user.id)
    ts = time.time()
    kuzat(user, ts)
    if start_param.startswith("ref_") and ref_uid:
        manba = {"tur": "referal", "ref": ref_uid, "hisoblandi": bool(ref_ok)}
    elif start_param:
        manba = {"tur": "havola", "param": start_param[:64]}
    else:
        manba = {"tur": "oddiy"}
    manba["vaqt"] = ts
    with _A["db_lock"]:
        _rec(uid)["manba"] = manba
        jami = len(_db().get("all_users") or [])
    _dirty()

    i = _info(uid)
    qator = [f"🆕 <b>Yangi foydalanuvchi</b> (jami: {jami})", "",
             f"👤 <b>{esc(i['ism'])}</b>",
             f"🔗 {esc(i['username']) if i['username'] else 'username yo‘q'}",
             f"🆔 <code>{uid}</code>"]
    if i.get("til_kodi"):
        qator.append(f"🌐 Telegram tili: {esc(i['til_kodi'])}" + ("  ⭐ Premium" if i.get("premium") else ""))
    qator.append(f"🕐 {vaqt(ts)}")
    qator.append("")
    kb = InlineKeyboardMarkup(row_width=1)
    kb.add(InlineKeyboardButton("👤 Batafsil ma'lumot", callback_data=f"kz_u_{uid}"))
    if manba["tur"] == "referal":
        with _A["db_lock"]:
            n = len(taklif_qilganlari(ref_uid))
        qator.append("📥 <b>Qayerdan:</b> 👥 referal havola orqali")
        qator.append(f"🤝 Taklif qilgan: {qisqa(ref_uid)}")
        qator.append(f"📊 U taklif qilganlar jami: <b>{n} ta</b>")
        if ref_ok:
            qator.append(f"🎁 Taklif qilganga bonus: <b>+{ref_bonus:,} so'm</b>".replace(",", " "))
        else:
            sabab = ("o'zini o'zi taklif qilgan" if ref_uid == uid else
                     "taklif qilgan odam ban qilingan" if ref_uid in (_db().get("banned_users") or []) else
                     "taklif qilgan odam botda yo'q" if ref_uid not in (_db().get("all_users") or []) else
                     "takroriy (oldin boshqa havoladan hisoblangan)")
            qator.append(f"⚠️ Referal hisoblanmadi: {sabab}")
        kb.add(InlineKeyboardButton("🤝 Taklif qilgan kishi", callback_data=f"kz_u_{ref_uid}"),
               InlineKeyboardButton("👥 Uning referallari", callback_data=f"kz_r_{ref_uid}"))
    elif manba["tur"] == "havola":
        qator.append(f"📥 <b>Qayerdan:</b> 🔗 maxsus havola — <code>start={esc(manba['param'])}</code>")
    else:
        qator.append("📥 <b>Qayerdan:</b> 🔎 oddiy /start (qidiruv, kanal yoki to'g'ridan-to'g'ri havola)")
    try:
        _A["bot"].send_message(_A["admin_id"], "\n".join(qator), parse_mode="HTML", reply_markup=kb)
    except Exception as e:
        log.warning(f"[KUZATUV] yangi foydalanuvchi xabari: {e}")


# ═══════════════════════════════════════════════
# KARTA (/user)
# ═══════════════════════════════════════════════
def karta(uid: int) -> tuple:
    yangila(uid)                                     # username/ism — Telegram'dagi hozirgi holati
    db = _db()
    with _A["db_lock"]:
        i = _info(uid)
        bor = uid in (db.get("all_users") or [])
        coins = (db.get("coins") or {}).get(str(uid), 0)
        docs = (db.get("docs_count") or {}).get(str(uid), 0)
        til = (db.get("user_til") or {}).get(str(uid), "—")
        ban = uid in (db.get("banned_users") or [])
        ref = taklif_qilgan(uid)
        refs = taklif_qilganlari(uid)
        xarid = (db.get("xaridlar_jami") or {}).get(str(uid), 0)
    if not bor and not i.get("birinchi"):
        return f"❔ <code>{uid}</code> — bunday foydalanuvchi botda topilmadi.", None
    h = i.get("holat", "nomalum")
    q = [f"🔍 <b>Foydalanuvchi ma'lumotlari</b>", "═" * 24,
         f"🆔 ID: <code>{uid}</code>  <i>(o'zgarmaydi)</i>",
         f"👤 Ism: <b>{esc(i['ism'])}</b>",
         f"🔗 Username: {esc(i['username']) if i['username'] else 'yo‘q'}"]
    if i.get("yangilandi"):
        q.append(f"   <i>(Telegram'dan olindi: {vaqt(i['yangilandi'])})</i>")
    if i.get("un_tarix"):
        q.append("   ↳ oldingi: " + ", ".join(f"{esc(u)} ({vaqt(t)[:10]} gacha)" for u, t in i["un_tarix"][-5:]))
    if i.get("ism_tarix"):
        q.append("   ↳ oldingi ism: " + ", ".join(esc(u) for u, _ in i["ism_tarix"][-3:]))
    q += ["─" * 24, f"📶 Holat: <b>{HOLAT_NOM.get(h, h)}</b>"]
    if h == "bloklagan" and i.get("blok_vaqt"):
        aniq = "Telegram xabari bo'yicha aniq vaqt" if i.get("blok_manba") == "telegram" else \
            "xabar yuborishda aniqlangan vaqt — bloklash undan oldin bo'lgan"
        q.append(f"⛔ Bloklagan: <b>{vaqt(i['blok_vaqt'])}</b> ({oldin(i['blok_vaqt'])})\n   <i>{aniq}</i>")
    elif i.get("holat_vaqt") and h != "faol":
        q.append(f"🕐 Holat aniqlangan: {vaqt(i['holat_vaqt'])}")
    if i.get("blokdan_chiqdi"):
        q.append(f"🔓 Blokdan chiqargan: {vaqt(i['blokdan_chiqdi'])}")
    if i.get("tekshirildi"):
        q.append(f"🔎 Oxirgi tekshiruv: {vaqt(i['tekshirildi'])}")
    q.append(f"🕐 Oxirgi faollik: <b>{vaqt(i['oxirgi']) if i.get('oxirgi') else '—'}</b>"
             + (f" ({oldin(i['oxirgi'])})" if i.get("oxirgi") else ""))
    reg = vaqt(i["birinchi"]) if i.get("birinchi") else (i.get("reg_date") or "—")
    q.append(f"📅 Botga kelgan: {reg}")
    m = i.get("manba") or {}
    q.append("─" * 24)
    if ref:
        q.append(f"📥 Qayerdan: 👥 referal — taklif qilgan: {qisqa(ref)}")
    elif m.get("tur") == "havola":
        q.append(f"📥 Qayerdan: 🔗 havola <code>start={esc(m.get('param'))}</code>")
    elif m.get("tur") == "oddiy":
        q.append("📥 Qayerdan: 🔎 oddiy /start")
    else:
        q.append("📥 Qayerdan: — (kuzatuvdan oldin kelgan, referal emas)")
    q.append(f"👥 U taklif qilganlar: <b>{len(refs)} ta</b>")
    q += ["─" * 24,
          f"💰 Balans: <b>{coins:,} so'm</b>".replace(",", " "),
          f"💳 Jami to'lovlari: {xarid:,} so'm".replace(",", " "),
          f"📄 Hujjatlar: {docs} ta",
          f"🌐 Bot tili: {til}" + (f" | Telegram tili: {esc(i['til_kodi'])}" if i.get("til_kodi") else "")
          + ("  ⭐ Premium" if i.get("premium") else "")]
    if ban:
        q.append("🚫 <b>BAN qilingan</b>")
    kb = InlineKeyboardMarkup(row_width=2)
    btn = [InlineKeyboardButton("🔄 Holatini tekshirish", callback_data=f"kz_t_{uid}")]
    if refs:
        btn.append(InlineKeyboardButton(f"👥 Referallari ({len(refs)})", callback_data=f"kz_r_{uid}"))
    if ref:
        btn.append(InlineKeyboardButton("🤝 Taklif qilgan kishi", callback_data=f"kz_u_{ref}"))
    kb.add(*btn)
    return "\n".join(q), kb


def referallar_matn(uid: int) -> tuple:
    with _A["db_lock"]:
        refs = taklif_qilganlari(uid)
    for r in refs[-40:]:                             # usernamelar hozirgi holatda bo'lsin
        yangila(r)
    with _A["db_lock"]:
        rows = [(r, _info(r)) for r in refs]
    if not rows:
        return f"👥 {qisqa(uid)} hali hech kimni taklif qilmagan.", None
    son = {}
    for _, i in rows:
        son[i["holat"]] = son.get(i["holat"], 0) + 1
    q = [f"👥 <b>{qisqa(uid)} taklif qilganlar: {len(rows)} ta</b>",
         " | ".join(f"{HOLAT_QISQA.get(k, k)}: {v}" for k, v in son.items()), ""]
    for n, (r, i) in enumerate(rows[-60:], max(1, len(rows) - 59)):
        q.append(f"{n}. {esc(i['ism'])} {esc(i['username'])} <code>{r}</code> — {HOLAT_QISQA.get(i['holat'], '')}"
                 + (f", {vaqt(i['birinchi'])[:10]}" if i.get("birinchi") else ""))
    if len(rows) > 60:
        q.insert(3, f"<i>(oxirgi 60 tasi; to'liq ro'yxat — /holatlar → «Ro'yxatni yuklab olish»)</i>")
    kb = InlineKeyboardMarkup()
    kb.add(InlineKeyboardButton("👤 Taklif qilgan kishi kartasi", callback_data=f"kz_u_{uid}"))
    return "\n".join(q)[:4000], kb


# ═══════════════════════════════════════════════
# HOLATLAR: STATISTIKA, TEKSHIRUV, RO'YXAT
# ═══════════════════════════════════════════════
def statistika() -> dict:
    with _A["db_lock"]:
        users = list(_db().get("all_users") or [])
        kz = _db().get("kuzatuv") or {}
        son = {k: 0 for k in HOLAT_NOM}
        hafta = time.time() - 7 * 86400
        faol7 = 0
        for u in users:
            r = kz.get(str(u)) or {}
            son[r.get("holat", "nomalum")] = son.get(r.get("holat", "nomalum"), 0) + 1
            if float(r.get("oxirgi") or 0) >= hafta:
                faol7 += 1
        oxirgi = (_db().get("meta") or {}).get("kuzatuv_scan")
    return {"jami": len(users), "son": son, "faol7": faol7, "scan": oxirgi}


def holatlar_matn() -> tuple:
    s = statistika()
    q = ["📶 <b>Foydalanuvchilar holati</b>", "═" * 24, f"👥 Jami: <b>{s['jami']}</b>", ""]
    for k, nom in HOLAT_NOM.items():
        if s["son"].get(k):
            q.append(f"{nom}: <b>{s['son'][k]}</b>")
    q += ["", f"🕐 Oxirgi 7 kunda botdan foydalanganlar: <b>{s['faol7']}</b>"]
    q.append(f"🔎 Oxirgi to'liq tekshiruv: {vaqt(s['scan']) if s['scan'] else 'hali o‘tkazilmagan'}")
    q.append("\n<i>«Hammasini tekshirish» har bir foydalanuvchiga ko'rinmas signal yuboradi (xabar bormaydi) "
             "va kim botni bloklaganini aniqlaydi, hamma username'larni yangilaydi. 500 kishi ≈ 1–2 daqiqa.</i>")
    kb = InlineKeyboardMarkup(row_width=1)
    kb.add(InlineKeyboardButton("🔄 Hammasini hozir tekshirish", callback_data="kz_scan"),
           InlineKeyboardButton("⛔ Bloklaganlar ro'yxati", callback_data="kz_bl"),
           InlineKeyboardButton("📥 To'liq ro'yxatni yuklab olish (Excel)", callback_data="kz_csv"))
    return "\n".join(q), kb


def bitta_tekshir(uid: int) -> str:
    """Ko'rinmas «yozmoqda...» signali bilan holatni aniqlaydi."""
    bot = _A["bot"]
    for _ in range(3):
        try:
            bot.send_chat_action(uid, "typing")
            holat_belgila(uid, "faol")
            return "faol"
        except ApiTelegramException as e:
            if e.error_code == 429:
                try:
                    time.sleep(int((e.result_json or {}).get("parameters", {}).get("retry_after", 3)) + 1)
                except Exception:
                    time.sleep(3)
                continue
            h = xato_holati(e)
            if h:
                holat_belgila(uid, h, manba="tekshiruv", xato=str(e.description))
                return h
            return "xato"
        except Exception:
            time.sleep(1)
    return "xato"


def hammasini_tekshir(progress=None) -> dict:
    if not _SCAN_LOCK.acquire(blocking=False):
        return {}
    try:
        with _A["db_lock"]:
            users = [u for u in (_db().get("all_users") or []) if int(u) > 0]
        son: dict = {}
        yangi_blok = []
        t0 = time.time()
        for n, uid in enumerate(users, 1):
            with _A["db_lock"]:
                oldin_h = (_kz().get(str(uid)) or {}).get("holat", "nomalum")
            h = bitta_tekshir(int(uid))
            if h == "faol":
                yangila(int(uid))                    # hozirgi ism/username
                time.sleep(0.03)
            son[h] = son.get(h, 0) + 1
            if h == "bloklagan" and oldin_h != "bloklagan":
                yangi_blok.append(uid)
            if progress and (n % 50 == 0 or n == len(users)):
                try:
                    progress(n, len(users), son)
                except Exception:
                    pass
            time.sleep(0.04)
        with _A["db_lock"]:
            _db().setdefault("meta", {})["kuzatuv_scan"] = time.time()
        _dirty()
        return {"son": son, "jami": len(users), "yangi_blok": yangi_blok, "sekund": int(time.time() - t0)}
    finally:
        _SCAN_LOCK.release()


def csv_fayl() -> io.BytesIO:
    with _A["db_lock"]:
        users = list(_db().get("all_users") or [])
        rows = []
        for u in users:
            i = _info(u)
            ref = taklif_qilgan(u)
            m = i.get("manba") or {}
            rows.append([u, i["ism"], i["username"], HOLAT_QISQA.get(i["holat"], i["holat"])[2:],
                         vaqt(i["blok_vaqt"]) if i.get("blok_vaqt") and i["holat"] == "bloklagan" else "",
                         vaqt(i["oxirgi"]) if i.get("oxirgi") else "",
                         vaqt(i["birinchi"]) if i.get("birinchi") else i.get("reg_date", ""),
                         "referal" if ref else m.get("tur", ""), ref or "",
                         m.get("param", ""), len(taklif_qilganlari(u)),
                         (_db().get("coins") or {}).get(str(u), 0),
                         (_db().get("docs_count") or {}).get(str(u), 0),
                         " → ".join(x for x, _ in i.get("un_tarix") or [])])
    buf = io.StringIO()
    w = csv.writer(buf, delimiter=";")
    w.writerow(["ID", "Ism", "Username", "Holat", "Bloklagan vaqti", "Oxirgi faollik", "Botga kelgan",
                "Qayerdan", "Taklif qilgan ID", "Havola parametri", "Taklif qilganlari", "Balans", "Hujjatlar",
                "Oldingi usernamelar"])
    w.writerows(rows)
    b = io.BytesIO(("﻿" + buf.getvalue()).encode("utf-8"))     # BOM — Excel o'zbekcha harflarni to'g'ri ochadi
    b.name = f"foydalanuvchilar_{_dt.datetime.now(_TZ).strftime('%Y-%m-%d_%H%M')}.csv"
    return b


def bloklaganlar_matn() -> str:
    with _A["db_lock"]:
        rows = [(u, _info(u)) for u in (_db().get("all_users") or [])]
    bl = sorted([(u, i) for u, i in rows if i["holat"] in ("bloklagan", "ochirilgan")],
                key=lambda x: -float(x[1].get("blok_vaqt") or x[1].get("holat_vaqt") or 0))
    if not bl:
        return "⛔ Bloklaganlar topilmadi. Avval «🔄 Hammasini hozir tekshirish»ni bosing."
    q = [f"⛔ <b>Bloklagan / o'chirilgan: {len(bl)} ta</b> (oxirgilari birinchi)", ""]
    for u, i in bl[:70]:
        t = i.get("blok_vaqt") or i.get("holat_vaqt")
        q.append(f"• {esc(i['ism'])} {esc(i['username'])} <code>{u}</code> — "
                 f"{HOLAT_QISQA.get(i['holat'], '')[2:]} {vaqt(t) if t else ''}")
    if len(bl) > 70:
        q.append(f"\n<i>… yana {len(bl) - 70} ta — to'liq ro'yxat Excel faylida.</i>")
    return "\n".join(q)[:4000]


# ═══════════════════════════════════════════════
# ILMOQLAR: kelgan yangilanishlar va yuborish xatolari
# ═══════════════════════════════════════════════
def _yangilanish(u) -> None:
    try:
        mcm = getattr(u, "my_chat_member", None)
        if mcm is not None and getattr(mcm.chat, "type", "") == "private":
            st = getattr(mcm.new_chat_member, "status", "")
            ts = float(getattr(mcm, "date", 0) or time.time())
            uid = int(mcm.chat.id)
            if st == "kicked":
                kuzat(mcm.from_user, ts, faol=False)
                old = holat_belgila(uid, "bloklagan", ts, manba="telegram")
                _log(uid, "⛔ Botni blokladi", f"Vaqt: {vaqt(ts)}") if old is not None else None
            elif st == "member":
                kuzat(mcm.from_user, ts, faol=False)
                old = holat_belgila(uid, "faol", ts)
                if old == "bloklagan":
                    _log(uid, "🔓 Blokdan chiqardi", f"Vaqt: {vaqt(ts)}")
            return
        for attr in ("message", "edited_message", "callback_query", "inline_query", "pre_checkout_query",
                     "shipping_query", "chosen_inline_result"):
            obj = getattr(u, attr, None)
            if obj is None:
                continue
            user = getattr(obj, "from_user", None)
            chat = getattr(obj, "chat", None)
            if chat is not None and getattr(chat, "type", "private") != "private":
                return
            ts = float(getattr(obj, "date", 0) or time.time())
            kuzat(user, min(ts, time.time()) if ts else None)
            return
    except Exception as e:
        log.debug(f"[KUZATUV] update: {e}")


def _log(uid, turi, matn):
    try:
        i = _info(uid)
        _A["log_action"](uid=uid, full_name=i["ism"], username=i["username"] or "—", til="uz",
                         action_type=turi, content=matn)
    except Exception:
        pass


def _yuborish_ilmogi(bot) -> None:
    for nom in ("send_message", "send_document", "send_photo", "send_video", "send_audio", "send_voice",
                "copy_message", "forward_message", "send_media_group", "send_sticker", "send_animation"):
        orig = getattr(bot, nom, None)
        if orig is None or getattr(orig, "_kuzatuv", False):
            continue

        def wrap(chat_id, *a, __orig=orig, **k):
            try:
                r = __orig(chat_id, *a, **k)
            except ApiTelegramException as e:
                try:
                    if isinstance(chat_id, int) and chat_id > 0:
                        h = xato_holati(e)
                        if h:
                            old = holat_belgila(chat_id, h, manba="yuborish", xato=str(e.description))
                            if h == "bloklagan" and old not in (None, "bloklagan"):
                                _log(chat_id, "⛔ Botni bloklagan (aniqlandi)", "Xabar yuborishda aniqlandi")
                except Exception:
                    pass
                raise
            try:
                if isinstance(chat_id, int) and chat_id > 0:
                    r0 = (_kz().get(str(chat_id)) or {})
                    if r0.get("holat") not in (None, "faol"):
                        holat_belgila(chat_id, "faol")
            except Exception:
                pass
            return r

        wrap._kuzatuv = True
        setattr(bot, nom, wrap)


def _yangilanish_ilmogi(bot) -> None:
    orig = bot.process_new_updates
    if getattr(orig, "_kuzatuv", False):
        return

    def process_new_updates(updates):
        for u in updates or []:
            _yangilanish(u)
        return orig(updates)

    process_new_updates._kuzatuv = True
    bot.process_new_updates = process_new_updates


# ═══════════════════════════════════════════════
# RO'YXATDAN O'TKAZISH
# ═══════════════════════════════════════════════
def setup(**api) -> None:
    _A.update(api)


def register(bot) -> None:
    _A["bot"] = bot
    _yangilanish_ilmogi(bot)
    _yuborish_ilmogi(bot)
    admin = lambda cid: cid == _A["admin_id"]

    @bot.message_handler(commands=["user", "userinfo"], func=lambda m: admin(m.chat.id))
    def _cmd_user(msg):
        p = (msg.text or "").split(maxsplit=1)
        if len(p) < 2:
            bot.send_message(msg.chat.id, "⚠️ Format: <code>/user 123456789</code> yoki <code>/user @username</code>",
                             parse_mode="HTML")
            return
        uid = uid_top(p[1])
        if uid is None:
            bot.send_message(msg.chat.id, f"❔ {esc(p[1])} topilmadi. ID raqam bilan qidirib ko'ring.",
                             parse_mode="HTML")
            return
        t, kb = karta(uid)
        bot.send_message(msg.chat.id, t, parse_mode="HTML", reply_markup=kb)

    @bot.message_handler(commands=["referallar"], func=lambda m: admin(m.chat.id))
    def _cmd_ref(msg):
        p = (msg.text or "").split(maxsplit=1)
        uid = uid_top(p[1]) if len(p) > 1 else None
        if uid is None:
            bot.send_message(msg.chat.id, "⚠️ Format: <code>/referallar 123456789</code>", parse_mode="HTML")
            return
        t, kb = referallar_matn(uid)
        bot.send_message(msg.chat.id, t, parse_mode="HTML", reply_markup=kb)

    @bot.message_handler(commands=["holatlar", "faollik"], func=lambda m: admin(m.chat.id))
    def _cmd_holat(msg):
        t, kb = holatlar_matn()
        bot.send_message(msg.chat.id, t, parse_mode="HTML", reply_markup=kb)

    @bot.callback_query_handler(func=lambda c: (c.data or "").startswith("kz_"))
    def _cb(call):
        cid = call.message.chat.id
        if not admin(cid):
            return
        d = call.data
        try:
            bot.answer_callback_query(call.id)
        except Exception:
            pass
        if d.startswith("kz_u_"):
            t, kb = karta(int(d[5:]))
            bot.send_message(cid, t, parse_mode="HTML", reply_markup=kb)
        elif d.startswith("kz_r_"):
            t, kb = referallar_matn(int(d[5:]))
            bot.send_message(cid, t, parse_mode="HTML", reply_markup=kb)
        elif d.startswith("kz_t_"):
            uid = int(d[5:])
            h = bitta_tekshir(uid)
            bot.send_message(cid, f"🔎 <code>{uid}</code>: <b>{HOLAT_NOM.get(h, '⚠️ aniqlab bo‘lmadi')}</b>",
                             parse_mode="HTML")
        elif d == "kz_bl":
            bot.send_message(cid, bloklaganlar_matn(), parse_mode="HTML")
        elif d == "kz_csv":
            bot.send_document(cid, csv_fayl(), caption="📥 Barcha foydalanuvchilar: holat, kelish manbai, referallar "
                                                       "(Excel'da ochiladi)")
        elif d == "kz_scan":
            if _SCAN_LOCK.locked():
                bot.send_message(cid, "⏳ Tekshiruv allaqachon ketyapti...")
                return
            m = bot.send_message(cid, "🔄 Tekshiruv boshlandi... (xabar yuborilmaydi, faqat ko'rinmas signal)")

            def prog(n, jami, son):
                try:
                    bot.edit_message_text(f"🔄 Tekshirilmoqda: {n}/{jami}\n"
                                          + " | ".join(f"{HOLAT_QISQA.get(k, k)}: {v}" for k, v in son.items()),
                                          cid, m.message_id)
                except Exception:
                    pass

            def ish():
                r = hammasini_tekshir(prog)
                if not r:
                    return
                son = r["son"]
                q = [f"✅ <b>Tekshiruv tugadi</b> ({r['sekund']} soniya)", f"👥 Jami: {r['jami']}", ""]
                q += [f"{HOLAT_NOM.get(k, '⚠️ Aniqlab bo‘lmadi')}: <b>{v}</b>" for k, v in son.items()]
                if r["yangi_blok"]:
                    q.append(f"\n🆕 Yangi aniqlangan bloklaganlar: {len(r['yangi_blok'])} ta")
                t, kb = holatlar_matn()
                bot.send_message(cid, "\n".join(q), parse_mode="HTML", reply_markup=kb)
            threading.Thread(target=ish, daemon=True, name="kuzatuv-scan").start()
