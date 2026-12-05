"""
rezyume.py — 👔 Rezyume: ikki tur
═══════════════════════════════════════════════════════════════════
1) 📋 STANDART REZYUME — «Ma'lumotnoma» (obyektivka): O'zbekistonda davlat organlari va tashkilotlariga ishga
   kirishda topshiriladigan shakl. 1-bet: rasm (3×4), F.I.Sh., hozirgi ish joyi va lavozimi, tug'ilgan yili va
   joyi, millati, partiyaviyligi, ma'lumoti, tamomlagan, mutaxassisligi, ilmiy daraja/unvon, chet tillari,
   harbiy unvon, davlat mukofotlari, deputatligi, MEHNAT FAOLIYATI. 2-bet: yaqin qarindoshlari haqida MA'LUMOT
   (qarindoshligi, F.I.Sh., tug'ilgan yili va joyi, ish joyi va lavozimi, turar joyi).
   Hujjat tili: o'zbek (lotin), o'zbek (kirill) yoki rus.
2) 🌍 EUROPASS CV — xorijiy universitetlar, xalqaro va xususiy kompaniyalar uchun (Europass namunasi):
   shaxsiy ma'lumot, «About me» (qisqa professional profil — xalqaro amaliyotda CV boshida 3-4 gap),
   ish tajribasi, ta'lim, til ko'nikmalari (CEFR jadvali: tinglash, o'qish, gapirish, yozish), raqamli va
   boshqa ko'nikmalar, sertifikatlar/loyihalar. CV tili: ingliz (tavsiya), rus yoki o'zbek.
AI faqat foydalanuvchi bergan ma'lumotni tartiblaydi, tarjima qiladi va ifodalaydi — yangi ish joyi, sana,
daraja yoki yutuq o'ylab topmaydi.
"""
from __future__ import annotations

import contextlib
import html
import logging
import os
import re
import time

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor
from telebot.types import InlineKeyboardButton, InlineKeyboardMarkup, InputMediaPhoto

import matn_norm
import narxlar
import xizmatlar_yangi as X

log = logging.getLogger(__name__)
_bot = None
ASSETS = os.path.join(os.path.dirname(os.path.abspath(__file__)), "assets")
NAMUNA = {"ob": os.path.join(ASSETS, "rezyume_obyektivka.png"), "eu": os.path.join(ASSETS, "rezyume_europass.png")}

esc = lambda s: html.escape(str(s or ""), quote=False)

# ═══════════════════════════════════════════════
# MATNLAR
# ═══════════════════════════════════════════════
T = {
    "uz": {
        "start": ("👔 <b>Rezyume tayyorlash</b> — {narx} so'm\n\nIkki xil rezyume bor, namunasini yuqorida ko'rdingiz:\n\n"
                  "📋 <b>Standart rezyume (Ma'lumotnoma / obyektivka)</b> — O'zbekistonda <b>davlat tashkilotlari</b>, "
                  "vazirlik, hokimlik, maktab, OTM, bank va boshqa idoralarga ishga kirishda topshiriladi. 1-betda "
                  "shaxsiy ma'lumotlar va mehnat faoliyati, 2-betda yaqin qarindoshlar jadvali.\n\n"
                  "🌍 <b>Europass CV (xalqaro)</b> — <b>xorijiy universitetlar</b> (magistratura, grant, stipendiya), "
                  "xalqaro va xususiy kompaniyalar uchun. Boshida qisqa professional profil, tajriba, ta'lim, "
                  "til darajalari (A1–C2) va ko'nikmalar.\n\n👇 Qaysi birini tayyorlaymiz?"),
        "b_ob": "📋 Standart (Ma'lumotnoma)", "b_eu": "🌍 Europass CV (xalqaro)",
        "ob_til": "📋 <b>Ma'lumotnoma</b> qaysi yozuvda/tilda bo'lsin?",
        "eu_til": ("🌍 <b>Europass CV</b> qaysi tilda bo'lsin?\n\n💡 Xorijiy universitet va kompaniyalar uchun — "
                   "<b>ingliz tili</b>. Ma'lumotlarni o'zbekcha yozaverasiz — AI o'zi tarjima qiladi."),
        "b_lat": "O'zbek (lotin)", "b_kir": "Ўзбек (кирилл)", "b_ru": "Русский", "b_en": "🇬🇧 English (tavsiya)",
        "b_uz": "O'zbek",
        "rasm_ob": ("📷 <b>3×4 rasmingizni</b> yuboring (yuzi aniq, oq yoki ochiq fonda) — ma'lumotnomaning o'ng "
                    "yuqori burchagiga qo'yiladi.\nRasmni keyin o'zingiz yopishtirsangiz — «Rasmsiz davom etish»."),
        "rasm_eu": ("📷 Rasm yuborasizmi? Europass'da rasm <b>ixtiyoriy</b>: Yevropa va Osiyoda odatda qo'yiladi, "
                    "AQSh, Buyuk Britaniya va Kanadada rasmsiz CV tavsiya etiladi."),
        "b_rasmsiz": "⏭ Rasmsiz davom etish", "b_skip": "⏭ O'tkazib yuborish", "rasm_ok": "✅ Rasm qabul qilindi.",
        "q": {
            "fish": "1️⃣ <b>Familiya, ism, otasining ismi</b> (to'liq):\n<code>Aliyev Vali Karimovich</code>",
            "ish": ("2️⃣ <b>Hozirgi ish joyi va lavozimi</b>, qachondan:\n<code>2021-yil 1-sentabrdan: Toshkent davlat "
                    "iqtisodiyot universiteti Moliya kafedrasi o'qituvchisi</code>\nIshlamasangiz — «O'tkazib yuborish»."),
            "tug_sana": "3️⃣ <b>Tug'ilgan sana</b>:\n<code>12.03.1998</code>",
            "tug_joy": "4️⃣ <b>Tug'ilgan joyi</b>:\n<code>Samarqand viloyati, Urgut tumani</code>",
            "millat": "5️⃣ <b>Millati</b>:\n<code>o'zbek</code>",
            "partiya": "6️⃣ <b>Partiyaviyligi</b> (a'zo bo'lmasangiz — «O'tkazib yuborish», «yo'q» yoziladi):",
            "malumot": "7️⃣ <b>Ma'lumoti</b>:",
            "tamomlagan": ("8️⃣ <b>Tamomlagan</b> o'quv yurti (yili, nomi, ta'lim shakli). Bir nechta bo'lsa — har biri "
                           "yangi qatorda:\n<code>2019-yil, Toshkent davlat iqtisodiyot universiteti (kunduzgi)</code>"),
            "mutaxassislik": "9️⃣ <b>Ma'lumoti bo'yicha mutaxassisligi</b>:\n<code>Moliya va moliyaviy texnologiyalar</code>",
            "ilmiy_daraja": "🔟 <b>Ilmiy darajasi</b> (masalan: iqtisodiyot fanlari bo'yicha falsafa doktori (PhD)):",
            "ilmiy_unvon": "1️⃣1️⃣ <b>Ilmiy unvoni</b> (masalan: dotsent):",
            "tillar": "1️⃣2️⃣ <b>Qaysi chet tillarini biladi</b>:\n<code>ingliz, rus</code>",
            "harbiy": "1️⃣3️⃣ <b>Harbiy (maxsus) unvoni</b>:",
            "mukofot": "1️⃣4️⃣ <b>Davlat mukofotlari</b> bilan taqdirlanganmi (qanaqa):",
            "deputat": ("1️⃣5️⃣ Xalq deputatlari Kengashi <b>deputatimi</b> yoki boshqa saylanadigan organ a'zosimi "
                        "(to'liq yozing):"),
            "mehnat": ("1️⃣6️⃣ <b>Mehnat faoliyati</b> — o'qishdan boshlab, har biri yangi qatorda (yillar — joyi va "
                       "lavozimi):\n<code>2015-2019 — Toshkent davlat iqtisodiyot universiteti talabasi\n"
                       "2019-2021 — «Hamkorbank» ATB Chilonzor filiali kredit mutaxassisi\n"
                       "2021-h.v. — TDIU Moliya kafedrasi o'qituvchisi</code>"),
            "qarindosh": ("1️⃣7️⃣ <b>Yaqin qarindoshlar</b> (otasi, onasi, aka-uka, opa-singillar, turmush o'rtog'i, "
                          "farzandlari). Har biri yangi qatorda — qarindoshligi, F.I.Sh., tug'ilgan yili va joyi, ish joyi "
                          "va lavozimi, turar joyi:\n<code>Otasi — Aliyev Karim Salimovich, 1968, Samarqand viloyati, "
                          "Urgut tumani, nafaqada, Urgut tumani\nOnasi — Aliyeva Malika Rustamovna, 1972, Samarqand, "
                          "35-maktab o'qituvchisi, Urgut tumani</code>\n💡 Erkin yozsangiz ham bo'ladi — bot jadvalga "
                          "joylaydi. Vafot etgan bo'lsa: «vafot etgan (2015)»."),
            "ism": "1️⃣ <b>Ism va familiya</b> (pasportdagidek, lotincha):\n<code>Vali Aliyev</code>",
            "aloqa": ("2️⃣ <b>Aloqa</b> — har biri yangi qatorda: telefon, email, shahar va davlat:\n"
                      "<code>+998 90 123 45 67\nvali.aliyev@gmail.com\nTashkent, Uzbekistan</code>"),
            "link": "3️⃣ LinkedIn, GitHub yoki portfolio havolasi (bo'lmasa — «O'tkazib yuborish»):",
            "maqsad": ("4️⃣ <b>Qaysi lavozim yoki dasturga</b> topshirasiz? (profil shunga moslab yoziladi)\n"
                       "<code>Master's in Data Science, TU Munich</code> yoki <code>Junior Financial Analyst</code>"),
            "tajriba": ("5️⃣ <b>Ish tajribasi</b> (amaliyot, ko'ngillilik ham) — har bir joy: yillar, lavozim, tashkilot, "
                        "shahar, nimalar qildingiz va natijalar:\n<code>2021–hozir, o'qituvchi, TDIU, Toshkent — moliya "
                        "fanidan dars beraman, 120 ta talaba, onlayn kurs tuzdim\n2019–2021, kredit mutaxassisi, "
                        "Hamkorbank — kredit arizalarini tahlil qildim</code>\nTajriba bo'lmasa — «O'tkazib yuborish»."),
            "talim": ("6️⃣ <b>Ta'lim</b> — yillar, daraja/yo'nalish, o'quv yurti, shahar, GPA yoki diplom ishi mavzusi "
                      "(bo'lsa):\n<code>2015–2019, Bakalavr, Moliya, TDIU, Toshkent, GPA 3.8/4.0</code>"),
            "tillar_eu": ("7️⃣ <b>Tillar</b> — ona tilingiz va boshqa tillar darajasi yoki sertifikati:\n"
                          "<code>Ona tili: o'zbek\nIngliz — IELTS 7.0\nRus — erkin</code>"),
            "konikma": ("8️⃣ <b>Ko'nikmalar</b> — kompyuter/dasturlar va kasbiy ko'nikmalar:\n"
                        "<code>Excel (pivot, VBA), Power BI, Python, 1C; jamoada ishlash, taqdimot</code>"),
            "qoshimcha": ("9️⃣ <b>Qo'shimcha</b>: sertifikatlar, loyihalar, yutuqlar, nashrlar, ko'ngillilik, haydovchilik "
                          "guvohnomasi, qiziqishlar (bo'lmasa — «O'tkazib yuborish»):"),
        },
        "malumot_v": ["oliy", "tugallanmagan oliy", "o'rta maxsus", "o'rta"],
        "yoq": "yo'q",
        "bad": "⚠️ Juda qisqa yoki juda uzun. Qaytadan yozing.",
        "wait": "👔 Rezyume tayyorlanmoqda... (30–60 soniya)",
        "done_ob": ("✅ <b>Ma'lumotnoma (obyektivka) tayyor!</b>\n📄 1-bet — shaxsiy ma'lumotlar va mehnat faoliyati, "
                    "2-bet — yaqin qarindoshlar.\n💡 Word faylda istalgan joyni o'zingiz tahrirlashingiz mumkin. "
                    "Topshirishdan oldin sana va ma'lumotlarni tekshiring.\n\n{coins}"),
        "done_eu": ("✅ <b>Europass CV tayyor!</b>\n💡 «About me» bo'limini har bir ish/dasturga moslab biroz o'zgartirsangiz, "
                    "samarasi oshadi.\n\n{coins}"),
        "coins": "💰 Balans: {c} so'm",
    },
}
# Rus va ingliz interfeysi: qisqa tarjimalar (asosiy savollar o'zbekcha namunalar bilan qoladi)
T["ru"] = dict(T["uz"], **{
    "start": ("👔 <b>Резюме</b> — {narx} сум\n\nДва вида, образцы выше:\n\n📋 <b>Стандартное (Маълумотнома / объективка)</b> — "
              "для приёма на работу в <b>государственные организации</b> Узбекистана: личные данные, трудовая деятельность, "
              "на 2-й странице — близкие родственники.\n\n🌍 <b>Europass CV (международное)</b> — для <b>зарубежных "
              "университетов</b>, международных и частных компаний: краткий профиль, опыт, образование, языки (A1–C2), "
              "навыки.\n\n👇 Что готовим?"),
    "b_ob": "📋 Стандартное (объективка)", "b_eu": "🌍 Europass CV",
    "ob_til": "📋 На каком языке/письме объективка?",
    "eu_til": "🌍 На каком языке CV? Для зарубежных вузов и компаний — <b>английский</b>. Данные можно писать по-русски — AI переведёт.",
    "b_en": "🇬🇧 English (рекомендуется)", "b_uz": "O'zbek", "b_rasmsiz": "⏭ Без фото", "b_skip": "⏭ Пропустить",
    "rasm_ob": "📷 Отправьте фото 3×4 (лицо чётко, светлый фон) — оно будет в правом верхнем углу. Или «Без фото».",
    "rasm_eu": "📷 Фото? В Europass фото <b>необязательно</b>: в Европе и Азии обычно ставят, в США/Великобритании — нет.",
    "rasm_ok": "✅ Фото принято.", "yoq": "нет", "bad": "⚠️ Слишком коротко или длинно. Напишите ещё раз.",
    "wait": "👔 Готовлю резюме... (30–60 секунд)",
    "done_ob": "✅ <b>Объективка готова!</b>\n📄 1-я стр. — данные и трудовая деятельность, 2-я — родственники.\n\n{coins}",
    "done_eu": "✅ <b>Europass CV готово!</b>\n💡 Подстройте «About me» под каждую вакансию/программу.\n\n{coins}",
    "coins": "💰 Баланс: {c} сум",
})
T["en"] = dict(T["uz"], **{
    "start": ("👔 <b>Resume</b> — {narx} UZS\n\nTwo types, samples above:\n\n📋 <b>Standard (Ma'lumotnoma / obyektivka)</b> — "
              "required for jobs in <b>Uzbek state organisations</b>: personal details, work history, close relatives.\n\n"
              "🌍 <b>Europass CV (international)</b> — for <b>universities abroad</b>, international and private "
              "companies: short profile, experience, education, languages (A1–C2), skills.\n\n👇 Which one?"),
    "b_ob": "📋 Standard (obyektivka)", "b_eu": "🌍 Europass CV",
    "ob_til": "📋 Which script/language for the obyektivka?",
    "eu_til": "🌍 CV language? For universities and companies abroad — <b>English</b>. You may answer in any language.",
    "b_en": "🇬🇧 English (recommended)", "b_uz": "O'zbek", "b_rasmsiz": "⏭ No photo", "b_skip": "⏭ Skip",
    "rasm_ob": "📷 Send a 3×4 photo (clear face, light background) — or «No photo».",
    "rasm_eu": "📷 Photo? Optional in Europass: common in Europe/Asia, not recommended for the US/UK.",
    "rasm_ok": "✅ Photo received.", "yoq": "no", "bad": "⚠️ Too short or too long. Please try again.",
    "wait": "👔 Preparing your resume... (30–60 seconds)",
    "done_ob": "✅ <b>Obyektivka ready!</b>\n\n{coins}",
    "done_eu": "✅ <b>Europass CV ready!</b>\n💡 Tailor «About me» to each job/programme.\n\n{coins}",
    "coins": "💰 Balance: {c} UZS",
})

T["ru"]["q"] = dict(T["uz"]["q"], **{
    "fish": "1️⃣ <b>Фамилия, имя, отчество</b> (полностью):\n<code>Алиев Вали Каримович</code>",
    "ish": "2️⃣ <b>Текущее место работы и должность</b>, с какого времени:\n<code>с 1 сентября 2021 г.: преподаватель кафедры финансов ТГЭУ</code>\nНе работаете — «Пропустить».",
    "tug_sana": "3️⃣ <b>Дата рождения</b>:\n<code>12.03.1998</code>",
    "tug_joy": "4️⃣ <b>Место рождения</b>:\n<code>Самаркандская область, Ургутский район</code>",
    "millat": "5️⃣ <b>Национальность</b>:", "partiya": "6️⃣ <b>Партийность</b> (нет — «Пропустить»):",
    "malumot": "7️⃣ <b>Образование</b>:",
    "tamomlagan": "8️⃣ <b>Окончил(а)</b> — год, учебное заведение, форма обучения (каждое с новой строки):",
    "mutaxassislik": "9️⃣ <b>Специальность по образованию</b>:",
    "ilmiy_daraja": "🔟 <b>Учёная степень</b>:", "ilmiy_unvon": "1️⃣1️⃣ <b>Учёное звание</b>:",
    "tillar": "1️⃣2️⃣ <b>Какими иностранными языками владеет</b>:", "harbiy": "1️⃣3️⃣ <b>Воинское (специальное) звание</b>:",
    "mukofot": "1️⃣4️⃣ <b>Государственные награды</b> (какие):",
    "deputat": "1️⃣5️⃣ Является ли <b>депутатом</b> или членом выборных органов (полностью):",
    "mehnat": "1️⃣6️⃣ <b>Трудовая деятельность</b> — с учёбы, каждая с новой строки (годы — место и должность):\n<code>2015-2019 — студент ТГЭУ\n2019-2021 — кредитный специалист «Хамкорбанк»</code>",
    "qarindosh": "1️⃣7️⃣ <b>Близкие родственники</b> — каждый с новой строки: степень родства, ФИО, год и место рождения, место работы и должность, место жительства. Можно свободным текстом.",
    "ism": "1️⃣ <b>Имя и фамилия</b> (латиницей, как в паспорте):\n<code>Vali Aliyev</code>",
    "aloqa": "2️⃣ <b>Контакты</b> — каждый с новой строки: телефон, email, город и страна:",
    "link": "3️⃣ LinkedIn, GitHub или портфолио (нет — «Пропустить»):",
    "maqsad": "4️⃣ <b>На какую должность или программу</b> подаёте?",
    "tajriba": "5️⃣ <b>Опыт работы</b> (и практика, волонтёрство): годы, должность, организация, город, что делали и результаты. Нет — «Пропустить».",
    "talim": "6️⃣ <b>Образование</b>: годы, степень/направление, вуз, город, GPA или тема диплома:",
    "tillar_eu": "7️⃣ <b>Языки</b>: родной и уровень/сертификат остальных:\n<code>Родной: узбекский\nАнглийский — IELTS 7.0</code>",
    "konikma": "8️⃣ <b>Навыки</b>: компьютерные программы и профессиональные навыки:",
    "qoshimcha": "9️⃣ <b>Дополнительно</b>: сертификаты, проекты, достижения, публикации, права (нет — «Пропустить»):",
})

# Qadamlar: (kalit, ixtiyoriymi, max uzunlik)
QADAM_OB = [("fish", False, 120), ("ish", True, 400), ("tug_sana", False, 40), ("tug_joy", False, 200),
            ("millat", False, 40), ("partiya", True, 100), ("malumot", False, 40), ("tamomlagan", False, 600),
            ("mutaxassislik", False, 300), ("ilmiy_daraja", True, 200), ("ilmiy_unvon", True, 100),
            ("tillar", True, 200), ("harbiy", True, 100), ("mukofot", True, 300), ("deputat", True, 300),
            ("mehnat", False, 3000), ("qarindosh", True, 3500)]
QADAM_EU = [("ism", False, 80), ("aloqa", False, 300), ("link", True, 200), ("maqsad", True, 200),
            ("tajriba", True, 3500), ("talim", False, 2000), ("tillar_eu", False, 500), ("konikma", True, 1000),
            ("qoshimcha", True, 1500)]


def _til(cid):
    t = X._til(cid)
    return t if t in T else "uz"


def _t(cid, k, **kw):
    s = T[_til(cid)].get(k) or T["uz"].get(k, k)
    return s.format(**kw) if kw else s


def _savol(cid, k):
    return T[_til(cid)]["q"].get(k) or T["uz"]["q"][k]


def _qadamlar(cid):
    return QADAM_OB if X._api.holat.get(cid, {}).get("rz_tur") == "ob" else QADAM_EU


def _kb(*rows):
    kb = InlineKeyboardMarkup()
    for row in rows:
        kb.row(*[InlineKeyboardButton(t, callback_data=d) for t, d in row])
    return kb


# ═══════════════════════════════════════════════
# OQIM
# ═══════════════════════════════════════════════
def boshlash(msg):
    cid = msg.chat.id if hasattr(msg, "chat") else int(msg)
    if not X._coins_ok(cid, "cv"):
        return
    X._new_session(cid, "cv", "rz_tur")
    media = [InputMediaPhoto(open(p, "rb")) for p in (NAMUNA["ob"], NAMUNA["eu"]) if os.path.exists(p)]
    if media:
        try:
            _bot.send_media_group(cid, media)
        except Exception as e:
            log.warning(f"[REZYUME] namuna rasmlari: {e}")
        finally:
            for m in media:
                with contextlib.suppress(Exception):
                    m.media.close()
    X._send(cid, _t(cid, "start", narx=narxlar.som(narxlar.NARX["cv"])),
            reply_markup=_kb([(_t(cid, "b_ob"), "rz_t_ob")], [(_t(cid, "b_eu"), "rz_t_eu")]))


def _tur_cb(call):
    cid = call.message.chat.id
    _bot.answer_callback_query(call.id)
    if X._qadam(cid) != "rz_tur":
        return
    tur = call.data[5:]
    X._api.update_holat(cid, "rz_tur", tur)
    X._api.update_holat(cid, "rz", {})
    X._api.update_holat(cid, "qadam", "rz_til")
    if tur == "ob":
        X._send(cid, _t(cid, "ob_til"), reply_markup=_kb([(_t(cid, "b_lat"), "rz_l_lat"), (_t(cid, "b_kir"), "rz_l_kir")],
                                                          [(_t(cid, "b_ru"), "rz_l_ru")]))
    else:
        X._send(cid, _t(cid, "eu_til"), reply_markup=_kb([(_t(cid, "b_en"), "rz_l_en")],
                                                          [(_t(cid, "b_ru"), "rz_l_ru"), (_t(cid, "b_uz"), "rz_l_uz")]))


def _til_cb(call):
    cid = call.message.chat.id
    _bot.answer_callback_query(call.id)
    if X._qadam(cid) != "rz_til":
        return
    X._api.update_holat(cid, "rz_lang", call.data[5:])
    X._api.update_holat(cid, "qadam", "rz_rasm")
    tur = X._api.holat.get(cid, {}).get("rz_tur")
    X._send(cid, _t(cid, "rasm_ob" if tur == "ob" else "rasm_eu"),
            reply_markup=_kb([(_t(cid, "b_rasmsiz"), "rz_norasm")]))


def _rasm(msg):
    cid = msg.chat.id
    try:
        fi = _bot.get_file(msg.photo[-1].file_id)
        data = _bot.download_file(fi.file_path)
        if len(data) > 8 * 1024 * 1024:
            raise ValueError("katta")
        path = f"rz_photo_{cid}_{int(time.time())}.jpg"
        with open(path, "wb") as f:
            f.write(data)
        X._api.update_holat(cid, "rz_photo", path)
        X._send(cid, _t(cid, "rasm_ok"))
    except Exception as e:
        log.warning(f"[REZYUME] rasm: {e}")
    _keyingi(cid, 0)


def _norasm(call):
    cid = call.message.chat.id
    _bot.answer_callback_query(call.id)
    if X._qadam(cid) != "rz_rasm":
        return
    X._api.update_holat(cid, "rz_photo", None)
    _keyingi(cid, 0)


def _keyingi(cid, i):
    q = _qadamlar(cid)
    if i >= len(q):
        _start(cid)
        return
    k, ixt, _ = q[i]
    X._api.update_holat(cid, "qadam", f"rz_q_{i}")
    kb = None
    if k == "malumot":
        v = T[_til(cid)]["malumot_v"] if _til(cid) == "uz" else T["uz"]["malumot_v"]
        kb = _kb(*[[(x, f"rz_m_{n}")] for n, x in enumerate(v)])
    elif ixt:
        kb = _kb([(_t(cid, "b_skip"), "rz_skip")])
    X._send(cid, _savol(cid, k), reply_markup=kb or X._api.back_kb(cid))


def _javob(cid, i, qiymat):
    q = _qadamlar(cid)
    k = q[i][0]
    rz = dict(X._api.holat.get(cid, {}).get("rz") or {})
    rz[k] = qiymat
    X._api.update_holat(cid, "rz", rz)
    _keyingi(cid, i + 1)


def _matn(msg):
    cid = msg.chat.id
    if X._api.is_back(msg):
        return
    i = int(X._qadam(cid)[5:])
    k, _, mx = _qadamlar(cid)[i]
    t = (msg.text or "").strip()
    if len(t) < 2 or len(t) > mx:
        X._send(cid, _t(cid, "bad"))
        return
    _javob(cid, i, X._api.sanitize(t, mx) if k not in ("mehnat", "qarindosh", "tajriba", "talim", "qoshimcha",
                                                          "tamomlagan", "tillar_eu", "konikma", "aloqa")
           else t[:mx])


def _skip(call):
    cid = call.message.chat.id
    _bot.answer_callback_query(call.id)
    qd = X._qadam(cid) or ""
    if not qd.startswith("rz_q_"):
        return
    i = int(qd[5:])
    if not _qadamlar(cid)[i][1]:
        return
    with contextlib.suppress(Exception):
        _bot.edit_message_reply_markup(cid, call.message.message_id, reply_markup=None)
    _javob(cid, i, "")


def _malumot(call):
    cid = call.message.chat.id
    _bot.answer_callback_query(call.id)
    qd = X._qadam(cid) or ""
    if not qd.startswith("rz_q_"):
        return
    i = int(qd[5:])
    if _qadamlar(cid)[i][0] != "malumot":
        return
    v = T["uz"]["malumot_v"][int(call.data[5:])]
    with contextlib.suppress(Exception):
        _bot.edit_message_reply_markup(cid, call.message.message_id, reply_markup=None)
    X._send(cid, f"✅ {esc(v)}")
    _javob(cid, i, v)


# ═══════════════════════════════════════════════
# AI: tartiblash va tarjima (faqat berilgan ma'lumot)
# ═══════════════════════════════════════════════
_TIL_NOMI = {"lat": "o'zbek tilida, LOTIN yozuvida", "kir": "o'zbek tilida, LOTIN yozuvida (keyin kirillga o'giriladi)",
             "ru": "rus tilida", "en": "ingliz tilida", "uz": "o'zbek tilida (lotin)"}


def ob_ai(rz: dict, lang: str) -> dict:
    p = f"""Sen kadrlar bo'limi mutaxassisisan. Quyidagi ma'lumotlardan O'zbekiston davlat tashkilotlari uchun
«Ma'lumotnoma» (obyektivka) maydonlarini tayyorla. Natija {_TIL_NOMI[lang]}.
QAT'IY: faqat berilgan ma'lumotni tartibla, imlosini va rasmiy uslubini to'g'rila. Hech narsa O'YLAB TOPMA:
berilmagan sana, lavozim, tashkilot, qarindosh qo'shma. Bo'sh maydon — "".
- "ish_sana": hozirgi ishning boshlanish sanasi «2021-yil 1-sentabrdan» ko'rinishida; "ish_lavozim": tashkilot va lavozim
  (to'liq, rasmiy). Hozirgi ish yo'q bo'lsa ikkalasi ham "".
- "tug_yil": tug'ilgan sana (masalan 12.03.1998); "millat" kichik harfda (o'zbek); "tamomlagan": yili va o'quv yurti to'liq.
- "mehnat": [{{"yillar":"2015-2019 yy.","matn":"Toshkent davlat iqtisodiyot universiteti talabasi"}}] — xronologik,
  har bir joy alohida, «h.v.» (hozirgi vaqtgacha) saqlansin.
- "qarindosh": [{{"qarindoshligi":"Otasi","fish":"...","tugilgan":"1968-yil, Samarqand viloyati, Urgut tumani",
  "ish":"...","turar":"..."}}] — tartib: otasi, onasi, aka-uka/opa-singillar (yoshi bo'yicha), turmush o'rtog'i, farzandlari,
  qaynota/qaynona. Berilmagan ustun — "".
FAQAT JSON:
{{"fish":"","ish_sana":"","ish_lavozim":"","tug_yil":"","tug_joy":"","millat":"","partiya":"","malumot":"",
"tamomlagan":"","mutaxassislik":"","ilmiy_daraja":"","ilmiy_unvon":"","tillar":"","harbiy":"","mukofot":"",
"deputat":"","mehnat":[],"qarindosh":[]}}

MA'LUMOTLAR:
""" + "\n".join(f"{k}: {v}" for k, v in rz.items())
    return X._ai_json(p, 5000)


def eu_ai(rz: dict, lang: str) -> dict:
    p = f"""You are an expert European HR consultant. Build a Europass CV from the candidate's answers below
(they may be in Uzbek or Russian). Output language: {_TIL_NOMI[lang]}.
STRICT RULES: use ONLY the facts given. Never invent employers, dates, degrees, grades, numbers or achievements.
You may translate, fix grammar and rephrase duties as concise action bullets (start with a verb, keep given numbers).
- "about": «About me» — a professional profile of 3-4 sentences (60-90 words) written from the given facts and
  tailored to the target ("{rz.get('maqsad', '')}"): who the candidate is, key experience/education, strongest skills
  and languages, and what they seek. No clichés like "hard-working team player" without evidence; no first-person "I".
- "headline": short professional title (e.g. "Finance Lecturer | Financial Analyst").
- Experience and education in reverse chronological order. Dates as "MM/YYYY" when month known, else "YYYY";
  ongoing → "Current" (in output language).
- Languages: CEFR levels for listening, reading, spoken production, spoken interaction, writing. Map certificates:
  IELTS 5.5-6.5→B2, 7.0-8.0→C1, 8.5-9→C2; TOEFL iBT 72-94→B2, 95-113→C1; "fluent/erkin/свободно"→C1;
  "o'rta/intermediate"→B1; "boshlang'ich/basic"→A2. If only one level is known, use it for all five. Native language
  goes to "mother_tongue" only.
- "extras": groups like Certificates, Projects, Publications, Volunteering, Driving licence, Interests — only if given.
ONLY JSON:
{{"name":"","headline":"","phone":"","email":"","address":"","links":[],"about":"",
"experience":[{{"from":"","to":"","title":"","employer":"","city":"","bullets":[]}}],
"education":[{{"from":"","to":"","title":"","org":"","city":"","details":""}}],
"mother_tongue":"","languages":[{{"lang":"","listening":"","reading":"","production":"","interaction":"","writing":"","cert":""}}],
"digital":[],"skills":[],"extras":[{{"title":"","items":[]}}]}}

CANDIDATE ANSWERS:
""" + "\n".join(f"{k}: {v}" for k, v in rz.items())
    return X._ai_json(p, 6000)


# ═══════════════════════════════════════════════
# WORD: yordamchilar
# ═══════════════════════════════════════════════
def _hujjat(font, size, margins):
    doc = Document()
    st = doc.styles["Normal"]
    st.font.name = font
    st.font.size = Pt(size)
    st.element.rPr.rFonts.set(qn("w:eastAsia"), font)
    st.paragraph_format.space_after = Pt(0)
    st.paragraph_format.line_spacing = 1.0
    s = doc.sections[0]
    s.page_width, s.page_height = Cm(21), Cm(29.7)
    s.top_margin, s.bottom_margin, s.left_margin, s.right_margin = [Cm(x) for x in margins]
    return doc


def _chegarasiz(table):
    tbl = table._tbl
    pr = tbl.tblPr
    b = OxmlElement("w:tblBorders")
    for e in ("top", "left", "bottom", "right", "insideH", "insideV"):
        el = OxmlElement(f"w:{e}")
        el.set(qn("w:val"), "nil")
        b.append(el)
    pr.append(b)


def _kenglik(table, widths):
    """Ustun kengliklari — Word ham, LibreOffice ham hurmat qilishi uchun tblGrid va tblLayout=fixed bilan."""
    table.autofit = False
    tbl = table._tbl
    grid = tbl.tblGrid
    cols = grid.findall(qn("w:gridCol"))
    for gc, w in zip(cols, widths):
        gc.set(qn("w:w"), str(int(Cm(w).twips)))
    pr = tbl.tblPr
    lay = OxmlElement("w:tblLayout")
    lay.set(qn("w:type"), "fixed")
    pr.append(lay)
    for row in table.rows:
        for c, w in zip(row.cells, widths):
            c.width = Cm(w)


def _run(p, text, bold=False, italic=False, size=None, color=None):
    r = p.add_run(text)
    r.bold, r.italic = bold, italic
    if size:
        r.font.size = Pt(size)
    if color:
        r.font.color.rgb = RGBColor.from_string(color)
    return r


def _p(cell_or_doc, text="", bold=False, italic=False, size=None, align=None, sb=0, sa=0, color=None, first=False):
    if first and hasattr(cell_or_doc, "paragraphs") and cell_or_doc.paragraphs and not cell_or_doc.paragraphs[0].text:
        p = cell_or_doc.paragraphs[0]
    else:
        p = cell_or_doc.add_paragraph()
    p.paragraph_format.space_before, p.paragraph_format.space_after = Pt(sb), Pt(sa)
    if align:
        p.alignment = {"c": WD_ALIGN_PARAGRAPH.CENTER, "r": WD_ALIGN_PARAGRAPH.RIGHT,
                       "j": WD_ALIGN_PARAGRAPH.JUSTIFY, "l": WD_ALIGN_PARAGRAPH.LEFT}[align]
    if text:
        _run(p, text, bold, italic, size, color)
    return p


def _rasm_joyla(cell, path, w_cm, h_cm, yozuv=""):
    p = _p(cell, align="c", first=True)
    if path and os.path.exists(path):
        try:
            from PIL import Image
            im = Image.open(path).convert("RGB")
            W, H = im.size
            r = w_cm / h_cm
            if W / H > r:                               # 3×4 nisbatga markazdan qirqish
                nw = int(H * r); im = im.crop(((W - nw) // 2, 0, (W - nw) // 2 + nw, H))
            else:
                nh = int(W / r); im = im.crop((0, (H - nh) // 4, W, (H - nh) // 4 + nh))
            out = path + "_crop.jpg"
            im.save(out, quality=92)
            p.add_run().add_picture(out, width=Cm(w_cm), height=Cm(h_cm))
            with contextlib.suppress(Exception):
                os.remove(out)
            return
        except Exception as e:
            log.warning(f"[REZYUME] rasm joylash: {e}")
    # rasm yo'q — 3×4 ramka
    t = cell.add_table(rows=1, cols=1)
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    c = t.rows[0].cells[0]
    c.width = Cm(w_cm)
    t.rows[0].height = Cm(h_cm)
    _p(c, yozuv, size=9, align="c", color="808080", sb=40, first=True)


# ═══════════════════════════════════════════════
# 📋 MA'LUMOTNOMA (OBYEKTIVKA)
# ═══════════════════════════════════════════════
OB_L = {
    "lat": dict(sarlavha="MA'LUMOTNOMA", tug_yil="Tug'ilgan yili:", tug_joy="Tug'ilgan joyi:", millat="Millati:",
                partiya="Partiyaviyligi:", malumot="Ma'lumoti:", tamomlagan="Tamomlagan:",
                mutax="Ma'lumoti bo'yicha mutaxassisligi:", daraja="Ilmiy darajasi:", unvon="Ilmiy unvoni:",
                tillar="Qaysi chet tillarini biladi:", harbiy="Harbiy (maxsus) unvoni:",
                mukofot="Davlat mukofotlari bilan taqdirlanganmi (qanaqa):",
                deputat=("Xalq deputatlari respublika, viloyat, shahar va tuman Kengashi deputatimi yoki boshqa "
                         "saylanadigan organlarning a'zosimi (to'liq ko'rsatilishi lozim):"),
                mehnat="MEHNAT FAOLIYATI", qar="{fish}ning yaqin qarindoshlari haqida",
                qar2="MA'LUMOT", ustun=["Qarindosh-ligi", "Familiyasi, ismi va otasining ismi",
                                        "Tug'ilgan yili va joyi", "Ish joyi va lavozimi", "Turar joyi"],
                yoq="yo'q", ishsiz="Hozirda ishlamaydi", rasm="3×4\nrasm"),
    "ru": dict(sarlavha="СПРАВКА", tug_yil="Год рождения:", tug_joy="Место рождения:", millat="Национальность:",
               partiya="Партийность:", malumot="Образование:", tamomlagan="Окончил(а):",
               mutax="Специальность по образованию:", daraja="Учёная степень:", unvon="Учёное звание:",
               tillar="Какими иностранными языками владеет:", harbiy="Воинское (специальное) звание:",
               mukofot="Награждён(а) ли государственными наградами (какими):",
               deputat=("Является ли народным депутатом республиканского, областного, городского и районного Кенгаша "
                        "или членом других выборных органов (указать полностью):"),
               mehnat="ТРУДОВАЯ ДЕЯТЕЛЬНОСТЬ", qar="СВЕДЕНИЯ о близких родственниках",
               qar2="{fish}", ustun=["Степень родства", "Фамилия, имя, отчество", "Год и место рождения",
                                      "Место работы и должность", "Место жительства"],
               yoq="нет", ishsiz="В настоящее время не работает", rasm="3×4\nфото"),
}


def _kir(s: str) -> str:
    return matn_norm.lotin_kiril(s) if s else s


def ob_docx(d: dict, lang: str, photo: str | None, fname: str) -> str:
    L = dict(OB_L["ru" if lang == "ru" else "lat"])
    kir = lang == "kir"
    f = (lambda s: _kir(str(s or ""))) if kir else (lambda s: str(s or ""))
    if kir:
        L = {k: ([_kir(x) for x in v] if isinstance(v, list) else _kir(v)) for k, v in L.items()}
        L["sarlavha"] = "МАЪЛУМОТНОМА"
        L["qar"] = "{fish}" + _kir("ning yaqin qarindoshlari haqida")
    yoq = L["yoq"]
    v = lambda k: f(d.get(k)) or yoq

    doc = _hujjat("Times New Roman", 12, (1.5, 1.5, 2.5, 1.5))
    _p(doc, L["sarlavha"], bold=True, size=14, align="c", sa=4)
    fish = f(d.get("fish"))
    _p(doc, fish, bold=True, size=14, align="c", sa=8)

    # Hozirgi ish va rasm
    t = doc.add_table(rows=1, cols=2)
    _chegarasiz(t)
    _kenglik(t, [13.0, 4.0])
    c0, c1 = t.rows[0].cells
    if d.get("ish_lavozim"):
        if d.get("ish_sana"):
            _p(c0, f(d["ish_sana"]).rstrip(":") + ":", bold=True, first=True)
        _p(c0, f(d["ish_lavozim"]), align="l", first=not d.get("ish_sana"))
    else:
        _p(c0, L["ishsiz"], first=True)
    _rasm_joyla(c1, photo, 3.0, 4.0, L["rasm"])

    # Juft maydonlar
    juft = [(("tug_yil", "tug_yil"), ("tug_joy", "tug_joy")), (("millat", "millat"), ("partiya", "partiya")),
            (("malumot", "malumot"), ("tamomlagan", "tamomlagan"))]
    g = doc.add_table(rows=0, cols=2)
    _chegarasiz(g)
    for (la, ka), (lb, kb) in juft:
        r1 = g.add_row().cells
        _p(r1[0], L[la], bold=True, first=True, sb=6)
        _p(r1[1], L[lb], bold=True, first=True, sb=6)
        r2 = g.add_row().cells
        _p(r2[0], v(ka), first=True)
        _p(r2[1], v(kb), first=True)
    _kenglik(g, [6.0, 11.0])
    for lbl, k in (("mutax", "mutaxassislik"),):
        _p(doc, L[lbl], bold=True, sb=6)
        _p(doc, v(k))
    g2 = doc.add_table(rows=2, cols=2)
    _chegarasiz(g2)
    _p(g2.rows[0].cells[0], L["daraja"], bold=True, first=True, sb=6)
    _p(g2.rows[0].cells[1], L["unvon"], bold=True, first=True, sb=6)
    _p(g2.rows[1].cells[0], v("ilmiy_daraja"), first=True)
    _p(g2.rows[1].cells[1], v("ilmiy_unvon"), first=True)
    _kenglik(g2, [6.0, 11.0])
    for lbl, k in (("tillar", "tillar"), ("harbiy", "harbiy"), ("mukofot", "mukofot"), ("deputat", "deputat")):
        _p(doc, L[lbl], bold=True, sb=6)
        _p(doc, v(k))

    # Mehnat faoliyati
    _p(doc, L["mehnat"], bold=True, size=13, align="c", sb=14, sa=6)
    mt = doc.add_table(rows=0, cols=2)
    _chegarasiz(mt)
    for m in d.get("mehnat") or []:
        if not isinstance(m, dict):
            continue
        r = mt.add_row().cells
        _p(r[0], f(m.get("yillar")), first=True)
        _p(r[1], ("– " + f(m.get("matn"))) if m.get("matn") else "", align="l", first=True)
    _kenglik(mt, [3.6, 13.4])

    # 2-bet: qarindoshlar
    doc.add_page_break()
    if lang == "ru":
        _p(doc, L["qar"], bold=True, size=13, align="c")
        _p(doc, fish, bold=True, size=13, align="c", sa=10)
    else:
        _p(doc, L["qar"].format(fish=fish), bold=True, size=13, align="c")
        _p(doc, L["qar2"], bold=True, size=13, align="c", sa=10)
    q = doc.add_table(rows=1, cols=5)
    q.style = "Table Grid"
    q.alignment = WD_TABLE_ALIGNMENT.CENTER
    for c, h in zip(q.rows[0].cells, L["ustun"]):
        _p(c, h, bold=True, size=11, align="c", first=True)
    qar = [x for x in (d.get("qarindosh") or []) if isinstance(x, dict)]
    for x in qar or [{}] * 4:
        r = q.add_row().cells
        for c, k in zip(r, ("qarindoshligi", "fish", "tugilgan", "ish", "turar")):
            _p(c, f(x.get(k)), size=11, first=True)
    _kenglik(q, [2.4, 3.9, 3.4, 4.3, 3.0])
    doc.core_properties.title = "Ma'lumotnoma"
    doc.save(fname)
    return fname


# ═══════════════════════════════════════════════
# 🌍 EUROPASS CV
# ═══════════════════════════════════════════════
EU_BLUE = "0B4EA2"
EU_GREY = "555555"
EU_L = {
    "en": dict(about="ABOUT ME", exp="WORK EXPERIENCE", edu="EDUCATION AND TRAINING", lang="LANGUAGE SKILLS",
               mt="Mother tongue(s):", other="Other language(s):", und="UNDERSTANDING", spk="SPEAKING", wr="WRITING",
               li="Listening", re="Reading", sp="Spoken production", si="Spoken interaction",
               lev="Levels: A1 and A2: Basic user; B1 and B2: Independent user; C1 and C2: Proficient user",
               dig="DIGITAL SKILLS", skl="SKILLS", ph="Phone", em="Email", ad="Address"),
    "ru": dict(about="О СЕБЕ", exp="ОПЫТ РАБОТЫ", edu="ОБРАЗОВАНИЕ И ОБУЧЕНИЕ", lang="ЯЗЫКОВЫЕ НАВЫКИ",
               mt="Родной язык:", other="Другие языки:", und="ПОНИМАНИЕ", spk="РЕЧЬ", wr="ПИСЬМО",
               li="Аудирование", re="Чтение", sp="Монолог", si="Диалог",
               lev="Уровни: A1 и A2 — базовый; B1 и B2 — независимый; C1 и C2 — свободный",
               dig="ЦИФРОВЫЕ НАВЫКИ", skl="НАВЫКИ", ph="Телефон", em="Email", ad="Адрес"),
    "uz": dict(about="MEN HAQIMDA", exp="ISH TAJRIBASI", edu="TA'LIM", lang="TIL KO'NIKMALARI",
               mt="Ona tili:", other="Boshqa tillar:", und="TUSHUNISH", spk="GAPIRISH", wr="YOZISH",
               li="Tinglash", re="O'qish", sp="Monolog", si="Muloqot",
               lev="Darajalar: A1 va A2 — boshlang'ich; B1 va B2 — mustaqil; C1 va C2 — erkin",
               dig="RAQAMLI KO'NIKMALAR", skl="KO'NIKMALAR", ph="Telefon", em="Email", ad="Manzil"),
}


def _chiziq(p, color=EU_BLUE, sz=8):
    pPr = p._p.get_or_add_pPr()
    b = OxmlElement("w:pBdr")
    e = OxmlElement("w:bottom")
    e.set(qn("w:val"), "single"); e.set(qn("w:sz"), str(sz)); e.set(qn("w:space"), "1"); e.set(qn("w:color"), color)
    b.append(e)
    pPr.append(b)


def _soya(cell, color):
    tcPr = cell._tc.get_or_add_tcPr()
    sh = OxmlElement("w:shd")
    sh.set(qn("w:val"), "clear"); sh.set(qn("w:color"), "auto"); sh.set(qn("w:fill"), color)
    tcPr.append(sh)


def _bolim(doc, text):
    p = _p(doc, text, bold=True, size=11.5, color=EU_BLUE, sb=12, sa=4)
    p.paragraph_format.keep_with_next = True
    _chiziq(p)
    return p


def _yozuv(doc, sana, sarlavha, tashkilot, bullets=(), izoh=""):
    t = doc.add_table(rows=1, cols=2)
    _chegarasiz(t)
    c0, c1 = t.rows[0].cells
    _p(c0, sana, size=9.5, color=EU_GREY, first=True, sb=3)
    _p(c1, sarlavha, bold=True, size=11, first=True, sb=3)
    if tashkilot:
        _p(c1, tashkilot, italic=True, size=10, color=EU_GREY)
    if izoh:
        _p(c1, izoh, size=10)
    for b in bullets or []:
        if str(b).strip():
            p = _p(c1, "", size=10)
            p.paragraph_format.left_indent = Cm(0.4)
            p.paragraph_format.first_line_indent = Cm(-0.4)
            _run(p, "•  " + str(b).strip().rstrip(".") + ".", size=10)
    _kenglik(t, [3.4, 14.6])


def _sana(a, b):
    a, b = str(a or "").strip(), str(b or "").strip()
    return f"{a} – {b}" if a and b else (a or b)


def eu_docx(d: dict, lang: str, photo: str | None, fname: str) -> str:
    L = EU_L.get(lang, EU_L["en"])
    doc = _hujjat("Calibri", 10.5, (1.4, 1.4, 1.6, 1.6))
    # Sarlavha: rasm | ism, kasb, aloqa
    h = doc.add_table(rows=1, cols=2 if photo else 1)
    _chegarasiz(h)
    if photo:
        _rasm_joyla(h.rows[0].cells[0], photo, 3.0, 3.8)
        info = h.rows[0].cells[1]
        _kenglik(h, [3.6, 14.4])
    else:
        info = h.rows[0].cells[0]
    _p(info, d.get("name", ""), bold=True, size=22, color=EU_BLUE, first=True)
    if d.get("headline"):
        _p(info, d["headline"], size=12, color=EU_GREY, sa=4)
    for lbl, k in ((L["ph"], "phone"), (L["em"], "email"), (L["ad"], "address")):
        if d.get(k):
            p = _p(info, size=10)
            _run(p, f"{lbl}: ", bold=True, size=10, color=EU_BLUE)
            _run(p, str(d[k]), size=10)
    for ln in d.get("links") or []:
        if str(ln).strip():
            _p(info, str(ln).strip(), size=10, color=EU_BLUE)
    sep = _p(doc, sa=2)
    _chiziq(sep, sz=12)

    if d.get("about"):
        _bolim(doc, L["about"])
        _p(doc, d["about"], align="j", size=10.5)
    exp = [x for x in d.get("experience") or [] if isinstance(x, dict) and (x.get("title") or x.get("employer"))]
    if exp:
        _bolim(doc, L["exp"])
        for x in exp:
            org = ", ".join(s for s in (x.get("employer"), x.get("city")) if s)
            _yozuv(doc, _sana(x.get("from"), x.get("to")), x.get("title") or x.get("employer"), org if x.get("title") else
                   x.get("city", ""), x.get("bullets") or [])
    edu = [x for x in d.get("education") or [] if isinstance(x, dict) and (x.get("title") or x.get("org"))]
    if edu:
        _bolim(doc, L["edu"])
        for x in edu:
            org = ", ".join(s for s in (x.get("org"), x.get("city")) if s)
            _yozuv(doc, _sana(x.get("from"), x.get("to")), x.get("title") or x.get("org"), org if x.get("title") else
                   x.get("city", ""), izoh=x.get("details", ""))
    langs = [x for x in d.get("languages") or [] if isinstance(x, dict) and x.get("lang")]
    if d.get("mother_tongue") or langs:
        _bolim(doc, L["lang"])
        if d.get("mother_tongue"):
            p = _p(doc, size=10.5)
            _run(p, L["mt"] + " ", size=10.5, color=EU_GREY)
            _run(p, d["mother_tongue"], bold=True, size=10.5)
        if langs:
            _p(doc, L["other"], size=10.5, color=EU_GREY, sb=4, sa=2)
            t = doc.add_table(rows=2, cols=6)
            t.style = "Table Grid"
            hdr = [("", 1), (L["und"], 2), (L["spk"], 2), (L["wr"], 1)]
            c = t.rows[0].cells
            c[1].merge(c[2]); c[3].merge(c[4])
            for cell, txt in ((c[0], ""), (c[1], L["und"]), (c[3], L["spk"]), (c[5], L["wr"])):
                _p(cell, txt, bold=True, size=9, align="c", color="FFFFFF", first=True)
                _soya(cell, EU_BLUE)
            for cell, txt in zip(t.rows[1].cells, ["", L["li"], L["re"], L["sp"], L["si"], ""]):
                _p(cell, txt, size=8.5, align="c", color=EU_GREY, first=True)
                _soya(cell, "E8EEF8")
            for x in langs:
                r = t.add_row().cells
                _p(r[0], x["lang"], bold=True, size=10, first=True)
                for cell, k in zip(r[1:], ("listening", "reading", "production", "interaction", "writing")):
                    _p(cell, str(x.get(k) or ""), size=10, align="c", first=True)
                if x.get("cert"):
                    _p(r[0], str(x["cert"]), italic=True, size=8.5, color=EU_GREY)
            _kenglik(t, [3.4, 2.92, 2.92, 2.92, 2.92, 2.92])
            _p(doc, L["lev"], italic=True, size=8.5, color=EU_GREY, sb=2)
    if d.get("digital"):
        _bolim(doc, L["dig"])
        _p(doc, "  •  ".join(str(s).strip() for s in d["digital"] if str(s).strip()), size=10.5)
    if d.get("skills"):
        _bolim(doc, L["skl"])
        for s in d["skills"]:
            if str(s).strip():
                _p(doc, "•  " + str(s).strip(), size=10.5)
    for g in d.get("extras") or []:
        if isinstance(g, dict) and g.get("title") and any(str(i).strip() for i in g.get("items") or []):
            _bolim(doc, str(g["title"]).upper())
            for i in g["items"]:
                if str(i).strip():
                    _p(doc, "•  " + str(i).strip(), size=10.5)
    doc.core_properties.title = f"CV {d.get('name', '')}"
    doc.save(fname)
    return fname


# ═══════════════════════════════════════════════
# YARATISH
# ═══════════════════════════════════════════════
def _start(cid):
    h = dict(X._api.holat.get(cid, {}))
    tur, lang, rz, photo = h.get("rz_tur"), h.get("rz_lang") or "lat", dict(h.get("rz") or {}), h.get("rz_photo")
    X._api.update_holat(cid, "qadam", "rz_jarayon")

    def worker(cid, prog):
        try:
            if tur == "ob":
                d = ob_ai(rz, lang)
                for k in ("fish", "tug_joy", "millat", "tamomlagan", "mutaxassislik"):
                    d[k] = d.get(k) or rz.get(k, "")          # AI bo'sh qoldirsa — foydalanuvchi yozgani
                if not d.get("mehnat") and rz.get("mehnat"):
                    d["mehnat"] = [{"yillar": (re.split(r"\s+[—–-]\s+", ln, 1) + [""])[0],
                                    "matn": (re.split(r"\s+[—–-]\s+", ln, 1) + [""])[1]}
                                   for ln in rz["mehnat"].splitlines() if ln.strip()]
                fname = X._api.make_fname(d.get("fish") or "Malumotnoma", "_Malumotnoma.docx")
                ob_docx(d, lang, photo, fname)
                visible = X._safe_name(d.get("fish") or "", "Malumotnoma")
                cap = _t(cid, "done_ob", coins=_t(cid, "coins", c=X._api.get_coins(cid)))
                turi = "📋 Ma'lumotnoma (obyektivka)"
                info = f"F.I.Sh.: {d.get('fish')}\nTil: {lang}\nMehnat: {len(d.get('mehnat') or [])}, " \
                       f"qarindosh: {len(d.get('qarindosh') or [])}"
            else:
                d = eu_ai(rz, lang)
                d["name"] = d.get("name") or rz.get("ism", "")
                if not (d.get("experience") or d.get("education")):
                    raise ValueError("CV bo'sh chiqdi")
                fname = X._api.make_fname(d.get("name") or "CV", "_Europass_CV.docx")
                eu_docx(d, lang, photo, fname)
                visible = X._safe_name(d.get("name") or "", "Europass_CV")
                cap = _t(cid, "done_eu", coins=_t(cid, "coins", c=X._api.get_coins(cid)))
                turi = "🌍 Europass CV"
                info = f"Ism: {d.get('name')}\nTil: {lang}\nTajriba: {len(d.get('experience') or [])}, " \
                       f"ta'lim: {len(d.get('education') or [])}"
            try:
                prog.delete()
                X._send_doc(cid, fname, visible, cap, turi, info)
                X._send(cid, X._api.tx(cid, "yangi"), reply_markup=X._api.main_kb(cid))
            finally:
                X._cleanup(fname)
            X._api.update_holat(cid, "qadam", None)
        finally:
            X._cleanup(photo)

    X._run_job(cid, "cv", "rz_wait", worker, "Rezyume")


# ═══════════════════════════════════════════════
# RO'YXATDAN O'TKAZISH
# ═══════════════════════════════════════════════
def register(bot):
    global _bot
    _bot = bot
    X.NARX["cv"] = narxlar.NARX["cv"]
    for til in X.T:
        X.T[til]["rz_wait"] = T.get(til, T["uz"])["wait"]

    def guard(fn):
        def w(x):
            m = x.message if hasattr(x, "data") else x
            if X._api.is_banned(m.chat.id):
                return
            try:
                fn(x)
            except Exception as e:
                log.error(f"[{m.chat.id}] rezyume.{fn.__name__}: {e}", exc_info=True)
        return w

    bot.register_callback_query_handler(guard(_tur_cb), func=lambda c: c.data in ("rz_t_ob", "rz_t_eu"))
    bot.register_callback_query_handler(guard(_til_cb), func=lambda c: (c.data or "").startswith("rz_l_"))
    bot.register_callback_query_handler(guard(_norasm), func=lambda c: c.data == "rz_norasm")
    bot.register_callback_query_handler(guard(_skip), func=lambda c: c.data == "rz_skip")
    bot.register_callback_query_handler(guard(_malumot), func=lambda c: (c.data or "").startswith("rz_m_"))
    bot.register_message_handler(guard(_rasm), content_types=["photo"], func=lambda m: X._qadam(m.chat.id) == "rz_rasm")
    bot.register_message_handler(guard(_matn), content_types=["text"],
                                 func=lambda m: (X._qadam(m.chat.id) or "").startswith("rz_q_"))
