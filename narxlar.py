"""
narxlar.py — Academic AI narx siyosati (yagona manba)
═══════════════════════════════════════════════════════════════════
v17.0 dan boshlab hisob-kitob O'ZBEK SO'MIDA olib boriladi (tanga tizimi bekor qilindi).

  • O'tish kursi: 1 tanga = 890 so'm. Eski balanslar, xaridlar tarixi va promokod bonuslari
    bir marta shu kurs bo'yicha so'mga o'giriladi (bot.py → _som_migratsiya).
  • Xizmat narxi = eski tanga narxi × 890, foydalanuvchi uchun tushunarli bo'lishi uchun
    500 so'mga yaxlitlangan (masalan, taqdimot 5 × 890 = 4 450 → 4 500 so'm).
  • Bonuslar ham so'mda: xush kelibsiz — 4 500 so'm (1 taqdimot), har bir taklif qilingan do'st
    uchun — 9 000 so'm, haftalik — balans 4 500 so'mgacha to'ldiriladi.
  • Hisobni to'ldirishda bonus: birinchi to'lovga +20%, 50 000 so'mdan +10%, 100 000 so'mdan +20%
    (eng kattasi qo'llanadi, qo'shilib ketmaydi).

Barcha modullar narxni shu yerdan oladi — narxni faqat SHU FAYLDA o'zgartiring.
"""
from __future__ import annotations

import math

KURS = 890            # 1 eski tanga = 890 so'm (bir martalik migratsiya uchun)


class Som(int):
    """So'mdagi butun son: matnga qo'yilganda «4 500» ko'rinishida chiqadi, hisob-kitobda oddiy int."""

    def __str__(self):
        return format(int(self), ",").replace(",", " ")

    def __format__(self, spec):
        if not spec:
            return str(self)
        return int.__format__(int(self), spec)


def som(n) -> str:
    """4500 → «4 500»."""
    try:
        return format(int(round(float(n))), ",").replace(",", " ")
    except Exception:
        return str(n)


def yaxlit(n, qadam: int = 500) -> int:
    """Yuqoriga yaxlitlash (to'lov summasi taklifi uchun): 3 120 → 3 500."""
    return int(math.ceil(max(0, n) / qadam) * qadam)


_N = {
    # ── Asosiy hujjatlar ──
    "docx": 10_500, "docx_katta": 22_000, "bmi": 31_000, "himoya": 7_000, "amaliyot": 7_000,
    "pptx": 4_500, "maqola": 7_000, "tezis": 4_500, "referat": 4_500, "mustaqil": 5_500,
    # ── Ilmiy izlanuvchi ──
    "iz_mos": 2_500, "iz_adab": 2_500, "iz_moslik": 2_500, "iz_mavzu": 3_500, "iz_bib": 2_000,
    "iz_savol": 1_000, "iz_reja_phd": 10_500, "iz_reja_dsc": 16_000,
    # ── Matn bilan ishlash ──
    "qayta": 2_500, "tarjima": 2_500, "grammatika": 2_000, "antiplagiat": 4_500, "original": 5_500,
    "esse": 4_500, "nutq": 3_500, "spiker": 3_500, "cv": 5_500, "gipoteza": 4_500,
    # ── O'qish va imtihon ──
    "test": 3_500, "test_katta": 5_500, "konspekt": 3_500, "imtihon": 4_500, "masala": 2_500,
    "ftest": 3_500, "quiz": 2_000, "tts": 2_000, "sardor": 3_500,
    # ── Rag'batlantirish ──
    "ragbat": 2_000, "rg_bitta": 2_000, "rg_guruh": 3_500, "rg_shablon": 1_000, "rg_dars": 5_500,
    "rg_natija": 4_500, "rg_kart": 2_500, "rg_kart_k": 4_500, "rg_jadval": 2_000,
    # ── ✏️ Natijani tahrirlash (tahrir2.py): bepul tahrirlar tugagach ──
    "tahrir": 1_000,          # oddiy natijalar: 3 ta bepul, 4-sidan boshlab
    "tahrir_katta": 1_500,    # kurs ishi va BMI: 1 ta bepul, 2-sidan boshlab
}
NARX: dict = {k: Som(v) for k, v in _N.items()}

XUSH_BONUS = Som(4_500)        # yangi foydalanuvchiga (= 1 taqdimot)
REFERRAL_BONUS = Som(9_000)    # har bir taklif qilingan do'st uchun
HAFTALIK_BONUS = Som(4_500)    # har dushanba balans shu miqdorgacha to'ldiriladi

# ── Hisobni to'ldirish ──
TOLDIRISH_TAKLIF = (10_000, 20_000, 50_000, 100_000)   # tayyor summa tugmalari
TOLDIRISH_MIN = 3_000
TOLDIRISH_MAX = 2_000_000
BIRINCHI_TOLOV_BONUS = 20                               # %
BONUS_POGONA = ((100_000, 20), (50_000, 10))            # (summadan boshlab, %)


def bonus_foiz(summa: int, birinchi: bool) -> int:
    """To'ldirish bonusi foizi: pog'ona va birinchi to'lov bonusidan eng kattasi."""
    p = next((f for chegara, f in BONUS_POGONA if summa >= chegara), 0)
    return max(p, BIRINCHI_TOLOV_BONUS if birinchi else 0)


def bonus_summa(summa: int, birinchi: bool) -> Som:
    return Som(int(summa * bonus_foiz(summa, birinchi) / 100))


def eski_tangadan(n) -> int:
    """Eski tanga miqdorini so'mga o'giradi (migratsiya va eski admin buyruqlari uchun)."""
    return int(round(float(n or 0) * KURS))


def narx(key: str, default: int = 0) -> Som:
    return NARX.get(key, Som(default))
