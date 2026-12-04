"""
ilmiy_matn.py — OAK jurnallari talablari bo'yicha ILMIY MAQOLA va konferensiya TEZISI
═══════════════════════════════════════════════════════════════════
Maqola (O'zbekiston OAK ro'yxatidagi jurnallar namunasi):
  UO'K → sarlavha → muallif (F.I.Sh., lavozim, muassasa) → annotatsiya va kalit so'zlar 3 tilda
  (o'zbek, rus, ingliz; boshqa tillarda sarlavha tarjimasi bilan) → KIRISH → ADABIYOTLAR TAHLILI VA
  METODOLOGIYA → TAHLIL VA NATIJALAR (jadval) → MUHOKAMA → XULOSA VA TAKLIFLAR → FOYDALANILGAN ADABIYOTLAR.
  Havolalar matn ichida kvadrat qavsda: [3], [5, 45-b.] — raqam adabiyotlar ro'yxatidagi tartib
  (birinchi tilga olinish tartibida qayta raqamlanadi; ro'yxatda yo'q raqam olib tashlanadi).
Tezis (ilmiy-amaliy konferensiya to'plami namunasi):
  sarlavha → muallif va muassasa → qisqa annotatsiya, kalit so'zlar → bo'limlarga ajratilmagan yaxlit
  ilmiy matn (dolzarblik → asosiy g'oya va dalillar → xulosa/taklif) → 3-5 ta adabiyot. Hajmi 2-3 bet,
  14 pt, 1 interval.
Ma'lumot kalitlari eski saqlangan hujjatlar va «tahrirlash» bilan mos (kirish, adabiyot_metodlar, natijalar,
muhokama, xulosa, asosiy_qism, annotatsiya, adabiyotlar); yangi format belgisi — data["v"] == 2.
"""
from __future__ import annotations

import re

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.shared import Cm, Pt

import matn_norm

TILLAR = ("uz", "ru", "en")

LB = {
    "uz": dict(udk="UO‘K", annot="Annotatsiya", kalit="Kalit so‘zlar", kirish="KIRISH",
               adab_met="ADABIYOTLAR TAHLILI VA METODOLOGIYA", natija="TAHLIL VA NATIJALAR",
               muhokama="MUHOKAMA", xulosa="XULOSA VA TAKLIFLAR", adab="FOYDALANILGAN ADABIYOTLAR",
               t_adab="Foydalanilgan adabiyotlar:", bet="{n}-b."),
    "ru": dict(udk="УДК", annot="Аннотация", kalit="Ключевые слова", kirish="ВВЕДЕНИЕ",
               adab_met="АНАЛИЗ ЛИТЕРАТУРЫ И МЕТОДОЛОГИЯ", natija="АНАЛИЗ И РЕЗУЛЬТАТЫ",
               muhokama="ОБСУЖДЕНИЕ", xulosa="ВЫВОДЫ И ПРЕДЛОЖЕНИЯ", adab="СПИСОК ЛИТЕРАТУРЫ",
               t_adab="Литература:", bet="с. {n}"),
    "en": dict(udk="UDC", annot="Abstract", kalit="Keywords", kirish="INTRODUCTION",
               adab_met="LITERATURE REVIEW AND METHODOLOGY", natija="ANALYSIS AND RESULTS",
               muhokama="DISCUSSION", xulosa="CONCLUSION AND RECOMMENDATIONS", adab="REFERENCES",
               t_adab="References:", bet="p. {n}"),
}
_LANG = {
    "uz": "Butun matnni FAQAT o'zbek tilida (lotin yozuvida) yoz.",
    "ru": "Пиши весь текст ТОЛЬКО на русском языке.",
    "en": "Write the whole text ONLY in English.",
}
_TIL_NOMI = {"uz": "o'zbek", "ru": "rus", "en": "ingliz"}


def _tillar_tartibi(til: str) -> list:
    return [til] + [t for t in TILLAR if t != til]


# ═══════════════════════════════════════════════
# PROMPTLAR
# ═══════════════════════════════════════════════
_ANIQLIK = """MANBALAR VA ANIQLIK (QAT'IY):
- Faqat haqiqatda mavjud, taniqli manbalar: O'zbekiston qonunlari va Prezident farmonlari (aniq bilganlaringgina),
  darsliklar, monografiyalar, ilmiy maqolalar (Scopus/WoS va OAK jurnallari), rasmiy statistika (stat.uz, cbu.uz,
  vazirliklar), xalqaro tashkilotlar hisobotlari. Ishonching komil bo'lmagan manbani yozma — kamroq yoz.
- DOI, URL, sahifa raqami, statistikani to'qima. Raqam keltirsang — manbasi va yili bilan, faqat aniq bilsang.
- O'tkazilmagan so'rovnoma, tajriba, respondentlar soni yoki foizlarni haqiqiy natija sifatida yozma:
  foydalanuvchi o'z ma'lumotini bermagan bo'lsa, natijalar — rasmiy statistika va adabiyotlarning qiyosiy tahlili.
- Matn ichidagi havola: gapdan keyin, nuqtadan oldin [raqam] yoki [raqam:bet] (masalan [3] yoki [5:45]);
  raqam — "adabiyotlar" ro'yxatidagi tartib raqami. Ro'yxatni havolalar matnda birinchi uchragan tartibda raqamla.
- Adabiyotlar GOST 7.1 bo'yicha: «Familiya I.O. Asar nomi. – Shahar: Nashriyot, 2020. – 250 b.» yoki
  «Familiya I.O. Maqola nomi // Jurnal nomi. – 2021. – № 3. – B. 15–21.»
- Markdown, matn ichida Enter yozma; abzaslarni [ABZAS] bilan ajrat."""


def maqola_prompt(mavzu: str, muallif: str, otm: str, kalit: str, til: str) -> str:
    boshqa = [t for t in TILLAR if t != til]
    return f"""Sen O'zbekiston OAK ro'yxatidagi va Scopus jurnallarida ko'plab maqola chop ettirgan professorsan.
{_LANG[til]}
«{mavzu}» mavzusida OAK talablariga to'liq mos ILMIY MAQOLA yoz (hajmi 8-10 bet, 2800-3500 so'z).
Muallif: {muallif}. Muassasa: {otm or '-'}. Kalit so'zlar: {kalit}.

TUZILISH VA HAJM:
1. udk — mavzuga mos UO'K (UDK) kodi, faqat umumiy bo'lim darajasida (masalan 338.24, 37.02, 811.512.133).
2. annotatsiya — 3 tilda ({til}, {boshqa[0]}, {boshqa[1]}), har biri 80-120 so'z: maqsad, metod, asosiy natija,
   amaliy ahamiyat. Rus va ingliz annotatsiyalari o'zbekchasining aniq tarjimasi.
3. sarlavha — maqola sarlavhasining {_TIL_NOMI[boshqa[0]]} va {_TIL_NOMI[boshqa[1]]} tilidagi tarjimasi.
4. kalit — kalit so'zlarning 3 tildagi varianti (5-7 ta, vergul bilan).
5. kirish — 400-450 so'z, 3-4 abzas: dolzarblik, muammoning qo'yilishi (O'zbekistondagi islohotlar va me'yoriy
   hujjatlar bilan bog'liq holda), tadqiqot maqsadi va vazifalari. 2-3 ta havola.
6. adabiyot_metodlar — 450-550 so'z, 4 abzas: xorijiy, MDH va o'zbek olimlarining qarashlari tahlili (har bir
   olim fikri havolasi bilan), so'ng tadqiqot metodlari (tizimli tahlil, qiyosiy tahlil, statistik/iqtisodiy-
   matematik, kontent-tahlil va h.k. — mavzuga mosi). 5-7 ta havola.
7. natijalar — 550-650 so'z, 4-5 abzas + 1 ta jadval: [JADVAL:Jadval nomi (manba: ...)\\nUstun1|Ustun2|Ustun3\\nQ1|Q2|Q3].
   Jadvaldagi raqamlar faqat aniq ma'lum rasmiy manbadan; bilmasang — sifat ko'rsatkichlari/tasnif jadvali.
8. muhokama — 400-450 so'z, 3-4 abzas: natijalarni boshqa tadqiqotlar bilan qiyoslash, sabablar, cheklovlar.
9. xulosa — 250-300 so'z, 2 abzas: asosiy xulosalar va aniq takliflar (raqamlangan takliflar ham bo'lishi mumkin).
10. adabiyotlar — 12-16 ta manba, kamida 4 tasi xorijiy (ingliz/rus tilida). Hammasi matnda kamida bir marta
   havola qilingan bo'lsin.

{_ANIQLIK}

FAQAT JSON:
{{"udk":"...","annotatsiya":{{"{til}":"...","{boshqa[0]}":"...","{boshqa[1]}":"..."}},
 "sarlavha":{{"{boshqa[0]}":"...","{boshqa[1]}":"..."}},
 "kalit":{{"{til}":"...","{boshqa[0]}":"...","{boshqa[1]}":"..."}},
 "kirish":"1-abzas ... [1]. [ABZAS] 2-abzas ...","adabiyot_metodlar":"...","natijalar":"... [ABZAS] [JADVAL:...] [ABZAS] ...",
 "muhokama":"...","xulosa":"...","adabiyotlar":["Familiya I.O. Asar. – Toshkent: Nashriyot, 2020. – 250 b.","..."]}}"""


def tezis_prompt(mavzu: str, muallif: str, kalit: str, til: str) -> str:
    return f"""Sen respublika va xalqaro ilmiy-amaliy konferensiyalar to'plamlari uchun tezis yozadigan tajribali olimsan.
{_LANG[til]}
«{mavzu}» mavzusida konferensiya TEZISI yoz. Muallif: {muallif}. Kalit so'zlar: {kalit}.
TEZIS — maqola EMAS: hajmi 2-3 bet (650-850 so'z), bo'limlarga ajratilmaydi (KIRISH, XULOSA kabi sarlavhalar
YO'Q), yaxlit ilmiy matn; muallifning asosiy g'oyasi va uni tasdiqlovchi dalillar ixcham bayon qilinadi.

TUZILISH:
1. annotatsiya — 50-70 so'z.
2. kirish — 1-2 abzas (150-200 so'z): mavzuning dolzarbligi, muammo, tezisning maqsadi. 1 ta havola.
3. asosiy_qism — 3 abzas (350-450 so'z): asosiy g'oya, olimlarning qarashlari (havola bilan), dalillar,
   O'zbekiston amaliyotidan misol, muallifning yondashuvi. 2-3 ta havola.
4. xulosa — 1 abzas (100-150 so'z): xulosa va aniq taklif(lar). Havolasiz.
5. adabiyotlar — 3-5 ta manba, hammasi matnda havola qilingan.
«Ushbu tezisda», «Xulosa qilib aytganda» kabi qoliplarni ko'p ishlatma; «Kirish:», «Xulosa:» yorliqlarini yozma.

{_ANIQLIK}

FAQAT JSON:
{{"annotatsiya":"...","kirish":"... [1]. [ABZAS] ...","asosiy_qism":"... [ABZAS] ... [ABZAS] ...","xulosa":"...",
 "adabiyotlar":["Familiya I.O. Asar. – Toshkent: Nashriyot, 2020. – 250 b.","..."]}}"""


# ═══════════════════════════════════════════════
# MA'LUMOTNI TOZALASH VA HAVOLALARNI RAQAMLASH
# ═══════════════════════════════════════════════
_REF = re.compile(r"\[(\d+)(?:\s*[:,]\s*(\d+)(?:\s*[-–]?\s*(?:b|bet|с|стр|p)\.?)?)?\]")
_REF_MULTI = re.compile(r"\[(\d+(?:\s*:\s*\d+)?(?:\s*[,;]\s*\d+(?:\s*:\s*\d+)?)+)\]")


def _matn(v) -> str:
    if isinstance(v, list):
        v = " [ABZAS] ".join(str(x) for x in v)
    v = str(v or "")
    v = re.sub(r"\*\*|__|^#+\s*", "", v)
    return re.sub(r"[ \t]+", " ", v.replace("\n\n", " [ABZAS] ").replace("\n", " ")).strip()


def _ref_toza(r) -> str:
    s = re.sub(r"^\s*\[?\d+[\.\)\]]\s*", "", str(r or "")).strip()
    return s if len(s) > 10 and s not in ("...", "....") else ""


def tayyorla(data: dict, kind: str, til: str, kalit: str = "") -> dict:
    """AI javobini yagona v2 ko'rinishga keltiradi: havolalar birinchi uchrash tartibida 1..N qayta raqamlanadi,
    ro'yxatda yo'q raqamlar olib tashlanadi, havola qilinmagan manbalar ro'yxat oxirida qoladi."""
    d = dict(data or {})
    maydonlar = (["kirish", "adabiyot_metodlar", "natijalar", "muhokama", "xulosa"] if kind == "maqola"
                 else ["kirish", "asosiy_qism", "xulosa"])
    for k in maydonlar:
        d[k] = _matn(d.get(k))
        d[k] = _REF_MULTI.sub(lambda m: "".join(f"[{x.strip()}]" for x in re.split(r"[,;]", m.group(1))), d[k])
    refs = d.get("adabiyotlar") or []
    if isinstance(refs, dict):
        refs = list(refs.values())
    refs = [x for x in (_ref_toza(r) for r in refs) if x]
    yangi, xarita = [], {}

    def rep(m):
        n = int(m.group(1))
        if not (1 <= n <= len(refs)):
            return ""
        if n not in xarita:
            yangi.append(refs[n - 1])
            xarita[n] = len(yangi)
        return f"[{xarita[n]}:{m.group(2)}]" if m.group(2) else f"[{xarita[n]}]"
    for k in maydonlar:
        d[k] = re.sub(r"\s+(?=[.,;:])", "", _REF.sub(rep, d[k]))
    yangi += [r for i, r in enumerate(refs, 1) if i not in xarita]
    d["adabiyotlar"] = yangi
    # Annotatsiya / kalit so'zlar / sarlavha — 3 tilda (maqola); eski kalit «annotatsiya» — hujjat tilida
    an = d.get("annotatsiya")
    if isinstance(an, dict):
        d["annotatsiya_3"] = {t: _matn(an.get(t)) for t in TILLAR if _matn(an.get(t))}
        d["annotatsiya"] = d["annotatsiya_3"].get(til) or next(iter(d["annotatsiya_3"].values()), "")
    else:
        d["annotatsiya"] = _matn(an)
        if isinstance(d.get("annotatsiya_3"), dict) and d["annotatsiya"]:
            d["annotatsiya_3"] = dict(d["annotatsiya_3"], **{til: d["annotatsiya"]})   # tahrirdan keyin
    kl = d.get("kalit")
    if isinstance(kl, dict):
        d["kalit_3"] = {t: _matn(kl.get(t)).strip(" .") for t in TILLAR if _matn(kl.get(t))}
    if kalit:
        d.setdefault("kalit_3", {})[til] = kalit.strip(" .")
    d.pop("kalit", None)
    sr = d.pop("sarlavha", None)
    if isinstance(sr, dict):
        d["sarlavha_3"] = {t: _matn(sr.get(t)) for t in TILLAR if _matn(sr.get(t))}
    d["udk"] = re.sub(r"^(UDK|UDC|UO['‘’]?K|УДК)\s*:?\s*", "", str(d.get("udk") or "").strip(), flags=re.I)[:30]
    d["v"] = 2
    return d


def havola_soni(d: dict) -> int:
    return sum(len(_REF.findall(str(d.get(k) or ""))) for k in
               ("kirish", "adabiyot_metodlar", "natijalar", "muhokama", "xulosa", "asosiy_qism"))


# ═══════════════════════════════════════════════
# WORD HUJJAT
# ═══════════════════════════════════════════════
def _hujjat(ls: float):
    doc = Document()
    st = doc.styles["Normal"]
    st.font.name = "Times New Roman"; st.font.size = Pt(14)
    st.element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
    st.paragraph_format.line_spacing = ls
    st.paragraph_format.space_after = Pt(0)
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Cm(21), Cm(29.7)
    sec.left_margin = sec.right_margin = sec.top_margin = sec.bottom_margin = Cm(2)
    return doc


def _p(doc, text="", bold=False, italic=False, size=14, align="j", ind=True, sb=0, sa=0, keep=False):
    p = doc.add_paragraph()
    p.alignment = {"j": WD_ALIGN_PARAGRAPH.JUSTIFY, "c": WD_ALIGN_PARAGRAPH.CENTER,
                   "l": WD_ALIGN_PARAGRAPH.LEFT, "r": WD_ALIGN_PARAGRAPH.RIGHT}[align]
    pf = p.paragraph_format
    pf.first_line_indent = Cm(1.25) if ind else Cm(0)
    pf.space_before, pf.space_after = Pt(sb), Pt(sa)
    pf.keep_with_next = keep
    if text:
        r = p.add_run(text); r.bold = bold; r.italic = italic; r.font.size = Pt(size)
    return p


def _havolali(doc, text: str, til: str, size=14):
    """Abzas: [3] → [3]; [5:45] → [5, 45-b.] (uz) / [5, с. 45] (ru) / [5, p. 45] (en)."""
    t = _REF.sub(lambda m: f"[{m.group(1)}, {LB[til]['bet'].format(n=m.group(2))}]" if m.group(2)
                 else f"[{m.group(1)}]", text)
    t = re.sub(r"\]\s*\[(?=\d)", "; ", t)                       # [1][2] → [1; 2]
    _p(doc, t, size=size)


def _bloklar(doc, text: str, til: str, jadval=None, size=14):
    for part in re.split(r"(\[JADVAL:[^\]]*\])", text or "", flags=re.DOTALL):
        part = part.strip()
        if not part:
            continue
        if part.startswith("[JADVAL:"):
            if jadval:
                try:
                    jadval(doc, part)
                except Exception:
                    pass
            continue
        for ch in part.split("[ABZAS]"):
            ch = re.sub(r"^\s*(Kirish|Xulosa|Asosiy qism|Введение|Заключение|Introduction|Conclusion)\s*:\s*", "",
                        ch.strip(), flags=re.I)
            ch = ch[:1].upper() + ch[1:]
            if len(ch) >= 15:
                _havolali(doc, ch, til, size)


def _muallif(doc, muallif: str, otm: str = "", size=14):
    """«Aliyev Sardor, TDIU dotsenti» → qalin F.I.Sh. va kursivda lavozim/muassasa."""
    qism = [x.strip() for x in re.split(r"[,;\n]+", muallif or "") if x.strip()]
    ism = matn_norm.ism_harf(qism[0]) if qism else ""
    qolgan = ", ".join(qism[1:])
    if otm and otm.lower() not in qolgan.lower():
        qolgan = f"{qolgan}, {otm}" if qolgan else otm
    _p(doc, ism, bold=True, size=size, align="c", ind=False, sb=6)
    if qolgan:
        _p(doc, qolgan, italic=True, size=size - 2, align="c", ind=False, sa=6)


def _adab(doc, refs: list, sarlavha: str, size=14, markaz=True):
    _p(doc, sarlavha, bold=True, size=size, align="c" if markaz else "l", ind=False, sb=12, sa=6, keep=True)
    for i, r in enumerate(refs, 1):
        p = _p(doc, f"{i}. {r}", size=size - 2 if size >= 14 else size, ind=False)
        p.paragraph_format.left_indent = Cm(0.75)
        p.paragraph_format.first_line_indent = Cm(-0.75)


def _sahifa_raqami(doc):
    from docx.oxml import OxmlElement
    p = doc.sections[0].footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run()
    for kind, instr in (("begin", None), (None, "PAGE"), ("end", None)):
        if kind:
            e = OxmlElement("w:fldChar"); e.set(qn("w:fldCharType"), kind)
        else:
            e = OxmlElement("w:instrText"); e.set(qn("xml:space"), "preserve"); e.text = instr
        r._r.append(e)


def maqola_docx(data: dict, mavzu: str, muallif: str, otm: str, til: str, fname: str, jadval=None) -> str:
    L = LB[til]
    doc = _hujjat(1.5)
    if data.get("udk"):
        _p(doc, f"{L['udk']} {data['udk']}", bold=True, align="l", ind=False, sa=6)
    _p(doc, mavzu.upper(), bold=True, align="c", ind=False, sa=4)
    _muallif(doc, muallif, otm)
    an3 = data.get("annotatsiya_3") or {til: data.get("annotatsiya", "")}
    kl3 = data.get("kalit_3") or {}
    sr3 = data.get("sarlavha_3") or {}
    for t in _tillar_tartibi(til):
        if not an3.get(t):
            continue
        if t != til and sr3.get(t):
            _p(doc, sr3[t].upper(), bold=True, align="c", ind=False, sb=10, sa=4, keep=True)
        p = _p(doc, sb=6)
        r = p.add_run(f"{LB[t]['annot']}. "); r.bold = True
        p.add_run(an3[t])
        if kl3.get(t):
            p = _p(doc, sa=4)
            r = p.add_run(f"{LB[t]['kalit']}: "); r.bold = True; r.italic = True
            p.add_run(kl3[t]).italic = True
    for key, lbl in (("kirish", "kirish"), ("adabiyot_metodlar", "adab_met"), ("natijalar", "natija"),
                     ("muhokama", "muhokama"), ("xulosa", "xulosa")):
        if data.get(key):
            _p(doc, L[lbl], bold=True, align="c", ind=False, sb=12, sa=6, keep=True)
            _bloklar(doc, data[key], til, jadval)
    if data.get("adabiyotlar"):
        _adab(doc, data["adabiyotlar"], L["adab"])
    _sahifa_raqami(doc)
    doc.core_properties.title = mavzu
    doc.save(fname)
    return fname


def tezis_docx(data: dict, mavzu: str, muallif: str, til: str, fname: str, kalit: str = "") -> str:
    L = LB[til]
    doc = _hujjat(1.0)
    _p(doc, mavzu.upper(), bold=True, align="c", ind=False, sa=4)
    _muallif(doc, muallif)
    if data.get("annotatsiya"):
        p = _p(doc, sb=6)
        r = p.add_run(f"{L['annot']}. "); r.bold = True; r.italic = True
        p.add_run(data["annotatsiya"]).italic = True
    k = (data.get("kalit_3") or {}).get(til) or kalit
    if k:
        p = _p(doc, sa=8)
        r = p.add_run(f"{L['kalit']}: "); r.bold = True; r.italic = True
        p.add_run(k).italic = True
    for key in ("kirish", "asosiy_qism", "xulosa"):          # bo'limlarga ajratilmagan yaxlit matn
        _bloklar(doc, data.get(key, ""), til)
    if data.get("adabiyotlar"):
        _adab(doc, data["adabiyotlar"], L["t_adab"], size=14, markaz=False)
    _sahifa_raqami(doc)
    doc.core_properties.title = mavzu
    doc.save(fname)
    return fname
