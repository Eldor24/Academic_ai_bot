# 🎓 Academic AI Bot

Talabalar, o'qituvchilar va tadqiqotchilar uchun Telegram bot: taqdimot, kurs ishi, BMI, maqola, test, konspekt,
faxriy yorliq va boshqa o'quv hujjatlarini sun'iy intellekt yordamida bir necha daqiqada tayyorlab beradi.

- **Bot:** [@TheAcademicAIBot](https://t.me/TheAcademicAIBot) · **Kanal:** [@TheAcademicAi](https://t.me/TheAcademicAi)
- **Tillar:** o'zbekcha, ruscha, inglizcha
- **AI:** DeepSeek (matn yaratish) va Google Gemini (rasm, PDF o'qish, masala yechish)
- **Natija:** tahrirlanadigan Word (.docx), PowerPoint (.pptx) va chop etishga tayyor PDF fayllar
- **To'lov:** oddiy **o'zbek so'mida**, karta orqali (chek skrinshoti → admin tasdiqlaydi)
- **Yangi alifbo:** o'zbekcha hujjatlarni yangi lotin alifbosida (Ö, Ğ, Ş, Ç) olish mumkin — `/alifbo`

![Taqdimot shablonlari](assets/themes/_hammasi.jpg)

---

## 📋 Mundarija

- [So'nggi yangilanishlar (dekabr 2026)](#-songgi-yangilanishlar-dekabr-2026)
- [Foydalanuvchi uchun qanday ishlaydi](#-foydalanuvchi-uchun-qanday-ishlaydi)
- [Xizmatlar va narxlar](#-xizmatlar-va-narxlar)
- [AI yordamchi](#-ai-yordamchi)
- [To'lov tizimi (so'mda)](#-tolov-tizimi-somda)
- [Taqdimot shablonlari](#-taqdimot-shablonlari)
- [Kurs ishi: snoskalar va adabiyotlar](#-kurs-ishi-snoskalar-va-adabiyotlar)
- [Loyiha tuzilishi](#-loyiha-tuzilishi)
- [O'rnatish va ishga tushirish](#-ornatish-va-ishga-tushirish)
- [Sozlamalar (.env)](#%EF%B8%8F-sozlamalar-env)
- [Admin buyruqlari](#-admin-buyruqlari)
- [Faoliyat kanali](#-faoliyat-kanali)
- [Xavfsizlik](#-xavfsizlik)
- [Serverga joylash va yangilash](#-serverga-joylash-va-yangilash)

---

## 🆕 So'nggi yangilanishlar (dekabr 2026)

| Versiya | Nima o'zgardi |
|---|---|
| **18.0** | ✏️ Har bir Word/PowerPoint natija ostida «O'zgartirish» (kurs ishi/BMI — 1 ta bepul, keyin 1 500 so'm; boshqalar — 3 ta bepul, keyin 1 000 so'm; dizayn almashtirish bepul): oddiy so'z bilan yoziladi — slayd qo'shish/o'chirish/qayta yozish, dizaynni almashtirish, kurs ishi/BMI paragrafi, titul, hajm (N bet), snoskalar, shrift/interval; ◀️ Oldingi savol / ▶️ Keyingi savol — barcha xizmatlarda |
| **17.9** | 🎓 BMI namunalar asosida: bob bo'yicha xulosalar, amaliy ilovalar, guruh qatori; 📊 kurs ishi/BMI tayyor bo'lgach — shu ish bo'yicha himoya taqdimoti tugmasi (dizayn tanlash, ilmiy rahbar titulda) |
| **17.7** | 🧠 AI yordamchi xotirasi: oxirgi 6 ta suhbat (7 kun) va foydalanuvchi o'zi aytgan faktlar (OTM, yo'nalish…); maxfiy ma'lumot saqlanmaydi; `/xotira` — ko'rish va tozalash |
| **17.6** | 👔 **Rezyume ikki xil**, namuna rasmini ko'rib tanlanadi: 📋 *Ma'lumotnoma (obyektivka)* — davlat tashkilotlari uchun (3×4 rasm, mehnat faoliyati, yaqin qarindoshlar jadvali; lotin/kirill/rus) va 🌍 *Europass CV* — xorijiy universitet va kompaniyalar uchun (qisqa «About me» profili, tajriba, ta'lim, CEFR til jadvali; ingliz/rus/o'zbek) |
| **17.5** | 👤 Admin kartasida username har doim **hozirgi** holatda — Telegram'dan so'rab olinadi, eskisi tarixda qoladi |
| **17.4** | 📣 Marketing postida faqat bitta tugma — «👉 Sinab ko'rish» |
| **17.3** | 📣 Marketing postlari qayta yozildi (32 ta, ~4 oylik aylanma) + yangi alifbo, akademik yangiliklar va rezyume e'lonlari |
| **17.2** | 📶 Foydalanuvchilarni kuzatish: faol / bloklagan (aniq vaqti), kelish manbai (referal / havola), `/user`, `/holatlar`, `/referallar` |
| **17.1** | 🗂 Mustaqil ish OTM namunasi bo'yicha (titul, hudud – joriy yil) · 🔤 yangi alifbo (Ö Ğ Ş Ç) · 🔢 snoskalar ≤ adabiyotlar soni (≤ 100) · 📰 maqola OAK talabi bo'yicha · 📋 tezis konferensiya namunasi bo'yicha |

To'liq ro'yxat: [OZGARISHLAR.md](OZGARISHLAR.md)

---

## 👋 Foydalanuvchi uchun qanday ishlaydi

1. `/start` → tilni tanlash → yangi foydalanuvchiga **4 500 so'm** sovg'a (bitta taqdimotga yetadi).
2. Asosiy menyuning birinchi qatorida:
   - **📋 Xizmatlar va narxlar** — 5 bo'lim, har bir xizmat nima berishi, kim uchunligi va narxi; «▶️» tugmasi bilan ochiladi;
   - **💬 Savol berish** — nima kerakligini oddiy so'z bilan yozish mumkin, AI yordamchi mos xizmatni topib beradi.
3. Xizmat tanlanadi → bot savollar beradi → tayyor fayl keladi. Narx ish boshlanganda balansdan yechiladi,
   texnik xato bo'lsa avtomatik qaytariladi.
4. Pul yetmasa, bot yetmayotgan summani aytadi va **«💳 N so'm to'ldirish»** tugmasini chiqaradi.
5. Har bir tayyor natija ostidagi **«✏️ O'zgartirish»** tugmasi bilan istalgan joyini oddiy so'z bilan o'zgartirish mumkin (kurs ishi/BMI — 1 ta bepul, boshqalar — 3 ta bepul; keyin 1 500 / 1 000 so'm).
6. Boshqa savol bo'lsa — **«👨‍💼 Adminga yozish»** (yoki `/murojaat`): xabar adminga boradi, javobi shu chatga keladi.

---

## ✨ Xizmatlar va narxlar

Narxlar **so'mda**, yagona manba — [`narxlar.py`](narxlar.py) (narxni faqat shu faylda o'zgartiring).
Admin uchun barcha xizmatlar bepul.

### 📚 Asosiy hujjatlar

| Xizmat | Narx (so'm) | Natija |
|---|---|---|
| 📊 Taqdimot | 4 500 | 15 ta dizayn shablonidan biri: diagramma, jadval, sxema, sikl, piramida, ilmiy-akademik matn; o'z shabloningizni ham yuklash mumkin |
| 📄 Kurs ishi (standart) | 10 500 | 25–30 bet: titul, mundarija, kirish, 2 bob, xulosa; bet va yil ko'rsatilgan snoskalar, GOST adabiyotlar; tayyor bo'lgach — 📊 himoya taqdimoti tugmasi |
| 📚 Kurs ishi (kengaytirilgan) | 22 000 | 65–70 bet: 3 bob, ko'proq jadval va grafiklar |
| 🎓 BMI (bitiruv malakaviy ishi) | 31 000 | 65–75 bet: BMI tituli, 3 tilda annotatsiya, ilmiy yangilik, 3 bob + bob bo'yicha xulosalar, 45–55 adabiyot, amaliy ilovalar; 📊 himoya taqdimoti tugmasi |
| 🛡 Himoyaga tayyorlov | 7 000 | Himoya taqdimoti (9–10 slayd) + 7–9 daqiqalik nutq + komissiyaning 15 ta savoli va javoblari |
| 📋 Amaliyot hisoboti | 7 000 | Titul, amaliyot kundaligi (har ish kuni), hisobot, tavsifnoma loyihasi |
| 🗂 Mustaqil ish | 5 500 | OTM namunasi: 12–15 bet, titul (vazirlik, OTM, fakultet, kafedra, bajardi/tekshirdi, pastda tanlangan hudud – joriy yil), reja, kirish, 3 savol, xulosa, snoskalar (≤ adabiyotlar soni), GOST / APA / MLA |
| 📑 Referat | 4 500 | 8–12 betlik referat |
| 📰 Maqola (IMRAD) | 7 000 | OAK jurnallari talabi: UO'K, muallif va muassasa, annotatsiya va kalit so'zlar 3 tilda, kirish, adabiyotlar tahlili va metodologiya, natijalar (jadval), muhokama, xulosa va takliflar, 12–16 adabiyot, matn ichida [1] havolalar |
| 📋 Tezis | 4 500 | Konferensiya to'plami namunasi: 2–3 bet, muallif va muassasa, annotatsiya, kalit so'zlar, bo'limlarsiz yaxlit matn, [1] havolalar, 3–5 adabiyot |
| 🔬 Ilmiy muammo va gipoteza | 4 500 | Dolzarblik, obyekt va predmet, gipoteza, maqsad va vazifalar |

### 🎓 O'qish va imtihon

| Xizmat | Narx (so'm) | Natija |
|---|---|---|
| 📝 Test generatori | 3 500 / 5 500 | Kimga mo'ljallangani tanlanadi (1–4, 5–9, 10–11 sinf, abituriyent, talaba, mutaxassis), 10–50 savol, javoblar alohida tekshiriladi, 1/2/4 variant, o'quvchi varag'i + o'qituvchi kaliti (30 tagacha / 40–50 savol) |
| 🧠 Materialdan test | 3 500 | PDF, Word, rasm yoki matndan test; Telegram quiz + Word + javoblar kaliti |
| ✅ Tayyor test → quiz | 2 000 | Tayyor testni Telegram quizga aylantiradi |
| 📚 Konspekt | 3 500 | Qisqa mazmun, asosiy g'oyalar, atamalar lug'ati, savollar |
| 🎯 Imtihonga tayyorlov | 4 500 | Flash-kartalar, 10 ta test, ehtimoliy savollar, kunlik reja |
| 🧮 Masala yechish | 2 500 | Rasmdagi masalani bosqichma-bosqich yechish (matematika, fizika, kimyo, biologiya) |
| 🎧 Ovozli matn (MP3) | 2 000 | Matn, fayl yoki rasmni audioga aylantirish |

### ✍️ Matn bilan ishlash

| Xizmat | Narx (so'm) | Natija |
|---|---|---|
| 🌍 Ilmiy tarjima | 2 500 | Matn, rasm yoki Word — atamalar saqlangan holda |
| ✍️ Akademik tahrir | 2 000 | Imlo, grammatika va uslub xatolarini tuzatish |
| 🔄 Uslubni o'zgartirish | 2 500 | Akademik, rasmiy yoki neytral uslubda qayta yozish |
| ✨ Qayta ifodalash | 5 500 | Ma'noni saqlab qayta ifodalash; asl va yangi matn yonma-yon |
| 📝 Esse tekshirish | 4 500 | Milliy sertifikat mezonlari (75 ball), PDF hisobot, AI Mentor — **birinchisi bepul** |
| 🎤 Nutq matni | 3 500 | Seminar, himoya, tadbir uchun |
| 📽 Taqdimot uchun nutq | 3 500 | PPTX fayldan har slayd uchun matn |
| 💼 Resume / CV | 5 500 | Ikki tur, namuna rasmini ko'rib tanlanadi: 📋 **Ma'lumotnoma (obyektivka)** — davlat tashkilotlari uchun (3×4 rasm, shaxsiy ma'lumotlar, mehnat faoliyati, 2-betda yaqin qarindoshlar; lotin/kirill/rus) va 🌍 **Europass CV** — xorijiy universitet va kompaniyalar uchun (qisqa «About me» profili, tajriba, ta'lim, CEFR A1–C2 til jadvali; ingliz/rus/o'zbek) |

### 👨‍🔬 Ilmiy izlanuvchi

| Xizmat | Narx (so'm) |
|---|---|
| 📰 OAK jurnallari ro'yxati, xalqaro bazalar, qo'llanmalar | **bepul** |
| 🧭 Maqolaga mos jurnal | 2 500 |
| 📚 Mavzu bo'yicha haqiqiy adabiyotlar (OpenAlex, DOI) | 2 500 |
| 🎯 Mavzu va ixtisoslik mosligi | 2 500 |
| 💡 Dissertatsiya mavzusi (7 variant) | 3 500 |
| 📑 Individual reja PhD / DSc | 10 500 / 16 000 |
| 📝 Bibliografiya (GOST / APA) | 2 000 |
| 🧑‍🏫 Ilmiy maslahatchi (1 savol) | 1 000 |

### 🏅 O'qituvchi va sardorlar (Rag'batlantirish bo'limi)

| Xizmat | Narx (so'm) | Natija |
|---|---|---|
| 🏅 Faxriy yorliq, tashakkurnoma, maqtov yorlig'i, sertifikat, diplom | 2 000 (1 kishi) / 3 500 (2–60 kishi) / 1 000 (bo'sh shablon) | 8 xil dizayn, chop etishga tayyor PDF + rasm, AI yozgan matn, sana — tayyorlangan kun |
| 🎓 Dars to'plami | 5 500 | Tarqatma, savollar, javob kaliti, baholash mezoni, dars rejasi |
| 🏆 Natijalar bo'yicha taqdirlash | 4 500 | Ballarga mos yorliqlar, har biriga shaxsiy maqtov matni, qaydnoma |
| 🎴 Taqdimot + savol kartochkalari | 2 500 (24 tagacha) / 4 500 (25–72) | Taqdimot mazmunidan chop etiladigan savol-javob kartalari: varaqda 4–12 ta, 5 xil shakl, 9 rang yoki kamalak, javob kartada / orqada / kalitda |
| 👥 Mavzularni taqsimlash | 2 000 | O'quvchilar dars o'tadi: guruhlar, sanalar, rollar, rubrika, o'zaro baholash (Word) |
| 🧑‍🏫 Sinf sardori hujjatlari | 3 500 | Bayonnoma, ssenariy, tarbiyaviy soat rejasi, e'lon, hisobot |

### 🔤 Yangi o'zbek alifbosi (Ö, Ğ, Ş, Ç)

O'RQ-1184-son Qonun (21.10.2026) bilan o'zbek lotin alifbosi takomillashtirildi: **o‘ → ö, g‘ → ğ, sh → ş, ch → ç**
(ng va tutuq belgisi ’ saqlanadi), qonun **2027-yil 22-apreldan** kuchga kiradi. Botda:

- `/alifbo` yoki «👤 Kabinet» → «🔤 Alifbo» — «Yangi alifbo» tanlansa, barcha o'zbekcha Word va PowerPoint hujjatlar
  (kurs ishi, BMI, mustaqil ish, referat, maqola, tezis, taqdimot va boshqalar) yangi alifboda yuboriladi;
- tanlanmasa ham har o'zbekcha hujjat ostida «🔤 Yangi alifboda olish» tugmasi bor — bepul, bir bosishda;
- faqat o'zbek-lotin abzaslari o'giriladi: ruscha/inglizcha matn, kirill, URL, DOI va inglizcha so'zlar o'zgarmaydi;
  formatlash, snoskalar va jadvallar saqlanadi ([`alifbo.py`](alifbo.py)).

### 🎁 Bonuslar

- Yangi foydalanuvchiga — **4 500 so'm**.
- Har bir taklif qilingan do'st uchun — **9 000 so'm** (Kabinetdagi «📤 Do'stlarga ulashish»).
- Har dushanba balansi 4 500 so'mdan kam bo'lganlarga shu miqdorgacha to'ldiriladi.
- Promokodlar: `/promo KOD`.

---

## 🤖 AI yordamchi

Foydalanuvchi menyudan tashqari biror narsa yozsa (masalan, «ertaga seminarim bor, slayd kerak», «5-sinf uchun test»,
«qanday to'layman?»), [`yordamchi.py`](yordamchi.py) javob beradi:

- tabiiy tilda qisqa javob + mos 1–3 ta xizmat (narxi va «▶️ Ochish» tugmasi bilan);
- to'lov haqida so'ralsa — balans va «💳 Hisobni to'ldirish» tugmasi;
- botga aloqasi yo'q savolga — muloyim javob va «👨‍💼 Adminga yozish».

**Gallyutsinatsiyaga qarshi himoya:**

- AI faqat [`katalog.py`](katalog.py) dagi xizmatlar va qisqa FAQ asosida javob beradi;
  katalogda yo'q xizmat kaliti tashlab yuboriladi.
- Narxni AI yozmaydi: AI matnidagi narx jumlalari o'chiriladi, narx `narxlar.py` dan qo'yiladi.
- AI matnidan havolalar, `@username`, telefon va karta raqamlari olib tashlanadi.
- Fan bo'yicha savollarga mazmunan javob bermaydi — mos xizmatni (konspekt, referat, test…) taklif qiladi.
- Foydalanuvchi matni AI'ga «faqat ma'lumot» chegarasida beriladi (prompt injection himoyasi).
- Limit: bitta foydalanuvchiga soatiga 20, kuniga 60 ta AI javob; «salom», «rahmat» AI'siz javoblanadi.
- AI ishlamasa — kalit so'zlar bo'yicha zaxira qidiruv.

---

## 💳 To'lov tizimi (so'mda)

[`tolov.py`](tolov.py):

1. «💳 Hisobni to'ldirish» (yoki `/topup`) → summa tanlanadi: 10 000, 20 000, 50 000, 100 000 so'm,
   yetmayotgan summa yoki «✍️ Boshqa summa» (3 000 – 2 000 000 so'm).
2. Karta raqami, egasi va aniq summa ko'rsatiladi (bonus bo'lsa — u ham).
3. Foydalanuvchi **faqat chek rasmini** yuboradi (matn va boshqa fayllar qabul qilinmaydi).
4. Chek adminga keladi: **✅ Tasdiqlash**, **✏️ Boshqa summa** (haqiqatda tushgan summa), **❌ Rad etish** (sababi bilan).
5. Tasdiqlansa — summa + bonus hisobga tushadi, foydalanuvchiga xabar boradi. Tasdiqlash ikki marta bosilsa ham bir marta qo'shiladi.

**Bonus:** birinchi to'lovga **+20%**, 50 000 so'mdan **+10%**, 100 000 so'mdan **+20%** (eng kattasi qo'llanadi).

**Cheklovlar:** bir foydalanuvchida bir vaqtda ko'pi bilan 3 ta tekshirilayotgan chek, cheklar orasida 30 soniya.

**Karta:** admin botda `/karta 8600 1234 5678 9012 | Ism Familiya` deb o'rnatadi (yoki `.env` dagi `CARD_NUMBER`, `CARD_OWNER`).

**Tangadan so'mga o'tish (v17.0):** bot birinchi ishga tushganda balanslar, to'lovlar tarixi va promokod bonuslari
bir marta **×890** qilib o'giriladi (`meta.som_v1` belgisi; eski qiymatlar `meta.som_v1_zaxira` da saqlanadi).
Oylik obuna endi sotilmaydi, faol obunalar muddati tugaguncha amal qiladi.

---

## 🎨 Taqdimot shablonlari

Foydalanuvchi slaydlar sonini kiritgandan keyin 15 ta shablonning rasmli galereyasini ko'radi.
Shablonlar faqat rangi bilan emas, **maketi** bilan ham farq qiladi:

| Slayd turi | Variantlar |
|---|---|
| Titul | 15 xil |
| Sarlavha | 9 xil (chiziq, tasma, chap ustun, raqamli, yorliqli, markaziy naqsh…) |
| Statistika | vertikal/gorizontal ustun, chiziqli va maydon grafik, progress-chiziqlar, lollipop |
| Taqsimot (foizlar) | doughnut, doira, 100% tasma, waffle 10×10, pufakchalar, halqalar |
| Sxemalar (raqamsiz) | **tushunchalar xaritasi** (daraxt yoki markazli), **sikl**, **piramida** |
| Ro'yxat, reja, bosqichlar, jadval, taqqoslash, xulosa | 4–6 xildan |

Diagrammalar PowerPoint'ning haqiqiy diagrammalari — raqamlarni keyin tahrirlash mumkin. AI qoidalari: kamida 3 xil
vizual slayd, ilmiy-akademik uslub, olim va yil faqat aniq bilinganda.

**Taqdimot tili:** o'zbek (lotin va kirill), qoraqalpoq, rus, ingliz, qozoq, qirg'iz, tojik, turk, nemis.
**O'z shabloningiz:** «📎 O'z shablonimni yuklayman» — bot shablon foni, ranglari va shriftlarini saqlab, ichini to'ldiradi.

Shablonlar: Akademik, Minimal, Korporativ, Texno, Tabiat, Gradient, Ijodiy, Milliy naqsh, Qora-oltin,
Ilmiy tadqiqot, Kosmos neon, Jurnal, Startap pitch, Okean, Sinf doskasi.

---

## 📎 Kurs ishi: snoskalar va adabiyotlar

- Har bir sahifada Word snoskalari: muallif, asar, nashriyot, **yil va aniq bet** («– B. 45.»); maqolalarda —
  maqola ichidagi aniq bet.
- Snoska va adabiyotlar ro'yxati bir-biriga to'liq mos (nazorat bosqichi 2 marta aylanadi).
- Ro'yxatga faqat to'liq manbalar kiradi: kitobda nashriyot, yil va umumiy bet soni; maqolada jurnal va betlar.
- **1993-yilgacha nashr etilgan o'zbekcha adabiyotlar kirill yozuvida** yoziladi (asl nashrdagidek).
- **Snoskalar soni foydalanilgan adabiyotlar sonidan oshmaydi** va ko'pi bilan 100 ta (37 ta adabiyot → 37 tagacha
  snoska). Avval olim fikri keltirilgan gaplardagi snoskalar, keyin har bir manbaning birinchi havolasi saqlanadi.
  Kurs ishi, BMI va mustaqil ishda amal qiladi.
- Faqat «Xulosa» (takliflar alohida raqamlanmaydi), «Tadqiqotning materiali» kirishda ko'rsatiladi.

> Eslatma: bet raqamlarini AI beradi; bot ularning kitob hajmidan oshmasligini tekshiradi, lekin haqiqiy kitob bilan
> solishtira olmaydi. Manbalarni kutubxona yoki Google Scholar orqali tekshirib chiqing.

---

## 📁 Loyiha tuzilishi

```
Academic_ai_bot/
├── bot.py                 # Asosiy bot: menyu, xizmatlar, balans, admin panel
├── narxlar.py             # 💱 Narxlar va bonuslar (so'mda) — yagona manba
├── katalog.py             # 📋 Xizmatlar katalogi (3 tilda) — menyu va AI yordamchi uchun bilim bazasi
├── tolov.py               # 💳 Hisobni to'ldirish: summa → karta → chek → admin tasdiqlashi
├── yordamchi.py           # 🤖 AI yordamchi, katalog ko'rinishi, adminga murojaat
├── pptx_themes.py         # Taqdimot shablonlari dvigateli (15 shablon, sxemalar)
├── kurs_ishi.py           # Kurs ishi va BMI generatori (snoskalar, mundarija, jadval, grafik)
├── test_pro.py            # Professional test generatori (auditoriya, Bloom, variantlar)
├── ragbat.py              # 🏅 Rag'batlantirish: yorliqlar, dars to'plami, natijalar
├── ragbat_dizayn.py       # Yorliq dizaynlari (vektor PDF, 8 dizayn, kollaj)
├── ragbat_kartochka.py    # 🎴 Savol kartochkalari, 👥 mavzular taqsimoti
├── xizmatlar_yangi.py     # Konspekt, Imtihonga tayyorlov, Masala, Mustaqil ish (umumiy yordamchilar)
├── xizmatlar_qoshimcha.py # Test markazi, Ovozli matn, Sinf sardori
├── xizmatlar_talaba.py    # Himoyaga tayyorlov, Amaliyot hisoboti, BMI
├── ilmiy_matn.py          # 📰 Maqola (OAK) va konferensiya tezisi: prompt, havolalar, Word
├── rezyume.py             # 👔 Rezyume: ma'lumotnoma (obyektivka) va Europass CV + assets/ namuna rasmlari
├── kuzatuv.py             # 📶 Foydalanuvchi holati (faol/bloklagan), kelish manbai, referallar — admin
├── alifbo.py              # 🔤 Yangi o'zbek alifbosi (Ö Ğ Ş Ç): /alifbo, hujjatlarni o'girish
├── tahrir2.py             # ✏️ Har natija ostida «O'zgartirish» (bepul/pulli): slayd/dizayn, kurs ishi qismi, hajm, snoska, istalgan Word/PPTX
├── qadam_nav.py           # ◀️/▶️ Barcha xizmatlarda oldingi/keyingi savolga o'tish
├── ilmiy_izlanuvchi.py    # 👨‍🔬 Ilmiy izlanuvchi bo'limi
├── oak_jurnallar.py       # OAK ro'yxatini yuklash va kuzatish
├── openalex.py            # OpenAlex: haqiqiy maqolalar va jurnallar
├── ilmiy_qollanma.py      # Qo'llanmalar (3 tilda)
├── ilmiy_shablon.py       # Word hujjatlari uchun umumiy uslub
├── marketing.py           # Haftada 2 marta xizmatlar haqida avtomatik post, /marketing
├── matn_norm.py           # Matnni tartibga keltirish, lotin → kirill
├── uz_apostrof.py         # O‘/G‘ va tutuq belgisini to'g'rilash
├── sahifalash.py          # Word sahifalarini oldindan hisoblash
├── tarjima_shim.py        # Qattiq yozilgan o'zbekcha xabarlarni rus/ingliz foydalanuvchilarga tarjima
├── ai_budget.py           # AI token sarfi nazorati va limitlar
├── security.py            # Xavfsizlik qatlami
├── cloud_db.py            # Bazani Telegram'da zaxiralash
├── deploy/                # Oracle serverga yuklash (upload.ps1, talaba_server_setup.sh)
├── assets/                # Shablon rasmlari va shriftlar
├── requirements.txt       # Python kutubxonalari
├── .env.example           # Sozlamalar namunasi
├── githubga_yuklash.bat   # GitHub'ga xavfsiz yuklash (maxfiy fayllarni tekshiradi)
└── OZGARISHLAR.md         # Versiyalar tarixi
```

Bot ishlaganda papkada `users.json` (foydalanuvchilar bazasi) va loglar paydo bo'ladi — ular `.gitignore` da, GitHub'ga yuklanmaydi.

---

## 🚀 O'rnatish va ishga tushirish

Python **3.10+** kerak (3.11 yoki 3.12 tavsiya etiladi).

### Windows

1. `git clone https://github.com/Eldor24/Academic_ai_bot.git` (yoki **Code → Download ZIP**).
2. `.env.example` dan nusxa olib, nomini `.env` qiling va to'ldiring.
3. `ishga_tushirish.bat` ni ikki marta bosing.

### Linux / macOS

```bash
git clone https://github.com/Eldor24/Academic_ai_bot.git
cd Academic_ai_bot
python3 -m venv venv && source venv/bin/activate
pip install -r requirements.txt
cp .env.example .env && chmod 600 .env   # keyin .env ni tahrirlang
python bot.py
```

> ⚠️ Bitta bot tokeni bilan bir vaqtda faqat **bitta** nusxa ishlashi mumkin (aks holda `409 Conflict`).
> Sinov uchun @BotFather'da alohida bot yarating.

---

## ⚙️ Sozlamalar (.env)

| O'zgaruvchi | Majburiy | Tavsif |
|---|---|---|
| `BOT_TOKEN` | ✅ | Telegram bot tokeni (@BotFather) |
| `DEEPSEEK_API_KEY` | ✅ | DeepSeek API kaliti — matnlarni yaratadi |
| `GEMINI_API_KEY` | ✅ | Google Gemini kaliti — rasm va PDF o'qish, masala yechish |
| `ADMIN_ID` | ✅ | Admin Telegram ID raqami |
| `LOG_CHANNEL_ID` | — | Faoliyat kanali ID si (`0` = o'chirilgan) |
| `CARD_NUMBER`, `CARD_OWNER` | — | To'lov kartasi (yoki botda `/karta` buyrug'i) |
| `DB_CHAT_ID`, `CLOUD_DB` | — | Bazani Telegram'da zaxiralash sozlamalari |
| `AI_DAILY_TOKENS` | — | Kunlik AI token limiti (standart 3 000 000) |
| `AI_USER_DAILY_JOBS` | — | Foydalanuvchiga kunlik AI ishlar soni (standart 25) |
| `AI_MAX_TOKENS_PER_CALL` | — | Bitta AI javobi uzunligi (standart 8000) |

---

## 🛠 Admin buyruqlari

Faqat `ADMIN_ID` egasi ishlata oladi; admin buyruqlari `admin_audit.log` ga yoziladi.

| Guruh | Buyruqlar |
|---|---|
| Panel | `/admin` |
| To'lovlar | `/tolovlar` — kutilayotgan cheklar, `/karta` — to'lov kartasi, `/topupconfirm <id> <so'm>` — qo'lda tasdiqlash |
| Balans (so'mda) | `/addcoin`, `/removecoins`, `/setcoins`, `/coins` |
| Statistika | `/stat`, `/fullstat`, `/activestat`, `/docstat`, `/topstat`, `/toprefs`, `/users`, `/userslist` |
| Foydalanuvchi kartasi | `/user <id yoki @username>` (`/userinfo` ham) — holat, bloklagan vaqti, username tarixi, oxirgi faollik, kim taklif qilgan |
| Faol / bloklaganlar | `/holatlar` — statistika, «🔄 Hammasini tekshirish», bloklaganlar ro'yxati, Excel (CSV) ro'yxat |
| Referallar | `/referallar <id>` — shu odam taklif qilganlar va ularning holati |
| Foydalanuvchilar | `/ban`, `/unban`, `/banlist`, `/resetuser`, `/msg` |
| Promokodlar | `/newpromo KOD BONUS_SO'M MAX KUN [shart]`, `/delpromo`, `/promolist`, `/promostat`, `/promoguide` |
| Xabar tarqatish | `/broadcast`, `/send`, `/send_confirm`, `/cancel_broadcast`, `/marketing` |
| Baza | `/getdb`, `/loaddb`, `/dbinfo`, `/cleanup` |
| AI sarfi | `/aistat` |

Foydalanuvchi buyruqlari: `/start`, `/xizmatlar`, `/kabinet`, `/topup`, `/promo`, `/murojaat`, `/lang`, `/xabarlar`, `/alifbo`, `/xotira`.

**Foydalanuvchilarni kuzatish** ([`kuzatuv.py`](kuzatuv.py)):
- Yangi foydalanuvchi kelganda adminga batafsil xabar: ism, username, ID, Telegram tili, vaqt va **qayerdan kelgani** —
  kimning referal havolasi (taklif qilgan kishi, uning jami referallari, bonus berildimi), maxsus havola (`start=...`)
  yoki oddiy /start. Ostida «Batafsil», «Taklif qilgan kishi», «Uning referallari» tugmalari.
- ID o'zgarmaydi: karta ochilganda bot Telegram'dan **hozirgi** ism va username'ni so'rab oladi (foydalanuvchi botga
  yozmagan bo'lsa ham), oldingilari tarixda qoladi.
- Bloklash: Telegram foydalanuvchi botni bloklaganini darhol xabar qiladi (`my_chat_member`) — aniq vaqti saqlanadi
  va faollik kanaliga yoziladi; xabar yuborishda «blocked» xatosi chiqsa ham holat yangilanadi.
- «🔄 Hammasini tekshirish» har bir foydalanuvchiga ko'rinmas «yozmoqda...» signalini yuboradi (xabar bormaydi):
  kim faol, kim bloklagan, kimning akkaunti o'chirilganini aniqlaydi (500 kishi ≈ 1 daqiqa).

Murojaatlar adminga «↩️ Javob berish» tugmasi bilan keladi; tugma bosilib yozilgan javob foydalanuvchiga yetkaziladi.

---

## 📣 Marketing postlari (avtomatik)

- Har **dushanba va payshanba soat 18:30** (Toshkent) har bir foydalanuvchiga **bitta** xizmat haqida post boradi,
  har kim o'z navbatida: 32 ta post → aylanma taxminan **4 oy**, keyin qaytadan boshlanadi.
- Yangi xizmat **e'lonlari** (masalan, yangi alifbo, rezyume) navbatdan oldin, har kimga bir marta, 45 kun davomida boradi.
- Post ostida faqat bitta tugma — **«👉 Sinab ko'rish»** (bosilsa xizmat darhol ochiladi). Xabarlarni o'chirish: `/xabarlar`.
- Yangi foydalanuvchi tanishuv xabarlarini olayotgan bo'lsa, post yuborilmaydi; botni bloklaganlarga qayta urinilmaydi.
- Admin: `/marketing` (statistika), `/marketing test`, `/marketing yubor`, `/marketing on|off`.

---

## 🗂 Faoliyat kanali

`LOG_CHANNEL_ID` kanaliga yoziladi: foydalanuvchi harakatlari, tayyor hujjatlar (fayli bilan), AI yordamchiga savol va
uning javobi (taklif qilingan xizmatlar bilan), katalog ochilishi, «mablag' yetmadi» holati, to'lov summasi,
chek rasmi, admin qarori, murojaat va admin javobi. Har bir yozuv ostida «🚫 Bloklash» tugmasi bor.

---

## 🔒 Xavfsizlik

- Bot tokeni va API kalitlari log va kanalga tushmaydi; `.env`, `users.json`, loglar, kalitlar `.gitignore` da.
- Bot faqat shaxsiy chatda ishlaydi; ko'p xabar yuborgan foydalanuvchi vaqtincha to'xtatiladi.
- Yuklangan fayllar tekshiriladi: makros, zip-bomba, parolli yoki juda katta fayllar.
- AI so'rovlarida foydalanuvchi matni ko'rsatma sifatida bajarilmaydi (prompt injection himoyasi).
- To'lov callback'lari faqat admin uchun; tasdiqlash idempotent; summa chegaralari.
- AI token nazorati (`ai_budget.py`): kunlik limit, foydalanuvchi limiti, javob uzunligi cheklovi.
- Baza atomik saqlanadi (vaqtinchalik fayl + zaxira nusxa), serverda har yuklashda zaxira olinadi.

Kalit tasodifan oshkor bo'lsa, darhol yangilang: @BotFather'da `/revoke`, DeepSeek va Gemini panelida yangi kalit.

---

## 🌐 Serverga joylash va yangilash

Bot **Oracle Cloud** (Oracle Linux 9) serverida `talaba-bot` systemd xizmati sifatida ishlaydi.

Windows'dan yangilash (PowerShell, bot papkasida):

```powershell
powershell -ExecutionPolicy Bypass -File deploy\upload.ps1 -Key "$HOME\.ssh\oracle.key"
```

- Oddiy yangilash serverdagi `users.json` va `.env` ga **tegmaydi**; yuklashdan oldin baza `zaxira/` ga nusxalanadi
  (oxirgi 20 tasi saqlanadi).
- `-WithEnv` — `.env` ni ham yuklash; `-GetUsers` — serverdagi bazani kompyuterga olish;
  `-WithUsers` — lokal bazani serverga yozish (**ehtiyot bo'ling:** serverdagi yangi foydalanuvchilar yo'qolishi mumkin).
- Xizmat xotira chegarasi bilan ishlaydi (`MemoryHigh` / `MemoryMax`), to'xtatilganda baza saqlab olinadi.

Bir bosishda yangilash (Windows, bot papkasida):

| Fayl | Nima qiladi |
|---|---|
| `YANGILASH.bat` | Avval serverga, muvaffaqiyatli bo'lsa GitHub'ga yuklaydi |
| `serverga_yuklash.bat` | Faqat serverga (`users.json` va `.env` serverda o'zgarmaydi) |
| `githubga_yuklash.bat` | Faqat GitHub'ga (maxfiy fayl ro'yxatga tushib qolsa, yuklashni to'xtatadi) |

SSH kalit `%USERPROFILE%\.ssh\oracle.key` da bo'lishi kerak.

Batafsil: [SERVERGA_YUKLASH.md](SERVERGA_YUKLASH.md) · O'zgarishlar: [OZGARISHLAR.md](OZGARISHLAR.md)

---

## 📌 Eslatma

Bot yaratgan matnlar o'quv maqsadida namuna sifatida mo'ljallangan. Adabiyotlar va bet raqamlarini kutubxona yoki
Google Scholar orqali tekshirib chiqing.

**Muallif:** [@Eldor24](https://github.com/Eldor24) · Telegram: [@endlessscience](https://t.me/endlessscience)
