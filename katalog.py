"""
katalog.py — Academic AI xizmatlari katalogi (yagona bilim manbai)
═══════════════════════════════════════════════════════════════════
Shu ro'yxatdan foydalaniladi:
  • «📋 Xizmatlar va narxlar» — bo'limlar bo'yicha tushunarli katalog (3 tilda, narxlar so'mda);
  • AI yordamchi (yordamchi.py) — foydalanuvchi savoliga FAQAT shu ma'lumotga tayanib javob beradi
    va mos xizmatni tavsiya qiladi (gallyutsinatsiyaga qarshi: katalogda yo'q xizmat taklif qilinmaydi);
  • kalit so'zlar bo'yicha zaxira qidiruv (AI ishlamay qolsa ham mos xizmat topiladi).

Har bir yozuv:
  key   — narx kaliti (narxlar.NARX) yoki bepul xizmat uchun o'z kaliti
  och   — xizmatni ochish kaliti (menyu tugmasi: bot.py → _mk_open_service)
  nom   — {uz, ru, en}
  tav   — {uz, ru, en} qisqa tavsif: nima beriladi, kim uchun
  kal   — qidiruv uchun kalit so'zlar (uz/ru/en, kichik harfda)
  bepul — True bo'lsa narx «bepul» deb ko'rsatiladi
"""
from __future__ import annotations

import re

import narxlar

GURUHLAR = [
    ("asosiy", {"uz": "📚 Asosiy hujjatlar", "ru": "📚 Основные работы", "en": "📚 Main papers"}),
    ("oqish", {"uz": "🎓 O'qish va imtihon", "ru": "🎓 Учёба и экзамены", "en": "🎓 Study and exams"}),
    ("matn", {"uz": "✍️ Matn bilan ishlash", "ru": "✍️ Работа с текстом", "en": "✍️ Text tools"}),
    ("ilmiy", {"uz": "👨‍🔬 Ilmiy izlanuvchi", "ru": "👨‍🔬 Научному соискателю", "en": "👨‍🔬 Researchers"}),
    ("oqituvchi", {"uz": "🏅 O'qituvchi va sardorlar", "ru": "🏅 Учителям и старостам", "en": "🏅 Teachers and class leaders"}),
]


def _x(key, och, guruh, nom, tav, kal, bepul=False):
    return {"key": key, "och": och, "guruh": guruh, "nom": nom, "tav": tav, "kal": kal, "bepul": bepul}


XIZMATLAR = [
    # ── ASOSIY HUJJATLAR ──
    _x("docx", "docx", "asosiy",
       {"uz": "📄 Kurs ishi", "ru": "📄 Курсовая работа", "en": "📄 Course work"},
       {"uz": "25–30 bet (yoki kengaytirilgan 65–70 bet): titul, mundarija, kirish, boblar, xulosa; har sahifada "
              "muallif, yil va bet ko'rsatilgan snoskalar, GOST bo'yicha adabiyotlar. Siz OTM, fan va mavzuni yozasiz. Tayyor bo'lgach — «📊 Himoya taqdimoti» tugmasi.",
        "ru": "25–30 стр. (или расширенная 65–70 стр.): титул, содержание, введение, главы, заключение; сноски с "
              "автором, годом и страницей, литература по ГОСТ. Вы указываете вуз, предмет и тему. После готовности — кнопка «📊 Презентация к защите».",
        "en": "25–30 pages (or extended 65–70): title page, contents, introduction, chapters, conclusion; footnotes "
              "with author, year and page, GOST references. You give the university, subject and topic. When ready — a «📊 Defence presentation» button."},
       "kurs ishi курсовая coursework course work kurs ish"),
    _x("bmi", "bmi", "asosiy",
       {"uz": "🎓 Bitiruv malakaviy ishi (BMI)", "ru": "🎓 ВКР (дипломная работа)", "en": "🎓 Graduation thesis"},
       {"uz": "65–75 bet: BMI titul varag'i, 3 tilda annotatsiya, ilmiy yangilik, 3 bob, 45–55 adabiyot, "
              "bet ko'rsatilgan snoskalar, har bob bo'yicha xulosa, amaliy ilovalar. Tayyor bo'lgach — «📊 Himoya taqdimoti» tugmasi.",
        "ru": "65–75 стр.: титул ВКР, аннотация на 3 языках, научная новизна, 3 главы с выводами, 45–55 источников, сноски, практические приложения, кнопка «📊 Презентация к защите».",
        "en": "65–75 pages: thesis title page, abstract in 3 languages, novelty, 3 chapters with conclusions, 45–55 sources, footnotes, practical appendices, «📊 Defence presentation» button."},
       "bmi bitiruv diplom вкр дипломная выпускная thesis graduation"),
    _x("himoya", "himoya", "asosiy",
       {"uz": "🛡 Himoyaga tayyorlov", "ru": "🛡 Подготовка к защите", "en": "🛡 Defense preparation"},
       {"uz": "Kurs ishi yoki BMI faylingiz asosida: 9–10 slaydli himoya taqdimoti, 7–9 daqiqalik nutq va "
              "komissiyaning 15 ta ehtimoliy savoli javoblari bilan.",
        "ru": "По вашей курсовой или ВКР: презентация на 9–10 слайдов, речь на 7–9 минут и 15 вероятных вопросов комиссии с ответами.",
        "en": "From your course work or thesis: 9–10 slide defense deck, 7–9 minute speech and 15 likely committee questions with answers."},
       "himoya zashita защита defense komissiya комиссия"),
    _x("amaliyot", "amaliyot", "asosiy",
       {"uz": "📋 Amaliyot hisoboti", "ru": "📋 Отчёт по практике", "en": "📋 Internship report"},
       {"uz": "Amaliyot kundaligi (har ish kuni), hisobot va tavsifnoma loyihasi — o'quv, ishlab chiqarish, pedagogik amaliyot uchun.",
        "ru": "Дневник практики (по дням), отчёт и проект характеристики — учебная, производственная, педагогическая практика.",
        "en": "Internship diary (each working day), report and draft reference letter."},
       "amaliyot praktika практика дневник kundalik hisobot internship"),
    _x("pptx", "pptx", "asosiy",
       {"uz": "📊 Taqdimot (PowerPoint)", "ru": "📊 Презентация (PowerPoint)", "en": "📊 Presentation (PowerPoint)"},
       {"uz": "Mavzuni yozasiz → 15 ta dizayndan birini tanlaysiz → tayyor .pptx: diagramma, jadval, sxema, sikl, "
              "piramida, ilmiy-akademik matn. O'z shabloningizni ham yuklash mumkin.",
        "ru": "Пишете тему → выбираете один из 15 дизайнов → готовый .pptx: диаграммы, таблицы, схемы, академический текст.",
        "en": "Write a topic → pick one of 15 designs → ready .pptx with charts, tables, diagrams and academic text."},
       "taqdimot slayd prezentatsiya презентация слайд pptx powerpoint presentation slide"),
    _x("referat", "referat", "asosiy",
       {"uz": "📑 Referat", "ru": "📑 Реферат", "en": "📑 Essay paper (referat)"},
       {"uz": "8–12 betlik tayyor Word fayl: titul, reja, kirish, asosiy qism, xulosa, adabiyotlar.",
        "ru": "Готовый Word на 8–12 стр.: титул, план, введение, основная часть, заключение, литература.",
        "en": "Ready 8–12 page Word file: title, outline, introduction, body, conclusion, references."},
       "referat реферат report essay paper"),
    _x("mustaqil", "mustaqil", "asosiy",
       {"uz": "🗂 Mustaqil ish", "ru": "🗂 Самостоятельная работа", "en": "🗂 Independent work"},
       {"uz": "OTM namunasi bo'yicha 12–15 bet: titul (vazirlik, OTM, fakultet, kafedra, bajardi/tekshirdi, pastda "
              "tanlangan hudud – joriy yil), reja, kirish (dolzarblik, maqsad, vazifalar), 3 savol, xulosa, "
              "adabiyotlar (GOST/APA/MLA); snoskalar soni adabiyotlar sonidan oshmaydi.",
        "ru": "12–15 стр. по образцу вуза: титул (министерство, вуз, факультет, кафедра, выполнил/проверил, город – "
              "текущий год), план, введение, 3 вопроса, заключение, литература; сносок не больше, чем источников.",
        "en": "12–15 pages per university sample: title page (ministry, university, faculty, department, author/"
              "checker, city – current year), outline, introduction, 3 sections, conclusion, references."},
       "mustaqil ish самостоятельная srs срс independent"),
    _x("maqola", "maqola", "asosiy",
       {"uz": "📝 Ilmiy maqola (IMRAD)", "ru": "📝 Научная статья (IMRAD)", "en": "📝 Research article (IMRAD)"},
       {"uz": "OAK jurnallari talabi bo'yicha 8–10 bet: UO'K, muallif va muassasa, annotatsiya va kalit so'zlar 3 tilda, "
              "kirish, adabiyotlar tahlili va metodologiya, natijalar (jadval), muhokama, xulosa va takliflar, "
              "12–16 adabiyot, matn ichida [1] havolalar. O'z ma'lumotlaringizni yozsangiz, natijalar shu asosda.",
        "ru": "8–10 стр. по требованиям ВАК: УДК, аннотация и ключевые слова на 3 языках, введение, обзор и "
              "методология, результаты (таблица), обсуждение, выводы, 12–16 источников, ссылки [1] в тексте.",
        "en": "8–10 pages, journal format: UDC, abstract and keywords in 3 languages, introduction, literature review "
              "and methodology, results (table), discussion, conclusion, 12–16 references, in-text [1] citations."},
       "maqola статья article imrad jurnal scopus oak вак"),
    _x("tezis", "tezis", "asosiy",
       {"uz": "📋 Konferensiya tezisi", "ru": "📋 Тезисы конференции", "en": "📋 Conference abstract"},
       {"uz": "Konferensiya to'plami namunasi: 2–3 bet, sarlavha, muallif va muassasa, annotatsiya, kalit so'zlar, "
              "bo'limlarga ajratilmagan yaxlit ilmiy matn, [1] havolalar va 3–5 ta adabiyot.",
        "ru": "По образцу сборника конференции: 2–3 стр., автор и организация, аннотация, ключевые слова, "
              "сплошной научный текст со ссылками [1], 3–5 источников.",
        "en": "Conference proceedings format: 2–3 pages, author and affiliation, abstract, keywords, continuous "
              "text with [1] citations, 3–5 references."},
       "tezis тезис konferensiya конференция conference abstract"),
    _x("gipoteza", "gipoteza", "asosiy",
       {"uz": "🔬 Ilmiy muammo va gipoteza", "ru": "🔬 Научная проблема и гипотеза", "en": "🔬 Research problem and hypothesis"},
       {"uz": "Magistratura yoki dissertatsiya uchun: dolzarblik, muammo, obyekt va predmet, gipoteza, maqsad va vazifalar.",
        "ru": "Для магистратуры/диссертации: актуальность, проблема, объект и предмет, гипотеза, цели и задачи.",
        "en": "For master's/dissertation: relevance, problem, object and subject, hypothesis, aims and tasks."},
       "gipoteza гипотеза hypothesis muammo dissertatsiya диссертация magistr магистр"),

    # ── O'QISH VA IMTIHON ──
    _x("test", "test", "oqish",
       {"uz": "📝 Test generatori", "ru": "📝 Генератор тестов", "en": "📝 Test generator"},
       {"uz": "Kimga mo'ljallanganini tanlaysiz (1–4, 5–9, 10–11 sinf, abituriyent, talaba, mutaxassis): 10–50 savol, "
              "javoblari alohida tekshirilgan, 1/2/4 variant, o'quvchi varag'i va o'qituvchi kaliti (Word).",
        "ru": "Выбираете аудиторию (1–11 класс, абитуриент, студент, специалист): 10–50 вопросов с проверенными "
              "ответами, 1/2/4 варианта, лист ученика и ключ учителя (Word).",
        "en": "Choose the audience (grades 1–11, applicant, student, professional): 10–50 checked questions, "
              "1/2/4 variants, student sheet and teacher key (Word)."},
       "test тест savol вопрос quiz generator variant вариант dtm abituriyent"),
    _x("ftest", "ftest", "oqish",
       {"uz": "🧠 Materialdan test / quiz", "ru": "🧠 Тест по материалу / квиз", "en": "🧠 Test from material / quiz"},
       {"uz": "Kitob, ma'ruza (PDF, Word, rasm) yuborasiz — undan test tuziladi: Telegram ichida yechiladigan quiz, "
              "Word va javoblar kaliti. Tayyor testingizni quizga aylantirish ham bor.",
        "ru": "Присылаете книгу или лекцию (PDF, Word, фото) — получаете тест: квиз в Telegram, Word и ключ.",
        "en": "Send a book or lecture (PDF, Word, photo) — get a test: Telegram quiz, Word and answer key."},
       "fayldan test pdf kitob ma'ruza quiz квиз викторина лекция material"),
    _x("konspekt", "konspekt", "oqish",
       {"uz": "📚 Konspekt", "ru": "📚 Конспект", "en": "📚 Summary notes"},
       {"uz": "Ma'ruza matni, PDF/Word yoki daftar rasmidan: qisqa mazmun, asosiy g'oyalar, atamalar lug'ati, savollar.",
        "ru": "Из лекции, PDF/Word или фото тетради: краткое содержание, главные идеи, словарь терминов, вопросы.",
        "en": "From a lecture, PDF/Word or notebook photo: summary, key ideas, glossary, review questions."},
       "konspekt конспект summary qisqa mazmun xulosa daftar lecture notes"),
    _x("imtihon", "imtihon", "oqish",
       {"uz": "🎯 Imtihonga tayyorlov", "ru": "🎯 Подготовка к экзамену", "en": "🎯 Exam preparation"},
       {"uz": "Fan yoki mavzular bo'yicha: flash-kartalar, 10 ta test, ehtimoliy savollar va javob rejasi, kunlik reja.",
        "ru": "По предмету или темам: флеш-карточки, 10 тестов, вероятные вопросы и план ответа, план по дням.",
        "en": "Per subject or topics: flashcards, 10 test items, likely questions with answer plans, daily plan."},
       "imtihon экзамен exam sessiya сессия tayyorlov подготовка flash"),
    _x("masala", "masala", "oqish",
       {"uz": "🧮 Masala yechish", "ru": "🧮 Решение задач", "en": "🧮 Problem solving"},
       {"uz": "Masala rasmini yuborasiz — bosqichma-bosqich yechib tushuntiriladi: matematika, fizika, kimyo, biologiya.",
        "ru": "Присылаете фото задачи — пошаговое решение с объяснением: математика, физика, химия, биология.",
        "en": "Send a photo of a problem — step-by-step solution: maths, physics, chemistry, biology."},
       "masala задача matematika математика fizika физика kimyo химия misol yechim problem math"),
    _x("tts", "tts", "oqish",
       {"uz": "🎧 Matnni ovozga (MP3)", "ru": "🎧 Озвучка текста (MP3)", "en": "🎧 Text to speech (MP3)"},
       {"uz": "Matn, PDF yoki rasm yuborasiz — MP3 audio qilib beriladi (o'zbek, rus, ingliz va boshqa ovozlar).",
        "ru": "Текст, PDF или фото — в MP3 (узбекский, русский, английский и др.).",
        "en": "Text, PDF or photo — into MP3 audio (Uzbek, Russian, English and more)."},
       "audio ovoz mp3 tinglash озвучка голос speech voice tts"),

    # ── MATN BILAN ISHLASH ──
    _x("tarjima", "tarjima", "matn",
       {"uz": "🌍 Ilmiy tarjima", "ru": "🌍 Научный перевод", "en": "🌍 Academic translation"},
       {"uz": "Matn, rasm yoki Word fayl — ilmiy uslubda, atamalarni to'g'ri saqlab tarjima (o'zbek ⇄ rus ⇄ ingliz va boshqalar).",
        "ru": "Текст, фото или Word — научный перевод с сохранением терминологии (узб ⇄ рус ⇄ англ и др.).",
        "en": "Text, image or Word file — academic translation keeping terminology (uz ⇄ ru ⇄ en and more)."},
       "tarjima перевод translate translation ingliz rus"),
    _x("grammatika", "grammatika", "matn",
       {"uz": "✍️ Akademik tahrir", "ru": "✍️ Академическая правка", "en": "✍️ Academic editing"},
       {"uz": "Imlo, grammatika va uslub xatolarini tuzatib, matnni ilmiy-akademik ko'rinishga keltiradi (Word fayl bilan).",
        "ru": "Исправляет орфографию, грамматику и стиль, приводит текст к академическому виду.",
        "en": "Fixes spelling, grammar and style and brings the text to an academic register."},
       "grammatika imlo xato tahrir грамматика орфография правка proofreading grammar edit"),
    _x("qayta", "qayta", "matn",
       {"uz": "🔄 Uslubni o'zgartirish", "ru": "🔄 Смена стиля", "en": "🔄 Change of style"},
       {"uz": "Matnni akademik, rasmiy yoki neytral uslubda qayta yozish — mazmun saqlanadi.",
        "ru": "Переписывает текст в академическом, официальном или нейтральном стиле — смысл сохраняется.",
        "en": "Rewrites the text in an academic, formal or neutral style — meaning is kept."},
       "qayta yozish uslub рерайт стиль rewrite style rasmiy"),
    _x("original", "original", "matn",
       {"uz": "✨ Qayta ifodalash", "ru": "✨ Перефразирование", "en": "✨ Paraphrasing"},
       {"uz": "Ma'noni saqlagan holda jumlalarni qayta ifodalaydi, takrorlarni kamaytiradi; asl va yangi matn Word faylda yonma-yon.",
        "ru": "Перефразирует предложения с сохранением смысла; исходный и новый текст рядом в Word.",
        "en": "Paraphrases sentences while keeping meaning; original and new text side by side in Word."},
       "original qayta ifodalash перефраз paraphrase sinonim"),
    _x("esse", "esse", "matn",
       {"uz": "📝 Esse tekshirish", "ru": "📝 Проверка эссе", "en": "📝 Essay check"},
       {"uz": "Milliy sertifikat mezonlari bo'yicha ball (75 dan), xatolar tahlili, PDF hisobot va AI Mentor. Birinchi tekshiruv bepul.",
        "ru": "Балл по критериям Нацсертификата (из 75), разбор ошибок, PDF-отчёт и AI-ментор. Первая проверка бесплатно.",
        "en": "Score by National Certificate criteria (out of 75), error analysis, PDF report and AI mentor. First check is free."},
       "esse эссе essay insho sertifikat сертификат ball балл"),
    _x("nutq", "nutq", "matn",
       {"uz": "🎤 Nutq matni", "ru": "🎤 Текст выступления", "en": "🎤 Speech text"},
       {"uz": "Mavzu, vaqt va auditoriyani yozasiz — seminar, himoya yoki tadbir uchun ravon nutq matni.",
        "ru": "Тема, время и аудитория — готовый текст выступления для семинара, защиты, мероприятия.",
        "en": "Topic, time and audience — a fluent speech for a seminar, defense or event."},
       "nutq речь выступление speech chiqish ma'ruza"),
    _x("spiker", "spiker", "matn",
       {"uz": "📽 Taqdimot uchun nutq", "ru": "📽 Текст к презентации", "en": "📽 Presentation script"},
       {"uz": "PPTX faylingizni yuborasiz — har bir slayd uchun gapiriladigan matn tayyorlanadi.",
        "ru": "Присылаете PPTX — текст для каждого слайда.",
        "en": "Send your PPTX — a script for every slide."},
       "spiker slayd nutq спикер текст к слайдам script presenter"),
    _x("cv", "cv", "matn",
       {"uz": "💼 Resume / CV", "ru": "💼 Резюме / CV", "en": "💼 Resume / CV"},
       {"uz": "Ikki tur, namunasini ko'rib tanlaysiz: 📋 standart rezyume — «Ma'lumotnoma» (obyektivka) davlat "
              "tashkilotlariga ishga kirish uchun (rasm, mehnat faoliyati, yaqin qarindoshlar jadvali; lotin, kirill "
              "yoki rus tilida) va 🌍 Europass CV — xorijiy universitetlar va kompaniyalar uchun (qisqa profil, "
              "tajriba, ta'lim, A1–C2 til darajalari; ingliz, rus yoki o'zbek tilida, AI tarjima qiladi).",
        "ru": "Два вида: 📋 стандартное — «Маълумотнома» (объективка) для госорганизаций (фото, трудовая деятельность, "
              "родственники) и 🌍 Europass CV для зарубежных вузов и компаний (профиль, опыт, языки A1–C2).",
        "en": "Two types: 📋 standard «Ma'lumotnoma» (obyektivka) for Uzbek state organisations and 🌍 Europass CV "
              "for universities and companies abroad (profile, experience, CEFR languages)."},
       "cv resume rezyume резюме ish работа job obyektivka obyektivka ma'lumotnoma объективка europass"),

    # ── ILMIY IZLANUVCHI ──
    _x("iz_oak", "ilmiy", "ilmiy",
       {"uz": "📰 OAK jurnallari ro'yxati", "ru": "📰 Перечень журналов ВАК", "en": "📰 HAC journal list"},
       {"uz": "Jurnal nomini yozasiz — fan tarmog'ingiz bo'yicha OAK ro'yxatida faolmi yoki chiqarilganmi, ko'rasiz. "
              "Scopus/WoS bo'yicha OAK qoidalari va qo'llanmalar ham bor.",
        "ru": "Пишете название журнала — видите, действует ли он в перечне ВАК по вашей отрасли. Также руководства по Scopus/WoS.",
        "en": "Type a journal name — see whether it is active in the HAC list for your field. Guides on Scopus/WoS too."},
       "oak вак jurnal журнал ro'yxat перечень scopus wos", bepul=True),
    _x("iz_mos", "ilmiy", "ilmiy",
       {"uz": "🧭 Maqolaga mos jurnal", "ru": "🧭 Подбор журнала", "en": "🧭 Journal finder"},
       {"uz": "Maqolangiz mavzusiga mos jurnallar (OAK ro'yxati va xalqaro bazalar asosida).",
        "ru": "Подходящие журналы для статьи (перечень ВАК и международные базы).",
        "en": "Journals that fit your article (HAC list and international databases)."},
       "mos jurnal подбор журнала journal finder qayerga chop"),
    _x("iz_adab", "ilmiy", "ilmiy",
       {"uz": "📚 Mavzu bo'yicha adabiyotlar", "ru": "📚 Литература по теме", "en": "📚 Literature search"},
       {"uz": "Mavzu bo'yicha haqiqiy ilmiy manbalar (DOI bilan), GOST/APA formatida.",
        "ru": "Реальные научные источники по теме (с DOI), в формате ГОСТ/APA.",
        "en": "Real scholarly sources on the topic (with DOI), GOST/APA formatted."},
       "adabiyot manba литература источники doi references sources"),
    _x("iz_mavzu", "ilmiy", "ilmiy",
       {"uz": "💡 Dissertatsiya mavzusi variantlari", "ru": "💡 Варианты темы диссертации", "en": "💡 Dissertation topic ideas"},
       {"uz": "Ixtisosligingiz bo'yicha 7 ta mavzu varianti.", "ru": "7 вариантов темы по вашей специальности.",
        "en": "7 topic options for your specialty."},
       "mavzu tanlash тема диссертации topic ideas phd dsc"),
    _x("iz_moslik", "ilmiy", "ilmiy",
       {"uz": "🎯 Mavzu va ixtisoslik mosligi", "ru": "🎯 Тема и специальность", "en": "🎯 Topic vs specialty"},
       {"uz": "Tanlangan mavzu ixtisoslik shifriga mosligini tahlil qiladi.", "ru": "Анализ соответствия темы шифру специальности.",
        "en": "Checks whether a topic fits the specialty code."},
       "ixtisoslik shifr специальность шифр specialty"),
    _x("iz_reja_phd", "ilmiy", "ilmiy",
       {"uz": "📑 Individual reja (PhD/DSc)", "ru": "📑 Индивидуальный план (PhD/DSc)", "en": "📑 Individual plan (PhD/DSc)"},
       {"uz": "Doktorantning individual ish rejasi loyihasi.", "ru": "Проект индивидуального плана докторанта.",
        "en": "Draft individual plan for a doctoral candidate."},
       "individual reja индивидуальный план phd dsc doktorant докторант"),
    _x("iz_bib", "ilmiy", "ilmiy",
       {"uz": "📝 Bibliografiyani rasmiylashtirish", "ru": "📝 Оформление библиографии", "en": "📝 Bibliography formatting"},
       {"uz": "Adabiyotlar ro'yxatini GOST yoki APA bo'yicha to'g'ri shaklga keltiradi.", "ru": "Оформление списка литературы по ГОСТ или APA.",
        "en": "Formats a reference list in GOST or APA."},
       "bibliografiya gost apa библиография оформление bibliography"),
    _x("iz_savol", "ilmiy", "ilmiy",
       {"uz": "🧑‍🏫 Ilmiy maslahatchi", "ru": "🧑‍🏫 Научный консультант", "en": "🧑‍🏫 Research advisor"},
       {"uz": "Ilmiy daraja olish tartibi, maqola chop etish va boshqa savollaringizga maslahat (1 savol).",
        "ru": "Консультация по вопросам защиты, публикаций и т.п. (1 вопрос).", "en": "Advice on degrees, publishing and more (1 question)."},
       "maslahat консультация advisor ilmiy daraja"),

    # ── O'QITUVCHI VA SARDORLAR ──
    _x("rg_bitta", "ragbat", "oqituvchi",
       {"uz": "🏅 Faxriy yorliq, tashakkurnoma, diplom", "ru": "🏅 Грамоты, благодарности, дипломы", "en": "🏅 Certificates and diplomas"},
       {"uz": "8 xil dizayn, chop etishga tayyor PDF + rasm; bitta odamga yoki butun guruhga (har biriga alohida ism bilan).",
        "ru": "8 дизайнов, PDF + картинка для печати; одному человеку или всей группе (с именами).",
        "en": "8 designs, print-ready PDF + image; for one person or the whole class (each with a name)."},
       "faxriy yorliq tashakkurnoma diplom sertifikat грамота благодарность диплом certificate award rag'bat"),
    _x("rg_dars", "ragbat", "oqituvchi",
       {"uz": "🎓 Dars to'plami", "ru": "🎓 Пакет к уроку", "en": "🎓 Lesson pack"},
       {"uz": "Mavzu yoki ma'ruza matningizdan: tarqatma, savollar, javob kaliti, baholash mezoni va dars rejasi.",
        "ru": "Из темы или лекции: раздатка, вопросы, ключ, критерии оценивания и план урока.",
        "en": "From a topic or lecture: handout, questions, answer key, rubric and lesson plan."},
       "dars reja tarqatma урок раздатка lesson plan handout"),
    _x("rg_kart", "rg_kart", "oqituvchi",
       {"uz": "🎴 Taqdimot + savol kartochkalari", "ru": "🎴 Презентация + карточки с вопросами", "en": "🎴 Presentation + question cards"},
       {"uz": "Taqdimot tayyorlanadi, keyin uning mazmunidan chop etiladigan savol-javob kartochkalari: varaqda 4–12 ta, "
              "shakli va rangi tanlanadi, javob kartaning o'zida. Seminarda guruhdoshlarga savol berish uchun.",
        "ru": "Готовится презентация, затем по ней — печатные карточки «вопрос–ответ»: 4–12 на листе, форма и цвет на выбор.",
        "en": "A presentation is made, then printable Q&A cards from its content: 4–12 per sheet, choose shape and colour."},
       "kartochka savol karta seminar карточки вопросы cards flashcard"),
    _x("rg_jadval", "ragbat", "oqituvchi",
       {"uz": "👥 Mavzularni guruhlarga taqsimlash", "ru": "👥 Распределение тем по группам", "en": "👥 Assign topics to groups"},
       {"uz": "O'quvchilar dars o'tadi: guruhlar, sanalar, rollar, baholash rubrikasi va o'zaro baholash varag'i (Word).",
        "ru": "Ученики ведут урок: группы, даты, роли, рубрика и лист взаимооценки (Word).",
        "en": "Students teach: groups, dates, roles, rubric and peer-assessment sheet (Word)."},
       "taqsimlash guruh rol распределение группы роли assign groups"),
    _x("rg_natija", "ragbat", "oqituvchi",
       {"uz": "🏆 Natijalar bo'yicha taqdirlash", "ru": "🏆 Награждение по результатам", "en": "🏆 Awards by results"},
       {"uz": "O'quvchilar ballarini yuborasiz — har biriga ballga mos yorliq va shaxsiy maqtov matni, qaydnoma.",
        "ru": "Присылаете баллы — каждому грамота по результату и личный текст похвалы, ведомость.",
        "en": "Send the scores — each student gets a matching certificate and personal praise, plus a record sheet."},
       "natija ball reyting результаты баллы results scores"),
    _x("sardor", "sardor", "oqituvchi",
       {"uz": "🧑‍🏫 Guruh sardori hujjatlari", "ru": "🧑‍🏫 Документы старосты", "en": "🧑‍🏫 Class leader documents"},
       {"uz": "Yig'ilish bayonnomasi, tadbir ssenariysi, tarbiyaviy soat rejasi, e'lon va hisobot — Word'da.",
        "ru": "Протокол собрания, сценарий мероприятия, план классного часа, объявление и отчёт — в Word.",
        "en": "Meeting minutes, event script, class hour plan, announcement and report — in Word."},
       "sardor bayonnoma ssenariy староста протокол сценарий class leader minutes"),
]

BY_KEY = {x["key"]: x for x in XIZMATLAR}

# Narxi bir nechta variantda bo'lgan xizmatlar («...dan»)
_DAN = {"docx": ("docx", "docx_katta"), "test": ("test", "test_katta"), "ftest": ("ftest", "quiz"),
        "rg_bitta": ("rg_bitta", "rg_guruh", "rg_shablon"), "rg_kart": ("rg_kart", "rg_kart_k"),
        "iz_reja_phd": ("iz_reja_phd", "iz_reja_dsc")}

_SOM = {"uz": "so'm", "ru": "сум", "en": "UZS"}
_BEPUL = {"uz": "bepul", "ru": "бесплатно", "en": "free"}
_DAN_SOZ = {"uz": "{n} so'mdan", "ru": "от {n} сум", "en": "from {n} UZS"}


def narx_matn(key: str, til: str = "uz") -> str:
    x = BY_KEY.get(key)
    if not x:
        return ""
    if x.get("bepul"):
        return _BEPUL.get(til, _BEPUL["uz"])
    keys = _DAN.get(key, (key,))
    vals = [narxlar.NARX[k] for k in keys if k in narxlar.NARX]
    if not vals:
        return ""
    lo = min(vals)
    if len(vals) > 1 and max(vals) != lo:
        return _DAN_SOZ.get(til, _DAN_SOZ["uz"]).format(n=narxlar.som(lo))
    return f"{narxlar.som(lo)} {_SOM.get(til, _SOM['uz'])}"


def nom(key: str, til: str = "uz") -> str:
    x = BY_KEY.get(key) or {}
    return (x.get("nom") or {}).get(til) or (x.get("nom") or {}).get("uz", key)


def guruh_xizmatlari(guruh: str) -> list:
    return [x for x in XIZMATLAR if x["guruh"] == guruh]


def ai_bilim() -> str:
    """AI yordamchi uchun ixcham bilim bazasi (o'zbekcha, narxlar bilan)."""
    out = []
    for g, gnom in GURUHLAR:
        out.append(f"## {gnom['uz']}")
        for x in guruh_xizmatlari(g):
            out.append(f"- [{x['key']}] {x['nom']['uz']} — {narx_matn(x['key'], 'uz')}. {x['tav']['uz']}")
    return "\n".join(out)


def _norm(t: str) -> str:
    t = (t or "").lower().replace("ʻ", "'").replace("‘", "'").replace("’", "'").replace("`", "'")
    return re.sub(r"\s+", " ", t)


def qidir(matn: str, n: int = 3) -> list:
    """Kalit so'zlar bo'yicha mos xizmatlar (AI ishlamasa zaxira va AI javobini tekshirish uchun)."""
    m = _norm(matn)
    sozlar = set(re.findall(r"[\w']{3,}", m))
    natija = []
    for x in XIZMATLAR:
        ball = 0
        for k in x["kal"].split():
            k = _norm(k)
            if len(k) < 3:
                continue
            if k in sozlar:
                ball += 3
            elif any(s.startswith(k[:5]) for s in sozlar if len(k) >= 5):
                ball += 1
        nomz = _norm(x["nom"]["uz"])
        if any(s in nomz for s in sozlar if len(s) >= 5):
            ball += 1
        if ball:
            natija.append((ball, x["key"]))
    natija.sort(key=lambda z: -z[0])
    return [k for _, k in natija[:n]]
