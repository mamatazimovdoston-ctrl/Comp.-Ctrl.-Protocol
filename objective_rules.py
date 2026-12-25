"""Check observable Word properties against the illustrated obyektivka requirements."""
from datetime import date
import re

from docx.text.paragraph import Paragraph

from transliteration import convert

FIELDS = {
    "tug‘ilgan yili": "3",
    "tug‘ilgan joyi": "4",
    "millati": "5",
    "partiyaviyligi": "6",
    "maʼlumoti": "7",
    "tamomlagan": "8",
    "maʼlumoti bo‘yicha mutaxassisligi": "9",
    "ilmiy darajasi": "10",
    "ilmiy unvoni": "11",
    "qaysi chet tillarini biladi": "12",
    "davlat mukofotlari bilan taqdirlanganmi": "13",
    "aʼzosimi": "14",
}
FIELD_LABEL = re.compile(
    r"(?<!\w)(?:xalq\s+deputatlari[^:]{0,270}?)?(" + "|".join(map(re.escape, FIELDS)) + r")(?:\s*\([^)]*\))?\s*:",
    re.IGNORECASE,
)
RELATIONS = set(convert(
    "Отаси Онаси Акаси Опаси Укаси Синглиси Турмуш_ўртоғи Ўғли Қизи "
    "Қайнотаси Қайнонаси Қайнакаси Қайнопаси Қайнукаси Қайнсинглиси", "latin"
).casefold().replace("‘", "'").split())
RELATIONS = {word.replace("_", " ") for word in RELATIONS}
MALE_RELATIONS = {"otasi", "akasi", "ukasi", "o'gli", "qaynotasi", "qaynakasi", "qaynukasi"}
FEMALE_RELATIONS = {"onasi", "opasi", "singlisi", "qizi", "qaynonasi", "qaynopasi", "qaynsinglisi"}


def latin(text):
    return convert(text, "latin").casefold()


TASHKENT_DISTRICTS = {
    "bektemir", "chilonzor", "mirobod", "mirzo ulug‘bek", "olmazor",
    "sergeli", "shayxontohur", "uchtepa", "yakkasaroy", "yangihayot",
    "yunusobod", "yashnobod",
}
FOREIGN_PLACE = re.compile(r"respublikasi|federatsiyasi|\bshtati\b")


def relative_birth_issue(born):
    match = re.fullmatch(r"\d{4}\s+yil,\s*(\S.*)", " ".join(born.split()))
    if not match:
        return "19-band", "«1965 йил, Сардоба тумани» shaklida yozing."
    place = match[1]
    if FOREIGN_PLACE.search(place) and not place.startswith("o‘zbekiston"):
        if "tumani" in place or "," not in place or not re.search(r"(viloyati|shahri|shtati)$", place):
            return "19.1-band", "xorij uchun davlat va viloyat yoki shaharni yozing. Tumanni olib tashlang."
        return None
    if place == "toshkent shahri":
        return None
    district = place.removesuffix(" tumani")
    if "toshkent shahri" in place or district in TASHKENT_DISTRICTS:
        return "19-band", "Toshkent shahri uchun tumanni yozmang. «Тошкент шаҳри» deb yozing."
    if re.search(r"\bviloyati?\b", place) or not re.search(r"\b(tumani|shahri)$", place):
        return "19-band", "viloyatni olib tashlang. Tug‘ilgan tuman yoki shaharni qoldiring."
    return None


MONTH = r"(?:yanvar|fevral|mart|aprel|may|iyun|iyul|avgust|senty?abr|okty?abr|noyabr|dekabr)"
MONTH_RANGE = re.compile(rf"\b{MONTH}\s*[-–]\s*{MONTH}\b")


def employment_details(details):
    line = " ".join(MONTH_RANGE.sub("", details).split())
    if re.search(r"\b(talabasi|tinglovchisi|o‘quvchisi)\b", line):
        return None, None
    match = re.fullmatch(
        r"(.+\b(?:sudi|boshqarmasi|bo‘limi|vazirligi|idorasi|korxonasi|tashkiloti|mchj|aj)ning) (.+)", line
    )
    return match.groups() if match else (None, None)


def check_career(work_text, issues, reminders):
    periods = list(re.finditer(
        r"(?m)^[ \t]*(\d{4})\s*(?:[-–]\s*(\d{4})\s+yy\.|y\.\s*[-–]\s*h\.\s*q\.)", work_text
    ))
    previous_start = 0
    previous_end = 0
    previous_employer = None
    previous_role = None
    group_reported = False
    for index, period in enumerate(periods):
        stop = periods[index + 1].start() if index + 1 < len(periods) else len(work_text)
        details = work_text[period.end():stop].strip()
        start = int(period[1])
        end = int(period[2]) if period[2] else None
        location = f"Mehnat faoliyati, {index + 1}-yozuv"
        employer, role = employment_details(details)
        if not employer or employer != previous_employer or start != previous_end:
            group_reported = False
        elif role != previous_role and not group_reported:
            group_reported = True
            issues.append(f"15.4-band · Mehnat faoliyati, {index}- va {index + 1}-yozuvlar · "
                          "bir tashkilotdagi ketma-ket lavozimlarni umumiy davr bilan bir qatorda vergul orqali yozing.")
        previous_employer, previous_role = employer, role
        if end == start and not MONTH_RANGE.search(details):
            issues.append(f"15.6-band · {location} · {start}–{end} yillari ostiga oylarni yozing, masalan «февраль–декабрь».")
        if re.search(r"\b(?:maktab|kollej|litsey)\w*\s+(?:o‘quvchisi|talabasi)\b", details):
            issues.append(f"15.3-band · {location} · maktab, kollej yoki litseydagi o‘qish davrini olib tashlang.")
        if end and start < previous_start:
            issues.append(f"15.2-band · {location} · ish va o‘qish davrlarini boshlanish yili bo‘yicha tartiblang.")
        if previous_end and start > previous_end + 1 and "izoh" not in work_text:
            reminders.append(f"15.9-band · {previous_end}–{start} oralig‘ida uzilish bo‘lsa, sababini kursivda izohlang.")
        if not end and re.search(r"talabasi|tinglovchisi|sirtqi", details) and index != len(periods) - 2:
            reminders.append(f"15.10-band · {location} · hozirgi sirtqi o‘qishni amaldagi ish joyidan oldin yozing.")
        previous_start = start
        previous_end = end


def is_bold(run, paragraph):
    if run.bold is not None:
        return run.bold
    for style in (run.style, paragraph.style):
        visited = set()
        while style is not None and style.style_id not in visited:
            visited.add(style.style_id)
            if style.font.bold is not None:
                return style.font.bold
            style = style.base_style
    return False


def check_family_heading(paragraphs, issues, reminders):
    lines = [p for p in paragraphs if p.text.strip()]
    heading = next((i for i, p in enumerate(lines) if re.search(
        r"yaqin\s+qarindoshlari\s+haqida", latin(p.text)
    )), None)
    if heading is None:
        issues.append("16.5-band · jadvaldan oldin «[F.I.O.]нинг яқин қариндошлари ҳақида» sarlavhasini yozing.")
        return
    title = lines[heading]
    name = re.match(r"(.+?)ning\s+yaqin", latin(title.text).strip())
    if not name:
        issues.append("16.5-band · sarlavhada F.I.O.dan keyin «нинг яқин қариндошлари ҳақида» yozing.")
    else:
        for index, paragraph in enumerate(lines[:heading]):
            if latin(paragraph.text).strip() == "maʼlumotnoma" and index + 1 < heading:
                full_name = " ".join(latin(lines[index + 1].text).split())
                if len(full_name.split()) >= 2 and not re.search(r"\d", full_name) and full_name != " ".join(name[1].split()):
                    reminders.append("1 va 16.2-bandlar · asosiy sarlavha va qarindoshlar sarlavhasidagi F.I.O. farq qiladi. Pasport bilan solishtiring.")
                break
    suffix = re.search(r"(?:нинг|ning)\s+(?:яқин|yaqin)\b", title.text, re.I)
    if suffix:
        offset = 0
        for run in title.runs:
            boundary = max(0, suffix.start() - offset)
            bold = is_bold(run, title)
            if (run.text[:boundary].strip() and not bold) or (run.text[boundary:].strip() and bold):
                issues.append("16.5-band · sarlavhada faqat F.I.O.ni qalin yozing. «нинг яқин қариндошлари ҳақида» oddiy yoziladi.")
                break
            offset += len(run.text)
    following = lines[heading + 1:heading + 3]
    if not following or re.sub(r"\s+", "", latin(following[0].text)) != "maʼlumot":
        issues.append("16.3-band · sarlavhadan keyin «М А Ъ Л У М О Т» yozing.")
        return
    if len(following) < 2 or "qarindosh" in latin(following[1].text):
        issues.append("16.3-band · «М А Ъ Л У М О Т»dan keyin xodimning amaldagi manzilini yozing.")
    for label, paragraph in zip(("М А Ъ Л У М О Т", "Manzil"), following):
        if any(r.font.size is not None and r.font.size.pt != 12 for r in paragraph.runs if r.text.strip()):
            issues.append(f"16.3-band · «{label}» satrini 12 pt qiling.")
        fmt = paragraph.paragraph_format
        if any(space is not None and space.pt != 6 for space in (fmt.space_before, fmt.space_after)):
            reminders.append(f"16.3-band · «{label}» satrida abzasdan oldin va keyin 6 pt interval qo‘ying.")


def check_word(doc, *, converted=False):
    issues = []
    reminders = []
    paragraphs = [Paragraph(node, doc._body) for node in doc.element.body.xpath(".//w:p")]
    text = "\n".join(latin(p.text) for p in paragraphs)
    if "maʼlumotnomani shakllantirish bo‘yicha maxsus talablar" in text and "21.6." in text:
        raise ValueError("Bu faylda namuna va yo‘riqnoma bor. Tekshirish uchun o‘zingiz to‘ldirgan obyektivkani yuboring.")
    career = re.search(r"\bmehnat\s+faoliyati\b", text)
    relatives = re.search(r"\byaqin\s+qarindoshlari\s+haqida\b", text)
    profile = text[:career.start()] if career else text
    if not re.search(r"\bmaʼlumotnoma\b", profile):
        issues.append("1-band · «МАЪЛУМОТНОМА» sarlavhasi topilmadi.")
    margins = [(doc.sections[0], "1.1", (1.5, 2.5, 1, 1))]
    margin_issues = []
    if relatives:
        if len(doc.sections) > 1:
            margins.append((doc.sections[-1], "16.4", (1, 1, 1, 1)))
        else:
            margin_issues.append("16.4-band · qarindoshlar qismida har tomondan 1 sm hoshiya qo‘ying.")
    for section, rule, expected in margins:
        for name, value, target in zip(("yuqori", "chap", "pastki", "o‘ng"),
                                      (section.top_margin, section.left_margin, section.bottom_margin, section.right_margin),
                                      expected):
            if value is None or abs(value.cm - target) > 0.05:
                actual = f"{value.cm:.2f}".rstrip("0").rstrip(".").replace(".", ",") if value is not None else None
                location = "Qarindoshlar sahifasi" if rule == "16.4" else "Ma’lumotnoma sahifasi"
                measured = f"{actual} sm → " if actual is not None else ""
                margin_issues.append(f"{rule}-band · {location}, {name} hoshiya · {measured}{target:g} sm.")
    if converted and margin_issues:
        reminders.append("1.1 va 16.4-bandlar · .doc faylni o‘qishda hoshiyalar o‘zgarishi mumkin. "
                         "Word’da birinchi sahifaning yuqori hoshiyasini 1,5 sm, chapini 2,5 sm, "
                         "qolganlarini 1 sm, qarindoshlar sahifasida barcha hoshiyalarni 1 sm qilib tekshiring.")
    else:
        issues.extend(margin_issues)
    for paragraph in paragraphs:
        title = " ".join(latin(paragraph.text).split())
        if title not in {"maʼlumotnoma", "mehnat faoliyati"}:
            continue
        sizes = [run.font.size for run in paragraph.runs if run.text.strip() and run.font.size is not None]
        if any(abs(size.pt - 14) > 0.01 for size in sizes):
            issues.append(f"Format · «{paragraph.text.strip()}» sarlavhasini 14 pt qilib yozing.")
    pictures = doc.element.body.xpath(".//wp:inline[.//a:blip]/wp:extent | .//wp:anchor[.//a:blip]/wp:extent")
    if not pictures:
        issues.append("Fotosurat · Word hujjatida rasm topilmadi.")
    elif not any(abs(int(pic.get("cx", "0")) / 360000 - 3.5) <= 0.08
                 and abs(int(pic.get("cy", "0")) / 360000 - 4.5) <= 0.08 for pic in pictures):
        reminders.append("Fotosurat · tavsiya etilgan o‘lcham 3,5 × 4,5 sm (eni × bo‘yi). "
                         "Kerak bo‘lsa, Word’da rasmni tanlab, «O‘lcham» bo‘limida sozlang.")

    matches = list(FIELD_LABEL.finditer(profile))
    values = {}
    for index, match in enumerate(matches):
        end = matches[index + 1].start() if index + 1 < len(matches) else len(profile)
        values[match[1]] = profile[match.end():end].strip()
    birth = values.get("tug‘ilgan yili", "").splitlines()
    if birth:
        try:
            match = re.fullmatch(r"(\d{2})\.(\d{2})\.(\d{4})\s+y\.", birth[0])
            if not match:
                raise ValueError
            day, month, year = map(int, match.groups())
            date(year, month, day)
        except ValueError:
            issues.append("3-band · tug‘ilgan sanani «20.08.1985 й.» shaklida yozing.")
    place = values.get("tug‘ilgan joyi", "")
    if "," in place or ("toshkent shahri" in place and re.search(r"\btumani\b", place)):
        issues.append("4–4.3-bandlar · tug‘ilgan joyda vergul ishlatmang. Toshkent shahri uchun tumanni yozmang.")
    place_text = " ".join(place.split())
    if place_text and place_text != "toshkent shahri":
        if FOREIGN_PLACE.search(place_text):
            if "tumani" in place_text:
                issues.append("4.3-band · xorijda tug‘ilgan joyda davlat va viloyat yoki shaharni yozing.")
        elif not re.fullmatch(r".+ viloyati? .+ (?:tumani|shahri)", place_text) or re.search(r"\bviloyat\b", place_text):
            issues.append("4–4.2-bandlar · avval viloyat nomini «viloyati» shaklida, keyin tuman yoki shaharni yozing.")
    party = values.get("partiyaviyligi", "")
    if party and party != "partiyasiz" and not re.search(r"\(\d{4}\s+y\.\)\s*$", party):
        issues.append("6-band · «партиясиз» yoki partiya nomi va «(2015 й.)» shaklidagi yilni yozing.")
    education = values.get("maʼlumoti", "")
    if education and education not in {"oliy", "o‘rta-maxsus", "o‘rta"}:
        issues.append("7-band · tamomlangan ta’lim darajasini yozing: «олий», «ўрта-махсус» yoki «ўрта».")
    schools = values.get("tamomlagan", "")
    specialty = values.get("maʼlumoti bo‘yicha mutaxassisligi", "")
    if education == "o‘rta" and any(value and value not in {"–", "—", "-"} for value in (schools, specialty)):
        issues.append("8.7 va 9.1-bandlar · faqat maktab tugatilgan bo‘lsa, ikki maydonga «–» qo‘ying.")
    if education == "oliy" and re.search(r"fakultet|nomidagi", schools):
        issues.append("8–8.1-bandlar · «Тамомлаган»da fakultet va atoqli shaxs nomini olib tashlang.")
    years = re.findall(r"(?m)^\s*(\d{4})\s+y\.", schools)
    study_format = r"\((?:kunduzgi|sirtqi|kechki|magistratura)\)"
    if education == "o‘rta-maxsus" and not re.search(r"(?m)^\s*\d{4}\s+y\.\s*[^()\W]", schools):
        issues.append("8–8.7-bandlar · «Тамомлаган»da bitirgan yil va o‘quv yurti nomini yozing. "
                      "Texnikum uchun namuna «2024 й. Самарқанд вилояти юридик техникумини».")
    if schools and education == "oliy" and not years:
        issues.append("8-band · «Тамомлаган» maydonida yilni «2010 й.» shaklida yozing.")
    if education == "oliy" and re.search(r"\b(?:kollej|litsey|litsei|maktabini)", schools) and "sudyalar oliy maktabi" not in schools:
        issues.append("8.5-band · oliy ta’limdan oldingi kollej yoki litseyni yozmang.")
    school_entries = re.split(r"(?m)(?=^[ \t]*\d{4}\s+y\.)", schools)
    if education == "oliy":
        for entry in school_entries:
            year = re.match(r"(\d{4})\s+y\.\s*(.*)", entry.strip(), re.S)
            if not year or year[2].startswith(("nostrifikatsiya", "tan olingan")):
                continue
            if re.search(r"\b(?:kollej|litsey|litsei)", entry):
                continue
            if not re.search(study_format, entry):
                issues.append(f"8-band · «Тамомлаган», {year[1]} yil · OTM nomidan keyin ta’lim shaklini qavsda ko‘rsating.")
            if re.search(r"\b(?:universiteti|instituti|akademiyasi)\s*\(", entry):
                issues.append(f"8-band · «Тамомлаган», {year[1]} yil · OTM nomini «университетини» kabi «ни» bilan tugating.")
        if re.search(r"\b(?:tojikiston|rossiya|qirg‘iziston|qozog‘iston|ozarbayjon)\b", schools) and not re.search(
            r"nostrifikatsiya|tan olingan", schools
        ):
            reminders.append("8.3–8.4-bandlar · xorijda olingan diplom uchun tan olingan yilni ham ko‘rsating.")
    if education == "o‘rta-maxsus" and any(
        re.search(r"\b(?:kollej|litsey|litsei)", entry) and re.search(study_format, entry)
        for entry in school_entries
    ):
        issues.append("8.6-band · kollej yoki litsey uchun o‘qish shaklini olib tashlang.")
    if "malaka oshirish" in schools and re.search(r"oylik|haftalik", schools):
        issues.append("8.8-band · qisqa malaka oshirish kurslarini yozmang.")
    graduation_years = re.findall(r"(?m)^\s*(\d{4})\s+y\.(?!\s*(?:nostrifikatsiya|tan olingan))", schools)
    if graduation_years != sorted(graduation_years):
        issues.append("8.2-band · tamomlagan muassasalarni yil tartibida yozing.")
    if re.search(r"yurisprudent?siya", specialty):
        issues.append("9-band · mutaxassislik · «юриспруденция» o‘rniga «ҳуқуқшунос» yozing.")
    if "," in specialty:
        issues.append("9.2-band · mutaxassisliklarni vergulsiz alohida qatorlarga yozing.")
    for field, rule in (("ilmiy darajasi", "10"), ("ilmiy unvoni", "11")):
        value = values.get(field, "")
        if value and value not in {"yo‘q", "-", "–", "—"} and not re.match(r"\d{4}\s+y\.\s+\S", value):
            issues.append(f"{rule}-band · «{field}»da olingan yil va nomini yozing.")
    languages = values.get("qaysi chet tillarini biladi", "")
    if "lug‘at yordamida" in languages or "o‘rta daraja" in languages:
        issues.append("12-band · lug‘at yordamida yoki o‘rta darajada biladigan tilni olib tashlang.")
    if languages.count("tilini") > 1:
        issues.append("12.1-band · tillarni «рус, инглиз ва немис тилларини» shaklida yozing.")

    for field, band in FIELDS.items():
        if not values.get(field) and not (field == "tamomlagan" and education == "o‘rta-maxsus"):
            label = "Deputatlik yoki saylanadigan organ a’zoligi" if band == "14" else field
            issues.append(f"{band}-band · «{label}» maydonini to‘ldiring.")
    awards = values.get("davlat mukofotlari bilan taqdirlanganmi", "")
    if awards and awards != "yo‘q":
        if re.search(r"esdalik nishoni", awards):
            issues.append("13.1-band · esdalik nishonini davlat mukofotlari ro‘yxatiga kiritmang.")
        elif not re.match(r"\d{4}\s+y\.\s+\S", awards):
            issues.append("13-band · davlat mukofotining olingan yili va nomini yozing.")
    membership = values.get("aʼzosimi", "")
    if membership and membership != "yo‘q" and not re.match(r"\d{4}\s+y\.\s+\S", membership):
        issues.append("14-band · saylangan yil va organni yozing. A’zo bo‘lmasa «йўқ» deb yozing.")
    start = re.search(r"(?m)^\s*\d{4}\s+yil[^\n]*", profile)
    if start and not re.fullmatch(r"\s*\d{4}\s+yil\s+[1-9]\d?\s+\S+dan\s*", start[0]):
        issues.append("2-band · ish boshlash sanasini «2021 йил 4 январдан» shaklida yozing.")
    elif not start:
        issues.append("2-band · amaldagi lavozimning ish boshlash sanasini kiriting.")
    if start:
        position = profile[start.end():matches[0].start() if matches else len(profile)].strip()
        if not position or re.search(r"\b(?:jib|fib)\b", position):
            issues.append("2-band · amaldagi sud nomi va lavozimni to‘liq, qisqartmasiz yozing.")
    if not career:
        issues.append("15-band · «МЕҲНАТ ФАОЛИЯТИ» bo‘limi topilmadi.")
    else:
        work_text = text[career.end():relatives.start() if relatives else len(text)]
        check_career(work_text, issues, reminders)
        if re.search(r"(?m)^\s*\d{1,2}[./]\d{2,4}.*[-–]", work_text):
            issues.append("15.7-band · ish davrini «2010-2021 йй.» shaklida yozing.")
        spans = re.findall(r"(?m)^\s*(\d{4})\s*[-–]\s*(\d{4})([^\n]*)", work_text)
        if any(not re.match(r"\s+yy\.(?:\s|$)", tail) for _, _, tail in spans):
            issues.append("15.7-band · tugallangan davr oxirida «йй.» yozing.")
        if any(int(begin) > int(end) for begin, end, _ in spans):
            issues.append("15-band · ish davrida boshlanish va tugash yillarini tekshiring.")
        if not re.search(r"(?m)^\s*\d{4}\s+y\.\s*[-–]\s*h\.\s*q\.", work_text):
            issues.append("15.8-band · amaldagi ish davrini «2021 й.-ҳ.қ.» shaklida ko‘rsating.")

    check_family_heading(paragraphs, issues, reminders)
    relative_table = next((table for table in doc.tables if table.rows and table.rows[0].cells and
                           "qarindoshligi" in re.sub(r"[-\s]+", "", latin(table.rows[0].cells[0].text))), None)
    if relative_table is None or len(relative_table.columns) != 5:
        issues.append("16-band · yaqin qarindoshlar jadvali 5 ustunli bo‘lishi kerak.")
        return issues, reminders

    if any(run.bold is False for cell in relative_table.rows[0].cells for p in cell.paragraphs
           for run in p.runs if run.text.strip()):
        issues.append("16.6-band · qarindoshlar jadvalidagi ustun nomlarini qalin yozing.")

    for number, row in enumerate(list(relative_table.rows)[1:], 2):
        cells = row.cells
        if len(cells) != 5:
            issues.append(f"16-band · qarindoshlar jadvali {number}-qator tuzilishini tekshiring.")
            continue
        kin, name, born, work, address = [latin(c.text).strip() for c in cells]
        if not any((kin, name, born, work, address)):
            continue
        relation = " ".join(cells[0].text.split())[:40]
        location = f"{relation or 'Qarindoshligi'} · jadvalning {number}-qatori"
        if any(run.bold is False for p in cells[0].paragraphs for run in p.runs if run.text.strip()):
            issues.append(f"16.6-band · {location} · qarindoshlik nomini qalin yozing.")
        if any(run.bold is True for cell in cells[1:] for p in cell.paragraphs for run in p.runs if run.text.strip()):
            issues.append(f"16.6-band · {location} · birinchi ustundan boshqa ma’lumotlarni oddiy yozing.")
        normalized_kin = re.sub(r"-\s*", "", kin).replace("\n", " ").replace("‘", "'")
        if normalized_kin in {"bobosi", "buvasi", "buvisi", "amakisi", "tog‘asi", "tog'asi", "xolasi"}:
            issues.append(f"17.1-band · {location} · bu qarindoshni jadvaldan olib tashlang.")
        elif normalized_kin not in RELATIONS and not re.match(r"qayin(?:ota|ona|aka|opa|uka|singil)", normalized_kin):
            issues.append(f"17-band · {location}, qarindoshligi · «Отаси» kabi uchinchi shaxs shaklini yozing.")
        if birth_error := relative_birth_issue(born):
            band, correction = birth_error
            actual = " ".join(cells[2].text.split())[:160]
            province = re.fullmatch(
                r"(\d{4} (?:йил|yil),) .+? (?:вилояти?|viloyati?),? (.+ (?:тумани|tumani|шаҳри|shahri))",
                actual, re.I,
            )
            if province and band == "19-band":
                proposed = f"{province[1]} {province[2]}"
                if not relative_birth_issue(latin(proposed)):
                    correction = proposed
            issues.append(f"{band} · {location} · Tug‘ilgan yili va joyi\n❌ {actual or 'Bo‘sh'}\n✅ {correction}")
        if not name:
            issues.append(f"18-band · {location} · F.I.O. maydonini to‘ldiring.")
        elif name.startswith("(") or name.count("(") != name.count(")"):
            issues.append(f"18.1-band · {location} · avval hozirgi familiyani, keyin avvalgisini qavsda yozing.")
        if re.search(r"qayin(?:ota|ona|aka|opa|uka|singil)", kin):
            issues.append(f"17.4-band · {location} · «қайнонаси» kabi so‘zlarda «й» va «н» orasiga «и» qo‘shmang.")
        if normalized_kin == "qaynsinglisi" and not re.fullmatch(r"qaynsing-\s*lisi", kin):
            issues.append(f"17.3-band · {location} · «Қайнсинг-лиси»ni ikki qatorga bo‘lib yozing.")
        elif normalized_kin != "qaynsinglisi" and "-" in kin:
            issues.append(f"17.3-band · {location} · qarindoshlik so‘zini bo‘g‘inlab ajratmang.")
        merged = cells[3]._tc is cells[4]._tc
        if ("vafot etgan" in work or "nikoh bekor qilingan" in work) and not merged:
            issues.append(f"17.2/20.14-bandlar · {location} · ish joyi va yashash joyi kataklarini birlashtiring.")
        status = " ".join(work.split())
        replacement = None
        if normalized_kin in MALE_RELATIONS and status.startswith("uy bekasi"):
            replacement = "Вақтинча ишсиз"
        elif normalized_kin in FEMALE_RELATIONS and status.startswith(("vaqtincha ishsiz", "vaktincha ishsiz")):
            replacement = "Уй бекаси"
        elif status.startswith("vaktincha ishsiz"):
            replacement = "Вақтинча ишсиз"
        if replacement:
            actual = " ".join(cells[3].text.split())
            if not re.search(r"[а-яёўғҳқ]", actual, re.I):
                replacement = convert(replacement, "latin")
            issues.append(f"20.5-band · {location} · Ish joyi va lavozimi\n❌ {actual[:150]}\n✅ {replacement}"
                          "\nIlgari ishlagan bo‘lsa, oxirgi ish joyi va lavozimini ham yozing.")
        if not work:
            issues.append(f"20-band · {location} · ish joyi va lavozimi maydonini to‘ldiring.")
        if "nafaqada" in work:
            issues.append(f"20.1-band · {location}, ish joyi · «Пенсияда» deb yozing.")
        if status.startswith("pensiyada") and "ilgari" not in status and "ishlaydi" in status:
            issues.append(f"20.4-band · {location} · ishlayotgan pensionerning hozirgi ish joyi va lavozimini yozing. «Пенсияда»ni olib tashlang.")
        if re.search(r"\b(?:mtm|mtt|bog‘cha)", status) and "tarbiyalanuvchi" in status:
            if not re.search(r"\b(?:tuman|shahar)\b", status) or not re.search(r"\d+|nomli|[«“\"]", status):
                issues.append(f"20.7-band · {location} · bog‘cha joylashgan tuman, raqami yoki nomini yozing.")
        if status in {"xususiy tadbirkor", "yakka tartibdagi tadbirkor", "yatt"}:
            issues.append(f"20.12-band · {location} · tadbirkorlik faoliyati turini qavs ichida yozing.")
        if re.fullmatch(r"pensiyada[. ]*", status):
            issues.append(f"20.1–20.2-bandlar · {location} · oldingi ish joyi va lavozimini yoki «илгари ишламаган»ni yozing.")
        if re.fullmatch(r"i{1,2}\s+guruh nogironi[. ]*", status):
            issues.append(f"20.3-band · {location} · oldingi ish joyini yoki «илгари ишламаган»ni yozing.")
        if ("bola parvarishlash ta" in status or "homiladorlik ta" in status or "tug‘ish ta" in status) and "ilgari" not in status:
            issues.append(f"20.6-band · {location} · ta’til turi bilan birga oldingi ish joyi va lavozimini yozing.")
        if "vafot etgan" in status and (not re.search(r"\b\d{4}\s+yil(?:da)?\b", status) or "ilgari" not in status):
            issues.append(f"20.14–20.15-bandlar · {location} · vafot yili va oxirgi ish joyini yoki «илгари ишламаган»ni yozing.")
        if "nikoh bekor qilingan" in status and (not re.search(r"\b\d{4}\s+yil", status) or not re.search(r"sud|fhdyo", status)):
            issues.append(f"17.2-band · {location} · nikohni bekor qilgan organ va qaror sanasini yozing.")
        if "maktab" in status and "o‘quvchisi" in status:
            if any(status.startswith(f"{district} tuman") for district in TASHKENT_DISTRICTS):
                issues.append(f"20.8-band · {location} · Toshkent shahridagi maktab uchun tuman o‘rniga «Тошкент шаҳар» yozing.")
            elif "viloyat" in status or re.search(r"(o‘rta|umumtaʼlim)\s+maktab", status):
                issues.append(f"20.8-band · {location} · viloyat, «ўрта» va «умумтаълим»ni olib tashlang.")
            elif not re.search(r"\b(?:tuman|shahar)\s+\d+-sonli", status):
                issues.append(f"20.8-band · {location} · namuna «Сардоба туман 20-сонли мактабнинг ўқувчиси».")
        if re.search(r"\b[12]-?\s*guruh nogiron", work):
            issues.append(f"20.3-band · {location} · guruh uchun I yoki II rim raqamini yozing.")
        if re.search(r"\b\d+\s*[-–]?\s*(sinf|bosqich|kurs)\b", work) or ("talabasi" in work and "fakultet" in work):
            issues.append(f"20.8–20.10-bandlar · {location} · sinf, bosqich yoki fakultetni olib tashlang.")
        if ("kollej" in work or "litsey" in work or "litsei" in work) and "talabasi" in work:
            issues.append(f"20.9-band · {location} · «ўқувчиси» deb yozing.")
        if "magistratura" in work and "talabasi" in work:
            issues.append(f"20.10-band · {location} · magistratura uchun «тингловчиси» deb yozing.")
        if not merged and not address:
            issues.append(f"21-band · {location} · amalda yashayotgan manzilni yozing.")
        if not merged and re.fullmatch(r".+ (?:tumani|shahri)[,.]?", " ".join(address.split())):
            issues.append(f"21.6-band · {location} · ko‘cha va uy raqamini yozing. Ikkalasi ham bo‘lmasa, MFY yoki QFY nomini kiriting.")
        if not merged and FOREIGN_PLACE.search(address) and "tumani" not in address:
            reminders.append(f"21.4-band · {location} · xorijiy manzilni davlat, viloyat, tuman, ko‘cha va uy tartibida tekshiring.")
        if not merged and address and not FOREIGN_PLACE.search(address) and re.match(r"^[^,]+ viloyati,", address):
            issues.append(f"21-band · {location} · O‘zbekistondagi manzilni tuman yoki shahardan boshlang.")
        if not merged and "ko‘chasi" in address and not re.search(r"\b(?:raqamsiz\s+uy|\d+[a-zа-я]?\s*[-–]\s*uy|\d+\s*/\s*\d+)", address):
            issues.append(f"21.5-band · {location} · uy raqamini yoki «рақамсиз уй»ni yozing.")
        if not merged and re.search(r"kvartal|massiv|kvartira|\d+\s*/\s*\d+", address):
            issues.append(f"21.1–21.2-bandlar · {location}, yashash joyi · «даҳаси», «мавзеси», «хонадон» yoki «5-уй, 17-хонадон» shaklini ishlating.")
        if not merged and re.search(r"\b(tuman|shahar|ko‘cha|daha|mavze)\s*(?:,|$)", address):
            issues.append(f"21.3-band · {location}, yashash joyi · «тумани», «шаҳри», «кўчаси», «даҳаси», «мавзеси» shakllarini yozing.")
    return issues, reminders
