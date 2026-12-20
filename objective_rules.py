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


def check_word(doc):
    issues = []
    paragraphs = [Paragraph(node, doc._body) for node in doc.element.body.xpath(".//w:p")]
    text = "\n".join(latin(p.text) for p in paragraphs)
    career = re.search(r"\bmehnat\s+faoliyati\b", text)
    relatives = re.search(r"\byaqin\s+qarindoshlari\s+haqida\b", text)
    profile = text[:career.start()] if career else text
    if not re.search(r"\bmaʼlumotnoma\b", profile):
        issues.append("1-band · «МАЪЛУМОТНОМА» sarlavhasi topilmadi.")
    margins = [(doc.sections[0], "1.1", (1.5, 2.5, 1, 1))]
    if relatives:
        if len(doc.sections) > 1:
            margins.append((doc.sections[-1], "16.4", (1, 1, 1, 1)))
        else:
            issues.append("16.4-band · qarindoshlar qismi uchun alohida bo‘lim va har tomondan 1 sm hoshiya kerak.")
    for section, rule, expected in margins:
        for name, value, target in zip(("yuqori", "chap", "pastki", "o‘ng"),
                                      (section.top_margin, section.left_margin, section.bottom_margin, section.right_margin),
                                      expected):
            if value is None or abs(value.cm - target) > 0.05:
                issues.append(f"{rule}-band · {name} hoshiya {target:g} sm bo‘lishi kerak.")
    for paragraph in paragraphs:
        title = latin(paragraph.text).strip()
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
        issues.append("Fotosurat · kengligi 3,5 sm, balandligi 4,5 sm bo‘lishi kerak.")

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
    if years != sorted(years):
        issues.append("8.2-band · tamomlagan muassasalarni yil tartibida yozing.")
    if "yurisprudensiya" in specialty or "," in specialty:
        issues.append("9–9.2-bandlar · «ҳуқуқшунос» deb yozing. Mutaxassisliklarni vergulsiz alohida qatorlarga yozing.")
    for field, rule in (("ilmiy darajasi", "10"), ("ilmiy unvoni", "11")):
        value = values.get(field, "")
        if value and value not in {"yo‘q", "-", "–", "—"} and not re.match(r"\d{4}\s+y\.\s+\S", value):
            issues.append(f"{rule}-band · «{field}»da olingan yil va nomini yozing.")
    languages = values.get("qaysi chet tillarini biladi", "")
    if "lug‘at yordamida" in languages or "o‘rta daraja" in languages or languages.count("tilini") > 1:
        issues.append("12-band · tillarni «рус, инглиз ва немис тилларини» shaklida yozing.")

    for field, band in FIELDS.items():
        if not values.get(field):
            label = "Deputatlik yoki saylanadigan organ a’zoligi" if band == "14" else field
            issues.append(f"{band}-band · «{label}» maydonini to‘ldiring.")
    membership = values.get("aʼzosimi", "")
    if membership and membership != "yo‘q" and not re.match(r"\d{4}\s+y\.\s+\S", membership):
        issues.append("14-band · saylangan yil va organni yozing. A’zo bo‘lmasa «йўқ» deb yozing.")
    start = re.search(r"(?m)^\s*\d{4}\s+yil[^\n]*", profile)
    if start and not re.fullmatch(r"\s*\d{4}\s+yil\s+[1-9]\d?\s+\S+dan\s*", start[0]):
        issues.append("2-band · ish boshlash sanasini «2021 йил 4 январдан» shaklida yozing.")
    elif not start:
        issues.append("2-band · amaldagi lavozimning ish boshlash sanasini kiriting.")
    if not career:
        issues.append("15-band · «МЕҲНАТ ФАОЛИЯТИ» bo‘limi topilmadi.")
    else:
        work_text = text[career.end():relatives.start() if relatives else len(text)]
        if re.search(r"(?m)^\s*\d{1,2}[./]\d{2,4}.*[-–]", work_text):
            issues.append("15.7-band · ish davrini «2010-2021 йй.» shaklida yozing.")
        if not re.search(r"\b\d{4}\s+y\.\s*[-–]\s*h\.\s*q\.", work_text):
            issues.append("15.8-band · amaldagi ish davrini «2021 й.-ҳ.қ.» shaklida ko‘rsating.")

    relative_table = next((table for table in doc.tables if table.rows and
                           "qarindoshligi" in re.sub(r"[-\s]+", "", latin(table.rows[0].cells[0].text))), None)
    if relative_table is None or len(relative_table.columns) != 5:
        issues.append("16-band · yaqin qarindoshlar jadvali 5 ustunli bo‘lishi kerak.")
        return issues

    for number, row in enumerate(list(relative_table.rows)[1:], 2):
        cells = row.cells
        if len(cells) != 5:
            issues.append(f"16-band · qarindoshlar jadvali {number}-qator tuzilishini tekshiring.")
            continue
        kin, name, born, work, address = [latin(c.text).strip() for c in cells]
        if not any((kin, name, born, work, address)):
            continue
        location = f"qarindoshlar jadvali {number}-qator"
        normalized_kin = re.sub(r"-\s*", "", kin).replace("\n", " ").replace("‘", "'")
        if normalized_kin not in RELATIONS:
            issues.append(f"17-band · {location}, qarindoshligi · «Отаси» kabi uchinchi shaxs shaklini yozing.")
        if not re.match(r"\d{4}\s+yil,\s*\S", born):
            issues.append(f"19-band · {location}, tug‘ilgan joy · «1965 йил, Сардоба тумани» shaklida yozing.")
        merged = cells[3]._tc is cells[4]._tc
        if ("vafot etgan" in work or "nikoh bekor qilingan" in work) and not merged:
            issues.append(f"17.2/20.14-bandlar · {location} · ish joyi va yashash joyi kataklarini birlashtiring.")
        status = " ".join(work.split())
        original_relation = " ".join(cells[0].text.split())
        if normalized_kin in MALE_RELATIONS and status.startswith("uy bekasi"):
            issues.append(f"20.5-band · {location} («{original_relation}»), ish joyi · «Вақтинча ишсиз» deb yozing.")
        elif normalized_kin in FEMALE_RELATIONS and status.startswith("vaqtincha ishsiz"):
            issues.append(f"20.5-band · {location} («{original_relation}»), ish joyi · «Уй бекаси» deb yozing.")
        if "nafaqada" in work:
            issues.append(f"20.1-band · {location}, ish joyi · «Пенсияда» deb yozing.")
        if re.search(r"\b[12]-?\s*guruh nogiron", work):
            issues.append(f"20.3-band · {location} · guruh uchun I yoki II rim raqamini yozing.")
        if re.search(r"\b\d+\s*[-–]?\s*(sinf|bosqich|kurs)\b", work) or ("talabasi" in work and "fakultet" in work):
            issues.append(f"20.8–20.10-bandlar · {location} · sinf, bosqich yoki fakultetni olib tashlang.")
        if ("kollej" in work or "litsey" in work or "litsei" in work) and "talabasi" in work:
            issues.append(f"20.9-band · {location} · «ўқувчиси» deb yozing.")
        if "magistratura" in work and "talabasi" in work:
            issues.append(f"20.10-band · {location} · magistratura uchun «тингловчиси» deb yozing.")
        if not merged and re.search(r"kvartal|massiv|kvartira|\d+\s*/\s*\d+", address):
            issues.append(f"21.1–21.2-bandlar · {location}, yashash joyi · «даҳаси», «мавзеси», «хонадон» yoki «5-уй, 17-хонадон» shaklini ishlating.")
        if not merged and re.search(r"\b(tuman|shahar|ko‘cha|daha|mavze)\s*(?:,|$)", address):
            issues.append(f"21.3-band · {location}, yashash joyi · «тумани», «шаҳри», «кўчаси», «даҳаси», «мавзеси» shakllarini yozing.")
    return issues
