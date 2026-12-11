# -*- coding: utf-8 -*-
"""Собирает резюме в DOCX (A4, один столбец, аккуратная типографика)."""
import pathlib
from docx import Document
from docx.shared import Pt, Mm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.section import WD_SECTION
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

BASE = pathlib.Path(__file__).parent
OUT = BASE / "Резюме_Беспечный_Эдуард.docx"

INK = RGBColor(0x0F, 0x17, 0x2A)
BODY = RGBColor(0x33, 0x41, 0x55)
MUTED = RGBColor(0x64, 0x74, 0x8B)
ACCENT = RGBColor(0x0E, 0x74, 0x90)
FONT = "Segoe UI"


def set_font(run, size=None, bold=None, color=None, italic=None, spacing=None):
    run.font.name = FONT
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.append(rfonts)
    for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rfonts.set(qn(attr), FONT)
    if size is not None:
        run.font.size = Pt(size)
    if bold is not None:
        run.bold = bold
    if italic is not None:
        run.italic = italic
    if color is not None:
        run.font.color.rgb = color
    if spacing is not None:
        sp = OxmlElement("w:spacing")
        sp.set(qn("w:val"), str(int(spacing * 20)))
        rpr.append(sp)


def para(doc, before=0, after=0, line=1.15, align=None, keep=False):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.space_before = Pt(before)
    pf.space_after = Pt(after)
    pf.line_spacing = line
    if align is not None:
        p.alignment = align
    if keep:
        pf.keep_with_next = True
    return p


def bottom_border(p, color="DFE6EF", size=6, space=4):
    pPr = p._p.get_or_add_pPr()
    borders = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), str(size))
    bottom.set(qn("w:space"), str(space))
    bottom.set(qn("w:color"), color)
    borders.append(bottom)
    pPr.append(borders)


def top_border(p, color="DFE6EF", size=6, space=3):
    pPr = p._p.get_or_add_pPr()
    borders = OxmlElement("w:pBdr")
    top = OxmlElement("w:top")
    top.set(qn("w:val"), "single")
    top.set(qn("w:sz"), str(size))
    top.set(qn("w:space"), str(space))
    top.set(qn("w:color"), color)
    borders.append(top)
    pPr.append(borders)


def heading(doc, text, num):
    p = para(doc, before=6, after=3.5, keep=True)
    r = p.add_run(f"{num}  ")
    set_font(r, 8.5, True, ACCENT, spacing=1.2)
    r = p.add_run(text.upper())
    set_font(r, 8.5, True, ACCENT, spacing=1.2)
    bottom_border(p)
    return p


def body(doc, text, size=9, color=BODY, before=0, after=2, bold=False):
    p = para(doc, before=before, after=after)
    r = p.add_run(text)
    set_font(r, size, bold, color)
    return p


def rich(doc, parts, size=9, before=0, after=2):
    """parts: [(text, bold, color), ...]"""
    p = para(doc, before=before, after=after)
    for text, bold, color in parts:
        r = p.add_run(text)
        set_font(r, size, bold, color)
    return p


def tiny_label(doc, text):
    p = para(doc, before=3, after=0.5, keep=True)
    r = p.add_run(text.upper())
    set_font(r, 7.5, True, ACCENT, spacing=1.4)
    return p


doc = Document()

# --- page setup ---
sec = doc.sections[0]
sec.page_width, sec.page_height = Mm(210), Mm(297)
sec.left_margin = sec.right_margin = Mm(16)
sec.top_margin = Mm(10)
sec.bottom_margin = Mm(10)

# remove default paragraph spacing
style = doc.styles["Normal"]
style.paragraph_format.space_before = Pt(0)
style.paragraph_format.space_after = Pt(0)
style.font.name = FONT
style.font.size = Pt(9)

# --- header ---
p = para(doc, after=1)
r = p.add_run("ЭДУАРД БЕСПЕЧНЫЙ")
set_font(r, 21, True, INK, spacing=-0.4)

p = para(doc, after=3)
r = p.add_run("FRONTEND-РАЗРАБОТЧИК · JUNIOR")
set_font(r, 9, True, ACCENT, spacing=1.6)

p = para(doc, after=6)
r = p.add_run("Таганрог, Ростовская обл.   ·   +7 995 537-37-77   ·   rampage854@gmail.com")
set_font(r, 8.5, False, MUTED)
bottom_border(p, color="22D3EE", size=10, space=6)

# --- about ---
heading(doc, "Обо мне", "01")
rich(doc, [("Frontend-разработчик с инженерным бэкграундом. ", True, INK),
           ("Диплом по информационной безопасности, переподготовка по фронтенду и аналитике данных, шесть лет военной службы.", False, BODY)],
     size=9.5, after=2.5)
body(doc, "Делаю сайты и интерфейсы на HTML, CSS и JavaScript — аккуратно и с вниманием к деталям. "
          "Сложный код разбираю и контролирую, нейросети расширяют возможности — но результат проверяю сам.")

# --- skills ---
heading(doc, "Навыки", "02")
rich(doc, [("Frontend: ", True, INK), ("HTML5, CSS3 / Sass, JavaScript (ES6+), адаптивная вёрстка, CSS/JS-анимации; React — изучаю", False, BODY)])
rich(doc, [("Данные и Python: ", True, INK), ("Python, Pandas, SQL, анализ данных, статистика", False, BODY)])
rich(doc, [("Инструменты: ", True, INK), ("Git, Playwright, OpenCV, Tesseract OCR, Java / Android SDK, юнит-тесты", False, BODY)])

# --- projects ---
heading(doc, "Проекты", "03")

projects = [
    ("I Club — «Арена хранителей»", "личный проект · браузерная игра · 2026",
     "Пошаговая арена на чистом HTML, CSS и JavaScript: шесть персонажей, боевая система с блоками и щитами, "
     "адаптивная вёрстка и 28 юнит-тестов на боевую логику.",
     "HTML5 · CSS3 · JavaScript"),
    ("Клеш Фармер", "личный проект · android · java",
     "Приложение берёт рутину в Clash of Clans на себя: распознаёт ресурсы, само высаживает войска, выходит из "
     "незнакомых экранов и переходит к новому поиску. AccessibilityService, оверлей, сборка APK.",
     "Java · Android SDK · Computer Vision"),
    ("Draador Bot", "личный проект · python · компьютерное зрение",
     "Бот для игровых «Осад»: сам находит боссов, выбирает цель по приоритету и проводит бой без участия человека. "
     "Playwright, OpenCV (matchTemplate), Tesseract OCR, машина состояний и восстановление после сбоев.",
     "Python · OpenCV · Tesseract OCR · Playwright"),
]
for title, meta, desc, stack in projects:
    p = para(doc, before=3, after=0.5, keep=True)
    r = p.add_run(title)
    set_font(r, 10, True, INK)
    p = para(doc, after=1, keep=True)
    r = p.add_run(meta.upper())
    set_font(r, 7.5, True, MUTED, spacing=1.1)
    body(doc, desc, size=9, after=1)
    p = para(doc, after=2)
    r = p.add_run(stack)
    set_font(r, 8, False, ACCENT)

# --- experience ---
heading(doc, "Опыт", "04")
p = para(doc, before=2, after=1)
r = p.add_run("2020 — 2026  ·  Старший лейтенант")
set_font(r, 10, True, INK)
body(doc, "Вооружённые силы РФ · служба по контракту", size=8.5, color=MUTED, after=2)
for b in [
    "Управление личным составом: постановка задач, контроль исполнения, разбор ошибок.",
    "Планирование в условиях неопределённости; ответственность за людей, технику и документы.",
    "Наставничество и обучение новичков; дисциплина и привычка доводить до результата.",
]:
    p = para(doc, after=1.2)
    p.paragraph_format.left_indent = Mm(3)
    p.paragraph_format.first_line_indent = Mm(-3)
    r = p.add_run("•  ")
    set_font(r, 9, True, ACCENT)
    r = p.add_run(b)
    set_font(r, 9, False, BODY)

# --- education ---
heading(doc, "Образование", "05")
edu = [
    ("2014 — 2020", "ИТА ЮФУ, Таганрог", "«Информационная безопасность телекоммуникационных систем», высшее образование; учебный военный центр."),
    ("2021 — 2022", "АНО ДПО «Высшая школа информационных технологий и безопасности»", "Профессиональная переподготовка «Специалист по фронтенд-разработке», 256 часов."),
    ("сент. — дек. 2022", "ИТМО, Санкт-Петербург", "Повышение квалификации «Аналитик данных», 252 часа. Удостоверение № 782418481697."),
]
for year, place, desc in edu:
    p = para(doc, before=3, after=0.5, keep=True)
    r = p.add_run(year)
    set_font(r, 8, True, ACCENT)
    r = p.add_run("   " + place)
    set_font(r, 9.5, True, INK)
    body(doc, desc, size=8.5, after=1)

# --- extra ---
heading(doc, "Дополнительно", "06")
rich(doc, [("Английский: ", True, INK), ("Pre-Intermediate (B1), продолжаю изучение, в планах IELTS.", False, BODY)], size=8.5)
rich(doc, [("Сертификат: ", True, INK), ("всероссийский онлайн-зачёт по финансовой грамотности, продвинутый уровень (2023).", False, BODY)], size=8.5)

# --- why ---
p = para(doc, before=0, after=0)
top_border(p, space=3)
r = p.add_run("Почему Т-Банк: клиент с 2015 года. ")
set_font(r, 8.5, True, INK)
r = p.add_run("Ценю персональный подход, поддержку, менеджеров и сервисы, которые упрощают финансы. "
              "Ищу стажировку с ментором: важнее опыт и вектор роста, чем вознаграждение. "
              "Присматриваюсь к фронтенду, кибербезопасности, аналитике данных и ML.")
set_font(r, 8.5, False, BODY)

doc.core_properties.title = "Резюме — Эдуард Беспечный"
doc.core_properties.author = "Эдуард Беспечный"
doc.core_properties.subject = "Frontend-разработчик"

doc.save(OUT)
print("saved", OUT, OUT.stat().st_size // 1024, "KB")
