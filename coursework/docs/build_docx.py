# -*- coding: utf-8 -*-
import re
from pathlib import Path

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor
from PIL import Image

ROOT = Path(r"C:\Users\Artem\Desktop\rest-c\coursework")
CONTENT = ROOT / "docs" / "content.md"
OUT = ROOT / "docs" / "Курсовая_анализ_структуры_затрат.docx"
CODE_FILES = [
    ("src/modules/individual/variant_mine.hpp", ROOT.parent / "src" / "modules" / "individual" / "variant_mine.hpp"),
    ("src/modules/individual/task.hpp", ROOT.parent / "src" / "modules" / "individual" / "task.hpp"),
]

TNR = "Times New Roman"
MONO = "Courier New"
BODY = 12
LINE = 1.25

TABLES = {
    "roles": {
        "caption": "Таблица 1 — Роли пользователей",
        "widths": [3.2, 5.6, 7.7],
        "headers": ["Роль", "Назначение", "Основные права"],
        "rows": [
            ["user", "обычный пользователь", "профиль, расчет, своя история"],
            ["admin", "управление пользователями", "просмотр пользователей, статистика, логи"],
            ["owner", "полные права", "все возможности admin и управление администраторами"],
        ],
    },
    "endpoints": {
        "caption": "Таблица 2 — Основные эндпоинты сервера",
        "widths": [2.0, 7.0, 7.5],
        "headers": ["Метод", "Путь", "Назначение"],
        "rows": [
            ["GET", "/health", "проверка доступности сервера"],
            ["POST", "/api/v1.1/auth/register", "регистрация пользователя"],
            ["POST", "/api/v1.1/auth/login", "получение Bearer-токена"],
            ["GET", "/api/v1.1/auth/profile", "профиль текущего пользователя"],
            ["POST", "/api/v1.1/works/calc", "демонстрационный расчет статистики"],
            ["POST", "/api/v1.1/works/calc-individual", "расчет индивидуального модуля"],
            ["GET", "/api/v1.1/works/history-individual", "история расчетов пользователя"],
        ],
    },
    "tests": {
        "caption": "Таблица 3 — Основные проверки модуля",
        "widths": [2.2, 8.0, 6.3],
        "headers": ["Группа", "Что проверяется", "Ожидаемый результат"],
        "rows": [
            ["T01", "health и вход user1", "HTTP 200, токен получен"],
            ["T02", "контрольный расчет 13 статей", "HTTP 200, итоги 82 140 / 90 510"],
            ["T03", "доли и динамика M01", "22,52 / 22,43 %, рост 9,73 %"],
            ["T04", "сводка по группам", "материальные 35 000 / 39 200"],
            ["T05", "ABC-классификация", "6 статей A, 4 B, 3 C"],
            ["T06", "затраты на 1 рубль", "0,7823 / 0,8081, баланс факторов"],
            ["T07", "себестоимость единицы", "6,8450 / 7,1833, +4 107 и +4 263"],
            ["T08", "невалидные данные", "HTTP 400 и текст ошибки"],
            ["T09", "авторизация", "без токена и с плохим токеном — 401"],
            ["T10", "история расчетов", "HTTP 200, массив записей"],
        ],
    },
    "results": {
        "caption": "Таблица 4 — Результаты контрольного примера",
        "widths": [6.3, 3.2, 3.2, 3.8],
        "headers": ["Показатель", "База", "Отчет", "Изменение"],
        "rows": [
            ["Сумма затрат, тыс. руб.", "82 140,00", "90 510,00", "+8 370,00 (+10,19 %)"],
            ["Выручка, тыс. руб.", "105 000,00", "112 000,00", "+7 000,00 (+6,67 %)"],
            ["Объем выпуска, ед.", "12 000,00", "12 600,00", "+600,00 (+5,00 %)"],
            ["Затраты на 1 руб., руб./руб.", "0,7823", "0,8081", "+0,0258"],
            ["Себестоимость единицы, тыс. руб.", "6,8450", "7,1833", "+0,3383"],
            ["Влияние затрат на C", "—", "—", "+0,0797"],
            ["Влияние выручки на C", "—", "—", "−0,0539"],
            ["Влияние объема на ΔЗ, тыс. руб.", "—", "—", "+4 107,00"],
            ["Влияние удельной себестоимости", "—", "—", "+4 263,00"],
            ["ABC: A / B / C, статей", "—", "6 / 4 / 3", "77,15 / 15,91 / 6,94 %"],
        ],
    },
    "errors": {
        "caption": "Таблица 5 — Невалидные и граничные данные",
        "widths": [5.2, 7.6, 3.7],
        "headers": ["Ситуация", "Ответ сервера", "Проверка"],
        "rows": [
            ["пустое тело запроса", "HTTP 400, enterprise must not be empty", "T08"],
            ["неизвестная группа", "HTTP 400, unknown group: bad", "T08"],
            ["отрицательная сумма", "HTTP 400, item costs must be >= 0", "T08"],
            ["повтор кода статьи", "HTTP 400, duplicate item code: A", "T08"],
            ["нулевая выручка", "HTTP 400, base_revenue and current_revenue must be > 0", "T08"],
            ["нулевая база статьи", "HTTP 200, growth_percent = null", "T10"],
            ["нет токена", "HTTP 401", "T09"],
            ["неверный токен", "HTTP 401", "T09"],
        ],
    },
}

SOURCES = [
    "Нефедов Ю. В., Макаренкова Е. В. Программирование : методические указания по выполнению курсовой работы для студентов, обучающихся по направлениям подготовки 38.03.04 и 38.03.05. — Москва : РТУ МИРЭА, 2021.",
    "Fielding R. T. Architectural Styles and the Design of Network-based Software Architectures : doctoral dissertation. — Irvine : University of California, 2000. — 180 p.",
    "RFC 7231. Hypertext Transfer Protocol (HTTP/1.1): Semantics and Content / R. Fielding, J. Reschke. — IETF, 2014.",
    "SQLite Documentation. — URL: https://www.sqlite.org/docs.html (дата обращения: 15.12.2026).",
    "cpp-httplib : C++ HTTP/HTTPS server and client library. — URL: https://github.com/yhirose/cpp-httplib (дата обращения: 15.12.2026).",
    "ГОСТ 19.701-90. Единая система программной документации. Схемы алгоритмов, программ, данных и систем. Обозначения условные и правила выполнения. — Москва : Стандартинформ, 2010.",
    "ГОСТ 7.32-2017. Система стандартов по информации, библиотечному и издательскому делу. Отчет о научно-исследовательской работе. Структура и правила оформления. — Москва : Стандартинформ, 2017.",
    "Страуструп Б. Язык программирования C++. — 4-е изд. — Москва : Бином, 2011. — 1136 с.",
    "Мейерс С. Эффективный и современный C++: 42 рекомендации по использованию C++11 и C++14. — Москва : Вильямс, 2016. — 304 с.",
    "cppreference.com — C++ reference. — URL: https://en.cppreference.com/ (дата обращения: 15.12.2026).",
]

def set_run_font(run, name=TNR, size=BODY, bold=None, italic=None):
    run.font.name = name
    run.font.size = Pt(size)
    if bold is not None:
        run.bold = bold
    if italic is not None:
        run.italic = italic
    run.font.color.rgb = RGBColor(0, 0, 0)
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.append(rfonts)
    for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rfonts.set(qn(attr), name)


def set_style_font(style, name=TNR, size=BODY, bold=None):
    style.font.name = name
    style.font.size = Pt(size)
    if bold is not None:
        style.font.bold = bold
    style.font.color.rgb = RGBColor(0, 0, 0)
    rpr = style.element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.append(rfonts)
    for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rfonts.set(qn(attr), name)


def add_inline(paragraph, text, size=BODY, bold=None):
    parts = re.split(r"(`[^`]*`)", text)
    for part in parts:
        if not part:
            continue
        if part.startswith("`") and part.endswith("`") and len(part) >= 2:
            run = paragraph.add_run(part[1:-1])
            set_run_font(run, MONO, size - 1.3, bold=bold)
        else:
            run = paragraph.add_run(part)
            set_run_font(run, TNR, size, bold=bold)


def add_body_paragraph(doc, text):
    p = doc.add_paragraph(style="Normal")
    p.paragraph_format.first_line_indent = Cm(1.25)
    p.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    add_inline(p, text)
    return p


def add_bullet(doc, text):
    p = doc.add_paragraph(style="List Bullet")
    p.paragraph_format.first_line_indent = Cm(-0.5)
    p.paragraph_format.left_indent = Cm(0.75)
    p.paragraph_format.line_spacing = LINE
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    add_inline(p, text)
    return p


def shade(paragraph, fill="F2F2F2"):
    ppr = paragraph._p.get_or_add_pPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), fill)
    ppr.append(shd)


def add_code_block(doc, lines):
    for line in lines:
        p = doc.add_paragraph(style="CodeBlock")
        p.paragraph_format.first_line_indent = Cm(0)
        p.paragraph_format.left_indent = Cm(0)
        p.paragraph_format.line_spacing = 1.0
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.keep_together = True
        run = p.add_run(line if line else " ")
        set_run_font(run, MONO, 8.0)
        shade(p)


def add_formula(doc, text, number):
    p = doc.add_paragraph(style="Normal")
    p.paragraph_format.first_line_indent = Cm(0)
    p.paragraph_format.left_indent = Cm(0)
    p.paragraph_format.line_spacing = LINE
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.tab_stops.add_tab_stop(Cm(8.0), WD_TAB_ALIGNMENT.CENTER)
    p.paragraph_format.tab_stops.add_tab_stop(Cm(16.5), WD_TAB_ALIGNMENT.RIGHT)
    p.add_run("\t")
    add_inline(p, text)
    p.add_run("\t" + number)


def add_figure(doc, rel_path, caption):
    path = ROOT / rel_path
    with Image.open(path) as image:
        w_px, h_px = image.size
    aspect = w_px / h_px
    max_w, max_h = 17.0, 21.0
    width = min(max_w, max_h * aspect)
    p = doc.add_paragraph()
    p.paragraph_format.first_line_indent = Cm(0)
    p.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(1)
    p.paragraph_format.keep_with_next = True
    p.add_run().add_picture(str(path), width=Cm(width))
    cap = doc.add_paragraph(style="Подпись")
    cap.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
    cap.paragraph_format.first_line_indent = Cm(0)
    cap.paragraph_format.space_before = Pt(0)
    cap.paragraph_format.space_after = Pt(7)
    add_inline(cap, caption, size=10.5)


def add_table(doc, key):
    spec = TABLES[key]
    cap = doc.add_paragraph(style="Подпись")
    cap.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT
    cap.paragraph_format.first_line_indent = Cm(0)
    cap.paragraph_format.space_before = Pt(5)
    cap.paragraph_format.space_after = Pt(2)
    cap.paragraph_format.keep_with_next = True
    add_inline(cap, spec["caption"], size=10.5)

    table = doc.add_table(rows=1, cols=len(spec["headers"]))
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    layout = OxmlElement("w:tblLayout")
    layout.set(qn("w:type"), "fixed")
    table._tbl.tblPr.append(layout)
    for index, width in enumerate(spec["widths"]):
        table.columns[index].width = Cm(width)

    for index, text in enumerate(spec["headers"]):
        cell = table.rows[0].cells[index]
        cell.width = Cm(spec["widths"][index])
        p = cell.paragraphs[0]
        p.paragraph_format.first_line_indent = Cm(0)
        p.paragraph_format.line_spacing = 1.0
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = p.add_run(text)
        set_run_font(run, TNR, 9.5, bold=True)
    trPr = table.rows[0]._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))
    trPr.append(OxmlElement("w:cantSplit"))

    for row_data in spec["rows"]:
        cells = table.add_row().cells
        trPr = table.rows[-1]._tr.get_or_add_trPr()
        trPr.append(OxmlElement("w:cantSplit"))
        for index, text in enumerate(row_data):
            cell = cells[index]
            cell.width = Cm(spec["widths"][index])
            p = cell.paragraphs[0]
            p.paragraph_format.first_line_indent = Cm(0)
            p.paragraph_format.line_spacing = 1.0
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            add_inline(p, text, size=9.5)


def add_page_number_footer(section):
    footer = section.footer
    footer.is_linked_to_previous = False
    p = footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.first_line_indent = Cm(0)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    run = p.add_run()
    begin = OxmlElement("w:fldChar")
    begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = " PAGE "
    sep = OxmlElement("w:fldChar")
    sep.set(qn("w:fldCharType"), "separate")
    text = OxmlElement("w:t")
    text.text = "1"
    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")
    for element in (begin, instr, sep, text, end):
        run._r.append(element)
    set_run_font(run, TNR, 10)


def add_toc(doc):
    p = doc.add_paragraph()
    p.paragraph_format.first_line_indent = Cm(0)
    p.paragraph_format.line_spacing = 1.0
    run = p.add_run()
    begin = OxmlElement("w:fldChar")
    begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = ' TOC \\o "1-3" \\h \\z \\u '
    sep = OxmlElement("w:fldChar")
    sep.set(qn("w:fldCharType"), "separate")
    text = OxmlElement("w:t")
    text.text = "Обновите поле (F9), чтобы построить содержание."
    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")
    for element in (begin, instr, sep, text, end):
        run._r.append(element)


def add_title_page(doc):
    def line(text, size=13, bold=False, align=WD_ALIGN_PARAGRAPH.CENTER,
             before=0, after=0):
        p = doc.add_paragraph()
        p.paragraph_format.first_line_indent = Cm(0)
        p.paragraph_format.alignment = align
        p.paragraph_format.line_spacing = 1.05
        p.paragraph_format.space_before = Pt(before)
        p.paragraph_format.space_after = Pt(after)
        run = p.add_run(text)
        set_run_font(run, TNR, size, bold=bold)

    line("МИНОБРНАУКИ РОССИИ", 13, True, after=2)
    line("Федеральное государственное бюджетное образовательное учреждение", 12, after=0)
    line("высшего образования", 12, after=0)
    line("«МИРЭА – Российский технологический университет»", 12, True, after=0)
    line("РТУ МИРЭА", 12, True, after=8)
    line("Институт технологий управления (ИТУ)", 12, after=0)
    line("Кафедра информационных технологий в государственном управлении (ИТГУ)", 12, after=18)
    line("КУРСОВАЯ РАБОТА", 15, True, before=8, after=4)
    line("по дисциплине «Программирование»", 13, after=0)
    line("на тему «Модуль анализа структуры затрат предприятия»", 13, True, before=6, after=18)
    line("Выполнил: студент группы УИБО-04-25", 13, False, WD_ALIGN_PARAGRAPH.RIGHT)
    line("________________________________", 13, False, WD_ALIGN_PARAGRAPH.RIGHT, after=3)
    line("Руководитель курсовой работы: Марухленко А. Л.", 13, False,
         WD_ALIGN_PARAGRAPH.RIGHT, after=20)
    line("Работа представлена к защите «___» __________ 2026 г.    __________", 11, False,
         WD_ALIGN_PARAGRAPH.LEFT, after=2)
    line("Допущен к защите «___» __________ 2026 г.    __________", 11, False,
         WD_ALIGN_PARAGRAPH.LEFT, after=0)
    line("Москва 2026", 13, False, WD_ALIGN_PARAGRAPH.CENTER, before=24)


def add_task_page(doc):
    def line(text, size=11, bold=False, align=WD_ALIGN_PARAGRAPH.LEFT,
             before=0, after=0):
        p = doc.add_paragraph()
        p.paragraph_format.first_line_indent = Cm(0)
        p.paragraph_format.alignment = align
        p.paragraph_format.line_spacing = 1.05
        p.paragraph_format.space_before = Pt(before)
        p.paragraph_format.space_after = Pt(after)
        run = p.add_run(text)
        set_run_font(run, TNR, size, bold=bold)

    line("МИНОБРНАУКИ РОССИИ", 11, True, WD_ALIGN_PARAGRAPH.CENTER, after=1)
    line("Федеральное государственное бюджетное образовательное учреждение высшего образования", 10, False, WD_ALIGN_PARAGRAPH.CENTER)
    line("«МИРЭА – Российский технологический университет»", 11, True, WD_ALIGN_PARAGRAPH.CENTER)
    line("Институт технологий управления (ИТУ)", 10, False, WD_ALIGN_PARAGRAPH.CENTER)
    line("Кафедра информационных технологий в государственном управлении (ИТГУ)", 10, False, WD_ALIGN_PARAGRAPH.CENTER, after=10)
    line("Утверждаю", 11, False, WD_ALIGN_PARAGRAPH.RIGHT)
    line("Заведующий кафедрой ______________ А. В. Сороко", 11, False, WD_ALIGN_PARAGRAPH.RIGHT)
    line("«____» ____________ 2026 г.", 11, False, WD_ALIGN_PARAGRAPH.RIGHT, after=10)
    line("ЗАДАНИЕ", 13, True, WD_ALIGN_PARAGRAPH.CENTER, after=1)
    line("на выполнение курсовой работы", 11, True, WD_ALIGN_PARAGRAPH.CENTER)
    line("по дисциплине «Программирование»", 11, False, WD_ALIGN_PARAGRAPH.CENTER, after=8)
    line("Тема курсовой работы:", 11, True, after=1)
    line("«Модуль анализа структуры затрат предприятия»", 12, True, WD_ALIGN_PARAGRAPH.CENTER, after=8)
    line("Студент: ______________________________________     Группа УИБО-04-25", 11, after=5)
    line("Исходные данные: REST-сервер на C++ с SQLite; каркас индивидуального модуля; рекомендуемая литература; язык программирования C++.", 11, after=5)
    line("Перечень вопросов, подлежащих разработке:", 11, True, after=1)
    line("1) изучить входной REST-проект; 2) описать постановку задачи и формулы; 3) разработать блок-схемы; 4) реализовать variant_mine.hpp и встроить его в task.hpp; 5) проверить модуль на примере, границах и ошибках.", 11, after=5)
    line("Срок представления к защите: до «____» ____________ 2026 г.", 11, after=8)
    line("Задание выдал: ____________________     Марухленко А. Л.", 11, after=1)
    line("(подпись)   «____» ____________ 20___ г.", 10, after=8)
    line("Задание получил: ____________________     ______________________", 11, after=1)
    line("(подпись)   «____» ____________ 20___ г.", 10)


def configure_styles(doc):
    normal = doc.styles["Normal"]
    set_style_font(normal, TNR, BODY)
    pf = normal.paragraph_format
    pf.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    pf.first_line_indent = Cm(1.25)
    pf.line_spacing = LINE
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)

    h1 = doc.styles["Heading 1"]
    set_style_font(h1, TNR, 13, bold=True)
    pf = h1.paragraph_format
    pf.first_line_indent = Cm(0)
    pf.alignment = WD_ALIGN_PARAGRAPH.LEFT
    pf.line_spacing = 1.0
    pf.space_before = Pt(8)
    pf.space_after = Pt(5)
    pf.keep_with_next = True

    h2 = doc.styles["Heading 2"]
    set_style_font(h2, TNR, 12, bold=True)
    pf = h2.paragraph_format
    pf.first_line_indent = Cm(0)
    pf.alignment = WD_ALIGN_PARAGRAPH.LEFT
    pf.line_spacing = 1.0
    pf.space_before = Pt(5)
    pf.space_after = Pt(3)
    pf.keep_with_next = True

    style = doc.styles.add_style("Подпись", WD_STYLE_TYPE.PARAGRAPH)
    set_style_font(style, TNR, 10.5)
    style.paragraph_format.first_line_indent = Cm(0)
    style.paragraph_format.line_spacing = 1.0
    style.paragraph_format.space_before = Pt(0)
    style.paragraph_format.space_after = Pt(0)

    style = doc.styles.add_style("CodeBlock", WD_STYLE_TYPE.PARAGRAPH)
    set_style_font(style, MONO, 9.0)
    style.paragraph_format.first_line_indent = Cm(0)
    style.paragraph_format.line_spacing = 1.0
    style.paragraph_format.space_before = Pt(0)
    style.paragraph_format.space_after = Pt(0)


def parse_and_add_content(doc):
    lines = CONTENT.read_text(encoding="utf-8").splitlines()
    i = 0
    first_h1 = True
    while i < len(lines):
        line = lines[i]
        if not line.strip():
            i += 1
            continue
        if line.startswith("```"):
            i += 1
            code_lines = []
            while i < len(lines) and not lines[i].startswith("```"):
                code_lines.append(lines[i])
                i += 1
            i += 1
            add_code_block(doc, code_lines)
            continue
        if line.startswith("## "):
            doc.add_paragraph(line[3:].strip(), style="Heading 2")
            i += 1
            continue
        if line.startswith("# "):
            heading = line[2:].strip()
            p = doc.add_paragraph(heading, style="Heading 1")
            if heading in ("ВВЕДЕНИЕ", "ЗАКЛЮЧЕНИЕ"):
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            first_h1 = False
            i += 1
            continue
        if line.startswith("[[FIG:"):
            match = re.match(r"\[\[FIG:(.+?)\|(.+?)\]\]", line)
            add_figure(doc, match.group(1), match.group(2))
            i += 1
            continue
        if line.startswith("[[TABLE:"):
            match = re.match(r"\[\[TABLE:(.+?)\]\]", line)
            add_table(doc, match.group(1))
            i += 1
            continue
        if line.startswith("[[FORMULA:"):
            match = re.match(r"\[\[FORMULA:(.+?)\|(.+?)\]\]", line)
            add_formula(doc, match.group(1), match.group(2))
            i += 1
            continue
        if line.startswith("- "):
            add_bullet(doc, line[2:].strip())
            i += 1
            continue
        paragraph_lines = [line.strip()]
        i += 1
        while i < len(lines) and lines[i].strip() and not lines[i].startswith(("#", "[[", "```", "- ")):
            paragraph_lines.append(lines[i].strip())
            i += 1
        add_body_paragraph(doc, " ".join(paragraph_lines))


def add_sources(doc):
    p = doc.add_paragraph("СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ", style="Heading 1")
    p.paragraph_format.page_break_before = True
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    for index, source in enumerate(SOURCES, start=1):
        para = doc.add_paragraph(style="Normal")
        para.paragraph_format.first_line_indent = Cm(-0.75)
        para.paragraph_format.left_indent = Cm(0.75)
        para.paragraph_format.line_spacing = 1.0
        para.paragraph_format.space_after = Pt(1)
        run = para.add_run(f"{index}. {source}")
        set_run_font(run, TNR, 10.5)


def add_code_appendix(doc, heading, rel_path, path):
    p = doc.add_paragraph(heading, style="Heading 1")
    p.paragraph_format.page_break_before = True
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    caption = doc.add_paragraph(style="Подпись")
    caption.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT
    caption.paragraph_format.space_before = Pt(2)
    caption.paragraph_format.space_after = Pt(3)
    run = caption.add_run(f"Листинг — {rel_path}")
    set_run_font(run, MONO, 8.5, bold=True)

    for line in path.read_text(encoding="utf-8-sig").splitlines():
        para = doc.add_paragraph(style="CodeBlock")
        para.paragraph_format.first_line_indent = Cm(0)
        para.paragraph_format.left_indent = Cm(0)
        para.paragraph_format.line_spacing = 1.0
        para.paragraph_format.space_before = Pt(0)
        para.paragraph_format.space_after = Pt(0)
        para.paragraph_format.keep_together = True
        run = para.add_run(line if line else " ")
        set_run_font(run, MONO, 8.0)
        shade(para, "FAFAFA")


def add_appendices(doc):
    add_code_appendix(doc, "ПРИЛОЖЕНИЕ А. Листинг variant_mine.hpp",
                      "src/modules/individual/variant_mine.hpp", CODE_FILES[0][1])
    add_code_appendix(doc, "ПРИЛОЖЕНИЕ Б. Листинг task.hpp",
                      "src/modules/individual/task.hpp", CODE_FILES[1][1])

    p = doc.add_paragraph("ПРИЛОЖЕНИЕ В. Блок-схемы вспомогательных функций", style="Heading 1")
    p.paragraph_format.page_break_before = True
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    add_figure(doc, "diagrams/gost/jsonstring.png", "Рисунок В.1 — Блок-схема функции jsonString()")
    add_figure(doc, "diagrams/gost/jsonnumber.png", "Рисунок В.2 — Блок-схема функции jsonNumber()")
    add_figure(doc, "diagrams/gost/jsonobjects.png", "Рисунок В.3 — Блок-схема функции jsonObjects()")
    add_figure(doc, "diagrams/gost/helpers1.png", "Рисунок В.4 — Блок-схемы функций isGroup() и groupName()")
    add_figure(doc, "diagrams/gost/helpers2.png", "Рисунок В.5 — Блок-схемы функций share() и round4()")

    p = doc.add_paragraph("ПРИЛОЖЕНИЕ Г. Скриншоты тестирования", style="Heading 1")
    p.paragraph_format.page_break_before = True
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    add_figure(doc, "assets/success.png", "Рисунок Г.1 — Успешный расчет через тестовую страницу")
    add_figure(doc, "assets/error.png", "Рисунок Г.2 — Ошибка валидации")

    p = doc.add_paragraph("ПРИЛОЖЕНИЕ Д. Дополнительные материалы", style="Heading 1")
    p.paragraph_format.page_break_before = True
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    add_code_block(doc, [
        "Фрагмент запроса:",
        "{",
        "  \"enterprise\": \"ООО «Северный машиностроительный завод»\",",
        "  \"base_year\": 2024,",
        "  \"current_year\": 2025,",
        "  \"base_revenue\": 105000,",
        "  \"current_revenue\": 112000,",
        "  \"base_output\": 12000,",
        "  \"current_output\": 12600,",
        "  \"items\": [",
        "    {\"code\":\"M01\",\"name\":\"Сырье и материалы\",",
        "     \"group\":\"material\",\"base\":18500,\"current\":20300}",
        "  ]",
        "}",
        "",
        "Фрагмент ответа:",
        "{",
        "  \"base_total\": 82140,",
        "  \"current_total\": 90510,",
        "  \"delta_total\": 8370,",
        "  \"growth_total_percent\": 10.1899,",
        "  \"cost_per_revenue\": {",
        "    \"base\": 0.7823,",
        "    \"current\": 0.8081,",
        "    \"delta\": 0.0258",
        "  },",
        "  \"unit_cost\": {",
        "    \"base\": 6.845,",
        "    \"current\": 7.1833,",
        "    \"delta\": 0.3383",
        "  }",
        "}",
    ])

def main():
    doc = Document()
    configure_styles(doc)

    section = doc.sections[0]
    section.page_width = Cm(21.0)
    section.page_height = Cm(29.7)
    section.left_margin = Cm(2.5)
    section.right_margin = Cm(1.5)
    section.top_margin = Cm(1.5)
    section.bottom_margin = Cm(1.5)
    section.header_distance = Cm(0.8)
    section.footer_distance = Cm(0.8)
    add_title_page(doc)
    doc.add_section(WD_SECTION.NEW_PAGE)

    section = doc.sections[1]
    section.page_width = Cm(21.0)
    section.page_height = Cm(29.7)
    section.left_margin = Cm(2.5)
    section.right_margin = Cm(1.5)
    section.top_margin = Cm(1.5)
    section.bottom_margin = Cm(1.5)
    add_task_page(doc)

    p = doc.add_paragraph()
    p.paragraph_format.page_break_before = True
    p.paragraph_format.first_line_indent = Cm(0)
    p.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_after = Pt(8)
    run = p.add_run("СОДЕРЖАНИЕ")
    set_run_font(run, TNR, 12.5, bold=True)
    add_toc(doc)

    doc.add_section(WD_SECTION.NEW_PAGE)
    section = doc.sections[2]
    section.page_width = Cm(21.0)
    section.page_height = Cm(29.7)
    section.left_margin = Cm(2.5)
    section.right_margin = Cm(1.5)
    section.top_margin = Cm(1.5)
    section.bottom_margin = Cm(1.5)
    add_page_number_footer(section)
    sectPr = section._sectPr
    cols = sectPr.find(qn("w:cols"))
    pgNum = OxmlElement("w:pgNumType")
    pgNum.set(qn("w:start"), "1")
    if cols is not None:
        sectPr.insert(list(sectPr).index(cols), pgNum)
    else:
        sectPr.append(pgNum)

    parse_and_add_content(doc)
    add_sources(doc)
    add_appendices(doc)

    doc.core_properties.title = "Модуль анализа структуры затрат предприятия"
    doc.core_properties.subject = "Курсовая работа по дисциплине «Программирование»"
    doc.save(OUT)
    print(OUT)


if __name__ == "__main__":
    main()
