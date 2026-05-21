from __future__ import annotations

from pathlib import Path

from PIL import Image, ImageDraw, ImageFont
from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK, WD_LINE_SPACING
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Inches, Pt, RGBColor


ROOT = Path(r"C:\Users\Машуля\Desktop\диплом")
SRC = ROOT / "Отчет по преддипломной практике_МФИ 2026.docx"
OUT = ROOT / "Отчет по преддипломной практике_МФИ 2026_оформленный.docx"
ASSETS = ROOT / "report_assets"


def set_cell_shading(cell, fill: str) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = tc_pr.find(qn("w:shd"))
    if shd is None:
        shd = OxmlElement("w:shd")
        tc_pr.append(shd)
    shd.set(qn("w:fill"), fill)


def set_cell_width(cell, width_dxa: int) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    tc_w = tc_pr.find(qn("w:tcW"))
    if tc_w is None:
        tc_w = OxmlElement("w:tcW")
        tc_pr.append(tc_w)
    tc_w.set(qn("w:w"), str(width_dxa))
    tc_w.set(qn("w:type"), "dxa")


def set_table_borders(table, color="808080", size="4") -> None:
    tbl_pr = table._tbl.tblPr
    borders = tbl_pr.find(qn("w:tblBorders"))
    if borders is None:
        borders = OxmlElement("w:tblBorders")
        tbl_pr.append(borders)
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        tag = f"w:{edge}"
        element = borders.find(qn(tag))
        if element is None:
            element = OxmlElement(tag)
            borders.append(element)
        element.set(qn("w:val"), "single")
        element.set(qn("w:sz"), size)
        element.set(qn("w:space"), "0")
        element.set(qn("w:color"), color)


def set_table_cell_margins(table, top=80, start=120, bottom=80, end=120) -> None:
    tbl_pr = table._tbl.tblPr
    tbl_cell_mar = tbl_pr.find(qn("w:tblCellMar"))
    if tbl_cell_mar is None:
        tbl_cell_mar = OxmlElement("w:tblCellMar")
        tbl_pr.append(tbl_cell_mar)
    for m, v in (("top", top), ("start", start), ("bottom", bottom), ("end", end)):
        node = tbl_cell_mar.find(qn(f"w:{m}"))
        if node is None:
            node = OxmlElement(f"w:{m}")
            tbl_cell_mar.append(node)
        node.set(qn("w:w"), str(v))
        node.set(qn("w:type"), "dxa")


def style_run(run, *, bold=None, italic=None, size=None, color=None) -> None:
    run.font.name = "Times New Roman"
    run._element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
    if bold is not None:
        run.bold = bold
    if italic is not None:
        run.italic = italic
    if size is not None:
        run.font.size = Pt(size)
    if color is not None:
        run.font.color.rgb = RGBColor.from_string(color)


def style_paragraph(p, *, align=WD_ALIGN_PARAGRAPH.JUSTIFY, before=0, after=0, line=1.5) -> None:
    p.alignment = align
    p.paragraph_format.first_line_indent = Cm(1.25) if align == WD_ALIGN_PARAGRAPH.JUSTIFY else None
    p.paragraph_format.space_before = Pt(before)
    p.paragraph_format.space_after = Pt(after)
    p.paragraph_format.line_spacing = line
    p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
    for run in p.runs:
        style_run(run, size=14)


def add_p(doc: Document, text: str = "", *, bold=False, italic=False, align=WD_ALIGN_PARAGRAPH.JUSTIFY, after=0) -> None:
    p = doc.add_paragraph()
    run = p.add_run(text)
    style_run(run, bold=bold, italic=italic, size=14)
    style_paragraph(p, align=align, after=after)


def add_heading(doc: Document, text: str, level: int = 1) -> None:
    p = doc.add_paragraph()
    p.style = "Normal"
    run = p.add_run(text.upper() if level == 1 else text)
    style_run(run, bold=True, size=14)
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER if level == 1 else WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.first_line_indent = None if level == 1 else Cm(1.25)
    p.paragraph_format.space_before = Pt(12 if level == 1 else 8)
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.line_spacing = 1.5


def add_caption(doc: Document, text: str) -> None:
    p = doc.add_paragraph()
    run = p.add_run(text)
    style_run(run, size=12, italic=True)
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(3)
    p.paragraph_format.space_after = Pt(8)
    p.paragraph_format.first_line_indent = None


def add_table(doc: Document, headers: list[str], rows: list[list[str]], widths: list[int] | None = None) -> None:
    table = doc.add_table(rows=1, cols=len(headers))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    set_table_borders(table)
    set_table_cell_margins(table)
    for i, header in enumerate(headers):
        cell = table.rows[0].cells[i]
        cell.text = header
        set_cell_shading(cell, "E8EEF5")
        if widths:
            set_cell_width(cell, widths[i])
        cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
        for p in cell.paragraphs:
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            for run in p.runs:
                style_run(run, bold=True, size=11)
    for row in rows:
        cells = table.add_row().cells
        for i, value in enumerate(row):
            cells[i].text = value
            if widths:
                set_cell_width(cells[i], widths[i])
            cells[i].vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            for p in cells[i].paragraphs:
                p.alignment = WD_ALIGN_PARAGRAPH.LEFT if len(value) > 24 else WD_ALIGN_PARAGRAPH.CENTER
                p.paragraph_format.space_after = Pt(0)
                for run in p.runs:
                    style_run(run, size=11)
    doc.add_paragraph()


def add_bullets(doc: Document, items: list[str]) -> None:
    for item in items:
        p = doc.add_paragraph(style="List Paragraph")
        p.paragraph_format.left_indent = Cm(1.25)
        p.paragraph_format.first_line_indent = Cm(-0.5)
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.line_spacing = 1.5
        run = p.add_run(item)
        style_run(run, size=14)


def draw_flowchart(path: Path, title: str, boxes: list[str], arrows: list[tuple[int, int]], notes: list[str] | None = None) -> None:
    W, H = 1800, 1100
    img = Image.new("RGB", (W, H), "white")
    d = ImageDraw.Draw(img)
    try:
        font_title = ImageFont.truetype("arial.ttf", 46)
        font_box = ImageFont.truetype("arial.ttf", 30)
        font_note = ImageFont.truetype("arial.ttf", 26)
    except OSError:
        font_title = font_box = font_note = ImageFont.load_default()
    d.text((W // 2, 55), title, anchor="mm", fill=(30, 55, 90), font=font_title)
    positions = [
        (120, 170, 520, 310),
        (700, 170, 1100, 310),
        (1280, 170, 1680, 310),
        (120, 470, 520, 610),
        (700, 470, 1100, 610),
        (1280, 470, 1680, 610),
        (410, 780, 810, 920),
        (990, 780, 1390, 920),
    ]
    for i, text in enumerate(boxes):
        x1, y1, x2, y2 = positions[i]
        d.rounded_rectangle((x1, y1, x2, y2), radius=18, fill=(232, 238, 245), outline=(70, 97, 216), width=4)
        words = text.split()
        lines, cur = [], ""
        for w in words:
            if len(cur + " " + w) < 23:
                cur = (cur + " " + w).strip()
            else:
                lines.append(cur)
                cur = w
        if cur:
            lines.append(cur)
        y = (y1 + y2) // 2 - 18 * (len(lines) - 1)
        for line in lines:
            d.text(((x1 + x2) // 2, y), line, anchor="mm", fill=(20, 20, 20), font=font_box)
            y += 38
    for a, b in arrows:
        ax1, ay1, ax2, ay2 = positions[a]
        bx1, by1, bx2, by2 = positions[b]
        start = (ax2, (ay1 + ay2) // 2) if bx1 > ax2 else ((ax1 + ax2) // 2, ay2)
        end = (bx1, (by1 + by2) // 2) if bx1 > ax2 else ((bx1 + bx2) // 2, by1)
        d.line((start, end), fill=(90, 90, 90), width=4)
        ex, ey = end
        d.polygon([(ex, ey), (ex - 16, ey - 8), (ex - 16, ey + 8)], fill=(90, 90, 90))
    if notes:
        y = 1000
        for note in notes:
            d.text((120, y), note, fill=(80, 80, 80), font=font_note)
            y += 34
    img.save(path)


def make_assets() -> dict[str, Path]:
    ASSETS.mkdir(exist_ok=True)
    paths = {
        "cache": ASSETS / "cache_flow.png",
        "kpi": ASSETS / "kpi_flow.png",
        "oauth": ASSETS / "oauth_flow.png",
        "rbac": ASSETS / "rbac_flow.png",
    }
    draw_flowchart(
        paths["cache"],
        "Фоновое кэширование отчетов",
        [
            "Запрос отчета",
            "Проверка кэша",
            "Возврат snapshot",
            "Запрос Bitrix24 API",
            "Расчет отчета",
            "Сохранение payload",
            "Celery refresh",
            "Обновленный кэш",
        ],
        [(0, 1), (1, 2), (1, 3), (3, 4), (4, 5), (6, 7), (7, 2)],
    )
    draw_flowchart(
        paths["kpi"],
        "Расчет KPI-снапшота",
        [
            "Кэш отчетов",
            "Данные сотрудников",
            "Utilization",
            "Consistency",
            "Focus",
            "Diversity",
            "Overtime risk",
            "Composite score",
        ],
        [(0, 1), (1, 2), (1, 3), (1, 4), (1, 5), (1, 6), (6, 7), (5, 7)],
    )
    draw_flowchart(
        paths["oauth"],
        "Авторизация через Bitrix24",
        [
            "Открытие приложения",
            "AUTH_ID и DOMAIN",
            "Backend login",
            "user.current",
            "Данные пользователя",
            "Upsert в users",
            "JWT-токен",
            "Доступ к API",
        ],
        [(0, 1), (1, 2), (2, 3), (3, 4), (4, 5), (5, 6), (6, 7)],
    )
    draw_flowchart(
        paths["rbac"],
        "Фильтрация отчетов по ролям",
        [
            "Запрос отчета",
            "Текущий user",
            "Проверка роли",
            "manager/admin",
            "employee",
            "Все данные",
            "Только свой ID",
            "403 при чужом ID",
        ],
        [(0, 1), (1, 2), (2, 3), (2, 4), (3, 5), (4, 6), (6, 7)],
    )
    return paths


def clear_after_paragraph(doc: Document, marker: str) -> None:
    body = doc._body._element
    marker_el = None
    for p in doc.paragraphs:
        if p.text.strip() == marker:
            marker_el = p._element
            break
    if marker_el is None:
        raise RuntimeError(f"Marker paragraph not found: {marker}")
    children = list(body)
    idx = children.index(marker_el)
    for element in children[idx + 1 :]:
        body.remove(element)


def configure_document(doc: Document) -> None:
    for section in doc.sections:
        section.page_height = Cm(29.7)
        section.page_width = Cm(21.0)
        section.top_margin = Cm(2.0)
        section.bottom_margin = Cm(2.0)
        section.left_margin = Cm(3.0)
        section.right_margin = Cm(1.5)
        section.header_distance = Cm(1.25)
        section.footer_distance = Cm(1.25)
    styles = doc.styles
    normal = styles["Normal"]
    normal.font.name = "Times New Roman"
    normal._element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
    normal.font.size = Pt(14)
    normal.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    normal.paragraph_format.line_spacing = 1.5
    normal.paragraph_format.space_after = Pt(0)


def add_main_report(doc: Document, assets: dict[str, Path]) -> None:
    add_p(doc, "1. Введение", bold=True, align=WD_ALIGN_PARAGRAPH.LEFT)
    add_p(doc, "2. Сведения о предприятии", align=WD_ALIGN_PARAGRAPH.LEFT)
    add_p(doc, "3. Теоретические сведения о поставленной задаче", align=WD_ALIGN_PARAGRAPH.LEFT)
    add_p(doc, "4. Практическая часть", align=WD_ALIGN_PARAGRAPH.LEFT)
    add_p(doc, "4.1. Фоновая загрузка данных и кэширование отчетов", align=WD_ALIGN_PARAGRAPH.LEFT)
    add_p(doc, "4.2. Система KPI-метрик", align=WD_ALIGN_PARAGRAPH.LEFT)
    add_p(doc, "4.3. Автоматическая регистрация через Bitrix24", align=WD_ALIGN_PARAGRAPH.LEFT)
    add_p(doc, "4.4. Система ролей и прав доступа", align=WD_ALIGN_PARAGRAPH.LEFT)
    add_p(doc, "5. Анализ результатов и заключение", align=WD_ALIGN_PARAGRAPH.LEFT)
    add_p(doc, "Список источников", align=WD_ALIGN_PARAGRAPH.LEFT)
    doc.add_page_break()

    add_heading(doc, "1 ВВЕДЕНИЕ")
    add_p(doc, "Производственная (преддипломная) практика проходила в ООО «Алгоритм Успеха» и была связана с разработкой функциональных модулей web-приложения учета рабочего времени с интеграцией Bitrix24. В рамках практики дорабатывалась система, предназначенная для анализа трудозатрат сотрудников, построения отчетов по задачам и проектам, расчета KPI-показателей и разграничения прав доступа.")
    add_p(doc, "Актуальность выполненной работы обусловлена тем, что учет трудозатрат в задачах Bitrix24 позволяет руководителю оценивать загрузку сотрудников, выявлять переработки, анализировать проектную активность и принимать управленческие решения на основе объективных данных. При этом прямое обращение к API Bitrix24 при каждом открытии отчета может быть медленным и ресурсозатратным, поэтому требовалось реализовать оптимизацию запросов и фоновые механизмы обновления данных.")
    add_p(doc, "Целью практической работы являлась реализация серверных модулей, обеспечивающих фоновое кэширование отчетов, расчет KPI-метрик, автоматическую регистрацию пользователей через Bitrix24 и проверку прав доступа. Для достижения цели были поставлены следующие задачи:")
    add_bullets(doc, [
        "реализовать фоновую загрузку данных для оптимизации запросов к API Bitrix24;",
        "разработать систему KPI-метрик на основе учета трудозатрат;",
        "реализовать автоматическую регистрацию пользователей в приложении через Bitrix24;",
        "реализовать систему ролей и прав доступа.",
    ])

    add_heading(doc, "2 СВЕДЕНИЯ О ПРЕДПРИЯТИИ")
    add_p(doc, "ООО «Алгоритм Успеха» занимается разработкой и сопровождением web-проектов, внедрением CRM-систем, настройкой интеграций и автоматизацией бизнес-процессов. Одним из направлений деятельности организации является работа с платформой Bitrix24, которая используется компаниями для управления задачами, проектами, сотрудниками и коммуникациями.")
    add_p(doc, "Во время прохождения практики работа была направлена на развитие приложения, связанного с учетом рабочего времени сотрудников. Приложение использует данные Bitrix24: задачи, проекты, пользователей и записи затраченного времени. На основе этих данных формируются аналитические отчеты, которые помогают оценивать активность сотрудников и распределение трудозатрат.")

    add_heading(doc, "3 ТЕОРЕТИЧЕСКИЕ СВЕДЕНИЯ О ПОСТАВЛЕННОЙ ЗАДАЧЕ")
    add_p(doc, "Bitrix24 представляет собой корпоративную платформу, объединяющую инструменты управления задачами, CRM, календарем, коммуникациями и проектами. Для интеграции внешних приложений платформа предоставляет REST API. Через API можно получать сведения о пользователях, задачах, проектах и временных записях.")
    add_p(doc, "В разрабатываемом приложении backend реализован на FastAPI, хранение данных выполняется в PostgreSQL, frontend построен на React и Ant Design. Для фоновых задач используется Celery, а Redis применяется как брокер сообщений. Такая архитектура позволяет разделить пользовательские запросы и тяжелые операции пересчета отчетов.")
    add_p(doc, "Выбор технологического стека был выполнен с учетом требований проекта: приложение должно работать как web-сервис, интегрироваться с Bitrix24, выполнять периодическую фоновую обработку данных, хранить результаты отчетов и предоставлять пользователям удобный интерфейс для анализа трудозатрат. Поэтому при выборе библиотек учитывались производительность, простота сопровождения, наличие документации, совместимость с Docker и возможность дальнейшего расширения системы.")
    add_p(doc, "FastAPI был выбран в качестве основного backend-фреймворка, так как он хорошо подходит для разработки REST API. Фреймворк поддерживает асинхронные обработчики, автоматическую генерацию OpenAPI-документации, валидацию входных данных через Pydantic и удобную работу с зависимостями. Для данного проекта это особенно важно, потому что приложение содержит несколько групп API-методов: авторизацию, отчеты, интеграцию с Bitrix24 и получение KPI-данных.")
    add_p(doc, "Асинхронная модель FastAPI полезна при работе с внешними сервисами. Запросы к Bitrix24 REST API могут занимать заметное время, так как данные необходимо получать из внешней системы. Использование асинхронных HTTP-запросов позволяет эффективнее обрабатывать ожидание ответа и не блокировать сервер на время сетевых операций.")
    add_p(doc, "Для выполнения HTTP-запросов к Bitrix24 используется библиотека httpx. Она поддерживает как синхронный, так и асинхронный режим работы. В проекте это удобно, потому что отчеты выполняют большое количество сетевых запросов к Bitrix24, а асинхронный клиент позволяет аккуратно организовать эти обращения внутри backend-логики.")
    add_p(doc, "PostgreSQL выбран в качестве системы управления базами данных, поскольку это надежная реляционная СУБД, подходящая для хранения пользователей, ролей, кэшированных отчетов и KPI-снапшотов. В отличие от хранения данных только в файлах или оперативной памяти, PostgreSQL обеспечивает целостность данных, поддержку индексов, транзакции и устойчивость при перезапуске приложения.")
    add_p(doc, "Для работы с базой данных используется SQLAlchemy. Эта библиотека позволяет описывать таблицы в виде Python-классов и выполнять запросы к базе через ORM. Такой подход делает код более понятным и снижает количество ручного SQL-кода. Например, таблицы пользователей, кэшированных отчетов и KPI-снапшотов представлены как модели, что облегчает дальнейшее сопровождение проекта.")
    add_p(doc, "Celery выбран для реализации фоновых задач. Главная причина выбора — необходимость выполнять тяжелые и периодические операции отдельно от пользовательских запросов. Пересчет отчетов может включать загрузку задач, трудозатрат и пользователей из Bitrix24. Если выполнять эти действия только в момент открытия страницы, пользователь будет ждать дольше. Celery позволяет вынести пересчет в отдельный worker-процесс.")
    add_p(doc, "Redis используется совместно с Celery как брокер сообщений. Он принимает задачи от backend-приложения и передает их worker-процессам. Redis хорошо подходит для этой роли, так как работает быстро, прост в настройке и легко запускается в Docker-контейнере. В рамках проекта Redis не является основной базой данных, а используется именно как инфраструктурный компонент для фоновой обработки.")
    add_p(doc, "На стороне frontend выбран React. Это библиотека для создания пользовательских интерфейсов, основанная на компонентном подходе. Компоненты позволяют разделить интерфейс на независимые части: страницы отчетов, таблицы, карточки KPI, фильтры периода, навигацию. Такой подход упрощает разработку и повторное использование элементов интерфейса.")
    add_p(doc, "Для сборки frontend используется Vite. Он выбран из-за быстрой работы в режиме разработки и простой конфигурации. Vite обеспечивает быстрый запуск dev-сервера и обновление интерфейса при изменении кода, что удобно при разработке страниц отчетов и визуальных компонентов.")
    add_p(doc, "Ant Design выбран как библиотека готовых UI-компонентов. В проекте используются таблицы, карточки, формы выбора периода, теги, прогресс-бары, статистические блоки и кнопки. Использование Ant Design позволило быстрее создать аккуратный интерфейс отчетов и сохранить единый визуальный стиль приложения.")
    add_p(doc, "Для авторизации в приложении используется связка OAuth-механизма Bitrix24 и JWT-токенов. Bitrix24 передает приложению AUTH_ID, по которому backend получает данные текущего пользователя. После этого приложение выдает собственный JWT-токен. Такой подход позволяет не хранить пароль пользователя Bitrix24 и при этом защищать запросы к API приложения.")
    add_p(doc, "Docker и Docker Compose выбраны для развертывания системы. Приложение состоит из нескольких сервисов: backend, frontend, PostgreSQL, Redis, Celery-worker, Celery-beat и Nginx. Docker Compose позволяет запускать все эти компоненты одной командой и обеспечивает одинаковую среду выполнения на разных компьютерах.")
    add_p(doc, "Таким образом, выбранный стек технологий соответствует архитектуре приложения: FastAPI отвечает за API, PostgreSQL хранит данные, SQLAlchemy связывает код с базой, Celery и Redis обеспечивают фоновые задачи, React и Ant Design формируют интерфейс, а Docker объединяет компоненты в единую систему.")
    add_table(
        doc,
        ["Компонент", "Назначение"],
        [
            ["FastAPI", "Реализация REST API приложения, обработка авторизации и отчетов."],
            ["PostgreSQL", "Хранение пользователей, ролей, кэшированных отчетов и KPI-снапшотов."],
            ["Redis", "Брокер сообщений для фоновых задач Celery."],
            ["Celery", "Периодический пересчет отчетов и обновление кэша."],
            ["React", "Пользовательский интерфейс для просмотра отчетов и KPI-метрик."],
            ["Bitrix24 REST API", "Источник данных о задачах, проектах, пользователях и трудозатратах."],
        ],
        [2100, 7260],
    )
    add_caption(doc, "Таблица 1 – Основные компоненты реализованной системы")
    add_p(doc, "Причины выбора основных библиотек и инструментов приведены в таблице 2.")
    add_table(
        doc,
        ["Технология", "Почему выбрана"],
        [
            ["FastAPI", "Подходит для REST API, поддерживает асинхронность, автоматическую OpenAPI-документацию и строгую валидацию данных."],
            ["httpx", "Позволяет выполнять асинхронные HTTP-запросы к Bitrix24 REST API."],
            ["PostgreSQL", "Надежная реляционная СУБД для хранения пользователей, отчетов, ролей и KPI-снапшотов."],
            ["SQLAlchemy", "Позволяет описывать таблицы как Python-модели и упрощает работу с базой данных."],
            ["Celery", "Позволяет выполнять тяжелые операции пересчета отчетов в фоне."],
            ["Redis", "Используется как быстрый брокер сообщений для Celery."],
            ["React", "Компонентный подход удобен для построения страниц отчетов и повторного использования UI-элементов."],
            ["Vite", "Обеспечивает быструю сборку и удобный режим разработки frontend."],
            ["Ant Design", "Предоставляет готовые таблицы, карточки, формы и элементы визуализации для интерфейса отчетов."],
            ["Docker Compose", "Позволяет запускать все сервисы приложения в единой воспроизводимой среде."],
        ],
        [2500, 6860],
    )
    add_caption(doc, "Таблица 2 – Обоснование выбора библиотек и инструментов")
    add_p(doc, "Для решения поставленных задач были разработаны четыре ключевых серверных модуля. Их назначение приведено в таблице 3.")
    add_table(
        doc,
        ["Файл", "Решаемая задача"],
        [
            ["background_replication.py", "Фоновое кэширование отчетов и периодическое обновление данных."],
            ["kpi_snapshots.py", "Расчет KPI-показателей по сотрудникам на основе трудозатрат."],
            ["bitrix_registration.py", "Автоматическая регистрация и вход через Bitrix24 OAuth AUTH_ID."],
            ["rbac.py", "Реализация ролей employee, manager, admin и фильтрация отчетов."],
        ],
        [3000, 6360],
    )
    add_caption(doc, "Таблица 3 – Реализованные программные модули")

    add_heading(doc, "4 ПРАКТИЧЕСКАЯ ЧАСТЬ")
    add_p(doc, "Практическая часть работы заключалась в разработке серверных модулей и доработке пользовательского интерфейса отчетов. Ниже подробно описаны реализованные программы и способы решения поставленных задач.")

    add_heading(doc, "4.1 Фоновая загрузка данных и кэширование отчетов", 2)
    add_p(doc, "Для оптимизации обращений к API Bitrix24 был реализован модуль background_replication.py. Основная проблема заключалась в том, что построение отчетов требует получения большого количества данных: списка задач, записей времени, пользователей и проектов. При прямом запросе к Bitrix24 при каждом открытии отчета увеличивается время ожидания пользователя и нагрузка на внешний API.")
    add_p(doc, "Решением стало сохранение результатов отчетов в виде кэшированных JSON-снапшотов. Для этого была создана модель CachedReportSnapshot, соответствующая таблице cached_report_snapshots. В таблице хранятся тип отчета, период, дополнительные фильтры, готовый payload, количество обращений и дата последнего обновления.")
    add_table(
        doc,
        ["Поле", "Содержание"],
        [
            ["report_type", "Тип отчета: сводка, проекты, тепловая карта, KPI-метрики."],
            ["date_from, date_to", "Границы периода, за который построен отчет."],
            ["user_id, project_id", "Дополнительные фильтры для персональных и проектных отчетов."],
            ["payload", "Готовый результат отчета в формате JSON."],
            ["request_count", "Количество обращений к конкретному отчету."],
            ["is_standard", "Признак стандартного периода, который обновляется автоматически."],
        ],
        [2600, 6760],
    )
    add_caption(doc, "Таблица 4 – Структура кэшированного снапшота отчета")
    add_p(doc, "Функция track_and_get_cached_report проверяет, есть ли в базе готовый отчет за выбранный период. Если отчет найден и подходит для возврата, backend отдает payload из базы. Если кэша нет, отчет рассчитывается заново. Для нестандартных периодов используется счетчик обращений: если один и тот же отчет был запрошен несколько раз, он начинает сохраняться в кэш.")
    add_p(doc, "Функция upsert_cached_report отвечает за сохранение или обновление кэшированного отчета. Функция cleanup_stale_caches удаляет старые нестандартные кэши, которые давно не запрашивались. Это предотвращает бесконтрольный рост таблицы.")
    add_p(doc, "Для фонового обновления используется Celery. В качестве брокера сообщений применяется Redis. Периодическая задача refresh_all_cached_reports пересчитывает стандартные периоды: текущий день, текущую неделю, текущий месяц, квартал и год. Также обновляются популярные пользовательские периоды.")
    doc.add_picture(str(assets["cache"]), width=Inches(6.2))
    add_caption(doc, "Рисунок 1 – Алгоритм фонового кэширования отчетов")

    add_heading(doc, "4.2 Система KPI-метрик", 2)
    add_p(doc, "Для оценки эффективности сотрудников был реализован модуль kpi_snapshots.py. Он формирует отдельные KPI-снапшоты на основе уже рассчитанных отчетов. Такой подход позволяет не обращаться повторно к Bitrix24 API, а использовать сохраненные данные из кэша.")
    add_p(doc, "Основная модель модуля — KpiSnapshot. В ней хранится период, область расчета, JSON-payload с метриками, признак полного пересчета и служебные даты создания и обновления.")
    add_p(doc, "Главная функция build_kpi_snapshot получает данные из кэша отчетов и рассчитывает показатели по каждому сотруднику. Итоговый KPI не сводится только к количеству часов. В расчет входят регулярность работы, проектный фокус, разнообразие задач, загрузка и риск переработки.")
    add_table(
        doc,
        ["Метрика", "Назначение"],
        [
            ["utilization", "Показывает относительную загрузку сотрудника по часам."],
            ["consistency", "Оценивает регулярность работы: активные дни относительно периода."],
            ["focus_index", "Показывает долю проектной работы с учетом концентрации на задачах."],
            ["task_diversity", "Оценивает разнообразие задач сотрудника."],
            ["overtime_risk", "Показывает риск перегрузки по количеству дней переработки."],
            ["composite", "Итоговый KPI-балл, объединяющий все показатели."],
        ],
        [2500, 6860],
    )
    add_caption(doc, "Таблица 5 – KPI-показатели, рассчитываемые системой")
    add_p(doc, "Итоговый показатель composite рассчитывается по формуле:")
    add_p(doc, "composite = 0,35 × consistency + 0,25 × focus_index + 0,25 × task_diversity + 0,15 × utilization - 0,20 × overtime_risk", bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
    add_p(doc, "Данная формула выбрана так, чтобы поощрять не только высокую загрузку, но и устойчивую регулярную работу. Переработки уменьшают итоговый балл, так как большое количество переработок может указывать на риск перегрузки сотрудника.")
    add_p(doc, "В пользовательском интерфейсе также был реализован раздел KPI-метрик с тремя подотчетами: «Оплачиваемые смены», «Проектный фокус» и «Ритм работы». Первая метрика использует бизнес-правило: если за день в задачах проведено не менее 5 часов, смена считается оплачиваемой.")
    add_table(
        doc,
        ["Подотчет", "Что показывает"],
        [
            ["Оплачиваемые смены", "Количество активных дней, в которых сотрудник набрал не менее 5 часов в задачах."],
            ["Проектный фокус", "Долю времени, потраченную на задачи, привязанные к проектам. 70% и выше означает, что большая часть времени идет в проектную работу."],
            ["Ритм работы", "Регулярность ведения трудозатрат в выбранном периоде."],
        ],
        [2800, 6560],
    )
    add_caption(doc, "Таблица 6 – Подотчеты раздела KPI-метрик")
    doc.add_picture(str(assets["kpi"]), width=Inches(6.2))
    add_caption(doc, "Рисунок 2 – Схема расчета KPI-снапшота")

    add_heading(doc, "4.3 Автоматическая регистрация пользователей через Bitrix24", 2)
    add_p(doc, "Для интеграции приложения с корпоративной средой Bitrix24 был реализован модуль bitrix_registration.py. Он отвечает за автоматическую регистрацию и вход пользователей через OAuth-токен Bitrix24 AUTH_ID.")
    add_p(doc, "Когда пользователь открывает приложение из Bitrix24, платформа передает параметры AUTH_ID, DOMAIN и REFRESH_ID. Backend принимает эти данные, определяет адрес портала и выполняет запрос к методу user.current. В ответ Bitrix24 возвращает данные текущего пользователя.")
    add_p(doc, "Функция load_current_bitrix_user обращается к Bitrix24 REST API и получает сведения о пользователе. Функция upsert_bitrix_user синхронизирует эти данные с локальной таблицей users. Если пользователь уже существует, его имя, отдел и активность обновляются. Если пользователя нет, создается новая запись с ролью employee.")
    add_p(doc, "Пароль пользователя Bitrix24 в приложении не хранится. При автоматической регистрации локальный пароль генерируется случайным образом, а дальнейшая работа с API выполняется через JWT-токен приложения.")
    add_table(
        doc,
        ["Этап", "Описание"],
        [
            ["1", "Пользователь открывает приложение внутри Bitrix24."],
            ["2", "Bitrix24 передает AUTH_ID и DOMAIN."],
            ["3", "Backend вызывает user.current и получает данные пользователя."],
            ["4", "Пользователь создается или обновляется в локальной базе."],
            ["5", "Backend выдает JWT-токен для дальнейших запросов."],
        ],
        [1200, 8160],
    )
    add_caption(doc, "Таблица 7 – Этапы автоматической регистрации через Bitrix24")
    doc.add_picture(str(assets["oauth"]), width=Inches(6.2))
    add_caption(doc, "Рисунок 3 – Процесс авторизации пользователя через Bitrix24")

    add_heading(doc, "4.4 Система ролей и прав доступа", 2)
    add_p(doc, "Для защиты отчетных данных был реализован модуль rbac.py. Он отвечает за ролевую модель доступа и фильтрацию данных отчетов. В системе используются три роли: employee, manager и admin.")
    add_table(
        doc,
        ["Роль", "Уровень", "Доступ"],
        [
            ["employee", "10", "Доступ только к собственным данным и личному дашборду."],
            ["manager", "50", "Доступ к командным отчетам и данным сотрудников."],
            ["admin", "80", "Полный доступ к отчетам и административным возможностям."],
        ],
        [2000, 1400, 5960],
    )
    add_caption(doc, "Таблица 8 – Роли пользователей в системе")
    add_p(doc, "Функция normalize_role приводит роль к допустимому значению. Если роль отсутствует или указана неверно, пользователь считается обычным сотрудником. Функция role_level возвращает числовой уровень роли, что позволяет удобно сравнивать права.")
    add_p(doc, "Функция can_view_all определяет, может ли пользователь видеть всех сотрудников. В текущей реализации командные отчеты доступны ролям manager и admin. Функция visible_bitrix_user_ids возвращает список Bitrix ID, доступных текущему пользователю. Для сотрудника это только его собственный Bitrix ID.")
    add_p(doc, "Функция assert_can_view_bitrix_user запрещает обычному сотруднику открывать чужие данные. Если пользователь с ролью employee вручную отправит API-запрос с чужим user_id, backend вернет ошибку 403 Forbidden.")
    add_p(doc, "Отдельно реализована функция apply_visibility_to_report. Она фильтрует уже рассчитанные отчеты перед отправкой пользователю. Это важно, потому что защита находится не только на frontend, где скрываются недоступные разделы, но и на backend, где фактически удаляются запрещенные данные.")
    add_table(
        doc,
        ["Функция", "Назначение"],
        [
            ["normalize_role", "Проверяет корректность роли и подставляет employee по умолчанию."],
            ["role_level", "Возвращает числовой уровень роли."],
            ["can_view_all", "Определяет, может ли пользователь видеть командные данные."],
            ["visible_bitrix_user_ids", "Возвращает набор Bitrix ID, доступных пользователю."],
            ["assert_can_view_bitrix_user", "Запрещает просмотр чужих персональных отчетов."],
            ["apply_visibility_to_report", "Фильтрует содержимое отчетов по правам доступа."],
        ],
        [3200, 6160],
    )
    add_caption(doc, "Таблица 9 – Основные функции модуля rbac.py")
    doc.add_picture(str(assets["rbac"]), width=Inches(6.2))
    add_caption(doc, "Рисунок 4 – Схема фильтрации отчетов по ролям")
    add_p(doc, "Для проверки работы ролей были созданы тестовые пользователи test_employee, test_manager и test_admin. Пользователь с ролью employee видит только одного Bitrix-пользователя — себя. Пользователи manager и admin видят список всех сотрудников. Попытка employee открыть чужой личный дашборд возвращает ошибку 403 Forbidden.")

    add_heading(doc, "5 АНАЛИЗ РЕЗУЛЬТАТОВ И ЗАКЛЮЧЕНИЕ")
    add_p(doc, "В ходе производственной практики была выполнена практическая доработка web-приложения учета рабочего времени с интеграцией Bitrix24. Были разработаны серверные модули, обеспечивающие фоновое обновление отчетов, кэширование рассчитанных данных, построение KPI-снапшотов, автоматическую регистрацию пользователей и проверку прав доступа.")
    add_p(doc, "Реализация фонового кэширования позволила уменьшить количество повторных обращений к Bitrix24 API и ускорить открытие популярных отчетов. Использование Celery и Redis позволило вынести тяжелые операции пересчета в отдельный фоновый процесс.")
    add_p(doc, "Система KPI-метрик расширила аналитические возможности приложения. Помимо суммарных часов были добавлены показатели регулярности, проектного фокуса, разнообразия задач, риска переработок и выполнения правила оплачиваемой смены от 5 часов.")
    add_p(doc, "Механизм автоматической регистрации через Bitrix24 упростил вход пользователей в приложение. Пользователь может быть создан в локальной базе автоматически на основе данных Bitrix24, а для дальнейшей работы используется JWT-токен приложения.")
    add_p(doc, "Ролевая модель доступа обеспечила защиту персональных данных сотрудников. Обычный сотрудник получает доступ только к собственным данным, а manager и admin могут просматривать командные отчеты. Проверка прав выполняется на backend, поэтому ограничения нельзя обойти прямым запросом к API.")
    add_p(doc, "Таким образом, поставленные задачи практики были выполнены. Разработанные модули повышают производительность приложения, расширяют аналитическую ценность отчетов и обеспечивают безопасную работу с данными сотрудников.")
    add_p(doc, "Студент группы МФИ-401")
    add_p(doc, "Пихтовникова Мария Михайловна ___________________", align=WD_ALIGN_PARAGRAPH.LEFT)
    add_p(doc, "(подпись, дата)", align=WD_ALIGN_PARAGRAPH.CENTER)

    add_heading(doc, "СПИСОК ИСТОЧНИКОВ")
    sources = [
        "Документация Bitrix24 REST API. – URL: https://dev.1c-bitrix.ru/rest_help/ (дата обращения: 20.05.2026). – Текст: электронный.",
        "FastAPI Documentation. – URL: https://fastapi.tiangolo.com/ (дата обращения: 20.05.2026). – Текст: электронный.",
        "Celery Documentation. – URL: https://docs.celeryq.dev/ (дата обращения: 20.05.2026). – Текст: электронный.",
        "Redis Documentation. – URL: https://redis.io/docs/ (дата обращения: 20.05.2026). – Текст: электронный.",
        "SQLAlchemy Documentation. – URL: https://docs.sqlalchemy.org/ (дата обращения: 20.05.2026). – Текст: электронный.",
        "React Documentation. – URL: https://react.dev/ (дата обращения: 20.05.2026). – Текст: электронный.",
        "Ant Design Documentation. – URL: https://ant.design/ (дата обращения: 20.05.2026). – Текст: электронный.",
    ]
    for i, source in enumerate(sources, start=1):
        add_p(doc, f"{i}. {source}", align=WD_ALIGN_PARAGRAPH.JUSTIFY)

    add_heading(doc, "ПРИЛОЖЕНИЕ А", 1)
    add_p(doc, "Скриншоты работы программных модулей", bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
    add_table(
        doc,
        ["Скриншот", "Что необходимо показать"],
        [
            ["Рисунок А.1", "Запущенные Docker-контейнеры backend, frontend, db, redis, celery-worker и celery-beat."],
            ["Рисунок А.2", "Страница «Отчеты» под пользователем employee: доступен только личный дашборд."],
            ["Рисунок А.3", "Страница «Отчеты» под пользователем manager или admin: доступны все отчеты."],
            ["Рисунок А.4", "Раздел «KPI-метрики» с подотчетами «Оплачиваемые смены», «Проектный фокус», «Ритм работы»."],
            ["Рисунок А.5", "Проверка backend-защиты: ошибка 403 Forbidden при попытке employee открыть чужой отчет."],
        ],
        [2200, 7160],
    )
    add_caption(doc, "Таблица А.1 – Рекомендуемые скриншоты для приложения")


def main() -> None:
    assets = make_assets()
    doc = Document(SRC)
    configure_document(doc)
    clear_after_paragraph(doc, "Оглавление")
    add_main_report(doc, assets)
    doc.save(OUT)
    print(OUT)


if __name__ == "__main__":
    main()
