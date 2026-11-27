from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.dml import MSO_THEME_COLOR
import random

# ============================================================
# AI CREATOR — презентация курса по искусственному интеллекту
# ============================================================

prs = Presentation()
prs.slide_width = Inches(13.333)
prs.slide_height = Inches(7.5)

# Палитра
BG = "0B1020"
PANEL = "151D33"
PANEL2 = "1B2742"
WHITE = "F4F7FF"
MUTED = "AAB6D3"
CYAN = "35D9F2"
PURPLE = "9B7BFF"
PINK = "FF6DB5"
LIME = "B8F36B"
YELLOW = "FFD166"

def rgb(hex_color):
    return RGBColor.from_string(hex_color)

def set_bg(slide, color=BG):
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = rgb(color)

def add_shape(slide, x, y, w, h, color, radius=True, transparency=0):
    shape_type = MSO_SHAPE.ROUNDED_RECTANGLE if radius else MSO_SHAPE.RECTANGLE
    shape = slide.shapes.add_shape(
        shape_type, Inches(x), Inches(y), Inches(w), Inches(h)
    )
    shape.fill.solid()
    shape.fill.fore_color.rgb = rgb(color)
    shape.fill.transparency = transparency
    shape.line.fill.background()
    return shape

def add_text(slide, text, x, y, w, h, size=18, color=WHITE,
             bold=False, font="Aptos", align=PP_ALIGN.LEFT,
             valign=MSO_ANCHOR.TOP):
    box = slide.shapes.add_textbox(
        Inches(x), Inches(y), Inches(w), Inches(h)
    )
    tf = box.text_frame
    tf.clear()
    tf.word_wrap = True
    tf.margin_left = Inches(0.03)
    tf.margin_right = Inches(0.03)
    tf.margin_top = Inches(0.02)
    tf.margin_bottom = Inches(0.02)
    tf.vertical_anchor = valign

    p = tf.paragraphs[0]
    p.alignment = align
    p.space_after = Pt(0)
    run = p.add_run()
    run.text = text
    run.font.name = font
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = rgb(color)
    return box

def add_pill(slide, text, x, y, w, color=CYAN):
    add_shape(slide, x, y, w, 0.34, color, True)
    add_text(slide, text, x + 0.08, y + 0.035, w - 0.16, 0.24,
             10, BG, True, align=PP_ALIGN.CENTER,
             valign=MSO_ANCHOR.MIDDLE)

def add_footer(slide, number):
    add_text(slide, "AI CREATOR  /  ЛАБОРАТОРИЯ СОЗДАТЕЛЕЙ",
             0.55, 7.12, 8.5, 0.2, 8, MUTED, True)
    add_text(slide, f"{number:02d}",
             12.25, 7.08, 0.5, 0.25, 10, CYAN, True,
             align=PP_ALIGN.RIGHT)

def add_glow_shapes(slide):
    # Декоративные неоновые элементы
    add_shape(slide, 11.85, 0.35, 0.16, 0.16, CYAN, True)
    add_shape(slide, 12.15, 0.35, 0.16, 0.16, PURPLE, True)
    add_shape(slide, 12.45, 0.35, 0.16, 0.16, PINK, True)

def add_header(slide, kicker, title, subtitle=""):
    add_pill(slide, kicker.upper(), 0.65, 0.48, min(2.8, max(1.25, len(kicker) * 0.105)))
    add_text(slide, title, 0.65, 1.02, 11.9, 0.75, 30, WHITE, True)
    if subtitle:
        add_text(slide, subtitle, 0.68, 1.83, 11.7, 0.55, 14, MUTED)

def add_card(slide, x, y, w, h, title, body, accent=CYAN, tag=None):
    add_shape(slide, x, y, w, h, PANEL, True)
    add_shape(slide, x, y, 0.075, h, accent, True)
    if tag:
        add_pill(slide, tag, x + 0.25, y + 0.2, min(1.55, max(0.9, len(tag) * 0.11)), accent)
        title_y = y + 0.68
    else:
        title_y = y + 0.28
    add_text(slide, title, x + 0.27, title_y, w - 0.52, 0.52, 17, WHITE, True)
    add_text(slide, body, x + 0.28, title_y + 0.58, w - 0.56,
             h - (title_y - y) - 0.72, 12, MUTED)

def add_bullet_list(slide, items, x, y, w, color=CYAN, font_size=16, gap=0.68):
    for i, item in enumerate(items):
        yy = y + i * gap
        add_shape(slide, x, yy + 0.09, 0.12, 0.12, color, True)
        add_text(slide, item, x + 0.28, yy, w - 0.3, 0.48,
                 font_size, WHITE, False)

def new_slide():
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_bg(slide)
    add_glow_shapes(slide)
    return slide

# 1. Обложка
s = new_slide()
add_pill(s, "ПРАКТИЧЕСКАЯ ЛАБОРАТОРИЯ", 0.75, 0.78, 2.85, CYAN)
add_text(s, "AI", 0.72, 1.55, 4.0, 1.5, 82, CYAN, True)
add_text(s, "CREATOR", 0.72, 2.72, 7.5, 1.15, 62, WHITE, True)
add_text(s, "ЛАБОРАТОРИЯ СОЗДАТЕЛЕЙ", 0.82, 4.05, 6.9, 0.5, 22, PURPLE, True)
add_text(s, "Не просто пользоваться искусственным интеллектом.\nА создавать с его помощью собственные проекты.",
         0.82, 4.85, 6.6, 0.9, 18, MUTED)
# Абстрактная иллюстрация справа
add_shape(s, 8.5, 1.35, 3.2, 3.2, PANEL2, True)
add_shape(s, 9.0, 1.85, 2.2, 2.2, PURPLE, True, 15)
add_shape(s, 9.5, 2.35, 1.2, 1.2, CYAN, True, 5)
add_text(s, "✦", 9.55, 2.33, 1.1, 1.1, 55, BG, True,
         align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)
add_text(s, "ТВОЯ ИДЕЯ → ТВОЙ ПРОЕКТ", 8.15, 5.05, 4.0, 0.4,
         13, LIME, True, align=PP_ALIGN.CENTER)
add_footer(s, 1)

# 2
s = new_slide()
add_header(s, "Представь", "А что, если ты сможешь создавать целые миры?",
           "Не смотреть, как кто-то делает крутые вещи, а самому стать автором.")
add_card(s, 0.7, 2.75, 3.85, 2.6, "СВОЯ ИГРА",
        "Придумать мир, персонажей, правила и сделать игровой прототип.", CYAN)
add_card(s, 4.75, 2.75, 3.85, 2.6, "СВОЙ МУЛЬТФИЛЬМ",
        "Создать героя, придумать сюжет и оживить собственную историю.", PURPLE)
add_card(s, 8.8, 2.75, 3.85, 2.6, "СВОЙ САЙТ",
        "Собрать страницу проекта, портфолио или идею будущего стартапа.", PINK)
add_text(s, "ТВОЁ ВООБРАЖЕНИЕ — ГЛАВНЫЙ ИНСТРУМЕНТ",
         1.0, 5.9, 11.2, 0.5, 19, LIME, True, align=PP_ALIGN.CENTER)
add_footer(s, 2)

# 3
s = new_slide()
add_header(s, "Главная мысль", "ИИ — это инструмент. Автор — ты.",
           "Искусственный интеллект может помогать придумывать, рисовать, объяснять и программировать.")
add_card(s, 0.75, 2.65, 3.8, 2.55, "ТЫ ПРИДУМЫВАЕШЬ",
        "Выбираешь идею, задаёшь направление и решаешь, каким будет результат.", CYAN)
add_card(s, 4.78, 2.65, 3.8, 2.55, "ИИ ПОМОГАЕТ",
        "Предлагает варианты, ускоряет работу и помогает разобраться со сложным.", PURPLE)
add_card(s, 8.8, 2.65, 3.8, 2.55, "ТЫ СОЗДАЁШЬ",
        "Проверяешь, улучшаешь и превращаешь идею в собственный проект.", LIME)
add_text(s, "Не копировать ответы ИИ, а научиться управлять им.",
         1.1, 5.75, 11.1, 0.5, 20, PINK, True, align=PP_ALIGN.CENTER)
add_footer(s, 3)

# 4
s = new_slide()
add_header(s, "Мини-челлендж", "Придумай игру за 60 секунд",
           "Представь, что ты создаёшь игру, в которую захотят играть друзья.")
add_card(s, 0.75, 2.55, 3.8, 2.75, "1. МИР",
        "Где происходит действие?\nКосмос, школа магии, джунгли или город будущего?", CYAN)
add_card(s, 4.78, 2.55, 3.8, 2.75, "2. ГЕРОЙ",
        "Кем играет пользователь?\nРоботом, исследователем, котом или супергероем?", PURPLE)
add_card(s, 8.8, 2.55, 3.8, 2.75, "3. ЗАДАЧА",
        "Что нужно сделать?\nСпасти мир, разгадать тайну или пройти лабиринт?", PINK)
add_text(s, "А теперь представь: ИИ поможет превратить идею в проект!",
         1.0, 5.85, 11.4, 0.45, 17, LIME, True, align=PP_ALIGN.CENTER)
add_footer(s, 4)

# 5
s = new_slide()
add_header(s, "Что будем создавать", "Шесть направлений — десятки идей",
           "На занятиях ты попробуешь разные роли: дизайнер, разработчик, режиссёр и изобретатель.")
items = [
    ("ИГРЫ", "Персонажи, правила, уровни и прототипы", CYAN),
    ("МУЛЬТФИЛЬМЫ", "Сюжеты, кадры, озвучка и видео", PURPLE),
    ("САЙТЫ", "Страницы, портфолио и мини-проекты", PINK),
    ("ИИ-АССИСТЕНТЫ", "Чат-боты, помощники и диалоги", LIME),
    ("КОМПЬЮТЕРНОЕ ЗРЕНИЕ", "Распознавание предметов и жестов", YELLOW),
    ("КРЕАТИВ", "Изображения, музыка и презентации", CYAN),
]
for i, (t, b, c) in enumerate(items):
    col = i % 3
    row = i // 3
    add_card(s, 0.7 + col * 4.05, 2.45 + row * 1.75, 3.8, 1.48, t, b, c)
add_footer(s, 5)

# 6
s = new_slide()
add_header(s, "Формат", "Это не лекции на полтора часа",
           "Главное — практика. Каждое занятие приближает тебя к собственному результату.")
add_card(s, 0.8, 2.55, 3.7, 2.5, "20% — РАЗОБРАТЬСЯ",
        "Понять идею, посмотреть примеры и узнать новый инструмент.", PURPLE)
add_card(s, 4.82, 2.55, 3.7, 2.5, "60% — СОЗДАВАТЬ",
        "Экспериментировать, собирать проект, пробовать и ошибаться.", CYAN)
add_card(s, 8.84, 2.55, 3.7, 2.5, "20% — ПОКАЗАТЬ",
        "Делиться результатом, получать идеи и улучшать свою работу.", LIME)
add_text(s, "Каждое занятие — маленький шаг к большому проекту.",
         1.0, 5.75, 11.3, 0.5, 19, PINK, True, align=PP_ALIGN.CENTER)
add_footer(s, 6)

# 7
s = new_slide()
add_header(s, "Выбирай формат", "Два способа погрузиться в мир ИИ",
           "Одна цель — научиться создавать. Разный темп и расписание.")
add_card(s, 0.85, 2.55, 5.55, 2.95, "БОЛЬШОЙ КУРС",
        "3 месяца\n\n12 занятий — 1 раз в неделю\n90 минут каждое занятие\n\nВремя спокойно разобраться и развить свой проект.",
        CYAN, "12 НЕДЕЛЬ")
add_card(s, 6.9, 2.55, 5.55, 2.95, "ИНТЕНСИВ НА КАНИКУЛАХ",
        "5 дней подряд\n\n3 часа в день\nМного практики и быстрый темп\n\nСоздаём проект за одну насыщенную неделю.",
        PURPLE, "5 ДНЕЙ")
add_text(s, "Можно выбрать формат, который подходит именно тебе.",
         1.0, 5.95, 11.2, 0.4, 17, LIME, True, align=PP_ALIGN.CENTER)
add_footer(s, 7)

# 8
s = new_slide()
add_header(s, "Как проходит занятие", "90 минут, которые пролетают незаметно",
           "У каждого занятия есть понятная структура и видимый результат.")
steps = [
    ("10 МИН", "Старт и идея", CYAN),
    ("15 МИН", "Новый инструмент", PURPLE),
    ("50 МИН", "Создание проекта", PINK),
    ("15 МИН", "Демо и улучшения", LIME),
]
for i, (t, b, c) in enumerate(steps):
    x = 0.8 + i * 3.12
    add_card(s, x, 2.8, 2.8, 2.25, t, b, c)
    if i < 3:
        add_text(s, "→", x + 2.82, 3.5, 0.35, 0.45, 24, MUTED, True,
                 align=PP_ALIGN.CENTER)
add_text(s, "Не обязательно уметь программировать заранее.",
         1.0, 5.75, 11.2, 0.5, 19, YELLOW, True, align=PP_ALIGN.CENTER)
add_footer(s, 8)

# 9
s = new_slide()
add_pill(s, "ТРАЕКТОРИЯ № 1", 0.8, 0.8, 1.85, CYAN)
add_text(s, "AI CREATOR", 0.8, 1.75, 8.0, 0.85, 45, WHITE, True)
add_text(s, "JUNIOR", 0.8, 2.65, 8.0, 1.1, 65, CYAN, True)
add_text(s, "Для исследователей и создателей\nот 7 до 11 лет",
         0.85, 4.15, 6.5, 1.0, 23, MUTED)
add_shape(s, 9.0, 1.65, 2.1, 2.1, PURPLE, True, 15)
add_shape(s, 9.55, 2.2, 1.0, 1.0, LIME, True)
add_text(s, "★", 9.57, 2.15, 0.95, 0.95, 40, BG, True,
         align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)
add_text(s, "ПРИДУМЫВАЙ • ИССЛЕДУЙ • СОЗДАВАЙ",
         0.85, 5.8, 8.5, 0.45, 16, PINK, True)
add_footer(s, 9)

# 10
s = new_slide()
add_header(s, "Junior / программа", "От первой идеи — к своему цифровому миру",
           "12 занятий для детей 7–11 лет. Больше творчества, экспериментов и понятных проектов.")
junior_a = [
    ("01", "Знакомство с ИИ", "Что умеет ИИ и где мы встречаем его каждый день", CYAN),
    ("02", "Волшебные промпты", "Как объяснить ИИ свою задумку", PURPLE),
    ("03", "Мир персонажей", "Придумываем героев и собственную вселенную", PINK),
    ("04", "Оживляем героев", "Создаём простую анимацию и сцены", LIME),
    ("05", "Свой мультфильм", "Собираем короткую историю из кадров", YELLOW),
    ("06", "Дизайн игры", "Мир, герой, цель и правила игры", CYAN),
]
for i, (n, t, b, c) in enumerate(junior_a):
    col, row = i % 3, i // 3
    add_card(s, 0.7 + col * 4.05, 2.45 + row * 1.8, 3.8, 1.55, t, b, c, n)
add_footer(s, 10)

# 11
s = new_slide()
add_header(s, "Junior / программа", "Продолжаем: от эксперимента к проекту",
           "Вторая половина курса — собираем свои цифровые продукты.")
junior_b = [
    ("07", "Игровая механика", "Делаем игровой прототип и тестируем его", CYAN),
    ("08", "Компьютерное зрение", "Эксперименты с распознаванием предметов и жестов", PURPLE),
    ("09", "Мой первый сайт", "Создаём простую страницу своего проекта", PINK),
    ("10", "ИИ-помощник", "Придумываем сценарий и собираем простого чат-бота", LIME),
    ("11", "Большой проект", "Дорабатываем игру, сайт или мультфильм", YELLOW),
    ("12", "Фестиваль проектов", "Показываем результат и рассказываем о нём", CYAN),
]
for i, (n, t, b, c) in enumerate(junior_b):
    col, row = i % 3, i // 3
    add_card(s, 0.7 + col * 4.05, 2.45 + row * 1.8, 3.8, 1.55, t, b, c, n)
add_footer(s, 11)

# 12
s = new_slide()
add_header(s, "Junior / результат", "Что у тебя останется после курса?",
           "Не только новые знания — а проекты, которые можно показать друзьям и семье.")
add_card(s, 0.8, 2.55, 3.7, 2.6, "СВОЙ ПЕРСОНАЖ",
        "С идеей, характером, внешностью и собственной историей.", CYAN)
add_card(s, 4.82, 2.55, 3.7, 2.6, "МИНИ-МУЛЬТФИЛЬМ",
        "Короткая история, созданная с помощью ИИ-инструментов.", PURPLE)
add_card(s, 8.84, 2.55, 3.7, 2.6, "ПРОТОТИП ИЛИ САЙТ",
        "Первый игровой проект, страница или простой ИИ-помощник.", PINK)
add_text(s, "ТВОИ ИДЕИ СТАНОВЯТСЯ НАСТОЯЩИМИ ПРОЕКТАМИ",
         0.9, 5.8, 11.5, 0.5, 18, LIME, True, align=PP_ALIGN.CENTER)
add_footer(s, 12)

# 13
s = new_slide()
add_header(s, "Junior / пример проекта", "Миссия: создать игру про свой мир",
           "Каждый участник выбирает собственную тему и постепенно собирает проект.")
add_bullet_list(s, [
    "Придумать мир и главного героя",
    "Создать визуальный стиль и игровые объекты",
    "Определить цель, правила и препятствия",
    "Собрать простой игровой прототип",
    "Показать игру другим участникам и улучшить её"
], 1.0, 2.55, 10.8, CYAN, 17, 0.65)
add_shape(s, 10.6, 2.7, 1.4, 1.4, PURPLE, True, 10)
add_text(s, "★", 10.72, 2.76, 1.15, 1.1, 48, WHITE, True,
         align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)
add_footer(s, 13)

# 14
s = new_slide()
add_pill(s, "ТРАЕКТОРИЯ № 2", 0.8, 0.8, 1.85, PURPLE)
add_text(s, "AI CREATOR", 0.8, 1.75, 8.0, 0.85, 45, WHITE, True)
add_text(s, "PRO", 0.8, 2.65, 8.0, 1.1, 65, PURPLE, True)
add_text(s, "Для будущих разработчиков,\nдизайнеров и изобретателей\nот 12 до 17 лет",
         0.85, 4.05, 7.0, 1.35, 22, MUTED)
add_shape(s, 9.0, 1.65, 2.1, 2.1, CYAN, True, 15)
add_shape(s, 9.55, 2.2, 1.0, 1.0, PINK, True)
add_text(s, "</>", 9.5, 2.38, 1.1, 0.5, 26, BG, True,
         align=PP_ALIGN.CENTER)
add_text(s, "ОТ ИДЕИ — К РАБОЧЕМУ ПРОТОТИПУ",
         0.85, 5.8, 8.5, 0.45, 16, LIME, True)
add_footer(s, 14)

# 15
s = new_slide()
add_header(s, "Pro / программа", "Создаём продукты с помощью ИИ",
           "12 занятий для подростков 12–17 лет. Больше самостоятельности и технических задач.")
pro_a = [
    ("01", "Как устроен ИИ", "Возможности, ограничения и первое мини-приложение", CYAN),
    ("02", "Генеративный дизайн", "Изображения, стили и визуальная концепция", PURPLE),
    ("03", "ИИ-видео", "Сценарий, кадры и короткий видеопроект", PINK),
    ("04", "Геймдизайн", "Механики, аудитория и логика игры", LIME),
    ("05", "Игровой прототип", "Создаём и тестируем первую версию игры", YELLOW),
    ("06", "Компьютерное зрение", "Эксперименты с распознаванием объектов и жестов", CYAN),
]
for i, (n, t, b, c) in enumerate(pro_a):
    col, row = i % 3, i // 3
    add_card(s, 0.7 + col * 4.05, 2.45 + row * 1.8, 3.8, 1.55, t, b, c, n)
add_footer(s, 15)

# 16
s = new_slide()
add_header(s, "Pro / программа", "От инструментов — к собственному MVP",
           "Участники учатся соединять технологии и решать реальные задачи.")
pro_b = [
    ("07", "Чат-бот", "Проектируем диалог и создаём ИИ-помощника", CYAN),
    ("08", "Сайт проекта", "Собираем интерфейс и структуру веб-страницы", PURPLE),
    ("09", "Интеграции", "Знакомимся с API и подключением внешних сервисов", PINK),
    ("10", "Идея стартапа", "Находим проблему и формулируем решение", LIME),
    ("11", "Собираем MVP", "Делаем минимальную рабочую версию продукта", YELLOW),
    ("12", "Demo Day", "Презентуем продукт и получаем обратную связь", CYAN),
]
for i, (n, t, b, c) in enumerate(pro_b):
    col, row = i % 3, i // 3
    add_card(s, 0.7 + col * 4.05, 2.45 + row * 1.8, 3.8, 1.55, t, b, c, n)
add_footer(s, 16)

# 17
s = new_slide()
add_header(s, "Pro / результат", "Твой первый цифровой продукт",
           "В конце курса у тебя будет не просто набор упражнений, а собственная работа.")
add_card(s, 0.8, 2.55, 3.7, 2.65, "РАБОЧИЙ ПРОТОТИП",
        "Игра, интерактивный проект или веб-приложение с понятной задачей.", CYAN)
add_card(s, 4.82, 2.55, 3.7, 2.65, "ИИ-ФУНКЦИЯ",
        "Чат-бот, генеративный инструмент или эксперимент с компьютерным зрением.", PURPLE)
add_card(s, 8.84, 2.55, 3.7, 2.65, "ПРЕЗЕНТАЦИЯ",
        "Умение объяснить идею, показать результат и рассказать о следующих шагах.", PINK)
add_text(s, "ПРОЕКТ, КОТОРЫЙ МОЖНО ДОБАВИТЬ В ПОРТФОЛИО",
         0.9, 5.85, 11.5, 0.45, 17, LIME, True, align=PP_ALIGN.CENTER)
add_footer(s, 17)

# 18
s = new_slide()
add_header(s, "Интенсив на каникулах", "Пять дней — одна большая творческая лаборатория",
           "Формат для тех, кто хочет погрузиться в тему за одну неделю.")
days = [
    ("ДЕНЬ 1", "Идея и концепция", CYAN),
    ("ДЕНЬ 2", "Дизайн и контент", PURPLE),
    ("ДЕНЬ 3", "Сборка проекта", PINK),
    ("ДЕНЬ 4", "Тестирование", LIME),
    ("ДЕНЬ 5", "Финальный показ", YELLOW),
]
for i, (t, b, c) in enumerate(days):
    x = 0.55 + i * 2.58
    add_card(s, x, 2.8, 2.28, 2.35, t, b, c)
add_text(s, "3 ЧАСА В ДЕНЬ  •  5 ДНЕЙ  •  МНОГО ПРАКТИКИ",
         1.0, 5.75, 11.2, 0.5, 19, CYAN, True, align=PP_ALIGN.CENTER)
add_footer(s, 18)

# 19
s = new_slide()
add_header(s, "Умный создатель", "Использовать ИИ — значит думать своей головой",
           "Мы учимся не только создавать, но и проверять результат.")
add_card(s, 0.8, 2.55, 3.7, 2.55, "ПРОВЕРЯЙ",
        "ИИ может ошибаться. Сравнивай факты и не принимай каждый ответ на веру.", CYAN)
add_card(s, 4.82, 2.55, 3.7, 2.55, "УВАЖАЙ",
        "Не выдавай чужую работу за свою. Учитывай авторство и правила сервисов.", PURPLE)
add_card(s, 8.84, 2.55, 3.7, 2.55, "БЕРЕГИ ДАННЫЕ",
        "Не отправляй в ИИ личные данные, пароли и чужие фотографии без разрешения.", PINK)
add_text(s, "ТЕХНОЛОГИИ СТАНОВЯТСЯ СИЛЬНЕЕ, КОГДА МЫ ИСПОЛЬЗУЕМ ИХ ОТВЕТСТВЕННО",
         0.85, 5.75, 11.7, 0.55, 14, LIME, True, align=PP_ALIGN.CENTER)
add_footer(s, 19)

# 20
s = new_slide()
add_pill(s, "ТВОЯ ИДЕЯ ЖДЁТ", 0.8, 0.8, 1.75, LIME)
add_text(s, "НЕ ПРОСТО\nИСПОЛЬЗУЙ ИИ.", 0.8, 1.55, 7.5, 1.8, 38, WHITE, True)
add_text(s, "СОЗДАВАЙ С НИМ.", 0.8, 3.55, 8.5, 1.0, 43, CYAN, True)
add_text(s, "Выбери свою траекторию:\nJUNIOR  •  7–11 лет\nPRO  •  12–17 лет",
         0.85, 5.0, 6.0, 1.0, 18, MUTED)
add_shape(s, 9.0, 1.65, 2.25, 2.25, PURPLE, True, 12)
add_shape(s, 9.55, 2.2, 1.15, 1.15, CYAN, True, 5)
add_text(s, "✦", 9.62, 2.2, 1.0, 1.0, 48, BG, True,
         align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)
add_text(s, "AI CREATOR", 8.35, 4.55, 3.7, 0.55, 24, WHITE, True,
         align=PP_ALIGN.CENTER)
add_text(s, "ТВОЙ ПРОЕКТ НАЧИНАЕТСЯ С ИДЕИ",
         7.75, 5.25, 4.9, 0.5, 13, LIME, True, align=PP_ALIGN.CENTER)
add_footer(s, 20)

# Сохраняем файл рядом со скриптом
filename = "AI_CREATOR_Презентация.pptx"
prs.save(filename)
print(f"Готово! Создан файл: {filename}")
print(f"Количество слайдов: {len(prs.slides)}")