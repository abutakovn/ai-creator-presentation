from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR, MSO_AUTO_SIZE
from io import BytesIO

prs = Presentation()
prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)

C = {
    "bg":"FCE5E5", "panel":"FFFFFF", "panel2":"A7D8EA",
    "white":"101014", "muted":"394454", "cyan":"8FD0E8",
    "violet":"8B78CF", "pink":"EFA0B2", "lime":"55B7A8",
    "gold":"F5D34F", "line":"E9BFC4"
}
def rgb(v): return RGBColor.from_string(v)
def shape(s,x,y,w,h,color,kind=MSO_SHAPE.ROUNDED_RECTANGLE,trans=0):
    a=s.shapes.add_shape(kind, Inches(x), Inches(y), Inches(w), Inches(h))
    a.fill.solid(); a.fill.fore_color.rgb=rgb(color); a.fill.transparency=trans
    a.line.fill.background()
    return a
def txt(s,t,x,y,w,h,size=18,color=None,bold=False,align=PP_ALIGN.LEFT,
        valign=MSO_ANCHOR.TOP,font="Arial"):
    b=s.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    f=b.text_frame; f.clear(); f.word_wrap=True
    f.margin_left=Inches(.04); f.margin_right=Inches(.04)
    f.margin_top=Inches(.025); f.margin_bottom=Inches(.02)
    f.vertical_anchor=valign; f.auto_size=MSO_AUTO_SIZE.TEXT_TO_FIT_SHAPE
    p=f.paragraphs[0]; p.alignment=align
    p.space_after=Pt(0)
    r=p.add_run(); r.text=t; r.font.name=font; r.font.size=Pt(size)
    r.font.bold=bold; r.font.color.rgb=rgb(color or C["white"])
    return b
def pill(s,t,x,y,w,color=None):
    color=color or C["cyan"]
    shape(s,x,y,w,.32,color)
    txt(s,t.upper(),x+.07,y+.025,w-.14,.25,10,"FFFFFF",True,PP_ALIGN.CENTER,MSO_ANCHOR.MIDDLE)
def base(kicker=None,title=None,sub=None,accent=None):
    s=prs.slides.add_slide(prs.slide_layouts[6])
    s.background.fill.solid(); s.background.fill.fore_color.rgb=rgb(C["bg"])
    # clean light layout with strong contrast
    shape(s,.45,.42,.12,.12,C["cyan"],MSO_SHAPE.OVAL)
    shape(s,.63,.42,.12,.12,C["violet"],MSO_SHAPE.OVAL)
    shape(s,.81,.42,.12,.12,C["pink"],MSO_SHAPE.OVAL)
    shape(s,12.35,.48,.38,.025,C["line"],MSO_SHAPE.RECTANGLE)
    if kicker: pill(s,kicker,.68,.66,min(3.0,max(1.35,len(kicker)*.105)),accent)
    if title: txt(s,title,.68,1.13,11.9,.88,36,C["white"],True)
    if sub: txt(s,sub,.71,2.03,11.65,.62,18,C["muted"],True)
    return s
def footer(s,n):
    txt(s,"AI CREATOR   /   ЛАБОРАТОРИЯ СОЗДАТЕЛЕЙ",.68,7.10,8,.22,9,C["muted"],True)
    txt(s,f"{n:02d}",12.2,7.04,.45,.24,11,C["cyan"],True,PP_ALIGN.RIGHT)
def card(s,x,y,w,h,title,body,accent=None,tag=None):
    accent=accent or C["cyan"]
    shape(s,x,y,w,h,C["panel"])
    shape(s,x,y,.065,h,accent)
    yy=y+.23
    if tag:
        pill(s,tag,x+.22,yy,min(.75,max(.48,len(tag)*.09)),accent); yy+=.48
    txt(s,title,x+.23,yy,w-.43,.50,18,C["white"],True)
    txt(s,body,x+.24,yy+.53,w-.46,h-(yy-y)-.60,14,C["muted"],True)
def center(s,t,x,y,w,h,size,color,bold=True):
    txt(s,t,x,y,w,h,size,color,bold,PP_ALIGN.CENTER,MSO_ANCHOR.MIDDLE)
def visual_card(s,x,y,w,h,title,body,accent,mark):
    shape(s,x,y,w,h,C["panel"])
    shape(s,x,y,.075,h,accent)
    shape(s,x+.22,y+.28,.88,.88,accent,MSO_SHAPE.OVAL)
    center(s,mark,x+.25,y+.31,.82,.82,12,"101014")
    txt(s,title,x+1.28,y+.24,w-1.48,.46,15,C["white"],True)
    txt(s,body,x+1.28,y+.76,w-1.48,h-.90,12,C["muted"],True)
def svg_picture(s, svg, x, y, w, h):
    s.shapes.add_picture(BytesIO(svg.encode("utf-8")), Inches(x), Inches(y), Inches(w), Inches(h))

def illustration_svg(kind, accent):
    common = '<svg xmlns="http://www.w3.org/2000/svg" width="640" height="420" viewBox="0 0 640 420"><rect width="640" height="420" rx="34" fill="#FFFFFF"/><circle cx="530" cy="78" r="48" fill="#F5D34F" opacity=".8"/>'
    end = '</svg>'
    art = {
      "game": '<rect x="80" y="80" width="480" height="270" rx="28" fill="#EAF7FC"/><path d="M80 270 Q180 190 270 270 T560 250 V350 H80Z" fill="#8FD0E8"/><rect x="230" y="130" width="170" height="145" rx="28" fill="#8B78CF"/><circle cx="278" cy="185" r="15" fill="white"/><circle cx="352" cy="185" r="15" fill="white"/><path d="M285 230 Q315 255 345 230" stroke="white" stroke-width="12" fill="none" stroke-linecap="round"/><path d="M130 120 l18 0 m-9 -9 l0 18" stroke="#EFA0B2" stroke-width="10" stroke-linecap="round"/>',
      "film": '<rect x="80" y="70" width="480" height="280" rx="28" fill="#FFF4F7"/><rect x="125" y="110" width="390" height="220" rx="18" fill="#EFA0B2"/><path d="M125 270 Q220 170 300 250 T515 230 V330 H125Z" fill="#8FD0E8"/><circle cx="300" cy="185" r="42" fill="#F5D34F"/><path d="M290 165 L325 185 L290 205Z" fill="#101014"/><rect x="155" y="125" width="22" height="22" rx="5" fill="white"/><rect x="188" y="125" width="22" height="22" rx="5" fill="white"/>',
      "web": '<rect x="85" y="65" width="470" height="290" rx="26" fill="#EAF7FC"/><rect x="85" y="65" width="470" height="55" rx="26" fill="#8FD0E8"/><circle cx="120" cy="92" r="9" fill="#EFA0B2"/><circle cx="150" cy="92" r="9" fill="#F5D34F"/><circle cx="180" cy="92" r="9" fill="#55B7A8"/><rect x="125" y="155" width="175" height="155" rx="18" fill="#8B78CF"/><rect x="330" y="160" width="170" height="24" rx="12" fill="#EFA0B2"/><rect x="330" y="205" width="140" height="17" rx="8" fill="#8FD0E8"/><rect x="330" y="240" width="155" height="17" rx="8" fill="#8FD0E8"/><rect x="330" y="280" width="105" height="28" rx="14" fill="#55B7A8"/>',
      "bot": '<rect x="90" y="75" width="460" height="270" rx="28" fill="#F2EEFF"/><rect x="205" y="115" width="230" height="190" rx="42" fill="#8B78CF"/><circle cx="270" cy="190" r="18" fill="white"/><circle cx="370" cy="190" r="18" fill="white"/><path d="M275 245 Q320 280 365 245" stroke="white" stroke-width="12" fill="none" stroke-linecap="round"/><path d="M320 115 V82" stroke="#101014" stroke-width="10"/><circle cx="320" cy="72" r="16" fill="#F5D34F"/><rect x="105" y="140" width="90" height="54" rx="18" fill="#8FD0E8"/><rect x="440" y="230" width="90" height="54" rx="18" fill="#EFA0B2"/>',
      "cv": '<rect x="80" y="70" width="480" height="280" rx="28" fill="#EAF7FC"/><rect x="155" y="110" width="330" height="210" rx="22" fill="#8FD0E8"/><circle cx="320" cy="205" r="65" fill="#F5D34F"/><circle cx="295" cy="190" r="10" fill="#101014"/><circle cx="345" cy="190" r="10" fill="#101014"/><path d="M290 230 Q320 255 350 230" stroke="#101014" stroke-width="8" fill="none" stroke-linecap="round"/><path d="M135 95 h70 v45 h-70 M435 95 h70 v45 h-70 M135 285 h70 v45 h-70 M435 285 h70 v45 h-70" stroke="#EFA0B2" stroke-width="9" fill="none"/>',
      "art": '<rect x="80" y="70" width="480" height="280" rx="28" fill="#FFF8E2"/><circle cx="250" cy="205" r="95" fill="#EFA0B2"/><circle cx="390" cy="190" r="78" fill="#8FD0E8"/><path d="M150 300 Q280 210 470 300" stroke="#8B78CF" stroke-width="28" fill="none" stroke-linecap="round"/><path d="M200 115 l20 -35 l20 35Z" fill="#F5D34F"/><circle cx="450" cy="110" r="22" fill="#55B7A8"/>'
    }
    return common + art[kind] + end

def illustration_card(s, x, y, w, h, title, body, accent, kind):
    # Native PowerPoint vector illustration: no SVG converter or extra packages required.
    shape(s,x,y,w,h,C["panel"])
    art_x, art_y = x+.12, y+.12
    art_w, art_h = w-.24, h*.57
    bg = {"game":"EAF7FC","film":"FFF4F7","web":"EAF7FC",
          "bot":"F2EEFF","cv":"EAF7FC","art":"FFF8E2"}.get(kind,"EAF7FC")
    shape(s,art_x,art_y,art_w,art_h,bg)
    cx, cy = art_x+art_w/2, art_y+art_h/2
    unit = min(art_w,art_h)
    if kind == "game":
        shape(s,cx-unit*.34,cy-unit*.19,unit*.68,unit*.38,accent)
        shape(s,cx-unit*.25,cy-unit*.08,unit*.12,unit*.12,"FFFFFF",MSO_SHAPE.OVAL)
        shape(s,cx+unit*.13,cy-unit*.08,unit*.12,unit*.12,"FFFFFF",MSO_SHAPE.OVAL)
        shape(s,cx-unit*.05,cy+unit*.03,unit*.10,unit*.10,C["gold"],MSO_SHAPE.OVAL)
    elif kind == "film":
        shape(s,cx-unit*.36,cy-unit*.27,unit*.72,unit*.54,C["pink"])
        shape(s,cx-unit*.25,cy-unit*.18,unit*.50,unit*.36,"FFFFFF")
        shape(s,cx-unit*.06,cy-unit*.10,unit*.20,unit*.20,C["gold"],MSO_SHAPE.ISOSCELES_TRIANGLE)
    elif kind == "web":
        shape(s,cx-unit*.38,cy-unit*.27,unit*.76,unit*.54,"FFFFFF")
        shape(s,cx-unit*.38,cy-unit*.27,unit*.76,unit*.14,accent)
        for j,col in enumerate([C["pink"],C["gold"],C["lime"]]):
            shape(s,cx-unit*.31+j*unit*.10,cy-unit*.23,unit*.055,unit*.055,col,MSO_SHAPE.OVAL)
        shape(s,cx-unit*.27,cy-unit*.04,unit*.23,unit*.24,C["violet"])
        shape(s,cx+unit*.03,cy-unit*.02,unit*.25,unit*.06,C["pink"])
        shape(s,cx+unit*.03,cy+unit*.08,unit*.22,unit*.05,C["cyan"])
    elif kind == "bot":
        shape(s,cx-unit*.25,cy-unit*.28,unit*.50,unit*.55,accent)
        shape(s,cx-unit*.15,cy-unit*.12,unit*.09,unit*.09,"FFFFFF",MSO_SHAPE.OVAL)
        shape(s,cx+unit*.06,cy-unit*.12,unit*.09,unit*.09,"FFFFFF",MSO_SHAPE.OVAL)
        shape(s,cx-unit*.09,cy+unit*.12,unit*.18,unit*.045,C["gold"],MSO_SHAPE.ROUNDED_RECTANGLE)
        shape(s,cx-unit*.025,cy-unit*.39,unit*.05,unit*.12,C["muted"])
        shape(s,cx-unit*.08,cy-unit*.45,unit*.16,unit*.10,C["gold"],MSO_SHAPE.OVAL)
    elif kind == "cv":
        shape(s,cx-unit*.34,cy-unit*.27,unit*.68,unit*.54,C["cyan"])
        shape(s,cx-unit*.18,cy-unit*.19,unit*.36,unit*.36,C["gold"],MSO_SHAPE.OVAL)
        shape(s,cx-unit*.12,cy-unit*.09,unit*.055,unit*.055,C["white"],MSO_SHAPE.OVAL)
        shape(s,cx+unit*.07,cy-unit*.09,unit*.055,unit*.055,C["white"],MSO_SHAPE.OVAL)
        shape(s,cx-unit*.09,cy+unit*.08,unit*.18,unit*.035,C["violet"])
    else:
        shape(s,cx-unit*.28,cy-unit*.24,unit*.40,unit*.40,C["pink"],MSO_SHAPE.OVAL)
        shape(s,cx-unit*.02,cy-unit*.19,unit*.36,unit*.36,C["cyan"],MSO_SHAPE.OVAL)
        shape(s,cx-unit*.16,cy+unit*.10,unit*.38,unit*.12,C["violet"],MSO_SHAPE.ROUNDED_RECTANGLE)
        shape(s,cx+unit*.20,cy-unit*.28,unit*.13,unit*.13,C["gold"],MSO_SHAPE.OVAL)
    shape(s,x+.12,y+h*.72,.07,.52,accent)
    txt(s,title,x+.30,y+h*.70,w-.52,.35,15,C["white"],True)
    txt(s,body,x+.30,y+h*.82,w-.52,h*.16,11,C["muted"],True)

def roadmap_cards(s, items):
    # A winding route: three stops forward, turn, then three stops back.
    top_y, bottom_y = 2.72, 4.78
    xs = [.72, 4.76, 8.80]
    # Road is drawn first, so the project stops sit on top of it.
    road = "D4B6BE"
    shape(s,.98,4.43,10.95,.13,road,MSO_SHAPE.ROUNDED_RECTANGLE)
    shape(s,11.80,3.30,.13,1.25,road,MSO_SHAPE.ROUNDED_RECTANGLE)
    shape(s,.98,6.48,10.95,.13,road,MSO_SHAPE.ROUNDED_RECTANGLE)
    for xx in [2.60,6.64,10.68]:
        shape(s,xx,4.34,.15,.30,"FFFFFF",MSO_SHAPE.OVAL)
        shape(s,xx,6.39,.15,.30,"FFFFFF",MSO_SHAPE.OVAL)
    # Small colored stop markers make the route readable even on a projector.
    for i,(n,t,b,col) in enumerate(items):
        row = 0 if i < 3 else 1
        col_idx = i if i < 3 else 5-i
        x = xs[col_idx]
        y = top_y if row == 0 else bottom_y
        shape(s,x,y,3.8,1.48,C["panel"])
        shape(s,x,y,.07,1.48,col)
        shape(s,x+.20,y+.20,.48,.48,col,MSO_SHAPE.OVAL)
        center(s,n,x+.20,y+.20,.48,.48,12,"101014")
        txt(s,t,x+.82,y+.18,2.75,.42,15,C["white"],True)
        txt(s,b,x+.24,y+.72,3.28,.56,12,C["muted"],True)

def dots(s,x,y,colors):
    for i,c in enumerate(colors): shape(s,x+i*.25,y,.12,.12,c)

# 1 — cover
s=base()
pill(s,"ПРАКТИЧЕСКАЯ ЛАБОРАТОРИЯ",.78,.82,2.72,C["cyan"])
txt(s,"AI",.78,1.48,3.0,1.15,82,C["cyan"],True)
txt(s,"CREATOR",.78,2.55,6.5,1.0,62,C["white"],True)
txt(s,"ЛАБОРАТОРИЯ СОЗДАТЕЛЕЙ",.84,3.83,6.6,.48,22,C["violet"],True)
txt(s,"Не просто пользоваться ИИ.\nСоздавать с его помощью собственные проекты.",.86,4.55,6.1,.9,18,C["muted"])
# friendly vector robot illustration
shape(s,8.15,1.45,3.65,3.65,C["panel2"])
shape(s,9.02,2.05,1.95,1.55,C["cyan"])
shape(s,9.20,2.30,.34,.34,"FFFFFF",MSO_SHAPE.OVAL)
shape(s,10.45,2.30,.34,.34,"FFFFFF",MSO_SHAPE.OVAL)
shape(s,9.78,1.73,.18,.40,C["pink"])
shape(s,9.65,1.60,.45,.22,C["gold"],MSO_SHAPE.OVAL)
shape(s,9.45,3.55,1.10,.78,C["pink"])
shape(s,8.72,3.63,.65,.20,C["gold"])
shape(s,10.65,3.63,.65,.20,C["gold"])
shape(s,9.83,4.28,.28,.40,C["violet"])
shape(s,9.20,4.62,1.55,.18,C["violet"])
center(s,"ТВОЯ ИДЕЯ  →  ТВОЙ ПРОЕКТ",7.55,5.35,4.9,.42,17,C["lime"])
dots(s,9.05,6.05,[C["cyan"],C["violet"],C["pink"],C["lime"]]); footer(s,1)

# 2
s=base("ПРЕДСТАВЬ","А что, если ты сможешь создавать целые миры?","Не только смотреть на чужие проекты — а самому стать автором.")
illustration_card(s,.72,2.62,3.82,3.05,"СВОЯ ИГРА","Мир, персонажи и правила.",C["cyan"],"game")
illustration_card(s,4.76,2.62,3.82,3.05,"СВОЙ МУЛЬТФИЛЬМ","Герои, сюжет и кадры.",C["violet"],"film")
illustration_card(s,8.8,2.62,3.82,3.05,"СВОЙ САЙТ","Страница проекта или портфолио.",C["pink"],"web")
center(s,"ТВОЁ ВООБРАЖЕНИЕ — ГЛАВНЫЙ ИНСТРУМЕНТ",1.1,5.75,11.1,.45,19,C["lime"]); footer(s,2)

# 3
s=base("ГЛАВНАЯ МЫСЛЬ","ИИ — это инструмент. Автор — ты.","ИИ помогает быстрее исследовать идеи. Решения и ответственность остаются за человеком.")
card(s,.72,2.7,3.82,2.55,"ТЫ ПРИДУМЫВАЕШЬ","Выбираешь идею, задаёшь цель и определяешь, каким будет результат.",C["cyan"])
card(s,4.76,2.7,3.82,2.55,"ИИ ПОМОГАЕТ","Предлагает варианты, объясняет сложное и ускоряет отдельные задачи.",C["violet"])
card(s,8.8,2.7,3.82,2.55,"ТЫ УЛУЧШАЕШЬ","Проверяешь результат, выбираешь лучшее и делаешь проект своим.",C["lime"])
center(s,"Не копировать ответы ИИ, а учиться им управлять.",1.0,5.72,11.3,.45,18,C["pink"]); footer(s,3)

# 4
s=base("МИНИ-ЧЕЛЛЕНДЖ","Придумай игру за 60 секунд","Представь, что создаёшь игру, в которую захотят играть друзья.")
card(s,.72,2.62,3.82,2.62,"01 / МИР","Космос, школа магии, джунгли или город будущего?",C["cyan"])
card(s,4.76,2.62,3.82,2.62,"02 / ГЕРОЙ","Робот, исследователь, кот или супергерой?",C["violet"])
card(s,8.8,2.62,3.82,2.62,"03 / ЗАДАЧА","Спасти мир, разгадать тайну или пройти лабиринт?",C["pink"])
center(s,"Теперь представь: ИИ поможет превратить идею в проект!",.9,5.75,11.5,.45,17,C["lime"]); footer(s,4)

# 5
s=base("ЧТО БУДЕМ СОЗДАВАТЬ","Шесть направлений — десятки идей","Ты попробуешь себя в роли дизайнера, режиссёра, разработчика и изобретателя.")
items=[
("ИГРЫ","Персонажи, правила, уровни",C["cyan"]),
("МУЛЬТФИЛЬМЫ","Сюжеты, кадры, короткое видео",C["violet"]),
("САЙТЫ","Страницы, портфолио, проекты",C["pink"]),
("ИИ-АССИСТЕНТЫ","Чат-боты и полезные помощники",C["lime"]),
("КОМПЬЮТЕРНОЕ ЗРЕНИЕ","Эксперименты с объектами и жестами",C["gold"]),
("КРЕАТИВ","Изображения и презентации",C["cyan"])]
marks=["GAME","FILM","WEB","BOT","CV","ART"]
kinds=["game","film","web","bot","cv","art"]
for i,(a,b,c) in enumerate(items):
    illustration_card(s,.72+(i%3)*4.04,2.72+(i//3)*2.02,3.8,1.82,a,b,c,kinds[i])
footer(s,5)

# 6
s=base("ФОРМАТ","Это не лекции на полтора часа","Главное — практика. На каждом занятии ты создаёшь и улучшаешь что-то своё.")
visual_card(s,.82,2.72,3.7,2.42,"ПОНЯТЬ","Идея и короткое объяснение.",C["violet"],"20%")
visual_card(s,4.82,2.72,3.7,2.42,"СОЗДАВАТЬ","Практика и работа над проектом.",C["cyan"],"60%")
visual_card(s,8.82,2.72,3.7,2.42,"ПОКАЗАТЬ","Демо и обратная связь.",C["lime"],"20%")
center(s,"Каждое занятие — маленький шаг к большому проекту.",1,5.65,11.2,.45,17,C["pink"]); footer(s,6)

# 7
s=base("ВЫБИРАЙ ФОРМАТ","Два способа погрузиться в мир ИИ","Одна цель — научиться создавать. Разный темп и расписание.")
card(s,.82,2.62,5.55,2.75,"БОЛЬШОЙ КУРС","3 месяца\n12 занятий — раз в неделю\n90 минут каждое занятие\n\nВремя спокойно разобраться и развить проект.",C["cyan"],"12 НЕДЕЛЬ")
card(s,6.92,2.62,5.55,2.75,"ИНТЕНСИВ НА КАНИКУЛАХ","5 дней подряд\n3 часа в день\n\nМного практики и быстрый темп — от идеи к итоговому показу.",C["violet"],"5 ДНЕЙ")
center(s,"Выбирай формат, который подходит тебе.",1,5.8,11.2,.4,16,C["lime"]); footer(s,7)

# 8
s=base("КАК ПРОХОДИТ ЗАНЯТИЕ","90 минут — от идеи до результата","Понятная структура помогает не теряться и видеть свой прогресс.")
steps=[("10 МИН","Старт и идея",C["cyan"]),("15 МИН","Новый инструмент",C["violet"]),("50 МИН","Создание проекта",C["pink"]),("15 МИН","Демо и улучшения",C["lime"])]
for i,(a,b,c) in enumerate(steps):
    x=.78+i*3.12; card(s,x,2.85,2.78,2.12,a,b,c)
    if i<3: center(s,"→",x+2.78,3.58,.32,.4,22,C["muted"])
center(s,"Предварительный опыт программирования не обязателен.",1,5.7,11.2,.45,17,C["gold"]); footer(s,8)

# 9 Junior divider
s=base()
pill(s,"ТРАЕКТОРИЯ 01",.82,.82,1.7,C["cyan"])
txt(s,"AI CREATOR",.82,1.72,7,.65,37,C["white"],True)
txt(s,"JUNIOR",.82,2.48,7,1.0,65,C["cyan"],True)
txt(s,"Для исследователей и создателей\n7–11 лет",.88,3.85,6.4,.9,23,C["muted"])
shape(s,9.05,1.65,2.15,2.15,C["violet"],trans=20); shape(s,9.58,2.18,1.1,1.1,C["lime"])
center(s,"★",9.6,2.2,1.05,1.0,38,C["bg"])
txt(s,"ПРИДУМЫВАЙ  •  ИССЛЕДУЙ  •  СОЗДАВАЙ",.88,5.6,8.7,.4,17,C["pink"],True); footer(s,9)

# 10 Junior roadmap 1
s=base("JUNIOR / ПРОГРАММА","От первой идеи — к своему цифровому миру","12 занятий для детей 7–11 лет. Больше творчества, экспериментов и понятных задач.")
jun=[
("01","Знакомство с ИИ","Что умеет ИИ и где мы встречаем его",C["cyan"]),
("02","Волшебные промпты","Как объяснить ИИ свою задумку",C["violet"]),
("03","Мир персонажей","Придумываем героя и его вселенную",C["pink"]),
("04","Оживляем героев","Создаём простую анимацию и сцены",C["lime"]),
("05","Свой мультфильм","Собираем короткую историю из кадров",C["gold"]),
("06","Дизайн игры","Мир, герой, цель и правила",C["cyan"])]
roadmap_cards(s,jun)
footer(s,10)

# 11 Junior roadmap 2
s=base("JUNIOR / ПРОГРАММА","От эксперимента — к собственному проекту","Во второй половине курса соединяем навыки и готовим итоговую работу.")
jun=[
("07","Игровая механика","Делаем простой прототип и тестируем",C["cyan"]),
("08","Компьютерное зрение","Исследуем распознавание предметов и жестов",C["violet"]),
("09","Мой первый сайт","Создаём страницу своего проекта",C["pink"]),
("10","ИИ-помощник","Проектируем сценарий простого чат-бота",C["lime"]),
("11","Большой проект","Дорабатываем игру, сайт или мультфильм",C["gold"]),
("12","Фестиваль проектов","Показываем результат и рассказываем о нём",C["cyan"])]
for i,(n,t,b,c) in enumerate(jun):
    card(s,.72+(i%3)*4.04,2.48+(i//3)*1.78,3.8,1.55,t,b,c,n)
footer(s,11)

# 12 Junior outcomes
s=base("JUNIOR / РЕЗУЛЬТАТ","Что останется после курса?","Результат зависит от выбранной идеи и темпа работы — главное, ребёнок проходит путь создания.")
card(s,.82,2.7,3.7,2.55,"СВОЙ ПЕРСОНАЖ","Идея, характер, визуальный образ и история героя.",C["cyan"])
card(s,4.82,2.7,3.7,2.55,"МИНИ-МУЛЬТФИЛЬМ","Короткая история, созданная с помощью ИИ-инструментов.",C["violet"])
card(s,8.82,2.7,3.7,2.55,"ПРОТОТИП ИЛИ САЙТ","Первая версия игры, веб-страницы или простого помощника.",C["pink"])
center(s,"Не шаблонный результат — а собственная идея ребёнка.",.9,5.7,11.5,.45,17,C["lime"]); footer(s,12)

# 13 Pro divider
s=base()
pill(s,"ТРАЕКТОРИЯ 02",.82,.82,1.7,C["violet"])
txt(s,"AI CREATOR",.82,1.72,7,.65,37,C["white"],True)
txt(s,"PRO",.82,2.48,7,1.0,65,C["violet"],True)
txt(s,"Для будущих разработчиков,\nдизайнеров и изобретателей\n12–17 лет",.88,3.78,6.8,1.15,22,C["muted"])
shape(s,9.05,1.65,2.15,2.15,C["cyan"],trans=20); shape(s,9.58,2.18,1.1,1.1,C["pink"])
center(s,"</>",9.58,2.36,1.1,.5,24,C["bg"])
txt(s,"ОТ ИДЕИ  →  К РАБОЧЕМУ ПРОТОТИПУ",.88,5.6,8.7,.4,17,C["lime"],True); footer(s,13)

# 14 Pro roadmap 1
s=base("PRO / ПРОГРАММА","Создаём продукты с помощью ИИ","12 занятий для подростков 12–17 лет. Больше самостоятельности и технических задач.")
pro=[
("01","Как устроен ИИ","Возможности, ограничения и первый эксперимент",C["cyan"]),
("02","Генеративный дизайн","Изображения, стили и визуальная концепция",C["violet"]),
("03","ИИ-видео","Сценарий, кадры и короткий видеопроект",C["pink"]),
("04","Геймдизайн","Механики, аудитория и логика игры",C["lime"]),
("05","Игровой прототип","Создаём и тестируем первую версию игры",C["gold"]),
("06","Компьютерное зрение","Эксперименты с объектами и жестами",C["cyan"])]
roadmap_cards(s,pro)
footer(s,14)

# 15 Pro roadmap 2
s=base("PRO / ПРОГРАММА","От инструментов — к собственному MVP","Учимся соединять технологии и решать задачи реальных пользователей.")
pro=[
("07","Чат-бот","Проектируем диалог и ИИ-помощника",C["cyan"]),
("08","Сайт проекта","Собираем интерфейс и структуру веб-страницы",C["violet"]),
("09","Интеграции","Знакомимся с API и внешними сервисами",C["pink"]),
("10","Идея стартапа","Находим проблему и формулируем решение",C["lime"]),
("11","Собираем MVP","Создаём минимальную версию продукта",C["gold"]),
("12","Demo Day","Презентуем результат и получаем обратную связь",C["cyan"])]
for i,(n,t,b,c) in enumerate(pro):
    card(s,.72+(i%3)*4.04,2.48+(i//3)*1.78,3.8,1.55,t,b,c,n)
footer(s,15)

# 16 Pro outcomes
s=base("PRO / РЕЗУЛЬТАТ","Первый цифровой продукт","Не обещаем готовый коммерческий сервис за 12 занятий: цель — пройти путь от идеи до демонстрируемого прототипа.")
card(s,.82,2.7,3.7,2.55,"ПРОТОТИП","Игра, интерактивный проект или веб-страница с понятной задачей.",C["cyan"])
card(s,4.82,2.7,3.7,2.55,"ИИ-ФУНКЦИЯ","Чат-бот, генеративный инструмент или эксперимент с компьютерным зрением.",C["violet"])
card(s,8.82,2.7,3.7,2.55,"ПРЕЗЕНТАЦИЯ","Умение объяснить идею, показать результат и рассказать о развитии.",C["pink"])
center(s,"Проект, который можно показать и развивать дальше.",.9,5.7,11.5,.45,17,C["lime"]); footer(s,16)

# 17 parent value / safety
s=base("РОДИТЕЛЯМ","Что ребёнок получает на курсе?","Не просто знакомство с модными сервисами, а опыт осмысленного создания.")
card(s,.72,2.48,3.82,1.75,"МЫШЛЕНИЕ","Формулировать задачу, задавать вопросы и проверять ответы.",C["cyan"])
card(s,4.76,2.48,3.82,1.75,"ТВОРЧЕСТВО","Развивать идею и превращать её в понятный результат.",C["violet"])
card(s,8.8,2.48,3.82,1.75,"ТЕХНОЛОГИИ","Понимать возможности ИИ, цифровых инструментов и прототипирования.",C["pink"])
card(s,.72,4.48,5.78,1.25,"ОТВЕТСТВЕННОСТЬ","Проверять факты, уважать авторство и не делиться личными данными.",C["lime"])
card(s,6.78,4.48,5.84,1.25,"ПОНЯТНЫЙ ИТОГ","Проект и презентация результата на финальном занятии.",C["gold"])
footer(s,17)

# 18 CTA
s=base()
pill(s,"ТВОЯ ИДЕЯ ЖДЁТ",.82,.82,1.75,C["lime"])
txt(s,"НЕ ПРОСТО\nИСПОЛЬЗУЙ ИИ.",.82,1.55,7.2,1.55,37,C["white"],True)
txt(s,"СОЗДАВАЙ С НИМ.",.82,3.28,8.1,.82,42,C["cyan"],True)
txt(s,"Выбери свою траекторию:\nJUNIOR  •  7–11 лет\nPRO  •  12–17 лет",.88,4.42,5.4,1.05,17,C["muted"])
shape(s,8.65,1.55,3.0,3.0,C["panel2"])
shape(s,9.15,2.05,2.0,2.0,C["violet"],trans=20)
shape(s,9.65,2.55,1.0,1.0,C["cyan"])
center(s,"✦",9.68,2.57,.95,.9,42,C["bg"])
txt(s,"ЗАПИСЬ И ПОДРОБНОСТИ",7.55,5.05,4.9,.35,15,C["lime"],True,PP_ALIGN.CENTER)
shape(s,7.7,5.52,1.45,.72,C["panel"])
shape(s,9.3,5.52,1.45,.72,C["panel"])
shape(s,10.9,5.52,1.0,.72,C["panel"])
center(s,"ТЕЛЕФОН",7.76,5.7,1.32,.22,8,C["muted"])
center(s,"МЕССЕНДЖЕР",9.34,5.7,1.37,.22,8,C["muted"])
center(s,"QR",10.95,5.7,.9,.22,10,C["muted"])
txt(s,"AI CREATOR",.88,6.35,3.4,.35,16,C["white"],True)
footer(s,18)

out="AI_CREATOR_Презентация_Пастельная_с_инфографикой.pptx"
prs.save(out)
print(f"Создан файл: {out}")
print(f"Слайдов: {len(prs.slides)}")
