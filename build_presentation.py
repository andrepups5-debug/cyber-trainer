# -*- coding: utf-8 -*-
"""Собирает презентацию «КиберДозор» (10 слайдов, 16:9) в стиле Netwatch.

Соблюдает регламент «Золотая дюжина» (Приложение, п.2):
- кегль не менее 20 пт;
- не более 3 цветов на слайде (фон / заголовки / текст);
- межстрочный интервал 1,5;
- шрифты без засечек, не более 2 вариантов;
- титул: автор + руководитель + тема + образовательная организация.
"""
from pathlib import Path

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

HERE = Path(__file__).resolve().parent
OUT = HERE / "КиберДозор_презентация.pptx"

# ── 3 цвета (регламент) ───────────────────────────────────
BG = RGBColor(0x07, 0x09, 0x0D)   # фон
HEAD = RGBColor(0xFF, 0x2E, 0x3F)  # заголовки / акцент
TXT = RGBColor(0xE4, 0xE8, 0xEE)   # текст

HEAD_F = "Consolas"   # заголовочный (без засечек, моно)
TXT_F = "Segoe UI"    # текстовый (без засечек)

SW, SH = 13.333, 7.5
LEFT = 0.6
CW = SW - 2 * LEFT

# ── данные титула (заполнить перед сдачей) ────────────────
AUTHOR = "Ураскина И.С."
SUPERVISOR = "[ФИО руководителя]"
SCHOOL = "[наименование образовательной организации]"


def add_rect(slide, x, y, w, h, fill=None, line=None, line_w=1.0, shape=MSO_SHAPE.RECTANGLE):
    sp = slide.shapes.add_shape(shape, Inches(x), Inches(y), Inches(w), Inches(h))
    sp.shadow.inherit = False
    if fill is None:
        sp.fill.background()
    else:
        sp.fill.solid()
        sp.fill.fore_color.rgb = fill
    if line is None:
        sp.line.fill.background()
    else:
        sp.line.color.rgb = line
        sp.line.width = Pt(line_w)
    sp.text_frame.word_wrap = True
    return sp


def add_text(slide, x, y, w, h, paras, anchor=MSO_ANCHOR.TOP):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    tf.margin_left = 0
    tf.margin_right = 0
    tf.margin_top = 0
    tf.margin_bottom = 0
    for i, pd in enumerate(paras):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = pd.get("align", PP_ALIGN.LEFT)
        p.line_spacing = 1.5
        if "space_after" in pd:
            p.space_after = Pt(pd["space_after"])
        if "space_before" in pd:
            p.space_before = Pt(pd["space_before"])
        for r in pd["runs"]:
            run = p.add_run()
            run.text = r["t"]
            f = run.font
            f.name = r.get("font", TXT_F)
            f.size = Pt(r.get("size", 20))
            f.bold = r.get("bold", False)
            f.color.rgb = r.get("color", TXT)
    return tb


def H(t, size=32):
    return {"t": t, "size": size, "bold": True, "color": HEAD, "font": HEAD_F}


def B(t, size=20, bold=False):
    return {"t": t, "size": size, "bold": bold, "color": TXT, "font": TXT_F}


def header(slide, kicker, title):
    add_text(slide, LEFT, 0.45, CW, 0.35, [{"runs": [H(kicker, 20)]}])
    add_text(slide, LEFT, 0.95, CW, 0.7, [{"runs": [H(title, 32)]}])
    add_rect(slide, LEFT, 1.82, 0.6, 0.05, fill=HEAD)


def bg(slide):
    add_rect(slide, 0, 0, SW, SH, fill=BG)


def blank(prs):
    return prs.slides.add_slide(prs.slide_layouts[6])


def screenshot(slide, name, x, y, h):
    aspect = 1520 / 2480
    w = h * aspect
    add_rect(slide, x - 0.1, y - 0.1, w + 0.2, h + 0.2, line=TXT, line_w=1.0)
    slide.shapes.add_picture(str(HERE / name), Inches(x), Inches(y), Inches(w), Inches(h))


prs = Presentation()
prs.slide_width = Inches(SW)
prs.slide_height = Inches(SH)

# ── 1. Титул ──────────────────────────────────────────────
s = blank(prs)
bg(s)
add_rect(s, 0, 0, SW, 0.14, fill=HEAD)
add_text(s, LEFT, 0.9, CW, 0.4,
         [{"runs": [H("КОНКУРС «ЗОЛОТАЯ ДЮЖИНА» 2026/2027 · СЕКЦИЯ «ИНФОРМАЦИОННЫЕ ТЕХНОЛОГИИ И БЕЗОПАСНОСТЬ»", 20)]}])
add_text(s, LEFT, 1.9, CW, 1.4, [{"runs": [H("КиберДозор", 60)]}])
add_text(s, LEFT, 3.05, CW, 0.6, [{"runs": [B("тренажёр кибергигиены", 24)]}])
add_rect(s, LEFT, 4.15, 2.4, 0.05, fill=HEAD)
add_text(s, LEFT, 4.6, CW, 1.8,
         [{"runs": [B("Автор: ", 20, True), B(AUTHOR, 20)], "space_after": 8},
          {"runs": [B("Руководитель: ", 20, True), B(SUPERVISOR, 20)], "space_after": 8},
          {"runs": [B("Образовательная организация: ", 20, True), B(SCHOOL, 20)]}])

# ── 2. Проблема ───────────────────────────────────────────
s = blank(prs)
bg(s)
header(s, "01 · ПРОБЛЕМА", "Люди — слабое звено")
cards = [
    ("95%", "утечек связаны с человеческим фактором"),
    ("qwerty123", "годами в топе самых популярных паролей"),
    ("3 приёма", "страх, срочность и «приз»"),
]
cw = (CW - 0.8) / 3
for i, (big, small) in enumerate(cards):
    x = LEFT + i * (cw + 0.4)
    add_rect(s, x, 2.3, cw, 2.5, line=TXT, line_w=1.0)
    add_rect(s, x, 2.3, cw, 0.07, fill=HEAD)
    add_text(s, x + 0.25, 2.65, cw - 0.5, 1.0, [{"runs": [H(big, 40)]}])
    add_text(s, x + 0.25, 3.75, cw - 0.5, 1.0, [{"runs": [B(small, 20)]}])
add_text(s, LEFT, 5.3, CW, 0.6,
         [{"runs": [B("Технологии защищают данные — обходят их через человека.", 20, True)]}])

# ── 3. Анализ ─────────────────────────────────────────────
s = blank(prs)
bg(s)
header(s, "02 · АНАЛИЗ", "Памятки не работают")
col = (CW - 0.5) / 2
add_rect(s, LEFT, 2.2, col, 3.4, line=TXT, line_w=1.0)
add_text(s, LEFT + 0.3, 2.45, col - 0.6, 0.5, [{"runs": [H("Что есть", 24)]}])
for j, a in enumerate(["Лекции и плакаты — пассивно", "Разовые тесты — без разбора «почему»", "Длинные курсы — не доходят до конца"]):
    add_text(s, LEFT + 0.3, 3.05 + j * 0.85, col - 0.6, 0.75, [{"runs": [B("—  " + a, 20)]}])
add_rect(s, LEFT + col + 0.5, 2.2, col, 3.4, line=HEAD, line_w=1.2)
add_text(s, LEFT + col + 0.8, 2.45, col - 0.6, 0.5, [{"runs": [H("Чего не хватает", 24)]}])
for j, a in enumerate(["Коротко — 7 минут", "Практика вместо чтения", "Мгновенный разбор ответа"]):
    add_text(s, LEFT + col + 0.8, 3.05 + j * 0.85, col - 0.6, 0.75, [{"runs": [B("+  " + a, 20)]}])

# ── 4. Идея ───────────────────────────────────────────────
s = blank(prs)
bg(s)
header(s, "03 · ИДЕЯ", "Цель — привычка безопасности")
add_text(s, LEFT, 2.3, 6.6, 1.0, [{"runs": [H("7 минут", 56)]}])
add_text(s, LEFT, 3.4, 6.6, 1.6,
         [{"runs": [B("15 ситуаций: выбираешь действие — сразу видишь разбор.", 20)], "space_after": 8},
          {"runs": [B("Для школьников и всех, кто в сети.", 20)]}])
screenshot(s, "preview_start.png", 8.95, 1.2, 5.1)

# ── 5. Архитектура ────────────────────────────────────────
s = blank(prs)
bg(s)
header(s, "04 · АРХИТЕКТУРА", "Один файл, ноль зависимостей")
steps = ["Старт", "Вопрос", "Разбор", "Результат"]
bw = (CW - 1.5) / 4
gap = 0.5
xx = LEFT
for i, name in enumerate(steps):
    add_rect(s, xx, 2.5, bw, 1.4, line=TXT, line_w=1.0)
    add_text(s, xx, 2.98, bw, 0.5, [{"align": PP_ALIGN.CENTER, "runs": [B(name, 20, True)]}])
    if i < len(steps) - 1:
        add_text(s, xx + bw, 2.98, gap, 0.5, [{"align": PP_ALIGN.CENTER, "runs": [H("→", 24)]}])
    xx += bw + gap
add_text(s, LEFT, 4.4, CW, 0.5,
         [{"runs": [B("Всё в одном index.html: HTML + CSS + JS · без сервера, интернета и регистрации.", 20, True)]}])
add_rect(s, LEFT, 5.1, CW, 1.1, line=TXT, line_w=1.0)
add_text(s, LEFT + 0.3, 5.4, CW - 0.6, 0.6,
         [{"runs": [B("Данные: 15 сценариев в массиве QUESTIONS; прогресс — в браузере.", 20)]}])

# ── 6. Демо ───────────────────────────────────────────────
s = blank(prs)
bg(s)
header(s, "05 · ДЕМО", "Каждый ответ — разбор")
add_text(s, LEFT, 2.3, 7.3, 3.4,
         [{"runs": [B("После выбора экран показывает:", 20, True)], "space_after": 10},
          {"runs": [B("·  верный ответ", 20)], "space_after": 6},
          {"runs": [B("·  ошибку", 20)], "space_after": 6},
          {"runs": [B("·  почему именно так", 20)], "space_after": 6},
          {"runs": [B("·  правило-памятку", 20)]}])
screenshot(s, "preview_question.png", 9.05, 1.1, 5.4)

# ── 7. Механика ───────────────────────────────────────────
s = blank(prs)
bg(s)
header(s, "06 · МЕХАНИКА", "Диагноз, а не оценка")
add_text(s, LEFT, 2.25, 7.0, 0.6, [{"runs": [B("1 балл за верный ответ → процент → шкала:", 20, True)]}])
rows = [("≥ 85%", "Сканер угроз"), ("≥ 60%", "Внимательный"), ("≥ 35%", "Новичок"), ("ниже", "В зоне риска")]
yy = 3.0
for num, name in rows:
    add_text(s, LEFT, yy, 1.7, 0.5, [{"runs": [H(num, 24)]}])
    add_text(s, LEFT + 1.9, yy, 4.6, 0.5, [{"runs": [B(name, 22, True)]}])
    yy += 0.72
add_text(s, LEFT, yy + 0.15, 7.0, 0.9,
         [{"runs": [B("Плюс разбор по темам и персональные советы.", 20)]}])
screenshot(s, "preview_result.png", 9.05, 1.1, 5.4)

# ── 8. Метрики ────────────────────────────────────────────
s = blank(prs)
bg(s)
header(s, "07 · МЕТРИКИ", "15 · 5 · 7")
metrics = [("15", "сценариев"), ("5", "тем"), ("7", "минут"), ("5", "тестировщиков")]
mw = (CW - 1.2) / 4
for i, (big, small) in enumerate(metrics):
    x = LEFT + i * (mw + 0.4)
    add_rect(s, x, 2.5, mw, 2.6, line=TXT, line_w=1.0)
    add_text(s, x, 3.0, mw, 1.0, [{"align": PP_ALIGN.CENTER, "runs": [H(big, 56)]}])
    add_text(s, x + 0.2, 4.2, mw - 0.4, 0.6, [{"align": PP_ALIGN.CENTER, "runs": [B(small, 20)]}])
add_text(s, LEFT, 5.6, CW, 0.6,
         [{"runs": [B("Один файл · без интернета · телефон и клавиатура", 20, True)]}])

# ── 9. Развитие ───────────────────────────────────────────
s = blank(prs)
bg(s)
header(s, "08 · РАЗВИТИЕ", "Класс, школа, статистика")
plan = [("Telegram-бот", "ежедневный кейс"), ("Статистика класса", "слабые темы группы"), ("База сценариев", "редактор для учителя")]
pw = (CW - 0.8) / 3
for i, (a, b) in enumerate(plan):
    x = LEFT + i * (pw + 0.4)
    add_rect(s, x, 2.4, pw, 2.5, line=TXT, line_w=1.0)
    add_text(s, x + 0.3, 2.7, pw - 0.6, 0.6, [{"runs": [H(str(i + 1), 28)]}])
    add_text(s, x + 0.3, 3.35, pw - 0.6, 1.3,
             [{"runs": [B(a, 20, True)], "space_after": 6},
              {"runs": [B(b, 20)]}])
add_text(s, LEFT, 5.4, CW, 0.6,
         [{"runs": [B("Сейчас — офлайн и намеренно просто: один файл, без персональных данных.", 20)]}])

# ── 10. Итог ──────────────────────────────────────────────
s = blank(prs)
bg(s)
add_rect(s, 0, SH - 0.14, SW, 0.14, fill=HEAD)
add_text(s, LEFT, 1.9, CW, 1.0, [{"runs": [H("Навык, который спасает", 44)]}])
add_text(s, LEFT, 3.0, CW, 1.0,
         [{"runs": [B("Короткая практика с мгновенным разбором — быстрый путь к привычке безопасности.", 22)]}])
add_rect(s, LEFT, 4.3, 2.4, 0.05, fill=HEAD)
add_text(s, LEFT, 4.75, CW, 0.9,
         [{"runs": [B(AUTHOR + "  ·  секция «Информационные технологии и безопасность»", 20, True)]}])

prs.save(OUT)
print("saved:", OUT)
