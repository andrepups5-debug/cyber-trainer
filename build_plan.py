# -*- coding: utf-8 -*-
"""Собирает методичку-план проекта «Тренажёр по кибергигиене» в DOCX без внешних библиотек."""
import sys
import zipfile
from xml.sax.saxutils import escape as esc

OUT = sys.argv[1] if len(sys.argv) > 1 else "plan.docx"

NAVY = "1F3864"
BLUE = "2F5597"
GREY = "5A5A5A"
RED = "B03A2E"

PAGE_W = 11906
MARGIN = 1134


def rpr(font="Calibri", size=21, bold=False, italic=False, color=None):
    p = ["<w:rPr>", f'<w:rFonts w:ascii="{font}" w:hAnsi="{font}" w:cs="{font}"/>']
    if bold:
        p.append("<w:b/><w:bCs/>")
    if italic:
        p.append("<w:i/><w:iCs/>")
    if color:
        p.append(f'<w:color w:val="{color}"/>')
    p.append(f'<w:sz w:val="{size}"/><w:szCs w:val="{size}"/>')
    p.append("</w:rPr>")
    return "".join(p)


def run(text, **kw):
    return f'<w:r>{rpr(**kw)}<w:t xml:space="preserve">{esc(text)}</w:t></w:r>'


def p(content, ppr=""):
    return f"<w:p>{ppr}{content}</w:p>"


def title(text, sub):
    ppr = '<w:pPr><w:jc w:val="center"/><w:spacing w:before="0" w:after="20"/></w:pPr>'
    ppr2 = ('<w:pPr><w:jc w:val="center"/><w:spacing w:before="0" w:after="120"/>'
            '<w:pBdr><w:bottom w:val="single" w:sz="6" w:space="10" w:color="8EA9DB"/></w:pBdr></w:pPr>')
    return (p(run(text, size=40, bold=True, color=NAVY), ppr)
            + p(run(sub, size=20, color=BLUE), ppr2))


def h1(text):
    return p(run(text, size=26, bold=True, color=NAVY),
             '<w:pPr><w:keepNext/><w:spacing w:before="300" w:after="110"/></w:pPr>')


def h2(text):
    return p(run(text, size=22, bold=True, color=BLUE),
             '<w:pPr><w:keepNext/><w:spacing w:before="180" w:after="70"/></w:pPr>')


def para(text, color=None, italic=False, size=21, after=90):
    return p(run(text, size=size, color=color, italic=italic),
             f'<w:pPr><w:spacing w:before="0" w:after="{after}" w:line="264" w:lineRule="auto"/></w:pPr>')


def bullet(text, marker="•", color=None):
    ppr = ('<w:pPr><w:spacing w:before="0" w:after="50" w:line="264" w:lineRule="auto"/>'
           '<w:ind w:left="300" w:hanging="300"/></w:pPr>')
    return p(run(marker + "  ", size=21, color=BLUE) + run(text, size=21, color=color), ppr)


def check(text):
    ppr = ('<w:pPr><w:spacing w:before="0" w:after="50" w:line="264" w:lineRule="auto"/>'
           '<w:ind w:left="340" w:hanging="340"/></w:pPr>')
    return p(run("☐  ", size=22, color=GREY) + run(text, size=21), ppr)


def note(text):
    ppr = ('<w:pPr><w:spacing w:before="40" w:after="140" w:line="264" w:lineRule="auto"/>'
           '<w:ind w:left="140" w:right="140"/>'
           '<w:pBdr><w:left w:val="single" w:sz="18" w:space="8" w:color="B03A2E"/></w:pBdr>'
           '<w:shd w:val="clear" w:color="auto" w:fill="FBF3F1"/></w:pPr>')
    return p(run(text, size=20, color=RED), ppr)


body = []
body.append(title("Тренажёр по кибергигиене",
                  "план проекта · конкурс «Золотая дюжина» · трек «ИТ и безопасность»"))

body.append(note("Дедлайн отборочного этапа — 30 ноября 2026. Старт в пятницу 4 декабря "
                 "уже после него: уточнить, идём в следующую волну, подаём как портфолио "
                 "или конкурс продлили. План от этого не меняется."))

body.append(h1("1. Что делаем и зачем"))

body.append(para("Веб-тренажёр, который учит распознавать типовые атаки: фишинг, "
                 "социнженерию, слабые пароли, опасный публичный Wi-Fi и цифровой след. "
                 "Формат — короткие ситуации с выбором и разбором, 7–10 минут на прохождение."))

body.append(h2("Результат (definition of done)"))
for t in [
    "Один файл index.html, открывается двойным кликом, без интернета и зависимостей.",
    "15 сценариев в 5 темах, у каждого варианта ответа — объяснение почему он верный или нет.",
    "Экран результата с баллами, разбором ошибок и персональными советами.",
    "Работает на телефоне и с клавиатуры.",
    "Презентация 10 слайдов и README с описанием сборки.",
]:
    body.append(check(t))

body.append(h1("2. Границы: что входит, а что нет"))
body.append(h2("Входит"))
for t in ["Пять тем, по три сценария в каждой.",
          "Мгновенный разбор ответа, без «правильный/неправильный» без пояснений.",
          "Подсчёт баллов, сохранение прогресса в браузере.",
          "Финальный отчёт: сильные и слабые темы, список правил."]:
    body.append(bullet(t))
body.append(h2("Не входит (сознательно)"))
for t in ["Сервер, база данных, регистрация, личный кабинет.",
          "Реальные письма и ссылки — только синтетические примеры.",
          "Мобильное приложение и телеграм-бот — только если останется время."]:
    body.append(bullet(t))

body.append(h1("3. Контент: 15 сценариев"))

body.append(para("Три уровня по 5 сценариев. Ниже — каркас, тексты пишем в пятницу.", after=110))

body.append(h2("Тема 1. Фишинг и поддельные ссылки"))
for t in ["Письмо «ваш аккаунт заблокирован», ссылка на поддельный домен.",
          "Смс о доставке посылки с оплатой по ссылке.",
          "Сообщение от «поддержки» с просьбой прислать код из СМС."]:
    body.append(bullet(t))

body.append(h2("Тема 2. Социнженерия"))
for t in ["Звонок «из банка»: просят назвать код подтверждения.",
          "«Мама, это я, скинь 5000, телефон разбился».",
          "Незнакомец просит проголосовать в конкурсе за него — нужен вход в аккаунт."]:
    body.append(bullet(t))

body.append(h2("Тема 3. Пароли и двухфакторная защита"))
for t in ["Один пароль на почту, соцсети и школу.",
          "Двухфакторка через СМС против приложения-аутентификатора.",
          "Менеджер паролей: можно ли доверять и как им пользоваться."]:
    body.append(bullet(t))

body.append(h2("Тема 4. Устройства и сети"))
for t in ["Бесплатный Wi-Fi в кафе: что можно и что нельзя.",
          "Чужая флешка, найденная в школе.",
          "Публичная зарядка USB и «juice jacking»."]:
    body.append(bullet(t))

body.append(h2("Тема 5. Цифровой след и приватность"))
for t in ["Публикация фото с геометкой и номером школы.",
          "Настройки приватности соцсетей: что видят незнакомцы.",
          "Удаление старых аккаунтов и утечки: как проверить себя."]:
    body.append(bullet(t))

body.append(h1("4. Экраны и механика"))

for t in [
    "Старт: название, 3 правила, кнопка «Начать», выбор уровня.",
    "Вопрос: ситуация, 2–4 варианта, без таймера (или мягкий таймер на 60 секунд).",
    "Разбор: почему так, какие «красные флаги» были в тексте.",
    "Результат: баллы, шкала «новичок / внимательный / параноик», разбор по темам.",
    "Финал: список из 5 правил под личные слабые места, кнопка «Пройти заново».",
]:
    body.append(bullet(t))

body.append(h2("Данные"))
body.append(para("Массив объектов в отдельном блоке script или в data.js: "
                 "id, тема, ситуация, варианты с флагом «верно» и пояснением, совет. "
                 "Так тексты можно править, не трогая логику."))

body.append(h1("5. Технологии"))
for t in ["HTML + CSS + JavaScript, без фреймворков и сборки.",
          "localStorage — прогресс и результат, без сервера.",
          "Адаптив от 360 px, поддержка клавиатуры, контраст по WCAG AA.",
          "Печать отчёта через @media print — пригодится для скриншота в презентацию."]:
    body.append(bullet(t))

body.append(h1("6. План по дням"))

body.append(h2("Пятница, 4 декабря — каркас и данные (2–3 часа)"))
for t in ["Согласовать аудиторию и тон текстов (5 минут, важно).",
          "Собрать структуру: экраны, переходы, подсчёт баллов.",
          "Написать 15 сценариев с разборами.",
          "Черновой дизайн: шрифты, цвета, кнопки."]:
    body.append(check(t))

body.append(h2("Суббота, 5 декабря — дизайн и логика (2–3 часа)"))
for t in ["Экран результата и персональные советы.",
          "Адаптив и клавиатура.",
          "Тест на телефоне, правки текстов.",
          "README."]:
    body.append(check(t))

body.append(h2("Воскресенье, 6 декабря — упаковка (2 часа)"))
for t in ["3 скриншота: старт, вопрос с разбором, результат.",
          "Презентация 10 слайдов, экспорт в PDF.",
          "Финальная вычитка: орфография, консистентность терминов."]:
    body.append(check(t))

body.append(h1("7. Презентация: 10 слайдов"))
for t in ["Титул: название, автор, трек.",
          "Проблема: почему люди попадаются, цифры.",
          "Анализ: какие есть решения и чего в них не хватает.",
          "Идея: кому и как помогает тренажёр.",
          "Архитектура: схема экранов и данных.",
          "Демо: скриншот вопроса с разбором.",
          "Механика: как считается результат.",
          "Метрики: 15 сценариев, 5 тем, 7 минут, тест на 5 людях.",
          "Ограничения и развитие: бот, школа, статистика класса.",
          "Итог и контакты."]:
    body.append(bullet(t))

body.append(h1("8. Риски"))
for t in [
    "Дедлайн 30 ноября прошёл — уточнить статус конкурса до старта в пятницу.",
    "Мало времени — режем до 10 сценариев, но оставляем разборы.",
    "Требования к презентации — сверить с регламентом на сайте приёмной комиссии.",
    "Тексты «на злобу дня» устаревают — формулировать через принципы, а не через примеры сервисов.",
]:
    body.append(bullet(t))

body.append(h1("9. Чек-лист перед сдачей"))
for t in ["Файл открывается двойным кликом на чужом компьютере.",
          "Все 15 сценариев с разбором, нет опечаток.",
          "Работает на телефоне.",
          "Скриншоты и презентация готовы.",
          "Заявка подана, согласие на обработку данных приложено."]:
    body.append(check(t))

document_xml = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
    "<w:body>" + "".join(body) +
    "<w:sectPr><w:pgSz w:w=\"11906\" w:h=\"16838\"/>"
    f'<w:pgMar w:top="{MARGIN}" w:right="{MARGIN}" w:bottom="{MARGIN}" w:left="{MARGIN}" '
    'w:header="567" w:footer="567" w:gutter="0"/></w:sectPr>'
    "</w:body></w:document>"
)

styles_xml = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
    "<w:docDefaults><w:rPrDefault><w:rPr>"
    '<w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri"/>'
    '<w:sz w:val="21"/><w:szCs w:val="21"/>'
    '<w:lang w:val="ru-RU" w:eastAsia="ru-RU" w:bidi="ar-SA"/>'
    "</w:rPr></w:rPrDefault><w:pPrDefault><w:pPr>"
    '<w:spacing w:after="100" w:line="264" w:lineRule="auto"/>'
    "</w:pPr></w:pPrDefault></w:docDefaults>"
    '<w:style w:type="paragraph" w:default="1" w:styleId="Normal">'
    '<w:name w:val="Normal"/><w:qFormat/></w:style>'
    "</w:styles>"
)

settings_xml = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
    '<w:zoom w:percent="100"/><w:defaultTabStop w:val="708"/>'
    '<w:characterSpacingControl w:val="doNotCompress"/>'
    '<w:proofState w:spelling="clean" w:grammar="clean"/>'
    '<w:themeFontLang w:val="ru-RU"/>'
    '<w:compat><w:compatSetting w:name="compatibilityMode" '
    'w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat>'
    "</w:settings>"
)

content_types = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
    '<Default Extension="xml" ContentType="application/xml"/>'
    '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
    '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>'
    '<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>'
    '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>'
    "</Types>"
)

rels = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>'
    '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>'
    "</Relationships>"
)

doc_rels = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
    '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>'
    "</Relationships>"
)

core = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
    'xmlns:dc="http://purl.org/dc/elements/1.1/">'
    "<dc:title>Тренажёр по кибергигиене — план проекта</dc:title>"
    "<dc:creator>Ураскина И.С.</dc:creator>"
    "<dc:language>ru-RU</dc:language>"
    "</cp:coreProperties>"
)

with zipfile.ZipFile(OUT, "w", zipfile.ZIP_DEFLATED) as z:
    z.writestr("[Content_Types].xml", content_types)
    z.writestr("_rels/.rels", rels)
    z.writestr("word/document.xml", document_xml)
    z.writestr("word/styles.xml", styles_xml)
    z.writestr("word/settings.xml", settings_xml)
    z.writestr("word/_rels/document.xml.rels", doc_rels)
    z.writestr("docProps/core.xml", core)

print("saved:", OUT)
