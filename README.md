# Шаблоны Word (`.docx`) по ГОСТ 7.32–2017 и ГОСТ Р 7.0.100–2018 (2027) + Python CLI-линтер

Открытый набор из **8 готовых эталонных файлов `.docx`** для Microsoft Word, LibreOffice и Яндекс Документов с настроенной геометрией страницы, стилями автооглавления, нумерацией без титульного листа, образцами таблиц и библиографии, а также автономный Python-скрипт `gost_docx_linter.py` для быстрой самопроверки документа перед нормоконтролем.

- **Веб-каталог и онлайн-инструменты:** [akademsalon.ru/templates/](https://akademsalon.ru/templates/)
- **Скачать все 8 шаблонов одним архивом (`.zip`):** [GitHub Release v2027.1.0](https://github.com/soloveyska1/gost-7-32-word-templates-2027/releases/download/v2027.1.0/vse-shablony-gost-7-32-2017-2027.zip)
- **Онлайн-проверка `.docx` в браузере (без загрузки файла на сервер):** [akademsalon.ru/proverka-oformleniya-po-gostu.html](https://akademsalon.ru/proverka-oformleniya-po-gostu.html)
- **Мгновенный ГОСТ-инспектор `.docx` в Telegram за 5 секунд (`/gost`):** [t.me/academic_saloon_bot?start=gost_check](https://t.me/academic_saloon_bot?start=gost_check)
- **Пошаговая инструкция настройки Word за 3 минуты:** [akademsalon.ru/shablony-po-gostu-word.html](https://akademsalon.ru/shablony-po-gostu-word.html)

---

## Скачать готовые `.docx`-шаблоны (папка `templates/`)

| № | Документ | Файл в репозитории | Прямая ссылка (HTTPS) |
|---|---|---|
| 01 | **Курсовая работа** (титульный лист, автосодержание, введение, главы 1–2, таблицы, список источников) | [`templates/shablon-kursovoy-raboty-gost-2027.docx`](templates/shablon-kursovoy-raboty-gost-2027.docx) | [Скачать .docx](https://akademsalon.ru/templates/shablon-kursovoy-raboty-gost-2027.docx) |
| 02 | **Дипломная работа / ВКР бакалавра и специалиста** (3 главы, перенос таблиц, рисунки, приложения) | [`templates/shablon-diplomnoy-raboty-vkr-gost-2027.docx`](templates/shablon-diplomnoy-raboty-vkr-gost-2027.docx) | [Скачать .docx](https://akademsalon.ru/templates/shablon-diplomnoy-raboty-vkr-gost-2027.docx) |
| 03 | **Отчёт и дневник по практике** (индивидуальное задание, календарный график, дневник, характеристика) | [`templates/shablon-otcheta-i-dnevnika-po-praktike-2027.docx`](templates/shablon-otcheta-i-dnevnika-po-praktike-2027.docx) | [Скачать .docx](https://akademsalon.ru/templates/shablon-otcheta-i-dnevnika-po-praktike-2027.docx) |
| 04 | **Научная статья РИНЦ / ВАК** (УДК, аннотация и ключевые слова RU/EN, структура IMRAD) | [`templates/shablon-nauchnoy-stati-rinc-vak-2027.docx`](templates/shablon-nauchnoy-stati-rinc-vak-2027.docx) | [Скачать .docx](https://akademsalon.ru/templates/shablon-nauchnoy-stati-rinc-vak-2027.docx) |
| 05 | **Реферат, эссе и контрольная работа** (компактная структура на 12–20 стр.) | [`templates/shablon-referata-i-kontrolnoy-gost-2027.docx`](templates/shablon-referata-i-kontrolnoy-gost-2027.docx) | [Скачать .docx](https://akademsalon.ru/templates/shablon-referata-i-kontrolnoy-gost-2027.docx) |
| 06 | **Магистерская диссертация** (научная новизна, положения на защиту, апробация) | [`templates/shablon-magisterskoy-dissertacii-gost-2027.docx`](templates/shablon-magisterskoy-dissertacii-gost-2027.docx) | [Скачать .docx](https://akademsalon.ru/templates/shablon-magisterskoy-dissertacii-gost-2027.docx) |
| 07 | **Защитная речь (доклад на 5–7 минут)** и раздаточный лист к презентации | [`templates/shablon-rechi-na-zashchitu-vkr-2027.docx`](templates/shablon-rechi-na-zashchitu-vkr-2027.docx) | [Скачать .docx](https://akademsalon.ru/templates/shablon-rechi-na-zashchitu-vkr-2027.docx) |
| 08 | **25 образцов списка литературы по ГОСТ Р 7.0.100–2018** (книги, статьи, законы, сайты) | [`templates/obrazcy-spiska-literatury-gost-7-0-100-2018.docx`](templates/obrazcy-spiska-literatury-gost-7-0-100-2018.docx) | [Скачать .docx](https://akademsalon.ru/templates/obrazcy-spiska-literatury-gost-7-0-100-2018.docx) |

---

## Базовые параметры ГОСТ 7.32–2017 (шпаргалка нормоконтроля)

| Элемент | Норма по ГОСТ 7.32–2017 | Частая ошибка в Word |
|---|---|---|
| **Поля страницы А4** | Левое `30 мм`, правое `10–15 мм` (в шаблонах `15 мм`), верхнее `20 мм`, нижнее `20 мм` | В альбомных приложениях остаётся `25/25/25/25 мм` после разрыва раздела |
| **Основной текст** | `Times New Roman`, `14 пт`, межстрочный интервал `1,5`, выравнивание по ширине | Скрытый шрифт темы `Calibri 11 пт` в пустых абзацах и сносках |
| **Абзацный отступ** | `1,25 см` (строго через свойства абзаца) | Отступ пробелами или клавишей `Tab` |
| **Нумерация страниц** | Сквозная арабскими цифрами внизу по центру без точки; на титульном листе номер не ставится | Не включён флаг «Особый колонтитул для первой страницы» (`w:titlePg`) |
| **Заголовки структурных частей** | `СОДЕРЖАНИЕ`, `ВВЕДЕНИЕ`, `ЗАКЛЮЧЕНИЕ`, `СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ` — по центру, прописными, без точки | Точка в конце заголовка или формулировка «Список используемых источников» |
| **Подписи таблиц и рисунков** | Над таблицей слева: `Таблица 1 — Название`; под рисунком по центру: `Рисунок 1 — Название` | Слово «Таблица № 1.» с точкой или дефис вместо длинного тире `—` |

---

## Бесплатные онлайн-инструменты самопроверки

1. **Проверка файла `.docx` по ГОСТ 7.32–2017 в браузере:** <https://akademsalon.ru/proverka-oformleniya-po-gostu.html>
2. **Генератор библиографических ссылок по ГОСТ Р 7.0.100–2018:** <https://akademsalon.ru/generator-spiska-literatury-gost.html>
3. **Валидатор DOI (Crossref), свежести источников за 5 лет (2022–2027) и автосортировка списка литературы:** <https://akademsalon.ru/proverka-istochnikov-vkr.html>
4. **Анализатор маркеров ИИ и штампов перед проверкой в Антиплагиат.ВУЗ:** <https://akademsalon.ru/proverka-teksta-na-sledy-ii.html>
5. **Генератор титульного листа по ГОСТ:** <https://akademsalon.ru/generator-titulnogo-lista-gost.html>
6. **Календарь рабочих дат дневника практики (без выходных и праздников РФ 2026–2027):** <https://akademsalon.ru/kalendar-dnevnika-praktiki.html>
7. **Конструктор введения курсовой и ВКР (объект, предмет, цель, задачи):** <https://akademsalon.ru/konstruktor-vvedeniya-vkr.html>
8. **Калькулятор тайминга защитной речи (5–7 минут):** <https://akademsalon.ru/kalkulyator-rechi-zashchity-vkr.html>
9. **Конструктор IMRAD-структуры научной статьи РИНЦ:** <https://akademsalon.ru/generator-stati-rinc.html>
10. **Генератор отзыва научного руководителя и рецензии на ВКР / магистерскую:** <https://akademsalon.ru/generator-otzyva-i-recenzii-vkr.html>
11. **Калькулятор объёма страниц Word по ГОСТ и авторских листов ВАК/РИНЦ:** <https://akademsalon.ru/kalkulyator-obema-stranic-gost.html>
12. **Тренажёр вопросов комиссии ГЭК на защите с готовыми каркасами ответов:** <https://akademsalon.ru/trenazher-voprosov-komissii-vkr.html>
13. **Онлайн-подбор индекса УДК и шифра специальности ВАК (2027):** <https://akademsalon.ru/podbor-udk-dlya-stati-onlayn.html>
14. **7 бесплатных PDF-шпаргалок (чек-лист 30 пунктов перед сдачей, матрица введения, защита):** <https://akademsalon.ru/guides/>
15. **Для студентов СПбГИПСР — проверка по кафедральному стандарту института:** <https://studkladovaya.ru/tools/gost>

---

## Быстрый запуск Python CLI-линтера

```bash
python3 gost_docx_linter.py templates/shablon-kursovoy-raboty-gost-2027.docx
```

Скрипт использует только стандартную библиотеку Python (`zipfile`, `xml.etree.ElementTree`) и возвращает код выхода `0`, если геометрия полей, колонтитул титульного листа и базовая разметка соответствуют ГОСТ 7.32–2017.

## Лицензия

MIT — свободно используйте и пересылайте шаблоны в студенческие и кафедральные чаты.

---

## Серия открытых академических справочников 2027 (ГОСТ, ВКР, SPSS, ВАК)

- 📄 [8 чистых шаблонов Word по ГОСТ 7.32–2017 (.docx и .zip)](https://soloveyska1.github.io/gost-7-32-word-templates-2027/) ([GitHub](https://github.com/soloveyska1/gost-7-32-word-templates-2027))
- 📚 [Список литературы по ГОСТ Р 7.0.100–2018: 40+ примеров и конструктор](https://soloveyska1.github.io/spisok-literatury-gost-7-0-100-2018-ru/) ([GitHub](https://github.com/soloveyska1/spisok-literatury-gost-7-0-100-2018-ru))
- 📊 [SPSS и JASP: подбор статистических критериев и матметоды для психологии/ВКР](https://soloveyska1.github.io/spss-jasp-math-methods-psychology-ru/) ([GitHub](https://github.com/soloveyska1/spss-jasp-math-methods-psychology-ru))
- 🎓 [Научная статья ВАК/РИНЦ, подбор УДК и аспирантский реферат (IMRAD 2027)](https://soloveyska1.github.io/vak-rinc-article-structure-udk-2027/) ([GitHub](https://github.com/soloveyska1/vak-rinc-article-structure-udk-2027))
- 🧭 [Оглавление, объект, предмет, цель, задачи и гипотеза курсовой/ВКР (2027)](https://soloveyska1.github.io/vkr-kursovaya-plan-methodology-gost-2027/) ([GitHub](https://github.com/soloveyska1/vkr-kursovaya-plan-methodology-gost-2027))
- 🧰 [Все 25+ бесплатных инструментов для студентов на akademsalon.ru](https://akademsalon.ru/tools.html) · 🤖 [Бесплатная автопроверка `.docx` по ГОСТ в Telegram](https://t.me/academic_saloon_bot?start=gost_check)
