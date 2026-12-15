# Парсер товаров и цен → Excel / Google Таблица

> **Демо-проект · Алещанов Дмитрий · Dragon Dev**

> **Демо-проект для портфолио.** Данные публичные: источник — [books.toscrape.com](https://books.toscrape.com), учебная песочница, созданная специально для тренировки парсинга («We love being scraped!»). Цены и рейтинги там вымышленные.

## Что делает

Собирает каталог книг с постраничной навигацией и сохраняет его в оформленный Excel-файл:

- название, категория, цена, валюта, наличие, остаток на складе, рейтинг, артикул (UPC), ссылка на товар;
- лист **«Товары»**: оформленная шапка, фильтры и закреплённая строка заголовка, автоширина колонок, кликабельные ссылки, цветовая шкала цен;
- лист **«Сводка»**: количество товаров, средняя, минимальная и максимальная цена по категориям, строка «Итого» и диаграмма;
- по желанию — CSV (UTF-8 с BOM, открывается в Excel без кракозябр) и выгрузка в Google Таблицу.

Скрипт работает вежливо: представляется своим User-Agent, делает паузу между запросами, повторяет запрос при временных ошибках сервера, проверяет `robots.txt` и не падает на отдельной «битой» карточке, а пропускает её и пишет в лог.

## Для кого

Для интернет-магазинов, продавцов на маркетплейсах и отделов закупок, которым нужно регулярно сравнивать цены и ассортимент и получать готовую таблицу вместо ручного копирования.

## Установка

```bash
python -m venv .venv
source .venv/bin/activate        # Windows: .venv\Scripts\activate
pip install -r requirements.txt
```

## Запуск

```bash
# список категорий
python parser.py --list-categories

# три категории, с заходом на страницы товаров (остаток и артикул) + CSV
python parser.py -c Travel -c Poetry -c Classics --details --csv output/books.csv

# весь каталог, не больше 5 страниц, только товары до 30 £ с рейтингом от 4
python parser.py --max-pages 5 --max-price 30 --min-rating 4 -o output/cheap_top.xlsx
```

| Параметр | Что делает |
|---|---|
| `-c, --category` | категория; можно указать несколько раз |
| `-p, --max-pages` | максимум страниц на категорию |
| `-n, --limit` | максимум товаров всего |
| `--details` | заходить на страницу каждого товара: остаток, артикул |
| `--max-price`, `--min-rating`, `--in-stock` | фильтры результата |
| `-d, --delay` | пауза между запросами, по умолчанию 1 с |
| `-o, --output` | путь к Excel-файлу |
| `--csv` | дополнительно сохранить CSV |
| `--gsheet`, `--gsheet-credentials` | выгрузка в Google Таблицу |

## Пример вывода

```text
$ python parser.py -c Travel -c Poetry -c Classics --details --csv output/books.csv
12:31:23  INFO    Категория «Travel»: catalogue/category/books/travel_2/index.html — карточек 11
12:31:38  INFO    Категория «Poetry»: catalogue/category/books/poetry_23/index.html — карточек 19
12:32:04  INFO    Категория «Classics»: catalogue/category/books/classics_6/index.html — карточек 19
12:32:28  INFO    Собрано товаров: 49, после фильтров: 49, запросов к сайту: 53, время: 67.4 с
12:32:28  INFO    Excel сохранён: output/books.xlsx (листов: 2)
12:32:28  INFO    CSV сохранён: output/books.csv
```

## Как это выглядит

![Запуск в терминале](screenshots/01_terminal.png)

![Лист «Товары»](screenshots/02_excel_tovary.png)

![Лист «Сводка»](screenshots/03_excel_svodka.png)

![Демонстрация работы](demo.gif)

Видео в MP4: [demo.mp4](demo.mp4)

Готовые файлы: [examples/books.xlsx](examples/books.xlsx), [examples/books.csv](examples/books.csv)

## Выгрузка в Google Таблицу (опционально)

Код выгрузки есть (`save_google_sheet`, библиотека `gspread`), но в демо он не запускался: для него нужен сервисный аккаунт Google.

1. В Google Cloud создайте проект и включите **Google Sheets API** и **Google Drive API**.
2. Создайте сервисный аккаунт и скачайте JSON-ключ. Храните его вне репозитория.
3. Откройте нужную таблицу и дайте доступ на редактирование e-mail сервисного аккаунта (`...@...iam.gserviceaccount.com`).
4. Запустите:

```bash
python parser.py -c Travel --gsheet <ID_таблицы_из_адресной_строки> --gsheet-credentials service_account.json
```

## Как адаптировать под другой сайт

Логика разбора собрана в функциях `parse_product_card`, `enrich_from_details` и `iter_listing_pages`. Для другого сайта меняются CSS-селекторы и адрес старта. Перед этим нужно проверить правила сайта и его `robots.txt`: парсить можно только там, где это разрешено, или данные, которые предоставил сам заказчик.

## Стек

Python 3.11+, requests, BeautifulSoup4 + lxml, openpyxl, gspread (опционально), argparse, logging.

## Ограничения

- Демо рассчитано на структуру books.toscrape.com.
- Режим `--details` делает отдельный запрос на каждый товар, поэтому работает дольше.
- Выгрузка в Google Таблицу не проверялась на реальном аккаунте.
