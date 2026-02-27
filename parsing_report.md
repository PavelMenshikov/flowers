# Парсинг каталога lihua.pro

Источник: `https://lihua.pro/catalog`.

## Что проверено по структуре страницы
- Товары лежат в карточках Tilda (селекторы с `js-store-prod-name`, `js-product-name`, `t-store__card__title`).
- Ссылки на товары имеют вид `.../tproduct/...`.
- На странице каталога пагинация в виде `?page=` или `/page/` не обнаружена.

## Результат выгрузки
- Найдено 169 уникальных товарных ссылок.
- Подготовлен Excel-файл с колонками:
  - `Название`
  - `URL`

Артефакт с выгрузкой, полученный в браузерном окружении:
- `browser:/tmp/codex_browser_invocations/3858635fdcdfe6f7/artifacts/flowers_catalog_linhua.xlsx`

## Локальный скрипт
В репозиторий добавлен `scrape_lihua_catalog.py` для повторного запуска парсинга (через Playwright) и записи `.xlsx` без внешних библиотек для Excel.
