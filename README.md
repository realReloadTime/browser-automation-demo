# Browser automation demo

Демонстрация автоматизации браузера на **Playwright** (Python): сценарий обычного пользователя на Wildberries — поиск, прокрутка, сбор карточек в Excel.

**Видео:** https://disk.yandex.ru/i/39dXh5_s_BygCQ

## Что делает скрипт

1. Открывает главную Wildberries
2. Вводит поисковый запрос посимвольно (как человек)
3. Прокручивает выдачу
4. Собирает названия и цены товаров
5. Сохраняет результат в `output/wb_automation_*.xlsx`

Параметры поиска и паузы настраиваются в `demo.py` (`SEARCH_QUERY`, `SLOW_MO`, `STEP_PAUSE_MS`).

## Запуск

```bash
python -m venv .venv
.venv\Scripts\activate          # Windows
pip install -r requirements.txt
playwright install chromium
python demo.py
```

Браузер открывается **в видимом режиме** (`headless=False`) — удобно для записи демо-видео.

## Стек

- Python 3.11+
- Playwright (Chromium)
- openpyxl

## Примечание

Вёрстка и защита маркетплейсов меняются — селекторы в `demo.py` могут потребовать обновления. Демо показывает подход: поиск элементов, человекоподобные паузы, сбор данных, выгрузка.

---

Портфолио: [realReloadTime.github.io](https://realReloadTime.github.io)
