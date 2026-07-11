"""
Демо: автоматизация браузера как обычный пользователь (Playwright).
Сайт: Wildberries — поиск, прокрутка, сбор карточек в Excel.
Запуск для записи видео: python demo.py
"""

from __future__ import annotations

from datetime import datetime
from pathlib import Path

from openpyxl import Workbook
from playwright.sync_api import Page, sync_playwright

SLOW_MO = 1800
STEP_PAUSE_MS = 2000
HOLD_SECONDS = 6
TYPE_DELAY_MS = 140

OUTPUT_DIR = Path(__file__).resolve().parent / "output"
DEMO_URL = "https://www.wildberries.ru/"
SEARCH_QUERY = "термокружка"

USER_AGENT = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
    "(KHTML, like Gecko) Chrome/122.0.0.0 Safari/537.36"
)


def log(msg: str) -> None:
    ts = datetime.now().strftime("%H:%M:%S")
    print(f"[{ts}] {msg}", flush=True)


def step_pause(page: Page, ms: int = STEP_PAUSE_MS) -> None:
    page.wait_for_timeout(ms)


def dismiss_cookies(page: Page) -> None:
    for label in ("Окей", "Принять", "Хорошо", "OK"):
        btn = page.get_by_role("button", name=label)
        if btn.count() > 0:
            log(f"Закрываю баннер cookies («{label}»)...")
            btn.first.click(timeout=3000)
            step_pause(page, 1200)
            return


def find_search_input(page: Page):
    candidates = [
        page.locator("#searchInput"),
        page.locator("input[placeholder*='Wildberries' i]"),
        page.locator("input[placeholder*='Найти' i]"),
        page.locator("input[class*='search-catalog']"),
        page.locator("input[type='search']"),
    ]
    for locator in candidates:
        if locator.count() > 0:
            return locator.first
    raise RuntimeError("Не найдено поле поиска на главной WB")


def run_search(page: Page) -> None:
    log("Открываю главную Wildberries...")
    page.goto(DEMO_URL, wait_until="domcontentloaded", timeout=90_000)
    step_pause(page, 2500)

    dismiss_cookies(page)

    search = find_search_input(page)
    search.scroll_into_view_if_needed()
    step_pause(page)

    log("Клик по строке поиска (центр шапки сайта)...")
    search.click()
    step_pause(page, 1500)

    log(f"Ввожу запрос посимвольно: «{SEARCH_QUERY}»...")
    page.keyboard.press("Control+A")
    page.keyboard.press("Backspace")
    page.keyboard.type(SEARCH_QUERY, delay=TYPE_DELAY_MS)
    step_pause(page, 2000)

    log("Запускаю поиск (Enter)...")
    page.keyboard.press("Enter")
    page.wait_for_load_state("domcontentloaded")
    step_pause(page, 3000)

    dismiss_cookies(page)


def collect_products(page: Page, limit: int = 12) -> list[dict[str, str]]:
    log("Собираю карточки товаров с выдачи...")

    card_selectors = [
        "article.product-card",
        "div.product-card",
        "[data-nm-id]",
    ]
    cards = None
    for sel in card_selectors:
        loc = page.locator(sel)
        if loc.count() > 0:
            cards = loc
            break

    if cards is None or cards.count() == 0:
        log("Карточки не найдены — прокручиваю страницу и пробую снова...")
        page.mouse.wheel(0, 900)
        step_pause(page, 2000)
        cards = page.locator("article.product-card, div.product-card")
        if cards.count() == 0:
            raise RuntimeError("Не удалось найти товары на странице выдачи")

    rows: list[dict[str, str]] = []
    total = min(cards.count(), limit)

    for i in range(total):
        card = cards.nth(i)
        name = ""
        price = ""

        for name_sel in (".product-card__name", ".goods-name", "[class*='product-card__name']"):
            loc = card.locator(name_sel)
            if loc.count() > 0:
                name = loc.first.inner_text(timeout=2000).strip()
                break

        for price_sel in (".price__lower-price", "ins.price__lower-price", "[class*='price__lower']"):
            loc = card.locator(price_sel)
            if loc.count() > 0:
                price = loc.first.inner_text(timeout=2000).strip()
                break

        if name or price:
            rows.append({"name": name, "price": price, "query": SEARCH_QUERY})

    log(f"  → собрано позиций: {len(rows)}")
    return rows


def demo_scroll(page: Page) -> None:
    log("Прокрутка выдачи — как обычный пользователь...")
    for _ in range(2):
        page.mouse.wheel(0, 700)
        step_pause(page, 1800)


def save_excel(rows: list[dict[str, str]], path: Path) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "Wildberries"
    ws.append(["Поисковый запрос", "Название", "Цена"])
    for row in rows:
        ws.append([row["query"], row["name"], row["price"]])
    wb.save(path)


def run() -> int:
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    excel_path = OUTPUT_DIR / f"wb_automation_{stamp}.xlsx"

    log("=== Демо автоматизации браузера (Playwright) ===")
    log("Сайт: Wildberries · режим обычного пользователя")
    log(f"Запрос: {SEARCH_QUERY}")

    with sync_playwright() as p:
        browser = p.chromium.launch(
            headless=False,
            slow_mo=SLOW_MO,
            args=[
                "--start-maximized",
                "--disable-blink-features=AutomationControlled",
            ],
        )
        context = browser.new_context(
            viewport={"width": 1366, "height": 900},
            locale="ru-RU",
            timezone_id="Asia/Novosibirsk",
            user_agent=USER_AGENT,
        )
        page = context.new_page()

        try:
            run_search(page)
            demo_scroll(page)
            products = collect_products(page)
            save_excel(products, excel_path)

            log(f"Excel сохранён: {excel_path}")
            log(f"Окно закроется через {HOLD_SECONDS} сек...")
            step_pause(page, HOLD_SECONDS * 1000)
        finally:
            context.close()
            browser.close()

    log("=== Готово ===")
    return 0


if __name__ == "__main__":
    try:
        raise SystemExit(run())
    except KeyboardInterrupt:
        log("Остановлено")
        raise SystemExit(1)
    except Exception as exc:
        log(f"Ошибка: {exc}")
        log("Если WB показал капчу — обновите страницу и запустите снова")
        raise SystemExit(1)
