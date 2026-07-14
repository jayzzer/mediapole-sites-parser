"""Экспорт login-сессии площадок в storage_state.json для parse_sites.py.

Открывает браузер с вкладками для выбранных площадок. Вы логинитесь в каждой
(QR-код для MAX/Telegram, логин-пароль для OK/Pinterest/Facebook), затем в
терминале нажимаете Enter — скрипт сохраняет cookies/localStorage в файл.
Далее этот файл передаётся в parse_sites.py через --storage-state.

Пример:
  python export_state.py                          # MAX + OK + Pinterest
  python export_state.py --sites max ok pinterest
  python export_state.py --sites telegram --proxy socks5://127.0.0.1:1080
  python export_state.py --out state.json --sites max ok
"""

import argparse
import asyncio
import json
import sys
from pathlib import Path

try:
    from playwright.async_api import async_playwright
except ImportError:
    print("Установите playwright: pip install playwright && python -m playwright install chromium")
    sys.exit(1)


# Та же UA/viewport, что в parse_sites.py — сессия валидируется корректно.
USER_AGENT = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
    "(KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36"
)
VIEWPORT_W = 1280
VIEWPORT_H = 1600

SITES = {
    "max":       ("MAX",        "https://web.max.ru/"),
    "ok":        ("Одноклассники", "https://ok.ru/"),
    "pinterest": ("Pinterest",  "https://ru.pinterest.com/"),
    "telegram":  ("Telegram",   "https://web.telegram.org/"),
    "vk":        ("ВКонтакте",  "https://vk.com/"),
    "dzen":      ("Дзен",       "https://dzen.ru/"),
    "facebook":  ("Facebook",   "https://www.facebook.com/"),
}


async def ainput(prompt: str) -> str:
    loop = asyncio.get_event_loop()
    return await loop.run_in_executor(None, input, prompt)


async def run(sites: list[str], out: Path, proxy: str | None, headed: bool):
    unknown = [s for s in sites if s not in SITES]
    if unknown:
        print(f"Неизвестные площадки: {', '.join(unknown)}")
        print(f"Доступные: {', '.join(SITES)}")
        sys.exit(1)

    async with async_playwright() as p:
        launch_kwargs = {"headless": False}
        if proxy:
            launch_kwargs["proxy"] = {"server": proxy}
        browser = await p.chromium.launch(**launch_kwargs)
        context = await browser.new_context(
            viewport={"width": VIEWPORT_W, "height": VIEWPORT_H},
            user_agent=USER_AGENT,
            locale="ru-RU",
            timezone_id="Europe/Moscow",
            java_script_enabled=True,
        )

        pages = []
        for key in sites:
            name, url = SITES[key]
            page = await context.new_page()
            await page.goto(url, timeout=30000, wait_until="domcontentloaded")
            pages.append((name, page))
            print(f"  открыто: {name:14s} {url}")

        print()
        print("=" * 60)
        print("Браузер открыт. Войдите в каждой площадке во вкладках.")
        print("Дождитесь полного входа (появится лента/профиль).")
        print("Закройте лишние вкладки, если мешают.")
        print("Готово — вернитесь сюда и нажмите Enter.")
        print("=" * 60)
        await ainput("\nНажмите Enter для сохранения сессии... ")

        state = await context.storage_state(path=str(out))

        origins = {o.get("origin") for o in state.get("origins", [])}
        cookies_n = len(state.get("cookies", []))
        ls_n = sum(len(o.get("localStorage", [])) for o in state.get("origins", []))
        print()
        print(f"Сохранено: {out}")
        print(f"  cookies:      {cookies_n}")
        print(f"  localStorage: {ls_n} (в {len(origins)} origins)")
        for o in sorted(origins):
            if o:
                print(f"    - {o}")

        # Проверка: какие площадки реально залогинены (по наличию cookies на домене)
        from urllib.parse import urlparse
        print()
        print("Проверка по доменам:")
        domains = {}
        for c in state.get("cookies", []):
            d = c.get("domain", "").lstrip(".")
            domains[d] = domains.get(d, 0) + 1
        for key in sites:
            name, url = SITES[key]
            host = urlparse(url).netloc
            related = [d for d in domains if host in d or d in host]
            n = sum(domains[d] for d in related)
            flag = "OK " if n > 0 else "?? "
            print(f"  {flag}{name:14s} ({host}): {n} cookies")

        print()
        print(f"Теперь запустите сбор с этой сессией:")
        print(f"  python parse_sites.py gather --src example.xlsx --storage-state {out} --retry-errors")

        for _, page in pages:
            try: await page.close()
            except: pass
        await context.close()
        await browser.close()


def main():
    ap = argparse.ArgumentParser(description="Экспорт login-сессии площадок в storage_state.json")
    ap.add_argument("--sites", nargs="+", default=["max", "ok", "pinterest"],
                    choices=list(SITES.keys()),
                    help="площадки для логина (по умолчанию: max ok pinterest)")
    ap.add_argument("--out", default="state.json",
                    help="куда сохранить storage_state (по умолчанию: state.json)")
    ap.add_argument("--proxy", default=None,
                    help="прокси, напр. socks5://127.0.0.1:1080 (для Telegram под VPN)")
    ap.add_argument("--headless", action="store_true",
                    help="безголовый режим (не рекомендуется — нужно логиниться визуально)")
    args = ap.parse_args()

    out = Path(args.out)
    print(f"Площадки: {', '.join(args.sites)}")
    print(f"Выход: {out}")
    if args.proxy:
        print(f"Прокси: {args.proxy}")
    print()
    asyncio.run(run(args.sites, out, args.proxy, not args.headless))


if __name__ == "__main__":
    main()
