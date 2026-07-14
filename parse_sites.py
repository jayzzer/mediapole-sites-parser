"""Скриншотер статей/постов из отчёта Медиалогии в Excel.

Порядок работы (две фазы):
  1) python parse_sites.py gather --src example.xlsx   # сбор скринов, с чекпойнтом
  2) python parse_sites.py build   --src example.xlsx   # сборка result.xlsx из результатов

gather можно прерывать и запускать повторно — уже обработанные номера
(из results.json) пропускаются.

Пример быстрого теста на N ссылках:
  python parse_sites.py gather --src example.xlsx --limit 10
"""

import argparse
import asyncio
import json
import logging
import os
import random
import sys
import time
from pathlib import Path
from urllib.parse import urlparse

import openpyxl
from openpyxl.drawing.image import Image as XlImage
from PIL import Image as PILImage

try:
    from playwright.async_api import async_playwright
except ImportError:
    print("Установите playwright: pip install playwright && python -m playwright install chromium")
    sys.exit(1)

try:
    from telethon import TelegramClient
    from telethon.network.connection import TcpMTProxy
    from telethon.extensions import html as tg_html_fmt
    from telethon.errors import (
        ChannelPrivateError, UsernameNotOccupiedError, FloodWaitError,
    )
    HAS_TELETHON = True
except ImportError:
    HAS_TELETHON = False


SRC_SHEET = "Сообщения"
HEADER_ROW = 6
DATA_START_ROW = 7
NUM_COL = 2
LINK_COL = 7
PLATFORM_COL = 8
AUTHOR_COL = 9

SHOTS_DIR = Path("screenshots")
THUMBS_DIR = Path("thumbs")
TG_MEDIA_DIR = Path("tg_media")
RESULTS_JSON = Path("results.json")
OUT_FILE = "result.xlsx"

VIEWPORT_W = 1280
VIEWPORT_H = 1600
THUMB_WIDTH = 480
JPEG_QUALITY = 85
CONCURRENCY = 5
TIMEOUT_MS = 30000
RENDER_WAIT_MS = 1200
CHECKPOINT_EVERY = 50
POLITE_DELAY = (0.15, 0.45)

USER_AGENT = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
    "(KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36"
)

COOKIE_SELECTORS = [
    "button#accept",
    "button[class*='cookie' i][class*='accept' i]",
    "button[class*='agree' i]",
    "button[class*='consent' i]",
    "[class*='cookie' i] button",
    "[class*='Cookie' i] button",
    "[id*='cookie' i] button",
    "button:has-text('Принять')",
    "button:has-text('Согласен')",
    "button:has-text('Согласиться')",
    "button:has-text('Я согласен')",
    "button:has-text('OK')",
    "button:has-text('Accept')",
    "button:has-text('I agree')",
    "button:has-text('Got it')",
    "button:has-text('Разрешить')",
]

log = logging.getLogger("parser")


def read_source(src: Path, limit: int | None = None):
    wb = openpyxl.load_workbook(src, read_only=True, data_only=True)
    ws = wb[SRC_SHEET]
    items = []
    for row in ws.iter_rows(min_row=DATA_START_ROW, values_only=True):
        num = row[NUM_COL - 1]
        link = row[LINK_COL - 1]
        platform = row[PLATFORM_COL - 1]
        author = row[AUTHOR_COL - 1] if len(row) >= AUTHOR_COL else None
        if num is None and link is None:
            continue
        items.append({
            "num": int(num) if num is not None else len(items) + 1,
            "platform": (str(platform).strip() if platform is not None else ""),
            "author": (str(author).strip() if author is not None else ""),
            "link": (str(link).strip() if link is not None else ""),
        })
        if limit and len(items) >= limit:
            break
    wb.close()
    return items


def load_results() -> dict:
    if RESULTS_JSON.exists():
        return json.loads(RESULTS_JSON.read_text("utf-8"))
    return {}


def save_results(results: dict):
    tmp = RESULTS_JSON.with_suffix(".json.tmp")
    tmp.write_text(json.dumps(results, ensure_ascii=False, indent=0), "utf-8")
    tmp.replace(RESULTS_JSON)


def normalize_url(url: str) -> str:
    u = (url or "").strip()
    if not u:
        return u
    if u.startswith("https://telegram.me/"):
        u = "https://t.me/" + u[len("https://telegram.me/"):]
    elif u.startswith("http://telegram.me/"):
        u = "https://t.me/" + u[len("http://telegram.me/"):]
    elif u.startswith("telegram.me/"):
        u = "https://t.me/" + u[len("telegram.me/"):]
    # MAX: max.ru/<post> отдаёт интерстишел "открыть в приложении";
    # web.max.ru/<post> открывает веб-версию напрямую.
    elif u.startswith("https://max.ru/"):
        u = "https://web.max.ru/" + u[len("https://max.ru/"):]
    elif u.startswith("http://max.ru/"):
        u = "https://web.max.ru/" + u[len("http://max.ru/"):]
    elif u.startswith("max.ru/"):
        u = "https://web.max.ru/" + u[len("max.ru/"):]
    return u


async def dismiss_cookies(page):
    for sel in COOKIE_SELECTORS:
        try:
            loc = page.locator(sel).first
            if await loc.count() > 0 and await loc.is_visible():
                await loc.click(timeout=1200)
        except Exception:
            pass


# Скрывает fullscreen-рекламу (OK.ru и похожие). Возвращает число скрытых элементов.
HIDE_FULLSCREEN_AD_JS = """() => {
  let n = 0;
  const sels = [
    '#FullScreenBannerInner',
    '[id^="FullScreenBanner"]',
    '.full-screen-banner-box',
    '.fullscreen-banner',
    '.full-screen-banner',
    '.ad-fullscreen',
    '.mediatopic-banner-box',
  ];
  for (const sel of sels) {
    document.querySelectorAll(sel).forEach(el => {
      if (getComputedStyle(el).display !== 'none') {
        el.style.setProperty('display', 'none', 'important');
        n++;
      }
    });
  }
  return n;
}"""


async def dismiss_ads(page):
    # OK.ru: fullscreen-баннер появляется после загрузки; пробуем несколько раз.
    for _ in range(3):
        try:
            n = await page.evaluate(HIDE_FULLSCREEN_AD_JS)
        except Exception:
            n = 0
        if n:
            await page.wait_for_timeout(300)
        else:
            break


# Скрывает сайдбар MAX (список переписок). Узкую нав-панель с логотипом (77px)
# оставляем — чтобы было видно, что это ресурс MAX. Возвращает число скрытых элементов.
HIDE_MAX_SIDEBAR_JS = """() => {
  let n = 0;
  // Основная цель: aside.aside (класс Svelte "aside svelte-XXXX" ~394px).
  // Хэш svelte-XXXX может меняться между версиями — привязываемся к тегу+классу.
  document.querySelectorAll('aside.aside, aside[class*="aside" i]').forEach(el => {
    const r = el.getBoundingClientRect();
    if (r.width > 150 && r.x < 250) {
      el.style.setProperty('display', 'none', 'important');
      n++;
    }
  });
  // Запасной вариант: любой aside шириной >200px в левой части экрана.
  document.querySelectorAll('aside').forEach(el => {
    const r = el.getBoundingClientRect();
    if (r.width > 200 && r.x < 250 && getComputedStyle(el).display !== 'none') {
      el.style.setProperty('display', 'none', 'important');
      n++;
    }
  });
  // Основной контент расширился автоматически (flex-row), но на всякий случай
  // растягиваем main/первый контентный блок на всю ширину.
  document.querySelectorAll('main, [role="main"]').forEach(el => {
    el.style.setProperty('width', '100%', 'important');
    el.style.setProperty('max-width', '100%', 'important');
    el.style.setProperty('flex', '1 1 100%', 'important');
  });
  return n;
}"""


async def hide_max_sidebar(page):
    try:
        await page.evaluate(HIDE_MAX_SIDEBAR_JS)
    except Exception:
        pass


async def find_post_locator(page, host: str):
    """Возвращает (локатор, clip-rect) для скриншота или (None, None).

    VK:  .post (карточка поста с шапкой автора/даты/текста).
    OK:  .mlr_top + .mlr_cnt — объединённый clip (автор/дата + заголовок + текст).
    MAX: первый видимый .bubble (целевое сообщение).

    Возвращает локатор если найден один элемент; иначе возвращает (None, clip_dict)
    для clip-скриншота страницы.
    """
    try:
        if "vk.com" in host:
            loc = page.locator(".post").first
            if await loc.count():
                return loc, None
            loc = page.locator("[data-post-id]").first
            if await loc.count():
                return loc, None
        elif "ok.ru" in host:
            # Объединяем шапку (.mlr_top: автор/дата) и контент (.mlr_cnt: заголовок/текст)
            top = page.locator(".mlr_top").first
            cnt = page.locator(".mlr_cnt").first
            if await cnt.count():
                cnt_box = await cnt.bounding_box()
                if cnt_box and await top.count():
                    top_box = await top.bounding_box()
                    if top_box:
                        clip = {
                            "x": min(top_box["x"], cnt_box["x"]),
                            "y": top_box["y"],
                            "width": max(top_box["width"], cnt_box["width"]),
                            "height": (cnt_box["y"] + cnt_box["height"]) - top_box["y"],
                        }
                        return None, clip
                # fallback: только контент
                return cnt, None
            loc = page.locator(".media-text").first
            if await loc.count():
                return loc, None
        elif "max.ru" in host:
            # MAX (Svelte virtual list): первый bubble в верхней части viewport
            locs = page.locator(".bubble")
            n = await locs.count()
            for i in range(n):
                box = await locs.nth(i).bounding_box()
                if box and box["y"] > 0 and box["y"] < page.viewport_size["height"] / 2:
                    return locs.nth(i), None
        elif "t.me" in host or "telegram" in host:
            # Telegram web preview: карточка поста
            loc = page.locator(".tgme_widget_message_bubble").first
            if await loc.count():
                return loc, None
    except Exception:
        pass
    return None, None


# Маркеры login-стены: домен -> список фраз в видимом тексте страницы.
LOGIN_WALL_MARKERS = {
    "web.max.ru": ["Войдите в MAX по QR-коду", "Наведите камеру на QR-код"],
}

# Маркеры антибот-страницы (Cloudflare-like "У вас большие запросы").
ANTIBOT_MARKERS = ["У вас большие запросы", "Проверяем, что вы не робот",
                   "Checking if you are", "Please verify you are human",
                   "Just a moment...", "Attention Required! | Cloudflare"]


async def detect_login_wall(page, host: str) -> bool:
    markers = LOGIN_WALL_MARKERS.get(host)
    if not markers:
        return False
    try:
        txt = await page.locator("body").inner_text(timeout=2500)
    except Exception:
        return False
    txt = " ".join(txt.split())
    return any(m in txt for m in markers)


async def detect_antibot(page) -> bool:
    try:
        txt = await page.locator("body").inner_text(timeout=2500)
    except Exception:
        return False
    txt = " ".join(txt.split())
    return any(m in txt for m in ANTIBOT_MARKERS)


def max_native_url(url: str) -> str:
    """web.max.ru/... -> https://max.ru/... (откат, если web-версия требует вход)."""
    for p in ("https://web.max.ru/", "http://web.max.ru/"):
        if url.startswith(p):
            return "https://max.ru/" + url[len(p):]
    return url


# ─── Telegram MTProto ────────────────────────────────────────────────

_TG_MONTHS = ['янв', 'фев', 'мар', 'апр', 'мая', 'июн',
              'июл', 'авг', 'сен', 'окт', 'ноя', 'дек']


def parse_tg_url(url: str):
    """t.me/channel/123 -> (channel_username, message_id)."""
    path = url.split("t.me/", 1)[-1].lstrip("/")
    if path.startswith("s/"):
        path = path[2:]
    parts = path.rstrip("/").split("/")
    if len(parts) >= 2:
        try:
            return parts[0], int(parts[1])
        except ValueError:
            pass
    return None, None


def _format_views(n) -> str:
    if not n:
        return ""
    if n >= 1_000_000:
        return f"{n / 1_000_000:.1f}M"
    if n >= 1_000:
        return f"{n / 1_000:.1f}K"
    return str(n)


_TG_HTML_TPL = """<!DOCTYPE html>
<html><head><meta charset="utf-8"><style>
*{{margin:0;padding:0;box-sizing:border-box}}
body{{background:#fff;font-family:'Segoe UI',Roboto,-apple-system,sans-serif;padding:20px;
  display:flex;justify-content:flex-start}}
.tg-post{{width:fit-content;max-width:560px}}
.tg-header{{display:flex;align-items:center;gap:12px;margin-bottom:12px}}
.tg-avatar{{width:48px;height:48px;border-radius:50%;background:#54a9eb;display:flex;
  align-items:center;justify-content:center;color:#fff;font-size:20px;font-weight:600;
  flex-shrink:0;text-transform:uppercase}}
.tg-channel-name{{color:#3390ec;font-size:16px;font-weight:600}}
.tg-date{{color:#a0a0a0;font-size:14px;margin-top:2px}}
.tg-body{{margin-left:60px}}
.tg-photo{{max-width:100%;border-radius:12px;display:block;margin-bottom:10px}}
.tg-text{{color:#000;font-size:15px;line-height:1.55;white-space:pre-wrap;word-wrap:break-word}}
.tg-text a{{color:#3390ec;text-decoration:none}}
.tg-text strong,.tg-text b{{font-weight:700}}
.tg-text i,.tg-text em{{font-style:italic}}
.tg-text s,.tg-text strike{{text-decoration:line-through}}
.tg-text code{{font-family:'Courier New',monospace;background:#f0f2f5;padding:2px 5px;
  border-radius:4px;font-size:14px}}
.tg-text pre{{background:#f0f2f5;padding:10px;border-radius:8px;overflow-x:auto;margin:8px 0}}
.tg-text pre code{{background:none;padding:0}}
.tg-text blockquote{{border-left:3px solid #3390ec;padding-left:10px;margin:8px 0;color:#666}}
.tg-footer{{margin-left:60px;margin-top:8px;display:flex;justify-content:flex-end;gap:16px;
  color:#a0a0a0;font-size:13px}}
.tg-fwd{{background:#f0f2f5;border-left:3px solid #3390ec;padding:8px 12px;margin-bottom:8px;
  border-radius:0 8px 8px 0}}
.tg-fwd-label{{color:#3390ec;font-weight:600;font-size:13px;margin-bottom:4px}}
.tg-fwd-text{{color:#555;font-size:14px;white-space:pre-wrap}}
.tg-media-ph{{color:#999;font-size:14px;padding:40px;background:#f0f2f5;border-radius:12px;
  text-align:center;margin-bottom:10px}}
</style></head><body>
<div class="tg-post">
  <div class="tg-header">
    <div class="tg-avatar">{avatar}</div>
    <div>
      <div class="tg-channel-name">{channel}</div>
      <div class="tg-date">{date}</div>
    </div>
  </div>
  <div class="tg-body">
    {fwd}
    {media}
    <div class="tg-text">{text}</div>
  </div>
  <div class="tg-footer"><span>{views}</span></div>
</div>
</body></html>"""


def render_tg_html(num, message, channel_name, media_path=None) -> Path:
    """Рендерит сообщение Telegram в HTML-файл, возвращает путь."""
    from html import escape as html_escape

    avatar = html_escape(channel_name[0] if channel_name else "?")
    channel = html_escape(channel_name or "Telegram")
    d = message.date
    date_str = f"{d.day} {_TG_MONTHS[d.month - 1]} {d.year}, {d.hour:02d}:{d.minute:02d}"

    # Текст с форматированием
    if message.entities:
        text_html = tg_html_fmt.unparse(message.text, message.entities)
    else:
        text_html = html_escape(message.text or "").replace("\n", "<br>")

    # Медиа
    media_html = ""
    if media_path and media_path.exists():
        media_html = f'<img class="tg-photo" src="{media_path.name}">'
    elif message.video:
        media_html = '<div class="tg-media-ph">🎥 Видеосообщение</div>'
    elif message.document:
        fname = ""
        try:
            fname = message.document.attributes[0].file_name
        except Exception:
            pass
        media_html = f'<div class="tg-media-ph">📎 Файл: {html_escape(fname or "")}</div>'
    elif message.voice:
        media_html = '<div class="tg-media-ph">🎤 Голосовое сообщение</div>'
    elif message.sticker:
        media_html = '<div class="tg-media-ph">🎨 Стикер</div>'

    # Пересланное сообщение
    fwd_html = ""
    if message.fwd_from:
        fwd_name = message.fwd_from.from_name or ""
        if not fwd_name and message.fwd_from.from_id:
            try:
                fwd_entity = None
                # resolve будет выполнен вызывающим кодом; здесь просто заглушка
            except Exception:
                pass
        label = fwd_name or "Переслано"
        fwd_text = ""
        if message.fwd_from.channel_post:
            fwd_text = f"#{message.fwd_from.channel_post}"
        fwd_html = (
            f'<div class="tg-fwd"><div class="tg-fwd-label">'
            f'Переслано из {html_escape(label)}</div>'
            f'<div class="tg-fwd-text">{html_escape(fwd_text)}</div></div>'
        )

    views = _format_views(getattr(message, "views", None))

    html_str = _TG_HTML_TPL.format(
        avatar=avatar, channel=channel, date=date_str,
        fwd=fwd_html, media=media_html, text=text_html, views=views,
    )
    html_path = TG_MEDIA_DIR / f"{num:06d}.html"
    html_path.write_text(html_str, encoding="utf-8")
    return html_path


class TelegramFetcher:
    """Обёртка над telethon: подключение через MTProto-прокси, получение сообщений."""

    def __init__(self, session_name, api_id, api_hash, proxy_str):
        parts = proxy_str.split(":")
        if len(parts) < 3:
            raise ValueError("--tg-proxy формат: host:port:secret")
        host = parts[0]
        port = int(parts[1])
        secret = ":".join(parts[2:])
        self.proxy = (host, port, secret)
        self.session_name = session_name
        self.api_id = int(api_id)
        self.api_hash = api_hash
        self.client = None
        self._fwd_cache: dict = {}

    async def connect(self):
        self.client = TelegramClient(
            self.session_name,
            self.api_id,
            self.api_hash,
            connection=TcpMTProxy,
            proxy=self.proxy,
        )
        await self.client.connect()
        if await self.client.is_user_authorized():
            me = await self.client.get_me()
            log.info("Telegram: авторизован как %s (id=%s)",
                     getattr(me, "first_name", "") or getattr(me, "username", "?"), me.id)
        else:
            log.info("Telegram: анонимный доступ (публичные каналы). "
                     "Для приватных каналов запустите с --tg-session новым именем и пройдите логин")

    async def fetch_message(self, url):
        """Возвращает (message, entity) или (None, None)."""
        username, msg_id = parse_tg_url(url)
        if not username or not msg_id:
            return None, None
        try:
            entity = await self.client.get_entity(username)
            result = await self.client.get_messages(entity, ids=msg_id)
        except Exception as e:
            # Если анонимный доступ не сработал — попробуем авторизоваться
            from telethon.errors import AuthKeyUnregisteredError
            if isinstance(e, AuthKeyUnregisteredError) and not await self.client.is_user_authorized():
                log.info("Telegram: требуется авторизация (приватный канал). Запуск интерактивного логина...")
                await self.client.start()
                entity = await self.client.get_entity(username)
                result = await self.client.get_messages(entity, ids=msg_id)
            else:
                raise
        if isinstance(result, list):
            message = result[0] if result else None
        else:
            message = result
        return message, entity

    async def resolve_fwd_name(self, message) -> str:
        """Пытается получить имя источника пересланного сообщения."""
        if not message.fwd_from:
            return ""
        fwd = message.fwd_from
        if fwd.from_name:
            return fwd.from_name
        if fwd.from_id:
            key = str(fwd.from_id)
            if key in self._fwd_cache:
                return self._fwd_cache[key]
            try:
                ent = await self.client.get_entity(fwd.from_id)
                name = getattr(ent, "title", "") or \
                       f"{getattr(ent, 'first_name', '')} {getattr(ent, 'last_name', '')}".strip()
                self._fwd_cache[key] = name
                return name
            except Exception:
                return ""
        return ""

    async def close(self):
        if self.client:
            await self.client.disconnect()


async def shoot_telegram(context, item, tg_fetcher) -> dict:
    """Получает сообщение Telegram через MTProto, рендерит HTML, делает скриншот."""
    num = item["num"]
    url = normalize_url(item["link"])
    rec = {
        "num": num,
        "platform": item["platform"],
        "author": item.get("author", ""),
        "link": item["link"],
        "url_used": url,
        "status": "error",
        "error": "",
        "shot": "",
    }
    page = None
    html_path = None
    try:
        message, entity = await tg_fetcher.fetch_message(url)
        if message is None:
            rec["error"] = "tg_msg_not_found"
            return rec

        # Скачиваем медиа (фото или превью видео)
        media_path = None
        if message.photo:
            media_path = TG_MEDIA_DIR / f"{num:06d}.jpg"
            if not media_path.exists():
                await tg_fetcher.client.download_media(message, file=str(media_path))
        elif message.video and message.video.thumbs:
            media_path = TG_MEDIA_DIR / f"{num:06d}_thumb.jpg"
            if not media_path.exists():
                await tg_fetcher.client.download_media(
                    message.video.thumbs[-1], file=str(media_path))

        # Имя канала
        channel_name = getattr(entity, "title", "") or item.get("author", "") or "Telegram"

        # Имя источника для пересланного сообщения
        if message.fwd_from and not message.fwd_from.from_name:
            fwd_name = await tg_fetcher.resolve_fwd_name(message)
            if fwd_name:
                message.fwd_from.from_name = fwd_name

        # Рендер HTML
        html_path = render_tg_html(num, message, channel_name, media_path)

        # Скриншот через Playwright
        page = await context.new_page()
        await page.goto(f"file://{html_path.resolve()}", wait_until="load")
        await page.wait_for_timeout(300)

        post_loc = page.locator(".tg-post")
        shot_path = SHOTS_DIR / f"{num:06d}.jpg"
        if await post_loc.count():
            await post_loc.screenshot(
                path=str(shot_path), type="jpeg", quality=JPEG_QUALITY)
        else:
            await page.screenshot(
                path=str(shot_path), full_page=False,
                type="jpeg", quality=JPEG_QUALITY)
        rec["shot"] = shot_path.name
        rec["status"] = "ok"

    except ChannelPrivateError:
        rec["error"] = "tg_channel_private"
    except UsernameNotOccupiedError:
        rec["error"] = "tg_channel_not_found"
    except FloodWaitError as e:
        rec["error"] = f"tg_flood_wait:{e.seconds}s"
    except Exception as e:
        rec["error"] = f"{type(e).__name__}: {e}"[:200]
    finally:
        if page:
            try:
                await page.close()
            except Exception:
                pass
        if html_path:
            try:
                html_path.unlink()
            except Exception:
                pass
    return rec


def is_telegram_url(url: str) -> bool:
    host = urlparse(url).netloc.lower()
    return "t.me" in host or "telegram" in host


async def shoot_one(context, item, tg_fetcher=None) -> dict:
    url = normalize_url(item["link"])
    num = item["num"]
    rec = {
        "num": num,
        "platform": item["platform"],
        "author": item.get("author", ""),
        "link": item["link"],
        "url_used": url,
        "status": "error",
        "error": "",
        "shot": "",
    }
    if not url:
        rec["error"] = "no_link"
        return rec

    # Telegram через MTProto-прокси (telethon), если настроен
    if tg_fetcher and is_telegram_url(url):
        return await shoot_telegram(context, item, tg_fetcher)

    # Telegram через браузер: используем embed-URL, чтобы пост был напрямую в DOM
    # (обычный t.me загружает пост в iframe — locators его не видят)
    if is_telegram_url(url):
        if "?" not in url:
            url = url + "?embed=1&mode=tme"
        elif "embed" not in url:
            url = url + "&embed=1&mode=tme"
        rec["url_used"] = url

    page = await context.new_page()
    try:
        try:
            await page.goto(url, timeout=TIMEOUT_MS, wait_until="domcontentloaded")
        except Exception as e:
            rec["error"] = f"goto: {type(e).__name__}"
            return rec
        try:
            await page.wait_for_load_state("networkidle", timeout=8000)
        except Exception:
            pass
        await dismiss_cookies(page)
        await dismiss_ads(page)
        await page.wait_for_timeout(RENDER_WAIT_MS)
        # реклама OK может доотрисоваться позже — повторно перед скрином
        await dismiss_ads(page)

        # MAX: web.max.ru без сессии показывает QR-логин. Откатываемся на max.ru
        # (интерстишел с именем канала) — без --storage-state это лучший вариант.
        host = urlparse(url).netloc.lower()
        if await detect_login_wall(page, host):
            native = max_native_url(url)
            if native != url:
                log.info("  №%d: MAX login-wall -> fallback %s", num, native)
                try:
                    await page.goto(native, timeout=TIMEOUT_MS, wait_until="domcontentloaded")
                    await page.wait_for_timeout(RENDER_WAIT_MS)
                    url = native
                    rec["url_used"] = native
                    rec["note"] = "max_no_login"
                except Exception as e:
                    rec["error"] = f"max_fallback: {type(e).__name__}"
                    return rec

        # MAX: скрыть сайдбар со списком переписок (оставляем узкую нав-панель).
        # Svelte-приложение доопределяет DOM после загрузки — повторяем перед скрином.
        if "max.ru" in host:
            await hide_max_sidebar(page)
            await page.wait_for_timeout(500)
            await hide_max_sidebar(page)

        # Антибот-страница (Cloudflare-like) — контента нет, скрин бесполезен.
        if await detect_antibot(page):
            rec["error"] = "antibot_wall"
            rec["note"] = "antibot"
            return rec

        # Скриншот самого поста (карточка), не всей страницы.
        # Если селектор не найден — fallback к viewport-скрину.
        post_loc, clip = await find_post_locator(page, host)
        shot_path = SHOTS_DIR / f"{num:06d}.jpg"
        if post_loc is not None:
            try:
                await post_loc.scroll_into_view_if_needed(timeout=4000)
                await page.wait_for_timeout(300)
                await post_loc.screenshot(
                    path=str(shot_path), type="jpeg", quality=JPEG_QUALITY,
                )
                rec["shot"] = shot_path.name
                rec["status"] = "ok"
            except Exception as e:
                log.info("  №%d: post-screenshot failed (%s) -> page fallback", num, type(e).__name__)
                await page.screenshot(
                    path=str(shot_path), full_page=False,
                    type="jpeg", quality=JPEG_QUALITY,
                )
                rec["shot"] = shot_path.name
                rec["status"] = "ok"
        elif clip is not None:
            try:
                await page.screenshot(
                    path=str(shot_path), clip=clip, type="jpeg", quality=JPEG_QUALITY,
                )
                rec["shot"] = shot_path.name
                rec["status"] = "ok"
            except Exception as e:
                log.info("  №%d: clip-screenshot failed (%s) -> page fallback", num, type(e).__name__)
                await page.screenshot(
                    path=str(shot_path), full_page=False,
                    type="jpeg", quality=JPEG_QUALITY,
                )
                rec["shot"] = shot_path.name
                rec["status"] = "ok"
        else:
            await page.screenshot(
                path=str(shot_path), full_page=False,
                type="jpeg", quality=JPEG_QUALITY,
            )
            rec["shot"] = shot_path.name
            rec["status"] = "ok"
    except Exception as e:
        rec["error"] = f"{type(e).__name__}: {e}"[:200]
    finally:
        try:
            await page.close()
        except Exception:
            pass
    return rec


async def worker(name, context, queue, results, counter, total, tg_fetcher=None):
    while True:
        item = await queue.get()
        if item is None:
            queue.task_done()
            return
        num = item["num"]
        if str(num) in results:
            queue.task_done()
            continue
        t0 = time.time()
        try:
            rec = await shoot_one(context, item, tg_fetcher=tg_fetcher)
        except Exception as e:
            rec = {
                "num": num, "platform": item["platform"], "author": item.get("author", ""),
                "link": item["link"], "url_used": normalize_url(item["link"]),
                "status": "error", "error": f"{type(e).__name__}: {e}"[:200], "shot": "",
            }
        rec["secs"] = round(time.time() - t0, 1)
        results[str(num)] = rec
        counter[0] += 1
        i = counter[0]
        log.info("[%d/%d] №%d %s -> %s (%.1fs)%s",
                 i, total, num, item["platform"], rec["status"], rec.get("secs", 0),
                 f" {rec['error']}" if rec["error"] else "")
        if i % CHECKPOINT_EVERY == 0:
            save_results(results)
            log.info("  checkpoint saved (%d)", i)
        await asyncio.sleep(random.uniform(*POLITE_DELAY))
        queue.task_done()


async def gather(src: Path, limit: int | None, concurrency: int, headed: bool,
                 proxy: str | None = None, storage_state: str | None = None,
                 retry_errors: bool = False,
                 tg_proxy: str | None = None, tg_api_id: str | None = None,
                 tg_api_hash: str | None = None, tg_session: str | None = None):
    SHOTS_DIR.mkdir(exist_ok=True)
    TG_MEDIA_DIR.mkdir(exist_ok=True)
    items = read_source(src, limit=limit)
    results = load_results()

    if retry_errors:
        bad = [k for k, v in results.items() if v.get("status") != "ok"]
        for k in bad:
            del results[k]
        log.info("retry-errors: сброшено %d ошибочных записей для повторной обработки", len(bad))

    total = len(items)
    log.info("Источник: %s | строк: %d | уже обработано: %d | потоков: %d",
             src.name, total, len(results), concurrency)
    if proxy:
        log.info("Прокси: %s", proxy)
    if storage_state:
        log.info("storage_state: %s", storage_state)

    # Telegram MTProto
    tg_fetcher = None
    if tg_proxy:
        if not HAS_TELETHON:
            log.error("Для --tg-proxy нужен telethon: pip install telethon")
            sys.exit(1)
        if not tg_api_id or not tg_api_hash:
            log.error("Для --tg-proxy нужны --tg-api-id и --tg-api-hash (https://my.telegram.org)")
            sys.exit(1)
        tg_fetcher = TelegramFetcher(
            tg_session or "tg_session",
            tg_api_id, tg_api_hash, tg_proxy,
        )
        log.info("Telegram MTProto: подключение через %s", tg_proxy)
        await tg_fetcher.connect()

    queue: asyncio.Queue = asyncio.Queue()
    for it in items:
        await queue.put(it)
    for _ in range(concurrency):
        await queue.put(None)

    counter = [0]
    async with async_playwright() as p:
        launch_kwargs = {"headless": not headed}
        if proxy:
            launch_kwargs["proxy"] = {"server": proxy}
        browser = await p.chromium.launch(**launch_kwargs)
        contexts = []
        for _ in range(concurrency):
            ctx_kwargs = dict(
                viewport={"width": VIEWPORT_W, "height": VIEWPORT_H},
                user_agent=USER_AGENT,
                locale="ru-RU",
                timezone_id="Europe/Moscow",
                java_script_enabled=True,
            )
            if storage_state:
                ctx_kwargs["storage_state"] = storage_state
            ctx = await browser.new_context(**ctx_kwargs)
            contexts.append(ctx)
        workers = [
            asyncio.create_task(worker(f"w{i}", contexts[i], queue, results, counter, total,
                                       tg_fetcher=tg_fetcher))
            for i in range(concurrency)
        ]
        await asyncio.gather(*workers)
        for ctx in contexts:
            await ctx.close()
        await browser.close()

    if tg_fetcher:
        await tg_fetcher.close()
        log.info("Telegram MTProto: отключено")

    save_results(results)
    ok = sum(1 for r in results.values() if r.get("status") == "ok")
    err = len(results) - ok
    log.info("Готово. всего: %d | ok: %d | error: %d", len(results), ok, err)


def make_thumb(src: Path, dst: Path, width: int = THUMB_WIDTH) -> bool:
    try:
        with PILImage.open(src) as im:
            im = im.convert("RGB")
            if im.width > width:
                h = int(im.height * width / im.width)
                im = im.resize((width, h), PILImage.LANCZOS)
            im.save(dst, "JPEG", quality=JPEG_QUALITY, optimize=True)
        return True
    except Exception as e:
        log.warning("thumb fail %s: %s", src.name, e)
        return False


def build_excel(src: Path, out: Path):
    THUMBS_DIR.mkdir(exist_ok=True)
    results = load_results()
    items = read_source(src)
    order = {it["num"]: it for it in items}

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Скрины"
    headers = ["Нумерация", "Наименование ресурса", "Скрин", "Ссылка", "Статус"]
    ws.append(headers)
    ws.freeze_panes = "A2"
    ws.column_dimensions["A"].width = 10
    ws.column_dimensions["B"].width = 32
    ws.column_dimensions["C"].width = 68
    ws.column_dimensions["D"].width = 52
    ws.column_dimensions["E"].width = 18
    for c in "ABCDE":
        ws[f"{c}1"].font = openpyxl.styles.Font(bold=True)
        ws[f"{c}1"].alignment = openpyxl.styles.Alignment(vertical="center", horizontal="center", wrap_text=True)

    keys = sorted(results.keys(), key=lambda k: int(k) if str(k).lstrip("-").isdigit() else k)
    for k in keys:
        rec = results[k]
        row = ws.max_row + 1
        ws.cell(row=row, column=1, value=rec.get("num"))
        ws.cell(row=row, column=2, value=rec.get("author") or rec.get("platform") or "")
        ws.cell(row=row, column=4, value=rec.get("link") or "")
        ws.cell(row=row, column=5, value=rec.get("status") or "")
        shot_name = rec.get("shot")
        shot_path = SHOTS_DIR / shot_name if shot_name else None
        if shot_path and shot_path.exists():
            thumb_path = THUMBS_DIR / shot_path.name
            if not thumb_path.exists():
                if not make_thumb(shot_path, thumb_path):
                    thumb_path = None
            if thumb_path and thumb_path.exists():
                try:
                    img = XlImage(str(thumb_path))
                    ws.row_dimensions[row].height = max(img.height * 0.76, 20)
                    img.anchor = f"C{row}"
                    ws.add_image(img)
                except Exception as e:
                    ws.cell(row=row, column=5, value=f"img_err: {e}")
            else:
                ws.cell(row=row, column=5, value="thumb_fail")
        else:
            if rec.get("status") == "ok":
                ws.cell(row=row, column=5, value="no_file")

    wb.save(out)
    log.info("Сохранён %s (строк: %d)", out, ws.max_row - 1)


def main():
    ap = argparse.ArgumentParser(description="Скриншоты статей из отчёта Медиалогии -> Excel")
    sub = ap.add_subparsers(dest="cmd", required=True)

    g = sub.add_parser("gather", help="собрать скриншоты")
    g.add_argument("--src", default="example.xlsx")
    g.add_argument("--limit", type=int, default=None, help="ограничить число строк (для теста)")
    g.add_argument("-c", "--concurrency", type=int, default=CONCURRENCY)
    g.add_argument("--headed", action="store_true", help="показывать браузер")
    g.add_argument("--proxy", default=None,
                   help="прокси для всего трафика, напр. socks5://127.0.0.1:1080 или http://host:port "
                        "(для Telegram под VPN)")
    g.add_argument("--storage-state", default=None,
                   help="путь к storage_state.json с cookies/login-сессией (для MAX/OK/Pinterest и др.)")
    g.add_argument("--retry-errors", action="store_true",
                   help="сбросить ошибочные записи в results.json и обработать их заново "
                        "(удобно для второго прохода с --proxy под VPN)")
    g.add_argument("--tg-proxy", default=None,
                   help="MTProto-прокси для Telegram: host:port:secret "
                        "(нужны --tg-api-id, --tg-api-hash)")
    g.add_argument("--tg-api-id", default=None,
                   help="Telegram api_id с https://my.telegram.org")
    g.add_argument("--tg-api-hash", default=None,
                   help="Telegram api_hash с https://my.telegram.org")
    g.add_argument("--tg-session", default=None,
                   help="имя файла сессии telethon (по умолчанию tg_session)")

    b = sub.add_parser("build", help="собрать result.xlsx из results.json")
    b.add_argument("--src", default="example.xlsx")
    b.add_argument("--out", default=OUT_FILE)

    args = ap.parse_args()
    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s %(levelname)s %(message)s",
        datefmt="%H:%M:%S",
    )

    if args.cmd == "gather":
        asyncio.run(gather(Path(args.src), args.limit, args.concurrency, args.headed,
                           proxy=args.proxy, storage_state=args.storage_state,
                           retry_errors=args.retry_errors,
                           tg_proxy=args.tg_proxy, tg_api_id=args.tg_api_id,
                           tg_api_hash=args.tg_api_hash, tg_session=args.tg_session))
    elif args.cmd == "build":
        build_excel(Path(args.src), Path(args.out))


if __name__ == "__main__":
    main()
