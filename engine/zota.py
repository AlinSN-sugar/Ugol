# -*- coding: utf-8 -*-
"""
Показания котла с control.zota.ru (панель Stakhanov) — облачная версия.

Отличия от ПК-версии (zota.py в папке проекта):
  • сессия (cookies) берётся из engine/zota_state.json — в репозитории её
    НЕТ, workflow записывает её из секрета ZOTA_STATE перед запуском;
  • ручного входа нет: если сессии нет или она истекла, fetch_boiler
    бросает исключение — raschet.py пропускает котёл без сбоя;
  • браузер — chromium из playwright (Edge есть только на Windows);
  • снимок схемы сохраняется в scheme.png в корне репозитория.
"""
import json
import re
import time
from pathlib import Path

from playwright.sync_api import sync_playwright

DIR = Path(__file__).parent
STATE = DIR / "zota_state.json"       # сессия (в репозиторий не попадает)
SCHEME = DIR.parent / "scheme.png"    # снимок схемы — на сайт
URL = "https://control.zota.ru/Stakhanov/566"

# как названия карточек на панели мапятся в наши поля
FIELDS = {
    "Режим работы котла": "power",
    "Температура котла": "temps",
    "Температура помещения": "room",
    "Сейчас на улице": "street",   # так карточка названа в веб-панели
    "Температура улицы": "street", # так — в паспорте
    "Насос Рециркуляции": "pump_recirc",
    "Насос ЦО": "pump_co",
    "Насос ГВС": "pump_gvs",
}


def _num(s):
    """'69°C' -> 69.0; иначе None."""
    m = re.search(r"-?\d+(?:[.,]\d+)?", s or "")
    return float(m.group().replace(",", ".")) if m else None


def _parse(page):
    cards = page.evaluate(
        """[...document.querySelectorAll('.BigCard')].map(c => {
             const rows = [...c.querySelectorAll('*')].filter(e =>
               e.children.length === 0 && e.textContent && e.textContent.trim());
             return { head: (rows[0]?.textContent || '').trim(),
                      pairs: rows.slice(1).map(e => e.textContent.trim()) }; })"""
    )
    d = {}
    for c in cards:
        key = FIELDS.get(c["head"])
        if not key:
            continue
        p = c["pairs"]
        if key == "power":
            d.update(power=_num(p[1]) if len(p) > 1 else None,
                     power_min=_num(p[3]) if len(p) > 3 else None,
                     power_max=_num(p[5]) if len(p) > 5 else None)
        elif key == "temps":
            d.update(supply=_num(p[1]) if len(p) > 1 else None,
                     supply_set=_num(p[3]) if len(p) > 3 else None,
                     ret=_num(p[5]) if len(p) > 5 else None)
        elif key == "room":
            d.update(room=_num(p[1]) if len(p) > 1 else None,
                     room_set=_num(p[3]) if len(p) > 3 else None)
        elif key == "street":
            # первое число в карточке — текущая уличная температура
            d["street"] = next((_num(x) for x in p if _num(x) is not None),
                               None)
        elif key == "pump_recirc":
            d["pump_recirc"] = p[p.index("Состояние насоса") + 1] \
                if "Состояние насоса" in p else None
        elif key == "pump_co":
            d["pump_co"] = p[p.index("Состояние насоса") + 1] \
                if "Состояние насоса" in p else None
        elif key == "pump_gvs":
            d["pump_gvs"] = p[p.index("Состояние насоса") + 1] \
                if "Состояние насоса" in p else None
            d["gvs"] = _num(p[1]) if len(p) > 1 else None
            d["gvs_set"] = _num(p[3]) if len(p) > 3 else None
    return d


def _login(page, timeout=60):
    """Автовход на /Login по секретам ZOTA_USER/ZOTA_PASS."""
    import os
    user = os.environ.get("ZOTA_USER", "")
    pwd = os.environ.get("ZOTA_PASS", "")
    if not user or not pwd:
        raise RuntimeError("нет секретов ZOTA_USER/ZOTA_PASS — вход невозможен")
    page.fill("#inputUsername", user, timeout=timeout * 1000)
    page.fill("#inputPassword", pwd, timeout=timeout * 1000)
    page.get_by_role("button", name="Войти").click(timeout=timeout * 1000)
    # после входа панель догружается — ждём исчезновения /Login
    page.wait_for_url(lambda u: "/Login" not in u, timeout=timeout * 1000)


def fetch_boiler(timeout=120):
    """Возвращает dict показаний котла (или бросает исключение).

    Порядок: пробуем сохранённую сессию (STATE); если сайт отправил на
    /Login (сессия не действует с этого IP) — входим по секретам
    ZOTA_USER/ZOTA_PASS. Поэтому STATE может и отсутствовать.
    """
    with sync_playwright() as pw:
        browser = pw.chromium.launch(headless=True)
        kw = dict(locale="ru-RU", viewport={"width": 1280, "height": 900})
        if STATE.exists():
            kw["storage_state"] = str(STATE)
        ctx = browser.new_context(**kw)
        page = ctx.new_page()
        page.goto(URL, timeout=60000)
        if "/Login" in page.url:
            # сайт не пускает куки с нового IP — входим по логину/паролю
            _login(page)
            # после входа открывается список котлов — идём на панель котла
            page.goto(URL, timeout=60000)
        if not page.url.rstrip("/").endswith("/Stakhanov/566"):
            page.goto(URL, timeout=60000)
        # ждём, пока по каналу придут данные; карточки могут быть в DOM,
        # но скрыты — поэтому сначала ждём attached, потом visible
        try:
            page.wait_for_selector(".BigCard", state="attached",
                                   timeout=timeout * 1000)
            page.wait_for_selector(".BigCard", state="visible",
                                   timeout=20000)
        except Exception:
            # диагностика: что реально на странице
            try:
                info = page.evaluate(
                    """() => ({url: location.href, title: document.title,
                               cards: document.querySelectorAll('.BigCard').length,
                               body: document.body.innerText
                                     .replace(/\\s+/g, ' ').slice(0, 600)})""")
                print("[zota] диагностика: " + json.dumps(info, ensure_ascii=False),
                      flush=True)
            except Exception as e:
                print(f"[zota] диагностика не удалась: {e}", flush=True)
            raise
        # цифры могли ещё доехать — подождём стабилизации
        for _ in range(10):
            data = _parse(page)
            if data.get("power") is not None:
                break
            time.sleep(1)
        if data.get("power") is None:
            raise RuntimeError("показания мощности не получены")
        # снимок схемы котла (вкладка «Схема»): слои SVG с температурами
        try:
            page.get_by_text("Схема", exact=True).first.click(timeout=5000)
            page.wait_for_selector(".Scheme", timeout=20000)
            time.sleep(3)               # подписи температур доезжают по каналу
            page.locator(".Scheme").screenshot(path=str(SCHEME))
            # обрезаем пустые поля — без них схема на телефоне слишком мелкая
            try:
                from PIL import Image
                im = Image.open(SCHEME)
                w, h = im.size
                im.crop((0, int(h * 0.085), int(w * 0.68),
                         int(h * 0.96))).save(SCHEME)
            except Exception:
                pass
            data["scheme_at"] = time.strftime("%Y-%m-%dT%H:%M:%S")
        except Exception as e:
            print(f"[!] Схема не снята: {e}", flush=True)
        data["updated"] = time.strftime("%Y-%m-%dT%H:%M:%S")
        ctx.close()
        browser.close()
        return data
