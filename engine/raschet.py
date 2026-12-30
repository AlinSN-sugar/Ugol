# -*- coding: utf-8 -*-
"""
Облачный пересчёт «Уголь» — этап 1: полный расчёт БЕЗ Excel.

Работает в GitHub Actions (ubuntu) и на любом ПК с Python 3.11+.

Вход (всё в репозитории):
  engine/state.json           — история сезона, якоря-замеры, параметры
  manual_entries.csv          — записи с телефона (корень репозитория)
  engine/rp5_fact_cache.json  — кэш факта rp5 {дата: [Тд, Тн, срсут, точек]}
  engine/forecast_log.json    — дневник «прогноз → факт»
  engine/k_history.json       — история периодов калибровки
  engine/applied_entries.txt  — журнал применённых записей (повторы считаются)
Выход:
  dashboard.json              — данные веб-приложения (корень репозитория)
  + обновлённые файлы состояния (коммитит workflow)

Методика та же, что в obnovlenie.py / Excel-файле:
  Расход = k · (A + B · (24 − Тср.сут)),  Тср = (Тд + Тн)/2
  Остаток = вчера + загрузка − расход; ручные замеры — якоря цепочки
  План загрузок: в день X, когда остаток на начало < расхода X,
  загрузить до ёмкости бункера M1; при остатке < половины расхода
  загрузка переносится на день раньше (правило сайта).
"""
import csv
import gzip
import io
import json
import re
import time
import urllib.request
from collections import Counter, defaultdict
from datetime import date, datetime, timedelta
from pathlib import Path
from statistics import median
from zoneinfo import ZoneInfo

import requests

BASE = Path(__file__).resolve().parents[1]     # корень репозитория
ENG = BASE / "engine"

TZ = ZoneInfo("Asia/Krasnoyarsk")              # «сегодня» по времени дома

OM_LAT, OM_LON = 55.9505, 92.87                # с. Зыково
FACT_BACK = 14                                 # дней факта держать свежими
FCST_DAYS = 16                                 # горизонт Open-Meteo
K_MIN, K_MAX = 0.5, 2.0                        # диапазон адекватности k
K_WARN_LO, K_WARN_HI = 0.7, 1.5
K_FIT_MIN = 8                                  # периодов для авто-подбора A/B
K_FIT_R = 0.5

UA = {"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) Chrome/126.0",
      "Accept-Language": "ru-RU,ru;q=0.9"}
RP5_PAGE = ("https://rp5.ru/"
            "%D0%90%D1%80%D1%85%D0%B8%D0%B2_%D0%BF%D0%BE%D0%B3%D0%BE%D0%B4%D1%8B"
            "_%D0%B2_%D0%9A%D1%80%D0%B0%D1%81%D0%BD%D0%BE%D1%8F%D1%80%D1%81%D0%BA%D0%B5")
OM_MODELS = ("icon_seamless", "gfs_seamless", "ecmwf_ifs025",
             "gem_seamless", "ukmo_seamless")

STATE = ENG / "state.json"
FACT_CACHE = ENG / "rp5_fact_cache.json"
FCST_LOG = ENG / "forecast_log.json"
K_HISTORY = ENG / "k_history.json"
APPLIED = ENG / "applied_entries.txt"
BIAS_CACHE = ENG / "bias_cache.txt"
PHONE_CSV = BASE / "manual_entries.csv"
DASH = BASE / "dashboard.json"


def log(msg):
    print(msg, flush=True)


def today_local() -> date:
    return datetime.now(TZ).date()


# ---------------------------------------------------------------------------
# Погода: rp5 (факт) и Open-Meteo (прогноз) — перенесено из obnovlenie.py
# ---------------------------------------------------------------------------
def fetch_rp5_hourly(d1: date, d2: date) -> dict:
    """rp5 архив → {дата: [(час, T), ...]}."""
    s = requests.Session()
    s.headers.update(UA)
    page = s.get(RP5_PAGE, timeout=30).text
    m = re.search(r'name="wmo_id"[^>]*value="(\d+)"', page)
    if not m:
        raise RuntimeError("rp5: не нашёл wmo_id")
    link = None
    for attempt in range(4):
        resp = s.post("https://rp5.ru/responses/reFileSynop.php",
                      data={"wmo_id": m.group(1),
                            "a_date1": d1.strftime("%d.%m.%Y"),
                            "a_date2": d2.strftime("%d.%m.%Y"),
                            "f_ed3": str(d1.month), "f_ed4": str(d2.month),
                            "f_ed5": str(d2.day),
                            "f_pe": "1", "f_pe1": "2", "lng_id": "2"},
                      timeout=60).text
        mm = re.search(r'href=["\']?(https://a\d+\.rp5\.ru/[^"\'>]+?\.csv\.gz)',
                       resp)
        if mm:
            link = mm.group(1)
            break
        log(f"    rp5: попытка {attempt + 1} — сервер не отдал ссылку, пауза 30 с…")
        time.sleep(30)
    if not link:
        raise RuntimeError("rp5: ссылка на архив не получена")
    gz = s.get(link, timeout=120).content
    text = gzip.decompress(gz).decode("utf-8", errors="replace")
    rows = list(csv.reader(io.StringIO(text), delimiter=";"))
    ti = None
    for r in rows:
        if r and r[0].startswith("Местное время"):
            ti = r.index("T")
            break
    if ti is None:
        raise RuntimeError("rp5: нет заголовка в архиве")
    out = defaultdict(list)
    for r in rows:
        if not r or r[0].startswith(("#", "Местное время")):
            continue
        dt = datetime.strptime(r[0], "%d.%m.%Y %H:%M")
        try:
            t = float(r[ti])
        except (ValueError, IndexError):
            continue
        if t > -90:
            out[dt.date()].append((dt.hour, t))
    return dict(out)


def fetch_om_models(past_days: int, fcst_days: int) -> dict:
    """Open-Meteo, несколько моделей → {модель: {дата: [(час, T), ...]}}."""
    last_err = None
    for attempt in range(3):
        try:
            r = requests.get("https://api.open-meteo.com/v1/forecast",
                             params={"latitude": OM_LAT, "longitude": OM_LON,
                                     "hourly": "temperature_2m",
                                     "models": ",".join(OM_MODELS),
                                     "timezone": "Asia/Krasnoyarsk",
                                     "past_days": past_days,
                                     "forecast_days": fcst_days},
                             timeout=60)
            r.raise_for_status()
            break
        except requests.RequestException as e:
            last_err = e
            log(f"    Open-Meteo: попытка {attempt + 1} не удалась ({e}), пауза 5 с…")
            time.sleep(5)
    else:
        raise RuntimeError(f"Open-Meteo недоступен: {last_err}")
    h = r.json()["hourly"]
    times = h["time"]
    out = {}
    for suffix in OM_MODELS:
        vals = h.get("temperature_2m_" + suffix)
        if not vals:
            continue
        d = defaultdict(list)
        for dt_s, t in zip(times, vals):
            if t is None or t <= -90:
                continue
            dt = datetime.fromisoformat(dt_s)
            d[dt.date()].append((dt.hour, t))
        out[suffix] = dict(d)
    if not out:
        raise RuntimeError("Open-Meteo: ни одна модель не вернула данные")
    return out


def day_night(hours: list) -> tuple:
    """[(час, T), ...] → (Тд = среднее 9–18, Тн = среднее 21–08 через полночь)."""
    day = [t for h, t in hours if 9 <= h <= 18]
    night = [t for h, t in hours if h <= 8 or h >= 21]
    td = round(sum(day) / len(day), 1) if day else None
    tn = round(sum(night) / len(night), 1) if night else None
    return td, tn


def daily_mean(hours: list):
    return sum(t for _, t in hours) / len(hours) if hours else None


def load_fact_cache() -> dict:
    if FACT_CACHE.exists():
        try:
            raw = json.loads(FACT_CACHE.read_text(encoding="utf-8"))
            return {date.fromisoformat(k): v for k, v in raw.items()}
        except (ValueError, OSError):
            pass
    return {}


def save_fact_cache(cache: dict) -> None:
    raw = {d.isoformat(): v for d, v in sorted(cache.items())}
    FACT_CACHE.write_text(json.dumps(raw, ensure_ascii=False, indent=1),
                          encoding="utf-8")


def update_fact_cache(today: date) -> dict:
    """Обновить кэш факта: недостающие дни + перепроверка двух последних."""
    cache = load_fact_cache()
    d_from = today - timedelta(days=FACT_BACK)
    need = [d_from + timedelta(days=i)
            for i in range(FACT_BACK) if d_from + timedelta(days=i) < today]
    if cache:
        oldest = min(cache)
        if oldest < d_from:
            need = ([oldest + timedelta(days=i)
                     for i in range((d_from - oldest).days)] + need)
    missing = [d for d in need if d not in cache]
    recent = [d for d in (today - timedelta(days=1), today - timedelta(days=2))
              if d in cache and d not in missing]
    fetch_days = sorted(missing + recent)
    if not fetch_days:
        log(f"[ok] rp5 не нужен: факт в кэше ({len(cache)} дн.)")
        return cache
    log(f"[i] rp5: запрашиваю {len(fetch_days)} дн. "
        f"({fetch_days[0]:%d.%m}–{fetch_days[-1]:%d.%m})…")
    try:
        rp5 = fetch_rp5_hourly(fetch_days[0], fetch_days[-1])
    except Exception as e:
        log(f"[!] rp5 недоступен ({e}); факт берётся из кэша")
        return cache
    n_new = n_upd = 0
    for d, hh in rp5.items():
        if d >= today or len(hh) < 6:
            continue
        td, tn = day_night(hh)
        if td is None or tn is None:
            continue
        val = [td, tn, round(daily_mean(hh), 2), len(hh)]
        old = cache.get(d)
        old_pts = old[3] if isinstance(old, list) and len(old) >= 4 else None
        if old is None:
            cache[d] = val
            n_new += 1
        elif old_pts is None or len(hh) >= old_pts:
            cache[d] = val
            n_upd += 1
    save_fact_cache(cache)
    log(f"[ok] rp5: новых — {n_new}, обновлено — {n_upd}, всего — {len(cache)}")
    return cache


def load_fcst_log() -> dict:
    if FCST_LOG.exists():
        try:
            return json.loads(FCST_LOG.read_text(encoding="utf-8"))
        except (ValueError, OSError):
            pass
    return {}


def save_fcst_log(flog: dict, today: date) -> None:
    cutoff = (today - timedelta(days=60)).isoformat()
    flog = {d: v for d, v in flog.items() if d >= cutoff}
    FCST_LOG.write_text(json.dumps(flog, ensure_ascii=False, indent=1),
                        encoding="utf-8")


# ---------------------------------------------------------------------------
# Состояние и записи с телефона
# ---------------------------------------------------------------------------
def load_state() -> dict:
    st = json.loads(STATE.read_text(encoding="utf-8"))
    return st


def save_state(st: dict) -> None:
    STATE.write_text(json.dumps(st, ensure_ascii=False, indent=1),
                     encoding="utf-8")


def read_phone_entries() -> list:
    """manual_entries.csv → [(дата, 'load'|'ostatok', значение, 'ЧЧ:ММ'|'')]."""
    if not PHONE_CSV.exists():
        return []
    out = []
    for ln in PHONE_CSV.read_text(encoding="utf-8-sig").splitlines():
        parts = [x.strip() for x in ln.split(";")]
        if len(parts) >= 3 and parts[0] and parts[1] in ("load", "ostatok") \
                and parts[2]:
            out.append((parts[0], parts[1], parts[2],
                        parts[3] if len(parts) > 3 else ""))
    return out


def applied_counts() -> Counter:
    if APPLIED.exists():
        return Counter(ln.strip() for ln in
                       APPLIED.read_text(encoding="utf-8-sig").splitlines()
                       if ln.strip())
    return Counter()


def save_applied(applied: Counter) -> None:
    APPLIED.write_text("".join(ln + "\n" for ln in sorted(applied.elements())),
                       encoding="utf-8")


# ---------------------------------------------------------------------------
# Расчёт цепочки
# ---------------------------------------------------------------------------
def tsr_of(day: dict):
    if day.get("td") is None or day.get("tn") is None:
        return None
    return (day["td"] + day["tn"]) / 2


def ras_formula(st: dict, day: dict, k: float):
    """Суточный расход по формуле методики для этого дня."""
    t = tsr_of(day)
    if t is None:
        return None
    f = st["formula"]
    mult = 1.0 if day["kind"] == "fact" else k
    if day["kind"] == "fact" and day.get("ktemp") not in (None, 1.0):
        mult = day.get("ktemp")           # история: множитель из файла
    return mult * (f["A"] + f["B"] * (f["tin"] - t))


def apply_entries(st: dict, today: date, k: float) -> Counter:
    """Новые записи с телефона → в состояние. Возвращает журнал применённых."""
    phone = read_phone_entries()
    applied = applied_counts()
    if not phone:
        return applied
    days = {d["date"]: d for d in st["days"]}
    changed = False
    seen = Counter()
    # сначала загрузки, затем замеры (замер делают до загрузки)
    phone.sort(key=lambda e: 0 if e[1] == "load" else 1)
    for d_iso, kind, val, t_hhmm in phone:
        line = ";".join([d_iso, kind, val] + ([t_hhmm] if t_hhmm else []))
        seen[line] += 1
        if applied[line] >= seen[line]:
            continue
        try:
            v = float(val.replace(",", "."))
        except ValueError:
            continue
        day = days.get(d_iso)
        if day is None:
            continue
        if kind == "load":
            day["zag"] = v
            if date.fromisoformat(d_iso) >= today:
                st.setdefault("manual_loads", {})[d_iso] = v
            # пересчитать якорь-замер этого дня под новую загрузку
            zam = st.get("zam", {}).get(d_iso)
            if zam:
                t_h = hm_to_hours(zam[1])
                ras_d = ras_formula(st, day, k) or 0.0
                ost = round(zam[0] + v - ras_d * (1 - t_h / 24), 1)
                day["ost"] = ost
                st.setdefault("manual", {})[d_iso] = ost
            changed = True
        else:
            t_h = hm_to_hours(t_hhmm)
            st.setdefault("zam", {})[d_iso] = [v, t_hhmm or "12:00"]
            ras_d = ras_formula(st, day, k) or 0.0
            ost = round(v + (day.get("zag") or 0) - ras_d * (1 - t_h / 24), 1)
            day["ost"] = ost
            st.setdefault("manual", {})[d_iso] = ost
            changed = True
        applied[line] += 1
    if changed:
        save_applied(applied)
        log(f"[ok] Применено записей с телефона: "
            f"{sum(1 for l in seen if applied[l] <= seen[l])}")
    else:
        log("[i] новых записей с телефона нет")
    return applied


def hm_to_hours(s: str) -> float:
    try:
        hh, mm = (s or "12:00").split(":")
        return int(hh) + int(mm) / 60
    except (ValueError, AttributeError):
        return 12.0


def calibrate(st: dict, today: date):
    """k по последнему периоду «замер → замер»; история; авто-подбор A/B."""
    global K_CORR
    days = {d["date"]: d for d in st["days"]}
    manual = sorted(st.get("manual", {}).items())
    zam = st.get("zam", {})
    zero_days = {d for d, v in zam.items() if float(v[0]) <= 0.5}
    spans = []
    for (d1, v1), (d2, v2) in zip(manual, manual[1:]):
        dd = date.fromisoformat(d1) + timedelta(days=1)
        end = date.fromisoformat(d2)
        sum_z = sum_c = 0.0
        n = 0
        ok = True
        tsr_list = []
        while dd <= end:
            day = days.get(dd.isoformat())
            t = tsr_of(day) if day else None
            if day is None or t is None or day.get("ras") is None:
                ok = False
                break
            tsr_list.append(t)
            sum_z += day.get("zag") or 0.0
            f = st["formula"]
            sum_c += f["A"] + f["B"] * (f["tin"] - t)
            n += 1
            dd += timedelta(days=1)
        if not (ok and n and sum_c > 0):
            continue
        fact = v1 + sum_z - v2
        burn = v2 <= 0.5 or any(d1 < zd <= d2 for zd in zero_days)
        if fact <= 0:
            continue
        k_span = fact / sum_c
        if not burn and not K_MIN <= k_span <= K_MAX:
            log(f"[!] Период {d1[8:10]}.{d1[5:7]}–{d2[8:10]}.{d2[5:7]} пропущен: "
                f"k = {k_span:.2f} вне диапазона")
            continue
        spans.append((d1, d2, n, fact, sum_c, k_span,
                      sum(tsr_list) / len(tsr_list), burn))
    K_CORR = 1.0
    if spans:
        log("-" * 60)
        log("Оценка формулы по ручным замерам остатка:")
        for d1, d2, n, f_, c_, k, tm, burn in spans:
            log(f"  {d1[8:10]}.{d1[5:7]}–{d2[8:10]}.{d2[5:7]} ({n} дн.): "
                f"факт {f_:.1f} vs расчёт {c_:.1f} → k = {k:.3f} "
                f"(Тср {tm:+.1f}°)" + (" ← выгорание" if burn else ""))
        good = [s for s in spans if not s[7]]
        if good:
            K_CORR = good[-1][5]
            log(f"[ok] k по последнему периоду ({good[-1][0]}–{good[-1][1]}): "
                f"k = {K_CORR:.3f}")
        else:
            log("[!] Все периоды закончились выгоранием — k = 1")
        if not K_WARN_LO <= K_CORR <= K_WARN_HI:
            log(f"[!] k = {K_CORR:.3f} заметно отклоняется от 1")
        # история периодов
        hist = []
        if K_HISTORY.exists():
            try:
                hist = json.loads(K_HISTORY.read_text(encoding="utf-8"))
            except (ValueError, OSError):
                hist = []
        for d1, d2, n, f_, c_, k, tm, burn in spans:
            e = {"d1": d1, "d2": d2, "days": n, "fact": round(f_, 2),
                 "calc": round(c_, 2), "tsr": round(tm, 2), "burn": burn}
            hist = [h for h in hist if h.get("d1") != e["d1"]
                    or h.get("d2") != e["d2"]]
            hist.append(e)
        hist.sort(key=lambda h: h["d2"])
        K_HISTORY.write_text(json.dumps(hist, ensure_ascii=False, indent=1),
                             encoding="utf-8")
        good_h = [h for h in hist if not h.get("burn")]
        if len(good_h) >= K_FIT_MIN:
            pts = [(st["formula"]["tin"] - h["tsr"], h["fact"] / h["days"])
                   for h in good_h]
            n_ = len(pts)
            mx = sum(p[0] for p in pts) / n_
            my = sum(p[1] for p in pts) / n_
            sxx = sum((p[0] - mx) ** 2 for p in pts)
            sxy = sum((p[0] - mx) * (p[1] - my) for p in pts)
            syy = sum((p[1] - my) ** 2 for p in pts)
            b_fit = sxy / sxx if sxx > 1e-9 else 0.0
            a_fit = my - b_fit * mx
            r_ = sxy / (sxx * syy) ** 0.5 if sxx > 1e-9 and syy > 1e-9 else 0.0
            log(f"[i] Зависимость ({n_} пер.): {a_fit:.1f} + {b_fit:.2f}·(24−Т), "
                f"r = {r_:.2f}")
            if abs(r_) >= K_FIT_R and 0.5 <= b_fit <= 4.0:
                st["formula"]["A"] = round(a_fit, 2)
                st["formula"]["B"] = round(b_fit, 2)
                K_CORR = 1.0
                log("[ok] Зависимость заложена в формулу, k = 1")
        else:
            log(f"[i] История периодов: {len(good_h)}/{K_FIT_MIN} — накапливаем")
        log("-" * 60)
    else:
        log("[i] Ручных замеров нет — k = 1")
    return K_CORR


def recompute_chain(st: dict, today: date, k: float) -> None:
    """Пересчёт: погода, расход (с today — по формуле с k), план, остатки."""
    days_by_d = {d["date"]: d for d in st["days"]}
    # --- расход/остатки от последнего якоря и плановые загрузки ---
    manual = sorted(st.get("manual", {}).items())
    M1 = st.get("capacity") or 400.0
    window_end = today + timedelta(days=FCST_DAYS - 1)
    all_future = [d for d in st["days"]
                  if today <= date.fromisoformat(d["date"])]
    # точка старта цепочки: последний якорь
    if manual:
        start_iso = manual[-1][0]
    else:
        last_fact = [d for d in st["days"]
                     if d["kind"] == "fact" and d.get("ost") is not None]
        start_iso = last_fact[-1]["date"] if last_fact else None
    # расход для всех дней от today (формула с k; история не трогаем)
    for d in st["days"]:
        dd = date.fromisoformat(d["date"])
        if dd >= today:
            d["ras"] = ras_formula(st, d, k)
    # остаток на конец today (если сегодня нет якоря — по цепочке)
    if start_iso is None or date.fromisoformat(start_iso) < today:
        prev = days_by_d.get((today - timedelta(days=1)).isoformat())
        cur = days_by_d.get(today.isoformat())
        if prev and cur and prev.get("ost") is not None \
                and cur.get("ras") is not None:
            if today.isoformat() not in st.get("manual", {}):
                cur["ost"] = prev["ost"] + (cur.get("zag") or 0) - cur["ras"]
    # план: сброс плановых загрузок (кроме ручных) на future-дни
    manual_loads = st.get("manual_loads", {})
    for d in all_future:
        di = d["date"]
        dd = date.fromisoformat(di)
        if dd > today and di not in manual_loads:
            d["zag"] = 0.0
    # расстановка плана: день X, когда остаток на начало < расхода X
    # ost здесь — остаток на КОНЕЦ today (якорь/цепочка учтены выше),
    # поэтому today в цикле пропускается без добавления
    ost = None
    cur = days_by_d.get(today.isoformat())
    if cur and cur.get("ost") is not None:
        ost = cur["ost"]
    plan = {}
    for d in all_future:
        di = d["date"]
        dd = date.fromisoformat(di)
        if dd <= today or ost is None or d.get("ras") is None:
            continue
        if di in manual_loads:
            zag = manual_loads[di]
        elif ost < d["ras"]:
            zag = round(M1 - ost, 1)
            plan[di] = True
        else:
            zag = 0.0
        d["zag"] = zag
        d["ost"] = round(ost + zag - d["ras"], 1)
        ost = d["ost"]
    # перенос на день раньше: остаток на начало < половины расхода дня
    for _ in range(50):
        shifted = False
        for i, d in enumerate(all_future):
            di = d["date"]
            dd = date.fromisoformat(di)
            if dd <= today + timedelta(days=1) or di not in plan:
                continue
            if not d.get("zag"):
                continue
            prev_d = all_future[i - 1]
            ost_start = prev_d.get("ost")
            if ost_start is None:
                continue
            if ost_start < (d["ras"] or 0) / 2:
                prev_d["zag"] = (prev_d.get("zag") or 0) + d["zag"]
                d["zag"] = 0.0
                plan.pop(di, None)
                plan[prev_d["date"]] = True
                shifted = True
                break
        if not shifted:
            break
        # пересчёт цепочки после переноса
        ost = None
        cur = days_by_d.get(today.isoformat())
        if cur and cur.get("ost") is not None:
            ost = cur["ost"]
        for d in all_future:
            dd = date.fromisoformat(d["date"])
            if dd <= today or ost is None or d.get("ras") is None:
                continue
            d["ost"] = ost + (d.get("zag") or 0) - d["ras"]
            ost = d["ost"]
    # финальная цепочка остатков (от today вперёд)
    ost = None
    cur = days_by_d.get(today.isoformat())
    if cur and cur.get("ost") is not None:
        ost = cur["ost"]
    for d in all_future:
        dd = date.fromisoformat(d["date"])
        if dd <= today or ost is None or d.get("ras") is None:
            continue
        d["ost"] = round(ost + (d.get("zag") or 0) - d["ras"], 1)
        ost = d["ost"]


def update_weather(st: dict, today: date, cache: dict, ens: dict,
                   model_bias: dict) -> None:
    days_by_d = {d["date"]: d for d in st["days"]}
    win_end = today + timedelta(days=FCST_DAYS - 1)
    # факт rp5 — в прошедшие дни
    n_fact = 0
    for d_iso, d in days_by_d.items():
        dd = date.fromisoformat(d_iso)
        if dd < today and dd in cache:
            td, tn = cache[dd][0], cache[dd][1]
            if d.get("td") != td or d.get("tn") != tn:
                n_fact += 1
            d["td"], d["tn"] = td, tn
            if dd < today and d.get("kind") != "fact":
                d["kind"] = "fact"
    # прогноз ансамбля — с today по окно
    n_fcst = 0
    for i in range(FCST_DAYS):
        dd = today + timedelta(days=i)
        d = days_by_d.get(dd.isoformat())
        if d is None or dd not in ens or len(ens[dd]) < 6:
            continue
        td, tn = day_night(ens[dd])
        if td is None:
            continue
        d["td"], d["tn"] = td, tn
        if d.get("kind") != "forecast":
            d["kind"] = "forecast"
            n_fcst += 1
    log(f"[ok] Погода: факт обновлён в {n_fact} дн., прогноз — {n_fcst} дн.")


def build_dashboard(st: dict, today: date, k: float, model_bias: dict,
                    flog: dict) -> dict:
    days = sorted(st["days"], key=lambda d: d["date"])
    accuracy = {}
    buckets = {"1–3 дня": (1, 3), "4–7 дней": (4, 7), "8–16 дней": (8, 16)}
    acc = {kk: [] for kk in buckets}
    for d_iso, v in flog.items():
        fact = v.get("fact")
        if not fact:
            continue
        dd = date.fromisoformat(d_iso)
        for run_iso, td, tn in v.get("fcst", []):
            h = (dd - date.fromisoformat(run_iso)).days
            if td is None or tn is None or h <= 0:
                continue
            err = abs((td + tn) / 2 - (fact[0] + fact[1]) / 2)
            for name, (lo, hi) in buckets.items():
                if lo <= h <= hi:
                    acc[name].append(err)
    accuracy = {name: ([round(sum(v_) / len(v_), 1), len(v_)] if v_
                       else [None, 0]) for name, v_ in acc.items()}
    history = []
    for d_iso in sorted(flog, reverse=True)[:21]:
        v = flog[d_iso]
        history.append({"date": d_iso, "fact": v.get("fact"),
                        "fcst": sorted(v.get("fcst", []), reverse=True)})
    return {
        "generated": datetime.now(TZ).isoformat(timespec="seconds"),
        "today": today.isoformat(),
        "k": round(k, 3),
        "capacity": st.get("capacity"),
        "days": days,
        "past": st.get("past", []),
        "accuracy": accuracy,
        "history": history,
        "stock": st.get("stock"),
        "boiler": st.get("boiler"),
        "params": {
            "lat": OM_LAT, "lon": OM_LON,
            "models": list(OM_MODELS),
            "bias": {n: (round(b, 2) if b is not None else None)
                     for n, b in model_bias.items()},
            "formula": dict(st["formula"]),
            "fcst_days": FCST_DAYS,
        },
    }


def main() -> int:
    today = today_local()
    log(f"[i] Облачный пересчёт, сегодня {today:%d.%m.%Y}")
    st = load_state()
    flog = load_fcst_log()

    # погода
    cache = update_fact_cache(today)
    log("[i] Open-Meteo: 5 моделей, прошлое + 16 дней прогноза…")
    om = fetch_om_models(past_days=FACT_BACK, fcst_days=FCST_DAYS)
    log("[ok] Модели: " + ", ".join(om))
    # поправка моделей к факту rp5
    d_from = today - timedelta(days=FACT_BACK)
    model_bias = {}
    for name, series in om.items():
        diffs = []
        for d in sorted(cache):
            if d >= today or d < d_from or d not in series or len(series[d]) < 6:
                continue
            diffs.append(cache[d][2] - daily_mean(series[d]))
        model_bias[name] = sum(diffs) / len(diffs) if diffs else None
    if all(b is None for b in model_bias.values()) and BIAS_CACHE.exists():
        b0 = float(BIAS_CACHE.read_text(encoding="ascii"))
        model_bias = {n: b0 for n in om}
        log(f"[ok] Поправка всех моделей из кэша: {b0:+.1f} °C")
    else:
        log("[ok] Поправки моделей к rp5: "
            + ", ".join(f"{n.split('_')[0]} {model_bias[n]:+.1f}"
                        for n in om if model_bias[n] is not None))
    hourly = defaultdict(lambda: defaultdict(list))
    # поправка в тёплую сторону ограничена +1.5° (только для прогноза):
    # в фронте холода модели занижают холод, и тёплая поправка опасна;
    # в холодную сторону — без ограничений (расход лучше завысить)
    BIAS_WARM_CAP = 1.5
    for name, series in om.items():
        b = model_bias[name] if model_bias[name] is not None else 0.0
        for d, hh in series.items():
            b_eff = min(b, BIAS_WARM_CAP) if d >= today else b
            for h, t in hh:
                hourly[d][h].append(t + b_eff)
    ens = {d: [(h, median(ts)) for h, ts in sorted(hh.items())]
           for d, hh in hourly.items()}
    ens_b = [b for b in model_bias.values() if b is not None]
    if ens_b:
        BIAS_CACHE.write_text(f"{sum(ens_b) / len(ens_b):.2f}", encoding="ascii")

    # записи с телефона → состояние
    apply_entries(st, today, k=st.get("k", 1.0))
    # калибровка k
    k = calibrate(st, today)
    st["k"] = round(k, 6)

    # показания котла с control.zota.ru (engine/zota.py, Playwright);
    # при сбое оставляем прошлые показания (со старой меткой updated)
    try:
        import zota
        st["boiler"] = zota.fetch_boiler(timeout=120)
        log("[ok] Данные котла получены: "
            + str({kk: st["boiler"].get(kk)
                   for kk in ("power", "supply", "ret", "room")}))
    except Exception as e:
        log(f"[!] Котёл пропущен: {e}")

    # живая поправка прогноза: текущая температура Open-Meteo (та же, что
    # в шапке сайта) против прогноза движка на этот же час. Во время
    # резких фронтов прогноз запаздывает — накопленную разницу (медиана,
    # ограничение ±8°, от 3 точек) применяем к остатку прогноза.
    try:
        r = requests.get("https://api.open-meteo.com/v1/forecast",
                         params={"latitude": OM_LAT, "longitude": OM_LON,
                                 "current": "temperature_2m",
                                 "timezone": "Asia/Krasnoyarsk"}, timeout=30)
        cur_om = r.json().get("current", {}).get("temperature_2m")
    except Exception as e:
        cur_om = None
        log(f"[!] Текущая OM недоступна: {e}")
    if cur_om is not None:
        fc_now = dict(ens.get(today, [])).get(datetime.now(TZ).hour)
        if fc_now is not None:
            hist = st.setdefault("live_hist", [])
            hist.append([today.isoformat(), round(cur_om, 1), round(fc_now, 1)])
            del hist[:-30]
            offs = [a - b for _, a, b in hist]
            if len(offs) >= 3:
                lb = max(-8.0, min(8.0, median(offs)))
                st["live_bias"] = round(lb, 2)
                log(f"[ok] Живая поправка (факт−прогноз): {lb:+.1f}° "
                    f"(точек: {len(offs)})")
                for d in list(ens):
                    if d >= today:
                        ens[d] = [(h, t + lb) for h, t in ens[d]]

    # погода в дни состояния
    update_weather(st, today, cache, ens, model_bias)
    # дневник прогнозов
    days_by_d = {d["date"]: d for d in st["days"]}
    for d, v in cache.items():
        if d < today:
            flog.setdefault(d.isoformat(), {})["fact"] = [v[0], v[1]]
    for i in range(FCST_DAYS):
        dd = today + timedelta(days=i)
        if dd in ens and len(ens[dd]) >= 6:
            td, tn = day_night(ens[dd])
            if td is None:
                continue
            e = flog.setdefault(dd.isoformat(), {}).setdefault("fcst", [])
            e[:] = [x for x in e if x[0] != today.isoformat()]
            e.append([today.isoformat(), td, tn])
    save_fcst_log(flog, today)
    # цепочка, план, остатки
    recompute_chain(st, today, k)
    save_state(st)
    # dashboard.json
    dash = build_dashboard(st, today, k, model_bias, flog)
    DASH.write_text(json.dumps(dash, ensure_ascii=False, indent=1),
                    encoding="utf-8")
    log(f"[ok] dashboard.json обновлён (k = {round(k, 3)})")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
