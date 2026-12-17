#!/usr/bin/env python3
"""Сборщик данных BusOnline. Запускается GitHub Actions каждые 5 минут.
Читает таблицы, машины на линии и маршруты, пишет результат в папку data/."""
import io
import json
import os
import re
import urllib.request
import zipfile
import xml.etree.ElementTree as ET
from concurrent.futures import ThreadPoolExecutor
from datetime import datetime, timedelta, timezone

MINSK = timezone(timedelta(hours=3))
UA = ("Mozilla/5.0 (Linux; Android 14; Pixel 7) AppleWebKit/537.36 "
      "(KHTML, like Gecko) Chrome/120.0.0.0 Mobile Safari/537.36")
API = "https://transport-by.app/api/"
SHEET_IDS = [
    "1MhkkUj_f86jPrw49tMrLJc5jIUPSt1oo1UqVPAOifFk",  # актуальная минская таблица
    "1slfpP3gke_yUaKksuATcFkm5HoOW4dN4Php9dMArMKk",  # таблица по всем городам
]
SKIP_TAB = re.compile(r"маршрут|такси|гадалок|гомельская", re.I)
GONE_TAB = re.compile(r"выбыв|бывш|списан", re.I)
DEFAULT_CITY = "Минск"
KNOWN_CITIES = [
    "Минск", "Гомель", "Могилёв", "Витебск", "Брест", "Гродно", "Барановичи", "Березино",
    "Борисов", "Бобруйск", "Пинск", "Лида", "Солигорск", "Орша", "Полоцк", "Новополоцк",
    "Слуцк", "Жлобин", "Речица", "Осиповичи", "Мозырь", "Светлогорск", "Кобрин",
    "Молодечно", "Жодино", "Смолевичи", "Фаниполь",
]
LAT_TO_CYR = str.maketrans({"A": "А", "B": "В", "E": "Е", "K": "К", "M": "М", "H": "Н",
                            "O": "О", "P": "Р", "C": "С", "T": "Т", "X": "Х", "Y": "У"})


def norm(s):
    return "".join(ch for ch in s.upper().translate(LAT_TO_CYR) if ch.isalnum())


def keys(*names):
    return {norm(n) for n in names}


TRAM_KEYS = keys("БКМ 60201", "БКМ 60201МН", "БКМ 811Т", "БКМ 84300М")
TROLLEY_KEYS = keys("МАЗ-303Т20", "МАЗ-303Т22", "МАЗ-203Т70", "БКМ 321", "БКМ 333",
                    "БКМ 32100D", "БКМ 32102", "БКМ 33305", "БКМ 43300D")
BUS_KEYS = keys(
    "Higer KLQ6141KQ", "Higer V12 Pro", "Yutong C12PRO (ZK6128H)", "Zhongtong LCK6129H1",
    "Авиор-4822", "АКтава/Любава АВР-19 (Volkswagen Crafter)",
    "МАЗ-103.065", "МАЗ-103.465", "МАЗ-103.476", "МАЗ-103.562", "МАЗ-103.564",
    "МАЗ-105.065", "МАЗ-105.465", "МАЗ-107.066", "МАЗ-107.466", "МАЗ-107.468", "МАЗ-107.485",
    "МАЗ-203.015", "МАЗ-203.016", "МАЗ-203.065", "МАЗ-203.068", "МАЗ-203.069", "МАЗ-203.076",
    "МАЗ-203.088", "МАЗ-203.115", "МАЗ-203.169", "МАЗ-206.047", "МАЗ-206.060",
    "МАЗ-215.069", "МАЗ-215.169", "МАЗ-216.047", "МАЗ-216.066", "МАЗ-251.062",
    "МАЗ-281.040", "МАЗ-281.120 Лира", "МАЗ-303.047", "МАЗ-303.065", "МАЗ-303.Е10", "МАЗ-350.047",
    "Неман-420222", "Неман-420234-511", "Неман-420224-511",
)
ELECTROBUS_RE = re.compile(r"^БКМЕ(321|433)")
NS = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
RNS = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"


def clean_city(s):
    return re.sub(r"^(г\.?|город)\s+", "", s.strip(), flags=re.I).strip(" .,;")


def city_from(text):
    low = text.lower()
    for c in KNOWN_CITIES:
        if c.lower() in low:
            return c
    return None


def kind_for(tab, model, park):
    key = norm(model)
    if key in TRAM_KEYS:
        return "Трамвай"
    if key in TROLLEY_KEYS:
        return "Троллейбус"
    if key in BUS_KEYS:
        return "Автобус"
    if ELECTROBUS_RE.search(key):
        return "Электробус"
    if "трам" in park.lower():
        return "Трамвай"
    t = tab.lower()
    if "троллейб" in t:
        return "Троллейбус"
    if "трамва" in t:
        return "Трамвай"
    return "Автобус"


def col_index(ref):
    n = 0
    for ch in ref:
        if not ch.isalpha():
            break
        n = n * 26 + (ord(ch.upper()) - 64)
    return n - 1


def read_xlsx(data):
    z = zipfile.ZipFile(io.BytesIO(data))
    sst = []
    if "xl/sharedStrings.xml" in z.namelist():
        root = ET.fromstring(z.read("xl/sharedStrings.xml"))
        for si in root.iter(NS + "si"):
            sst.append("".join(t.text or "" for t in si.iter(NS + "t")))
    rels = {}
    for r in ET.fromstring(z.read("xl/_rels/workbook.xml.rels")):
        rels[r.get("Id")] = r.get("Target")
    wb = ET.fromstring(z.read("xl/workbook.xml"))
    out = []
    for sh in wb.iter(NS + "sheet"):
        target = rels.get(sh.get(RNS + "id"))
        if not target:
            continue
        path = target[1:] if target.startswith("/") else "xl/" + target
        root = ET.fromstring(z.read(path))
        rows = []
        for row in root.iter(NS + "row"):
            cells = []
            for c in row.findall(NS + "c"):
                idx = col_index(c.get("r", ""))
                if idx < 0:
                    idx = len(cells)
                t = c.get("t", "")
                v = c.find(NS + "v")
                val = ""
                if t == "s" and v is not None and v.text is not None:
                    i = int(v.text)
                    val = sst[i] if i < len(sst) else ""
                elif t == "inlineStr":
                    val = "".join(x.text or "" for x in c.iter(NS + "t"))
                elif v is not None and v.text is not None:
                    val = v.text
                while len(cells) <= idx:
                    cells.append("")
                cells[idx] = val.strip()
            rows.append(cells)
        out.append((sh.get("name", ""), rows))
    return out


def cars_from(rows, tab):
    is_code = re.compile(r"^(код|id)(?![^\W\d_])", re.I)
    is_plate = re.compile(r"гос|борт|рег", re.I)
    is_city = re.compile(r"город", re.I)
    is_park = re.compile(r"парк", re.I)
    is_model = re.compile(r"модел", re.I)
    h = next((i for i, r in enumerate(rows) if any(is_code.search(c.strip()) for c in r)), -1)
    if h < 0:
        h = next((i for i, r in enumerate(rows) if any(is_plate.search(c) for c in r)), -1)
    if h < 0:
        return []
    head = [c.strip() for c in rows[h]]

    def col(rx):
        for i, c in enumerate(head):
            if rx.search(c):
                return i
        return None

    code_c, plate_c, city_c = col(is_code), col(is_plate), col(is_city)
    park_c, model_c = col(is_park), col(is_model)

    def cell(r, j):
        return "" if j is None or j >= len(r) else r[j].strip()

    out = []
    for r in rows[h + 1:]:
        plate = cell(r, plate_c)
        if not plate:
            continue
        city_raw = clean_city(cell(r, city_c))
        city = city_from(city_raw) or city_raw or city_from(tab) or DEFAULT_CITY
        park = cell(r, park_c)
        if not park:
            park = city_raw if (city_raw and city_raw != city) else ""
        if not park:
            park = "Без парка"
        if park.upper() in ("ТМП", "ТРАМ"):
            park = "Трампарк"
        model = cell(r, model_c)
        out.append({
            "plate": plate,
            "id": cell(r, code_c).split(".")[0],
            "city": city,
            "park": park,
            "kind": kind_for(tab, model, park),
            "model": model,
        })
    return out


def fetch_xlsx(sid):
    url = f"https://docs.google.com/spreadsheets/d/{sid}/export?format=xlsx"
    req = urllib.request.Request(url, headers={"User-Agent": UA})
    with urllib.request.urlopen(req, timeout=60) as resp:
        data = resp.read()
    if data[:2] != b"PK":
        raise RuntimeError(f"таблица {sid[:6]}: нет доступа «по ссылке»")
    return data


def build_fleet(errors, parts):
    cars = []
    for sid in SHEET_IDS:
        try:
            for name, rows in read_xlsx(fetch_xlsx(sid)):
                if GONE_TAB.search(name) or SKIP_TAB.search(name):
                    continue
                found = cars_from(rows, name)
                cars += found
                parts.append(f"{name} {len(found)}")
        except Exception as e:
            errors.append(f"таблица {sid[:6]}: {e}")
    return cars


def boxes():
    south, north, west, east, n = 51.2, 56.2, 23.1, 32.9, 5
    out = []
    for i in range(n):
        for j in range(n):
            out.append((south + (north - south) * i / n, west + (east - west) * j / n,
                        south + (north - south) * (i + 1) / n, west + (east - west) * (j + 1) / n))
    return out


def parse_stream(text):
    dec = json.JSONDecoder()
    i, n, res = 0, len(text), []
    while True:
        while i < n and text[i] in " \r\n\t,":
            i += 1
        if i >= n:
            break
        try:
            obj, i = dec.raw_decode(text, i)
        except ValueError:
            break
        res.append(obj)
    return res


def num(v, default=0.0):
    try:
        return float(v)
    except (TypeError, ValueError):
        return default


def fetch_box(b):
    south, west, north, east = b
    body = json.dumps({
        "Point1": {"Latitude": north, "Longitude": west},
        "Point2": {"Latitude": south, "Longitude": east},
    }).encode("utf-8")
    req = urllib.request.Request(API + "GetRectangleVehicles", data=body, method="POST", headers={
        "Content-Type": "application/json", "User-Agent": UA, "Connection": "close"})
    with urllib.request.urlopen(req, timeout=40) as resp:
        text = resp.read().decode("utf-8")
    out = []
    for obj in parse_stream(text):
        res = obj.get("result") if isinstance(obj, dict) else None
        if not res:
            continue
        vid = str(res.get("VehicleId", ""))
        vtype = res.get("Type")
        if not vid or vtype == 3:  # 3 – такси, пропускаем как в боте
            continue
        pt = res.get("Point") or {}
        out.append({
            "id": vid,
            "route": str(res.get("Number", "")),
            "rid": str(res.get("RouteId", "")),
            "vtype": int(vtype) if vtype is not None else -1,
            "lat": num(pt.get("Latitude")),
            "lon": num(pt.get("Longitude")),
            "speed": num(res.get("Speed")),
        })
    return out


def fetch_live(errors):
    vehicles = {}
    ok = 0
    with ThreadPoolExecutor(8) as ex:
        futures = [ex.submit(fetch_box, b) for b in boxes()]
        for f in futures:
            try:
                for v in f.result(timeout=120):
                    vehicles.setdefault(v["id"], v)
                ok += 1
            except Exception as e:
                errors.append(str(e))
    if ok == 0:
        raise RuntimeError("сервер транспорта не отвечает: " + "; ".join(errors[:2]))
    return list(vehicles.values())


def learn_routes(on_line, index, prev):
    trolley = set(prev.get("trolley", []))
    bus = set(prev.get("bus", []))
    for v in on_line:
        if not v["rid"]:
            continue
        car = index[v["id"]]
        key = f'{car["city"]}|{v["rid"]}'
        if v["vtype"] == 1 and car["kind"] == "Троллейбус":
            trolley.add(key)
        elif v["vtype"] == 0 and car["kind"] == "Автобус":
            bus.add(key)
    bus -= trolley
    return {"trolley": sorted(trolley), "bus": sorted(bus)}


def update_exits(on_line, index, hm, entries):
    for v in on_line:
        car = index[v["id"]]
        k = f'{car["city"]};{v["id"]}'
        route = v["route"].strip()
        cur = entries.get(k)
        if cur is None:
            entries[k] = {"route": route, "time": hm, "rid": v["rid"]}
        elif cur["route"] != route or cur["rid"] != v["rid"]:
            cur["route"] = route
            cur["rid"] = v["rid"]
    return entries


def read_json(path, default):
    try:
        with open(path, encoding="utf-8") as f:
            return json.load(f)
    except (OSError, ValueError):
        return default


def write_json(path, obj):
    os.makedirs(os.path.dirname(path) or ".", exist_ok=True)
    with open(path, "w", encoding="utf-8") as f:
        json.dump(obj, f, ensure_ascii=False)


def main():
    now = datetime.now(MINSK)
    updated, hm, today = now.strftime("%H:%M:%S"), now.strftime("%H:%M"), now.strftime("%Y-%m-%d")

    errors, parts = [], []
    new_fleet = build_fleet(errors, parts)
    if errors or not new_fleet:
        fleet_status = "ошибка таблиц: " + ("; ".join(errors) or "машин не найдено")
        fleet = read_json("data/fleet.json", {"cars": []}).get("cars", [])
    else:
        fleet = new_fleet
        write_json("data/fleet.json", {"updated": updated, "cars": fleet})
        fleet_status = f"обновлено {hm}, машин: {len(fleet)} (" + ", ".join(parts) + ")"
    index = {c["id"]: c for c in fleet if c.get("id")}

    try:
        live_errors = []
        vehicles = fetch_live(live_errors)
        on_line = [v for v in vehicles if v["id"] in index]
        write_json("data/live.json", {"updated": updated, "vehicles": on_line})
        write_json("data/routekinds.json", learn_routes(on_line, index, read_json("data/routekinds.json", {})))
        path = f"data/exits/{today}.json"
        entries = update_exits(on_line, index, hm, read_json(path, {"entries": {}}).get("entries", {}))
        write_json(path, {"date": today, "entries": entries})
        live_status = f"обновлено {hm}, на линии: {len(on_line)}"
    except Exception as e:
        live_status = f"ошибка: {e}"

    write_json("data/status.json", {"updated": updated, "fleet": fleet_status, "live": live_status})
    print(fleet_status)
    print(live_status)


if __name__ == "__main__":
    main()
