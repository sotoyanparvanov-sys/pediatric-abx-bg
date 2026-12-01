#!/usr/bin/env python3
"""Експорт на master таблиците (xlsx) → site/data/app.json.

Приложението НЕ съдържа клинично съдържание – всичко идва от JSON файла,
генериран от този скрипт. Скриптът само чете, преименува колоните към
стабилни ключове, изчислява възрастовите ленти от границите в таблиците
и проверява целостта (несъществуващи ID, сменени колони). При грешка спира
и не записва нищо.

Употреба:
    python3 tools/export_data.py                       # чете ./master
    python3 tools/export_data.py --root /mnt/project-files
"""
import argparse, datetime, hashlib, json, os, re, sys
import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
REPO = os.path.dirname(HERE)

SYN_FILE = "syndromes/07_sindromni_karti_master.xlsx"
DRUG_FILES = [
    "respiratory/01_respiratorni_master_FINAL.xlsx",
    "uti/02_uroinfekcii_master_FINAL.xlsx",
    "cns/03_cns_master_FINAL.xlsx",
    "sepsis/04_sepsis_master_FINAL.xlsx",
    "neonatal/05_neonatal_master_FINAL.xlsx",
    "other/06_drugi_master_FINAL.xlsx",
]
SOURCE_SHEETS = [SYN_FILE] + DRUG_FILES

# Очаквани заглавия → стабилни ключове. При промяна в таблицата скриптът спира.
# Заглавие може да има допустими варианти (кортеж) – напр. след езикова редакция.
SYN_COLS = [("SYN ID","id"),("Група","group"),("Синдром","name"),("Подсиндром / вариант","variant"),
    ("Възрастов обхват","ageLabel"),("Възраст от (дни)","ageFrom"),("Възраст до (дни)","ageTo"),
    ("Дефиниция / критерии","definition"),("Очаквани причинители","pathogens"),
    ("Материал преди терапията","sampling"),
    (("Спешност, червени флагове, консултация","Спешност, червени флагове, консултации",
      "Спешност, червени флагове, консултация с …","Спешност, червени флагове, консулт"),"redFlags"),
    ("Контрол на източника","sourceControl"),("Продължителност","duration"),("i.v.→p.o.","ivpo"),
    ("Де-ескалация","deescalation"),("Общи принципи (OP ID)","principles"),
    ("Свързани карти (SYN ID)","related"),("Източник","source"),("Бележка","note"),("Последен преглед","reviewed")]
SCH_COLS = [("SCH ID","id"),("SYN ID","syn"),("Синдром (справка)","synRef"),("Линия","line"),
    ("Към схема (SCH ID)","parents"),("Възраст","ageLabel"),("Възраст от (дни)","ageFrom"),
    ("Възраст до (дни)","ageTo"),("Обстановка","setting"),("Тежест","severity"),
    ("Алергия към β-лактам","allergy"),("MDR риск","mdr"),("Показание / условие","condition"),
    ("Лекарства (ID)","drugIds"),("Лекарства (INN – справка)","drugInn"),
    ("Продължителност (ако е специфична)","duration"),("Източник","source"),("Бележка","note"),
    ("Последен преглед","reviewed")]
OP_COLS = [("OP ID","id"),("Тема","topic"),("Съдържание","text"),("Важи за (SYN ID)","appliesTo"),
    ("Източник","source"),("Последен преглед","reviewed")]
MOD_COLS = [("Модификатор / правило","name"),("Стойност","value"),("Определение","definition"),("Източник","source")]
IDX_COLS = [("ID","id"),("Лекарство (INN)","inn"),("Файл","file"),("Възрастова група (от реда)","ageBand"),
    ("Възраст от (дни)","ageFrom"),("Възраст до (дни)","ageTo"),("Бележка за възрастта","ageNote"),
    ("Път","route"),("Използван в схеми (SCH ID)","usedIn")]
GAP_COLS = [("SCH ID","sch"),("SYN ID","syn"),("Синдром","synRef"),("Линия","line"),
    ("Лекарствен ред","drugIds"),("INN","inn"),("Без доза от (дни)","from"),("Без доза до (дни)","to"),
    ("Възрастова група на реда","ageBand")]
DRUG_COLS = [("ID","id"),("Лекарство (INN)","inn"),("Показание","indication"),("Възрастова група","ageBand"),
    ("Път","route"),("Доза","dose"),("Интервал","interval"),("Макс. единична доза","maxSingle"),
    ("Макс. дневна доза","maxDaily"),("Продължителност","duration"),("Бъбречна корекция","renal"),
    ("TDM","tdm"),("Основни предупреждения","cautions"),("Източник","source"),
    ("Бележка (разлика спрямо протокола / допълнение)","note"),("Последен преглед","reviewed")]

MULTI = {"setting","severity","allergy","mdr","parents","principles","related","appliesTo"}
ID_RE = re.compile(r"\b([RUCSND])(\d{2,3})(?:\s*[–-]\s*\1?(\d{2,3}))?\b")


def clean(v):
    if v is None: return None
    if isinstance(v, (datetime.date, datetime.datetime)): return v.strftime("%Y-%m-%d")
    if isinstance(v, float) and v.is_integer(): return int(v)
    if isinstance(v, str):
        v = v.strip()
        return v or None
    return v


def read_sheet(path, sheet, cols):
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    if sheet not in wb.sheetnames:
        sys.exit(f"ГРЕШКА: липсва лист „{sheet}“ в {path}")
    rows = wb[sheet].iter_rows(values_only=True)
    header = [clean(h) for h in next(rows)]
    labels = {}
    for i, (label, key) in enumerate(cols):
        allowed = label if isinstance(label, tuple) else (label,)
        found = header[i] if i < len(header) else None
        if found not in allowed:
            sys.exit(f"ГРЕШКА: колоните в {path} / {sheet} са променени: колона {i+1} – очаквана "
                     f"{' или '.join(allowed)}, намерена {found!r}")
        labels[key] = found
    out = []
    for r in rows:
        if r is None or all(c is None for c in r): continue
        rec = {}
        for (label, key), v in zip(cols, r):
            v = clean(v)
            if key in MULTI and isinstance(v, str):
                v = [x.strip() for x in v.split(";") if x.strip()]
            rec[key] = v
        out.append(rec)
    return out, labels


def expand_ids(text):
    """'U16–U20' → U16..U20; 'N01–N06' → N01..N06; връща списък ID в реда на поява."""
    ids = []
    for m in ID_RE.finditer(text or ""):
        p, a, b = m.group(1), m.group(2), m.group(3)
        if b:
            w = len(a)
            ids += [f"{p}{i:0{w}d}" for i in range(int(a), int(b) + 1)]
        else:
            ids.append(p + a)
    return ids


def parse_drug_ids(text):
    """'N71 + N72' → [[N71],[N72]] (комбинация); 'U05/U06' → [[U05,U06]] (варианти); '—' → []."""
    if not text or text.strip() in ("—", "-"): return []
    return [expand_ids(part.replace("/", " ")) for part in text.split("+")]


def file_meta(root, rel):
    p = os.path.join(root, rel)
    with open(p, "rb") as f: h = hashlib.sha256(f.read()).hexdigest()[:12]
    m = datetime.datetime.fromtimestamp(os.path.getmtime(p), datetime.timezone.utc)
    return {"file": rel, "modified": m.strftime("%Y-%m-%d %H:%M UTC"), "sha256_12": h}


def bands_for(lo, hi, bounds):
    """Възрастови ленти (дни) в [lo, hi] от всички граници „от“ и „до+1“."""
    lo = lo or 0
    cuts = {lo}
    for f, t in bounds:
        if f is not None and f > lo and (hi is None or f <= hi): cuts.add(int(f))
        if t is not None and t + 1 > lo and (hi is None or t + 1 <= hi): cuts.add(int(t) + 1)
    cuts = sorted(cuts)
    return [{"from": c, "to": (cuts[i + 1] - 1 if i + 1 < len(cuts) else hi)} for i, c in enumerate(cuts)]


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--root", default=os.path.join(REPO, "master"))
    ap.add_argument("--out", default=os.path.join(REPO, "site", "data", "app.json"))
    a = ap.parse_args()
    R = lambda rel: os.path.join(a.root, rel)
    errors, warnings = [], []

    syns, syn_labels = read_sheet(R(SYN_FILE), "Синдроми", SYN_COLS)
    schs, sch_labels = read_sheet(R(SYN_FILE), "Схеми", SCH_COLS)
    ops, op_labels = read_sheet(R(SYN_FILE), "Общи принципи", OP_COLS)
    mods, _ = read_sheet(R(SYN_FILE), "Модификатори", MOD_COLS)
    idx, _ = read_sheet(R(SYN_FILE), "Лекарствени редове (индекс)", IDX_COLS)
    gaps, _ = read_sheet(R(SYN_FILE), "Възрастови пропуски", GAP_COLS)

    drugs, drug_labels = {}, None
    for rel in DRUG_FILES:
        rows, drug_labels = read_sheet(R(rel), "Лекарства", DRUG_COLS)
        for d in rows:
            if not d.get("id"): continue
            if d["id"] in drugs: errors.append(f"дублирано ID {d['id']}")
            d["file"] = rel
            drugs[d["id"]] = d
    idx_by = {i["id"]: i for i in idx}

    syn_ids = [s["id"] for s in syns]
    if len(set(syn_ids)) != len(syn_ids): errors.append("дублирано SYN ID")
    syn_by = {s["id"]: s for s in syns}
    sch_ids = {s["id"] for s in schs}
    if len(sch_ids) != len(schs): errors.append("дублирано SCH ID")

    for s in schs:
        if s["syn"] not in syn_by: errors.append(f"{s['id']}: карта {s['syn']} липсва")
        s["drugs"] = parse_drug_ids(s["drugIds"])
        for comp in s["drugs"]:
            if not comp: errors.append(f"{s['id']}: празен компонент в „{s['drugIds']}“")
            for did in comp:
                if did not in drugs: errors.append(f"{s['id']}: {did} липсва в лекарствените файлове")
        for p in s.get("parents") or []:
            if p not in sch_ids: errors.append(f"{s['id']}: родителска схема {p} липсва")

    for did, d in drugs.items():
        i = idx_by.get(did)
        if not i: warnings.append(f"{did} няма ред в индекса – без числова възраст")
        i = i or {}
        d["ageFrom"], d["ageTo"] = i.get("ageFrom"), i.get("ageTo")
        refs = expand_ids(str(d.get("interval") or "") + " " + str(d.get("dose") or ""))
        d["refs"] = [x for x in dict.fromkeys(refs) if x != did and x in drugs]
        d["usedIn"] = []
    for s in schs:
        for comp in s["drugs"]:
            for did in comp:
                if did in drugs and s["syn"] not in drugs[did]["usedIn"]:
                    drugs[did]["usedIn"].append(s["syn"])

    op_ids = {o["id"] for o in ops}
    for s in syns:
        for p in s.get("principles") or []:
            if p not in op_ids: errors.append(f"{s['id']}: {p} липсва в „Общи принципи“")
        for r in s.get("related") or []:
            if r not in syn_by: errors.append(f"{s['id']}: свързана карта {r} липсва")
        # възрастови ленти на картата: от границите на схемите и на лекарствените варианти в тях
        bounds = []
        for x in schs:
            if x["syn"] != s["id"]: continue
            bounds.append((x.get("ageFrom"), x.get("ageTo")))
            for comp in x["drugs"]:
                for did in comp:
                    if did in drugs: bounds.append((drugs[did]["ageFrom"], drugs[did]["ageTo"]))
        s["ageBands"] = bands_for(s.get("ageFrom"), s.get("ageTo"), bounds)

    # модификатори: стойности по ред на листа + правила
    enums, rules = {}, []
    for m in mods:
        if m["name"].startswith("Правило") or m["name"].startswith("Синтаксис") or m["name"] in ("Линия", "Възраст"):
            rules.append(m)
        else:
            enums.setdefault(m["name"], []).append({"value": m["value"], "definition": m["definition"], "source": m["source"]})

    sources = []
    for rel in SOURCE_SHEETS:
        ws = openpyxl.load_workbook(R(rel), data_only=True, read_only=True)["Източници и бележки"]
        for r in list(ws.iter_rows(values_only=True))[1:]:
            if r and r[0]: sources.append({"key": clean(r[0]), "text": clean(r[1]), "file": rel})

    if errors:
        sys.exit("ГРЕШКИ при проверката (нищо не е записано):\n  " + "\n  ".join(errors))

    body = {
        "labels": {"syndrome": syn_labels, "scheme": sch_labels, "drug": drug_labels, "principle": op_labels},
        "modifiers": enums, "rules": rules,
        "syndromes": syns, "schemes": schs, "drugs": drugs, "principles": {o["id"]: o for o in ops},
        "ageGaps": gaps, "sources": sources,
    }
    version = hashlib.sha256(json.dumps(body, ensure_ascii=False, sort_keys=True).encode()).hexdigest()[:12]
    out = {
        "meta": {
            "generated": datetime.datetime.now(datetime.timezone.utc).strftime("%Y-%m-%d %H:%M UTC"),
            "version": version,
            "files": [file_meta(a.root, f) for f in [SYN_FILE] + DRUG_FILES],
            "counts": {"syndromes": len(syns), "schemes": len(schs), "drugs": len(drugs),
                       "principles": len(ops), "sources": len(sources)},
        },
        **body,
    }
    os.makedirs(os.path.dirname(a.out), exist_ok=True)
    with open(a.out, "w", encoding="utf-8") as f:
        json.dump(out, f, ensure_ascii=False, separators=(",", ":"))
    for w in warnings: print("Предупреждение:", w)
    print(f"OK → {a.out}: {out['meta']['counts']}, версия {version}")


if __name__ == "__main__":
    main()
