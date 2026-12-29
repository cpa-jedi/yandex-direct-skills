#!/usr/bin/env python3
"""Перехват: сколько автотаргетинг одной группы тратит на запросы фраз из другой группы.

Вход: отчёт Мастера отчётов (xlsx, csv, tsv) или SEARCH_QUERY_PERFORMANCE_REPORT из API.
Нет в отчёте ключевых фраз или нужны фразы без показов: добавьте файл кампании, --campaign.
Файлы только читаются, в сеть скрипт не ходит. Нужен Python 3.9+, библиотеки не обязательны.
"""
import argparse
import sys
from collections import defaultdict

from direct_files import (GROUP, MORPH, STOP, Phrase, base, cell, first, group_key, is_auto, live_phrase, money,
                          number, read_campaign, share, sheets, split_minus, words)

COLUMNS = {
    "campaign": ("№ кампании", "номер кампании", "id кампании", "campaignid"),
    "campaign_name": ("название кампании", "кампания", "campaignname"),
    "group": ("№ группы", "номер группы", "id группы", "adgroupid"),
    "group_name": ("название группы", "группа", "adgroupname"),
    "type": ("тип условия показа", "criteriontype", "criteriatype"),
    "phrase": ("ключевая фраза", "условие показа", "фраза", "criterion", "criteria", "keyword"),
    "query": ("поисковый запрос", "query"),
    "place": ("тип площадки", "adnetworktype"),
    "clicks": ("клики", "clicks"),
    "cost": ("расход", "cost"),
}
MIN_CLICKS = 30  # меньше кликов по фразам: цену клика не сравниваем


def load(path, need_phrase=True):
    missing = []
    for rows in sheets(path):
        for i, row in enumerate(rows[:30]):
            names = [str(c).strip().strip('"').lower() for c in row]
            idx = {}
            for key, aliases in COLUMNS.items():
                found = [names.index(a) for a in aliases if a in names]
                found += [n for n, x in enumerate(names) if key == "cost" and x.startswith("расход")]
                if found:
                    idx[key] = found[0]
            if "query" not in idx:
                continue
            idx.setdefault("campaign", idx.get("campaign_name"))
            idx.setdefault("group", idx.get("group_name"))
            missing = [COLUMNS[k][0] for k in ("campaign", "group", "phrase", "clicks", "cost")
                       if idx.get(k) is None and (need_phrase or k != "phrase")]
            if not missing:
                get = lambda r, k: str(r[idx[k]]).strip() if idx.get(k) is not None and idx[k] < len(r) else ""
                return [{k: get(r, k) for k in COLUMNS} for r in rows[i + 1:]]
    if missing:
        sys.exit("В отчёте не хватает столбцов: " + ", ".join(missing) + (
            ". Фразы можно взять из файла кампании: --campaign" if COLUMNS["phrase"][0] in missing else ""))
    sys.exit("Не нашёл столбец «Поисковый запрос». Нужен отчёт с разбивкой по поисковым запросам.")


def analyse(rows, files=()):
    """files: файлы кампаний от read_campaign. С ними считаются только эти кампании."""
    camps, skipped = {}, 0.0
    only = {camp_id for _, _, camp_id in files}
    parsed = {}
    for r in rows:
        if not r["campaign"] or not r["group"]:
            continue  # строка «Итого»
        if only and r["campaign"] not in only:
            continue
        r["clicks"], r["cost"] = number(r["clicks"]), number(r["cost"])
        place = r["place"].lower()
        if not words(r["query"]) or "сет" in place or place == "ad_network":
            skipped += r["cost"]
            continue
        c = camps.setdefault(r["campaign"], {
            "name": r["campaign_name"] or r["campaign"], "groups": {}, "auto": [], "minus": defaultdict(list),
            "phrases": defaultdict(lambda: [0.0, 0.0])})
        c["groups"][r["group"]] = r["group_name"] or r["group"]
        if is_auto(r["type"]) or is_auto(r["phrase"]):
            c["auto"].append(r)
        else:
            stat = c["phrases"][(r["group"], r["phrase"])]
            stat[0] += r["clicks"]
            stat[1] += r["cost"]
    for table, _, camp_id in files:
        if camp_id not in camps:
            sys.exit(f"Кампании {camp_id} из файла нет в отчёте. Нужен столбец «№ кампании».")
        c = camps[camp_id]
        for item in table:
            key = group_key(item)
            c["groups"].setdefault(key, first(item, GROUP))
            if text := live_phrase(item):
                c["phrases"][(key, text)]
            if not c["minus"][key]:
                c["minus"][key] = [Phrase(m) for m in split_minus(first(item, "минус-фразы на группу"))]
    for c in camps.values():
        c["sum"] = {k: [0.0, 0.0] for k in ("own", "other", "none")}
        c["pairs"], c["lost"] = defaultdict(lambda: [0.0, 0.0]), defaultdict(lambda: [0.0, 0.0])
        for r in c["auto"]:
            qw = words(r["query"])
            qb = [base(w) for w in qw]
            fit = []
            closed = {g for g, minus in c["minus"].items() if any(m.matches(qw, qb) for m in minus)}
            for group, text in c["phrases"]:
                if group in closed and group != r["group"]:
                    continue  # запрос закрыт минус-фразой той группы
                if text not in parsed:
                    parsed[text] = Phrase(text)
                p = parsed[text]
                strict = [w for w, b in zip(qw, qb) if w not in STOP or b in p.bases]
                if p.matches(qw, qb if p.quoted or p.order else [base(w) for w in strict]):
                    fit.append((len(p.bases), group == r["group"], group, text))
            kind = "none"
            if fit:
                _, own, group, text = max(fit)  # самая точная фраза, при равенстве своя группа
                kind = "own" if own else "other"
                if not own:
                    for box, key in ((c["pairs"], (r["group"], group)), (c["lost"], (group, text))):
                        box[key][0] += r["clicks"]
                        box[key][1] += r["cost"]
            c["sum"][kind][0] += r["clicks"]
            c["sum"][kind][1] += r["cost"]
    return camps, skipped


def cpc(stat):
    return stat[1] / stat[0] if stat[0] else None


def report(camps, skipped, top):
    out = [f"Словоформы: {MORPH}.", ""]
    if skipped:
        out += [f"Не учтено (сети и строки без запроса): {money(skipped)}.", ""]
    for cid, c in sorted(camps.items(), key=lambda x: -x[1]["sum"]["other"][1]):
        s = c["sum"]
        known = any(text for (_, text), v in c["phrases"].items() if v[1])  # фразы были в самом отчёте
        ph = [sum(v[i] for v in c["phrases"].values()) for i in (0, 1)]
        auto = sum(v[1] for v in s.values())
        total = auto + ph[1]
        out += [f"## {cell(c['name'])} ({cell(cid)})", "",
                "| Кто потратил | Клики | Расход | Доля | Цена клика |", "|---|---|---|---|---|"]
        for label, stat in (("Фразы", ph), ("Автотаргетинг, фраза в своей группе", s["own"]),
                            ("**Перехват: фраза в другой группе**", s["other"]),
                            ("Автотаргетинг, подходящей фразы нет", s["none"])):
            price = money(cpc(stat)) if stat[0] else "нет"
            out.append(f"| {label} | {money(stat[0])} | {money(stat[1])} | {share(stat[1], total)} | {price} |")
        out.append("")
        if ph[0] >= MIN_CLICKS and s["other"][0] >= MIN_CLICKS:
            diff = s["other"][1] - s["other"][0] * cpc(ph)
            out.append(f"Клик перехвата {'дороже' if diff > 0 else 'дешевле'} клика по фразам. Разница на "
                       f"всём объёме перехвата: {money(abs(diff))}. Это оценка, а не обещанная экономия.")
        else:
            out.append(f"Цену клика не сравниваю: меньше {MIN_CLICKS} кликов у фраз или у перехвата.")
        out.append("")
        if c["pairs"]:
            out += ["| Группа, чей автотаргетинг сработал | Группа с подходящей фразой | Клики | Расход |",
                    "|---|---|---|---|"]
            for (a, b), v in sorted(c["pairs"].items(), key=lambda x: -x[1][1])[:top]:
                out.append(f"| {cell(c['groups'][a])} | {cell(c['groups'][b])} | {money(v[0])} | {money(v[1])} |")
            out += ["", "| Фраза | Её клики | Клики перехвата | Расход перехвата |", "|---|---|---|---|"]
            for key, v in sorted(c["lost"].items(), key=lambda x: -x[1][1])[:top]:
                own = money(c["phrases"][key][0]) if known else "нет данных"
                out.append(f"| `{cell(Phrase(key[1]).plus)}` | {own} | {money(v[0])} | {money(v[1])} |")
            out.append("")
    return "\n".join(out)


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("file", help="отчёт xlsx, csv или tsv")
    ap.add_argument("--top", type=int, default=10, help="строк в таблицах групп и фраз")
    ap.add_argument("--campaign", action="append", default=[], help="файл кампании из Директа, можно несколько")
    args = ap.parse_args()
    files = [read_campaign(p) for p in args.campaign]
    camps, skipped = analyse(load(args.file, not files), files)
    if not camps:
        sys.exit("В отчёте нет строк с поисковыми запросами.")
    print(report(camps, skipped, args.top))


if __name__ == "__main__":
    main()
