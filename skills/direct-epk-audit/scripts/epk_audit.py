#!/usr/bin/env python3
"""Аудит ЕПК по выгрузкам Директа: структура, пересечения минус-фраз, регионы, объявления, расход.

--campaign  файл кампании: Инструменты, Управление с помощью Excel, или экспорт Коммандера (xlsx, csv)
--report    отчёт Мастера отчётов (xlsx, csv)
--history   история изменений, выгруженная расширением «История изменений Директа в Excel»
Файлы только читаются, в сеть скрипт не ходит.
"""
import argparse
import re
import sys
from collections import Counter, defaultdict

from direct_files import (GROUP, MORPH, STOP, Phrase, base, cell, first, group_key, is_auto, live_phrase, money,
                          norm, number, read_campaign, share, sheets, split_minus, words)

TOP = 15


def table(title, head, rows, note=""):
    out = [f"## {title}", ""]
    if note:
        out += [note, ""]
    if not rows:
        return out + ["Не найдено.", ""]
    out += ["| " + " | ".join(head) + " |", "|" + "---|" * len(head)]
    out += ["| " + " | ".join(cell(c) for c in r) + " |" for r in rows[:TOP]]
    if len(rows) > TOP:
        out.append(f"\nПоказаны {TOP} из {len(rows)}.")
    return out + [""]


def audit_campaign(rows, camp_minus):
    groups = defaultdict(lambda: {"name": "", "phrases": {}, "minus": {}, "regions": set()})
    ads, stopped = {}, set()
    for r in rows:
        key = group_key(r)
        g = groups[key]
        g["name"] = first(r, GROUP)
        if text := live_phrase(r):
            g["phrases"][text] = Phrase(text)
        g["minus"].update({m: 1 for m in split_minus(first(r, "минус-фразы на группу"))})
        if first(r, "регион"):
            g["regions"].add(first(r, "регион"))
        heads = {v for k in r for v in r[k] if re.fullmatch(r"заголовок \d", k)}
        texts = {v for k in r for v in r[k] if re.fullmatch(r"текст( \d)?", k)}
        link = first(r, "ссылка")
        if heads and link:
            ad_id = first(r, "id объявления") or (key, tuple(sorted(heads)), tuple(sorted(texts)), link)
            ads[ad_id] = (r, heads, texts, link)
            if first(r, "статус объявления").lower().startswith("останов"):
                stopped.add(ad_id)

    crossed, places = [], defaultdict(set)
    for g in groups.values():
        for text in g["phrases"]:
            plus = re.split(r"(?:^|\s)-(?=[!+\[\"\w])", text)[0]
            pw = words(plus)
            pb = [base(w) for w in pw]
            for source, minus in (("группа", g["minus"]), ("кампания", camp_minus)):
                crossed += [(g["name"], plus.strip(), m, source) for m in minus
                            if Phrase(m).matches(pw, pb)]
            core = frozenset(b for w, b in zip(pw, pb) if w not in STOP)
            if core:
                places[core].add((g["name"], plus.strip()))
    doubles = [(sorted(v)[0][1], ", ".join(sorted({x[0] for x in v})))
               for v in places.values() if len({x[0] for x in v}) > 1]
    regions = defaultdict(list)
    for g in groups.values():
        regions[" + ".join(sorted(g["regions"])) or "не указан в файле"].append(g["name"])

    ads = {k: v for k, v in ads.items() if k not in stopped}
    total = len(ads)
    lacks = [(label, sum(1 for a in ads.values() if test(*a)), total) for label, test in (
        ("Меньше трёх заголовков", lambda r, h, t, link: len(h) < 3),
        ("Один текст", lambda r, h, t, link: len(t) < 2),
        ("Нет быстрых ссылок", lambda r, h, t, link: not first(r, "адреса быстрых ссылок")),
        ("Нет уточнений", lambda r, h, t, link: not first(r, "уточнения")),
        ("Нет отображаемой ссылки", lambda r, h, t, link: not first(r, "отображаемая ссылка")),
        ("В ссылке нет utm-меток", lambda r, h, t, link: "utm_" not in link.lower()))]
    out = [f"Групп: {len(groups)}, фраз: {sum(len(g['phrases']) for g in groups.values())}, "
           f"объявлений: {total}, ещё остановлено: {len(stopped)}. Минус-фраз на кампанию: {len(camp_minus)}.",
           "Остановленные фразы и объявления не проверяю.", ""]
    out += table("Минус-фразы, которые целиком входят в ключевые",
                 ("Группа", "Ключевая фраза", "Минус-фраза", "Откуда"), sorted(set(crossed)),
                 "Сейчас такая минус-фраза не действует на эту ключевую. С 01.02.2027 она перестанет "
                 "действовать на всю группу, вместе с автотаргетингом.")
    out += table("Одинаковые фразы в разных группах", ("Фраза", "Группы"), sorted(doubles),
                 "Без учёта минус-слов, операторов и порядка слов. Группы могут конкурировать между собой.")
    out += table("Регионы", ("Регион", "Групп", "Группы"),
                 [(k, len(v), ", ".join(v[:5]) + (" и другие" if len(v) > 5 else ""))
                  for k, v in sorted(regions.items(), key=lambda x: -len(x[1]))])
    out += table("Объявления", ("Что не заполнено", "Объявлений", "Всего"), [x for x in lacks if x[1]],
                 "Метки могли задать в «Параметрах URL» кампании, в файле этого не видно.")
    return out


def audit_report(path, camp_id=""):
    fields = {"id": ("№ кампании", "id кампании"), "camp": ("название кампании", "кампания", "№ кампании"), "type": ("тип условия показа",),
              "phrase": ("ключевая фраза", "условие показа"), "cat": ("категория запроса", "категория таргетинга"),
              "place": ("тип площадки",), "clicks": ("клики",), "conv": ("конверсии",)}
    for rows in sheets(path):
        for i, row in enumerate(rows[:30]):
            names = [norm(c) for c in row]
            cost = next((n for n, x in enumerate(names) if x.startswith("расход")), None)
            idx = {k: names.index(a) for k, al in fields.items() for a in reversed(al) if a in names}
            if cost is None or "clicks" not in idx:
                continue
            region = next((n for n, x in enumerate(names) if x.startswith("регион")), None)
            boxes = {"cat": {}, "place": {}, "region": {}}
            scope = "во всём отчёте"
            if camp_id and "id" in idx:
                scope = f"кампании {camp_id}"
            total = 0.0
            for r in rows[i + 1:]:
                get = lambda n: str(r[n]).strip() if n is not None and n < len(r) else ""
                if not get(idx.get("camp", 0)) or norm(get(0)).startswith("итого"):
                    continue
                if camp_id and "id" in idx and get(idx["id"]) != camp_id:
                    continue
                stat = (number(get(cost)), number(get(idx["clicks"])), number(get(idx.get("conv"))))
                total += stat[0]
                auto = is_auto(get(idx.get("type"))) or is_auto(get(idx.get("phrase")))
                nets = "сет" in get(idx.get("place")).lower()  # в сетях категорий запроса нет
                keys = {"cat": get(idx.get("cat")) if auto and not nets else "", "place": get(idx.get("place")),
                        "region": get(region)}
                for k, name in keys.items():
                    if name:
                        old = boxes[k].get(name, (0, 0, 0))
                        boxes[k][name] = tuple(a + b for a, b in zip(old, stat))
            if not total:
                sys.exit(f"{path}: расход {scope} нулевой.")
            out = [f"Расход {scope}: {money(total)}. Сверьте с кабинетом.", ""]
            for k, title, how in (
                    ("cat", "Категории автотаргетинга на поиске", "«Категория запроса», «Тип условия показа»"),
                    ("place", "Места показа", "«Тип площадки»"), ("region", "Расход по регионам", "«Регион»")):
                if not boxes[k]:
                    out += [f"## {title}", "", f"Не проверено: добавьте в отчёт {how}.", ""]
                    continue
                out += table(title, ("Что", "Расход", "Доля", "Клики", "Конверсии"),
                             [(n, money(s[0]), share(s[0], total), money(s[1]),
                               money(s[2]) if "conv" in idx else "нет данных")
                              for n, s in sorted(boxes[k].items(), key=lambda x: -x[1][0])])
            return out
    sys.exit(f"{path}: не нашёл столбцы «Клики» и «Расход».")


def audit_history(path):
    for rows in sheets(path):
        for i, row in enumerate(rows[:10]):
            names = [norm(c) for c in row]
            if not {"кто", "поле"} <= set(names):
                continue
            who, field = names.index("кто"), names.index("поле")
            rec = names.index("рекомендация") if "рекомендация" in names else None
            found = Counter()
            for r in rows[i + 1:]:
                r = list(r) + [""] * (len(names) - len(r))
                if rec is not None and str(r[rec]).strip():
                    found[("рекомендация Яндекса", r[field])] += 1
                elif norm(r[who]) == "yandex":
                    found[("логин Yandex", r[field])] += 1
            return table("Правки, которые сделал Директ", ("Кто", "Что менялось", "Правок"),
                         [(*k, n) for k, n in found.most_common()],
                         "Рекомендацию мог применить и человек вручную, проверьте автора в файле.")
    sys.exit(f"{path}: это не похоже на выгрузку истории изменений, нет столбцов «Кто» и «Поле».")


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--campaign")
    ap.add_argument("--report")
    ap.add_argument("--history")
    args = ap.parse_args()
    if not (args.campaign or args.report or args.history):
        ap.error("нужен хотя бы один файл")
    out = [f"Словоформы: {MORPH}.", ""]
    camp_id = ""
    if args.campaign:
        rows, minus, camp_id = read_campaign(args.campaign)
        out += audit_campaign(rows, minus)
    if args.report:
        out += audit_report(args.report, camp_id)
    if args.history:
        out += audit_history(args.history)
    print("\n".join(out))


if __name__ == "__main__":
    main()
