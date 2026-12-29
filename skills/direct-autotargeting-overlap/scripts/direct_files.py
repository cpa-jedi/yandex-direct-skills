"""Чтение выгрузок Директа и разбор ключевых фраз. Одинаковый файл в обоих скиллах."""
import csv
import functools
import io
import re
import sys
import zipfile
import xml.etree.ElementTree as ET
from collections import defaultdict

PHRASE, GROUP = "фраза (с минус-словами)", "название группы"
STOP = set("а без в во для до за и из или к ко на над не о об от по под при про с со у".split())
# «ия», «ии», «ию» нет намеренно: иначе «стоматология» совпадёт со «стоматолог»
ENDINGS = sorted("""ами ями ого его ому ему ыми ими ая яя ое ее ые ие ый ий ой ей ую юю ом ем ам ям ах ях
ых их ою ею ов ев а я о е ы и у ю ь й""".split(), key=len, reverse=True)

try:
    import pymorphy3
    _morph = pymorphy3.MorphAnalyzer()

    @functools.lru_cache(maxsize=None)
    def base(word):
        return _morph.parse(word)[0].normal_form.replace("ё", "е")
    MORPH = "pymorphy3"
except ImportError:
    @functools.lru_cache(maxsize=None)
    def base(word):
        for end in ENDINGS:
            if word.endswith(end) and len(word) - len(end) >= 3:
                return word[:-len(end)]
        return word
    MORPH = "упрощённый разбор окончаний (точнее с пакетом pymorphy3)"


def words(text):
    return re.findall(r"[0-9a-zа-я]+", text.lower().replace("ё", "е"))


class Phrase:
    """Ключевая фраза с операторами ! + [] "" и минус-словами."""

    def __init__(self, text):
        self.text = text.strip()
        plus, *minus = re.split(r"(?:^|\s)-(?=[!+\[\"\w])", self.text)
        self.plus = plus.strip()
        self.quoted = plus.strip().startswith('"')
        self.exact, self.bases = set(), []
        for token in re.findall(r"[!+]?[0-9a-zа-я]+", plus.lower().replace("ё", "е")):
            word = token.lstrip("!+")
            if token[0] == "!":
                self.exact.add(word)
            if token[0] in "!+" or word not in STOP or self.quoted:
                self.bases.append(base(word))
        self.order = [[base(w) for w in words(b)] for b in re.findall(r"\[([^\]]*)\]", plus)]
        self.need = set(self.bases)
        self.minus = [({w if "!" in m else base(w) for w in words(m)}, "!" in m) for m in minus if words(m)]

    def matches(self, query_words, query_bases):
        have = set(query_bases)
        if not self.bases or not self.need <= have or not self.exact <= set(query_words):
            return False
        if self.quoted and len(query_bases) != len(self.bases):
            return False
        for block in self.order:
            n = len(block)
            if n and not any(query_bases[i:i + n] == block for i in range(len(query_bases) - n + 1)):
                return False
        for minus, exact in self.minus:
            if minus <= (set(query_words) if exact else have):
                return False
        return True


@functools.lru_cache(maxsize=None)
def column(letters):
    n = 0
    for ch in letters:
        n = n * 26 + ord(ch) - 64
    return n - 1


def read_xlsx(path):
    ns = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
    with zipfile.ZipFile(path) as z:
        shared = []
        if "xl/sharedStrings.xml" in z.namelist():
            for si in ET.fromstring(z.read("xl/sharedStrings.xml")).iter(ns + "si"):
                shared.append("".join(t.text or "" for t in si.iter(ns + "t")))
        sheets = [n for n in z.namelist() if re.match(r"xl/worksheets/sheet\d+\.xml$", n)]
        for sheet in sorted(sheets, key=lambda n: int(re.search(r"\d+", n.split("/")[-1]).group())):
            rows = []
            for row in ET.fromstring(z.read(sheet)).iter(ns + "row"):
                cells = {}
                for pos, c in enumerate(row.iter(ns + "c")):
                    if c.get("r"):
                        pos = column(c.get("r").rstrip("0123456789"))
                    v = c.find(ns + "v")
                    if c.get("t") == "inlineStr":
                        cells[pos] = "".join(t.text or "" for t in c.iter(ns + "t"))
                    elif v is not None and v.text is not None:
                        cells[pos] = shared[int(v.text)] if c.get("t") == "s" else v.text
                rows.append([cells.get(i, "") for i in range(max(cells, default=-1) + 1)])
            yield rows


def read_text(path):
    with open(path, "rb") as f:
        raw = f.read()
    codes = ("utf-16",) if raw[:2] in (b"\xff\xfe", b"\xfe\xff") else ("utf-8-sig", "cp1251")
    for code in codes:
        try:
            text = raw.decode(code)
            break
        except UnicodeDecodeError:
            continue
    else:
        sys.exit("Не удалось прочитать кодировку файла. Сохраните отчёт в xlsx или csv UTF-8.")
    head = text[:20000]
    delim = max("\t;,", key=head.count)
    quoting = csv.QUOTE_MINIMAL if delim != "\t" else csv.QUOTE_NONE
    yield list(csv.reader(io.StringIO(text), delimiter=delim, quoting=quoting))


def number(text):
    text = re.sub(r"[^\d.,-]", "", str(text)).replace(",", ".")
    if text.count(".") > 1:  # 1,234.56
        head, tail = text.rsplit(".", 1)
        text = head.replace(".", "") + "." + tail
    return float(text) if re.fullmatch(r"-?\d+(\.\d*)?", text) else 0.0  # «-» в отчёте это ноль


def sheets(path):
    """Листы файла: списки строк из ячеек-строк."""
    try:
        yield from read_xlsx(path) if path.lower().endswith(".xlsx") else read_text(path)
    except (OSError, zipfile.BadZipFile) as e:
        sys.exit(f"Не удалось открыть {path}: {e}")


def norm(value):
    return str(value).strip().strip('"').lower()


def split_minus(text):
    """«-купить слона -!недорого» или «купить слона, недорого» в список минус-фраз."""
    text = re.sub(r"(?:^|(?<=[\s,]))-(?=[!+\[\"\w])", "\n", str(text))
    return [m.strip(" ,") for m in re.split(r"[\n,]", text) if words(m)]


def read_campaign(path):
    """Файл кампании: строки (столбец -> значения), минус-фразы на кампанию, № кампании."""
    for rows in sheets(path):
        for i, row in enumerate(rows[:30]):
            names = [norm(c) for c in row]
            if PHRASE not in names or GROUP not in names:
                continue
            start = i + 1
            below = [norm(c) for c in rows[start]] if start < len(rows) else []
            if "заголовок 1" in below:  # в xlsx заголовки объявлений лежат строкой ниже
                size = max(len(names), len(below))
                names += [""] * (size - len(names))
                below += [""] * (size - len(below))
                part = ""  # «Длина» и «Комбинаторика» объединяют несколько столбцов
                for n, (a, b) in enumerate(zip(names, below)):
                    part = a or part
                    names[n] = (f"длина {b}" if part == "длина" else b) if b else a
                start += 1
            meta = [str(c).strip() for r in rows[:i] for c in r if str(c).strip()]
            minus = next((meta[n + 1] for n, x in enumerate(meta[:-1])
                          if x.lower().startswith("минус-фразы на кампанию")
                          and not meta[n + 1].endswith(":")), "")
            camp_id = next((meta[n + 1] for n, x in enumerate(meta[:-1]) if x.startswith("№ заказа")), "")
            table = []
            for r in rows[start:]:
                item = defaultdict(list)
                for name, value in zip(names, r):
                    if name and str(value).strip():
                        item[name].append(str(value).strip())
                if item[GROUP]:
                    table.append(item)
            return table, split_minus(minus), camp_id
    sys.exit(f"{path}: не нашёл столбцы «Название группы» и «Фраза (с минус-словами)».")


def first(item, name):
    return item[name][0] if item.get(name) else ""


def is_auto(text):
    return "autotarget" in text.lower() or "автотаргет" in text.lower()


def group_key(item):
    return first(item, "id группы") or first(item, "номер группы") or first(item, GROUP)


def live_phrase(item):
    """Ключевая фраза строки, если это не автотаргетинг и она не остановлена."""
    text = first(item, PHRASE)
    stopped = "останов" in first(item, "статус фразы").lower()
    return "" if is_auto(text) or stopped else text


def money(x):
    return f"{x:,.0f}".replace(",", " ")


def share(a, b):
    return f"{a / b * 100:.0f}%" if b else "нет"


def cell(text):
    return str(text).replace("|", "/").replace("`", "'").replace("\n", " ")
