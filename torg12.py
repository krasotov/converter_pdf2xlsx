"""Товарная накладная ТОРГ-12: скан → строки для Excel."""

from __future__ import annotations

import re
from dataclasses import dataclass
from decimal import Decimal, ROUND_HALF_UP

import pymupdf
from PIL import Image

from convert import Item, Result, ocr_image, parse_number

Q = Decimal("0.01")
RATE = Decimal("0.22")


@dataclass
class TorgRow:
    n: int
    code: str
    name: str
    unit: str
    qty: Decimal | None
    price: Decimal | None
    sum_wo: Decimal | None
    rate: str
    vat: Decimal | None
    sum_w: Decimal | None


def is_torg12(text: str) -> bool:
    folded = text.lower().replace("ё", "е")
    if "торг-12" in folded or "торг 12" in folded:
        return True
    return "товарная накладная" in folded and "окуд" in folded


def _q2(value: Decimal) -> Decimal:
    return value.quantize(Q, rounding=ROUND_HALF_UP)


def _money(text: str) -> Decimal | None:
    raw = text.strip().replace("\u00a0", " ")
    if "%" in raw or re.fullmatch(r"\d{1,2}", raw):
        return None
    if re.search(r"\d[,.]\d", raw):
        cleaned = re.sub(r"([,.])\s+", r"\1", re.sub(r"[^\d,. ]", "", raw))
        return parse_number(cleaned)
    parts = re.findall(r"\d+", raw)
    if len(parts) >= 2 and len(parts[-1]) == 2 and 1 <= len("".join(parts[:-1])) <= 7:
        return parse_number("".join(parts[:-1]) + "," + parts[-1])
    return None


def _qty(text: str) -> Decimal | None:
    raw = re.sub(r"[^\d,.]", "", text)
    if re.fullmatch(r"\d+[,.]\d{3}", raw):
        return parse_number(raw)
    return None


def _band(x: float, shift: float = 0.0) -> str:
    x -= shift
    if x < 0.22:
        return "name"
    if x < 0.31:
        return "code"
    if x < 0.355:
        return "unit"
    if x < 0.42:
        return "okei"
    if x < 0.55:
        return "pack"
    if x < 0.63:
        return "qty"
    if x < 0.705:
        return "price"
    if x < 0.765:
        return "wo"
    if x < 0.825:
        return "rate"
    if x < 0.905:
        return "vat"
    return "sum"


def _lines(toks: list) -> list[list]:
    toks = sorted(toks, key=lambda t: (t.y, t.x))
    lines: list[list] = []
    for tok in toks:
        if not lines or tok.y - lines[-1][0].y > 0.008:
            lines.append([tok])
        else:
            lines[-1].append(tok)
    return lines


def _shift(lines: list[list]) -> float:
    expected = {10: 0.587, 11: 0.648, 12: 0.724, 13: 0.792, 14: 0.853, 15: 0.929}
    deltas = []
    for line in lines:
        if line[0].y > 0.8:
            break
        for tok in line:
            if re.fullmatch(r"\d{1,2}", tok.text) and int(tok.text) in expected and tok.x > 0.5:
                deltas.append(tok.x - expected[int(tok.text)])
    if len(deltas) < 3:
        return 0.0
    deltas.sort()
    return deltas[len(deltas) // 2]


def _row_no(text: str, x: float, last: int) -> int | None:
    text = text.strip()
    if x < 0.08 and re.fullmatch(r"\d{3}", text) and last:
        head = int(text[:2])
        if head == last + 1:
            return head
    if x < 0.08 and re.fullmatch(r"\d{1,3}", text):
        number = int(text)
        return number if 1 <= number <= 400 else None
    match = re.match(r"^(\d{1,3})(?:\s+|(?=[A-ZА-ЯЁ]))", text)
    if not match:
        return None
    number = int(match.group(1))
    return number if 1 <= number <= 400 else None


def _clean(text: str) -> str:
    text = re.sub(r"[|¦ỊịłŁšŚźîạồ]+", "", text)
    text = text.replace(" /armega", " Varmega").replace("Мута ", "Муфта ")
    text = re.sub(r"\s+", " ", text).strip(" ,.-")
    text = re.sub(r"^\d{1,3}(?=\s|[A-ZА-ЯЁ])\s*", "", text)
    text = re.sub(r"\s+\d{1,3}$", "", text)
    return text.strip(" ,.-")


def _code(tokens: list[str]) -> str:
    for text in tokens:
        token = text.strip(" ,.")
        if re.fullmatch(r"\d{1,3}", token):
            continue
        if re.search(r"\d", token) and len(token) >= 4:
            return token
    return ""


def _unit(tokens: list[str], okei: list[str]) -> str:
    for text in tokens:
        low = text.lower().strip(" .")
        if low in {"шт", "шт.", "м", "м2", "м3", "кг", "л", "уп", "компл"}:
            return {"шт.": "шт"}.get(low, low)
    for text in okei:
        if text.strip() == "796":
            return "шт"
        if text.strip() == "559":
            return "м"
    return ""


def _snap_qty(price: Decimal | None, wo: Decimal | None, qty: Decimal | None) -> Decimal | None:
    if price is None or wo is None or price == 0:
        return qty

    def fits(candidate: Decimal | None) -> bool:
        return candidate is not None and candidate > 0 and abs(_q2(candidate * price) - wo) <= Decimal("0.25")

    if qty is not None and abs(_q2(qty * price) - wo) <= Decimal("1"):
        return qty
    ratio = wo / price
    as_int = ratio.quantize(Decimal("1"), rounding=ROUND_HALF_UP)
    if abs(_q2(as_int * price) - wo) <= Decimal("1"):
        return as_int
    as_milli = ratio.quantize(Decimal("0.001"), rounding=ROUND_HALF_UP)
    if fits(as_milli):
        return as_milli
    return qty


def _align(
    qty: Decimal | None,
    price: Decimal | None,
    wo: Decimal | None,
    vat: Decimal | None,
    total: Decimal | None,
) -> tuple[Decimal | None, Decimal | None, Decimal | None, Decimal | None, Decimal | None]:
    qty = _snap_qty(price, wo, qty)
    if qty and price and (wo is None or abs(_q2(qty * price) - wo) > Decimal("0.3")):
        guess = _q2(qty * price)
        if total is not None and abs(_q2(guess * (1 + RATE)) - total) <= Decimal("0.3"):
            wo = guess
            vat = None
    if wo is not None and total is not None and abs(_q2(wo * (1 + RATE)) - total) > Decimal("0.5"):
        if qty and price and abs(_q2(qty * price) - wo) <= Decimal("0.3"):
            total = None
            vat = None
    if wo is not None:
        guess_vat = _q2(wo * RATE)
        if vat is None or abs(guess_vat - vat) > Decimal("0.05"):
            current = abs(_q2(wo + (vat or 0)) - total) if total is not None and vat is not None else Decimal("1000")
            proposed = abs(_q2(wo + guess_vat) - total) if total is not None else Decimal("0")
            if vat is None or proposed < current:
                vat = guess_vat
    if wo is not None and vat is not None and (total is None or abs(_q2(wo + vat) - total) > Decimal("0.08")):
        total = _q2(wo + vat)
    if wo is None and total is not None:
        wo = _q2(total / (1 + RATE))
        vat = _q2(total - wo)
    return qty, price, wo, vat, total


def _page_rows(toks: list) -> tuple[list[TorgRow], list | None]:
    lines = _lines(toks)
    shift = _shift(lines)
    best_i = None
    best_score = -1
    for i, line in enumerate(lines):
        if line[0].y > 0.8:
            break
        score = sum(1 for tok in line if re.fullmatch(r"\d{1,2}", tok.text) and tok.x > 0.12)
        if score > best_score:
            best_score = score
            best_i = i
    header_y = lines[best_i][0].y if best_i is not None and best_score >= 3 else 0.45
    body = []
    footer = None
    for line in lines:
        if line[0].y < header_y - 0.004:
            continue
        text = " ".join(tok.text for tok in line).lower().replace("ё", "е")
        if re.search(r"\bитого\b", text) or "всего по накладной" in text:
            footer = line
            break
        for tok in line:
            if re.fullmatch(r"\d{1,2}", tok.text) and tok.x > 0.1 and abs(tok.y - header_y) < 0.025:
                continue
            body.append(tok)
    starts: list[dict] = []
    last = 0
    for tok in sorted(body, key=lambda item: (item.y, item.x)):
        if _band(tok.x, shift) != "name" and not (re.fullmatch(r"\d{1,3}", tok.text) and tok.x < 0.08):
            continue
        number = _row_no(tok.text, tok.x, last)
        if number and number > last:
            starts.append({"n": number, "y": tok.y, "toks": []})
            last = number
    if body:
        first_y = starts[0]["y"] if starts else 9
        early = [
            tok
            for tok in body
            if tok.y < first_y - 0.012
            and _band(tok.x, shift) in {"price", "wo", "vat", "sum", "qty"}
            and (_money(tok.text) is not None or _qty(tok.text) is not None)
        ]
        if early:
            starts.insert(0, {"n": (starts[0]["n"] - 1) if starts else 1, "y": min(tok.y for tok in early), "toks": []})

    def which(y: float) -> int:
        index = 0
        for i, start in enumerate(starts):
            if start["y"] <= y + 0.004:
                index = i
            else:
                break
        return index

    for tok in body:
        kind = _band(tok.x, shift)
        if kind == "name" or (re.fullmatch(r"\d{1,3}", tok.text) and tok.x < 0.08):
            number = _row_no(tok.text, tok.x, 0)
            placed = False
            if number:
                for start in starts:
                    if start["n"] == number and abs(start["y"] - tok.y) < 0.015:
                        start["toks"].append(tok)
                        placed = True
                        break
            if not placed and starts:
                starts[which(tok.y)]["toks"].append(tok)
            continue
        if not starts:
            continue
        index = which(tok.y)
        if index > 0 and abs(starts[index]["y"] - tok.y) < 0.01:
            prev = starts[index - 1]
            prev_has = any(_band(item.x, shift) == kind for item in prev["toks"])
            if not prev_has and tok.y - prev["y"] < 0.05:
                prev["toks"].append(tok)
                continue
        starts[index]["toks"].append(tok)

    rows = []
    for start in starts:
        cols: dict[str, list[str]] = {key: [] for key in ("name", "code", "unit", "okei", "qty", "price", "wo", "rate", "vat", "sum")}
        for tok in start["toks"]:
            kind = _band(tok.x, shift)
            if kind in cols:
                cols[kind].append(tok.text)

        def first(kind: str, parser):
            for text in cols[kind]:
                value = parser(text)
                if value is not None:
                    return value
            return None

        qty, price, wo, vat, total = _align(
            first("qty", _qty),
            first("price", _money),
            first("wo", _money),
            first("vat", _money),
            first("sum", _money),
        )
        rate = next((text for text in cols["rate"] if "%" in text), "22%")
        name_bits = [
            text
            for text in cols["name"]
            if not re.fullmatch(r"\d{1,3}", text.strip())
        ]
        name = _clean(" ".join(name_bits))
        if not name and total is None and wo is None:
            continue
        rows.append(
            TorgRow(start["n"], _code(cols["code"]), name, _unit(cols["unit"], cols["okei"]), qty, price, wo, rate, vat, total)
        )
    return rows, footer


def _page_tokens(page: pymupdf.Page) -> list:
    pix = page.get_pixmap(matrix=pymupdf.Matrix(2, 2), alpha=False)
    image = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
    return ocr_image(image)


def _meta(toks: list) -> dict[str, str]:
    blob = " ".join(tok.text for tok in sorted(toks, key=lambda item: (item.y, item.x)))
    meta = {"no": "", "date": "", "supplier": "", "buyer": ""}
    match = re.search(r"ТОВАРНАЯ НАКЛАДНАЯ\s+(?:\d{2}\.\d{2}\.\d{4}\s+)?(\d{3,})", blob, re.I)
    if not match:
        match = re.search(r"номе\w*\s+(\d{3,})", blob, re.I)
    if match:
        meta["no"] = match.group(1)
    match = re.search(r"(\d{2}\.\d{2}\.\d{4})", blob)
    if match:
        meta["date"] = match.group(1)
    match = re.search(r"(ООО\s+[\"«]?[^,]{2,40})", blob)
    if match:
        meta["supplier"] = re.sub(r"\s+", " ", match.group(1)).strip(" ,")
    match = re.search(r"Грузополучатель\s+(.+?)\s*,?\s*ИНН\s*(\d+)", blob, re.I)
    if match:
        meta["buyer"] = re.sub(r"\s+", " ", match.group(1)).strip(" ,")
    return meta


def _stated(toks: list) -> tuple[Decimal | None, Decimal | None, Decimal | None]:
    lines = _lines(toks)
    for i, line in enumerate(lines):
        text = " ".join(tok.text for tok in line).lower().replace("ё", "е")
        if "всего по накладной" not in text:
            continue
        block = line + (lines[i + 1] if i + 1 < len(lines) else [])
        wos, vats, totals = [], [], []
        for tok in block:
            if tok.x < 0.7:
                continue
            value = _money(tok.text)
            if value is None:
                continue
            if tok.x < 0.82:
                wos.append(value)
            elif tok.x < 0.91:
                vats.append(value)
            else:
                totals.append(value)
        return (
            max(wos) if wos else None,
            max(vats) if vats else None,
            max(totals) if totals else None,
        )
    return None, None, None


def parse_torg12(doc: pymupdf.Document, progress=None, first: list | None = None) -> Result:
    rows: list[TorgRow] = []
    meta = {"no": "", "date": "", "supplier": "", "buyer": ""}
    stated_wo = stated_vat = stated_total = None
    n_pages = doc.page_count
    for i, page in enumerate(doc):
        if progress:
            progress(i, n_pages, f"Страница {i + 1} из {n_pages}")
        toks = first if i == 0 and first is not None else _page_tokens(page)
        if i == 0:
            meta = _meta(toks)
        page_rows, _footer = _page_rows(toks)
        rows.extend(page_rows)
        wo, vat, total = _stated(toks)
        if wo is not None:
            stated_wo = wo
        if vat is not None:
            stated_vat = vat
        if total is not None:
            stated_total = total
    items = [
        Item(row.n, row.code, row.name, row.qty, row.unit, row.price, row.sum_w)
        for row in rows
    ]
    result = Result(
        items=items,
        supplier=meta["supplier"],
        buyer=meta["buyer"],
        invoice_no=meta["no"],
        invoice_date=meta["date"],
        stated_total=stated_total,
        stated_vat=stated_vat,
        stated_wo=stated_wo,
    )
    result.kind = "torg12"
    result.torg_rows = rows
    if not rows:
        result.warnings.append("Позиции не распознаны.")
    elif stated_total is not None and abs(result.total - stated_total) > Decimal("1"):
        result.warnings.append(
            f"Сумма строк {result.total} отличается от итога накладной {stated_total}."
        )
    return result
