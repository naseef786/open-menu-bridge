"""Read user-supplied menus and create a GoOrder review workbook."""

from __future__ import annotations

import csv
import json
import re
from dataclasses import dataclass
from decimal import Decimal, InvalidOperation
from html.parser import HTMLParser
from pathlib import Path
from typing import Any

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

HEADERS = [
    "Title", "Description", "Store Title", "Price", "Discount",
    "Category Title", "Restaurant Category", "Quantity", "Deal Titles",
    "Photo URLs", "Tags", "Status", "Modifier Names",
    "Modifier Category Names", "Modifier Prices", "Modifier Required",
    "Modifier Category Max Selection", "Modifier Category Min Selection",
    "Rx Required",
]


@dataclass(frozen=True)
class Item:
    title: str
    category: str
    price: Decimal
    description: str = ""
    image_url: str = ""
    source: str = ""


def _money(value: Any) -> Decimal:
    if isinstance(value, bool) or value is None:
        raise ValueError("price is missing")
    raw = str(value).strip().replace(",", "")
    raw = re.sub(r"^(?:AED|د\.إ)\s*", "", raw, flags=re.I)
    try:
        amount = Decimal(raw)
    except InvalidOperation as exc:
        raise ValueError(f"invalid price: {value!r}") from exc
    if not amount.is_finite() or amount <= 0:
        raise ValueError("price must be a positive number")
    return amount


def _item(data: dict[str, Any], source: str) -> Item:
    title = str(data.get("title") or data.get("name") or "").strip()
    category = str(data.get("category") or "").strip()
    if not title or not category:
        raise ValueError("title and category are required")
    if str(data.get("currency") or "").upper() != "AED":
        raise ValueError("currency must be explicitly provided as AED")
    image = data.get("image_url") or ""
    if image and not str(image).startswith(("https://", "http://")):
        raise ValueError("image_url must be an absolute HTTP(S) URL")
    return Item(title, category, _money(data.get("price")),
                str(data.get("description") or "").strip(), str(image), source)


def read_csv(path: Path) -> list[Item]:
    with path.open(encoding="utf-8-sig", newline="") as stream:
        rows = list(csv.DictReader(stream))
    return [_item(row, f"{path.name}:row {i}") for i, row in enumerate(rows, 2)]


def read_json(path: Path) -> list[Item]:
    payload = json.loads(path.read_text(encoding="utf-8"))
    if not isinstance(payload, list):
        raise ValueError("JSON input must be an array of item objects")
    if any(not isinstance(row, dict) for row in payload):
        raise ValueError("each JSON item must be an object")
    return [_item(row, f"{path.name}:item {i}") for i, row in enumerate(payload, 1)]


class _JsonLdScripts(HTMLParser):
    def __init__(self) -> None:
        super().__init__()
        self.in_script = False
        self.parts: list[str] = []
        self.scripts: list[str] = []

    def handle_starttag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
        if tag == "script" and dict(attrs).get("type", "").lower() == "application/ld+json":
            self.in_script = True
            self.parts = []

    def handle_data(self, data: str) -> None:
        if self.in_script:
            self.parts.append(data)

    def handle_endtag(self, tag: str) -> None:
        if tag == "script" and self.in_script:
            self.scripts.append("".join(self.parts))
            self.in_script = False


def _nodes(value: Any):
    if isinstance(value, list):
        for child in value:
            yield from _nodes(child)
    elif isinstance(value, dict):
        yield value
        for key in ("@graph", "hasMenu", "hasMenuSection", "hasMenuItem"):
            if key in value:
                yield from _nodes(value[key])


def _type_is(node: dict[str, Any], kind: str) -> bool:
    types = node.get("@type", [])
    types = types if isinstance(types, list) else [types]
    return any(str(t).split("/")[-1] == kind for t in types)


def _offer_price(node: dict[str, Any]) -> tuple[Any, str | None]:
    offers = node.get("offers")
    if isinstance(offers, list):
        offers = offers[0] if len(offers) == 1 else None
    if not isinstance(offers, dict):
        return None, None
    return offers.get("price"), offers.get("priceCurrency")


def read_jsonld_html(path: Path) -> tuple[list[Item], list[str]]:
    parser = _JsonLdScripts()
    parser.feed(path.read_text(encoding="utf-8"))
    found: list[Item] = []
    issues: list[str] = []
    seen: set[tuple[str, str, Decimal]] = set()
    for number, script in enumerate(parser.scripts, 1):
        try:
            payload = json.loads(script)
        except json.JSONDecodeError:
            issues.append(f"JSON-LD script {number}: invalid JSON")
            continue
        def walk(value: Any, category: str = "") -> None:
            if isinstance(value, list):
                for part in value:
                    walk(part, category)
                return
            if not isinstance(value, dict):
                return
            if _type_is(value, "MenuSection"):
                category = str(value.get("name") or category).strip()
            if _type_is(value, "MenuItem"):
                price, currency = _offer_price(value)
                label = str(value.get("name") or "unnamed item")
                if not currency or str(currency).upper() != "AED":
                    issues.append(f"{label}: currency must be explicitly provided as AED")
                else:
                    try:
                        image = value.get("image") or ""
                        if isinstance(image, dict):
                            image = image.get("url") or ""
                        if isinstance(image, list):
                            image = image[0] if image else ""
                        item = _item({"title": label, "category": category,
                                      "currency": currency,
                                      "price": price, "description": value.get("description"),
                                      "image_url": image}, f"{path.name}:JSON-LD {number}")
                        key = (item.title, item.category, item.price)
                        if key not in seen:
                            found.append(item)
                            seen.add(key)
                    except ValueError as exc:
                        issues.append(f"{label}: {exc}")
            for key in ("@graph", "hasMenu", "hasMenuSection", "hasMenuItem"):
                if key in value:
                    walk(value[key], category)
        walk(payload)
    return found, issues


def write_workbook(items: list[Item], store: str, output: Path,
                   issues: list[str] | None = None) -> None:
    if not store.strip():
        raise ValueError("store name is required")
    if not items:
        raise ValueError("no valid priced items found")
    wb = Workbook()
    products = wb.active
    products.title = "Products"
    products.append(HEADERS)
    for item in items:
        row = [None] * len(HEADERS)
        row[0], row[1], row[2] = item.title, item.description or None, store.strip()
        row[3], row[5] = float(item.price), item.category
        row[9] = item.image_url or None
        products.append(row)
    products.freeze_panes = "A2"
    products.auto_filter.ref = products.dimensions
    products.column_dimensions["A"].width = 42
    products.column_dimensions["B"].width = 56
    products.column_dimensions["C"].width = 26
    products.column_dimensions["D"].width = 15
    products.column_dimensions["F"].width = 26
    products.column_dimensions["J"].width = 55
    for cell in products[1]:
        cell.fill = PatternFill("solid", fgColor="D2042D")
        cell.font = Font(color="FFFFFF", bold=True)
    for row in products.iter_rows(min_row=2):
        row[3].number_format = "0.00"
    review = wb.create_sheet("Source Review")
    review.append(["Product row", "Source", "Review note"])
    for index, item in enumerate(items, 2):
        review.append([index, item.source, "Verify merchant authorization and current price before import"])
    for problem in issues or []:
        review.append([None, None, problem])
    review.column_dimensions["A"].width = 18
    review.column_dimensions["B"].width = 45
    review.column_dimensions["C"].width = 84
    output.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output)
