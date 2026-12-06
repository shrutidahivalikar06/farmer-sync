#!/usr/bin/env python3
"""
Farmer Extract -> Product Excel updater.

Reads a Farmer Extract workbook (updated prices + delivered quantities) and
updates the Product Details workbook:

    Sale Price  -> overwritten   (product column "price")
    MRP         -> overwritten   (product column "mrp_price")
    Stock       -> existing stock + delivered stock

Products are matched with fuzzy name matching (typo / wording / word-order
tolerant) followed by pack-size resolution to pick the right variant.
Anything not matched with high confidence is NOT written; it goes to a report.

Usage:
    python update_products.py --products input/Product_Details_XL.xlsx \
                              --farmer   input/Farmer_Extract_XL.xlsx \
                              --out-dir  output
"""
from __future__ import annotations

import argparse
import copy
import json
import logging
import math
import re
import shutil
import subprocess
import sys
import tempfile
import unicodedata
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path
from typing import Any, Optional

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from rapidfuzz import fuzz

log = logging.getLogger("farmer_sync")

# --------------------------------------------------------------------------- #
# Configuration (override any key via --config config.json)
# --------------------------------------------------------------------------- #
DEFAULT_CONFIG: dict[str, Any] = {
    # Match confidence (0-100) at/above which a parent product is auto-accepted.
    "auto_threshold": 88,
    # Below this the farmer row is "unmatched"; between the two it needs review.
    "review_threshold": 68,
    # If the 2nd-best *different* product is within this many points -> ambiguous.
    "ambiguity_margin": 5,
    # "packs": stock += Delivered / Pack Size  (number of sellable packs, i.e.
    #          the "Count of Pack" column). Catalogue stock is counted per pack.
    # "delivered": stock += Delivered Qnty exactly as written.
    "stock_mode": "packs",
    # Catalogue rows in these Categories are never match targets.
    "exclude_categories": ["Not Used"],
    # Catalogue Categories considered "fresh produce" (used to penalise
    # e.g. a beetroot *drink* matching a farmer's beetroot vegetable).
    "produce_categories": ["Veggies & Fruits"],
    "category_penalty": 25,
    # Words ignored when comparing names.
    "noise_words": ["natural", "organic", "fresh", "approx", "pure", "premium",
                    "pc", "pcs", "piece", "pack", "of", "the", "and", "for", "from"],
    # Alias -> canonical word (applied to both sides before comparing).
    "synonyms": {"pudina": "mint", "phool gobi": "cauliflower", "gobi": "cauliflower",
                 "chukandar": "beetroot", "papita": "papaya",
                 "shimla mirch": "capsicum"},
    # Header aliases (compared after lower-casing and removing non-alphanumerics).
    "product_columns": {
        "parent": ["parentproductname", "productname", "name"],
        "child": ["childproductname", "variant"],
        "item_code": ["itemcode", "sku"],
        "price": ["price", "saleprice"],
        "mrp": ["mrpprice", "mrp"],
        "stock": ["stock", "stockquantity"],
        "quantity": ["quantity", "packquantity"],
        "unit": ["unit"],
        "category": ["category"],
        "subcategory": ["subcategory"],
    },
    "farmer_columns": {
        "name": ["productname", "product", "name"],
        "category": ["productcategory", "category"],
        "ordered": ["orderedquantity", "orderedqty", "orderedqnty"],
        "delivered": ["deliveredqnty", "deliveredquantity", "deliveredqty"],
        "unit": ["unit"],
        "pack_size": ["packsize"],
        "count_of_pack": ["countofpack"],
        "sale_price": ["saleprice"],
        "mrp": ["mrp", "mrppric", "mrpprice"],
    },
}
REQUIRED_PRODUCT = ["parent", "price", "mrp", "stock"]
REQUIRED_FARMER = ["name", "delivered", "sale_price", "mrp"]


class SyncError(Exception):
    """Fatal, user-facing error (bad input file, missing columns...)."""


# --------------------------------------------------------------------------- #
# Small helpers
# --------------------------------------------------------------------------- #
def deep_merge(base: dict, over: dict) -> dict:
    out = copy.deepcopy(base)
    for k, v in over.items():
        if isinstance(v, dict) and isinstance(out.get(k), dict):
            out[k] = deep_merge(out[k], v)
        else:
            out[k] = v
    return out


def to_number(v: Any) -> Optional[float]:
    """Parse messy numeric cells ('₹1,200', ' 45 ', '-', None) -> int/float/None."""
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        if isinstance(v, float) and math.isnan(v):
            return None
        return int(v) if float(v).is_integer() else v
    s = str(v).strip().lower()
    if s in {"", "-", "--", "na", "n/a", "nan", "null", "none"}:
        return None
    s = re.sub(r"(rs\.?|inr|₹|\$|,|\s)", "", s)
    try:
        f = float(s)
    except ValueError:
        return None
    return int(f) if f.is_integer() else f


def clean_str(v: Any) -> str:
    return "" if v is None else re.sub(r"\s+", " ", str(v)).strip()


def close(a: float, b: float, rel: float) -> bool:
    return b != 0 and abs(a - b) / abs(b) <= rel


def norm_header(h: Any) -> str:
    return re.sub(r"[^a-z0-9]", "", str(h).lower())


def fmt(v: Any) -> Any:
    return int(v) if isinstance(v, float) and v.is_integer() else v


# --------------------------------------------------------------------------- #
# Input handling
# --------------------------------------------------------------------------- #
def ensure_xlsx(path: Path, tmp: Path) -> Path:
    """Return a path openpyxl can open.

    Handles (a) real .xlsx, (b) OOXML content wrongly named .xls (as in the
    supplied files), (c) genuine legacy .xls via LibreOffice if installed.
    """
    if not path.exists():
        raise SyncError(f"File not found: {path}")
    with open(path, "rb") as fh:
        magic = fh.read(8)
    if magic[:4] == b"PK\x03\x04":                       # zip => OOXML
        if path.suffix.lower() == ".xlsx":
            return path
        dst = tmp / (path.stem + ".xlsx")
        shutil.copyfile(path, dst)
        return dst
    if magic == b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1":     # OLE2 => legacy .xls
        soffice = shutil.which("soffice") or shutil.which("libreoffice")
        if not soffice:
            raise SyncError(f"{path.name} is a legacy binary .xls and LibreOffice is "
                            "not installed. Re-save it as .xlsx and retry.")
        subprocess.run([soffice, "--headless", "--convert-to", "xlsx", "--outdir",
                        str(tmp), str(path)], check=True, capture_output=True, timeout=120)
        out = tmp / (path.stem + ".xlsx")
        if not out.exists():
            raise SyncError(f"Could not convert {path.name} to .xlsx")
        return out
    raise SyncError(f"{path.name} is not a recognised Excel file.")


def resolve_columns(ws, spec: dict[str, list[str]], required: list[str], label: str):
    """Find the header row (within first 15 rows) and map logical names -> column idx."""
    for hdr_row in range(1, min(ws.max_row, 15) + 1):
        seen: dict[str, int] = {}
        for c in range(1, ws.max_column + 1):
            h = ws.cell(hdr_row, c).value
            if h is not None:
                seen.setdefault(norm_header(h), c)
        cols = {}
        for key, aliases in spec.items():
            for a in aliases:
                if a in seen:
                    cols[key] = seen[a]
                    break
        if all(k in cols for k in required):
            return hdr_row, cols
    heads = [clean_str(ws.cell(1, c).value) for c in range(1, ws.max_column + 1)]
    raise SyncError(f"{label}: could not find required columns {required}. "
                    f"Headers seen in row 1: {heads}")


# --------------------------------------------------------------------------- #
# Data model
# --------------------------------------------------------------------------- #
UNIT_MAP = {  # unit -> (dimension, factor to base unit)
    "kg": ("weight", 1000), "kgs": ("weight", 1000), "kilogram": ("weight", 1000),
    "gm": ("weight", 1), "g": ("weight", 1), "gms": ("weight", 1), "gram": ("weight", 1),
    "grams": ("weight", 1),
    "ltr": ("volume", 1000), "l": ("volume", 1000), "liter": ("volume", 1000),
    "litre": ("volume", 1000), "ml": ("volume", 1),
    "piece": ("piece", 1), "pieces": ("piece", 1), "pc": ("piece", 1), "pcs": ("piece", 1),
    "bundle": ("bundle", 1), "punnet": ("punnet", 1),
}


def parse_amount(qty: Optional[float], unit: Any) -> tuple[Optional[str], Optional[float]]:
    """(quantity, unit) -> (dimension, amount in base unit). Tolerates unit like '250gm'."""
    u = clean_str(unit).lower()
    m = re.match(r"^(\d+(?:\.\d+)?)\s*([a-z]+)$", u)
    if m:                                # '250gm' -> unit 'gm' (quantity col still wins)
        if qty is None:
            qty = float(m.group(1))
        u = m.group(2)
    dim_f = UNIT_MAP.get(u)
    if not dim_f or qty is None:
        return None, None
    return dim_f[0], qty * dim_f[1]


def weight_from_text(text: str) -> Optional[float]:
    """'450-550 gm' / '950-1050gm' / 'Approx 500 - 600 gm' / '1 kg' -> grams (midpoint)."""
    m = re.search(r"(\d+(?:\.\d+)?)\s*(?:-|to)\s*(\d+(?:\.\d+)?)\s*(kg|gm|g)\b", text, re.I)
    if m:
        f = 1000 if m.group(3).lower() == "kg" else 1
        return (float(m.group(1)) + float(m.group(2))) / 2 * f
    m = re.search(r"(\d+(?:\.\d+)?)\s*(kg|gm|g)\b", text, re.I)
    if m:
        return float(m.group(1)) * (1000 if m.group(2).lower() == "kg" else 1)
    return None


@dataclass
class ProductRow:
    row: int
    parent: str
    child: str
    item_code: str
    price: Any
    mrp: Any
    stock: Any
    category: str
    subcategory: str
    dim: Optional[str]
    amount: Optional[float]
    name_weight: Optional[float]


@dataclass
class Parent:
    name: str
    aliases: list[tuple[str, float]]
    rows: list[ProductRow] = field(default_factory=list)


@dataclass
class FarmerRow:
    row: int
    name: str
    category: str
    delivered: Optional[float]
    unit: str
    pack_size: Optional[float]
    count_cached: Optional[float]
    sale: Optional[float]
    mrp: Optional[float]
    pack_dim: Optional[str] = None
    pack_amount: Optional[float] = None
    notes: list[str] = field(default_factory=list)


@dataclass
class Result:
    f: FarmerRow
    status: str = "UNMATCHED"      # UPDATED | REVIEW | UNMATCHED | SKIPPED
    reason: str = ""
    target: Optional[ProductRow] = None
    score: float = 0.0
    basis: str = ""
    candidates: list[tuple[str, float]] = field(default_factory=list)
    new_price: Any = None
    new_mrp: Any = None
    stock_add: Any = None
    notes: list[str] = field(default_factory=list)


# --------------------------------------------------------------------------- #
# Name normalisation + matching
# --------------------------------------------------------------------------- #
class Normalizer:
    def __init__(self, cfg: dict):
        self.noise = set(cfg["noise_words"])
        self.syn = sorted(cfg["synonyms"].items(), key=lambda kv: -len(kv[0]))

    @staticmethod
    def _stem(t: str) -> str:
        if t == "leaves":
            return "leaf"
        if len(t) > 3 and t.endswith("ies"):
            return t[:-3] + "y"
        if len(t) > 3 and t.endswith("s") and not t.endswith("ss"):
            return t[:-1]
        return t

    def clean(self, text: Any) -> str:
        s = unicodedata.normalize("NFKD", str(text or "")).encode("ascii", "ignore").decode().lower()
        s = re.sub(r"\b\d+(?:\.\d+)?\s*(?:pc|pcs|piece|pieces|kg|gm|g|ml|ltr|l)\b", " ", s)
        s = re.sub(r"[^a-z0-9]+", " ", s)
        for a, b in self.syn:
            s = re.sub(rf"\b{re.escape(a)}\b", b, s)
        toks = [self._stem(t) for t in s.split() if t not in self.noise and not t.isdigit()]
        return " ".join(toks)

    def aliases(self, parent_name: str) -> list[tuple[str, float]]:
        """All names a catalogue product answers to: 'Palak / Spinach - Natural'
        -> palak, spinach; parentheses '(Butter Fruit)' are weaker aliases."""
        raw = str(parent_name)
        main = re.sub(r"\([^)]*\)", " ", raw)
        out: dict[str, float] = {}
        full = self.clean(main)
        if full:
            out[full] = 0.97
        for piece in re.split(r"[/|]", main):
            for sub in [piece] + re.split(r"\s-\s", piece):
                c = self.clean(sub)
                if len(c) >= 3:
                    out[c] = max(out.get(c, 0), 1.0)
        for p in re.findall(r"\(([^)]*)\)", raw):
            c = self.clean(p)
            if len(c) >= 3:
                out[c] = max(out.get(c, 0), 0.92)
        return list(out.items())


def name_score(a: str, b: str) -> float:
    """0-100 similarity: insensitive to word order, tolerant of typos, and
    discounted when one name is merely a fragment of the other."""
    if not a or not b:
        return 0.0
    if a == b:
        return 100.0
    ts = fuzz.token_sort_ratio(a, b)
    tset = fuzz.token_set_ratio(a, b)
    cov = min(len(a), len(b)) / max(len(a), len(b))
    return max(ts, 0.5 * ts + 0.5 * tset * (0.6 + 0.4 * cov))


# --------------------------------------------------------------------------- #
# Loading
# --------------------------------------------------------------------------- #
def load_products(ws, hdr_row: int, cols: dict, cfg: dict, norm: Normalizer):
    excluded = {c.lower() for c in cfg["exclude_categories"]}
    parents: dict[str, Parent] = {}
    stats = {"rows": 0, "blank_rows": 0, "excluded": 0}
    g = lambda r, k: ws.cell(r, cols[k]).value if k in cols else None
    for r in range(hdr_row + 1, ws.max_row + 1):
        parent = clean_str(g(r, "parent"))
        if not parent:
            stats["blank_rows"] += 1
            continue
        stats["rows"] += 1
        cat = clean_str(g(r, "category"))
        if cat.lower() in excluded:
            stats["excluded"] += 1
            continue
        child = clean_str(g(r, "child"))
        qty = to_number(g(r, "quantity"))
        dim, amt = parse_amount(qty, g(r, "unit"))
        pr = ProductRow(r, parent, child, clean_str(g(r, "item_code")), g(r, "price"),
                        g(r, "mrp"), g(r, "stock"), cat, clean_str(g(r, "subcategory")),
                        dim, amt, weight_from_text(child))
        parents.setdefault(parent, Parent(parent, norm.aliases(parent))).rows.append(pr)
    return parents, stats


def load_farmer(ws, hdr_row: int, cols: dict) -> list[FarmerRow]:
    g = lambda r, k: ws.cell(r, cols[k]).value if k in cols else None
    out = []
    for r in range(hdr_row + 1, ws.max_row + 1):
        vals = [ws.cell(r, c).value for c in range(1, ws.max_column + 1)]
        if all(v is None or clean_str(v) == "" for v in vals):
            continue
        f = FarmerRow(
            row=r, name=clean_str(g(r, "name")), category=clean_str(g(r, "category")),
            delivered=to_number(g(r, "delivered")), unit=clean_str(g(r, "unit")),
            pack_size=to_number(g(r, "pack_size")), count_cached=to_number(g(r, "count_of_pack")),
            sale=to_number(g(r, "sale_price")), mrp=to_number(g(r, "mrp")))
        if f.pack_size is None or f.pack_size <= 0:
            if f.count_cached and f.delivered:
                f.pack_size = f.delivered / f.count_cached
                f.notes.append(f"Pack Size missing; derived {f.pack_size:g} from Count of Pack")
            else:
                f.pack_size = 1
                f.notes.append("Pack Size missing/invalid; assumed 1")
        f.pack_dim, f.pack_amount = parse_amount(f.pack_size, f.unit)
        out.append(f)
    return out


# --------------------------------------------------------------------------- #
# Matching logic
# --------------------------------------------------------------------------- #
def category_compatible(f: FarmerRow, p: Parent, cfg: dict, norm: Normalizer) -> bool:
    if not f.category:
        return True
    fc = norm.clean(f.category)
    produce = {c.lower() for c in cfg["produce_categories"]}
    for r in p.rows:
        if r.category.lower() in produce or norm.clean(r.subcategory) == fc \
                or norm.clean(r.category) == fc:
            return True
    return False


def rank_parents(f: FarmerRow, parents: dict[str, Parent], cfg: dict, norm: Normalizer):
    q = norm.clean(f.name)
    scored = []
    for p in parents.values():
        s = max((name_score(q, a) * w for a, w in p.aliases), default=0.0)
        if not category_compatible(f, p, cfg, norm):
            s -= cfg["category_penalty"]
        scored.append((p, round(max(s, 0), 1)))
    scored.sort(key=lambda t: -t[1])
    return scored


def pack_fit(v: ProductRow, f: FarmerRow) -> Optional[str]:
    """How well catalogue variant `v` fits the farmer's pack. 'exact' | 'approx' | None."""
    if f.pack_dim and v.dim == f.pack_dim and v.amount and f.pack_amount \
            and close(v.amount, f.pack_amount, 0.01):
        return "exact"
    if f.pack_dim == "weight" and v.name_weight and f.pack_amount \
            and close(v.name_weight, f.pack_amount, 0.15):
        return "approx"          # e.g. 'Papaya, 950-1050 gm piece' vs 1 kg pack
    return None


def describe_variant(v: ProductRow) -> str:
    return f"row {v.row}: {v.item_code} [{v.child or '-'}; {fmt(v.amount)} {v.dim}]"


def match_row(f: FarmerRow, parents, cfg, norm) -> Result:
    res = Result(f)
    if not f.name:
        res.status, res.reason = "SKIPPED", "Blank product name"
        return res
    if not parents:
        res.reason = "Catalogue has no eligible products"
        return res
    ranked = rank_parents(f, parents, cfg, norm)
    res.candidates = [(p.name, s) for p, s in ranked[:3]]
    best, s1 = ranked[0]
    s2 = ranked[1][1] if len(ranked) > 1 else 0
    res.score = s1

    if s1 < cfg["review_threshold"]:
        res.status = "UNMATCHED"
        res.reason = f"No catalogue product is similar enough (best score {s1})"
        return res
    if s1 < cfg["auto_threshold"]:
        res.status, res.reason = "REVIEW", f"Low-confidence name match (score {s1})"
        res.target = None
        return res
    if s1 - s2 < cfg["ambiguity_margin"]:
        res.status = "REVIEW"
        res.reason = f"Ambiguous: '{ranked[0][0].name}' ({s1}) vs '{ranked[1][0].name}' ({s2})"
        return res

    # Parent product settled -> pick the variant by pack size.
    variants = best.rows
    exact = [v for v in variants if pack_fit(v, f) == "exact"]
    approx = [v for v in variants if pack_fit(v, f) == "approx"]
    chosen_list, basis = (exact, "name+pack size (exact)") if exact else \
                         (approx, "name+pack size (approx. weight from variant name)")
    if len(chosen_list) == 1:
        res.target, res.basis, res.status = chosen_list[0], basis, "UPDATED"
        if not exact:
            res.notes.append("Pack matched via weight range in variant name; verify")
        return res
    res.status = "REVIEW"
    if len(chosen_list) > 1:
        res.reason = "Several catalogue variants fit this pack size: " + \
                     "; ".join(describe_variant(v) for v in chosen_list)
    else:
        res.reason = (f"Product '{best.name}' matched (score {s1}) but no variant has the "
                      f"farmer's pack size ({fmt(f.pack_size)} {f.unit}). Catalogue variants: "
                      + "; ".join(describe_variant(v) for v in variants))
    return res


def plan_update(res: Result, cfg: dict) -> None:
    """Validate farmer values and compute new price / MRP / stock for a matched row."""
    f, t = res.f, res.target
    problems: list[str] = []
    if f.sale is not None and f.sale <= 0:
        problems.append(f"Sale Price {f.sale} is not positive")
    if f.mrp is not None and f.mrp <= 0:
        problems.append(f"MRP {f.mrp} is not positive")
    if f.sale is not None and f.mrp is not None and f.sale > f.mrp:
        problems.append(f"Sale Price {f.sale} exceeds MRP {f.mrp}")
    if f.delivered is None:
        problems.append("Delivered quantity missing")
    elif f.delivered < 0:
        problems.append(f"Delivered quantity {f.delivered} is negative")

    add = None
    if f.delivered is not None and f.delivered >= 0:
        if cfg["stock_mode"] == "delivered":
            add = f.delivered
        else:
            packs = f.delivered / f.pack_size
            if abs(packs - round(packs)) > 1e-6:
                problems.append(f"{f.delivered} {f.unit} is not a whole number of "
                                f"{f.pack_size:g}-pack units ({packs:.3f})")
            else:
                add = int(round(packs))
            if f.count_cached is not None and abs(f.count_cached - packs) > 1e-6:
                problems.append(f"Count of Pack ({f.count_cached}) disagrees with "
                                f"Delivered/Pack Size ({packs:g})")
    if problems:
        res.status, res.reason = "REVIEW", "Data inconsistency: " + "; ".join(problems)
        return

    if f.sale is None:
        res.notes.append("Sale Price blank in farmer file -> existing price kept")
    if f.mrp is None:
        res.notes.append("MRP blank in farmer file -> existing MRP kept")
    old_stock = to_number(t.stock)
    if old_stock is None:
        res.notes.append("Existing stock blank -> treated as 0")
        old_stock = 0
    res.new_price = f.sale if f.sale is not None else t.price
    res.new_mrp = f.mrp if f.mrp is not None else t.mrp
    res.stock_add = add
    res.notes.extend(f.notes)


def resolve_duplicates(results: list[Result]) -> None:
    """Two farmer lines hitting the same catalogue row: sum stock; conflicting prices -> review."""
    by_target: dict[int, list[Result]] = {}
    for r in results:
        if r.status == "UPDATED" and r.target:
            by_target.setdefault(r.target.row, []).append(r)
    for rows, group in by_target.items():
        if len(group) < 2:
            continue
        prices = {(g.new_price, g.new_mrp) for g in group}
        if len(prices) > 1:
            for g in group:
                g.status = "REVIEW"
                g.reason = (f"Farmer file has {len(group)} lines for the same catalogue row "
                            f"({rows}) with conflicting prices")
        else:
            first = group[0]
            first.stock_add = sum(g.stock_add for g in group)
            first.notes.append(f"Combined {len(group)} duplicate farmer lines (rows "
                               + ", ".join(str(g.f.row) for g in group) + ")")
            for g in group[1:]:
                g.status, g.reason = "SKIPPED", f"Duplicate line merged into farmer row {first.f.row}"


# --------------------------------------------------------------------------- #
# Writing
# --------------------------------------------------------------------------- #
def apply_updates(wb, ws, cols: dict, results: list[Result], cfg: dict):
    """Write ONLY price / mrp / stock cells. Returns {(row, col): new_value}."""
    changes: dict[tuple[int, int], Any] = {}
    for r in results:
        if r.status != "UPDATED" or not r.target or r.stock_add is None:
            continue
        t = r.target
        old_stock = to_number(t.stock) or 0
        new_stock = old_stock + r.stock_add
        changes[(t.row, cols["price"])] = fmt(r.new_price)
        changes[(t.row, cols["mrp"])] = fmt(r.new_mrp)
        changes[(t.row, cols["stock"])] = fmt(new_stock)
    for (row, col), val in changes.items():
        ws.cell(row, col).value = val
    return changes


def verify_output(src: Path, dst: Path, changes: dict, sheet: str) -> list[str]:
    """Integrity check: dst must equal src everywhere except the intended cells."""
    a = openpyxl.load_workbook(src)
    b = openpyxl.load_workbook(dst)
    errs = []
    if a.sheetnames != b.sheetnames:
        errs.append(f"Sheet names differ: {a.sheetnames} vs {b.sheetnames}")
    for name in a.sheetnames:
        wa, wb_ = a[name], b[name]
        if wa.dimensions != wb_.dimensions:
            errs.append(f"{name}: dimensions {wa.dimensions} -> {wb_.dimensions}")
        for row in wa.iter_rows():
            for c in row:
                new = wb_.cell(c.row, c.column).value
                expected = changes.get((c.row, c.column), c.value) if name == sheet else c.value
                if new != expected:
                    errs.append(f"{name}!{c.coordinate}: expected {expected!r}, found {new!r}")
    return errs


HEADER_FILL = PatternFill("solid", fgColor="1F4E78")


def write_report(path: Path, results: list[Result], summary: dict, cfg: dict):
    wb = openpyxl.Workbook()

    def sheet(title, headers, rows, first=False):
        ws = wb.active if first else wb.create_sheet()
        ws.title = title
        ws.append(headers)
        for r in rows:
            ws.append(r)
        for c in ws[1]:
            c.font = Font(bold=True, color="FFFFFF")
            c.fill = HEADER_FILL
            c.alignment = Alignment(vertical="center", wrap_text=True)
        for i, h in enumerate(headers, 1):
            width = max([len(str(h))] + [len(str(r[i - 1])) for r in rows if i - 1 < len(r)] or [10])
            ws.column_dimensions[get_column_letter(i)].width = min(max(width + 2, 10), 70)
        ws.freeze_panes = "A2"
        for row in ws.iter_rows(min_row=2):
            for c in row:
                c.alignment = Alignment(vertical="top", wrap_text=True)
        return ws

    # Summary
    s_rows = [[k, v] for k, v in summary.items()]
    s_rows += [[], ["Settings", ""]] + [[k, json.dumps(cfg[k]) if not isinstance(cfg[k], (str, int, float, bool)) else cfg[k]]
                                        for k in ("stock_mode", "auto_threshold", "review_threshold",
                                                  "ambiguity_margin", "exclude_categories")]
    sheet("Summary", ["Item", "Value"], s_rows, first=True)

    upd = []
    for r in results:
        if r.status != "UPDATED" or not r.target:
            continue
        t, f = r.target, r.f
        old_stock = to_number(t.stock) or 0
        upd.append([f.row, f.name, t.parent, t.child, t.item_code, t.row, r.score, r.basis,
                    t.price, fmt(r.new_price), t.mrp, fmt(r.new_mrp),
                    old_stock, fmt(r.stock_add), fmt(old_stock + r.stock_add), "; ".join(r.notes)])
    sheet("Updated", ["Farmer row", "Farmer product", "Matched catalogue product", "Variant",
                      "Item code", "Product sheet row", "Name score", "Match basis",
                      "Old sale price", "New sale price", "Old MRP", "New MRP",
                      "Old stock", "Stock added", "New stock", "Notes"], upd)

    rev = [[r.f.row, r.f.name, r.f.category, r.reason,
            " | ".join(f"{n} ({s})" for n, s in r.candidates),
            r.f.sale, r.f.mrp, r.f.delivered, r.f.unit, r.f.pack_size,
            "Not applied - confirm match, then update manually or add a synonym"]
           for r in results if r.status == "REVIEW"]
    sheet("Needs Review", ["Farmer row", "Farmer product", "Category", "Why flagged",
                           "Top catalogue candidates (score)", "Sale price", "MRP",
                           "Delivered", "Unit", "Pack size", "Action"], rev)

    un = [[r.f.row, r.f.name, r.f.category, r.f.delivered, r.f.unit, r.f.pack_size,
           r.f.sale, r.f.mrp, r.reason,
           f"{r.candidates[0][0]} ({r.candidates[0][1]})" if r.candidates else "",
           "Additional product - not in catalogue; create it or ignore"]
          for r in results if r.status == "UNMATCHED"]
    sheet("Unmatched", ["Farmer row", "Farmer product", "Category", "Delivered", "Unit",
                        "Pack size", "Sale price", "MRP", "Reason", "Closest catalogue item",
                        "Action"], un)

    warn = []
    for r in results:
        for n in r.notes:
            warn.append([r.f.row, r.f.name, r.status, n])
        if r.status == "SKIPPED":
            warn.append([r.f.row, r.f.name, r.status, r.reason])
    sheet("Warnings", ["Farmer row", "Farmer product", "Status", "Message"], warn)
    wb.save(path)


# --------------------------------------------------------------------------- #
# Orchestration
# --------------------------------------------------------------------------- #
def run(products: Path, farmer: Path, out_dir: Path, cfg: dict,
        product_sheet: Optional[str] = None, farmer_sheet: Optional[str] = None) -> dict:
    out_dir.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory() as td:
        tmp = Path(td)
        p_path = ensure_xlsx(Path(products), tmp)
        f_path = ensure_xlsx(Path(farmer), tmp)

        wb = openpyxl.load_workbook(p_path)
        ws = wb[product_sheet] if product_sheet else wb.worksheets[0]
        hdr, pcols = resolve_columns(ws, cfg["product_columns"], REQUIRED_PRODUCT, "Product file")

        fwb = openpyxl.load_workbook(f_path, data_only=True)
        fws = fwb[farmer_sheet] if farmer_sheet else fwb.worksheets[0]
        fhdr, fcols = resolve_columns(fws, cfg["farmer_columns"], REQUIRED_FARMER, "Farmer file")

        norm = Normalizer(cfg)
        parents, pstats = load_products(ws, hdr, pcols, cfg, norm)
        farmer_rows = load_farmer(fws, fhdr, fcols)
        log.info("Catalogue: %d product rows (%d excluded, %d blank) in %d parent products",
                 pstats["rows"], pstats["excluded"], pstats["blank_rows"], len(parents))
        log.info("Farmer extract: %d lines", len(farmer_rows))

        results = []
        for f in farmer_rows:
            try:
                res = match_row(f, parents, cfg, norm)
                if res.status == "UPDATED":
                    plan_update(res, cfg)
            except Exception as exc:                      # one bad row never stops the run
                log.exception("Row %s failed", f.row)
                res = Result(f, "REVIEW", f"Unexpected error: {exc}")
            results.append(res)
        resolve_duplicates(results)
        for r in results:
            log.info("farmer row %-3s %-22s -> %-9s %s", r.f.row, r.f.name[:22], r.status,
                     (f"{r.target.parent} / {r.target.child} (row {r.target.row})" if r.target and r.status == "UPDATED" else r.reason))

        changes = apply_updates(wb, ws, pcols, results, cfg)
        out_products = out_dir / (Path(products).stem + "_Updated.xlsx")
        wb.save(out_products)
        errs = verify_output(p_path, out_products, changes, ws.title)
        if errs:
            raise SyncError("Integrity check FAILED:\n  " + "\n  ".join(errs[:20]))

        counts = {s: sum(r.status == s for r in results)
                  for s in ("UPDATED", "REVIEW", "UNMATCHED", "SKIPPED")}
        summary = {
            "Run time": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "Product file": Path(products).name,
            "Farmer file": Path(farmer).name,
            "Farmer lines read": len(farmer_rows),
            "Updated": counts["UPDATED"],
            "Needs manual review": counts["REVIEW"],
            "Unmatched (additional products)": counts["UNMATCHED"],
            "Skipped": counts["SKIPPED"],
            "Catalogue cells changed": len(changes),
            "Integrity check (only price/MRP/stock cells changed)": "PASSED",
        }
        out_report = out_dir / "Update_Report.xlsx"
        write_report(out_report, results, summary, cfg)
    summary["Updated product file"] = str(out_products)
    summary["Report"] = str(out_report)
    return {"summary": summary, "results": results, "changes": changes}


def setup_logging(out_dir: Path, verbose: bool) -> None:
    out_dir.mkdir(parents=True, exist_ok=True)
    fmt_ = logging.Formatter("%(asctime)s %(levelname)-7s %(message)s", "%H:%M:%S")
    log.setLevel(logging.DEBUG if verbose else logging.INFO)
    log.handlers.clear()
    for h in (logging.StreamHandler(sys.stdout), logging.FileHandler(out_dir / "run.log", "w", "utf-8")):
        h.setFormatter(fmt_)
        log.addHandler(h)


def main(argv: Optional[list[str]] = None) -> int:
    ap = argparse.ArgumentParser(description="Update Product Excel from a Farmer Extract Excel.")
    ap.add_argument("--products", required=True, type=Path, help="Product Details workbook")
    ap.add_argument("--farmer", required=True, type=Path, help="Farmer Extract workbook")
    ap.add_argument("--out-dir", type=Path, default=Path("output"))
    ap.add_argument("--config", type=Path, help="JSON file overriding DEFAULT_CONFIG keys")
    ap.add_argument("--stock-mode", choices=["packs", "delivered"], help="Override stock_mode")
    ap.add_argument("--product-sheet"); ap.add_argument("--farmer-sheet")
    ap.add_argument("-v", "--verbose", action="store_true")
    a = ap.parse_args(argv)

    setup_logging(a.out_dir, a.verbose)
    cfg = copy.deepcopy(DEFAULT_CONFIG)
    try:
        if a.config:
            cfg = deep_merge(cfg, json.loads(a.config.read_text(encoding="utf-8")))
        if a.stock_mode:
            cfg["stock_mode"] = a.stock_mode
        out = run(a.products, a.farmer, a.out_dir, cfg, a.product_sheet, a.farmer_sheet)
    except SyncError as e:
        log.error("%s", e)
        return 1
    except (OSError, json.JSONDecodeError, KeyError) as e:
        log.error("Could not complete: %s: %s", type(e).__name__, e)
        return 1
    log.info("-" * 60)
    for k, v in out["summary"].items():
        log.info("%-52s %s", k, v)
    return 0


if __name__ == "__main__":
    sys.exit(main())