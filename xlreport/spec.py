"""Read and validate the YAML report spec."""
from __future__ import annotations

import re
from dataclasses import dataclass, field
from pathlib import Path

import yaml

FORMATS = {
    "int": "#,##0",
    "number": "#,##0.00",
    "inr": "[$₹-4009] #,##,##0.00",
    "usd": "$#,##0.00",
    "percent": "0.0%",
    "date": "yyyy-mm-dd",
    "text": "@",
}
CHART_TYPES = {"bar", "column", "line", "pie"}
OPS = {">": "greaterThan", ">=": "greaterThanOrEqual", "<": "lessThan", "<=": "lessThanOrEqual",
       "==": "equal", "!=": "notEqual"}
COLORS = {"red": "FFC7CE", "amber": "FFEB9C", "green": "C6EFCE", "blue": "DDEBF7"}


class SpecError(ValueError):
    pass


@dataclass
class Highlight:
    column: str
    op: str
    value: float
    color: str = "red"


@dataclass
class Chart:
    type: str
    x: str
    y: list[str]
    title: str = ""


@dataclass
class Sheet:
    name: str
    query: str
    formats: dict[str, str] = field(default_factory=dict)
    totals: list[str] = field(default_factory=list)
    highlight: list[Highlight] = field(default_factory=list)
    chart: Chart | None = None
    note: str = ""


@dataclass
class KPI:
    label: str
    query: str
    format: str = "number"


@dataclass
class Spec:
    title: str
    sources: dict[str, dict]
    sheets: list[Sheet]
    kpis: list[KPI] = field(default_factory=list)
    params: dict[str, str] = field(default_factory=dict)
    base_dir: Path = Path(".")


def _need(d: dict, key: str, where: str):
    if key not in d or d[key] in (None, ""):
        raise SpecError(f"{where}: '{key}' is required")
    return d[key]


def _unknown(d: dict, allowed: set[str], where: str) -> None:
    extra = sorted(set(d) - allowed)
    if extra:
        raise SpecError(f"{where}: unknown key(s) {', '.join(extra)}; allowed: {', '.join(sorted(allowed))}")


def _format(name: str, where: str) -> str:
    if name not in FORMATS:
        raise SpecError(f"{where}: unknown format {name!r}; use one of {', '.join(FORMATS)}")
    return name


def parse_spec(data: dict, base_dir: Path = Path(".")) -> Spec:
    if not isinstance(data, dict):
        raise SpecError("spec must be a YAML mapping")
    _unknown(data, {"title", "sources", "sheets", "kpis", "params"}, "spec")
    title = str(data.get("title") or "Report")

    sources = _need(data, "sources", "spec")
    if not isinstance(sources, dict):
        raise SpecError("spec: 'sources' must map a table name to a file")
    norm_sources = {}
    for name, src in sources.items():
        src = {"csv": src} if isinstance(src, str) else dict(src or {})
        _unknown(src, {"csv", "sqlite", "delimiter", "encoding"}, f"source {name}")
        if ("csv" in src) == ("sqlite" in src):
            raise SpecError(f"source {name}: give exactly one of 'csv' or 'sqlite'")
        norm_sources[str(name)] = src

    sheets_raw = _need(data, "sheets", "spec")
    if not isinstance(sheets_raw, list) or not sheets_raw:
        raise SpecError("spec: 'sheets' must be a non-empty list")
    sheets, seen = [], set()
    for i, s in enumerate(sheets_raw, 1):
        where = f"sheet {i}"
        if not isinstance(s, dict):
            raise SpecError(f"{where}: must be a mapping")
        _unknown(s, {"name", "query", "formats", "totals", "highlight", "chart", "note"}, where)
        name = str(_need(s, "name", where))
        where = f"sheet {name!r}"
        if len(name) > 31 or re.search(r"[\[\]:*?/\\]", name):
            raise SpecError(f"{where}: Excel sheet names must be 31 characters or fewer without []:*?/\\")
        if name.lower() in seen or name.lower() in {"summary", "data notes"}:
            raise SpecError(f"{where}: duplicate or reserved sheet name")
        seen.add(name.lower())
        formats = {str(k): _format(str(v), where) for k, v in (s.get("formats") or {}).items()}
        highlights = []
        for h in s.get("highlight") or []:
            _unknown(h, {"column", "op", "value", "color"}, where + " highlight")
            op = str(_need(h, "op", where + " highlight"))
            if op not in OPS:
                raise SpecError(f"{where}: highlight op must be one of {', '.join(OPS)}")
            color = str(h.get("color", "red"))
            if color not in COLORS:
                raise SpecError(f"{where}: highlight color must be one of {', '.join(COLORS)}")
            highlights.append(Highlight(str(_need(h, "column", where + " highlight")), op,
                                        float(_need(h, "value", where + " highlight")), color))
        chart = None
        if s.get("chart"):
            c = s["chart"]
            _unknown(c, {"type", "x", "y", "title"}, where + " chart")
            ctype = str(c.get("type", "column"))
            if ctype not in CHART_TYPES:
                raise SpecError(f"{where}: chart type must be one of {', '.join(sorted(CHART_TYPES))}")
            y = c.get("y")
            y = [y] if isinstance(y, str) else list(y or [])
            if not y:
                raise SpecError(f"{where}: chart needs at least one 'y' column")
            chart = Chart(ctype, str(_need(c, "x", where + " chart")), [str(v) for v in y], str(c.get("title", "")))
        sheets.append(Sheet(name=name, query=str(_need(s, "query", where)), formats=formats,
                            totals=[str(t) for t in s.get("totals") or []], highlight=highlights,
                            chart=chart, note=str(s.get("note", ""))))

    kpis = []
    for k in data.get("kpis") or []:
        _unknown(k, {"label", "query", "format"}, "kpi")
        kpis.append(KPI(str(_need(k, "label", "kpi")), str(_need(k, "query", "kpi")),
                        _format(str(k.get("format", "number")), "kpi")))
    params = {str(k): str(v) for k, v in (data.get("params") or {}).items()}
    return Spec(title=title, sources=norm_sources, sheets=sheets, kpis=kpis, params=params, base_dir=base_dir)


def load_spec(path: Path) -> Spec:
    try:
        data = yaml.safe_load(path.read_text(encoding="utf-8"))
    except yaml.YAMLError as exc:
        raise SpecError(f"{path.name}: invalid YAML: {exc}") from None
    return parse_spec(data, path.parent)
