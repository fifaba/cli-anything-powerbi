#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
pbip_build.py — 由一份 spec.json 生成可直接用 Power BI Desktop 打開的 PBIP 專案。

用法:
    python pbip_build.py spec.json -o "C:\\...\\MyProject"      # 生成
    python pbip_build.py --demo -o "C:\\...\\Demo"              # 用內建範例生成
    python pbip_build.py --print-spec                           # 印出 spec 範本

設計原則:
  1) 只依賴標準庫（xlsx 需要 openpyxl，缺失時會給明確提示）
  2) 產出的每個 JSON/TMDL 都對齊已驗證可被 Desktop 載入的結構
  3) data/ 下的日期表由腳本自己寫出，呼叫者只需提供事實資料 CSV
"""
from __future__ import annotations

import argparse
import csv
import datetime as dt
import json
import re
import shutil
import sys
import unicodedata
import uuid
from pathlib import Path

SCHEMA = {
    "pbip": "https://developer.microsoft.com/json-schemas/fabric/pbip/pbipProperties/1.0.0/schema.json",
    "pbir": "https://developer.microsoft.com/json-schemas/fabric/item/report/definitionProperties/1.0.0/schema.json",
    "pbism": "https://developer.microsoft.com/json-schemas/fabric/item/semanticModel/definitionProperties/1.0.0/schema.json",
    "version": "https://developer.microsoft.com/json-schemas/fabric/item/report/definition/versionMetadata/1.0.0/schema.json",
    "report": "https://developer.microsoft.com/json-schemas/fabric/item/report/definition/report/2.0.0/schema.json",
    "pages": "https://developer.microsoft.com/json-schemas/fabric/item/report/definition/pagesMetadata/1.0.0/schema.json",
    "page": "https://developer.microsoft.com/json-schemas/fabric/item/report/definition/page/2.0.0/schema.json",
    "visual": "https://developer.microsoft.com/json-schemas/fabric/item/report/definition/visualContainer/2.0.0/schema.json",
}

PAGE_W, PAGE_H = 1280, 720
MARGIN, GAP, CARD_H, CHART_H = 16, 16, 110, 270

# spec 的 type -> (Desktop 內部 visualType, 角色對應)
VISUAL_TYPES = {
    "card": "card",
    "kpi": "kpi",
    "line": "lineChart",
    "lineChart": "lineChart",
    "bar": "barChart",
    "barChart": "barChart",
    "column": "columnChart",
    "columnChart": "columnChart",
    "clusteredBar": "clusteredBarChart",
    "clusteredColumn": "clusteredColumnChart",
    "pie": "pieChart",
    "pieChart": "pieChart",
    "donut": "donutChart",
    "donutChart": "donutChart",
    "table": "tableEx",
    "tableEx": "tableEx",
    "matrix": "pivotTable",
    "pivotTable": "pivotTable",
    "slicer": "slicer",
    "treemap": "treemap",
    "funnel": "funnel",
    "waterfall": "waterfall",
    "gauge": "gauge",
    "scatter": "scatterChart",
    "area": "areaChart",
}

# 每種視覺吃哪些角色（queryState key 一律用小寫/駝峰混合，跟 Desktop 產出的一致）
ROLE_MAP = {
    "card": ["values"],
    "kpi": ["indicator", "trendline", "goal"],
    "lineChart": ["category", "y", "series"],
    "barChart": ["category", "y"],
    "columnChart": ["category", "y"],
    "clusteredBarChart": ["category", "y"],
    "clusteredColumnChart": ["category", "y"],
    "pieChart": ["category", "y"],
    "donutChart": ["category", "y"],
    "tableEx": ["values"],
    "pivotTable": ["rows", "columns", "values"],
    "slicer": ["values"],
    "treemap": ["group", "values"],
    "funnel": ["category", "y"],
    "waterfall": ["category", "y"],
    "gauge": ["y", "min", "max"],
    "scatterChart": ["x", "y", "series"],
    "areaChart": ["category", "y"],
}

# queryState 的鍵是「視覺角色名」，不同視覺大小寫不一樣，必須逐個對齊
ROLE_KEY = {
    ("card", "values"): "values",
    ("tableEx", "values"): "Values",
    ("pivotTable", "rows"): "Rows",
    ("pivotTable", "columns"): "Columns",
    ("pivotTable", "values"): "Values",
    ("slicer", "values"): "Values",
    ("treemap", "group"): "Group",
    ("treemap", "values"): "Values",
    ("gauge", "y"): "Y",
    ("gauge", "min"): "MinValue",
    ("gauge", "max"): "MaxValue",
    ("scatterChart", "x"): "X",
    ("scatterChart", "y"): "Y",
    ("kpi", "indicator"): "Indicator",
    ("kpi", "trendline"): "TrendLine",
    ("kpi", "goal"): "Goal",
}


def role_key(vtype: str, role: str) -> str:
    if (vtype, role) in ROLE_KEY:
        return ROLE_KEY[(vtype, role)]
    return {"category": "Category", "y": "Y", "series": "Series"}.get(role, role.capitalize())


class SpecError(Exception):
    pass


def uid() -> str:
    return str(uuid.uuid4())


def quote_name(name: str) -> str:
    """TMDL 的識別名稱：含非 ASCII 或特殊字元時加單引號（與 Desktop 輸出一致）。"""
    if re.search(r"[^A-Za-z0-9_]", name):
        return "'" + name.replace("'", "''") + "'"
    return name


def col_ref(table: str, column: str) -> str:
    """關聯運算式裡的欄位引用：表名照 Desktop 習慣加引號，欄位只有在含特殊字元時才加。"""
    col = column if re.fullmatch(r"[A-Za-z0-9_\u4e00-\u9fff]+", column) else quote_name(column)
    return f"{quote_name(table)}.{col}"


def m_string(value: str) -> str:
    return '"' + value.replace('"', '""') + '"'


DTYPE_MAP = {
    "string": ("string", "none"),
    "text": ("string", "none"),
    "int": ("int64", "sum"),
    "int64": ("int64", "sum"),
    "double": ("double", "sum"),
    "number": ("double", "sum"),
    "decimal": ("decimal", "sum"),
    "date": ("dateTime", "none"),
    "datetime": ("dateTime", "none"),
    "bool": ("boolean", "none"),
    "boolean": ("boolean", "none"),
}

FORMAT_MAP = {
    "dateTime": "yyyy-mm-dd",
}


# --------------------------------------------------------------------------- #
# 資料準備
# --------------------------------------------------------------------------- #
def read_table_rows(path: Path, sheet: str | None = None) -> tuple[list[str], list[list[str]]]:
    """回傳 (header, rows)，支援 .csv / .xlsx。"""
    suffix = path.suffix.lower()
    if suffix == ".csv":
        last_err = None
        for enc in ("utf-8-sig", "utf-8", "big5", "cp950", "gb18030"):
            try:
                with path.open("r", encoding=enc, newline="") as fh:
                    rows = list(csv.reader(fh))
                break
            except UnicodeDecodeError as exc:
                last_err = exc
                rows = None
        if rows is None:
            raise SpecError(f"無法解讀 {path} 的編碼（最後錯誤: {last_err}）")
        rows = [r for r in rows if any((c or "").strip() for c in r)]
        if not rows:
            raise SpecError(f"{path} 沒有內容")
        header = [c.strip() for c in rows[0]]
        return header, rows[1:]
    if suffix in (".xlsx", ".xlsm"):
        try:
            import openpyxl  # type: ignore
        except ImportError as exc:  # pragma: no cover
            raise SpecError(
                "讀 xlsx 需要 openpyxl：pip install openpyxl（或先另存成 CSV）") from exc
        wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
        ws = wb[sheet] if sheet else wb[wb.sheetnames[0]]
        rows = [["" if v is None else str(v) for v in r]
                for r in ws.iter_rows(values_only=True)]
        rows = [r for r in rows if any(x.strip() for x in r)]
        wb.close()
        if not rows:
            raise SpecError(f"{path} 的 {sheet or '第一張工作表'} 沒有內容")
        return [c.strip() for c in rows[0]], rows[1:]
    raise SpecError(f"不支援的資料格式: {path.suffix}（只支援 .csv/.xlsx）")


def norm_key(value: str) -> str:
    return re.sub(r"\s+", "", unicodedata.normalize("NFKC", value or "")).lower()


def align_columns(header: list[str], wanted: list[str]) -> list[int | None]:
    """把 spec 的欄位名對到檔案實際欄位（容忍全形/空白/大小寫差異）。"""
    idx = {norm_key(h): i for i, h in enumerate(header)}
    out = []
    for col in wanted:
        key = norm_key(col)
        if key in idx:
            out.append(idx[key])
            continue
        fuzzy = [i for k, i in idx.items() if key in k or k in key]
        out.append(fuzzy[0] if len(fuzzy) == 1 else None)
    return out


def write_date_table(path: Path, start: dt.date, end: dt.date) -> int:
    with path.open("w", encoding="utf-8", newline="") as fh:
        w = csv.writer(fh)
        w.writerow(["日期", "年", "季", "月", "年月", "年月名稱"])
        day, n = start, 0
        while day <= end:
            w.writerow([day.isoformat(), day.year, f"Q{(day.month - 1) // 3 + 1}",
                        day.month, int(f"{day.year}{day.month:02d}"),
                        f"{day.year}-{day.month:02d}"])
            day += dt.timedelta(days=1)
            n += 1
    return n


def parse_date(value: str) -> dt.date | None:
    value = (value or "").strip()
    if not value:
        return None
    value = value.replace("年", "-").replace("月", "-").replace("日", "").replace("/", "-").replace(".", "-")
    for fmt in ("%Y-%m-%d", "%Y-%m-%d %H:%M:%S", "%Y%m%d", "%d-%m-%Y", "%m-%d-%Y"):
        try:
            return dt.datetime.strptime(value, fmt).date()
        except ValueError:
            continue
    return None


def clean_value(value: str, dtype: str) -> str:
    value = (value or "").strip()
    if dtype == "dateTime":
        d = parse_date(value)
        return d.isoformat() if d else ""
    if dtype in ("double", "decimal", "int64"):
        v = re.sub(r"[,，\s$＄]", "", value)
        try:
            num = float(v)
        except ValueError:
            return ""
        return str(int(num)) if dtype == "int64" else f"{num:.6g}"
    return re.sub(r"\s{2,}", " ", value)


# --------------------------------------------------------------------------- #
# spec 解析
# --------------------------------------------------------------------------- #
def load_spec(path: Path) -> dict:
    try:
        spec = json.loads(path.read_text(encoding="utf-8-sig"))
    except json.JSONDecodeError as exc:
        raise SpecError(f"{path} 不是合法 JSON：{exc}") from exc
    spec.setdefault("culture", "zh-TW")
    if not spec.get("project"):
        raise SpecError("spec 必須有 project（PBIP 專案名，例如 SalesReport）")
    if not spec.get("tables"):
        raise SpecError("spec 必須有 tables")
    return spec


def resolve_path(base: Path, raw: str) -> Path:
    p = Path(raw)
    return p if p.is_absolute() else (base / p)


# --------------------------------------------------------------------------- #
# 模型（TMDL）
# --------------------------------------------------------------------------- #
def build_table_index(spec: dict) -> dict:
    """表名 -> {'columns': {...}, 'measures': {...}}"""
    index = {}
    for t in spec["tables"]:
        cols = {c["name"]: c for c in t.get("columns", [])}
        for c in spec.get("calculatedColumns", []):
            if c["table"] == t["name"]:
                cols[c["name"]] = {"name": c["name"], "dataType": c.get("dataType", "string")}
        index[t["name"]] = {"columns": cols, "measures": {}, "isDate": bool(t.get("isDateTable"))}
    for m in spec.get("measures", []):
        index.setdefault(m["table"], {"columns": {}, "measures": {}, "isDate": False})
        index[m["table"]]["measures"][m["name"]] = m
    return index


def tmdl_table(t: dict, spec: dict, columns: list[dict], measures: list[dict], data_path: Path) -> str:
    lines = [f"table {quote_name(t['name'])}", f"\tlineageTag: {uid()}", ""]
    for m in measures:
        lines.append(f"\tmeasure {quote_name(m['name'])} = {m['dax']}")
        if m.get("formatString"):
            lines.append(f"\t\tformatString: {m['formatString']}")
        if m.get("displayFolder"):
            lines.append(f"\t\tdisplayFolder: {m['displayFolder']}")
        if m.get("description"):
            lines.append(f"\t\tdescription: {m['description']}")
        lines.append(f"\t\tlineageTag: {uid()}")
        lines.append("")
    if t.get("dataCategory"):
        pass  # dataCategory 掛在 table 上，見下方
    for c in columns:
        dtype = DTYPE_MAP.get(c.get("dataType", "string"), ("string", "none"))[0]
        lines.append(f"\tcolumn {quote_name(c['name'])}")
        lines.append(f"\t\tdataType: {dtype}")
        fmt = c.get("formatString") or FORMAT_MAP.get(dtype)
        if fmt:
            lines.append(f"\t\tformatString: {fmt}")
        lines.append(f"\t\tlineageTag: {uid()}")
        lines.append(f"\t\tsummarizeBy: {c.get('summarizeBy', DTYPE_MAP.get(c.get('dataType', 'string'), ('string', 'none'))[1])}")
        if c.get("isKey"):
            lines.append("\t\tisKey")
        lines.append(f"\t\tsourceColumn: {c.get('sourceColumn', c['name'])}")
        lines.append("")
    if t.get("dataCategory"):
        lines.insert(1, f"\tdataCategory: {t['dataCategory']}")
    # 分割區
    path_m = m_string(str(data_path).replace("\\", "/"))
    cols_m = ", ".join(f'{{"{c["name"]}", {m_type(c.get("dataType", "string"))}}}' for c in columns)
    delimiter = t.get("delimiter", ",")
    lines += [
        f"\tpartition {quote_name(t['name'])} = m",
        "\t\tmode: import",
        "\t\tsource =",
        "\t\t\t\tlet",
        f"\t\t\t\t\tSource = Csv.Document(File.Contents({path_m}), [Delimiter = \"{delimiter}\", Encoding = 65001, QuoteStyle = QuoteStyle.Csv]),",
        "\t\t\t\t\tPromoted = Table.PromoteHeaders(Source, [PromoteAllScalars = true]),",
        f"\t\t\t\t\tTyped = Table.TransformColumnTypes(Promoted, {{{cols_m}}})",
        "\t\t\t\tin",
        "\t\t\t\t\tTyped",
        "",
    ]
    return "\n".join(lines)


def m_type(dtype: str) -> str:
    """M 語言型別；Int64.Type 不是 type 關鍵字形式，要特別處理。"""
    mapped = {"int64": "Int64.Type", "double": "number", "decimal": "number",
              "dateTime": "date", "boolean": "logical"}.get(
                  DTYPE_MAP.get(dtype, ("string", "none"))[0], "text")
    return mapped if mapped == "Int64.Type" else f"type {mapped}"


def build_model(spec: dict, root: Path) -> None:
    project = spec["project"]
    model_dir = root / f"{project}.SemanticModel"
    def_dir = model_dir / "definition"
    (def_dir / "tables").mkdir(parents=True, exist_ok=True)

    table_index = build_table_index(spec)
    data_dir = root / "data"
    data_dir.mkdir(parents=True, exist_ok=True)

    # 日期表（腳本自己產生，呼叫者不用準備）
    date_tables = {}
    for t in spec["tables"]:
        if t.get("isDateTable") or t.get("type") == "date":
            dr = spec.get("dateTable", {})
            start = dt.date.fromisoformat(dr.get("start", f"{dt.date.today().year}-01-01"))
            end = dt.date.fromisoformat(dr.get("end", f"{dt.date.today().year}-12-31"))
            p = data_dir / f"date_table_{t['name']}.csv"
            rows = write_date_table(p, start, end)
            date_tables[t["name"]] = (p, rows)

    # 資料落地：清洗後寫入 data/，讓模型只依賴乾淨資料
    for t in spec["tables"]:
        if t.get("isDateTable") or t.get("type") == "date":
            continue
        src = t.get("source") or {}
        if not src.get("path"):
            raise SpecError(f"表 {t['name']} 缺少 source.path")
        src_path = resolve_path(Path(spec["_base"]), src["path"])
        if not src_path.exists():
            raise SpecError(f"找不到資料檔：{src_path}")
        header, rows = read_table_rows(src_path, src.get("sheet"))
        wanted = [c["name"] for c in t["columns"]]
        mapping = align_columns(header, wanted)
        missing = [w for i, w in zip(mapping, wanted) if i is None]
        if missing:
            raise SpecError(
                f"表 {t['name']} 的欄位在 {src_path.name} 找不到：{missing}；檔案實際欄位 {header}")
        seen, cleaned = set(), []
        for r in rows:
            raw = [(r[i] if i < len(r) else "") for i in mapping]
            if not any((v or "").strip() for v in raw):
                continue
            key = tuple((v or "").strip() for v in raw)
            if key in seen:
                continue
            seen.add(key)
            cleaned.append([clean_value(v, c.get("dataType", "string"))
                            for v, c in zip(raw, t["columns"])])
        out = data_dir / (re.sub(r'[\\/:*?"<>|]', "_", t["name"]) + ".csv")
        with out.open("w", encoding="utf-8", newline="") as fh:
            w = csv.writer(fh)
            w.writerow(wanted)
            w.writerows(cleaned)
        t["_dataFile"] = out
        print(f"  · {t['name']}: {len(cleaned)} 行（來源 {src_path.name}）")

    # database.tmdl / model.tmdl
    (def_dir / "database.tmdl").write_text(
        f"database {quote_name(project)}\n\tcompatibilityLevel: 1550\n", encoding="utf-8")
    (def_dir / "model.tmdl").write_text(
        "model Model\n"
        f"\tculture: {spec['culture']}\n"
        "\tdefaultPowerBIDataSourceVersion: powerBI_V3\n"
        f"\tsourceQueryCulture: {spec['culture']}\n"
        "\tdataAccessOptions\n\t\tlegacyRedirects\n\t\treturnErrorValuesAsNull\n",
        encoding="utf-8")

    # 各表
    for t in spec["tables"]:
        if t.get("isDateTable") or t.get("type") == "date":
            p = date_tables[t["name"]][0]
            cols = t.get("columns") or [
                {"name": "日期", "dataType": "date", "isKey": True},
                {"name": "年", "dataType": "int"},
                {"name": "季", "dataType": "string"},
                {"name": "月", "dataType": "int"},
                {"name": "年月", "dataType": "int"},
                {"name": "年月名稱", "dataType": "string"},
            ]
            t = dict(t, dataCategory="Time", columns=cols)
            content = tmdl_table(t, spec, cols, [], p)
        else:
            content = tmdl_table(t, spec, t["columns"],
                                 [m for m in spec.get("measures", []) if m["table"] == t["name"]],
                                 t["_dataFile"])
        (def_dir / "tables" / f"{t['name']}.tmdl").write_text(content, encoding="utf-8")

    # 計算結果表以外的關聯
    rel_lines = []
    for r in spec.get("relationships", []):
        f_tbl, f_col = r["from"].split(".", 1)
        t_tbl, t_col = r["to"].split(".", 1)
        rel_lines.append(f"relationship {uid()}")
        rel_lines.append(f"\tfromColumn: {col_ref(f_tbl, f_col)}")
        rel_lines.append(f"\ttoColumn: {col_ref(t_tbl, t_col)}")
        rel_lines.append("")
    (def_dir / "relationships.tmdl").write_text("\n".join(rel_lines), encoding="utf-8")

    (model_dir / "definition.pbism").write_text(json.dumps({
        "$schema": SCHEMA["pbism"],
        "version": "4.0",
        "settings": {},
    }, ensure_ascii=False, indent=2), encoding="utf-8")
    (model_dir / ".platform").write_text(json.dumps({
        "$schema": "https://developer.microsoft.com/json-schemas/fabric/gitIntegration/platformProperties/2.0.0/schema.json",
        "metadata": {"type": "SemanticModel", "displayName": spec.get("modelName", project)},
        "config": {"version": "2.0", "logicalId": uid()},
    }, ensure_ascii=False, indent=2), encoding="utf-8")


# --------------------------------------------------------------------------- #
# 報表（PBIR）
# --------------------------------------------------------------------------- #
def field_json(query_ref: str, table_index: dict) -> dict:
    if "." not in query_ref:
        raise SpecError(f"欄位引用要寫成 表.欄位，收到 {query_ref}")
    table, name = query_ref.split(".", 1)
    if table not in table_index:
        raise SpecError(f"欄位 {query_ref} 的表 {table} 不在 tables 裡")
    kind = "Measure" if name in table_index[table]["measures"] else "Column"
    return {
        "field": {kind: {"Expression": {"SourceRef": {"Entity": table}}, "Property": name}},
        "queryRef": f"{table}.{name}",
        "nativeQueryRef": name,
    }


def auto_layout(visuals: list[dict]) -> None:
    """沒給 pos 的視覺，自動排成「卡片一列 + 其餘兩欄」。"""
    cards = [v for v in visuals if VISUAL_TYPES.get(v["type"]) == "card"]
    others = [v for v in visuals if VISUAL_TYPES.get(v["type"]) != "card"]
    if cards:
        n = len(cards)
        w = (PAGE_W - MARGIN * (n + 1)) // max(n, 1)
        for i, v in enumerate(cards):
            v.setdefault("pos", {})
        for i, v in enumerate(cards):
            pos = v["pos"]
            pos.setdefault("x", MARGIN + i * (w + MARGIN))
            pos.setdefault("y", MARGIN)
            pos.setdefault("w", w)
            pos.setdefault("h", CARD_H)
        top = MARGIN + CARD_H + GAP
    else:
        top = MARGIN
    per_row = 2
    w = (PAGE_W - MARGIN * (per_row + 1)) // per_row
    for i, v in enumerate(others):
        pos = v.setdefault("pos", {})
        r, c = divmod(i, per_row)
        pos.setdefault("x", MARGIN + c * (w + MARGIN))
        pos.setdefault("y", top + r * (CHART_H + GAP))
        pos.setdefault("w", w)
        pos.setdefault("h", CHART_H)


def visual_roles(v: dict) -> dict[str, list[str]]:
    """把 spec 的欄位鍵翻成 Desktop 的角色。spec 一律用 measure/values/category… 這些名字，
    避免與座標的 x/y 撞名。"""
    vtype = VISUAL_TYPES[v["type"]]
    roles = ROLE_MAP[vtype]
    out: dict[str, list[str]] = {}
    for key in ("values", "measure", "field", "category", "group", "series",
                "rows", "columns", "x", "y_measure", "min", "max"):
        if key not in v:
            continue
        if key in ("measure", "field"):
            role = "values"
        elif key == "y_measure":
            role = "y"
        elif key == "values":
            # 圖表類視覺的量值角色叫 y（不是 values）
            role = "values" if "values" in roles else ("y" if "y" in roles else "values")
        else:
            role = key
        if role not in roles:
            continue
        val = v[key]
        out.setdefault(role, []).extend(val if isinstance(val, list) else [val])
    if not out:
        raise SpecError(
            f"視覺 {v.get('title') or v['type']} 沒有任何欄位；"
            f"{vtype} 可用角色：{roles}")
    return out


def build_report(spec: dict, root: Path) -> None:
    project = spec["project"]
    rep_dir = root / f"{project}.Report"
    def_dir = rep_dir / "definition"
    (def_dir / "pages").mkdir(parents=True, exist_ok=True)

    (rep_dir / "definition.pbir").write_text(json.dumps({
        "$schema": SCHEMA["pbir"],
        "version": "4.0",
        "datasetReference": {"byPath": {"path": f"../{project}.SemanticModel"}},
    }, ensure_ascii=False, indent=2), encoding="utf-8")

    (def_dir / "version.json").write_text(json.dumps({
        "$schema": SCHEMA["version"], "version": "2.0.0"}, ensure_ascii=False, indent=2),
        encoding="utf-8")

    (def_dir / "report.json").write_text(json.dumps({
        "$schema": SCHEMA["report"],
        "themeCollection": {},
        "settings": {"useStylableVisualContainerHeader": True},
    }, ensure_ascii=False, indent=2), encoding="utf-8")

    table_index = build_table_index(spec)
    pages = spec.get("pages") or [{"name": "總覽", "visuals": []}]
    order = []
    for pi, page in enumerate(pages, start=1):
        pid = f"page{pi}"
        order.append(pid)
        pdir = def_dir / "pages" / pid
        (pdir / "visuals").mkdir(parents=True, exist_ok=True)
        page_json = {
            "$schema": SCHEMA["page"],
            "name": pid,
            "displayName": page.get("name", f"第 {pi} 頁"),
            "displayOption": page.get("displayOption", "FitToPage"),
            "height": page.get("height", PAGE_H),
            "width": page.get("width", PAGE_W),
        }
        (pdir / "page.json").write_text(json.dumps(page_json, ensure_ascii=False, indent=2),
                                        encoding="utf-8")
        visuals = [dict(v) for v in page.get("visuals", [])]
        auto_layout(visuals)
        for vi, v in enumerate(visuals, start=1):
            vid = f"v{vi:02d}"
            vdir = pdir / "visuals" / vid
            vdir.mkdir(parents=True, exist_ok=True)
            vtype = VISUAL_TYPES[v["type"]]
            query_state = {}
            for role, refs in visual_roles(v).items():
                key = role_key(vtype, role)
                query_state[key] = {"projections": [field_json(r, table_index) for r in refs]}
            visual = {"visualType": vtype, "query": {"queryState": query_state}}
            objects = dict(v.get("objects") or {})
            if v.get("title"):
                text_expr = {"Literal": {"Value": "'" + v["title"] + "'"}}
                title_prop = {"properties": {"text": {"expr": text_expr}}}
                objects.setdefault("title", [title_prop])
            if objects:
                visual["objects"] = objects
            pos = v.get("pos") or {}
            payload = {
                "$schema": SCHEMA["visual"],
                "name": vid,
                "position": {
                    "x": int(pos["x"]), "y": int(pos["y"]), "z": 0,
                    "width": int(pos["w"]), "height": int(pos["h"]),
                    "tabOrder": vi,
                },
                "visual": visual,
            }
            (vdir / "visual.json").write_text(json.dumps(payload, ensure_ascii=False, indent=2),
                                             encoding="utf-8")

    (def_dir / "pages" / "pages.json").write_text(json.dumps({
        "$schema": SCHEMA["pages"],
        "pageOrder": order,
        "activePageName": order[0],
    }, ensure_ascii=False, indent=2), encoding="utf-8")

    (rep_dir / ".platform").write_text(json.dumps({
        "$schema": "https://developer.microsoft.com/json-schemas/fabric/gitIntegration/platformProperties/2.0.0/schema.json",
        "metadata": {"type": "Report", "displayName": spec.get("reportName", project)},
        "config": {"version": "2.0", "logicalId": uid()},
    }, ensure_ascii=False, indent=2), encoding="utf-8")


def build_pbip(spec: dict, root: Path) -> Path:
    project = spec["project"]
    root.mkdir(parents=True, exist_ok=True)
    build_model(spec, root)
    build_report(spec, root)
    pbip = root / f"{project}.pbip"
    pbip.write_text(json.dumps({
        "$schema": SCHEMA["pbip"],
        "version": "1.0",
        "artifacts": [{"report": {"path": f"{project}.Report"}}],
        "settings": {"enableAutoRecovery": True},
    }, ensure_ascii=False, indent=2), encoding="utf-8")
    return pbip


DEMO_SPEC = {
    "project": "DemoReport",
    "reportName": "示範報表",
    "culture": "zh-TW",
    "dateTable": {"start": "2026-01-01", "end": "2026-12-31"},
    "tables": [
        {
            "name": "銷售明細",
            "source": {"path": "sales.csv"},
            "columns": [
                {"name": "訂單編號", "dataType": "string"},
                {"name": "日期", "dataType": "date"},
                {"name": "客戶", "dataType": "string"},
                {"name": "產品", "dataType": "string"},
                {"name": "數量", "dataType": "int"},
                {"name": "金額", "dataType": "double"},
            ],
        },
        {"name": "日期表", "isDateTable": True},
    ],
    "relationships": [{"from": "銷售明細.日期", "to": "日期表.日期"}],
    "measures": [
        {"table": "銷售明細", "name": "銷售額", "dax": "SUM('銷售明細'[金額])", "formatString": "#,0"},
        {"table": "銷售明細", "name": "訂單數", "dax": "DISTINCTCOUNT('銷售明細'[訂單編號])", "formatString": "#,0"},
        {"table": "銷售明細", "name": "客單價", "dax": "DIVIDE([銷售額],[訂單數])", "formatString": "#,0"},
    ],
    "pages": [
        {
            "name": "銷售總覽",
            "visuals": [
                {"type": "card", "measure": "銷售明細.銷售額", "title": "銷售額"},
                {"type": "card", "measure": "銷售明細.訂單數", "title": "訂單數"},
                {"type": "card", "measure": "銷售明細.客單價", "title": "客單價"},
                {"type": "line", "category": "日期表.年月名稱", "values": ["銷售明細.銷售額"],
                 "title": "月度銷售額"},
                {"type": "bar", "category": "銷售明細.產品", "values": ["銷售明細.銷售額"],
                 "title": "各產品銷售額"},
            ],
        }
    ],
}


def main() -> int:
    ap = argparse.ArgumentParser(description="spec.json → Power BI PBIP 專案")
    ap.add_argument("spec", nargs="?", help="spec.json 路徑")
    ap.add_argument("-o", "--out", help="輸出目錄（會建立 <project>.pbip）")
    ap.add_argument("--demo", action="store_true", help="用內建範例 spec")
    ap.add_argument("--print-spec", action="store_true", help="印出 spec 範本")
    args = ap.parse_args()

    if args.print_spec:
        print(json.dumps(DEMO_SPEC, ensure_ascii=False, indent=2))
        return 0

    if args.demo:
        spec = json.loads(json.dumps(DEMO_SPEC))
        spec["_base"] = str(Path.cwd())
    elif args.spec:
        spec_path = Path(args.spec).resolve()
        spec = load_spec(spec_path)
        spec["_base"] = str(spec_path.parent)
    else:
        ap.error("需要 spec.json 或 --demo")

    if not args.out:
        ap.error("需要 -o/--out 指定輸出目錄")

    out = Path(args.out)
    if out.exists() and any(out.iterdir()):
        raise SpecError(f"輸出目錄不是空的：{out}（換一個目錄或先清空，避免覆蓋既有報表）")
    print(f"生成 {spec['project']} → {out}")
    pbip = build_pbip(spec, out)
    print(f"完成：{pbip}")
    print("下一步：用 Power BI Desktop 打開，按一次「刷新」載入資料（import 模式必須）。")
    return 0


if __name__ == "__main__":
    try:
        sys.exit(main())
    except SpecError as exc:
        print(f"[spec 錯誤] {exc}", file=sys.stderr)
        sys.exit(2)
