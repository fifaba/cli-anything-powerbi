#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
pbip_check.py — 在打開 Power BI Desktop 之前，先把 PBIP 專案自查一遍。

Desktop 的 schema 校驗很嚴格，錯誤只會在打開時以對話框跳出；這支腳本把同樣的
檢查提前做，讓「生成 → 修正」變成可重複的迴圈，而不是靠人手試錯。

用法:
    python pbip_check.py "C:\\...\\SalesReport.pbip"
    python pbip_check.py "C:\\...\\SalesReport.pbip" --json
"""
from __future__ import annotations

import argparse
import json
import re
import sys
from pathlib import Path

SCHEMA_OK = {
    "pbip": re.compile(r"^https://developer\.microsoft\.com/json-schemas/fabric/pbip/pbipProperties/1\.[0-9]+\.[0-9]+/schema\.json$"),
    "pbir": re.compile(r"^https://developer\.microsoft\.com/json-schemas/fabric/item/report/definitionProperties/1\.[0-9]+\.[0-9]+/schema\.json$"),
    "pbism": re.compile(r"^https://developer\.microsoft\.com/json-schemas/fabric/item/semanticModel/definitionProperties/1\.[0-9]+\.[0-9]+/schema\.json$"),
    "version": re.compile(r"^https://developer\.microsoft\.com/json-schemas/fabric/item/report/definition/versionMetadata/1\.[0-9]+\.[0-9]+/schema\.json$"),
    "report": re.compile(r"^https://developer\.microsoft\.com/json-schemas/fabric/item/report/definition/report/[0-9]+\.[0-9]+\.[0-9]+/schema\.json$"),
    "pages": re.compile(r"^https://developer\.microsoft\.com/json-schemas/fabric/item/report/definition/pagesMetadata/[0-9]+\.[0-9]+\.[0-9]+/schema\.json$"),
    "page": re.compile(r"^https://developer\.microsoft\.com/json-schemas/fabric/item/report/definition/page/[0-9]+\.[0-9]+\.[0-9]+/schema\.json$"),
    "visual": re.compile(r"^https://developer\.microsoft\.com/json-schemas/fabric/item/report/definition/visualContainer/[0-9]+\.[0-9]+\.[0-9]+/schema\.json$"),
}


class Report:
    def __init__(self) -> None:
        self.items: list[tuple[str, str, str]] = []

    def ok(self, stage: str, msg: str) -> None:
        self.items.append(("PASS", stage, msg))

    def warn(self, stage: str, msg: str) -> None:
        self.items.append(("WARN", stage, msg))

    def fail(self, stage: str, msg: str) -> None:
        self.items.append(("FAIL", stage, msg))

    @property
    def failed(self) -> bool:
        return any(s == "FAIL" for s, _, _ in self.items)


def load_json(path: Path, stage: str, rep: Report) -> dict | None:
    if not path.exists():
        rep.fail(stage, f"缺少檔案 {path.name}")
        return None
    try:
        data = json.loads(path.read_text(encoding="utf-8-sig"))
    except json.JSONDecodeError as exc:
        rep.fail(stage, f"{path.name} 不是合法 JSON：{exc}")
        return None
    return data


def check_schema(data: dict, key: str, stage: str, name: str, rep: Report) -> bool:
    sch = data.get("$schema")
    if not sch:
        rep.fail(stage, f"{name} 缺 $schema")
        return False
    if not SCHEMA_OK[key].match(sch):
        rep.fail(stage, f"{name} 的 $schema 不符期望正則：{sch}")
        return False
    return True


def parse_tmdl(path: Path) -> dict:
    """粗略抽出 table / column / measure 名稱，足夠做交叉檢查。"""
    text = path.read_text(encoding="utf-8-sig")
    name = None
    m = re.match(r"table\s+(?:'((?:[^']|'')+)'|(\S+))", text)
    if m:
        name = (m.group(1) or m.group(2)).replace("''", "'")
    columns = re.findall(r"^\tcolumn\s+(?:'((?:[^']|'')+)'|(\S+))\s*$", text, re.M)
    measures = re.findall(r"^\tmeasure\s+(?:'((?:[^']|'')+)'|([^=]+?))\s*=", text, re.M)
    lineage = re.findall(r"lineageTag:\s*(\S+)", text)
    sources = re.findall(r'File\.Contents\("([^"]+)"\)', text)
    data_category = re.search(r"^\tdataCategory:\s*(\S+)", text, re.M)
    return {
        "name": name,
        "columns": [(a or b).replace("''", "'") for a, b in columns],
        "measures": [re.sub(r"^\s+|\s+$", "", a or b) for a, b in measures],
        "lineage": lineage,
        "sources": sources,
        "dataCategory": data_category.group(1) if data_category else None,
    }


def main() -> int:
    ap = argparse.ArgumentParser(description="檢查 PBIP 專案是否可以正常被打開")
    ap.add_argument("pbip")
    ap.add_argument("--json", action="store_true")
    args = ap.parse_args()

    pbip_path = Path(args.pbip)
    rep = Report()
    if not pbip_path.exists():
        print(f"找不到 {pbip_path}", file=sys.stderr)
        return 2
    root = pbip_path.parent
    project = pbip_path.stem

    # ---------- 1. 專案入口 ----------
    top = load_json(pbip_path, "專案", rep)
    if top:
        check_schema(top, "pbip", "專案", pbip_path.name, rep)
        arts = top.get("artifacts") or []
        if not arts:
            rep.fail("專案", ".pbip 的 artifacts 是空的")
        for a in arts:
            rp = a.get("report", {}).get("path")
            if not rp:
                rep.fail("專案", "artifacts 缺少 report.path")
            elif not (root / rp).exists():
                rep.fail("專案", f"artifacts 指向的報表目錄不存在：{rp}")
        rep.ok("專案", "入口檔結構正確")

    # ---------- 2. 模型 ----------
    mdir = root / f"{project}.SemanticModel"
    defm = mdir / "definition"
    model_info: dict[str, dict] = {}
    if not (mdir / "definition.pbism").exists():
        rep.fail("模型", "缺少 definition.pbism")
    if not (defm / "database.tmdl").exists():
        rep.fail("模型", "缺少 definition/database.tmdl")
    else:
        db = (defm / "database.tmdl").read_text(encoding="utf-8-sig")
        if "compatibilityLevel: 1550" not in db:
            rep.warn("模型", "database.tmdl 沒有 compatibilityLevel: 1550")
    if not (defm / "model.tmdl").exists():
        rep.fail("模型", "缺少 definition/model.tmdl")

    tdir = defm / "tables"
    if not tdir.exists():
        rep.fail("模型", "缺少 definition/tables 目錄")
    else:
        all_lineage: list[str] = []
        for f in sorted(tdir.glob("*.tmdl")):
            info = parse_tmdl(f)
            if not info["name"]:
                rep.fail("模型", f"{f.name} 解析不到 table 名稱")
                continue
            model_info[info["name"]] = info
            all_lineage += info["lineage"]
            for src in info["sources"]:
                p = Path(src)
                if not p.exists():
                    rep.fail("模型", f"表 {info['name']} 的資料檔不存在：{src}")
            if info["sources"]:
                header = p.read_text(encoding="utf-8-sig").splitlines()
                cols_in_file = [c.strip() for c in header[0].split(",")] if header else []
                missing = [c for c in info["columns"] if c not in cols_in_file]
                if missing:
                    rep.fail("模型", f"表 {info['name']} 的欄位不在資料檔裡：{missing}")
            if info["dataCategory"] == "Time":
                rep.ok("模型", f"日期表 {info['name']} 已標記為 Time")
        dup = {x for x in all_lineage if all_lineage.count(x) > 1}
        if dup:
            rep.fail("模型", f"lineageTag 重複：{sorted(dup)[:3]}")
        if model_info:
            rep.ok("模型", f"共 {len(model_info)} 張表、{sum(len(v['measures']) for v in model_info.values())} 個量值")

    # ---------- 3. 關聯 ----------
    relf = defm / "relationships.tmdl"
    if relf.exists():
        pat = re.compile(
            r"^\t(?:from|to)Column:\s*(?:'((?:[^']|'')+)'|([^.\s]+))\.(?:'((?:[^']|'')+)'|(\S+))\s*$",
            re.M)
        for m in pat.finditer(relf.read_text(encoding="utf-8-sig")):
            tbl = (m.group(1) or m.group(2) or "").replace("''", "'")
            col = (m.group(3) or m.group(4) or "").replace("''", "'")
            if tbl not in model_info:
                rep.fail("關聯", f"關係引用了不存在的表 {tbl}")
            elif col not in model_info[tbl]["columns"]:
                rep.fail("關聯", f"關係引用了不存在的欄位 {tbl}.{col}")

    # ---------- 4. 報表 ----------
    rdir = root / f"{project}.Report"
    defr = rdir / "definition"
    if not (rdir / "definition.pbir").exists():
        rep.fail("報表", "缺少 definition.pbir")
    else:
        pbir = load_json(rdir / "definition.pbir", "報表", rep)
        if pbir:
            check_schema(pbir, "pbir", "報表", "definition.pbir", rep)
            ds = pbir.get("datasetReference", {}).get("byPath", {}).get("path")
            if not ds:
                rep.fail("報表", "definition.pbir 缺 datasetReference.byPath.path")
            elif not (rdir / ds).exists() and not (Path(ds).is_absolute() and Path(ds).exists()):
                rep.warn("報表", f"datasetReference 指向 {ds}（相對報表目錄），確認語意模型在同一層")
    if not (defr / "version.json").exists():
        rep.fail("報表", "缺少 definition/version.json —— 這是 Desktop 最常見的開檔失敗原因")
    else:
        vj = load_json(defr / "version.json", "報表", rep)
        if vj:
            check_schema(vj, "version", "報表", "version.json", rep)
            if not re.match(r"^\d+\.\d+\.\d+$", str(vj.get("version", ""))):
                rep.fail("報表", "version.json 的 version 要是 x.y.z")

    rj = load_json(defr / "report.json", "報表", rep)
    if rj:
        check_schema(rj, "report", "報表", "report.json", rep)
    pages_meta = load_json(defr / "pages" / "pages.json", "報表", rep)
    page_dirs = []
    if pages_meta:
        check_schema(pages_meta, "pages", "報表", "pages.json", rep)
        page_dirs = pages_meta.get("pageOrder") or []

    visual_count = 0
    for pid in page_dirs:
        pdir = defr / "pages" / pid
        pj = load_json(pdir / "page.json", "頁面", rep)
        if not pj:
            continue
        check_schema(pj, "page", "頁面", f"{pid}/page.json", rep)
        pw, ph = pj.get("width"), pj.get("height")
        for need in ("name", "displayName", "displayOption"):
            if not pj.get(need):
                rep.fail("頁面", f"{pid}/page.json 缺 {need}")
        for vf in sorted((pdir / "visuals").glob("*/visual.json")):
            vj = load_json(vf, "視覺", rep)
            if not vj:
                continue
            visual_count += 1
            tag = f"{pid}/{vf.parent.name}"
            check_schema(vj, "visual", "視覺", tag, rep)
            pos = vj.get("position") or {}
            for k in ("x", "y", "width", "height"):
                if k not in pos:
                    rep.fail("視覺", f"{tag} 的 position 缺 {k}")
            if pw and ph and all(k in pos for k in ("x", "y", "width", "height")):
                if pos["x"] + pos["width"] > pw or pos["y"] + pos["height"] > ph:
                    rep.warn("視覺", f"{tag} 超出頁面範圍 ({pw}x{ph})")
            visual = vj.get("visual") or {}
            if not visual.get("visualType"):
                rep.fail("視覺", f"{tag} 缺 visualType")
            qs = (visual.get("query") or {}).get("queryState") or {}
            if not qs:
                rep.fail("視覺", f"{tag} 沒有 queryState（視覺不會有內容）")
            for role, body in qs.items():
                for p in body.get("projections") or []:
                    qr = p.get("queryRef", "")
                    field = p.get("field") or {}
                    kind = "Measure" if "Measure" in field else "Column"
                    name = (field.get(kind) or {}).get("Property")
                    table = ((field.get(kind) or {}).get("Expression") or {}).get(
                        "SourceRef", {}).get("Entity")
                    if table not in model_info:
                        rep.fail("視覺", f"{tag} 引用了不存在的表 {table}")
                    elif name not in (model_info[table]["measures"] if kind == "Measure"
                                      else model_info[table]["columns"]):
                        rep.fail("視覺", f"{tag} 引用了不存在的{kind} {table}.{name}")
                    if qr and qr != f"{table}.{name}":
                        rep.warn("視覺", f"{tag} 的 queryRef({qr}) 與欄位({table}.{name}) 不一致")
    if visual_count:
        rep.ok("報表", f"{len(page_dirs)} 頁、{visual_count} 個視覺，欄位引用全部對得上")

    # ---------- 5. 提醒 ----------
    has_time_table = any(i["dataCategory"] == "Time" for i in model_info.values())
    if not has_time_table:
        for name, info in model_info.items():
            if any("日期" in c or c.lower() == "date" for c in info["columns"]):
                rep.warn("模型", f"專案沒有任何 Time 日期表，但 {name} 有日期欄（時間智能函數會退化）")

    out = [{"level": s, "stage": st, "message": m} for s, st, m in rep.items]
    if args.json:
        print(json.dumps({"ok": not rep.failed, "items": out}, ensure_ascii=False, indent=2))
    else:
        for level, stage, msg in rep.items:
            icon = {"PASS": "OK ", "WARN": "!! ", "FAIL": "XX "}[level]
            print(f"{icon}[{stage}] {msg}")
        print()
        if rep.failed:
            print("結論：有 FAIL，先修好再用 Desktop 打開（否則會跳「發現問題」對話框）。")
        else:
            print("結論：結構檢查通過。打開 Desktop 後記得按一次「刷新」，資料才會進來。")
    return 1 if rep.failed else 0


if __name__ == "__main__":
    sys.exit(main())
