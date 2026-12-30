---
name: "cli-anything-powerbi"
description: "Power BI 報表自動化：給一份資料（CSV/XLSX）+ 一份 spec.json，生成可被 Power BI Desktop 直接打開的 PBIP 專案（模型、量值、關聯、多頁視覺）｜Power BI report automation: turn a CSV/XLSX plus a spec.json into a PBIP project (model, measures, relationships, multi-page visuals) that Power BI Desktop can open directly"
---

# cli-anything-powerbi

**中文**：用一份 `spec.json` 把「資料檔案 + 想看的圖表」變成 **PBIP 專案**（Power BI 的文字化專案格式），再用 Power BI Desktop 打開即成報表。

**English**: Use a single `spec.json` to turn "a data file + the charts you want" into a **PBIP project** (Power BI's text-based project format); open it in Power BI Desktop and you have a report.

## 為什麼不是 COM 而是產檔 / Why generate files instead of driving COM

| | cli-anything-wps | cli-anything-powerbi |
|---|---|---|
| 自動化介面 / Automation API | WPS 有 COM，可以逐個物件操控<br>WPS exposes COM, can manipulate objects one by one | **Power BI Desktop 沒有任何對外自動化介面**<br>**Power BI Desktop has no external automation API** |
| 做法 / Approach | 開著程式、即時改內容<br>Keep the app open and edit live | 先把報表寫成文字檔（PBIP/PBIR/TMDL），再讓 Desktop 讀<br>Write the report as text files (PBIP/PBIR/TMDL), then let Desktop read them |
| 成品 / Output | 直接出 .pptx / .docx<br>Produces .pptx / .docx directly | 出 `.pbip` 專案 → 雙擊打開 → 按一次刷新<br>A `.pbip` project → double-click → refresh once |
| 限制 / Limits | 受 COM 能力限制<br>Bounded by COM capabilities | 受 JSON schema 與 Desktop 校驗限制<br>Bounded by JSON schema and Desktop validation |

**中文**：結論——**能自動到八成**（資料清洗、模型、關聯、日期表、量值、版面、欄位綁定、標題），最後兩成（配色、資料標籤、切片器擺位、最後微調）在介面裡點兩下比寫 JSON 快。

**English**: Bottom line — **about 80% is automated** (data cleaning, model, relationships, date table, measures, layout, field bindings, titles). The last 20% (colours, data labels, slicer placement, final polish) is faster with two clicks in the UI than with JSON.

## 前置條件 / Prerequisites

**中文**

- Windows + **Power BI Desktop**（免費，`C:\Program Files\Microsoft Power BI Desktop\bin\PBIDesktop.exe`）
- Python 3.10+
- 讀 `.xlsx` 需要 `openpyxl`；`.csv` 只用標準庫
- 不需要登入、不需要 Pro 授權即可做本機報表

**English**

- Windows + **Power BI Desktop** (free, `C:\Program Files\Microsoft Power BI Desktop\bin\PBIDesktop.exe`)
- Python 3.10+
- `openpyxl` is needed to read `.xlsx`; `.csv` uses the standard library only
- No sign-in and no Pro licence required for local reports

## 兩支工具 / The two tools（`scripts/`）

```bash
# 1) 生成：spec.json → PBIP 專案（輸出目錄必須不存在/空）
#    Generate: spec.json → PBIP project (the output folder must not exist / must be empty)
python scripts/pbip_build.py spec.json -o "C:\...\MyReport"

# 2) 自查：打開 Desktop 之前先驗結構，避免「發現問題」對話框
#    Self-check: validate the structure before opening Desktop, so you never see the error dialog
python scripts/pbip_check.py "C:\...\MyReport\MyReport.pbip"

# 輔助 / Helpers
python scripts/pbip_build.py --print-spec     # 印出完整 spec 範本 / print the full spec template
python scripts/pbip_build.py --demo -o ...    # 用內建範例生成 / generate from the built-in demo spec
```

**中文**：`pbip_check.py` 退出碼 0 = 通過，1 = 有 FAIL，2 = 找不到檔案。

**English**: `pbip_check.py` exit codes: 0 = pass, 1 = has FAIL, 2 = file not found.

## 標準流程（5 步）/ Standard workflow (5 steps)

```
1. 看資料：確認欄位名、日期格式、金額是否有千分位（腳本會自動清）
   Inspect the data: field names, date formats, thousands separators (all cleaned automatically)
2. 寫 spec.json：tables + measures + pages（視覺清單）
   Write spec.json: tables + measures + pages (the visual list)
3. python pbip_build.py spec.json -o <輸出目錄 / output dir>
4. python pbip_check.py <輸出>.pbip          # 必須 0 FAIL / must be 0 FAIL
5. 雙擊 .pbip → Desktop 打開 → 按「刷新」→ 目視微調（配色/標籤）→ Ctrl+S
   Double-click the .pbip → open in Desktop → Refresh → fine-tune visually (colours/labels) → Ctrl+S
```

**中文**：第 5 步的「刷新」是**必須**的：PBIP 只存定義不存資料快取，import 模式開檔時表是 0 行。

**English**: The Refresh in step 5 is **mandatory**: a PBIP stores only definitions, not a data cache, so tables are empty (0 rows) when opened in import mode.

## spec.json 結構 / spec.json structure

```json
{
  "project": "SalesReport",            // PBIP 專案名 = 檔名 / PBIP project name = file name
  "reportName": "銷售報表",
  "culture": "zh-TW",
  "dateTable": { "start": "2026-01-01", "end": "2026-12-31" },
  "tables": [
    { "name": "銷售明細",
      "source": { "path": "sales.csv" },            // 相對 spec 所在目錄；也吃 .xlsx + "sheet"
                                                    // relative to the spec folder; also accepts .xlsx + "sheet"
      "columns": [ { "name": "金額", "dataType": "double" },
                   { "name": "日期", "dataType": "date" } ] },
    { "name": "日期表", "isDateTable": true }        // 日期表由腳本自動產生 CSV，不用準備
                                                    // the date table CSV is generated for you
  ],
  "relationships": [ { "from": "銷售明細.日期", "to": "日期表.日期" } ],
  "measures": [
    { "table": "銷售明細", "name": "銷售額", "dax": "SUM('銷售明細'[金額])", "formatString": "#,0" }
  ],
  "pages": [
    { "name": "銷售總覽",
      "visuals": [
        { "type": "card", "measure": "銷售明細.銷售額", "title": "銷售額" },
        { "type": "line", "category": "日期表.年月名稱", "values": ["銷售明細.銷售額"],
          "title": "月度銷售額", "pos": { "x": 16, "y": 146, "w": 700, "h": 270 } },
        { "type": "bar", "category": "銷售明細.產品", "values": ["銷售明細.銷售額"] },
        { "type": "matrix", "rows": ["預算.科目"], "columns": ["預算.部門"],
          "values": ["預算.預算合計"] }
      ] }
  ]
}
```

要點 / Key points：

- **中文**：欄位一律寫 `表.欄位`；是不是量值由腳本自己判斷（量值 → `Measure`，否則 → `Column`）。
  **English**: Always write `Table.Field`; the script decides whether it is a measure (`Measure`, else `Column`).
- **中文**：`dataType` 只認 `string / int / double / decimal / date / boolean`。
  **English**: `dataType` accepts only `string / int / double / decimal / date / boolean`.
- **中文**：沒給 `pos` 的視覺會自動排成「卡片一列 + 其餘兩欄」；要精準排版就自己給 `pos`。
  **English**: Visuals without `pos` are auto-arranged as "one card row + two columns"; pass `pos` for exact placement.
- **中文**：日期表自動生成欄位 `日期 / 年 / 季 / 月 / 年月 / 年月名稱`，並標記 `dataCategory: Time`。
  **English**: The date table gets `Date / Year / Quarter / Month / YearMonth / YearMonthName` and is marked `dataCategory: Time`.

### 支援的視覺類型 / Supported visual types

| spec type | Desktop visualType | 需要的欄位鍵 / required field keys |
|---|---|---|
| `card` | card | `measure` |
| `line` | lineChart | `category` + `values`（可加 `series` / optional `series`） |
| `bar` | barChart（橫向 / horizontal） | `category` + `values` |
| `column` | columnChart（直向 / vertical） | `category` + `values` |
| `pie` / `donut` | pieChart / donutChart | `category` + `values` |
| `table` | tableEx | `values`（多個 / one or more） |
| `matrix` | pivotTable | `rows` + `columns` + `values` |
| `slicer` | slicer | `field` |
| `treemap` | treemap | `group` + `values` |
| `funnel` / `waterfall` / `area` | 同名 / same name | `category` + `values` |
| `gauge` | gauge | `values`（+ `min` / `max`） |
| `scatter` | scatterChart | `x` + `values` |

**中文**：想要更細的格式（顏色、資料標籤、標題字體），把 Desktop 認得的 `objects` 直接寫進視覺的 `objects` 欄位即可，腳本會原樣帶入。

**English**: For finer formatting (colours, data labels, title fonts), put the `objects` payload Desktop understands into the visual's `objects` field; the script passes it through unchanged.

## 踩過的坑（全部已內建在腳本裡）/ Pitfalls (all built into the scripts)

**中文**

1. **`$schema` 是硬門檻**：Desktop 用正則逐字校驗，缺一個欄位就 blocking error。錯誤對話框會直接印出期望正則，照著改即可；`pbip_check.py` 已把同一批正則內建。
2. **報表必須有 `definition/version.json`**：沒有就報 `Cannot find file 'version.json'`。
3. **TMDL 型別寫法**：M 的欄位型別要 `type text` / `type date`，`Int64.Type` 例外不加 `type`；`lineageTag` 每個物件要唯一。
4. **queryState 的鍵是「角色名」，大小寫因視覺而異**：卡片是 `values`（小寫），折線/柱狀是 `Category` / `Y`，表格與矩陣是 `Values` / `Rows` / `Columns`。抄錯大小寫＝視覺空白。
5. **import 模式開檔必空**：要按「刷新」才載入；資料量大時刷新要等。
6. **中文檔名/路徑可用**，但 M 的字串裡要正斜線，且引號要轉義成 `""`。
7. **Desktop 是單實例程式**：連續開兩個 `.pbip` 會共用同一個視窗，別誤判成「打不開」。

**English**

1. **`$schema` is a hard gate**: Desktop validates it literally with a regex; a single missing field is a blocking error. The error dialog prints the expected regex — just match it. `pbip_check.py` ships the same regexes.
2. **The report must contain `definition/version.json`**; without it Desktop reports `Cannot find file 'version.json'`.
3. **TMDL type syntax**: M column types are `type text` / `type date`, while `Int64.Type` takes no `type` prefix; every `lineageTag` must be unique.
4. **`queryState` keys are role names whose casing varies by visual**: cards use lowercase `values`, line/bar use `Category` / `Y`, table and matrix use `Values` / `Rows` / `Columns`. Wrong casing = blank visual.
5. **Import mode opens empty**: press Refresh to load; large models need time.
6. **Non-ASCII file names and paths work**, but M strings need forward slashes and doubled quotes (`""`).
7. **Desktop is single-instance**: opening two `.pbip` files reuses one window — don't read that as "it won't open".

## 已知限制 / Known limitations

**中文**

- `matrix`（樞紐）的角色名目前按 PBIR 慣例寫，**第一次用請目視確認**有值；若空白，把 `rows/columns/values` 的鍵改成介面裡看到的名稱再看。
- 不支援：自訂主題檔、書籤、按鈕動作、Python/R 視覺腳本、RLS 角色、增量刷新。
- 生成的資料是「清洗後落地 CSV」：清洗邏輯較通用（去空白/去重/千分位/多格式日期），特殊業務規則（科目對照、退貨沖銷）要在 spec 之前先處理好。

**English**

- The `matrix` (pivot) role names follow the PBIR convention; **verify it visually the first time**. If it renders blank, change the `rows/columns/values` keys to the names you see in the UI.
- Not supported: custom theme files, bookmarks, button actions, Python/R visual scripts, RLS roles, incremental refresh.
- Data is materialised as cleaned CSV: cleaning is generic (trim, dedupe, thousands separators, mixed date formats). Special business rules (account mapping, return reversals) must be handled before writing the spec.

## 檔案結構 / Repository layout

```
cli-anything-powerbi/
├── SKILL.md              # 本文件（Agent 入口）/ this file (the agent entry point)
├── scripts/
│   ├── pbip_build.py     # spec.json → PBIP 專案 / generates the PBIP project
│   └── pbip_check.py     # 打開 Desktop 前的結構自查 / pre-open structural self-check
├── references/
│   └── pbip-format.md    # 各檔案骨架與 schema 位址 / file skeletons and schema URLs
└── examples/
    ├── sales_spec.json   # CSV 單表範例（4 卡片 + 折線 + 條形）/ single CSV table example
    └── budget_spec.json  # 兩表關聯 + 矩陣範例 / two related tables + matrix example
```

**中文**：要改 schema 相關的寫法，先看 `references/pbip-format.md`；要改視覺角色名，先看本文件「踩過的坑」第 4 點。

**English**: Before touching anything schema-related read `references/pbip-format.md`; before changing visual role names read pitfall #4 above.
