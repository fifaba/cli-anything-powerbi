# cli-anything-powerbi

**中文**：把「一份資料（CSV / XLSX）+ 一份 `spec.json`」變成 **Power BI 報表**。生成的是 Power BI 的 **PBIP 專案**（模型 TMDL + 報表 PBIR 的文字化格式），用 Power BI Desktop 打開、按一次刷新，就是可交付的儀表板。

**English**: Turn "one dataset (CSV / XLSX) + one `spec.json`" into a **Power BI report**. The output is a Power BI **PBIP project** (a text-based format: model in TMDL, report in PBIR). Open it in Power BI Desktop, press Refresh once, and you have a deliverable dashboard.

> **中文**：對照 `cli-anything-wps`——WPS 有 COM 介面可以直接操控，Power BI Desktop **沒有**對外自動化介面。所以這裡走微軟官方的「報表即文字檔」路線：先產檔，再讓 Desktop 讀。
>
> **English**: Contrast with `cli-anything-wps` — WPS exposes a COM API you can drive directly, while Power BI Desktop **has no** external automation API. So this tool follows Microsoft's official "report-as-text-files" route: generate the files first, then let Desktop read them.

## 為什麼值得用 / Why it's worth using

| 環節 / Step | 自動化 / Automated |
|---|---|
| 讀資料、清洗（去空白、去重、千分位、多格式日期）<br>Read & clean data (trim, dedupe, thousands separators, mixed date formats) | ✅ |
| 建模型：欄位型別、關聯、Time 日期表<br>Build the model: column types, relationships, a Time-marked date table | ✅ |
| DAX 量值（含時間智能，如 `SAMEPERIODLASTYEAR`）<br>DAX measures (including time intelligence) | ✅ |
| 報表版面：分頁、卡片/折線/柱狀/餅圖/矩陣/切片器、欄位綁定、標題<br>Layout: pages, cards/lines/bars/pies/matrix/slicer, field bindings, titles | ✅ |
| 配色、資料標籤、切片器微調<br>Colours, data labels, slicer fine-tuning | ❌ 介面點兩下更快 / two clicks in the UI is faster |

**中文**：實測 336 行 CSV → 完整報表約 **1 秒生成 + 30 秒刷新**；同樣內容手做約 20–30 分鐘。

**English**: Measured on a 336-row CSV: a complete report takes about **1 second to generate + 30 seconds to refresh**; building the same by hand takes 20–30 minutes.

## 前置條件 / Prerequisites

**中文**

- Windows + [Power BI Desktop](https://powerbi.microsoft.com/desktop/)（免費，不需登入也能做本機報表）
- Python 3.10+
- 讀 `.xlsx` 需要 `pip install openpyxl`（`.csv` 只用標準庫）

**English**

- Windows + [Power BI Desktop](https://powerbi.microsoft.com/desktop/) (free; local reports need no sign-in)
- Python 3.10+
- `pip install openpyxl` is required for `.xlsx` input (`.csv` uses the standard library only)

## 快速開始 / Quick start

```bash
# 1) 生成 / Generate（輸出目錄必須是空的 / the output folder must be empty）
python scripts/pbip_build.py examples/sales_spec.json -o "C:/work/MyReport"

# 2) 自查 / Self-check：比 Desktop 更早發現問題（schema、關聯、欄位引用）
#    catches problems earlier than Desktop does (schema, relationships, field references)
python scripts/pbip_check.py "C:/work/MyReport/MyReport.pbip"

# 3) 雙擊 .pbip → Desktop → 主頁「刷新」→ 微調 → 存檔
#    Double-click the .pbip → Desktop → Home ▸ Refresh → fine-tune → save
```

輔助指令 / Helper commands:

```bash
python scripts/pbip_build.py --print-spec          # 印出 spec 範本 / print the spec template
python scripts/pbip_build.py --demo -o "C:/work/Demo"
```

`pbip_check.py` 退出碼 / exit codes：`0` 通過 / pass、`1` 有 FAIL / has FAIL、`2` 找不到檔案 / file not found。

> **中文**：`examples/` 內的資料檔是**節錄樣本**（各 40–60 行），只為跑通流程；換成你自己的完整資料即可。
>
> **English**: The data files under `examples/` are **trimmed samples** (40–60 rows each), just enough to prove the pipeline; drop in your own full dataset.

## spec.json

```json
{
  "project": "SalesReport",
  "reportName": "銷售報表",
  "culture": "zh-TW",
  "dateTable": { "start": "2026-01-01", "end": "2026-12-31" },
  "tables": [
    {
      "name": "銷售明細",
      "source": { "path": "sales.csv" },
      "columns": [
        { "name": "日期", "dataType": "date" },
        { "name": "金額", "dataType": "double" }
      ]
    },
    { "name": "日期表", "isDateTable": true }
  ],
  "relationships": [{ "from": "銷售明細.日期", "to": "日期表.日期" }],
  "measures": [
    { "table": "銷售明細", "name": "銷售額", "dax": "SUM('銷售明細'[金額])", "formatString": "#,0" }
  ],
  "pages": [
    {
      "name": "銷售總覽",
      "visuals": [
        { "type": "card", "measure": "銷售明細.銷售額", "title": "銷售額" },
        { "type": "line", "category": "日期表.年月名稱", "values": ["銷售明細.銷售額"], "title": "月度銷售額" },
        { "type": "bar", "category": "銷售明細.產品", "values": ["銷售明細.銷售額"] }
      ]
    }
  ]
}
```

讀 Excel 時把 `source` 換成 / For Excel input, replace `source` with:

```json
"source": { "path": "預算與實際支出.xlsx", "sheet": "預算" }
```

重點 / Key points：

- **中文**：欄位一律 `表.欄位`；是量值還是欄位由腳本判斷（量值 → `Measure`，其餘 → `Column`）。
  **English**: Always reference fields as `Table.Field`; the script decides whether it is a measure (`Measure`) or a column (`Column`).
- **中文**：`dataType` 只認 `string / int / double / decimal / date / boolean`。
  **English**: `dataType` accepts only `string / int / double / decimal / date / boolean`.
- **中文**：沒有給 `pos` 的視覺會自動排版（卡片一列 + 其餘兩欄）；要精準就給 `pos: {x,y,w,h}`。
  **English**: Visuals without `pos` are auto-arranged (one row of cards + two columns below); pass `pos: {x,y,w,h}` for exact placement.
- **中文**：日期表由腳本自動生成：`日期 / 年 / 季 / 月 / 年月 / 年月名稱`，並標記 `dataCategory: Time`。
  **English**: The date table is generated for you with `Date / Year / Quarter / Month / YearMonth / YearMonthName` and marked `dataCategory: Time`.

### 支援的視覺類型 / Supported visual types

| `type` | Desktop visualType | 欄位鍵 / field keys |
|---|---|---|
| `card` | card | `measure` |
| `line` | lineChart | `category` + `values`（可加 `series` / optional `series`） |
| `bar` | barChart（橫向 / horizontal） | `category` + `values` |
| `column` | columnChart（直向 / vertical） | `category` + `values` |
| `pie` / `donut` | pieChart / donutChart | `category` + `values` |
| `table` | tableEx | `values` |
| `matrix` | pivotTable | `rows` + `columns` + `values` |
| `slicer` | slicer | `field` |
| `treemap` | treemap | `group` + `values` |
| `funnel` / `waterfall` / `area` | 同名 / same name | `category` + `values` |
| `gauge` | gauge | `values`（+ `min` / `max`） |
| `scatter` | scatterChart | `x` + `values` |

**中文**：更細的格式（顏色、資料標籤、標題字體）可以直接把 Desktop 認得的 `objects` 寫進視覺的 `objects`，腳本原樣帶入。

**English**: For finer formatting (colours, data labels, title fonts), put the `objects` payload Desktop understands straight into the visual's `objects`; the script passes it through untouched.

## 踩過的坑（都已內建）/ Pitfalls (all handled)

**中文**

1. **`$schema` 是硬門檻**：Desktop 逐字用正則校驗，錯一個字就 blocking error，整個報表開不了。
2. **`definition/version.json` 不可省**，缺了報 `Cannot find file 'version.json'`。
3. **queryState 的鍵是角色名且大小寫不一致**：卡片是 `values`（小寫），圖表是 `Category` / `Y`，矩陣是 `Rows` / `Columns` / `Values`。抄錯＝視覺空白。
4. **M 型別寫法**：`type text`、`type date`，但 `Int64.Type` 不加 `type`。
5. **import 模式開檔必空**：要按「刷新」才載入資料。
6. **Desktop 是單實例程式**：連開兩個 `.pbip` 會在同一個視窗切換，別誤判成打不開。

**English**

1. **`$schema` is a hard gate**: Desktop validates it with a literal regex; one wrong character is a blocking error and the whole report refuses to open.
2. **`definition/version.json` is mandatory**; without it Desktop reports `Cannot find file 'version.json'`.
3. **`queryState` keys are role names and their casing differs per visual**: cards use lowercase `values`, charts use `Category` / `Y`, matrix uses `Rows` / `Columns` / `Values`. Wrong casing = blank visual.
4. **M type syntax**: `type text`, `type date`, but `Int64.Type` takes no `type` prefix.
5. **Import mode always opens empty**: you must press Refresh to load data.
6. **Desktop is single-instance**: opening a second `.pbip` switches the same window — don't mistake that for "it won't open".

## 驗證狀態 / Verification status

**中文**

- 使用 `examples/sales_spec.json` 生成的專案，與手工調試、Desktop 打開並刷新出數的樣板，**視覺與模型定義逐字相同**（僅自動排版寬度不同）。
- `examples/budget_spec.json`（3 表 + 矩陣）可被 Desktop 正常打開。
- `matrix`（樞紐）的角色名按 PBIR 慣例實作，首次使用建議目視確認。

**English**

- A project generated from `examples/sales_spec.json` is **byte-for-byte identical** in visual and model definitions to a hand-tuned sample opened and refreshed in Desktop (only the auto-layout widths differ).
- `examples/budget_spec.json` (3 tables + matrix) opens cleanly in Desktop.
- The `matrix` (pivot) role names follow the PBIR convention; check it visually the first time you use it.

## 限制 / Limitations

**中文**：不支援自訂主題檔、書籤、按鈕動作、Python/R 視覺腳本、RLS 角色、增量刷新。資料清洗是通用規則；特殊業務規則（科目對照、退貨沖銷）請在寫 spec 前先處理。

**English**: Not supported: custom theme files, bookmarks, button actions, Python/R visual scripts, RLS roles, incremental refresh. Data cleaning is generic; handle special business rules (account mapping, return reversals) before writing the spec.

## 關於程式碼註解 / About code comments

**中文**：兩支腳本的註解與終端訊息保留中文（訊息裡直接引用 Desktop 的中文/英文錯誤原文，方便對照），而所有文件（README、SKILL、references）都是中英對照。需要英文註解的程式碼版本可再提出。

**English**: The two scripts keep Chinese comments and Chinese console messages (the messages quote Desktop's own error text so they line up 1:1), while every document (README, SKILL, references) is bilingual. An English-commented build of the code is available on request.

## 授權 / License

MIT，見 / see [LICENSE](LICENSE).
