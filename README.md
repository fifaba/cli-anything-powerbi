# cli-anything-powerbi

把「一份資料（CSV / XLSX）+ 一份 `spec.json`」變成 **Power BI 報表**：
生成的是 Power BI 的 **PBIP 專案**（模型 TMDL + 報表 PBIR 的文字化格式），
用 Power BI Desktop 打開、按一次刷新，就是可交付的儀表板。

> 對照 `cli-anything-wps`：WPS 有 COM 介面可以直接操控，Power BI Desktop **沒有**對外自動化介面。
> 所以這裡走的是微軟官方的「報表即文字檔」路線：先產檔，再讓 Desktop 讀。

## 為什麼值得用

| 環節 | 自動化 |
|---|---|
| 讀資料、清洗（去空白、去重、千分位、多格式日期） | ✅ |
| 建模型：欄位型別、關聯、Time 日期表 | ✅ |
| DAX 量值（含時間智能，如 `SAMEPERIODLASTYEAR`） | ✅ |
| 報表版面：分頁、卡片/折線/柱狀/餅圖/矩陣/切片器、欄位綁定、標題 | ✅ |
| 配色、資料標籤、切片器微調 | ❌ 介面點兩下更快 |

實測：336 行 CSV → 完整報表約 **1 秒生成 + 30 秒刷新**；同樣內容手做約 20–30 分鐘。

## 前置條件

- Windows + [Power BI Desktop](https://powerbi.microsoft.com/desktop/)（免費，不需登入也能做本機報表）
- Python 3.10+
- 讀 `.xlsx` 需要 `pip install openpyxl`（`.csv` 只用標準庫）

## 快速開始

```bash
# 1) 生成（輸出目錄必須是空的）
python scripts/pbip_build.py examples/sales_spec.json -o "C:/work/MyReport"

# 2) 自查：比 Desktop 更早發現問題（schema、關聯、欄位引用）
python scripts/pbip_check.py "C:/work/MyReport/MyReport.pbip"

# 3) 雙擊 .pbip → Power BI Desktop → 主頁「刷新」→ 微調 → 存檔
```

輔助指令：

```bash
python scripts/pbip_build.py --print-spec          # 印出 spec 範本
python scripts/pbip_build.py --demo -o "C:/work/Demo"
```

`pbip_check.py` 退出碼：`0` 通過、`1` 有 FAIL、`2` 找不到檔案。

> `examples/` 內的資料檔是**節錄樣本**（各 40–60 行），只為跑通流程；換成你自己的完整資料即可。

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

讀 Excel 時把 `source` 換成：

```json
"source": { "path": "預算與實際支出.xlsx", "sheet": "預算" }
```

重點：

- 欄位一律 `表.欄位`；是量值還是欄位由腳本判斷（量值 → `Measure`，其餘 → `Column`）。
- `dataType` 只認 `string / int / double / decimal / date / boolean`。
- 沒有給 `pos` 的視覺會自動排版（卡片一列 + 其餘兩欄）；要精準就給 `pos: {x,y,w,h}`。
- 日期表由腳本自動生成：`日期 / 年 / 季 / 月 / 年月 / 年月名稱`，並標記 `dataCategory: Time`。

### 支援的視覺類型

| `type` | Desktop visualType | 欄位鍵 |
|---|---|---|
| `card` | card | `measure` |
| `line` | lineChart | `category` + `values`（可加 `series`） |
| `bar` | barChart（橫向） | `category` + `values` |
| `column` | columnChart（直向） | `category` + `values` |
| `pie` / `donut` | pieChart / donutChart | `category` + `values` |
| `table` | tableEx | `values` |
| `matrix` | pivotTable | `rows` + `columns` + `values` |
| `slicer` | slicer | `field` |
| `treemap` | treemap | `group` + `values` |
| `funnel` / `waterfall` / `area` | 同名 | `category` + `values` |
| `gauge` | gauge | `values`（+ `min` / `max`） |
| `scatter` | scatterChart | `x` + `values` |

更細的格式（顏色、資料標籤、標題字體）可以直接把 Desktop 認得的 `objects` 寫進視覺的 `objects`，腳本原樣帶入。

## 踩過的坑（都已內建）

1. **`$schema` 是硬門檻**：Desktop 逐字用正則校驗，錯一個字就 blocking error，整個報表開不了。
2. **`definition/version.json` 不可省**，缺了報 `Cannot find file 'version.json'`。
3. **queryState 的鍵是角色名且大小寫不一致**：卡片是 `values`（小寫），圖表是 `Category` / `Y`，矩陣是 `Rows` / `Columns` / `Values`。抄錯＝視覺空白。
4. **M 型別寫法**：`type text`、`type date`，但 `Int64.Type` 不加 `type`。
5. **import 模式開檔必空**：要按「刷新」才載入資料。
6. **Desktop 是單實例程式**：連開兩個 `.pbip` 會在同一個視窗切換，別誤判成打不開。

## 驗證狀態

- 使用 `examples/sales_spec.json` 生成的專案，與手工調試、Desktop 打開並刷新出數的樣板，**視覺與模型定義逐字相同**（僅自動排版寬度不同）。
- `examples/budget_spec.json`（3 表 + 矩陣）可被 Desktop 正常打開。
- `matrix`（樞紐）的角色名按 PBIR 慣例實作，首次使用建議目視確認。

## 限制

不支援：自訂主題檔、書籤、按鈕動作、Python/R 視覺腳本、RLS 角色、增量刷新。
資料清洗是通用規則；特殊業務規則（科目對照、退貨沖銷）請在寫 spec 前先處理。

## 授權

MIT，見 [LICENSE](LICENSE)。
