# PBIP / PBIR / TMDL 檔案骨架（已實測可被 Power BI Desktop 載入）

## 目錄結構

```
MyReport.pbip
MyReport.SemanticModel/
  .platform                        # 選用：git 整合用，含 logicalId
  definition.pbism                 # $schema + version + settings
  definition/
    database.tmdl                  # database '名字' + compatibilityLevel 1550
    model.tmdl                     # model Model + culture + dataAccessOptions
    relationships.tmdl             # 每個關係一段
    tables/
      <表名>.tmdl                  # 欄位、量值、分割區（M 查詢）
MyReport.Report/
  .platform
  definition.pbir                  # datasetReference.byPath.path → ../MyReport.SemanticModel
  definition/
    version.json                   # ← 缺這個會報 "Cannot find file 'version.json'"
    report.json                    # themeCollection + settings
    pages/
      pages.json                   # pageOrder + activePageName
      page1/
        page.json                  # displayName / displayOption / width / height
        visuals/
          v01/visual.json          # 一個視覺一個資料夾
data/                              # 由生成器落地：清洗後 CSV + 日期表 CSV
```

## Schema URL（Desktop 會用正則校驗，抄錯就 blocking error）

| 檔案 | `$schema` |
|---|---|
| `.pbip` | `https://developer.microsoft.com/json-schemas/fabric/pbip/pbipProperties/1.0.0/schema.json` |
| `definition.pbir` | `.../fabric/item/report/definitionProperties/1.0.0/schema.json` |
| `definition.pbism` | `.../fabric/item/semanticModel/definitionProperties/1.0.0/schema.json` |
| `definition/version.json` | `.../fabric/item/report/definition/versionMetadata/1.0.0/schema.json` |
| `definition/report.json` | `.../fabric/item/report/definition/report/2.0.0/schema.json` |
| `pages/pages.json` | `.../fabric/item/report/definition/pagesMetadata/1.0.0/schema.json` |
| `pages/page1/page.json` | `.../fabric/item/report/definition/page/2.0.0/schema.json` |
| `visuals/v01/visual.json` | `.../fabric/item/report/definition/visualContainer/2.0.0/schema.json` |

（`...` = `https://developer.microsoft.com/json-schemas`）

Desktop 的校驗訊息會直接給期望正則，例如：

```
Expected '$schema' property in '...SalesReport.pbip' to follow patterns:
^https://developer.microsoft.com/json-schemas/fabric/pbip/pbipProperties/1.[0-9]+.[0-9]+/schema.json$
```

## 最小可用內容

`MyReport.pbip`

```json
{
  "$schema": "https://developer.microsoft.com/json-schemas/fabric/pbip/pbipProperties/1.0.0/schema.json",
  "version": "1.0",
  "artifacts": [{ "report": { "path": "MyReport.Report" } }],
  "settings": { "enableAutoRecovery": true }
}
```

`definition/version.json`

```json
{
  "$schema": ".../fabric/item/report/definition/versionMetadata/1.0.0/schema.json",
  "version": "2.0.0"
}
```

`definition/report.json`

```json
{
  "$schema": ".../fabric/item/report/definition/report/2.0.0/schema.json",
  "themeCollection": {},
  "settings": { "useStylableVisualContainerHeader": true }
}
```

`pages/pages.json`

```json
{
  "$schema": ".../fabric/item/report/definition/pagesMetadata/1.0.0/schema.json",
  "pageOrder": ["page1"],
  "activePageName": "page1"
}
```

`pages/page1/page.json`

```json
{
  "$schema": ".../fabric/item/report/definition/page/2.0.0/schema.json",
  "name": "page1",
  "displayName": "銷售總覽",
  "displayOption": "FitToPage",
  "height": 720,
  "width": 1280
}
```

## visual.json（卡片與圖表）

必要欄位：`$schema`、`name`、`position{x,y,height,width}`，且 `visual` / `visualGroup` 二選一；
物件是 `additionalProperties: false` —— 多寫一個自創欄位就會報錯。

卡片（`queryState` 的鍵是**小寫** `values`）：

```json
{
  "$schema": ".../visualContainer/2.0.0/schema.json",
  "name": "v01",
  "position": { "x": 16, "y": 16, "z": 0, "width": 270, "height": 110, "tabOrder": 1 },
  "visual": {
    "visualType": "card",
    "query": { "queryState": { "values": { "projections": [
      { "field": { "Measure": { "Expression": { "SourceRef": { "Entity": "銷售明細" } },
                                "Property": "銷售額" } },
        "queryRef": "銷售明細.銷售額", "nativeQueryRef": "銷售額" } ] } } },
    "objects": { "title": [ { "properties": { "text": { "expr": {
      "Literal": { "Value": "'銷售額'" } } } } } ] }
  }
}
```

圖表（折線/柱狀：`Category` + `Y`，注意大寫）：

```json
"queryState": {
  "Category": { "projections": [ { "field": { "Column": { ... "Property": "產品" } },
                                   "queryRef": "銷售明細.產品", "nativeQueryRef": "產品" } ] },
  "Y":        { "projections": [ { "field": { "Measure": { ... "Property": "銷售額" } },
                                   "queryRef": "銷售明細.銷售額", "nativeQueryRef": "銷售額" } ] }
}
```

## table tmdl 骨架

```tmdl
table '銷售明細'
	lineageTag: <guid>

	measure 銷售額 = SUM('銷售明細'[金額])
		formatString: #,0
		lineageTag: <guid>

	column 日期
		dataType: dateTime
		formatString: yyyy-mm-dd
		lineageTag: <guid>
		summarizeBy: none
		sourceColumn: 日期

	partition '銷售明細' = m
		mode: import
		source =
				let
					Source = Csv.Document(File.Contents("C:/path/data/銷售明細.csv"), [Delimiter = ",", Encoding = 65001, QuoteStyle = QuoteStyle.Csv]),
					Promoted = Table.PromoteHeaders(Source, [PromoteAllScalars = true]),
					Typed = Table.TransformColumnTypes(Promoted, {{"日期", type date}, {"金額", type number}})
				in
					Typed
```

`relationships.tmdl`

```tmdl
relationship <guid>
	fromColumn: '銷售明細'.日期
	toColumn: '日期表'.日期
```

`database.tmdl`

```tmdl
database 'SalesReport'
	compatibilityLevel: 1550
```

`model.tmdl`

```tmdl
model Model
	culture: zh-TW
	defaultPowerBIDataSourceVersion: powerBI_V3
	sourceQueryCulture: zh-TW
	dataAccessOptions
		legacyRedirects
		returnErrorValuesAsNull
```

## 實測踩坑記錄

| 症狀 | 原因 | 解法 |
|---|---|---|
| `Cannot find file 'version.json'` | 報表缺 `definition/version.json` | 補上（見上表） |
| `Expected '$schema' ... to follow patterns` | schema 版本字串不符正則 | 照錯誤訊息給的正則改 |
| 視覺全空白但模型有數 | `queryState` 鍵大小寫錯（`Values` vs `values`） | 卡片用 `values`，圖表用 `Category`/`Y` |
| 開檔後所有視覺顯示「資料不完整」 | import 模式未刷新 | 按「刷新」，或資料頁按「立即刷新」 |
| M 查詢語法錯誤 `type type text` | 型別要寫 `type text`，`Int64.Type` 例外不加 type | 見上骨架 |
| 開第二個 `.pbip` 沒有新視窗 | Desktop 單實例 | 同一視窗切換，或先關掉再開 |
