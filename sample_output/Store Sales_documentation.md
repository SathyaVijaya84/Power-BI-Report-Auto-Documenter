# Power BI documentation - Store Sales.pbix

_Generated 2026-12-04 05:01 by PBI Documenter 1.3.0_

- **Input type:** Power BI report (.pbix)
- **Model read from:** DataModel (decoded with pbixray)
- **Report read from:** Report/definition (PBIR)
- **Report format:** PBIR (enhanced report format)

## Overview

| Metric | Value |
|---|---|
| Tables | 7 |
| Columns | 69 |
| Measures | 32 |
| Relationships | 5 |
| Queries | 5 |
| Data sources | 1 |
| Pages | 3 |
| Visuals | 14 |
| Filters | 13 |
| Bookmarks | 0 |

**Overall complexity:** ★★☆☆☆ Low (2.0 / 5)

| Area | Rating | Basis |
|---|---|---|
| Power Query / data prep | ★☆☆☆☆ Very Low | 5 queries, 0 merges, 0 appends, 5 native SQL statements |
| Semantic model | ★★☆☆☆ Low | 7 tables, 5 relationships (0 bi-directional, 0 many-to-many), 7 calculated columns |
| DAX measures | ★★☆☆☆ Low | 32 measures, average score 2.0, 0 rated High/Very High |
| Report & visuals | ★★★☆☆ Medium | 3 pages, 14 visuals (13 data), 8 with workarounds/techniques |
| Performance readiness | ★★★★☆ 79 / 100 | 18 optimisation items (5 P1). Needs improvement: Data source & native SQL, Power Query (refresh), Semantic model |

- Data comes from SQL Server / Azure SQL.
- The model has 7 tables: 1 fact table(s) (Sales) and 4 dimension(s) (Item, Fiscal calendar, District, Date).
- Most complex measures: [New stores] (Low), [Total Sales Var %] (Low), [Sales LY] (Low).
- The report has 3 page(s) (2 standard, 1 drillthrough).
- Most complex visuals: District Monthly Sales / Sales in context of the year over year variance (7.8); Store Sales Overview / Store Sales Report (7.0); District Monthly Sales / Store Sales Report (7.0).
- Performance readiness 79/100. Weakest areas: Semantic model (38), Data source & native SQL (64), Power Query (refresh) (71). See 'Performance optimisation plan' (18 items, P1 first).
- Report purpose (inferred): 'Store Sales Overview' - Analytical breakdown; 'District Monthly Sales' - Executive overview / KPI scorecard.
- Review found 11 low, 8 info.

## Contents

- [Data sources](#data-sources) (5)
- [Power Query (M) queries](#power-query-m-queries) (5)
- [Source database objects (schema / table)](#source-database-objects-schema--table) (6)
- [SQL tables & attributes](#sql-tables--attributes) (5)
- [Native SQL queries](#native-sql-queries) (5)
- [Native SQL - output columns & lineage](#native-sql---output-columns--lineage) (21)
- [Tables](#tables) (7)
- [Columns](#columns) (69)
- [Measures (DAX)](#measures-dax) (32)
- [Hierarchies](#hierarchies) (2)
- [Native SQL - joins](#native-sql---joins) (1)
- [Relationships (model joins)](#relationships-model-joins) (5)
- [Joins in Power Query & DAX](#joins-in-power-query--dax) (2)
- [Page purpose & description](#page-purpose--description) (3)
- [Report pages](#report-pages) (3)
- [Visuals](#visuals) (14)
- [Visual field wells](#visual-field-wells) (53)
- [Native SQL - filters](#native-sql---filters) (2)
- [Filters (all levels)](#filters-all-levels) (13)
- [Page-level filters](#page-level-filters) (11)
- [Drillthrough-level filters](#drillthrough-level-filters) (1)
- [Visual-level filters](#visual-level-filters) (1)
- [Possibly unused objects](#possibly-unused-objects) (27)
- [Findings & recommendations](#findings--recommendations) (19)
- [Performance scorecard (which area needs improvement)](#performance-scorecard-which-area-needs-improvement) (8)
- [Performance optimisation plan](#performance-optimisation-plan) (18)
- [Page load estimate](#page-load-estimate) (3)

## Data sources

_Every physical source found in Power Query (M), resolved through parameters and query references._

| Query | Loaded to table | Connector | M function | Server / path / URL | Database | Storage mode | Native SQL |
|---|---|---|---|---|---|---|---|
| Store | Store | SQL Server / Azure SQL | Sql.Database | . | RetailBIDW | import | Yes |
| Sales | Sales | SQL Server / Azure SQL | Sql.Database | . | RetailBIDW | import | Yes |
| Item | Item | SQL Server / Azure SQL | Sql.Database | . | RetailBIDW | import | Yes |
| Fiscal calendar | Fiscal calendar | SQL Server / Azure SQL | Sql.Database | . | RetailBIDW | import | Yes |
| District | District | SQL Server / Azure SQL | Sql.Database | . | RetailBIDW | import | Yes |

## Power Query (M) queries

_All queries with their applied steps, transformations, native SQL and full M code._

### Store / Loaded table
- **Loads to table:** Store
- **Storage mode:** import
- **Sources:** SQL Server / Azure SQL: .
- **Steps:** 4
- **Transformations:** Type change
**Applied steps:**
```
Source  →  Sql.Database
Renamed Columns  →  Table.RenameColumns
Changed Type  →  Table.TransformColumnTypes
Renamed Columns1  →  Table.RenameColumns
```
- **Database objects:** retail.StoreDim
**Native SQL:**
```sql
select * from ip.retail.StoreDim
```
**M code:**
```powerquery
let
    Source = Sql.Database(".", "RetailBIDW", [Query="select * from ip.retail.StoreDim"]),
    #"Renamed Columns" = Table.RenameColumns(Source, {{"LocationID", "LocationID"}, {"City", "City Name"}, {"Territory", "Territory"}, {"PostalCode", "PostalCode"}, {"OpenDate", "OpenDate"}, {"SellingAreaSize", "SellingAreaSize"}, {"DistrictName", "DistrictName"}, {"Name", "Name"}, {"StoreNumberName", "StoreNumberName"}, {"StoreNumber", "StoreNumber"}, {"Chain", "Chain"}, {"DM", "DM"}, {"DM_Pic", "DM_Pic"}, {"DistrictID", "DistrictID"}}),
    #"Changed Type" = Table.TransformColumnTypes(#"Renamed Columns", {{"LocationID", Int64.Type}, {"City Name", type text}, {"Territory", type text}, {"PostalCode", type text}, {"OpenDate", type datetime}, {"SellingAreaSize", Int64.Type}, {"DistrictName", type text}, {"Name", type text}, {"StoreNumberName", type text}, {"StoreNumber", Int64.Type}, {"Chain", type text}, {"DM", type text}, {"DM_Pic", type text}, {"DistrictID", Int64.Type}}),
    #"Renamed Columns1" = Table.RenameColumns(#"Changed Type",{{"StoreNumberName", "Store name and number"}, {"OpenDate", "Opening date"}, {"PostalCode", "Postal code"}})
in
    #"Renamed Columns1"
```

### Sales / Loaded table
- **Loads to table:** Sales
- **Storage mode:** import
- **Sources:** SQL Server / Azure SQL: .
- **Steps:** 3
- **Transformations:** Type change
**Applied steps:**
```
Source  →  Sql.Database
Renamed Columns  →  Table.RenameColumns
Changed Type  →  Table.TransformColumnTypes
```
- **Database objects:** dbo.Monthly_sales, Retail.StoreDim
**Native SQL:**
```sql
SELECT s.[MonthID]+200 MonthID
      ,s.[ItemID]
      ,s.[LocationID]
      ,s.[Sum_GrossMarginAmount]
      ,s.[Sum_Regular_Sales_Dollars]
      ,s.[Sum_Markdown_Sales_Dollars]
      ,s.[Sum_Regular_Sales_Units]
      ,s.[Sum_Markdown_Sales_Units]
      ,s.[ScenarioID]
  FROM [dbo].[Monthly_sales] s tablesample (10 percent), IP.[Retail].[StoreDim] d 
  where s.LocationID = d.[LocationID]
 and MonthID+200>=concat(year(d.opendate ),RIGHT('0'+cast(month(d.opendate ) as varchar(2)), 2) )
```
**M code:**
```powerquery
let
    Source = Sql.Database(".", "RetailBIDW", [Query="SELECT s.[MonthID]+200 MonthID#(lf)      ,s.[ItemID]#(lf)      ,s.[LocationID]#(lf)      ,s.[Sum_GrossMarginAmount]#(lf)      ,s.[Sum_Regular_Sales_Dollars]#(lf)      ,s.[Sum_Markdown_Sales_Dollars]#(lf)      ,s.[Sum_Regular_Sales_Units]#(lf)      ,s.[Sum_Markdown_Sales_Units]#(lf)      ,s.[ScenarioID]#(lf)  FROM [dbo].[Monthly_sales] s tablesample (10 percent), IP.[Retail].[StoreDim] d #(lf)  where s.LocationID = d.[LocationID]#(lf) and MonthID+200>=concat(year(d.opendate ),RIGHT('0'+cast(month(d.opendate ) as varchar(2)), 2) )"]),
    #"Renamed Columns" = Table.RenameColumns(Source, {{"MonthID", "MonthID"}, {"ItemID", "ItemID"}, {"LocationID", "LocationID"}, {"Sum_GrossMarginAmount", "Sum_GrossMarginAmount"}, {"Sum_Regular_Sales_Dollars", "Sum_Regular_Sales_Dollars"}, {"Sum_Markdown_Sales_Dollars", "Sum_Markdown_Sales_Dollars"}, {"ScenarioID", "ScenarioID"}, {"Sum_Regular_Sales_Units", "Sum_Regular_Sales_Units"}, {"Sum_Markdown_Sales_Units", "Sum_Markdown_Sales_Units"}}),
    #"Changed Type" = Table.TransformColumnTypes(#"Renamed Columns", {{"MonthID", Int64.Type}, {"ItemID", Int64.Type}, {"LocationID", Int64.Type}, {"Sum_GrossMarginAmount", type number}, {"Sum_Regular_Sales_Dollars", type number}, {"Sum_Markdown_Sales_Dollars", type number}, {"ScenarioID", Int64.Type}, {"Sum_Regular_Sales_Units", type number}, {"Sum_Markdown_Sales_Units", type number}})
in
    #"Changed Type"
```

### Item / Loaded table
- **Loads to table:** Item
- **Storage mode:** import
- **Sources:** SQL Server / Azure SQL: .
- **Steps:** 4
- **Transformations:** Type change
**Applied steps:**
```
Source  →  Sql.Database
Renamed Columns  →  Table.RenameColumns
Changed Type  →  Table.TransformColumnTypes
Renamed Columns1  →  Table.RenameColumns
```
- **Database objects:** dbo.Item_Dimension
**Native SQL:**
```sql
SELECT [ItemID]
     -- ,[SupplierID]
      --,[Name]
      --,[Description]
      --,[BrandName]
      ,[ResponsibleBuyerLastName] +', ' + [ResponsibleBuyerFirstName] Buyer
      ,left([SegmentName], 4) [SegmentName]
     -- ,[SegmentID]
      ,left([FamilyName], 3) FamilyNane
    --  ,[FamilyID]
      ,[ClassName]
     -- ,[ClassID]
   --   ,[ItemCost]
     -- ,[OriginalItemCost]
  FROM [RetailBIDW].[dbo].[Item_Dimension]
```
**M code:**
```powerquery
let
    Source = Sql.Database(".", "RetailBIDW", [Query="SELECT [ItemID]#(lf)     -- ,[SupplierID]#(lf)      --,[Name]#(lf)      --,[Description]#(lf)      --,[BrandName]#(lf)      ,[ResponsibleBuyerLastName] +', ' + [ResponsibleBuyerFirstName] Buyer#(lf)      ,left([SegmentName], 4) [SegmentName]#(lf)     -- ,[SegmentID]#(lf)      ,left([FamilyName], 3) FamilyNane#(lf)    --  ,[FamilyID]#(lf)      ,[ClassName]#(lf)     -- ,[ClassID]#(lf)   --   ,[ItemCost]#(lf)     -- ,[OriginalItemCost]#(lf)  FROM [RetailBIDW].[dbo].[Item_Dimension]"]),
    #"Renamed Columns" = Table.RenameColumns(Source, {{"ItemID", "ItemID"}, {"SegmentName", "Segment"}, {"ClassName", "Category"}, {"Buyer", "Buyer"}, {"FamilyNane", "FamilyNane"}}),
    #"Changed Type" = Table.TransformColumnTypes(#"Renamed Columns", {{"ItemID", Int64.Type}, {"Segment", type text}, {"Category", type text}, {"Buyer", type text}, {"FamilyNane", type text}}),
    #"Renamed Columns1" = Table.RenameColumns(#"Changed Type",{{"FamilyNane", "Family"}})
in
    #"Renamed Columns1"
```

### Fiscal calendar / Loaded table
- **Loads to table:** Fiscal calendar
- **Storage mode:** import
- **Sources:** SQL Server / Azure SQL: .
- **Steps:** 3
- **Transformations:** Type change
**Applied steps:**
```
Source  →  Sql.Database
Renamed Columns  →  Table.RenameColumns
Changed Type  →  Table.TransformColumnTypes
```
- **Database objects:** Time_Dimension
**Native SQL:**
```sql
select distinct
concat(year(dateadd(year, 2, [BusinessDayDate] )),RIGHT('0'+cast(month(dateadd(year, 2, [BusinessDayDate] )) as varchar(2)), 2), RIGHT('0'+cast(day(dateadd(year, 2, [BusinessDayDate] )) as varchar(2)), 2) ) ReportingPeriodID, 
  month(dateadd(year, 2, [BusinessDayDate] )) Period, 
  left(DATENAME(month, dateadd(year, 2, [BusinessDayDate] )), 3) FiscalMonth, 
  year(dateadd(year, 2, [BusinessDayDate] ) ) FiscalYear, 
  dateadd(year, 2, [BusinessDayDate] ) [BusinessDayDate]
from [Time_Dimension]
```
**M code:**
```powerquery
let
    Source = Sql.Database(".", "RetailBIDW", [Query="select distinct#(lf)concat(year(dateadd(year, 2, [BusinessDayDate] )),RIGHT('0'+cast(month(dateadd(year, 2, [BusinessDayDate] )) as varchar(2)), 2), RIGHT('0'+cast(day(dateadd(year, 2, [BusinessDayDate] )) as varchar(2)), 2) ) ReportingPeriodID, #(lf)  month(dateadd(year, 2, [BusinessDayDate] )) Period, #(lf)  left(DATENAME(month, dateadd(year, 2, [BusinessDayDate] )), 3) FiscalMonth, #(lf)  year(dateadd(year, 2, [BusinessDayDate] ) ) FiscalYear, #(lf)  dateadd(year, 2, [BusinessDayDate] ) [BusinessDayDate]#(lf)from [Time_Dimension]"]),
    #"Renamed Columns" = Table.RenameColumns(Source, {{"ReportingPeriodID", "ReportingPeriodID"}, {"Period", "Period"}, {"FiscalYear", "FiscalYear"}, {"FiscalMonth", "FiscalMonth"}, {"BusinessDayDate", "Month"}}),
    #"Changed Type" = Table.TransformColumnTypes(#"Renamed Columns", {{"ReportingPeriodID", Int64.Type}, {"Period", Int64.Type}, {"FiscalYear", Int64.Type}, {"FiscalMonth", type text}, {"Month", type datetime}})
in
    #"Changed Type"
```

### District / Loaded table
- **Loads to table:** District
- **Storage mode:** import
- **Sources:** SQL Server / Azure SQL: .
- **Steps:** 3
- **Transformations:** Type change
**Applied steps:**
```
Source  →  Sql.Database
Renamed Columns  →  Table.RenameColumns
Changed Type  →  Table.TransformColumnTypes
```
- **Database objects:** dbo.District_Dimension
**Native SQL:**
```sql
SELECT [dbo].[District_Dimension].*   FROM [dbo].[District_Dimension]
```
**M code:**
```powerquery
let
    Source = Sql.Database(".", "RetailBIDW", [Query="SELECT [dbo].[District_Dimension].*   FROM [dbo].[District_Dimension]"]),
    #"Renamed Columns" = Table.RenameColumns(Source, {{"DistrictID", "DistrictID"}, {"DistrictName", "District"}, {"DM", "DM"}, {"DM_Pic_fl", "DM_Pic_fl"}, {"DM_Pic", "DM_Pic"}, {"BusinessUnitID", "BusinessUnitID"}, {"DMImage", "DMImage"}}),
    #"Changed Type" = Table.TransformColumnTypes(#"Renamed Columns", {{"DistrictID", Int64.Type}, {"District", type text}, {"DM", type text}, {"DM_Pic_fl", type text}, {"DM_Pic", type text}, {"BusinessUnitID", Int64.Type}, {"DMImage", type binary}})
in
    #"Changed Type"
```


## Source database objects (schema / table)

_Every database object (schema.table / view / procedure / Excel sheet) read by Power Query - from navigation steps in Transform Data and from the FROM/JOIN clauses of native SQL._

| Query | Loads to table | Connector | Server | Database | Schema | Object | Object type | Alias | Accessed via | Table hints |
|---|---|---|---|---|---|---|---|---|---|---|
| Store | Store | SQL Server / Azure SQL | . | ip | retail | StoreDim | Table/View |  | Native SQL - FROM (Main query) |  |
| Sales | Sales | SQL Server / Azure SQL | . | RetailBIDW | dbo | Monthly_sales | Table/View | s | Native SQL - FROM (Main query) |  |
| Sales | Sales | SQL Server / Azure SQL | . | IP | Retail | StoreDim | Table/View | d | Native SQL - FROM (comma join) (Main query) |  |
| Item | Item | SQL Server / Azure SQL | . | RetailBIDW | dbo | Item_Dimension | Table/View |  | Native SQL - FROM (Main query) |  |
| Fiscal calendar | Fiscal calendar | SQL Server / Azure SQL | . | RetailBIDW |  | Time_Dimension | Table/View |  | Native SQL - FROM (Main query) |  |
| District | District | SQL Server / Azure SQL | . | RetailBIDW | dbo | District_Dimension | Table/View |  | Native SQL - FROM (Main query) |  |

## SQL tables & attributes

_Every distinct table / view referenced in native SQL (across all queries). Expand a table to see each attribute (column) the SQL takes from it, how it is used (selected, join key, filter, group by, sort, calculation), the name it is returned as and the model column it lands in._

### ip.retail.StoreDim
- **Object type:** Table/View
- **Attributes:** 15
- **Used by queries:** Store, Sales
- **Aliases in SQL:** d
- **Connector:** SQL Server / Azure SQL
- **Server:** .

| Attribute | How it is used | Returned as | Lands in model column | Query | Where in SQL | Details |
|---|---|---|---|---|---|---|
| Chain | Selected via SELECT * (taken from model columns) |  | Store[Chain] | Store | Main query |  |
| City Name | Selected via SELECT * (taken from model columns) |  | Store[City Name] | Store | Main query |  |
| DistrictID | Selected via SELECT * (taken from model columns) |  | Store[DistrictID] | Store | Main query |  |
| DistrictName | Selected via SELECT * (taken from model columns) |  | Store[DistrictName] | Store | Main query |  |
| DM | Selected via SELECT * (taken from model columns) |  | Store[DM] | Store | Main query |  |
| DM_Pic | Selected via SELECT * (taken from model columns) |  | Store[DM_Pic] | Store | Main query |  |
| LocationID | Selected via SELECT * (taken from model columns), Filter (WHERE) |  | Store[LocationID] | Store, Sales | Main query | s.LocationID = d.[LocationID] |
| Name | Selected via SELECT * (taken from model columns) |  | Store[Name] | Store | Main query |  |
| opendate | Filter (WHERE) |  |  | Sales | Main query | MonthID+200>=concat(year(d.opendate ),RIGHT('0'+cast(month(d.opendate ) as varchar(2)), 2… |
| Opening date | Selected via SELECT * (taken from model columns) |  | Store[Opening date] | Store | Main query |  |
| Postal code | Selected via SELECT * (taken from model columns) |  | Store[Postal code] | Store | Main query |  |
| SellingAreaSize | Selected via SELECT * (taken from model columns) |  | Store[SellingAreaSize] | Store | Main query |  |
| Store name and number | Selected via SELECT * (taken from model columns) |  | Store[Store name and number] | Store | Main query |  |
| StoreNumber | Selected via SELECT * (taken from model columns) |  | Store[StoreNumber] | Store | Main query |  |
| Territory | Selected via SELECT * (taken from model columns) |  | Store[Territory] | Store | Main query |  |
| * | Selected (all columns *) |  |  | Store | Main query | SELECT * |

### RetailBIDW.Time_Dimension
- **Object type:** Table/View
- **Attributes:** 1
- **Used by queries:** Fiscal calendar
- **Connector:** SQL Server / Azure SQL
- **Server:** .

| Attribute | How it is used | Returned as | Lands in model column | Query | Where in SQL | Details |
|---|---|---|---|---|---|---|
| BusinessDayDate | Used in calculation, Feeds calculated output | ReportingPeriodID, Period, FiscalMonth, FiscalYear, BusinessDayDate | 'Fiscal calendar'[ReportingPeriodID], 'Fiscal calendar'[Period], 'Fiscal calendar'[FiscalMonth], 'Fiscal calendar'[FiscalYear] | Fiscal calendar | Main query | ReportingPeriodID = concat(year(dateadd(year, 2, [BusinessDayDate] )),RIGHT('0'+cast(month(dateadd(year, 2, […<br>Period = month(dateadd(year, 2, [BusinessDayDate] ))<br>FiscalMonth = left(DATENAME(month, dateadd(year, 2, [BusinessDayDate] )), 3)<br>FiscalYear = year(dateadd(year, 2, [BusinessDayDate] ) )<br>BusinessDayDate = dateadd(year, 2, [BusinessDayDate] ) |

### RetailBIDW.dbo.District_Dimension
- **Object type:** Table/View
- **Attributes:** 7
- **Used by queries:** District
- **Connector:** SQL Server / Azure SQL
- **Server:** .

| Attribute | How it is used | Returned as | Lands in model column | Query | Where in SQL | Details |
|---|---|---|---|---|---|---|
| BusinessUnitID | Selected via SELECT * (taken from model columns) |  | District[BusinessUnitID] | District | Main query |  |
| District | Selected via SELECT * (taken from model columns) |  | District[District] | District | Main query |  |
| DistrictID | Selected via SELECT * (taken from model columns) |  | District[DistrictID] | District | Main query |  |
| DM | Selected via SELECT * (taken from model columns) |  | District[DM] | District | Main query |  |
| DM_Pic | Selected via SELECT * (taken from model columns) |  | District[DM_Pic] | District | Main query |  |
| DM_Pic_fl | Selected via SELECT * (taken from model columns) |  | District[DM_Pic_fl] | District | Main query |  |
| DMImage | Selected via SELECT * (taken from model columns) |  | District[DMImage] | District | Main query |  |
| * | Selected (all columns *) |  |  | District | Main query | SELECT * |

### RetailBIDW.dbo.Item_Dimension
- **Object type:** Table/View
- **Attributes:** 6
- **Used by queries:** Item
- **Connector:** SQL Server / Azure SQL
- **Server:** .

| Attribute | How it is used | Returned as | Lands in model column | Query | Where in SQL | Details |
|---|---|---|---|---|---|---|
| ClassName | Selected, Returned to Power BI | ClassName |  | Item | Main query | as ClassName |
| FamilyName | Used in calculation, Feeds calculated output | FamilyNane |  | Item | Main query | FamilyNane = left([FamilyName], 3) |
| ItemID | Selected, Returned to Power BI | ItemID | Item[ItemID] | Item | Main query | as ItemID |
| ResponsibleBuyerFirstName | Used in calculation, Feeds calculated output | Buyer | Item[Buyer] | Item | Main query | Buyer = [ResponsibleBuyerLastName] +', ' + [ResponsibleBuyerFirstName] |
| ResponsibleBuyerLastName | Used in calculation, Feeds calculated output | Buyer | Item[Buyer] | Item | Main query | Buyer = [ResponsibleBuyerLastName] +', ' + [ResponsibleBuyerFirstName] |
| SegmentName | Used in calculation, Feeds calculated output | SegmentName |  | Item | Main query | SegmentName = left([SegmentName], 4) |

### RetailBIDW.dbo.Monthly_sales
- **Object type:** Table/View
- **Attributes:** 9
- **Used by queries:** Sales
- **Aliases in SQL:** s
- **Connector:** SQL Server / Azure SQL
- **Server:** .

| Attribute | How it is used | Returned as | Lands in model column | Query | Where in SQL | Details |
|---|---|---|---|---|---|---|
| ItemID | Selected, Returned to Power BI | ItemID | Sales[ItemID] | Sales | Main query | as ItemID |
| LocationID | Selected, Filter (WHERE), Returned to Power BI | LocationID | Sales[LocationID] | Sales | Main query | as LocationID<br>s.LocationID = d.[LocationID] |
| MonthID | Used in calculation, Filter (WHERE), Feeds calculated output | MonthID | Sales[MonthID] | Sales | Main query | MonthID = s.[MonthID]+200<br>MonthID+200>=concat(year(d.opendate ),RIGHT('0'+cast(month(d.opendate ) as varchar(2)), 2…  (table inferred) |
| ScenarioID | Selected, Returned to Power BI | ScenarioID | Sales[ScenarioID] | Sales | Main query | as ScenarioID |
| Sum_GrossMarginAmount | Selected, Returned to Power BI | Sum_GrossMarginAmount | Sales[Sum_GrossMarginAmount] | Sales | Main query | as Sum_GrossMarginAmount |
| Sum_Markdown_Sales_Dollars | Selected, Returned to Power BI | Sum_Markdown_Sales_Dollars | Sales[Sum_Markdown_Sales_Dollars] | Sales | Main query | as Sum_Markdown_Sales_Dollars |
| Sum_Markdown_Sales_Units | Selected, Returned to Power BI | Sum_Markdown_Sales_Units | Sales[Sum_Markdown_Sales_Units] | Sales | Main query | as Sum_Markdown_Sales_Units |
| Sum_Regular_Sales_Dollars | Selected, Returned to Power BI | Sum_Regular_Sales_Dollars | Sales[Sum_Regular_Sales_Dollars] | Sales | Main query | as Sum_Regular_Sales_Dollars |
| Sum_Regular_Sales_Units | Selected, Returned to Power BI | Sum_Regular_Sales_Units | Sales[Sum_Regular_Sales_Units] | Sales | Main query | as Sum_Regular_Sales_Units |


## Native SQL queries

_Each SQL statement written inside Transform Data (Sql.Database [Query=], Value.NativeQuery, ODBC/OLE DB), decomposed into tables, joins, filters, grouping, columns and logic, with a complexity rating and review notes._

### Store / Store
- **Connector:** SQL Server / Azure SQL
- **Server:** .
- **Database:** RetailBIDW
- **Passed via:** Sql.Database [Query=...]
- **Statement(s):** SELECT
- **Complexity:** ★☆☆☆☆ Very Low
- **Score:** 1.1
- **Logic summary:** Returns 1 column(s) from ip.retail.StoreDim.
- **Tables / views:** ip.retail.StoreDim
- **Joins:** 0
- **Subqueries:** 0
- **Output columns:** 1
- **CASE expressions:** 0
- **Window functions:** 0
- **Issues:** [Low] SELECT * - pulls every column; list only the columns the model needs (smaller model, stable schema)
**SQL (formatted):**
```sql
select *
FROM ip.retail.StoreDim
```

### Sales / Sales
- **Connector:** SQL Server / Azure SQL
- **Server:** .
- **Database:** RetailBIDW
- **Passed via:** Sql.Database [Query=...]
- **Statement(s):** SELECT
- **Complexity:** ★★☆☆☆ Low
- **Score:** 3.1
- **Logic summary:** Returns 9 column(s) from dbo.Monthly_sales (s); Comma join (implicit - condition in WHERE) IP.Retail.StoreDim AS d; filtered where s.LocationID = d.[LocationID] AND MonthID+200>=concat(year(d.opendate ),RIGHT('0'+cast(month(….
- **Tables / views:** dbo.Monthly_sales, IP.Retail.StoreDim
- **Joins:** 1
- **Subqueries:** 0
- **Output columns:** 9
**Filters (WHERE / HAVING):**
```
[Main query] WHERE: s.LocationID = d.[LocationID]
[Main query] WHERE: MonthID+200>=concat(year(d.opendate ),RIGHT('0'+cast(month(d.opendate ) as varchar(2)), 2) )
```
- **CASE expressions:** 0
- **Window functions:** 0
- **Functions used:** CONCAT, YEAR, CAST, MONTH, VARCHAR
**Issues:**
```
[Low] Old-style comma joins - join conditions live in WHERE; rewrite with explicit JOIN ... ON
[Low] Function wrapped around a column in WHERE (MonthID+200>=concat(year(d.opendate ),RIGHT('0'+cast(month(d.opendate…) - prevents index use
```
**SQL (formatted):**
```sql
SELECT s.[MonthID]+200 MonthID
      ,s.[ItemID]
      ,s.[LocationID]
      ,s.[Sum_GrossMarginAmount]
      ,s.[Sum_Regular_Sales_Dollars]
      ,s.[Sum_Markdown_Sales_Dollars]
      ,s.[Sum_Regular_Sales_Units]
      ,s.[Sum_Markdown_Sales_Units]
      ,s.[ScenarioID]
  FROM [dbo].[Monthly_sales] s tablesample (10 percent), IP.[Retail].[StoreDim] d 
  where s.LocationID = d.[LocationID]
 and MonthID+200>=concat(year(d.opendate ),RIGHT('0'+cast(month(d.opendate ) as varchar(2)), 2) )
```

### Item / Item
- **Connector:** SQL Server / Azure SQL
- **Server:** .
- **Database:** RetailBIDW
- **Passed via:** Sql.Database [Query=...]
- **Statement(s):** SELECT
- **Complexity:** ★☆☆☆☆ Very Low
- **Score:** 1.8
- **Logic summary:** Returns 5 column(s) from RetailBIDW.dbo.Item_Dimension.
- **Tables / views:** RetailBIDW.dbo.Item_Dimension
- **Joins:** 0
- **Subqueries:** 0
- **Output columns:** 5
- **CASE expressions:** 0
- **Window functions:** 0
**SQL (formatted):**
```sql
SELECT [ItemID]
     -- ,[SupplierID]
      --,[Name]
      --,[Description]
      --,[BrandName]
      ,[ResponsibleBuyerLastName] +', ' + [ResponsibleBuyerFirstName] Buyer
      ,left([SegmentName], 4) [SegmentName]
     -- ,[SegmentID]
      ,left([FamilyName], 3) FamilyNane
    --  ,[FamilyID]
      ,[ClassName]
     -- ,[ClassID]
   --   ,[ItemCost]
     -- ,[OriginalItemCost]
  FROM [RetailBIDW].[dbo].[Item_Dimension]
```

### Fiscal calendar / Fiscal calendar
- **Connector:** SQL Server / Azure SQL
- **Server:** .
- **Database:** RetailBIDW
- **Passed via:** Sql.Database [Query=...]
- **Statement(s):** SELECT
- **Complexity:** ★☆☆☆☆ Very Low
- **Score:** 2.2
- **Logic summary:** Returns 5 column(s) from Time_Dimension.
- **Tables / views:** Time_Dimension
- **Joins:** 0
- **Subqueries:** 0
- **Output columns:** 5
- **CASE expressions:** 0
- **Window functions:** 0
- **Functions used:** DATEADD x7, YEAR x2, CAST x2, MONTH x2, VARCHAR x2, CONCAT, DAY, DATENAME
- **Issues:** [Low] SELECT DISTINCT on the outer query - often hides duplicate rows created by a join; check join keys
**SQL (formatted):**
```sql
select distinct
concat(year(dateadd(year, 2, [BusinessDayDate] )),RIGHT('0'+cast(month(dateadd(year, 2, [BusinessDayDate] )) as varchar(2)), 2), RIGHT('0'+cast(day(dateadd(year, 2, [BusinessDayDate] )) as varchar(2)), 2) ) ReportingPeriodID, 
  month(dateadd(year, 2, [BusinessDayDate] )) Period, 
  left(DATENAME(month, dateadd(year, 2, [BusinessDayDate] )), 3) FiscalMonth, 
  year(dateadd(year, 2, [BusinessDayDate] ) ) FiscalYear, 
  dateadd(year, 2, [BusinessDayDate] ) [BusinessDayDate]
from [Time_Dimension]
```

### District / District
- **Connector:** SQL Server / Azure SQL
- **Server:** .
- **Database:** RetailBIDW
- **Passed via:** Sql.Database [Query=...]
- **Statement(s):** SELECT
- **Complexity:** ★☆☆☆☆ Very Low
- **Score:** 1.1
- **Logic summary:** Returns 1 column(s) from dbo.District_Dimension.
- **Tables / views:** dbo.District_Dimension
- **Joins:** 0
- **Subqueries:** 0
- **Output columns:** 1
- **CASE expressions:** 0
- **Window functions:** 0
- **Issues:** [Low] SELECT * - pulls every column; list only the columns the model needs (smaller model, stable schema)
**SQL (formatted):**
```sql
SELECT [dbo].[District_Dimension].*
FROM [dbo].[District_Dimension]
```


## Native SQL - output columns & lineage

_Every column returned by native SQL: its expression, logic type and the base table columns it comes from (resolved through CTEs and derived tables)._

| Query | Output column | Logic type | SQL expression | Direct source | Base table column(s) |
|---|---|---|---|---|---|
| Store | (unnamed) | All columns (*) | * |  |  |
| Sales | MonthID | Calculated | s.[MonthID]+200 | dbo.Monthly_sales.MonthID | dbo.Monthly_sales.MonthID |
| Sales | ItemID | Direct column | s.[ItemID] | dbo.Monthly_sales.ItemID | dbo.Monthly_sales.ItemID |
| Sales | LocationID | Direct column | s.[LocationID] | dbo.Monthly_sales.LocationID | dbo.Monthly_sales.LocationID |
| Sales | Sum_GrossMarginAmount | Direct column | s.[Sum_GrossMarginAmount] | dbo.Monthly_sales.Sum_GrossMarginAmount | dbo.Monthly_sales.Sum_GrossMarginAmount |
| Sales | Sum_Regular_Sales_Dollars | Direct column | s.[Sum_Regular_Sales_Dollars] | dbo.Monthly_sales.Sum_Regular_Sales_Dollars | dbo.Monthly_sales.Sum_Regular_Sales_Dollars |
| Sales | Sum_Markdown_Sales_Dollars | Direct column | s.[Sum_Markdown_Sales_Dollars] | dbo.Monthly_sales.Sum_Markdown_Sales_Dollars | dbo.Monthly_sales.Sum_Markdown_Sales_Dollars |
| Sales | Sum_Regular_Sales_Units | Direct column | s.[Sum_Regular_Sales_Units] | dbo.Monthly_sales.Sum_Regular_Sales_Units | dbo.Monthly_sales.Sum_Regular_Sales_Units |
| Sales | Sum_Markdown_Sales_Units | Direct column | s.[Sum_Markdown_Sales_Units] | dbo.Monthly_sales.Sum_Markdown_Sales_Units | dbo.Monthly_sales.Sum_Markdown_Sales_Units |
| Sales | ScenarioID | Direct column | s.[ScenarioID] | dbo.Monthly_sales.ScenarioID | dbo.Monthly_sales.ScenarioID |
| Item | ItemID | Direct column | [ItemID] | RetailBIDW.dbo.Item_Dimension.ItemID | RetailBIDW.dbo.Item_Dimension.ItemID |
| Item | Buyer | Calculated | [ResponsibleBuyerLastName] +', ' + [ResponsibleBuyerFirstName] | RetailBIDW.dbo.Item_Dimension.ResponsibleBuyerLastName, RetailBIDW.dbo.Item_Dimension.ResponsibleBuyerFirstName | RetailBIDW.dbo.Item_Dimension.ResponsibleBuyerLastName, RetailBIDW.dbo.Item_Dimension.ResponsibleBuyerFirstName |
| Item | SegmentName | Calculated | left([SegmentName], 4) | RetailBIDW.dbo.Item_Dimension.SegmentName | RetailBIDW.dbo.Item_Dimension.SegmentName |
| Item | FamilyNane | Calculated | left([FamilyName], 3) | RetailBIDW.dbo.Item_Dimension.FamilyName | RetailBIDW.dbo.Item_Dimension.FamilyName |
| Item | ClassName | Direct column | [ClassName] | RetailBIDW.dbo.Item_Dimension.ClassName | RetailBIDW.dbo.Item_Dimension.ClassName |
| Fiscal calendar | ReportingPeriodID | Calculated | concat(year(dateadd(year, 2, [BusinessDayDate] )),RIGHT('0'+cast(month(dateadd(year, 2, [BusinessDayDate] )) as varchar(2)), 2), RIGHT('0'+cast(day(dateadd(year, 2, [BusinessDayDate] )) as varchar(2)), 2) ) | Time_Dimension.BusinessDayDate | Time_Dimension.BusinessDayDate |
| Fiscal calendar | Period | Calculated | month(dateadd(year, 2, [BusinessDayDate] )) | Time_Dimension.BusinessDayDate | Time_Dimension.BusinessDayDate |
| Fiscal calendar | FiscalMonth | Calculated | left(DATENAME(month, dateadd(year, 2, [BusinessDayDate] )), 3) | Time_Dimension.BusinessDayDate | Time_Dimension.BusinessDayDate |
| Fiscal calendar | FiscalYear | Calculated | year(dateadd(year, 2, [BusinessDayDate] ) ) | Time_Dimension.BusinessDayDate | Time_Dimension.BusinessDayDate |
| Fiscal calendar | BusinessDayDate | Calculated | dateadd(year, 2, [BusinessDayDate] ) | Time_Dimension.BusinessDayDate | Time_Dimension.BusinessDayDate |
| District | (unnamed) | All columns (*) | [dbo].[District_Dimension].* | dbo.District_Dimension | dbo.District_Dimension |

## Tables

_Tables with their role in the star schema, storage mode and upstream source._

### Store / Dimension (snowflaked)
- **Storage mode:** import
- **Partition type:** m
- **Columns:** 19
- **Calculated columns:** 5
- **Measures:** 6
- **Hierarchies:** 0
- **Source(s):** SQL Server / Azure SQL: .
- **Source objects:** retail.StoreDim
- **Description:** Use to filter or group visuals by store, chain, store format, district manager, or when the store opened.
- **Data size (KB):** 4.1

### Sales / Fact
- **Storage mode:** import
- **Partition type:** m
- **Columns:** 10
- **Calculated columns:** 1
- **Measures:** 26
- **Hierarchies:** 0
- **Hidden:** Yes
- **Source(s):** SQL Server / Azure SQL: .
- **Source objects:** dbo.Monthly_sales, Retail.StoreDim
- **Description:** Measure group. All sales measures live here (revenue, units, gross margin, YoY comparisons). Pick measures from this table — do not use raw columns directly.
- **Data size (KB):** 5351.1

### Item / Dimension
- **Storage mode:** import
- **Partition type:** m
- **Columns:** 6
- **Calculated columns:** 1
- **Measures:** 0
- **Hierarchies:** 0
- **Source(s):** SQL Server / Azure SQL: .
- **Source objects:** dbo.Item_Dimension
- **Description:** Use to filter or group visuals by product segment, category, merchandising family, or buyer.
- **Data size (KB):** 1092.8

### Fiscal calendar / Dimension
- **Storage mode:** import
- **Partition type:** m
- **Columns:** 5
- **Calculated columns:** 0
- **Measures:** 0
- **Hierarchies:** 0
- **Hidden:** Yes
- **Source(s):** SQL Server / Azure SQL: .
- **Source objects:** Time_Dimension
- **Description:** Legacy fiscal calendar. Do not use for new visuals — use the Date table (with Fiscal Hierarchy) instead.
- **Data size (KB):** 3.4

### District / Dimension
- **Storage mode:** import
- **Partition type:** m
- **Columns:** 7
- **Calculated columns:** 0
- **Measures:** 0
- **Hierarchies:** 0
- **Source(s):** SQL Server / Azure SQL: .
- **Source objects:** dbo.District_Dimension
- **Description:** Use to filter or group visuals by sales district or district manager. Prefer District[DM] over Store[DM] for district-level views.
- **Data size (KB):** 1

### ClusterMappingTable 2 / Disconnected
- **Storage mode:** import
- **Partition type:** calculated
- **Columns:** 2
- **Calculated columns:** 0
- **Measures:** 0
- **Hierarchies:** 0
- **Hidden:** Yes
**Calculated table DAX:**
```dax
VAR __DS0FilterTable = 
  FILTER(KEEPFILTERS(VALUES('Store'[Store type])), 'Store'[Store type] = "New Store")

VAR __DS0FilterTable2 = 
  TREATAS({"37919"}, 'Store'[Postal code])

VAR __DS0BodyPreTransform = 
  SUMMARIZECOLUMNS(
    'Item'[Category],
    __DS0FilterTable,
    __DS0FilterTable2,
    "Total_Sales_Variance__", 'Sales'[Total Sales Variance %],
    "Avg___Unit_TY", 'Sales'[Avg $/Unit TY],
    "This_Year_Sales", 'Sales'[This Year Sales]
  )

VAR __DataTransformT0 = 
  KMeansClustering(
    SELECTCOLUMNS(
      __DS0BodyPreTransform,
      "Category", 'Item'[Category],
      "Total_Sales_Variance__", [Total_Sales_Variance__],
      "Avg___Unit_TY", [Avg___Unit_TY],
      "This_Year_Sales", [This_Year_Sales]
    ),
    {("[Category]", "Item"),
      ("[Total_Sales_Variance__]", "Attribute"),
      ("[Avg___Unit_TY]", "Attribute"),
      ("[This_Year_Sales]", "Attribute")},
    {("[Category]", BLANK()),
      ("ClusterId", "ClusterId")},
    -1
  )

RETURN __DataTransformT0
```
- **Data size (KB):** 0.3

### Date / Dimension
- **Storage mode:** import
- **Partition type:** calculated
- **Columns:** 20
- **Calculated columns:** 0
- **Measures:** 0
- **Hierarchies:** 2
- **Description:** Use for all time-based analysis. Drag Calendar Hierarchy or Fiscal Hierarchy onto a visual axis, or use individual columns like Year, Month, or Fiscal Quarter. Slice with the Date column for date ranges.
**Calculated table DAX:**
```dax
ADDCOLUMNS(
    CALENDAR(DATE(2012,1,1), DATE(2015,12,31)),
    "DateKey", YEAR([Date])*10000 + MONTH([Date])*100 + DAY([Date]),
    "Year", YEAR([Date]),
    "Quarter Number", QUARTER([Date]),
    "Quarter", "Q" & QUARTER([Date]),
    "Year Quarter", YEAR([Date]) & "-Q" & QUARTER([Date]),
    "Month Number", MONTH([Date]),
    "Month", FORMAT([Date], "mmm"),
    "Year Month", FORMAT([Date], "yyyy-mmm"),
    "Year Month Number", YEAR([Date])*100 + MONTH([Date]),
    "Day of Week Number", WEEKDAY([Date], 2),
    "Day of Week", FORMAT([Date], "dddd"),
    "Fiscal Year", YEAR([Date]),
    "Fiscal Quarter Number", QUARTER([Date]),
    "Fiscal Quarter", "FQ" & QUARTER([Date]),
    "Fiscal Year Quarter", YEAR([Date]) & "-FQ" & QUARTER([Date]),
    "Fiscal Month Number", MONTH([Date]),
    "Fiscal Month", FORMAT([Date], "mmm"),
    "Fiscal Year Month", YEAR([Date]) & "-" & FORMAT([Date], "mmm"),
    "Fiscal Year Month Number", YEAR([Date])*100 + MONTH([Date])
)
```
- **Data size (KB):** 15.9


## Columns

_All columns incl. calculated columns and their DAX._

### Store / LocationID
- **Type:** Data
- **Data type:** int64
- **Source column:** LocationID
- **Hidden:** Yes
- **Summarize by:** none
- **Used in visuals/filters:** 0
- **Cardinality:** 104
- **Size (KB):** 0.2

### Store / City Name
- **Type:** Data
- **Data type:** string
- **Source column:** City Name
- **Hidden:** Yes
- **Summarize by:** none
- **Data category:** City
- **Used in visuals/filters:** 0
- **Cardinality:** 97
- **Size (KB):** 0.2

### Store / Territory
- **Type:** Data
- **Data type:** string
- **Source column:** Territory
- **Summarize by:** none
- **Data category:** StateOrProvince
- **Display folder:** Location
- **Used in visuals/filters:** 0
- **Description:** Slice or group visuals by state/territory of the store.
- **Cardinality:** 11
- **Size (KB):** 0.2

### Store / Postal code
- **Type:** Data
- **Data type:** string
- **Source column:** Postal code
- **Summarize by:** none
- **Data category:** PostalCode
- **Display folder:** Location
- **Used in visuals/filters:** 3
- **Description:** Slice or group visuals by store postal/ZIP code, or use for map visuals.
- **Cardinality:** 103
- **Size (KB):** 0.2

### Store / Opening date
- **Type:** Data
- **Data type:** dateTime
- **Source column:** Opening date
- **Format:** dd-mmm-yyyy
- **Summarize by:** none
- **Display folder:** Opening
- **Used in visuals/filters:** 0
- **Description:** Date each store opened. Filter by open-date range to isolate new vs. established stores, or plot on a timeline.
- **Cardinality:** 69
- **Size (KB):** 0.3

### Store / SellingAreaSize
- **Type:** Data
- **Data type:** int64
- **Source column:** SellingAreaSize
- **Hidden:** Yes
- **Summarize by:** sum
- **Display folder:** Store Info
- **Used in visuals/filters:** 0
- **Description:** Store selling area in square feet. Sum or average on cards; use as scatter/bubble size for area-vs-sales analysis.
- **Cardinality:** 9
- **Size (KB):** 0.2

### Store / DistrictName
- **Type:** Data
- **Data type:** string
- **Source column:** DistrictName
- **Hidden:** Yes
- **Summarize by:** none
- **Used in visuals/filters:** 0
- **Cardinality:** 9
- **Size (KB):** 0.2

### Store / Name
- **Type:** Data
- **Data type:** string
- **Source column:** Name
- **Summarize by:** none
- **Display folder:** Store Info
- **Used in visuals/filters:** 5
- **Description:** Store name. Use in table/matrix rows or bar-chart axes for per-store analysis.
- **Cardinality:** 100
- **Size (KB):** 0.2

### Store / Store name and number
- **Type:** Data
- **Data type:** string
- **Source column:** Store name and number
- **Summarize by:** none
- **Display folder:** Store Info
- **Used in visuals/filters:** 0
- **Description:** Store number combined with store name. Use in table/matrix rows when you want both the ID and name in one label.
- **Cardinality:** 104
- **Size (KB):** 0.2

### Store / StoreNumber
- **Type:** Data
- **Data type:** int64
- **Source column:** StoreNumber
- **Hidden:** Yes
- **Format:** 0
- **Summarize by:** none
- **Used in visuals/filters:** 0
- **Description:** Unique store number identifier.
- **Cardinality:** 104
- **Size (KB):** 0.3

### Store / City
- **Type:** Calculated (DAX)
- **Data type:** automatic
- **Summarize by:** none
- **Data category:** City
- **Display folder:** Location
- **Used in visuals/filters:** 1
- **Description:** City where the store is located. Use on slicers, map visuals, or as a group-by column.
**DAX expression:**
```dax
[City Name] & ", "&[Territory]
```
- **Cardinality:** 99
- **Size (KB):** 0.2

### Store / Chain
- **Type:** Data
- **Data type:** string
- **Source column:** Chain
- **Summarize by:** none
- **Display folder:** Store Info
- **Used in visuals/filters:** 4
- **Description:** Retail chain the store belongs to. Use on axes or slicers to compare chains.
- **Cardinality:** 2
- **Size (KB):** 0.1

### Store / DM
- **Type:** Data
- **Data type:** string
- **Source column:** DM
- **Hidden:** Yes
- **Summarize by:** none
- **Display folder:** Management
- **Used in visuals/filters:** 0
- **Description:** District manager assigned to the store. For district-level rollups prefer District[DM] instead.
- **Cardinality:** 9
- **Size (KB):** 0.2

### Store / DM_Pic
- **Type:** Data
- **Data type:** string
- **Source column:** DM_Pic
- **Hidden:** Yes
- **Summarize by:** none
- **Data category:** ImageUrl
- **Used in visuals/filters:** 0
- **Description:** Photo of the district manager (DM).
- **Cardinality:** 9
- **Size (KB):** 0.2

### Store / DistrictID
- **Type:** Data
- **Data type:** int64
- **Source column:** DistrictID
- **Hidden:** Yes
- **Summarize by:** none
- **Used in visuals/filters:** 0
- **Cardinality:** 9
- **Size (KB):** 0.2

### Store / Opening year
- **Type:** Calculated (DAX)
- **Data type:** automatic
- **Format:** 0
- **Summarize by:** none
- **Display folder:** Opening
- **Used in visuals/filters:** 0
- **Description:** Year the store opened. Use as a slicer or axis to view stores by opening cohort.
**DAX expression:**
```dax
YEAR([Opening date])
```
- **Cardinality:** 10
- **Size (KB):** 0.2

### Store / Store type
- **Type:** Calculated (DAX)
- **Data type:** automatic
- **Summarize by:** none
- **Display folder:** Store Info
- **Used in visuals/filters:** 8
- **Description:** Store format (Flagship, Standard, Outlet, etc.). Use on axes, slicers, or as a legend to compare formats.
**DAX expression:**
```dax
IF([Opening year]=2014, "New Store", "Same Store")
```
- **Cardinality:** 2
- **Size (KB):** 0.2

### Store / Open Month No
- **Type:** Calculated (DAX)
- **Data type:** automatic
- **Hidden:** Yes
- **Format:** 0
- **Summarize by:** none
- **Display folder:** Opening
- **Used in visuals/filters:** 0
- **Description:** Numeric month the store opened (used to sort Open Month).
**DAX expression:**
```dax
MONTH([Opening date])
```
- **Cardinality:** 12
- **Size (KB):** 0.2

### Store / Opening month
- **Type:** Calculated (DAX)
- **Data type:** automatic
- **Sort by:** Open Month No
- **Summarize by:** none
- **Display folder:** Opening
- **Used in visuals/filters:** 1
- **Description:** Calendar month each store opened. Use on axes or slicers — already sorts chronologically.
**DAX expression:**
```dax
FORMAT([Opening date], "MMM")
```
- **Cardinality:** 12
- **Size (KB):** 0.2

### Sales / MonthID
- **Type:** Data
- **Data type:** int64
- **Source column:** MonthID
- **Hidden:** Yes
- **Summarize by:** count
- **Used in visuals/filters:** 0
- **Cardinality:** 8
- **Size (KB):** 267

### Sales / ItemID
- **Type:** Data
- **Data type:** int64
- **Source column:** ItemID
- **Hidden:** Yes
- **Summarize by:** none
- **Used in visuals/filters:** 0
- **Cardinality:** 105916
- **Size (KB):** 2404.8

### Sales / LocationID
- **Type:** Data
- **Data type:** int64
- **Source column:** LocationID
- **Hidden:** Yes
- **Summarize by:** none
- **Used in visuals/filters:** 0
- **Cardinality:** 100
- **Size (KB):** 801.7

### Sales / Sum_GrossMarginAmount
- **Type:** Data
- **Data type:** double
- **Source column:** Sum_GrossMarginAmount
- **Hidden:** Yes
- **Summarize by:** sum
- **Used in visuals/filters:** 0
- **Cardinality:** 25443
- **Size (KB):** 991.1

### Sales / Sum_Regular_Sales_Dollars
- **Type:** Data
- **Data type:** double
- **Source column:** Sum_Regular_Sales_Dollars
- **Hidden:** Yes
- **Summarize by:** sum
- **Used in visuals/filters:** 0
- **Cardinality:** 22961
- **Size (KB):** 413.8

### Sales / Sum_Markdown_Sales_Dollars
- **Type:** Data
- **Data type:** double
- **Source column:** Sum_Markdown_Sales_Dollars
- **Hidden:** Yes
- **Summarize by:** sum
- **Used in visuals/filters:** 0
- **Cardinality:** 541
- **Size (KB):** 50.3

### Sales / ScenarioID
- **Type:** Data
- **Data type:** int64
- **Source column:** ScenarioID
- **Hidden:** Yes
- **Summarize by:** count
- **Used in visuals/filters:** 0
- **Cardinality:** 2
- **Size (KB):** 77.9

### Sales / ReportingPeriodID
- **Type:** Calculated (DAX)
- **Data type:** automatic
- **Hidden:** Yes
- **Summarize by:** none
- **Used in visuals/filters:** 0
**DAX expression:**
```dax
[MonthID]&"01"
```
- **Cardinality:** 8
- **Size (KB):** 267

### Sales / Sum_Regular_Sales_Units
- **Type:** Data
- **Data type:** double
- **Source column:** Sum_Regular_Sales_Units
- **Hidden:** Yes
- **Summarize by:** sum
- **Used in visuals/filters:** 0
- **Cardinality:** 763
- **Size (KB):** 71.8

### Sales / Sum_Markdown_Sales_Units
- **Type:** Data
- **Data type:** double
- **Source column:** Sum_Markdown_Sales_Units
- **Hidden:** Yes
- **Summarize by:** sum
- **Used in visuals/filters:** 0
- **Cardinality:** 169
- **Size (KB):** 5.6

### Item / ItemID
- **Type:** Data
- **Data type:** int64
- **Source column:** ItemID
- **Hidden:** Yes
- **Summarize by:** none
- **Used in visuals/filters:** 0
- **Cardinality:** 364184
- **Size (KB):** 948.5

### Item / Segment
- **Type:** Data
- **Data type:** string
- **Source column:** Segment
- **Summarize by:** none
- **Used in visuals/filters:** 0
- **Description:** Top-level product grouping. Use on visual axes and slicers for portfolio-level views.
- **Cardinality:** 1415
- **Size (KB):** 105.5

### Item / Category
- **Type:** Data
- **Data type:** string
- **Source column:** Category
- **Summarize by:** none
- **Used in visuals/filters:** 1
- **Description:** Product category within a segment. Use on axes, slicers, or as a legend.
- **Cardinality:** 16
- **Size (KB):** 1.7

### Item / Buyer
- **Type:** Data
- **Data type:** string
- **Source column:** Buyer
- **Summarize by:** none
- **Used in visuals/filters:** 1
- **Description:** Product buyer. Use as a slicer or grouping to compare buyer performance.
- **Cardinality:** 78
- **Size (KB):** 19.1

### Item / Family
- **Type:** Data
- **Data type:** string
- **Source column:** Family
- **Summarize by:** none
- **Used in visuals/filters:** 0
- **Description:** Merchandising family (mid-level product grouping). Use on axes or slicers.
- **Cardinality:** 204
- **Size (KB):** 16.4

### Item / Category (clusters) 2
- **Type:** Calculated (DAX)
- **Data type:** automatic
- **Summarize by:** none
- **Used in visuals/filters:** 0
- **Description:** AI-generated cluster grouping of Category. Use on slicers or legends to segment products into similar clusters.
**DAX expression:**
```dax
VAR __ClusterValue = 
  LOOKUPVALUE(
    'ClusterMappingTable 2'[ClusterId],
    'ClusterMappingTable 2'[Category],
    'Item'[Category]
  )

RETURN
  SWITCH(
    __ClusterValue,
    BLANK(),
    BLANK(),
    CONCATENATE("Cluster", __ClusterValue)
  )
```
- **Cardinality:** 7
- **Size (KB):** 1.5

### Fiscal calendar / ReportingPeriodID
- **Type:** Data
- **Data type:** int64
- **Source column:** ReportingPeriodID
- **Hidden:** Yes
- **Summarize by:** none
- **Used in visuals/filters:** 0
- **Cardinality:** 734
- **Size (KB):** 1.1

### Fiscal calendar / Period
- **Type:** Data
- **Data type:** int64
- **Source column:** Period
- **Hidden:** Yes
- **Format:** 0
- **Summarize by:** none
- **Used in visuals/filters:** 0
- **Description:** Fiscal reporting period.
- **Cardinality:** 12
- **Size (KB):** 0.5

### Fiscal calendar / FiscalYear
- **Type:** Data
- **Data type:** int64
- **Source column:** FiscalYear
- **Hidden:** Yes
- **Format:** 0
- **Summarize by:** none
- **Data category:** Year
- **Used in visuals/filters:** 0
- **Description:** Fiscal year.
- **Cardinality:** 3
- **Size (KB):** 0.1

### Fiscal calendar / FiscalMonth
- **Type:** Data
- **Data type:** string
- **Source column:** FiscalMonth
- **Hidden:** Yes
- **Sort by:** Period
- **Summarize by:** none
- **Data category:** Month
- **Used in visuals/filters:** 1
- **Description:** Fiscal month name.
- **Cardinality:** 12
- **Size (KB):** 0.5

### Fiscal calendar / Month
- **Type:** Data
- **Data type:** dateTime
- **Source column:** Month
- **Hidden:** Yes
- **Format:** mmm-yyyy
- **Summarize by:** none
- **Used in visuals/filters:** 0
- **Description:** First day of the fiscal month (month grain).
- **Cardinality:** 734
- **Size (KB):** 1.1

### District / DistrictID
- **Type:** Data
- **Data type:** int64
- **Source column:** DistrictID
- **Hidden:** Yes
- **Summarize by:** none
- **Used in visuals/filters:** 0
- **Cardinality:** 9
- **Size (KB):** 0.1

### District / District
- **Type:** Data
- **Data type:** string
- **Source column:** District
- **Summarize by:** none
- **Used in visuals/filters:** 5
- **Description:** Sales district. Use on axes, slicers, or map visuals for district-level rollups.
- **Cardinality:** 9
- **Size (KB):** 0.1

### District / DM
- **Type:** Data
- **Data type:** string
- **Source column:** DM
- **Summarize by:** none
- **Used in visuals/filters:** 2
- **Description:** District manager responsible for the district. Prefer this over Store[DM] when analyzing at district level.
- **Cardinality:** 9
- **Size (KB):** 0.1

### District / DM_Pic_fl
- **Type:** Data
- **Data type:** string
- **Source column:** DM_Pic_fl
- **Hidden:** Yes
- **Summarize by:** none
- **Data category:** ImageUrl
- **Used in visuals/filters:** 0
- **Description:** Photo of the district manager (DM), floating image variant.
- **Cardinality:** 9
- **Size (KB):** 0.1

### District / DM_Pic
- **Type:** Data
- **Data type:** string
- **Source column:** DM_Pic
- **Hidden:** Yes
- **Summarize by:** none
- **Data category:** ImageUrl
- **Used in visuals/filters:** 0
- **Description:** Photo of the district manager (DM).
- **Cardinality:** 9
- **Size (KB):** 0.1

### District / BusinessUnitID
- **Type:** Data
- **Data type:** int64
- **Source column:** BusinessUnitID
- **Hidden:** Yes
- **Summarize by:** none
- **Used in visuals/filters:** 0
- **Cardinality:** 2
- **Size (KB):** 0.1

### District / DMImage
- **Type:** Data
- **Data type:** binary
- **Source column:** DMImage
- **Hidden:** Yes
- **Summarize by:** none
- **Data category:** Image
- **Used in visuals/filters:** 0
- **Description:** Photo of the district manager (DM), stored as an image.
- **Cardinality:** 9
- **Size (KB):** 0.1

### ClusterMappingTable 2 / Category
- **Type:** Calc-table column
- **Data type:** automatic
- **Source column:** [Category]
- **Summarize by:** none
- **Used in visuals/filters:** 0
- **Cardinality:** 9
- **Size (KB):** 0.1

### ClusterMappingTable 2 / ClusterId
- **Type:** Calc-table column
- **Data type:** automatic
- **Source column:** [ClusterId]
- **Format:** 0
- **Summarize by:** count
- **Used in visuals/filters:** 0
- **Cardinality:** 7
- **Size (KB):** 0.1

### Date / Date
- **Type:** Calc-table column
- **Data type:** automatic
- **Source column:** [Date]
- **Format:** dd-mmm-yyyy
- **Summarize by:** default
- **Used in visuals/filters:** 0
- **Description:** Day-level date. Use as a continuous axis on line/area charts, in date-range slicers, or as the value in bookmarks that need a specific day.
- **Cardinality:** 1461
- **Size (KB):** 2.4

### Date / DateKey
- **Type:** Calc-table column
- **Data type:** automatic
- **Source column:** [DateKey]
- **Hidden:** Yes
- **Format:** 0
- **Summarize by:** none
- **Used in visuals/filters:** 0
- **Description:** Integer date key in yyyymmdd format (e.g., 20140315). Used to join fact tables.
- **Cardinality:** 1461
- **Size (KB):** 3

### Date / Year
- **Type:** Calc-table column
- **Data type:** automatic
- **Source column:** [Year]
- **Format:** 0
- **Summarize by:** none
- **Used in visuals/filters:** 0
- **Description:** Calendar year. Use on axes, slicers, or as a filter for year-over-year comparisons.
- **Cardinality:** 4
- **Size (KB):** 0.5

### Date / Quarter Number
- **Type:** Calc-table column
- **Data type:** automatic
- **Source column:** [Quarter Number]
- **Hidden:** Yes
- **Format:** 0
- **Summarize by:** none
- **Used in visuals/filters:** 0
- **Description:** Calendar quarter number (1–4).
- **Cardinality:** 4
- **Size (KB):** 0.1

### Date / Quarter
- **Type:** Calc-table column
- **Data type:** automatic
- **Source column:** [Quarter]
- **Sort by:** Quarter Number
- **Summarize by:** default
- **Used in visuals/filters:** 0
- **Description:** Calendar quarter (Q1–Q4). Use on axes or slicers; combine with Year for a full label.
- **Cardinality:** 4
- **Size (KB):** 0.1

### Date / Year Quarter
- **Type:** Calc-table column
- **Data type:** automatic
- **Source column:** [Year Quarter]
- **Sort by:** Year Month Number
- **Summarize by:** default
- **Used in visuals/filters:** 0
- **Description:** Calendar year and quarter (e.g., 2014-Q1). Use as a self-contained axis label when you want both together.
- **Cardinality:** 16
- **Size (KB):** 0.9

### Date / Month Number
- **Type:** Calc-table column
- **Data type:** automatic
- **Source column:** [Month Number]
- **Hidden:** Yes
- **Format:** 0
- **Summarize by:** none
- **Used in visuals/filters:** 0
- **Description:** Calendar month number (1–12).
- **Cardinality:** 12
- **Size (KB):** 0.1

### Date / Month
- **Type:** Calc-table column
- **Data type:** automatic
- **Source column:** [Month]
- **Sort by:** Month Number
- **Summarize by:** default
- **Used in visuals/filters:** 0
- **Description:** Calendar month name. Use on axes or slicers — already sorts chronologically.
- **Cardinality:** 12
- **Size (KB):** 0.1

### Date / Year Month
- **Type:** Calc-table column
- **Data type:** automatic
- **Source column:** [Year Month]
- **Sort by:** Year Month Number
- **Summarize by:** default
- **Used in visuals/filters:** 0
- **Description:** Calendar year and month (e.g., 2014-Jan). Use as a self-contained axis label — already sorts chronologically.
- **Cardinality:** 48
- **Size (KB):** 1.3

### Date / Year Month Number
- **Type:** Calc-table column
- **Data type:** automatic
- **Source column:** [Year Month Number]
- **Hidden:** Yes
- **Format:** 0
- **Summarize by:** none
- **Used in visuals/filters:** 0
- **Description:** Numeric year-month key for sorting (e.g., 201401).
- **Cardinality:** 48
- **Size (KB):** 1.3

### Date / Day of Week Number
- **Type:** Calc-table column
- **Data type:** automatic
- **Source column:** [Day of Week Number]
- **Hidden:** Yes
- **Format:** 0
- **Summarize by:** none
- **Used in visuals/filters:** 0
- **Description:** Day of week number (1 = Monday, 7 = Sunday).
- **Cardinality:** 7
- **Size (KB):** 0.7

### Date / Day of Week
- **Type:** Calc-table column
- **Data type:** automatic
- **Source column:** [Day of Week]
- **Sort by:** Day of Week Number
- **Summarize by:** default
- **Used in visuals/filters:** 0
- **Description:** Day of week name (Monday–Sunday). Use on axes or slicers for weekday patterns — already sorts Mon→Sun.
- **Cardinality:** 7
- **Size (KB):** 0.7

### Date / Fiscal Year
- **Type:** Calc-table column
- **Data type:** automatic
- **Source column:** [Fiscal Year]
- **Format:** 0
- **Summarize by:** none
- **Used in visuals/filters:** 0
- **Description:** Fiscal year. Use for fiscal-year reporting on axes, slicers, or as a filter.
- **Cardinality:** 4
- **Size (KB):** 0.5

### Date / Fiscal Quarter Number
- **Type:** Calc-table column
- **Data type:** automatic
- **Source column:** [Fiscal Quarter Number]
- **Hidden:** Yes
- **Format:** 0
- **Summarize by:** none
- **Used in visuals/filters:** 0
- **Description:** Fiscal quarter number (1–4).
- **Cardinality:** 4
- **Size (KB):** 0.1

### Date / Fiscal Quarter
- **Type:** Calc-table column
- **Data type:** automatic
- **Source column:** [Fiscal Quarter]
- **Sort by:** Fiscal Quarter Number
- **Summarize by:** default
- **Used in visuals/filters:** 2
- **Description:** Fiscal quarter (FQ1–FQ4). Use on axes or slicers; combine with Fiscal Year for a full label.
- **Cardinality:** 4
- **Size (KB):** 0.1

### Date / Fiscal Year Quarter
- **Type:** Calc-table column
- **Data type:** automatic
- **Source column:** [Fiscal Year Quarter]
- **Sort by:** Fiscal Year Month Number
- **Summarize by:** default
- **Used in visuals/filters:** 0
- **Description:** Fiscal year and quarter (e.g., 2014-FQ1). Use as a self-contained axis label.
- **Cardinality:** 16
- **Size (KB):** 0.9

### Date / Fiscal Month Number
- **Type:** Calc-table column
- **Data type:** automatic
- **Source column:** [Fiscal Month Number]
- **Hidden:** Yes
- **Format:** 0
- **Summarize by:** none
- **Used in visuals/filters:** 0
- **Description:** Fiscal month number (1–12).
- **Cardinality:** 12
- **Size (KB):** 0.1

### Date / Fiscal Month
- **Type:** Calc-table column
- **Data type:** automatic
- **Source column:** [Fiscal Month]
- **Sort by:** Fiscal Month Number
- **Summarize by:** default
- **Used in visuals/filters:** 3
- **Description:** Fiscal month name. Use on axes or slicers — already sorts by fiscal month order.
- **Cardinality:** 12
- **Size (KB):** 0.1

### Date / Fiscal Year Month
- **Type:** Calc-table column
- **Data type:** automatic
- **Source column:** [Fiscal Year Month]
- **Sort by:** Fiscal Year Month Number
- **Summarize by:** default
- **Used in visuals/filters:** 0
- **Description:** Fiscal year and month (e.g., 2014-Jan). Use as a self-contained axis label — already sorts by fiscal order.
- **Cardinality:** 48
- **Size (KB):** 1.3

### Date / Fiscal Year Month Number
- **Type:** Calc-table column
- **Data type:** automatic
- **Source column:** [Fiscal Year Month Number]
- **Hidden:** Yes
- **Format:** 0
- **Summarize by:** none
- **Used in visuals/filters:** 0
- **Description:** Numeric fiscal year-month key for sorting (e.g., 201401).
- **Cardinality:** 48
- **Size (KB):** 1.3


## Measures (DAX)

_Every measure with complexity rating, detected patterns, dependency chain and source-to-measure lineage._

### Store / Average Selling Area Size
- **Origin:** Model
- **Display folder:** Size Metrics
- **Format:** #,0
- **Complexity:** ★☆☆☆☆ Very Low
- **Score:** 1.3
**DAX:**
```dax
AVERAGE([SellingAreaSize])
```
- **Dependency depth:** 0
- **Columns (full lineage):** Store[SellingAreaSize]
- **Upstream tables:** Store
- **Upstream sources:** SQL Server / Azure SQL: .
- **Used in visuals/filters:** 0
- **Description:** Average selling area (square feet) across the stores in the current selection.

### Store / New stores
- **Origin:** Model
- **Display folder:** Store Counts
- **Format:** #,0
- **Complexity:** ★★☆☆☆ Low
- **Score:** 4.8
**DAX:**
```dax
CALCULATE(COUNTA([Store type]), FILTER(ALL(Store), [Store type]="New Store"))
```
**Patterns:**
```
Filter-context change (CALCULATE)
Iterator / table function
```
- **Dependency depth:** 0
- **Columns (full lineage):** Store[Store type]
- **Upstream tables:** Store
- **Upstream sources:** SQL Server / Azure SQL: .
- **Used in visuals/filters:** 3
- **Performance notes:** FILTER(ALL(<table>)) iterates whole table - filter a column instead
- **Description:** Number of stores newly opened in the current selection. Compare against [New Stores Target] for goal tracking.

### Store / New stores target
- **Origin:** Model
- **Display folder:** Store Counts
- **Format:** #,0
- **Complexity:** ★☆☆☆☆ Very Low
- **Score:** 1.1
**DAX:**
```dax
14
```
- **Dependency depth:** 0
- **Used in visuals/filters:** 1
- **Description:** Target for new store openings. Use as a comparison value against [New Stores].

### Store / Stores
- **Origin:** Model
- **Display folder:** Store Counts
- **Format:** #,0
- **Complexity:** ★☆☆☆☆ Very Low
- **Score:** 1.3
**DAX:**
```dax
COUNTA([Store name and number])
```
- **Dependency depth:** 0
- **Columns (full lineage):** Store[Store name and number]
- **Upstream tables:** Store
- **Upstream sources:** SQL Server / Azure SQL: .
- **Used in visuals/filters:** 2
- **Description:** Total number of stores in the current selection. Use on cards or as a denominator for per-store metrics.

### Store / Open stores
- **Origin:** Model
- **Display folder:** Store Counts
- **Format:** #,0
- **Complexity:** ★☆☆☆☆ Very Low
- **Score:** 1.3
**DAX:**
```dax
COUNTA([Opening date])
```
- **Dependency depth:** 0
- **Columns (full lineage):** Store[Opening date]
- **Upstream tables:** Store
- **Upstream sources:** SQL Server / Azure SQL: .
- **Used in visuals/filters:** 0
- **Description:** Number of stores currently open. Use on cards or as a filter denominator.

### Store / Number of opening dates
- **Origin:** Model
- **Display folder:** Store Counts
- **Format:** #,0
- **Complexity:** ★☆☆☆☆ Very Low
- **Score:** 1.3
**DAX:**
```dax
COUNTA('Store'[Opening date])
```
- **Dependency depth:** 0
- **Columns (full lineage):** Store[Opening date]
- **Upstream tables:** Store
- **Upstream sources:** SQL Server / Azure SQL: .
- **Used in visuals/filters:** 0
- **Description:** Count of stores with a recorded open date.

### Sales / Regular Sales $
- **Origin:** Model
- **Format:** \$#,0;(\$#,0);\$#,0
- **Complexity:** ★☆☆☆☆ Very Low
- **Score:** 1.3
**DAX:**
```dax
SUM([Sum_Regular_Sales_Dollars])
```
- **Dependency depth:** 0
- **Used by measures:** [Sales]
- **Columns (full lineage):** Sales[Sum_Regular_Sales_Dollars]
- **Upstream tables:** Sales
- **Upstream sources:** SQL Server / Azure SQL: .
- **Used in visuals/filters:** 0
- **Description:** Sales revenue from regular (non-markdown) product sales. Respects filters and date slicers on the page.

### Sales / Markdown Sales $
- **Origin:** Model
- **Format:** \$#,0;(\$#,0);\$#,0
- **Complexity:** ★☆☆☆☆ Very Low
- **Score:** 1.3
**DAX:**
```dax
SUM([Sum_Markdown_Sales_Dollars])
```
- **Dependency depth:** 0
- **Used by measures:** [Sales]
- **Columns (full lineage):** Sales[Sum_Markdown_Sales_Dollars]
- **Upstream tables:** Sales
- **Upstream sources:** SQL Server / Azure SQL: .
- **Used in visuals/filters:** 0
- **Description:** Sales revenue from markdown (discounted) product sales. Respects filters and date slicers on the page.

### Sales / Sales
- **Origin:** Model
- **Format:** \$#,0;(\$#,0);\$#,0
- **Complexity:** ★☆☆☆☆ Very Low
- **Score:** 2.1
**DAX:**
```dax
[Regular Sales $]+[Markdown Sales $]
```
- **Depends on measures:** [Markdown Sales $], [Regular Sales $]
- **Dependency depth:** 1
- **Used by measures:** [Sales LY], [Sales TY]
- **Columns (full lineage):** Sales[Sum_Markdown_Sales_Dollars], Sales[Sum_Regular_Sales_Dollars]
- **Upstream tables:** Sales
- **Upstream sources:** SQL Server / Azure SQL: .
- **Used in visuals/filters:** 3
- **Description:** Total sales revenue (regular + markdown). Use as the primary revenue KPI on cards and as the value in most sales visuals.

### Sales / Sales LY
- **Origin:** Model
- **Format:** \$#,0;(\$#,0);\$#,0
- **Complexity:** ★★☆☆☆ Low
- **Score:** 2.8
**DAX:**
```dax
CALCULATE([Sales], Sales[ScenarioID]=2)
```
- **Patterns:** Filter-context change (CALCULATE)
- **Depends on measures:** [Sales]
- **Dependency depth:** 2
- **Used by measures:** [Avg $/Unit LY], [Gross Margin Last Year %], [Last Year Sales], [Total Sales Var], [Total Sales Var %]
- **Columns (full lineage):** Sales[ScenarioID], Sales[Sum_Markdown_Sales_Dollars], Sales[Sum_Regular_Sales_Dollars]
- **Upstream tables:** Sales
- **Upstream sources:** SQL Server / Azure SQL: .
- **Used in visuals/filters:** 0
- **Description:** Total sales revenue for the same period one year ago. Duplicate of [Last Year Sales] — either works; prefer [Last Year Sales] for consistency.

### Sales / Gross Margin This Year
- **Origin:** Model
- **Format:** \$#,0;(\$#,0);\$#,0
- **Complexity:** ★★☆☆☆ Low
- **Score:** 2.6
**DAX:**
```dax
CALCULATE(SUM([Sum_GrossMarginAmount]), Sales[ScenarioID]=1)
```
- **Patterns:** Filter-context change (CALCULATE)
- **Dependency depth:** 0
- **Used by measures:** [Gross Margin This Year %]
- **Columns (full lineage):** Sales[ScenarioID], Sales[Sum_GrossMarginAmount]
- **Upstream tables:** Sales
- **Upstream sources:** SQL Server / Azure SQL: .
- **Used in visuals/filters:** 0
- **Description:** Gross margin dollars for the current selection. Pair with [Gross Margin This Year %] on the same visual.

### Sales / Gross Margin This Year %
- **Origin:** Model
- **Format:** 0.00%;-0.00%;0.00%
- **Complexity:** ★☆☆☆☆ Very Low
- **Score:** 2.1
**DAX:**
```dax
[Gross Margin This Year]/[Sales TY]
```
- **Depends on measures:** [Gross Margin This Year], [Sales TY]
- **Dependency depth:** 3
- **Columns (full lineage):** Sales[ScenarioID], Sales[Sum_GrossMarginAmount], Sales[Sum_Markdown_Sales_Dollars], Sales[Sum_Regular_Sales_Dollars]
- **Upstream tables:** Sales
- **Upstream sources:** SQL Server / Azure SQL: .
- **Used in visuals/filters:** 0
- **Description:** Gross margin as a percentage of sales for the current selection. Use on cards or as a target line.

### Sales / Gross Margin Last Year
- **Origin:** Model
- **Format:** \$#,0;(\$#,0);\$#,0
- **Complexity:** ★★☆☆☆ Low
- **Score:** 2.6
**DAX:**
```dax
CALCULATE(SUM([Sum_GrossMarginAmount]), Sales[ScenarioID]=2)
```
- **Patterns:** Filter-context change (CALCULATE)
- **Dependency depth:** 0
- **Used by measures:** [Gross Margin Last Year %]
- **Columns (full lineage):** Sales[ScenarioID], Sales[Sum_GrossMarginAmount]
- **Upstream tables:** Sales
- **Upstream sources:** SQL Server / Azure SQL: .
- **Used in visuals/filters:** 0
- **Description:** Gross margin dollars for the same period one year ago. Use for YoY margin comparisons.

### Sales / Gross Margin Last Year %
- **Origin:** Model
- **Format:** 0.00%;-0.00%;0.00%
- **Complexity:** ★☆☆☆☆ Very Low
- **Score:** 2.1
**DAX:**
```dax
[Gross Margin Last Year]/[Sales LY]
```
- **Depends on measures:** [Gross Margin Last Year], [Sales LY]
- **Dependency depth:** 3
- **Columns (full lineage):** Sales[ScenarioID], Sales[Sum_GrossMarginAmount], Sales[Sum_Markdown_Sales_Dollars], Sales[Sum_Regular_Sales_Dollars]
- **Upstream tables:** Sales
- **Upstream sources:** SQL Server / Azure SQL: .
- **Used in visuals/filters:** 0
- **Description:** Gross margin as a percentage of sales for the same period one year ago. Use for YoY margin % comparisons.

### Sales / Regular Sales #
- **Origin:** Model
- **Format:** #,0
- **Complexity:** ★☆☆☆☆ Very Low
- **Score:** 1.3
**DAX:**
```dax
SUM([Sum_Regular_Sales_Units])
```
- **Dependency depth:** 0
- **Used by measures:** [Units]
- **Columns (full lineage):** Sales[Sum_Regular_Sales_Units]
- **Upstream tables:** Sales
- **Upstream sources:** SQL Server / Azure SQL: .
- **Used in visuals/filters:** 0
- **Description:** Units sold at regular price. Respects filters and date slicers on the page.

### Sales / Markdown Sales #
- **Origin:** Model
- **Format:** #,0
- **Complexity:** ★☆☆☆☆ Very Low
- **Score:** 1.3
**DAX:**
```dax
SUM([Sum_Markdown_Sales_Units])
```
- **Dependency depth:** 0
- **Used by measures:** [Units]
- **Columns (full lineage):** Sales[Sum_Markdown_Sales_Units]
- **Upstream tables:** Sales
- **Upstream sources:** SQL Server / Azure SQL: .
- **Used in visuals/filters:** 0
- **Description:** Units sold at markdown price. Respects filters and date slicers on the page.

### Sales / Units
- **Origin:** Model
- **Format:** #,0
- **Complexity:** ★☆☆☆☆ Very Low
- **Score:** 2.1
**DAX:**
```dax
[Regular Sales #]+[Markdown Sales #]
```
- **Depends on measures:** [Markdown Sales #], [Regular Sales #]
- **Dependency depth:** 1
- **Used by measures:** [Units LY], [Units TY]
- **Columns (full lineage):** Sales[Sum_Markdown_Sales_Units], Sales[Sum_Regular_Sales_Units]
- **Upstream tables:** Sales
- **Upstream sources:** SQL Server / Azure SQL: .
- **Used in visuals/filters:** 0
- **Description:** Total units sold (regular + markdown). Use as the primary units KPI on cards and as the value in most units visuals.

### Sales / Units LY
- **Origin:** Model
- **Format:** #,0
- **Complexity:** ★★☆☆☆ Low
- **Score:** 2.8
**DAX:**
```dax
CALCULATE([Units], Sales[ScenarioID]=2)
```
- **Patterns:** Filter-context change (CALCULATE)
- **Depends on measures:** [Units]
- **Dependency depth:** 2
- **Used by measures:** [Avg $/Unit LY]
- **Columns (full lineage):** Sales[ScenarioID], Sales[Sum_Markdown_Sales_Units], Sales[Sum_Regular_Sales_Units]
- **Upstream tables:** Sales
- **Upstream sources:** SQL Server / Azure SQL: .
- **Used in visuals/filters:** 0
- **Description:** Total units sold in the same period one year ago. Use for YoY unit comparisons.

### Sales / Units TY
- **Origin:** Model
- **Format:** #,0
- **Complexity:** ★★☆☆☆ Low
- **Score:** 2.8
**DAX:**
```dax
CALCULATE([Units], Sales[ScenarioID]=1)
```
- **Patterns:** Filter-context change (CALCULATE)
- **Depends on measures:** [Units]
- **Dependency depth:** 2
- **Used by measures:** [Avg $/Unit TY]
- **Columns (full lineage):** Sales[ScenarioID], Sales[Sum_Markdown_Sales_Units], Sales[Sum_Regular_Sales_Units]
- **Upstream tables:** Sales
- **Upstream sources:** SQL Server / Azure SQL: .
- **Used in visuals/filters:** 0
- **Description:** Total units sold for the current selection. Duplicate of [TotalUnits] — either works.

### Sales / Avg $/Unit TY
- **Origin:** Model
- **Format:** \$#,0.00;(\$#,0.00);\$#,0.00
- **Complexity:** ★★☆☆☆ Low
- **Score:** 2.6
**DAX:**
```dax
IF([Units TY]<>0, [Sales TY]/[Units TY], BLANK())
```
- **Depends on measures:** [Sales TY], [Units TY]
- **Dependency depth:** 3
- **Used by measures:** [Average Unit Price]
- **Columns (full lineage):** Sales[ScenarioID], Sales[Sum_Markdown_Sales_Dollars], Sales[Sum_Markdown_Sales_Units], Sales[Sum_Regular_Sales_Dollars], Sales[Sum_Regular_Sales_Units]
- **Upstream tables:** Sales
- **Upstream sources:** SQL Server / Azure SQL: .
- **Used in visuals/filters:** 0
- **Description:** Average revenue per unit for the current selection ($ per unit).

### Sales / Avg $/Unit LY
- **Origin:** Model
- **Format:** \$#,0.00;(\$#,0.00);\$#,0.00
- **Complexity:** ★★☆☆☆ Low
- **Score:** 2.6
**DAX:**
```dax
IF([Units LY]<>0, [Sales LY]/[Units LY], BLANK())
```
- **Depends on measures:** [Sales LY], [Units LY]
- **Dependency depth:** 3
- **Used by measures:** [Average Unit Price Last Year]
- **Columns (full lineage):** Sales[ScenarioID], Sales[Sum_Markdown_Sales_Dollars], Sales[Sum_Markdown_Sales_Units], Sales[Sum_Regular_Sales_Dollars], Sales[Sum_Regular_Sales_Units]
- **Upstream tables:** Sales
- **Upstream sources:** SQL Server / Azure SQL: .
- **Used in visuals/filters:** 0
- **Description:** Average revenue per unit for the same period one year ago ($ per unit).

### Sales / Total Sales Var
- **Origin:** Model
- **Format:** \$#,0;(\$#,0);\$#,0
- **Complexity:** ★☆☆☆☆ Very Low
- **Score:** 2.1
**DAX:**
```dax
[Sales TY]-[Sales LY]
```
- **Depends on measures:** [Sales LY], [Sales TY]
- **Dependency depth:** 3
- **Used by measures:** [Total Sales Var %], [Total Sales Variance]
- **Columns (full lineage):** Sales[ScenarioID], Sales[Sum_Markdown_Sales_Dollars], Sales[Sum_Regular_Sales_Dollars]
- **Upstream tables:** Sales
- **Upstream sources:** SQL Server / Azure SQL: .
- **Used in visuals/filters:** 6
- **Description:** Sales dollars minus last-year sales dollars. Duplicate of [Total Sales Variance] — either works; prefer [Total Sales Variance].

### Sales / Total Sales Var %
- **Origin:** Model
- **Format:** 0.00%;-0.00%;0.00%
- **Complexity:** ★★☆☆☆ Low
- **Score:** 2.9
**DAX:**
```dax
IF([Sales LY]<>0, [Total Sales Var]/[Sales LY], BLANK())
```
- **Depends on measures:** [Sales LY], [Total Sales Var]
- **Dependency depth:** 4
- **Used by measures:** [Total Sales Variance %]
- **Columns (full lineage):** Sales[ScenarioID], Sales[Sum_Markdown_Sales_Dollars], Sales[Sum_Regular_Sales_Dollars]
- **Upstream tables:** Sales
- **Upstream sources:** SQL Server / Azure SQL: .
- **Used in visuals/filters:** 16
- **Description:** Sales variance vs. last year as a percentage of last year sales. Duplicate of [Total Sales Variance %] — either works; prefer [Total Sales Variance %].

### Sales / Sales Per Sq Ft
- **Origin:** Model
- **Format:** \$#,0.00;(\$#,0.00);\$#,0.00
- **Complexity:** ★☆☆☆☆ Very Low
- **Score:** 2.1
**DAX:**
```dax
([Sales TY]/(DISTINCTCOUNT([MonthID])*SUM(Store[SellingAreaSize])))*12
```
- **Depends on measures:** [Sales TY]
- **Dependency depth:** 3
- **Columns (full lineage):** Sales[MonthID], Sales[ScenarioID], Sales[Sum_Markdown_Sales_Dollars], Sales[Sum_Regular_Sales_Dollars], Store[SellingAreaSize]
- **Upstream tables:** Sales, Store
- **Upstream sources:** SQL Server / Azure SQL: .
- **Used in visuals/filters:** 1
- **Description:** Sales dollars per square foot of selling area. Use on cards or as a bar axis to compare store productivity.

### Sales / Last Year Sales
- **Origin:** Model
- **Format:** \$#,0;(\$#,0);\$#,0
- **Complexity:** ★☆☆☆☆ Very Low
- **Score:** 1.6
**DAX:**
```dax
[Sales LY]
```
- **Depends on measures:** [Sales LY]
- **Dependency depth:** 3
- **Columns (full lineage):** Sales[ScenarioID], Sales[Sum_Markdown_Sales_Dollars], Sales[Sum_Regular_Sales_Dollars]
- **Upstream tables:** Sales
- **Upstream sources:** SQL Server / Azure SQL: .
- **Used in visuals/filters:** 8
- **Description:** Total sales revenue for the same period one year ago. Use for YoY sales comparisons.

### Sales / Total Sales Variance
- **Origin:** Model
- **Format:** \$#,0;(\$#,0);\$#,0
- **Complexity:** ★☆☆☆☆ Very Low
- **Score:** 1.9
**DAX:**
```dax
[Total Sales Var]
```
- **Depends on measures:** [Total Sales Var]
- **Dependency depth:** 4
- **Columns (full lineage):** Sales[ScenarioID], Sales[Sum_Markdown_Sales_Dollars], Sales[Sum_Regular_Sales_Dollars]
- **Upstream tables:** Sales
- **Upstream sources:** SQL Server / Azure SQL: .
- **Used in visuals/filters:** 1
- **Description:** Sales dollars minus last-year sales dollars. Use on cards or bar charts to show YoY dollar change.

### Sales / Total Sales Variance %
- **Origin:** Model
- **Format:** 0.00%;-0.00%;0.00%
- **Complexity:** ★☆☆☆☆ Very Low
- **Score:** 1.9
**DAX:**
```dax
[Total Sales Var %]
```
- **Depends on measures:** [Total Sales Var %]
- **Dependency depth:** 5
- **Columns (full lineage):** Sales[ScenarioID], Sales[Sum_Markdown_Sales_Dollars], Sales[Sum_Regular_Sales_Dollars]
- **Upstream tables:** Sales
- **Upstream sources:** SQL Server / Azure SQL: .
- **Used in visuals/filters:** 0
- **Description:** Sales variance vs. last year as a percentage of last year sales. Use on cards or as conditional formatting.

### Sales / Store Count
- **Origin:** Model
- **Format:** #,0
- **Complexity:** ★☆☆☆☆ Very Low
- **Score:** 1.3
**DAX:**
```dax
DISTINCTCOUNT([LocationID])
```
- **Dependency depth:** 0
- **Columns (full lineage):** Sales[LocationID]
- **Upstream tables:** Sales
- **Upstream sources:** SQL Server / Azure SQL: .
- **Used in visuals/filters:** 0
- **Description:** Number of stores with sales in the current selection. Use on cards or as a denominator in per-store calculations.

### Sales / Average Unit Price
- **Origin:** Model
- **Format:** \$#,0.00;(\$#,0.00);\$#,0.00
- **Complexity:** ★☆☆☆☆ Very Low
- **Score:** 1.6
**DAX:**
```dax
[Avg $/Unit TY]
```
- **Depends on measures:** [Avg $/Unit TY]
- **Dependency depth:** 4
- **Columns (full lineage):** Sales[ScenarioID], Sales[Sum_Markdown_Sales_Dollars], Sales[Sum_Markdown_Sales_Units], Sales[Sum_Regular_Sales_Dollars], Sales[Sum_Regular_Sales_Units]
- **Upstream tables:** Sales
- **Upstream sources:** SQL Server / Azure SQL: .
- **Used in visuals/filters:** 0
- **Description:** Average selling price per unit for the current selection.

### Sales / Average Unit Price Last Year
- **Origin:** Model
- **Format:** \$#,0.00;(\$#,0.00);\$#,0.00
- **Complexity:** ★☆☆☆☆ Very Low
- **Score:** 1.6
**DAX:**
```dax
[Avg $/Unit LY]
```
- **Depends on measures:** [Avg $/Unit LY]
- **Dependency depth:** 4
- **Columns (full lineage):** Sales[ScenarioID], Sales[Sum_Markdown_Sales_Dollars], Sales[Sum_Markdown_Sales_Units], Sales[Sum_Regular_Sales_Dollars], Sales[Sum_Regular_Sales_Units]
- **Upstream tables:** Sales
- **Upstream sources:** SQL Server / Azure SQL: .
- **Used in visuals/filters:** 0
- **Description:** Average selling price per unit for the same period one year ago.

### Sales / Sales TY
- **Origin:** Model
- **Format:** \$#,0;(\$#,0);\$#,0
- **Complexity:** ★★☆☆☆ Low
- **Score:** 2.8
**DAX:**
```dax
CALCULATE([Sales], Sales[ScenarioID]=1)
```
- **Patterns:** Filter-context change (CALCULATE)
- **Depends on measures:** [Sales]
- **Dependency depth:** 2
- **Used by measures:** [Avg $/Unit TY], [Gross Margin This Year %], [Sales Per Sq Ft], [This Year Sales], [Total Sales Var]
- **Columns (full lineage):** Sales[ScenarioID], Sales[Sum_Markdown_Sales_Dollars], Sales[Sum_Regular_Sales_Dollars]
- **Upstream tables:** Sales
- **Upstream sources:** SQL Server / Azure SQL: .
- **Used in visuals/filters:** 0
- **Description:** Total sales revenue for the current selection. Duplicate of [TotalSales] and [This Year Sales] — either works; prefer [TotalSales].

### Sales / This Year Sales
- **Origin:** Model
- **Format:** \$#,0;(\$#,0);\$#,0
- **Complexity:** ★☆☆☆☆ Very Low
- **Score:** 1.6
**DAX:**
```dax
[Sales TY]
```
- **Depends on measures:** [Sales TY]
- **Dependency depth:** 3
- **Columns (full lineage):** Sales[ScenarioID], Sales[Sum_Markdown_Sales_Dollars], Sales[Sum_Regular_Sales_Dollars]
- **Upstream tables:** Sales
- **Upstream sources:** SQL Server / Azure SQL: .
- **Used in visuals/filters:** 14
- **Description:** Total sales revenue for the current selection. Duplicate of [TotalSales] — either works; prefer [TotalSales].


## Hierarchies

_User-defined drill hierarchies._

| Table | Hierarchy | Levels |
|---|---|---|
| Date | Calendar Hierarchy | Year (Year) › Quarter (Quarter) › Month (Month) › Date (Date) |
| Date | Fiscal Hierarchy | Fiscal Year (Fiscal Year) › Fiscal Quarter (Fiscal Quarter) › Fiscal Month (Fiscal Month) › Date (Date) |

## Native SQL - joins

_Joins written inside native SQL, with join keys and the full ON condition._

| Query | Where in SQL | Join type | Left side | Right side | Join keys | Full ON condition |
|---|---|---|---|---|---|---|
| Sales | Main query | Comma join (implicit - condition in WHERE) | dbo.Monthly_sales s | IP.Retail.StoreDim AS d |  |  |

## Relationships (model joins)

_Physical relationships = the joins the engine applies automatically. 'From' is the many side._

| From (many side) | To (one side) | Cardinality | Cross-filter | Active | Activated by USERELATIONSHIP | Security filter | Join meaning |
|---|---|---|---|---|---|---|---|
| Store[DistrictID] | District[DistrictID] | Many-to-one (*:1) | Single | Yes |  | oneDirection | Filters flow from District to Store |
| Sales[LocationID] | Store[LocationID] | Many-to-one (*:1) | Single | Yes |  | oneDirection | Filters flow from Store to Sales |
| Sales[ItemID] | Item[ItemID] | Many-to-one (*:1) | Single | Yes |  | oneDirection | Filters flow from Item to Sales |
| Sales[ReportingPeriodID] | 'Fiscal calendar'[ReportingPeriodID] | Many-to-one (*:1) | Single | No |  | oneDirection | Filters flow from Fiscal calendar to Sales |
| Sales[ReportingPeriodID] | Date[DateKey] | Many-to-one (*:1) | Single | Yes |  | oneDirection | Filters flow from Date to Sales |

## Joins in Power Query & DAX

_Joins that happen outside model relationships: Power Query merges/appends and DAX lookups / virtual relationships (RELATED, LOOKUPVALUE, TREATAS, USERELATIONSHIP, CROSSFILTER, NATURAL*JOIN)._

| Query | Layer | Type | Left | Left keys | Right | Right keys | Join kind |
|---|---|---|---|---|---|---|---|
| Sales | Native SQL (database) | Comma join (implicit - condition in WHERE) | dbo.Monthly_sales s |  | IP.Retail.StoreDim AS d |  |  |
| Item[Category (clusters) 2] | DAX calc column | LOOKUPVALUE | Item |  | ClusterMappingTable 2 |  | Lookup |

## Page purpose & description

_What each page is designed for, inferred from its visuals, measures, breakdowns, slicers, filters, headings and navigation. Auto-generated from report metadata - review and refine the wording before publishing._

| Page | Page type | Purpose | Description | Key questions answered | Main measures / KPIs | Breakdowns (dimensions) | User filters (slicers) | Navigation & interactivity |
|---|---|---|---|---|---|---|---|---|
| Store Sales Overview | Standard | Analytical breakdown - compares This Year Sales, Last Year Sales and Total Sales Var % (+1 more) by Postal code, Store type and Fiscal Quarter (+3 more). | 'Store Sales Overview' is a standard page of 1920x1080 px. It contains 5 data visual(s): 1 KPI cards, 1 maps, 1 trend charts, 1 comparison charts, 1 other visuals. Visual titles: Store Sales Report. Main measures shown: This Year Sales, Last Year Sales, Total Sales Var % and Sales Per Sq Ft. Business definitions: This Year Sales = Total sales revenue for the current selection. Duplicate of [TotalSales] — either works; pr…; Last Year Sales = Total sales revenue for the same period one year ago. Use for YoY sales comparisons.; Total Sales Var % = Sales variance vs. last year as a percentage of last year sales. Duplicate of [Total Sale…. They are broken down by Postal code, Store type, Fiscal Quarter, Fiscal Month, Chain and District. Techniques used: Conditional formatting / data-bound formatting (4). Visual interactions were customised 3 time(s) (some visuals do not cross-filter others). | • What is the current This Year Sales?<br>• Where (by Postal code and Store type) is This Year Sales highest?<br>• How does This Year Sales and Last Year Sales trend over Fiscal Quarter and Fiscal Month?<br>• Which Chain has the highest / lowest This Year Sales?<br>• How do This Year Sales, Total Sales Var % and Sales Per Sq Ft relate to each other across District? | This Year Sales, Last Year Sales, Total Sales Var % and Sales Per Sq Ft | Postal code, Store type, Fiscal Quarter, Fiscal Month, Chain and District |  |  |
| District Monthly Sales | Standard | Executive overview / KPI scorecard - headline This Year Sales, Last Year Sales and Total Sales Var % (+3 more) with supporting breakdowns by District, Name and Fiscal Quarter (+1 more). | 'District Monthly Sales' is a standard page of 1920x1080 px. On-page text/heading: "Tip: Hold down CTRL to keep keep selections on multiple visuals.". It contains 3 data visual(s): 1 KPI cards, 1 comparison charts, 1 trend charts. Visual titles: Store Sales Report and Sales in context of the year over year variance. Main measures shown: This Year Sales, Last Year Sales, Total Sales Var %, Total Sales Var, Min of Name and Min of District. Business definitions: This Year Sales = Total sales revenue for the current selection. Duplicate of [TotalSales] — either works; pr…; Last Year Sales = Total sales revenue for the same period one year ago. Use for YoY sales comparisons.; Total Sales Var % = Sales variance vs. last year as a percentage of last year sales. Duplicate of [Total Sale…. They are broken down by District, Name, Fiscal Quarter and Fiscal Month. Techniques used: Conditional formatting / data-bound formatting (3). | • What is the current This Year Sales?<br>• Which District and Name has the highest / lowest Total Sales Var %, Total Sales Var and This Year Sales (+4 more)?<br>• How does This Year Sales and Last Year Sales trend over Fiscal Quarter and Fiscal Month? | This Year Sales, Last Year Sales, Total Sales Var %, Total Sales Var, Min of Name and Min of District | District, Name, Fiscal Quarter and Fiscal Month |  |  |
| New Stores | Drillthrough | Drill-through detail page - users right-click a Postal code on another page and choose 'Drill through' to see This Year Sales, Last Year Sales and Total Sales Var (+3 more) by Chain, Name and Buyer (+3 more) for that item. | 'New Stores' is a drillthrough page of 1920x1080 px. It contains 5 data visual(s): 2 KPI cards, 1 tables / matrices, 1 maps, 1 other visuals. Visual titles: Store Sales Report, Sales analysis and Year over year performance. Main measures shown: This Year Sales, Last Year Sales, Total Sales Var, Total Sales Var %, Sales and New stores. Business definitions: This Year Sales = Total sales revenue for the current selection. Duplicate of [TotalSales] — either works; pr…; Last Year Sales = Total sales revenue for the same period one year ago. Use for YoY sales comparisons.; Total Sales Var = Sales dollars minus last-year sales dollars. Duplicate of [Total Sales Variance] — either w…. They are broken down by Chain, Name, Buyer, Postal code, Store type and Fiscal Month. The page is pre-filtered to: Store[Store type] = "New Store". Techniques used: Conditional formatting / data-bound formatting (1). | • What is the current New stores, New stores target and Sales (+4 more)?<br>• What are the detailed Sales, This Year Sales and Last Year Sales (+2 more) figures for each Chain and Name (+1 more)?<br>• Where (by Postal code and Store type) is This Year Sales highest?<br>• What is the current Last Year Sales, Total Sales Var % and Total Sales Var (+1 more)?<br>• What drives the change in Total Sales Variance across Fiscal Month? | This Year Sales, Last Year Sales, Total Sales Var, Total Sales Var %, Sales and New stores | Chain, Name, Buyer, Postal code, Store type and Fiscal Month |  |  |

## Report pages

_Pages with type, size, visual counts and filters._

| # | Page | Page type | Hidden | Size | Visuals (data) | Visuals (decorative) | Page filters | Drillthrough fields | Customised interactions | Page complexity |
|---|---|---|---|---|---|---|---|---|---|---|
| 1 | Store Sales Overview | Standard |  | 1920x1080 | 5 | 0 | 0 |  | 3 | ★★★☆☆ Medium |
| 2 | District Monthly Sales | Standard |  | 1920x1080 | 3 | 1 | 6 |  | 0 | ★★★★☆ High |
| 3 | New Stores | Drillthrough |  | 1920x1080 | 5 | 0 | 5 | Store[Postal code] | 0 | ★★☆☆☆ Low |

## Visuals

_Every visual with its fields, plain-English logic summary, workarounds/techniques detected and an optional complexity rating._

### Store Sales Overview / Store Sales Report
- **Type:** Card (new)
- **Fields:** 1
- **Measures used:** [This Year Sales]
- **Logic summary:** Shows [This Year Sales]
- **Visual filters:** 0
**Workarounds / techniques:**
```
Conditional formatting / data-bound formatting: referenceLabel.value (field value: Last Year Sales); referenceLabel.value (field value: Stores); referenceLabel.value (field value: New stores); referenceLabel.value (field value: Total Sales Var) …
```
- **Position (x,y,w,h):** 31,43,230,382
- **Complexity score:** 7
- **Complexity:** ★★★☆☆ Medium

### Store Sales Overview / Azure map
- **Type:** Azure map
- **Fields:** 3
- **Measures used:** [This Year Sales]
- **Columns used:** Store[Postal code], Store[Store type]
- **Logic summary:** Shows [This Year Sales] by Store[Postal code], Store[Store type]
- **Visual filters:** 0
- **Position (x,y,w,h):** 28,458,912,571
- **Complexity score:** 1.5
- **Complexity:** ★☆☆☆☆ Very Low
- **Why:** 3 fields

### Store Sales Overview / Line chart
- **Type:** Line chart
- **Fields:** 4
- **Measures used:** [This Year Sales], [Last Year Sales]
- **Columns used:** Date[Fiscal Quarter], Date[Fiscal Month]
- **Logic summary:** Shows [This Year Sales], [Last Year Sales] by Date[Fiscal Hierarchy] › Fiscal Quarter, Date[Fiscal Hierarchy] › Fiscal Month
- **Visual filters:** 0
**Workarounds / techniques:**
```
Conditional formatting / data-bound formatting: labels.dynamicLabelDetail (field value: Total Sales Var %); labels.detailColor (rules: Total Sales Var %)
```
- **Position (x,y,w,h):** 970,102,918,530
- **Complexity score:** 5.5
- **Complexity:** ★★★☆☆ Medium
- **Why:** 4 fields; drill-down hierarchy

### Store Sales Overview / Donut chart
- **Type:** Donut chart
- **Fields:** 2
- **Measures used:** [This Year Sales]
- **Columns used:** Store[Chain]
- **Logic summary:** Shows [This Year Sales] by Store[Chain]
- **Visual filters:** 0
**Workarounds / techniques:**
```
Conditional formatting / data-bound formatting: dataPoint.fill (rules: This Year Sales)
```
- **Position (x,y,w,h):** 276,102,664,323
- **Complexity score:** 2.5
- **Complexity:** ★★☆☆☆ Low

### Store Sales Overview / Scatter chart
- **Type:** Scatter chart
- **Fields:** 4
- **Measures used:** [This Year Sales], [Total Sales Var %], [Sales Per Sq Ft]
- **Columns used:** District[District]
- **Logic summary:** Shows [This Year Sales], [Total Sales Var %], [Sales Per Sq Ft] by District[District] where Store[Store type] = "Same Store"
- **Visual filters:** 1
**Workarounds / techniques:**
```
Conditional formatting / data-bound formatting: dataPoint.fill (rules: This Year Sales)
```
- **Position (x,y,w,h):** 970,662,918,366
- **Complexity score:** 4.8
- **Complexity:** ★★★☆☆ Medium
- **Why:** 4 fields; 1 visual-level filter(s)

### District Monthly Sales / Store Sales Report
- **Type:** Card (new)
- **Fields:** 2
- **Measures used:** [This Year Sales]
- **Columns used:** District[District]
- **Logic summary:** Shows [This Year Sales] by District[District]
- **Visual filters:** 0
**Workarounds / techniques:**
```
Conditional formatting / data-bound formatting: referenceLabel.value (field value: Last Year Sales); referenceLabel.value (field value: Stores); referenceLabel.value (field value: New stores); referenceLabel.value (field value: Total Sales Var) …
```
- **Position (x,y,w,h):** 30,15,804,1031
- **Complexity score:** 7
- **Complexity:** ★★★☆☆ Medium

### District Monthly Sales / Sales in context of the year over year variance
- **Type:** Stacked bar chart
- **Fields:** 9
- **Measures used:** [Total Sales Var %], [Total Sales Var], [This Year Sales], [Last Year Sales], [Sales]
- **Columns used:** District[District], Store[Name]
- **Logic summary:** Shows [Total Sales Var %], [Total Sales Var], [This Year Sales], Min(Store[Name]), [Last Year Sales], Min(District[District]) … by District[District], Store[Name]
- **Visual filters:** 0
**Workarounds / techniques:**
```
Conditional formatting / data-bound formatting: error.errorRange (field value: Total Sales Var %); dataPoint.fill (rules: Total Sales Var %)
```
- **Position (x,y,w,h):** 867,531,1009,460
- **Complexity score:** 7.8
- **Complexity:** ★★★★☆ High
- **Why:** 9 fields

### District Monthly Sales / Text: Tip: Hold down CTRL to keep keep selections on multiple visuals.
- **Type:** Text box
- **Fields:** 0
- **Logic summary:** Decorative / static content
- **Visual filters:** 0
- **Position (x,y,w,h):** 1254,1011,622,34
- **Complexity score:** 0.5
- **Complexity:** ★☆☆☆☆ Very Low

### District Monthly Sales / Line chart
- **Type:** Line chart
- **Fields:** 4
- **Measures used:** [This Year Sales], [Last Year Sales]
- **Columns used:** Date[Fiscal Quarter], Date[Fiscal Month]
- **Logic summary:** Shows [This Year Sales], [Last Year Sales] by Date[Fiscal Hierarchy] › Fiscal Quarter, Date[Fiscal Hierarchy] › Fiscal Month
- **Visual filters:** 0
**Workarounds / techniques:**
```
Conditional formatting / data-bound formatting: labels.dynamicLabelDetail (field value: Total Sales Var %); labels.detailColor (rules: Total Sales Var %)
```
- **Position (x,y,w,h):** 867,108,1009,397
- **Complexity score:** 5.5
- **Complexity:** ★★★☆☆ Medium
- **Why:** 4 fields; drill-down hierarchy

### New Stores / Store Sales Report
- **Type:** Card (new)
- **Fields:** 7
- **Measures used:** [New stores], [New stores target], [Sales], [This Year Sales], [Last Year Sales], [Total Sales Var], [Total Sales Var %]
- **Logic summary:** Shows [New stores], [New stores target], [Sales], [This Year Sales], [Last Year Sales], [Total Sales Var] …
- **Visual filters:** 0
- **Position (x,y,w,h):** 43,43,1848,140
- **Complexity score:** 4.7
- **Complexity:** ★★★☆☆ Medium
- **Why:** 7 fields

### New Stores / Sales analysis
- **Type:** Matrix
- **Fields:** 8
- **Measures used:** [Sales], [This Year Sales], [Last Year Sales], [Total Sales Var %], [Total Sales Var]
- **Columns used:** Store[Chain], Store[Name], Item[Buyer]
- **Logic summary:** Shows [Sales], [This Year Sales], [Last Year Sales], [Total Sales Var %], [Total Sales Var] by Store[Chain], Store[Name], Item[Buyer]
- **Visual filters:** 0
**Workarounds / techniques:**
```
Conditional formatting / data-bound formatting: values.fontColor (rules: Total Sales Var %)
```
- **Position (x,y,w,h):** 924,211,967,813
- **Complexity score:** 5.8
- **Complexity:** ★★★☆☆ Medium
- **Why:** 8 fields

### New Stores / Azure map
- **Type:** Azure map
- **Fields:** 3
- **Measures used:** [This Year Sales]
- **Columns used:** Store[Postal code], Store[Store type]
- **Logic summary:** Shows [This Year Sales] by Store[Postal code], Store[Store type]
- **Visual filters:** 0
- **Position (x,y,w,h):** 42,647,856,380
- **Complexity score:** 1.5
- **Complexity:** ★☆☆☆☆ Very Low
- **Why:** 3 fields

### New Stores / Year over year performance
- **Type:** Gauge
- **Fields:** 4
- **Measures used:** [Last Year Sales], [Total Sales Var %], [Total Sales Var], [This Year Sales]
- **Logic summary:** Shows [Last Year Sales], [Total Sales Var %], [Total Sales Var], [This Year Sales]
- **Visual filters:** 0
- **Position (x,y,w,h):** 42,211,310,396
- **Complexity score:** 2.3
- **Complexity:** ★★☆☆☆ Low
- **Why:** 4 fields

### New Stores / Waterfall
- **Type:** Waterfall
- **Fields:** 2
- **Measures used:** [Total Sales Variance]
- **Columns used:** Date[Fiscal Month]
- **Logic summary:** Shows [Total Sales Variance] by Date[Fiscal Hierarchy] › Fiscal Month
- **Visual filters:** 0
- **Position (x,y,w,h):** 380,211,518,396
- **Complexity score:** 1
- **Complexity:** ★☆☆☆☆ Very Low


## Visual field wells

_Field-by-field mapping of what is placed in each visual well._

| Page | Visual | Visual type | Role (well) | Field | Display name | Field kind | Aggregation |
|---|---|---|---|---|---|---|---|
| Store Sales Overview | Store Sales Report | Card (new) | Data | [This Year Sales] |  | Measure |  |
| Store Sales Overview | Azure map | Azure map | Category | Store[Postal code] |  | Column |  |
| Store Sales Overview | Azure map | Azure map | Series | Store[Store type] |  | Column |  |
| Store Sales Overview | Azure map | Azure map | Size | [This Year Sales] |  | Measure |  |
| Store Sales Overview | Line chart | Line chart | Category | Date[Fiscal Hierarchy] › Fiscal Quarter |  | HierarchyLevel |  |
| Store Sales Overview | Line chart | Line chart | Category | Date[Fiscal Hierarchy] › Fiscal Month |  | HierarchyLevel |  |
| Store Sales Overview | Line chart | Line chart | Y | [This Year Sales] |  | Measure |  |
| Store Sales Overview | Line chart | Line chart | Y | [Last Year Sales] |  | Measure |  |
| Store Sales Overview | Donut chart | Donut chart | Category | Store[Chain] |  | Column |  |
| Store Sales Overview | Donut chart | Donut chart | Y | [This Year Sales] |  | Measure |  |
| Store Sales Overview | Scatter chart | Scatter chart | Category | District[District] |  | Column |  |
| Store Sales Overview | Scatter chart | Scatter chart | Size | [This Year Sales] |  | Measure |  |
| Store Sales Overview | Scatter chart | Scatter chart | X | [Total Sales Var %] |  | Measure |  |
| Store Sales Overview | Scatter chart | Scatter chart | Y | [Sales Per Sq Ft] |  | Measure |  |
| District Monthly Sales | Store Sales Report | Card (new) | Data | [This Year Sales] |  | Measure |  |
| District Monthly Sales | Store Sales Report | Card (new) | Rows | District[District] |  | Column |  |
| District Monthly Sales | Sales in context of the year over year variance | Stacked bar chart | Category | District[District] |  | Column |  |
| District Monthly Sales | Sales in context of the year over year variance | Stacked bar chart | Category | Store[Name] |  | Column |  |
| District Monthly Sales | Sales in context of the year over year variance | Stacked bar chart | Tooltips | [Total Sales Var %] |  | Measure |  |
| District Monthly Sales | Sales in context of the year over year variance | Stacked bar chart | Tooltips | [Total Sales Var] |  | Measure |  |
| District Monthly Sales | Sales in context of the year over year variance | Stacked bar chart | Tooltips | [This Year Sales] |  | Measure |  |
| District Monthly Sales | Sales in context of the year over year variance | Stacked bar chart | Tooltips | Min(Store[Name]) |  | Aggregation | Min |
| District Monthly Sales | Sales in context of the year over year variance | Stacked bar chart | Tooltips | [Last Year Sales] |  | Measure |  |
| District Monthly Sales | Sales in context of the year over year variance | Stacked bar chart | Tooltips | Min(District[District]) |  | Aggregation | Min |
| District Monthly Sales | Sales in context of the year over year variance | Stacked bar chart | Y | [Sales] |  | Measure |  |
| District Monthly Sales | Line chart | Line chart | Category | Date[Fiscal Hierarchy] › Fiscal Quarter |  | HierarchyLevel |  |
| District Monthly Sales | Line chart | Line chart | Category | Date[Fiscal Hierarchy] › Fiscal Month |  | HierarchyLevel |  |
| District Monthly Sales | Line chart | Line chart | Y | [This Year Sales] |  | Measure |  |
| District Monthly Sales | Line chart | Line chart | Y | [Last Year Sales] |  | Measure |  |
| New Stores | Store Sales Report | Card (new) | Data | [New stores] |  | Measure |  |
| New Stores | Store Sales Report | Card (new) | Data | [New stores target] |  | Measure |  |
| New Stores | Store Sales Report | Card (new) | Data | [Sales] |  | Measure |  |
| New Stores | Store Sales Report | Card (new) | Data | [This Year Sales] |  | Measure |  |
| New Stores | Store Sales Report | Card (new) | Data | [Last Year Sales] |  | Measure |  |
| New Stores | Store Sales Report | Card (new) | Data | [Total Sales Var] |  | Measure |  |
| New Stores | Store Sales Report | Card (new) | Data | [Total Sales Var %] |  | Measure |  |
| New Stores | Sales analysis | Matrix | Rows | Store[Chain] |  | Column |  |
| New Stores | Sales analysis | Matrix | Rows | Store[Name] |  | Column |  |
| New Stores | Sales analysis | Matrix | Rows | Item[Buyer] |  | Column |  |
| New Stores | Sales analysis | Matrix | Values | [Sales] |  | Measure |  |
| New Stores | Sales analysis | Matrix | Values | [This Year Sales] |  | Measure |  |
| New Stores | Sales analysis | Matrix | Values | [Last Year Sales] |  | Measure |  |
| New Stores | Sales analysis | Matrix | Values | [Total Sales Var %] |  | Measure |  |
| New Stores | Sales analysis | Matrix | Values | [Total Sales Var] |  | Measure |  |
| New Stores | Azure map | Azure map | Category | Store[Postal code] |  | Column |  |
| New Stores | Azure map | Azure map | Series | Store[Store type] |  | Column |  |
| New Stores | Azure map | Azure map | Size | [This Year Sales] |  | Measure |  |
| New Stores | Year over year performance | Gauge | TargetValue | [Last Year Sales] |  | Measure |  |
| New Stores | Year over year performance | Gauge | Tooltips | [Total Sales Var %] |  | Measure |  |
| New Stores | Year over year performance | Gauge | Tooltips | [Total Sales Var] |  | Measure |  |
| New Stores | Year over year performance | Gauge | Y | [This Year Sales] |  | Measure |  |
| New Stores | Waterfall | Waterfall | Category | Date[Fiscal Hierarchy] › Fiscal Month |  | HierarchyLevel |  |
| New Stores | Waterfall | Waterfall | Y | [Total Sales Variance] |  | Measure |  |

## Native SQL - filters

_WHERE / HAVING / QUALIFY conditions applied in the database before data reaches Power BI._

| Query | Where in SQL | Clause | Condition |
|---|---|---|---|
| Sales | Main query | WHERE | s.LocationID = d.[LocationID] |
| Sales | Main query | WHERE | MonthID+200>=concat(year(d.opendate ),RIGHT('0'+cast(month(d.opendate ) as varchar(2)), 2) ) |

## Filters (all levels)

_Report-level, page-level, drillthrough, visual-level filters and slicers - with the exact condition applied. Auto-created empty visual filters are skipped (use --all-filters to include them)._

| Level | Page | Visual | Field | Field kind | Filter type | Condition applied | Created | Hidden in view | Locked | Notes |
|---|---|---|---|---|---|---|---|---|---|---|
| Page | District Monthly Sales |  | Item[Category] | Column | Basic | (no condition - filter card only) | User |  |  |  |
| Page | District Monthly Sales |  | Store[Chain] | Column | Basic | (no condition - filter card only) | User |  |  |  |
| Page | District Monthly Sales |  | District[District] | Column | Basic | (no condition - filter card only) | User |  |  |  |
| Page | District Monthly Sales |  | District[DM] | Column | Basic | (no condition - filter card only) | User |  |  |  |
| Page | District Monthly Sales |  | 'Fiscal calendar'[FiscalMonth] | Column | Basic | (no condition - filter card only) | User |  |  |  |
| Page | District Monthly Sales |  | Store[Name] | Column | Basic | (no condition - filter card only) | User |  |  |  |
| Page | New Stores |  | Store[Store type] | Column | Basic | Store[Store type] = "New Store" | User |  |  |  |
| Page | New Stores |  | Store[Opening month] | Column | Basic | (no condition - filter card only) | User |  |  |  |
| Page | New Stores |  | Store[Chain] | Column | Basic | (no condition - filter card only) | User |  |  |  |
| Page | New Stores |  | Store[City] | Column | Basic | (no condition - filter card only) | User |  |  |  |
| Page | New Stores |  | Store[Name] | Column | Basic | (no condition - filter card only) | User |  |  |  |
| Drillthrough | New Stores |  | Store[Postal code] | Column | Basic | (no condition - filter card only) | Drillthrough |  |  | Single select required |
| Visual | Store Sales Overview | Scatter chart | Store[Store type] | Column | Basic | Store[Store type] = "Same Store" | User |  |  |  |

## Page-level filters

_Filters applied at page level._

| Level | Page | Visual | Field | Field kind | Filter type | Condition applied | Created | Hidden in view | Locked | Notes |
|---|---|---|---|---|---|---|---|---|---|---|
| Page | District Monthly Sales |  | Item[Category] | Column | Basic | (no condition - filter card only) | User |  |  |  |
| Page | District Monthly Sales |  | Store[Chain] | Column | Basic | (no condition - filter card only) | User |  |  |  |
| Page | District Monthly Sales |  | District[District] | Column | Basic | (no condition - filter card only) | User |  |  |  |
| Page | District Monthly Sales |  | District[DM] | Column | Basic | (no condition - filter card only) | User |  |  |  |
| Page | District Monthly Sales |  | 'Fiscal calendar'[FiscalMonth] | Column | Basic | (no condition - filter card only) | User |  |  |  |
| Page | District Monthly Sales |  | Store[Name] | Column | Basic | (no condition - filter card only) | User |  |  |  |
| Page | New Stores |  | Store[Store type] | Column | Basic | Store[Store type] = "New Store" | User |  |  |  |
| Page | New Stores |  | Store[Opening month] | Column | Basic | (no condition - filter card only) | User |  |  |  |
| Page | New Stores |  | Store[Chain] | Column | Basic | (no condition - filter card only) | User |  |  |  |
| Page | New Stores |  | Store[City] | Column | Basic | (no condition - filter card only) | User |  |  |  |
| Page | New Stores |  | Store[Name] | Column | Basic | (no condition - filter card only) | User |  |  |  |

## Drillthrough-level filters

_Filters applied at drillthrough level._

| Level | Page | Visual | Field | Field kind | Filter type | Condition applied | Created | Hidden in view | Locked | Notes |
|---|---|---|---|---|---|---|---|---|---|---|
| Drillthrough | New Stores |  | Store[Postal code] | Column | Basic | (no condition - filter card only) | Drillthrough |  |  | Single select required |

## Visual-level filters

_Filters applied at visual level._

| Level | Page | Visual | Field | Field kind | Filter type | Condition applied | Created | Hidden in view | Locked | Notes |
|---|---|---|---|---|---|---|---|---|---|---|
| Visual | Store Sales Overview | Scatter chart | Store[Store type] | Column | Basic | Store[Store type] = "Same Store" | User |  |  |  |

## Possibly unused objects

_Not used by any visual, filter, relationship, sort-by, hierarchy, measure, calculated column or RLS rule in THIS report. If the semantic model is shared, other reports may still use them - verify before deleting._

| Object type | Table | Name | Hidden |
|---|---|---|---|
| Measure | Store | Average Selling Area Size |  |
| Measure | Store | Open stores |  |
| Measure | Store | Number of opening dates |  |
| Measure | Sales | Gross Margin This Year % |  |
| Measure | Sales | Gross Margin Last Year % |  |
| Measure | Sales | Total Sales Variance % |  |
| Measure | Sales | Store Count |  |
| Measure | Sales | Average Unit Price |  |
| Measure | Sales | Average Unit Price Last Year |  |
| Column | Store | DistrictName | Yes |
| Column | Store | StoreNumber | Yes |
| Column | Store | DM | Yes |
| Column | Store | DM_Pic | Yes |
| Column | Item | Segment |  |
| Column | Item | Family |  |
| Column | Item | Category (clusters) 2 |  |
| Column | Fiscal calendar | FiscalYear | Yes |
| Column | Fiscal calendar | Month | Yes |
| Column | District | DM_Pic_fl | Yes |
| Column | District | DM_Pic | Yes |
| Column | District | BusinessUnitID | Yes |
| Column | District | DMImage | Yes |
| Column | Date | Year Quarter |  |
| Column | Date | Year Month |  |
| Column | Date | Day of Week |  |
| Column | Date | Fiscal Year Quarter |  |
| Column | Date | Fiscal Year Month |  |

## Findings & recommendations

_Automatic best-practice review with a mitigation for each item._

| Severity | Area | Finding | Object | Recommendation |
|---|---|---|---|---|
| Low | DAX | Deep measure chain (depth 5) | [Total Sales Variance %] | Long chains are hard to debug; document the chain (see lineage columns). |
| Low | DAX | 1 visuals use implicit measures (auto-aggregated columns) | District Monthly Sales / Sales in context of the year over year variance | Create explicit measures (e.g. Total X = SUM(T[X])) so logic is reusable, documented and works with calculation groups. |
| Low | Model | Inactive relationship not used by any measure | Sales[ReportingPeriodID] → Fiscal calendar[ReportingPeriodID] | Remove it or document why it exists. |
| Low | Model | 9 measures and 18 columns look unused | see 'Possibly unused objects' | Removing unused columns shrinks the model and speeds up refresh (check other reports first). |
| Low | Model | 7 calculated columns | Store[City], Store[Opening year], Store[Store type], Store[Open Month No], Store[Opening month], Sales[ReportingPeriodID] | Where the logic does not need DAX context, push it to Power Query or the source (better compression, faster refresh). |
| Low | Performance | FILTER(ALL(<table>)) iterates whole table - filter a column instead | [New stores] | Rewrite for better query performance. |
| Low | SQL | SELECT * - pulls every column; list only the columns the model needs (smaller model, stable schema) | Store | Review the native query (see 'Native SQL queries'). |
| Low | SQL | Old-style comma joins - join conditions live in WHERE; rewrite with explicit JOIN ... ON | Sales | Review the native query (see 'Native SQL queries'). |
| Low | SQL | Function wrapped around a column in WHERE (MonthID+200>=concat(year(d.opendate ),RIGHT('0'+cast(month(d.opendate…) - prevents index use | Sales | Review the native query (see 'Native SQL queries'). |
| Low | SQL | SELECT DISTINCT on the outer query - often hides duplicate rows created by a join; check join keys | Fiscal calendar | Review the native query (see 'Native SQL queries'). |
| Low | SQL | SELECT * - pulls every column; list only the columns the model needs (smaller model, stable schema) | District | Review the native query (see 'Native SQL queries'). |
| Info | Data | Server name hard-coded | Store | Use Power Query parameters for server/database to switch Dev/Test/Prod easily. |
| Info | Data | Power Query steps after a native SQL query | Store | Steps after a native query usually do not fold back to the database. Keep transformations in the SQL, or use Value.NativeQuery(..., [EnableFolding=true]) where the connector supports it. |
| Info | Data | Server name hard-coded | Sales | Use Power Query parameters for server/database to switch Dev/Test/Prod easily. |
| Info | Data | Server name hard-coded | Item | Use Power Query parameters for server/database to switch Dev/Test/Prod easily. |
| Info | Data | Power Query steps after a native SQL query | Item | Steps after a native query usually do not fold back to the database. Keep transformations in the SQL, or use Value.NativeQuery(..., [EnableFolding=true]) where the connector supports it. |
| Info | Data | Server name hard-coded | Fiscal calendar | Use Power Query parameters for server/database to switch Dev/Test/Prod easily. |
| Info | Data | Server name hard-coded | District | Use Power Query parameters for server/database to switch Dev/Test/Prod easily. |
| Info | Model | Table has no relationships | ClusterMappingTable 2 | Fine for slicer/parameter tables; otherwise it will not filter anything - check whether a relationship is missing. |

## Performance scorecard (which area needs improvement)

_Each area starts at 100 and loses points per issue (High 15, Medium 7, Low 3). Lowest scores = where to focus. No execution timings were supplied - scores are based on the report's design. Add a Performance Analyzer export (--perf) for measured times._

| Area | Score /100 | Status | Items | Biggest issue | Do this first |
|---|---|---|---|---|---|
| Data source & native SQL | 64 | Needs attention | 4 | Sales: Function wrapped around a column in WHERE (MonthID+200>=concat(year(d.opendate ),RIGHT('0'+cast(month(d.opendate…) | Make the predicate 'sargable': compare the raw column to a range, e.g. YEAR(d)=2024 -> d >= '2024-01-01' AND d < '2025-01-01'. Lets the database use indexes / … |
| Power Query (refresh) | 71 | Needs attention | 3 | Sales: Fact table(s) are fully reloaded on every refresh (no RangeStart/RangeEnd parameters) | Configure incremental refresh: add RangeStart/RangeEnd parameters, filter the date column with them (must fold), then set the policy on the table (e.g. keep 3 … |
| Semantic model | 38 | NEEDS IMPROVEMENT | 6 | Sales[ItemID]: Uses 4.4 MB (40% of model), cardinality 105,916 | It is a relationship key (keep it): make it an integer surrogate key, and sort the fact by this key at source to improve compression; high-cardinality columns … |
| DAX measures | 93 | Good | 1 | [New stores]: FILTER(ALL(<table>)) iterates whole table | Filter a column instead. |
| Report pages & visuals | 94 | Good | 2 | Store Sales Overview / Store Sales Report: Several data-bound formatting rules | Each measure-driven rule adds work to the visual query; consolidate into one colour measure. |
| Filters & slicers | 100 | Good | 0 | - | - |
| Parameters & refresh setup | 94 | Good | 2 | Database sources: Server/database names are hard-coded | Create ServerName / DatabaseName parameters - lets you point Desktop at a small DEV database while designing and switch to PROD in the Service (deployment pipe… |
| Measured execution |  | Not measured | 0 | No Performance Analyzer file supplied | Record the report with Performance analyzer and re-run with --perf <file>.json |

## Performance optimisation plan

_Prioritised, specific optimisation techniques derived from the native SQL, Power Query, semantic model, DAX, visuals, filters and parameters (plus measured timings when supplied). P1 = high impact for reasonable effort._

| # | Priority | Area | Object | What we found | Optimisation technique | Expected impact | Effort |
|---|---|---|---|---|---|---|---|
| 1 | P1 - do first | Data source & native SQL | Sales | Function wrapped around a column in WHERE (MonthID+200>=concat(year(d.opendate ),RIGHT('0'+cast(month(d.opendate…) | Make the predicate 'sargable': compare the raw column to a range, e.g. YEAR(d)=2024  ->  d >= '2024-01-01' AND d < '2025-01-01'. Lets the database use indexes / partition elimination. | High | Low |
| 2 | P1 - do first | Power Query (refresh) | Sales | Fact table(s) are fully reloaded on every refresh (no RangeStart/RangeEnd parameters) | Configure incremental refresh: add RangeStart/RangeEnd parameters, filter the date column with them (must fold), then set the policy on the table (e.g. keep 3 years, refresh last 7 days). | High | Medium |
| 3 | P1 - do first | Semantic model | Sales[ItemID] | Uses 4.4 MB (40% of model), cardinality 105,916 | It is a relationship key (keep it): make it an integer surrogate key, and sort the fact by this key at source to improve compression; high-cardinality columns are the biggest driver of model size and scan time. | High | Low |
| 4 | P1 - do first | Semantic model | Item[ItemID] | Uses 2.3 MB (21% of model), cardinality 364,184 | It is a relationship key (keep it): make it an integer surrogate key, and sort the fact by this key at source to improve compression; high-cardinality columns are the biggest driver of model size and scan time. | High | Low |
| 5 | P1 - do first | Semantic model | Sales[Sum_GrossMarginAmount] | Uses 1.2 MB (11% of model), cardinality 25,443 | Round to the precision you report (e.g. 2 decimals) or use Fixed decimal; high-cardinality columns are the biggest driver of model size and scan time. | High | Low |
| 6 | P2 - next | DAX measures | [New stores] | FILTER(ALL(<table>)) iterates whole table | Filter a column instead. | Medium | Low |
| 7 | P2 - next | Data source & native SQL | Store | SELECT * returns every column of the source table(s) | List only the columns the model uses (see 'SQL tables & attributes'). Fewer columns = less data over the network, faster refresh and a smaller model. | Medium | Low |
| 8 | P2 - next | Data source & native SQL | Fiscal calendar | SELECT DISTINCT on the final result | Check the join grain - DISTINCT usually hides a fan-out join. Fix the join and drop DISTINCT (saves a sort). | Medium | Low |
| 9 | P2 - next | Data source & native SQL | District | SELECT * returns every column of the source table(s) | List only the columns the model uses (see 'SQL tables & attributes'). Fewer columns = less data over the network, faster refresh and a smaller model. | Medium | Low |
| 10 | P2 - next | Power Query (refresh) | Store | 2 applied steps after a native SQL query | Steps after a native query do not fold, so Power BI does the work in memory. Move these transformations into the SQL, or use Value.NativeQuery(..., [EnableFolding=true]). | Medium | Low |
| 11 | P2 - next | Power Query (refresh) | Item | 2 applied steps after a native SQL query | Steps after a native query do not fold, so Power BI does the work in memory. Move these transformations into the SQL, or use Value.NativeQuery(..., [EnableFolding=true]). | Medium | Low |
| 12 | P2 - next | Semantic model | 18 columns | Columns not used by visuals, filters, relationships, DAX or RLS | Remove them in Power Query (Choose Columns) - every column costs memory and refresh time. Check other reports on the dataset first. | Medium | Low |
| 13 | P3 - when time allows | Semantic model | Store[City], Store[Opening year], Store[Store type], Store[Open Month No], Store[Opening month] … | 7 calculated column(s) | Compute them in SQL / Power Query instead (better compression, no recalculation after refresh). Keep only those that genuinely need DAX (e.g. depend on other tables' relationships). | Medium | Medium |
| 14 | P3 - when time allows | Parameters & refresh setup | Database sources | Server/database names are hard-coded | Create ServerName / DatabaseName parameters - lets you point Desktop at a small DEV database while designing and switch to PROD in the Service (deployment pipelines). | Low | Low |
| 15 | P3 - when time allows | Parameters & refresh setup | Development | No 'row limit / dev mode' parameter | Optional: a RowLimit parameter used as TOP (@RowLimit) / Table.FirstN in DEV keeps Desktop fast while you build. | Low | Low |
| 16 | P3 - when time allows | Report pages & visuals | Store Sales Overview / Store Sales Report | Several data-bound formatting rules | Each measure-driven rule adds work to the visual query; consolidate into one colour measure. | Low | Low |
| 17 | P3 - when time allows | Report pages & visuals | District Monthly Sales / Store Sales Report | Several data-bound formatting rules | Each measure-driven rule adds work to the visual query; consolidate into one colour measure. | Low | Low |
| 18 | P3 - when time allows | Semantic model | Store | Snowflaked dimension(s) | Flatten into a single dimension per subject (star schema) - fewer joins per query. | Low | Medium |

## Page load estimate

_Estimated work each page triggers when opened: one query per data visual/slicer, extra work for data-bound formatting and DirectQuery._

| Page | Page type | Queries on open (est.) | Of which slicers | Visuals with data-bound formatting | Visuals hitting DirectQuery | Heaviest visuals (design score) | Load risk |
|---|---|---|---|---|---|---|---|
| Store Sales Overview | Standard | 5 | 0 | 4 | 0 | Store Sales Report (7.0), Line chart (5.5), Scatter chart (4.8) | ★☆☆☆☆ Very Low |
| District Monthly Sales | Standard | 3 | 0 | 3 | 0 | Sales in context of the year over year variance (7.8), Store Sales Report (7.0), Line chart (5.5) | ★☆☆☆☆ Very Low |
| New Stores | Drillthrough | 5 | 0 | 1 | 0 | Sales analysis (5.8), Store Sales Report (4.7), Year over year performance (2.3) | ★☆☆☆☆ Very Low |