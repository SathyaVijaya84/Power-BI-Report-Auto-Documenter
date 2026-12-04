# Power BI documentation - Demo.pbip

_Generated 2026-12-04 05:01 by PBI Documenter 1.3.0_

- **Input type:** Power BI project (.pbip)
- **Model read from:** Demo.SemanticModel/definition (TMDL)
- **Report read from:** Not available
- **Report format:** -

## Overview

| Metric | Value |
|---|---|
| Tables | 6 |
| Columns | 7 |
| Measures | 1 |
| Relationships | 1 |
| Queries | 10 |
| Data sources | 4 |

**Overall complexity:** ★☆☆☆☆ Very Low (1.3 / 5)

| Area | Rating | Basis |
|---|---|---|
| Power Query / data prep | ★★☆☆☆ Low | 10 queries, 1 merges, 0 appends, 4 native SQL statements |
| Semantic model | ★☆☆☆☆ Very Low | 6 tables, 1 relationships (0 bi-directional, 0 many-to-many), 0 calculated columns |
| DAX measures | ★☆☆☆☆ Very Low | 1 measures, average score 1.3, 0 rated High/Very High |
| Performance readiness | ★★★★☆ 90 / 100 | 10 optimisation items (2 P1). Needs improvement: Power Query (refresh) |

- Data comes from Excel workbook, ODBC (native query), SQL Server / Azure SQL, Snowflake.
- The model has 6 tables: 1 fact table(s) (FactAuth) and 1 dimension(s) (TAT).
- Most complex measures: [Total Auths] (Very Low).
- Performance readiness 90/100. Weakest areas: Power Query (refresh) (68), Data source & native SQL (80), Semantic model (85). See 'Performance optimisation plan' (10 items, P1 first).
- Review found 4 medium, 2 low, 10 info.

## Contents

- [Data sources](#data-sources) (7)
- [Power Query parameters](#power-query-parameters) (3)
- [Power Query (M) queries](#power-query-m-queries) (10)
- [Source database objects (schema / table)](#source-database-objects-schema--table) (10)
- [SQL tables & attributes](#sql-tables--attributes) (5)
- [Native SQL queries](#native-sql-queries) (4)
- [Native SQL - output columns & lineage](#native-sql---output-columns--lineage) (13)
- [Tables](#tables) (6)
- [Columns](#columns) (7)
- [Measures (DAX)](#measures-dax) (1)
- [Native SQL - joins](#native-sql---joins) (3)
- [Relationships (model joins)](#relationships-model-joins) (1)
- [Joins in Power Query & DAX](#joins-in-power-query--dax) (4)
- [Native SQL - filters](#native-sql---filters) (6)
- [Findings & recommendations](#findings--recommendations) (16)
- [Performance scorecard (which area needs improvement)](#performance-scorecard-which-area-needs-improvement) (8)
- [Performance optimisation plan](#performance-optimisation-plan) (10)

## Data sources

_Every physical source found in Power Query (M), resolved through parameters and query references._

| Query | Loaded to table | Connector | M function | Server / path / URL | Database | Storage mode | Native SQL |
|---|---|---|---|---|---|---|---|
| Escalations | Escalations | SQL Server / Azure SQL | Sql.Database | sql-dev.contoso.local  (parameter ServerName) | CLAIMS_DW  (parameter DBName) | import | Yes |
| FactAuth | FactAuth | SQL Server / Azure SQL | Sql.Database | sql-dev.contoso.local  (parameter ServerName) | CLAIMS_DW  (parameter DBName) | import | Yes |
| Legacy | Legacy | ODBC (native query) | Odbc.Query | dsn=TeradataHist |  | import | Yes |
| Members | Members | Snowflake | Snowflake.Databases | contoso.snowflakecomputing.com | ANALYTICS_WH | directQuery |  |
| TAT | TAT | SQL Server / Azure SQL | Sql.Database | sql-dev.contoso.local  (parameter ServerName) | CLAIMS_DW  (parameter DBName) | import | Yes |
| Targets | Targets | Excel workbook | Excel.Workbook | C:\Data\Targets.xlsx |  | import |  |
| stgProvider |  | SQL Server / Azure SQL | Sql.Database | sql-dev.contoso.local  (parameter ServerName) | CLAIMS_DW  (parameter DBName) |  |  |

## Power Query parameters

_Parameters (IsParameterQuery = true) - typically used for environment switching or incremental refresh._

| Parameter | Current value |
|---|---|
| ServerName | sql-dev.contoso.local |
| DBName | CLAIMS_DW |
| StartDate | 2024-01-01 |

## Power Query (M) queries

_All queries with their applied steps, transformations, native SQL and full M code._

### Escalations / Loaded table
- **Loads to table:** Escalations
- **Storage mode:** import
- **Sources:** SQL Server / Azure SQL: sql-dev.contoso.local  (parameter ServerName)
- **References queries:** DBName, ServerName
- **Steps:** 1
**Applied steps:**
```
Source  →  Sql.Database
```
- **Database objects:** dbo.usp_GetEscalations
**Native SQL:**
```sql
EXEC dbo.usp_GetEscalations @From = '2024-01-01', @Region = 'EAST'
```
**M code:**
```powerquery
let
    Source = Sql.Database(ServerName, DBName, [Query="EXEC dbo.usp_GetEscalations @From = '2024-01-01', @Region = 'EAST'"])
in
    Source
```

### FactAuth / Loaded table
- **Loads to table:** FactAuth
- **Storage mode:** import
- **Sources:** SQL Server / Azure SQL: sql-dev.contoso.local  (parameter ServerName)
- **References queries:** DBName, ServerName, StartDate, stgProvider
- **Steps:** 4
- **Transformations:** Merge (join), Expand
**Applied steps:**
```
SqlText  →  (expression)
Source  →  Sql.Database
Merged  →  Table.NestedJoin
Expanded  →  Table.ExpandTableColumn
```
- **Database objects:** pa.Authorization, ref.StatusCode
**Native SQL:**
```sql
SELECT a.AuthID, a.MemberID, a.ProviderID, a.ReceivedDate, a.Status, s.StatusDesc AS [Status Desc]
FROM pa.Authorization a WITH (NOLOCK)
LEFT JOIN ref.StatusCode s ON s.StatusCode = a.Status
WHERE a.ReceivedDate >= '2024-01-01' AND s.IsFinal = 1
```
**M code:**
```powerquery
let
    SqlText = "SELECT a.AuthID, a.MemberID, a.ProviderID, a.ReceivedDate, a.Status, s.StatusDesc AS [Status Desc]#(lf)" &
              "FROM pa.Authorization a WITH (NOLOCK)#(lf)" &
              "LEFT JOIN ref.StatusCode s ON s.StatusCode = a.Status#(lf)" &
              "WHERE a.ReceivedDate >= '" & StartDate & "' AND s.IsFinal = 1",
    Source = Sql.Database(ServerName, DBName, [Query=SqlText, CommandTimeout=#duration(0,0,10,0)]),
    Merged = Table.NestedJoin(Source, {"ProviderID"}, stgProvider, {"ProviderID"}, "Prov", JoinKind.LeftOuter),
    Expanded = Table.ExpandTableColumn(Merged, "Prov", {"ProviderName"}, {"ProviderName"})
in
    Expanded
```

### Legacy / Loaded table
- **Loads to table:** Legacy
- **Storage mode:** import
- **Sources:** ODBC (native query): dsn=TeradataHist
- **Steps:** 1
**Applied steps:**
```
Source  →  Odbc.Query
```
- **Database objects:** pa_hist.legacy_codes, pa_hist.code_map
**Native SQL:**
```sql
select l.code, l.descr, count(*) cnt from pa_hist.legacy_codes l, pa_hist.code_map m where l.code = m.code group by l.code, l.descr order by 1
```
**M code:**
```powerquery
let
    Source = Odbc.Query("dsn=TeradataHist", "select l.code, l.descr, count(*) cnt from pa_hist.legacy_codes l, pa_hist.code_map m where l.code = m.code group by l.code, l.descr order by 1")
in
    Source
```

### Members / Loaded table
- **Loads to table:** Members
- **Storage mode:** directQuery
- **Sources:** Snowflake: contoso.snowflakecomputing.com
- **Steps:** 4
**Applied steps:**
```
Source  →  Snowflake.Databases
DB  →  (expression)
Sch  →  (expression)
Tbl  →  (expression)
```
- **Database objects:** CORE.DIM_MEMBER
**M code:**
```powerquery
let
    Source = Snowflake.Databases("contoso.snowflakecomputing.com", "ANALYTICS_WH"),
    DB = Source{[Name="MEMBER_DB",Kind="Database"]}[Data],
    Sch = DB{[Name="CORE",Kind="Schema"]}[Data],
    Tbl = Sch{[Name="DIM_MEMBER",Kind="Table"]}[Data]
in
    Tbl
```

### TAT / Loaded table
- **Loads to table:** TAT
- **Storage mode:** import
- **Sources:** SQL Server / Azure SQL: sql-dev.contoso.local  (parameter ServerName)
- **References queries:** DBName, ServerName
- **Steps:** 2
- **Transformations:** Native query
**Applied steps:**
```
Source  →  Sql.Database
Result  →  Value.NativeQuery
```
- **Database objects:** pa.Decision, pa.Authorization
**Native SQL:**
```sql
WITH d AS (
  SELECT AuthID, DATEDIFF(hour, ReceivedDate, DecisionDate) AS TAT_Hrs, Urgency
  FROM pa.Decision WHERE Decision IS NOT NULL
), agg AS (
  SELECT Urgency, AVG(TAT_Hrs) AS AvgTAT, COUNT(*) AS N FROM d GROUP BY Urgency HAVING COUNT(*) > 10
)
SELECT d.AuthID, d.TAT_Hrs, CASE WHEN d.TAT_Hrs > agg.AvgTAT THEN 'Above avg' ELSE 'Below avg' END AS TAT_Band,
  RANK() OVER (PARTITION BY d.Urgency ORDER BY d.TAT_Hrs DESC) AS TAT_Rank
FROM d INNER JOIN agg ON agg.Urgency = d.Urgency
UNION
SELECT AuthID, NULL, 'Pending', NULL FROM pa.Authorization WHERE Status = 'P'
```
**M code:**
```powerquery
let
    Source = Sql.Database(ServerName, DBName),
    Result = Value.NativeQuery(Source, "WITH d AS (#(lf)  SELECT AuthID, DATEDIFF(hour, ReceivedDate, DecisionDate) AS TAT_Hrs, Urgency#(lf)  FROM pa.Decision WHERE Decision IS NOT NULL#(lf)), agg AS (#(lf)  SELECT Urgency, AVG(TAT_Hrs) AS AvgTAT, COUNT(*) AS N FROM d GROUP BY Urgency HAVING COUNT(*) > 10#(lf))#(lf)SELECT d.AuthID, d.TAT_Hrs, CASE WHEN d.TAT_Hrs > agg.AvgTAT THEN 'Above avg' ELSE 'Below avg' END AS TAT_Band,#(lf)  RANK() OVER (PARTITION BY d.Urgency ORDER BY d.TAT_Hrs DESC) AS TAT_Rank#(lf)FROM d INNER JOIN agg ON agg.Urgency = d.Urgency#(lf)UNION#(lf)SELECT AuthID, NULL, 'Pending', NULL FROM pa.Authorization WHERE Status = 'P'", null, [EnableFolding=true])
in
    Result
```

### Targets / Loaded table
- **Loads to table:** Targets
- **Storage mode:** import
- **Sources:** Excel workbook: C:\Data\Targets.xlsx
- **Steps:** 2
**Applied steps:**
```
Source  →  Excel.Workbook
Sheet  →  (expression)
```
- **Database objects:** Targets
**M code:**
```powerquery
let
    Source = Excel.Workbook(File.Contents("C:\Data\Targets.xlsx"), null, true),
    Sheet = Source{[Item="Targets",Kind="Sheet"]}[Data]
in
    Sheet
```

### ServerName / Parameter
- **Steps:** 0
**M code:**
```powerquery
"sql-dev.contoso.local" meta [IsParameterQuery=true, Type="Text", IsParameterQueryRequired=true]
```

### DBName / Parameter
- **Steps:** 0
**M code:**
```powerquery
"CLAIMS_DW" meta [IsParameterQuery=true, Type="Text", IsParameterQueryRequired=true]
```

### StartDate / Parameter
- **Steps:** 0
**M code:**
```powerquery
"2024-01-01" meta [IsParameterQuery=true, Type="Text", IsParameterQueryRequired=true]
```

### stgProvider / Not loaded / staging
- **Sources:** SQL Server / Azure SQL: sql-dev.contoso.local  (parameter ServerName)
- **References queries:** DBName, ServerName
- **Steps:** 4
- **Transformations:** Row filter
**Applied steps:**
```
Source  →  Sql.Database
dbo_DimProvider  →  (expression)
Item  →  (expression)
Filtered Rows  →  Table.SelectRows
```
- **Database objects:** dbo.DimProvider
**M code:**
```powerquery
let
    Source = Sql.Database(ServerName, DBName),
    dbo_DimProvider = Source{[Schema="dbo",Item="DimProvider"]}[Data],
    #"Filtered Rows" = Table.SelectRows(dbo_DimProvider, each [IsActive] = 1)
in
    #"Filtered Rows"
```


## Source database objects (schema / table)

_Every database object (schema.table / view / procedure / Excel sheet) read by Power Query - from navigation steps in Transform Data and from the FROM/JOIN clauses of native SQL._

| Query | Loads to table | Connector | Server | Database | Schema | Object | Object type | Alias | Accessed via | Table hints |
|---|---|---|---|---|---|---|---|---|---|---|
| Escalations | Escalations | SQL Server / Azure SQL | sql-dev.contoso.local  (parameter ServerName) | CLAIMS_DW  (parameter DBName) | dbo | usp_GetEscalations | Stored procedure |  | Native SQL - EXEC |  |
| FactAuth | FactAuth | SQL Server / Azure SQL | sql-dev.contoso.local  (parameter ServerName) | CLAIMS_DW  (parameter DBName) | pa | Authorization | Table/View | a | Native SQL - FROM (Main query) | NOLOCK |
| FactAuth | FactAuth | SQL Server / Azure SQL | sql-dev.contoso.local  (parameter ServerName) | CLAIMS_DW  (parameter DBName) | ref | StatusCode | Table/View | s | Native SQL - LEFT JOIN (Main query) |  |
| Legacy | Legacy | ODBC (native query) | dsn=TeradataHist |  | pa_hist | legacy_codes | Table/View | l | Native SQL - FROM (Main query) |  |
| Legacy | Legacy | ODBC (native query) | dsn=TeradataHist |  | pa_hist | code_map | Table/View | m | Native SQL - FROM (comma join) (Main query) |  |
| Members | Members | Snowflake | contoso.snowflakecomputing.com | MEMBER_DB | CORE | DIM_MEMBER | Table |  | Navigation (query can fold) |  |
| TAT | TAT | SQL Server / Azure SQL | sql-dev.contoso.local  (parameter ServerName) | CLAIMS_DW  (parameter DBName) | pa | Decision | Table/View |  | Native SQL - FROM (CTE d) |  |
| TAT | TAT | SQL Server / Azure SQL | sql-dev.contoso.local  (parameter ServerName) | CLAIMS_DW  (parameter DBName) | pa | Authorization | Table/View |  | Native SQL - FROM (Main query (part 2)) |  |
| Targets | Targets | Excel workbook | C:\Data\Targets.xlsx |  |  | Targets | Sheet |  | Navigation (query can fold) |  |
| stgProvider |  | SQL Server / Azure SQL | sql-dev.contoso.local  (parameter ServerName) | CLAIMS_DW  (parameter DBName) | dbo | DimProvider | Table/View |  | Navigation (query can fold) |  |

## SQL tables & attributes

_Every distinct table / view referenced in native SQL (across all queries). Expand a table to see each attribute (column) the SQL takes from it, how it is used (selected, join key, filter, group by, sort, calculation), the name it is returned as and the model column it lands in._

### pa_hist.code_map
- **Object type:** Table/View
- **Attributes:** 1
- **Used by queries:** Legacy
- **Aliases in SQL:** m
- **Connector:** ODBC (native query)
- **Server:** dsn=TeradataHist

| Attribute | How it is used | Returned as | Lands in model column | Query | Where in SQL | Details |
|---|---|---|---|---|---|---|
| code | Filter (WHERE) |  |  | Legacy | Main query | l.code = m.code |

### pa_hist.legacy_codes
- **Object type:** Table/View
- **Attributes:** 2
- **Used by queries:** Legacy
- **Aliases in SQL:** l
- **Connector:** ODBC (native query)
- **Server:** dsn=TeradataHist

| Attribute | How it is used | Returned as | Lands in model column | Query | Where in SQL | Details |
|---|---|---|---|---|---|---|
| code | Selected, Filter (WHERE), Group by, Returned to Power BI | code | Legacy[Code] | Legacy | Main query | as code<br>l.code = m.code<br>l.code |
| descr | Selected, Group by, Returned to Power BI | descr |  | Legacy | Main query | as descr<br>l.descr |

### CLAIMS_DW  (parameter DBName).pa.Authorization
- **Object type:** Table/View
- **Attributes:** 5
- **Used by queries:** FactAuth, TAT
- **Aliases in SQL:** a
- **Table hints:** NOLOCK
- **Connector:** SQL Server / Azure SQL
- **Server:** sql-dev.contoso.local  (parameter ServerName)

| Attribute | How it is used | Returned as | Lands in model column | Query | Where in SQL | Details |
|---|---|---|---|---|---|---|
| AuthID | Selected, Returned to Power BI | AuthID | FactAuth[AuthID] | FactAuth, TAT | Main query, Main query (part 2) | as AuthID |
| MemberID | Selected, Returned to Power BI | MemberID |  | FactAuth | Main query | as MemberID |
| ProviderID | Selected, Returned to Power BI | ProviderID | FactAuth[ProviderID] | FactAuth | Main query | as ProviderID |
| ReceivedDate | Selected, Filter (WHERE), Returned to Power BI | ReceivedDate |  | FactAuth | Main query | as ReceivedDate<br>a.ReceivedDate >= '2024-01-01' |
| Status | Selected, Join key, Returned to Power BI, Filter (WHERE) | Status |  | FactAuth, TAT | Main query, Main query (part 2) | as Status<br>LEFT JOIN ref.StatusCode ON s.StatusCode = a.Status<br>Status = 'P' |

### CLAIMS_DW  (parameter DBName).pa.Decision
- **Object type:** Table/View
- **Attributes:** 4
- **Used by queries:** TAT
- **Connector:** SQL Server / Azure SQL
- **Server:** sql-dev.contoso.local  (parameter ServerName)

| Attribute | How it is used | Returned as | Lands in model column | Query | Where in SQL | Details |
|---|---|---|---|---|---|---|
| AuthID | Selected, Returned to Power BI | AuthID | TAT[AuthID] | TAT | CTE d, Main query (part 1) | as AuthID |
| DecisionDate | Used in calculation, Feeds calculated output | TAT_Hrs, TAT_Band, TAT_Rank |  | TAT | CTE d, Main query (part 1) | TAT_Hrs = DATEDIFF(hour, ReceivedDate, DecisionDate) |
| ReceivedDate | Used in calculation, Feeds calculated output | TAT_Hrs, TAT_Band, TAT_Rank |  | TAT | CTE d, Main query (part 1) | TAT_Hrs = DATEDIFF(hour, ReceivedDate, DecisionDate) |
| Urgency | Selected, Feeds calculated output | TAT_Rank |  | TAT | CTE d, Main query (part 1) | as Urgency |

### CLAIMS_DW  (parameter DBName).ref.StatusCode
- **Object type:** Table/View
- **Attributes:** 3
- **Used by queries:** FactAuth
- **Aliases in SQL:** s
- **Connector:** SQL Server / Azure SQL
- **Server:** sql-dev.contoso.local  (parameter ServerName)

| Attribute | How it is used | Returned as | Lands in model column | Query | Where in SQL | Details |
|---|---|---|---|---|---|---|
| IsFinal | Filter (WHERE) |  |  | FactAuth | Main query | s.IsFinal = 1 |
| StatusCode | Join key |  |  | FactAuth | Main query | LEFT JOIN ref.StatusCode ON s.StatusCode = a.Status |
| StatusDesc | Selected, Returned to Power BI | Status Desc |  | FactAuth | Main query | as Status Desc |


## Native SQL queries

_Each SQL statement written inside Transform Data (Sql.Database [Query=], Value.NativeQuery, ODBC/OLE DB), decomposed into tables, joins, filters, grouping, columns and logic, with a complexity rating and review notes._

### Escalations / Escalations
- **Connector:** SQL Server / Azure SQL
- **Server:** sql-dev.contoso.local  (parameter ServerName)
- **Database:** CLAIMS_DW  (parameter DBName)
- **Passed via:** Sql.Database [Query=...]
- **Statement(s):** EXEC dbo.usp_GetEscalations
- **Complexity:** ★★☆☆☆ Low
- **Score:** 3
- **Logic summary:** Executes stored procedure dbo.usp_GetEscalations - the logic lives in the database.
- **Joins:** 0
- **Subqueries:** 0
- **Output columns:** 0
- **CASE expressions:** 0
- **Window functions:** 0
**Parameters / dynamic parts:**
```
@From
@Region
```
- **Issues:** [Medium] Stored procedure call (dbo.usp_GetEscalations) - its logic is NOT visible in Power BI; document it from the database
**SQL (formatted):**
```sql
EXEC dbo.usp_GetEscalations @From = '2024-01-01', @Region = 'EAST'
```

### FactAuth / FactAuth
- **Connector:** SQL Server / Azure SQL
- **Server:** sql-dev.contoso.local  (parameter ServerName)
- **Database:** CLAIMS_DW  (parameter DBName)
- **Passed via:** Sql.Database [Query=...]
- **Statement(s):** SELECT
- **Complexity:** ★☆☆☆☆ Very Low
- **Score:** 2.2
- **Logic summary:** Returns 6 column(s) from pa.Authorization (a); LEFT JOIN ref.StatusCode AS s ON s.StatusCode = a.Status; filtered where a.ReceivedDate >= '2024-01-01' AND s.IsFinal = 1.
- **Tables / views:** pa.Authorization, ref.StatusCode
- **Joins:** 1
- **Subqueries:** 0
- **Output columns:** 6
**Filters (WHERE / HAVING):**
```
[Main query] WHERE: a.ReceivedDate >= '2024-01-01'
[Main query] WHERE: s.IsFinal = 1
```
- **CASE expressions:** 0
- **Window functions:** 0
- **Parameters / dynamic parts:** StartDate = 2024-01-01
**Issues:**
```
[Medium] NOLOCK / READ UNCOMMITTED - can return dirty or duplicate rows
[Medium] LEFT JOIN to 's' is turned into an INNER JOIN by WHERE s.IsFinal = 1 - move the condition into the ON clause if unmatched rows must be kept
```
**SQL (formatted):**
```sql
SELECT a.AuthID, a.MemberID, a.ProviderID, a.ReceivedDate, a.Status, s.StatusDesc AS [Status Desc]
FROM pa.Authorization a WITH (NOLOCK)
LEFT JOIN ref.StatusCode s ON s.StatusCode = a.Status
WHERE a.ReceivedDate >= '2024-01-01' AND s.IsFinal = 1
```

### Legacy / Legacy
- **Connector:** ODBC (native query)
- **Server:** dsn=TeradataHist
- **Passed via:** Odbc.Query
- **Statement(s):** SELECT
- **Complexity:** ★☆☆☆☆ Very Low
- **Score:** 2.6
- **Logic summary:** Returns 3 column(s) from pa_hist.legacy_codes (l); Comma join (implicit - condition in WHERE) pa_hist.code_map AS m; filtered where l.code = m.code; grouped by l.code, l.descr.
- **Tables / views:** pa_hist.legacy_codes, pa_hist.code_map
- **Joins:** 1
- **Subqueries:** 0
- **Output columns:** 3
- **Filters (WHERE / HAVING):** [Main query] WHERE: l.code = m.code
**Group by:**
```
Main query: l.code
Main query: l.descr
```
- **Order by:** 1
- **CASE expressions:** 0
- **Window functions:** 0
- **Functions used:** COUNT
**Issues:**
```
[Low] Old-style comma joins - join conditions live in WHERE; rewrite with explicit JOIN ... ON
[Info] ORDER BY in an import query has no effect on the model - remove to save database work
```
**SQL (formatted):**
```sql
select l.code, l.descr, count(*) cnt
FROM pa_hist.legacy_codes l, pa_hist.code_map m
WHERE l.code = m.code
GROUP BY l.code, l.descr
ORDER BY 1
```

### TAT / TAT
- **Connector:** SQL Server / Azure SQL
- **Server:** sql-dev.contoso.local  (parameter ServerName)
- **Database:** CLAIMS_DW  (parameter DBName)
- **Passed via:** Value.NativeQuery
- **Statement(s):** WITH
- **Complexity:** ★★★☆☆ Medium
- **Score:** 8
- **Logic summary:** Returns 4 column(s) from d, pa.Authorization; INNER JOIN agg ON agg.Urgency = d.Urgency; filtered where Status = 'P'; built on CTE(s): d, agg; combined with UNION.
- **Tables / views:** pa.Decision, pa.Authorization
- **Joins:** 1
- **CTEs:** d, agg
- **Subqueries:** 0
- **Output columns:** 4
**Filters (WHERE / HAVING):**
```
[CTE d] WHERE: Decision IS NOT NULL
[CTE agg] HAVING: COUNT(*) > 10
[Main query (part 2)] WHERE: Status = 'P'
```
- **Group by:** CTE agg: Urgency
- **Set operations:** UNION
- **CASE expressions:** 1
- **Window functions:** 1
- **Functions used:** COUNT x2, DATEDIFF, AVG, RANK
- **Issues:** [Info] UNION (without ALL) removes duplicates - use UNION ALL if duplicates are impossible (faster)
**SQL (formatted):**
```sql
WITH d AS (
  SELECT AuthID, DATEDIFF(hour, ReceivedDate, DecisionDate) AS TAT_Hrs, Urgency
  FROM pa.Decision WHERE Decision IS NOT NULL
), agg AS (
  SELECT Urgency, AVG(TAT_Hrs) AS AvgTAT, COUNT(*) AS N FROM d GROUP BY Urgency HAVING COUNT(*) > 10
)
SELECT d.AuthID, d.TAT_Hrs, CASE WHEN d.TAT_Hrs > agg.AvgTAT THEN 'Above avg' ELSE 'Below avg' END AS TAT_Band,
  RANK() OVER (PARTITION BY d.Urgency ORDER BY d.TAT_Hrs DESC) AS TAT_Rank
FROM d INNER JOIN agg ON agg.Urgency = d.Urgency
UNION
SELECT AuthID, NULL, 'Pending', NULL FROM pa.Authorization WHERE Status = 'P'
```


## Native SQL - output columns & lineage

_Every column returned by native SQL: its expression, logic type and the base table columns it comes from (resolved through CTEs and derived tables)._

| Query | Output column | Logic type | SQL expression | Direct source | Base table column(s) |
|---|---|---|---|---|---|
| FactAuth | AuthID | Direct column | a.AuthID | pa.Authorization.AuthID | pa.Authorization.AuthID |
| FactAuth | MemberID | Direct column | a.MemberID | pa.Authorization.MemberID | pa.Authorization.MemberID |
| FactAuth | ProviderID | Direct column | a.ProviderID | pa.Authorization.ProviderID | pa.Authorization.ProviderID |
| FactAuth | ReceivedDate | Direct column | a.ReceivedDate | pa.Authorization.ReceivedDate | pa.Authorization.ReceivedDate |
| FactAuth | Status | Direct column | a.Status | pa.Authorization.Status | pa.Authorization.Status |
| FactAuth | Status Desc | Direct column | s.StatusDesc | ref.StatusCode.StatusDesc | ref.StatusCode.StatusDesc |
| Legacy | code | Direct column | l.code | pa_hist.legacy_codes.code | pa_hist.legacy_codes.code |
| Legacy | descr | Direct column | l.descr | pa_hist.legacy_codes.descr | pa_hist.legacy_codes.descr |
| Legacy | cnt | Aggregate | count(*) |  |  |
| TAT | AuthID | Direct column | d.AuthID | d.AuthID | pa.Decision.AuthID |
| TAT | TAT_Hrs | Direct column | d.TAT_Hrs | d.TAT_Hrs | pa.Decision.ReceivedDate, pa.Decision.DecisionDate |
| TAT | TAT_Band | CASE logic | CASE WHEN d.TAT_Hrs > agg.AvgTAT THEN 'Above avg' ELSE 'Below avg' END | d.TAT_Hrs, agg.AvgTAT | pa.Decision.ReceivedDate, pa.Decision.DecisionDate |
| TAT | TAT_Rank | Window calculation | RANK() OVER (PARTITION BY d.Urgency ORDER BY d.TAT_Hrs DESC) | d.Urgency, d.TAT_Hrs | pa.Decision.Urgency, pa.Decision.ReceivedDate, pa.Decision.DecisionDate |

## Tables

_Tables with their role in the star schema, storage mode and upstream source._

### Escalations / Disconnected
- **Storage mode:** import
- **Partition type:** m
- **Columns:** 1
- **Calculated columns:** 0
- **Measures:** 0
- **Hierarchies:** 0
- **Source(s):** SQL Server / Azure SQL: sql-dev.contoso.local  (parameter ServerName)
- **Source objects:** dbo.usp_GetEscalations

### FactAuth / Fact
- **Storage mode:** import
- **Partition type:** m
- **Columns:** 2
- **Calculated columns:** 0
- **Measures:** 1
- **Hierarchies:** 0
- **Source(s):** SQL Server / Azure SQL: sql-dev.contoso.local  (parameter ServerName)
- **Source objects:** pa.Authorization, ref.StatusCode, dbo.DimProvider

### Legacy / Disconnected
- **Storage mode:** import
- **Partition type:** m
- **Columns:** 1
- **Calculated columns:** 0
- **Measures:** 0
- **Hierarchies:** 0
- **Source(s):** ODBC (native query): dsn=TeradataHist
- **Source objects:** pa_hist.legacy_codes, pa_hist.code_map

### Members / Disconnected
- **Storage mode:** directQuery
- **Partition type:** m
- **Columns:** 1
- **Calculated columns:** 0
- **Measures:** 0
- **Hierarchies:** 0
- **Source(s):** Snowflake: contoso.snowflakecomputing.com
- **Source objects:** CORE.DIM_MEMBER

### TAT / Dimension
- **Storage mode:** import
- **Partition type:** m
- **Columns:** 1
- **Calculated columns:** 0
- **Measures:** 0
- **Hierarchies:** 0
- **Source(s):** SQL Server / Azure SQL: sql-dev.contoso.local  (parameter ServerName)
- **Source objects:** pa.Decision, pa.Authorization

### Targets / Disconnected
- **Storage mode:** import
- **Partition type:** m
- **Columns:** 1
- **Calculated columns:** 0
- **Measures:** 0
- **Hierarchies:** 0
- **Source(s):** Excel workbook: C:\Data\Targets.xlsx
- **Source objects:** Targets


## Columns

_All columns incl. calculated columns and their DAX._

### Escalations / CaseID
- **Type:** Data
- **Data type:** string
- **Source column:** CaseID
- **Used in visuals/filters:** 0

### FactAuth / AuthID
- **Type:** Data
- **Data type:** int64
- **Source column:** AuthID
- **Used in visuals/filters:** 0

### FactAuth / ProviderID
- **Type:** Data
- **Data type:** int64
- **Source column:** ProviderID
- **Used in visuals/filters:** 0

### Legacy / Code
- **Type:** Data
- **Data type:** string
- **Source column:** code
- **Used in visuals/filters:** 0

### Members / MemberID
- **Type:** Data
- **Data type:** int64
- **Source column:** MEMBER_ID
- **Used in visuals/filters:** 0

### TAT / AuthID
- **Type:** Data
- **Data type:** int64
- **Source column:** AuthID
- **Used in visuals/filters:** 0

### Targets / Target
- **Type:** Data
- **Data type:** double
- **Source column:** Target
- **Used in visuals/filters:** 0


## Measures (DAX)

_Every measure with complexity rating, detected patterns, dependency chain and source-to-measure lineage._

### FactAuth / Total Auths
- **Origin:** Model
- **Complexity:** ★☆☆☆☆ Very Low
- **Score:** 1.3
**DAX:**
```dax
COUNTROWS(FactAuth)
```
- **Dependency depth:** 0
- **Used in visuals/filters:** 0


## Native SQL - joins

_Joins written inside native SQL, with join keys and the full ON condition._

| Query | Where in SQL | Join type | Left side | Right side | Join keys | Full ON condition |
|---|---|---|---|---|---|---|
| FactAuth | Main query | LEFT JOIN | pa.Authorization a | ref.StatusCode AS s | s.StatusCode = a.Status | s.StatusCode = a.Status |
| Legacy | Main query | Comma join (implicit - condition in WHERE) | pa_hist.legacy_codes l | pa_hist.code_map AS m |  |  |
| TAT | Main query (part 1) | INNER JOIN | d | agg | agg.Urgency = d.Urgency | agg.Urgency = d.Urgency |

## Relationships (model joins)

_Physical relationships = the joins the engine applies automatically. 'From' is the many side._

| From (many side) | To (one side) | Cardinality | Cross-filter | Active | Activated by USERELATIONSHIP | Security filter | Join meaning |
|---|---|---|---|---|---|---|---|
| FactAuth[AuthID] | TAT[AuthID] | Many-to-one (*:1) | Single | Yes |  |  | Filters flow from TAT to FactAuth |

## Joins in Power Query & DAX

_Joins that happen outside model relationships: Power Query merges/appends and DAX lookups / virtual relationships (RELATED, LOOKUPVALUE, TREATAS, USERELATIONSHIP, CROSSFILTER, NATURAL*JOIN)._

| Query | Layer | Type | Left | Left keys | Right | Right keys | Join kind |
|---|---|---|---|---|---|---|---|
| FactAuth | Power Query | Merge (Table.NestedJoin) | Source | {"ProviderID"} | stgProvider | {"ProviderID"} | LeftOuter |
| FactAuth | Native SQL (database) | LEFT JOIN | pa.Authorization a | s.StatusCode = a.Status | ref.StatusCode AS s |  | s.StatusCode = a.Status |
| Legacy | Native SQL (database) | Comma join (implicit - condition in WHERE) | pa_hist.legacy_codes l |  | pa_hist.code_map AS m |  |  |
| TAT | Native SQL (database) | INNER JOIN | d | agg.Urgency = d.Urgency | agg |  | agg.Urgency = d.Urgency |

## Native SQL - filters

_WHERE / HAVING / QUALIFY conditions applied in the database before data reaches Power BI._

| Query | Where in SQL | Clause | Condition |
|---|---|---|---|
| FactAuth | Main query | WHERE | a.ReceivedDate >= '2024-01-01' |
| FactAuth | Main query | WHERE | s.IsFinal = 1 |
| Legacy | Main query | WHERE | l.code = m.code |
| TAT | CTE d | WHERE | Decision IS NOT NULL |
| TAT | CTE agg | HAVING | COUNT(*) > 10 |
| TAT | Main query (part 2) | WHERE | Status = 'P' |

## Findings & recommendations

_Automatic best-practice review with a mitigation for each item._

| Severity | Area | Finding | Object | Recommendation |
|---|---|---|---|---|
| Medium | Data | Local / network file path in source | Targets | Local paths break scheduled refresh in the Service. Move the file to SharePoint/OneDrive or use a gateway + parameter. |
| Medium | SQL | Stored procedure call (dbo.usp_GetEscalations) - its logic is NOT visible in Power BI; document it from the database | Escalations | Review the native query (see 'Native SQL queries'). |
| Medium | SQL | NOLOCK / READ UNCOMMITTED - can return dirty or duplicate rows | FactAuth | Review the native query (see 'Native SQL queries'). |
| Medium | SQL | LEFT JOIN to 's' is turned into an INNER JOIN by WHERE s.IsFinal = 1 - move the condition into the ON clause if unmatched rows must be kept | FactAuth | Review the native query (see 'Native SQL queries'). |
| Low | DAX | 1 measures have no format string | Total Auths | Set format strings so every visual shows consistent units. |
| Low | SQL | Old-style comma joins - join conditions live in WHERE; rewrite with explicit JOIN ... ON | Legacy | Review the native query (see 'Native SQL queries'). |
| Info | Data | Power Query steps after a native SQL query | FactAuth | Steps after a native query usually do not fold back to the database. Keep transformations in the SQL, or use Value.NativeQuery(..., [EnableFolding=true]) where the connector supports it. |
| Info | Data | Server name hard-coded | Members | Use Power Query parameters for server/database to switch Dev/Test/Prod easily. |
| Info | Governance | 1 of 1 measures have no description |  | Descriptions surface as tooltips in the field list and in Copilot - add business definitions. |
| Info | Model | Table has no relationships | Escalations | Fine for slicer/parameter tables; otherwise it will not filter anything - check whether a relationship is missing. |
| Info | Model | Table has no relationships | Legacy | Fine for slicer/parameter tables; otherwise it will not filter anything - check whether a relationship is missing. |
| Info | Model | Table has no relationships | Members | Fine for slicer/parameter tables; otherwise it will not filter anything - check whether a relationship is missing. |
| Info | Model | Table has no relationships | Targets | Fine for slicer/parameter tables; otherwise it will not filter anything - check whether a relationship is missing. |
| Info | Model | Composite model (directQuery, import) |  | Check relationships between storage modes (limited relationships) and aggregation tables. |
| Info | SQL | ORDER BY in an import query has no effect on the model - remove to save database work | Legacy | Review the native query (see 'Native SQL queries'). |
| Info | SQL | UNION (without ALL) removes duplicates - use UNION ALL if duplicates are impossible (faster) | TAT | Review the native query (see 'Native SQL queries'). |

## Performance scorecard (which area needs improvement)

_Each area starts at 100 and loses points per issue (High 15, Medium 7, Low 3). Lowest scores = where to focus. No execution timings were supplied - scores are based on the report's design. Add a Performance Analyzer export (--perf) for measured times._

| Area | Score /100 | Status | Items | Biggest issue | Do this first |
|---|---|---|---|---|---|
| Data source & native SQL | 80 | Good | 4 | Escalations: Stored procedure call (dbo.usp_GetEscalations) | Stored procedures / temp-table batches never fold and block incremental refresh. Replace with a view or a persisted table (or a dataflow) and select from it. |
| Power Query (refresh) | 68 | Needs attention | 4 | FactAuth: Fact table(s) are fully reloaded on every refresh (no RangeStart/RangeEnd parameters) | Configure incremental refresh: add RangeStart/RangeEnd parameters, filter the date column with them (must fold), then set the policy on the table (e.g. keep 3 … |
| Semantic model | 85 | Good | 1 | Members: 1 DirectQuery table(s) - every visual sends SQL to the source at view time | Import small dimensions or set them to Dual; add an Import aggregation table for the big fact; enable 'query reduction' (Apply buttons on slicers/filters); lim… |
| DAX measures | 100 | Good | 0 | - | - |
| Report pages & visuals | 100 | Good | 0 | - | - |
| Filters & slicers | 100 | Good | 0 | - | - |
| Parameters & refresh setup | 97 | Good | 1 | Development: No 'row limit / dev mode' parameter | Optional: a RowLimit parameter used as TOP (@RowLimit) / Table.FirstN in DEV keeps Desktop fast while you build. |
| Measured execution |  | Not measured | 0 | No Performance Analyzer file supplied | Record the report with Performance analyzer and re-run with --perf <file>.json |

## Performance optimisation plan

_Prioritised, specific optimisation techniques derived from the native SQL, Power Query, semantic model, DAX, visuals, filters and parameters (plus measured timings when supplied). P1 = high impact for reasonable effort._

| # | Priority | Area | Object | What we found | Optimisation technique | Expected impact | Effort |
|---|---|---|---|---|---|---|---|
| 1 | P1 - do first | Power Query (refresh) | FactAuth | Fact table(s) are fully reloaded on every refresh (no RangeStart/RangeEnd parameters) | Configure incremental refresh: add RangeStart/RangeEnd parameters, filter the date column with them (must fold), then set the policy on the table (e.g. keep 3 years, refresh last 7 days). | High | Medium |
| 2 | P1 - do first | Semantic model | Members | 1 DirectQuery table(s) - every visual sends SQL to the source at view time | Import small dimensions or set them to Dual; add an Import aggregation table for the big fact; enable 'query reduction' (Apply buttons on slicers/filters); limit visuals per page; make sure the source is indexed. | High | Medium |
| 3 | P2 - next | Power Query (refresh) | FactAuth | 2 applied steps after a native SQL query | Steps after a native query do not fold, so Power BI does the work in memory. Move these transformations into the SQL, or use Value.NativeQuery(..., [EnableFolding=true]). | Medium | Low |
| 4 | P3 - when time allows | Data source & native SQL | Escalations | Stored procedure call (dbo.usp_GetEscalations) | Stored procedures / temp-table batches never fold and block incremental refresh. Replace with a view or a persisted table (or a dataflow) and select from it. | Medium | Medium |
| 5 | P3 - when time allows | Data source & native SQL | TAT | One of the heaviest native queries (complexity score 8.0) | Run it in SSMS / your SQL tool with SET STATISTICS IO, TIME ON and the actual execution plan; add missing indexes or move it into a database view owned by the data team. | Medium | Medium |
| 6 | P3 - when time allows | Power Query (refresh) | FactAuth | Merge Source with stgProvider (LeftOuter join) | If both sides come from the same database, do the join in SQL / a view so it folds. If the merge only brings in descriptive columns, keep the tables separate and use a model relationship instead. | Medium | Medium |
| 7 | P3 - when time allows | Data source & native SQL | Legacy | ORDER BY in an import query | Remove it - the model does not keep row order. | Low | Low |
| 8 | P3 - when time allows | Data source & native SQL | TAT | UNION removes duplicates (extra sort) | Use UNION ALL when the parts cannot overlap. | Low | Low |
| 9 | P3 - when time allows | Parameters & refresh setup | Development | No 'row limit / dev mode' parameter | Optional: a RowLimit parameter used as TOP (@RowLimit) / Table.FirstN in DEV keeps Desktop fast while you build. | Low | Low |
| 10 | P3 - when time allows | Power Query (refresh) | Targets | File-based source (Excel workbook) | Files are parsed in full on every refresh. For large/shared files stage them once in a dataflow or a database table. | Low | Medium |