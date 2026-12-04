# Demo project (synthetic)

A small Power BI Project (TMDL) built only to demonstrate the documenter. All server, database,
table and file names are fictitious ("Contoso").

It contains:
- SQL Server native query assembled from Power Query parameters, with a LEFT JOIN and NOLOCK hint
- `Value.NativeQuery` with CTEs, window functions, CASE and UNION
- A stored procedure call, an ODBC query with comma joins
- Snowflake and SQL Server navigation steps, an Excel sheet source, and a Power Query merge

Run:
```bash
python pbi_documenter.py examples/demo_project/Demo.pbip
```
