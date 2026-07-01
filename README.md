# ExcelSqlCli

ExcelSqlCli is a Windows command-line tool that treats a folder of Excel workbooks as a lightweight database.

Each worksheet is treated as a table. The first row is the header row, and all following non-empty rows are data rows.

## Features

- Query `.xlsx` and `.xls` files with SQL-like syntax.
- Recursively scan all Excel files under a folder.
- Treat each worksheet as a table.
- Select, insert, update, and delete rows.
- Join worksheets with `JOIN ... ON ...`.
- Inspect available tables and columns.
- Ignore temporary Excel lock files named `~$*.xls*`.

## Requirements

- .NET 9 SDK for building from source.
- Windows is recommended for the published `.exe` workflow.

## Build

```powershell
dotnet build
```

## Publish A Single EXE

```powershell
dotnet publish -c Release -r win-x64 --self-contained true /p:PublishSingleFile=true /p:PublishTrimmed=false
```

The published executable is generated under:

```text
bin\Release\net9.0\win-x64\publish\ExcelSqlCli.exe
```

## Usage

```powershell
ExcelSqlCli --dir "C:\Data" --query "show tables"
```

Short options are also supported:

```powershell
ExcelSqlCli -d "C:\Data" -q "select * from Users where Name = 'Tom'"
```

## Table Names

Use a sheet name when it is unique across the scanned folder:

```sql
select * from Users
```

Use `FileName.SheetName` when there are duplicate sheet names or when you want to be explicit:

```sql
select * from Sales.Users
```

The file name does not include the extension.

## Inspect Tables

List all discovered worksheets:

```sql
show tables
```

Describe columns in a table:

```sql
describe Users
describe ItemConfig.GameItemConfig
```

## Select

```sql
select * from Users
select Id, Name from Users where Name = 'Tom'
select * from Sales.Users where Amount >= 100
```

`WHERE` currently supports a single condition with these operators:

- `=`
- `!=`
- `<>`
- `>`
- `>=`
- `<`
- `<=`

Numeric values are compared as numbers when possible. Otherwise, values are compared as case-insensitive strings.

## Join

ExcelSqlCli supports inner joins with `JOIN ... ON ...`:

```sql
select i.Id, i.Name, s.Sprite
from ItemConfig.GameItemConfig i
join ItemSpriteConfig.GameItemSpriteConfig s on i.Id = s.Id
where i.Id = 1
```

Notes:

- Multiple joins can be chained.
- Table aliases are supported.
- Use qualified columns such as `i.Id` and `s.Sprite` when joining tables that may share column names.
- Joins currently support equality only: `join TableB b on a.Id = b.Id`.

## Insert

```sql
insert into Users (Id, Name, Age) values (1, 'Tom', 18)
```

Columns must already exist in the header row.

## Update

```sql
update Users set Name = 'Jerry', Age = 20 where Id = 1
```

If `WHERE` is omitted, all data rows in the table are updated.

## Delete

```sql
delete from Users where Id = 1
```

If `WHERE` is omitted, all data rows are deleted and the header row is preserved.

## Safety

For write operations, copy important workbooks first unless you intentionally want to modify the source files.

The ProjectN integration test script follows this rule: read-only tests query the original workbooks, while insert/update/delete tests run against a temporary copy.

## ProjectN-Config Test Script

The repository includes a PowerShell test script:

```powershell
./tests/ProjectNConfig.Tests.ps1 -ConfigPath "C:\Path\To\ProjectN-Config\Origin\TestConfig"
```

If your local ProjectN-Config folder is located at `E:\Projects\ProjectN-Config\Origin\TestConfig`, the script can discover it automatically:

```powershell
./tests/ProjectNConfig.Tests.ps1
```

The script covers:

- Recursive table scanning.
- Table description.
- Basic `SELECT`.
- `JOIN` between item config and sprite config.
- `INSERT`, `UPDATE`, and `DELETE` against a temporary workbook copy.

## Limitations

- The SQL-like parser is intentionally small and does not implement full SQL.
- `WHERE` supports one condition only.
- Joins are equality inner joins only.
- Workbook formatting and formulas are not the focus of this tool.
