# ExcelSqlCli

ExcelSqlCli is a Windows command-line tool that treats a folder of Excel workbooks as a lightweight database.

Each worksheet is treated as a table. By default, row 1 is the header row, rows 1-3 are not treated as data, and data starts at row 4.

## Features

- Query `.xlsx` and `.xls` files with SQL-like syntax.
- Recursively scan all Excel files under a folder.
- Treat each worksheet as a table.
- Select, insert, update, and delete rows.
- Join worksheets with `JOIN ... ON ...`.
- Inspect available tables and columns.
- Configure the header row and data start row.
- Stop reading columns at the first empty header cell.
- Ignore empty data rows.
- Tolerate invalid cell values when possible and report warnings to stderr.
- Ignore temporary Excel lock files named `~$*.xls*`.
- Ignore Unity sidecar files such as `*.xlsx.meta` when scanning project config folders.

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

## Reading Rules

Default reading rules:

- Header row: row `1`.
- Data start row: row `4`.
- Rows before the data start row are ignored as data.
- Column width stops at the first empty header cell.
- Empty data rows are ignored.
- Invalid or unreadable cells are converted to empty strings when possible, with a warning printed to stderr.

Customize the header row and data start row:

```powershell
ExcelSqlCli -d "C:\Data" -q "select * from Users" --header-row 1 --data-row 4
```

Use `--skip-rows` as a shortcut for setting the first data row:

```powershell
ExcelSqlCli -d "C:\Data" -q "select * from Users" --skip-rows 3
```

`--skip-rows 3` means the first 3 rows are not data and data starts at row 4.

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

Unicode symbols supported by Excel sheet names can be used directly, including full-width parentheses:

```sql
describe Data上报事件.系统ID及活跃事件描述表（joytycoon）
```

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
select * from Users where Name like 'Tom%'
select Id, Name from Users where Name like 'Tom%' order by Id desc, Name asc
```

`WHERE` currently supports a single condition with these operators:

- `=`
- `!=`
- `<>`
- `>`
- `>=`
- `<`
- `<=`
- `LIKE`（`%` 匹配任意长度文本，`_` 匹配单个字符）

Numeric values are compared as numbers when possible. Otherwise, values are compared as case-insensitive strings.

`ORDER BY` is available for `SELECT` after the optional `WHERE` clause. Separate multiple fields with commas; use `ASC` (the default) or `DESC` for each field. Sorting occurs before selecting output columns, so the sort field does not need to appear in `SELECT`.

Wrap column names containing spaces or symbols in square brackets:

```sql
select [系统/玩法 ID], [系统/玩法 名称]
from 系统ID及活跃事件描述表（joytycoon）
where [系统/玩法 ID] = 11
```

Formula cells are evaluated when a worksheet is read, rather than relying on potentially stale cached values stored in the workbook.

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
insert into Users (Id, Name, Age) values (2, 'Jerry', 20) at row 4
```

Columns must already exist in the header row.

Use the optional `AT ROW <row number>` clause to insert at a specific Excel row. Existing rows at and below that position are shifted down. The row number cannot be before the configured data start row or after the current append position. Without `AT ROW`, the row is appended as before.

Each inserted cell inherits the style of the nearest existing data cell in the same column, including its horizontal and vertical alignment. When inserting at a specific row, the original cell shifted below that row is preferred; when appending, the previous data cell is used. If the column has no existing data cell, the header cell provides the fallback style.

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
- `LIKE` filtering and `ORDER BY` sorting.
- `JOIN` between item config and sprite config.
- `INSERT`, `UPDATE`, and `DELETE` against a temporary workbook copy.

## Limitations

- The SQL-like parser is intentionally small and does not implement full SQL.
- `WHERE` supports one condition only.
- Joins are equality inner joins only.
- Workbook formatting and formulas are not the focus of this tool.
- Invalid cells are reported as warnings and read as empty strings when they cannot be safely converted.
