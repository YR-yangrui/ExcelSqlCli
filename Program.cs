using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using NPOI.SS.UserModel;
using NPOI.XSSF.UserModel;
using NPOI.HSSF.UserModel;

Console.OutputEncoding = Encoding.UTF8;

try
{
    var options = CliOptions.Parse(args);
    if (options.ShowHelp)
    {
        Usage.Print();
        return 0;
    }

    if (string.IsNullOrWhiteSpace(options.Folder) || string.IsNullOrWhiteSpace(options.Sql))
    {
        Usage.Print();
        return 1;
    }

    var database = new ExcelDatabase(options.Folder, options.ReadOptions);
    var command = SqlParser.Parse(options.Sql);
    var result = database.Execute(command);

    ResultPrinter.Print(result);
    return 0;
}
catch (Exception ex)
{
    Console.Error.WriteLine($"错误：{ex.Message}");
    return 1;
}

internal sealed record CliOptions(string? Folder, string? Sql, bool ShowHelp, ExcelReadOptions ReadOptions)
{
    public static CliOptions Parse(string[] args)
    {
        string? folder = null;
        string? sql = null;
        var headerRow = 1;
        var dataRow = 4;

        for (var i = 0; i < args.Length; i++)
        {
            var arg = args[i];
            if (arg is "-h" or "--help")
            {
                return new CliOptions(null, null, true, new ExcelReadOptions(headerRow, dataRow));
            }

            if ((arg is "-d" or "--dir") && i + 1 < args.Length)
            {
                folder = args[++i];
                continue;
            }

            if ((arg is "-q" or "--query") && i + 1 < args.Length)
            {
                sql = args[++i];
                continue;
            }

            if (arg is "--header-row" && i + 1 < args.Length)
            {
                headerRow = ParsePositiveRow(args[++i], "--header-row");
                continue;
            }

            if (arg is "--data-row" && i + 1 < args.Length)
            {
                dataRow = ParsePositiveRow(args[++i], "--data-row");
                continue;
            }

            if (arg is "--skip-rows" && i + 1 < args.Length)
            {
                dataRow = ParseNonNegativeCount(args[++i], "--skip-rows") + 1;
                continue;
            }
        }

        return new CliOptions(folder, sql, false, new ExcelReadOptions(headerRow, dataRow));
    }

    private static int ParsePositiveRow(string value, string option)
    {
        if (!int.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out var row) || row < 1)
        {
            throw new InvalidOperationException($"{option} 必须是大于等于 1 的行号。");
        }

        return row;
    }

    private static int ParseNonNegativeCount(string value, string option)
    {
        if (!int.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out var count) || count < 0)
        {
            throw new InvalidOperationException($"{option} 必须是大于等于 0 的行数。");
        }

        return count;
    }
}

internal sealed record ExcelReadOptions(int HeaderRowNumber, int DataStartRowNumber)
{
    public int HeaderRowIndex => HeaderRowNumber - 1;

    public int DataStartRowIndex => DataStartRowNumber - 1;
}

internal static class Usage
{
    public static void Print()
    {
        Console.WriteLine("ExcelSqlCli - 把文件夹下所有 Excel 工作表当成数据库管理");
        Console.WriteLine();
        Console.WriteLine("用法：");
        Console.WriteLine("  ExcelSqlCli --dir <Excel文件夹> --query \"<SQL-like语句>\"");
        Console.WriteLine("  ExcelSqlCli --dir <Excel文件夹> --query \"<SQL-like语句>\" --header-row 1 --data-row 4");
        Console.WriteLine();
        Console.WriteLine("读取规则：");
        Console.WriteLine("  默认第 1 行为表头，第 4 行开始为数据；可用 --header-row / --data-row / --skip-rows 调整。");
        Console.WriteLine("  表头遇到第一个空列即停止列宽；数据空行会被忽略。");
        Console.WriteLine();
        Console.WriteLine("表名：");
        Console.WriteLine("  sheetName                  匹配唯一工作表名");
        Console.WriteLine("  fileName.sheetName         指定文件名和工作表名，不含扩展名");
        Console.WriteLine();
        Console.WriteLine("示例：");
        Console.WriteLine("  ExcelSqlCli -d C:\\Data -q \"show tables\"");
        Console.WriteLine("  ExcelSqlCli -d C:\\Data -q \"describe Users\"");
        Console.WriteLine("  ExcelSqlCli -d C:\\Data -q \"select * from Users where Name like 'Tom%' order by Id desc\"");
        Console.WriteLine("  ExcelSqlCli -d C:\\Data -q \"select a.Id, b.Name from A a join B b on a.Id = b.Id\"");
        Console.WriteLine("  ExcelSqlCli -d C:\\Data -q \"insert into Users (Id, Name) values (1, 'Tom') at row 4\"");
        Console.WriteLine("  ExcelSqlCli -d C:\\Data -q \"update Users set Name = 'Jerry' where Id = 1\"");
        Console.WriteLine("  ExcelSqlCli -d C:\\Data -q \"delete from Users where Id = 1\"");
    }
}

internal abstract record SqlCommand;

internal sealed record TableRef(string Name, string Alias);

internal sealed record JoinSpec(TableRef Table, string LeftColumn, string RightColumn);

internal sealed record SelectCommand(
    TableRef From,
    IReadOnlyList<JoinSpec> Joins,
    IReadOnlyList<string> Columns,
    Filter? Where,
    IReadOnlyList<OrderBy> OrderBy) : SqlCommand;

internal sealed record OrderBy(string Column, bool Descending);

internal sealed record InsertCommand(string TableName, IReadOnlyDictionary<string, string> Values, int? TargetRowNumber) : SqlCommand;

internal sealed record UpdateCommand(string TableName, IReadOnlyDictionary<string, string> Values, Filter? Where) : SqlCommand;

internal sealed record DeleteCommand(string TableName, Filter? Where) : SqlCommand;

internal sealed record ShowTablesCommand : SqlCommand;

internal sealed record DescribeCommand(string TableName) : SqlCommand;

internal sealed record Filter(string Column, string Operator, string Value)
{
    public bool Matches(IReadOnlyDictionary<string, string> row)
    {
        var actual = RowValueResolver.Get(row, Column);

        var compare = CompareValues(actual, Value);
        return Operator switch
        {
            "=" => string.Equals(actual, Value, StringComparison.OrdinalIgnoreCase),
            "!=" or "<>" => !string.Equals(actual, Value, StringComparison.OrdinalIgnoreCase),
            "LIKE" => MatchesLike(actual, Value),
            ">" => compare > 0,
            ">=" => compare >= 0,
            "<" => compare < 0,
            "<=" => compare <= 0,
            _ => throw new InvalidOperationException($"不支持的条件操作符：{Operator}")
        };
    }

    private static bool MatchesLike(string actual, string pattern)
    {
        // 先转义普通文本，只将 SQL 的 % 和 _ 通配符转换为正则，避免模式内容意外改变匹配语义。
        var regexPattern = "^" + Regex.Escape(pattern).Replace("%", ".*").Replace("_", ".") + "$";
        return Regex.IsMatch(actual, regexPattern, RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
    }

    internal static int CompareValues(string left, string right)
    {
        if (decimal.TryParse(left, NumberStyles.Any, CultureInfo.InvariantCulture, out var leftNumber)
            && decimal.TryParse(right, NumberStyles.Any, CultureInfo.InvariantCulture, out var rightNumber))
        {
            return leftNumber.CompareTo(rightNumber);
        }

        return string.Compare(left, right, StringComparison.OrdinalIgnoreCase);
    }
}

internal static partial class SqlParser
{
    public static SqlCommand Parse(string sql)
    {
        sql = sql.Trim().TrimEnd(';');

        if (ShowTablesRegex().IsMatch(sql))
        {
            return new ShowTablesCommand();
        }

        if (DescribeRegex().Match(sql) is { Success: true } describeMatch)
        {
            return new DescribeCommand(describeMatch.Groups["table"].Value.Trim());
        }

        if (SelectRegex().Match(sql) is { Success: true } selectMatch)
        {
            var columns = SplitCsv(selectMatch.Groups["columns"].Value)
                .Select(UnquoteIdentifier)
                .ToList();
            var (from, joins) = ParseFrom(selectMatch.Groups["from"].Value);
            return new SelectCommand(
                from,
                joins,
                columns,
                ParseWhere(selectMatch.Groups["where"].Value),
                ParseOrderBy(selectMatch.Groups["orderBy"].Value));
        }

        if (InsertRegex().Match(sql) is { Success: true } insertMatch)
        {
            var columns = SplitCsv(insertMatch.Groups["columns"].Value);
            var values = SplitCsv(insertMatch.Groups["values"].Value);
            if (columns.Count != values.Count)
            {
                throw new InvalidOperationException("INSERT 的字段数量和值数量不一致。");
            }

            int? targetRowNumber = insertMatch.Groups["row"].Success
                ? ParsePositiveInteger(insertMatch.Groups["row"].Value, "INSERT AT ROW")
                : null;
            return new InsertCommand(
                insertMatch.Groups["table"].Value.Trim(),
                columns.Zip(values, (key, value) => new { key, value }).ToDictionary(x => x.key, x => x.value, StringComparer.OrdinalIgnoreCase),
                targetRowNumber);
        }

        if (UpdateRegex().Match(sql) is { Success: true } updateMatch)
        {
            return new UpdateCommand(
                updateMatch.Groups["table"].Value.Trim(),
                ParseAssignments(updateMatch.Groups["set"].Value),
                ParseWhere(updateMatch.Groups["where"].Value));
        }

        if (DeleteRegex().Match(sql) is { Success: true } deleteMatch)
        {
            return new DeleteCommand(deleteMatch.Groups["table"].Value.Trim(), ParseWhere(deleteMatch.Groups["where"].Value));
        }

        throw new InvalidOperationException("无法识别 SQL-like 语句，目前支持 SELECT / INSERT / UPDATE / DELETE / SHOW TABLES / DESCRIBE。");
    }

    private static (TableRef From, IReadOnlyList<JoinSpec> Joins) ParseFrom(string text)
    {
        var matches = JoinRegex().Matches(text);
        var baseText = matches.Count == 0 ? text : text[..matches[0].Index];
        var from = ParseTableRef(baseText);
        var joins = new List<JoinSpec>();

        foreach (Match match in matches)
        {
            joins.Add(new JoinSpec(
                ParseTableRef(match.Groups["table"].Value),
                match.Groups["left"].Value.Trim(),
                match.Groups["right"].Value.Trim()));
        }

        return (from, joins);
    }

    private static TableRef ParseTableRef(string text)
    {
        var parts = text.Split(' ', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries);
        return parts.Length switch
        {
            1 => new TableRef(parts[0], parts[0]),
            2 => new TableRef(parts[0], parts[1]),
            3 when string.Equals(parts[1], "as", StringComparison.OrdinalIgnoreCase) => new TableRef(parts[0], parts[2]),
            _ => throw new InvalidOperationException($"无法识别表名或别名：{text}")
        };
    }

    private static IReadOnlyDictionary<string, string> ParseAssignments(string text)
    {
        return SplitCsv(text)
            .Select(part => AssignmentRegex().Match(part))
            .Select(match => match.Success
                ? new KeyValuePair<string, string>(UnquoteIdentifier(match.Groups["column"].Value), Unquote(match.Groups["value"].Value.Trim()))
                : throw new InvalidOperationException($"无法识别 SET 片段：{match.Value}"))
            .ToDictionary(x => x.Key, x => x.Value, StringComparer.OrdinalIgnoreCase);
    }

    private static int ParsePositiveInteger(string value, string clause)
    {
        if (!int.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out var number) || number < 1)
        {
            throw new InvalidOperationException($"{clause} 必须指定大于等于 1 的行号。");
        }

        return number;
    }

    private static Filter? ParseWhere(string text)
    {
        if (string.IsNullOrWhiteSpace(text))
        {
            return null;
        }

        var match = WhereRegex().Match(text.Trim());
        if (!match.Success)
        {
            throw new InvalidOperationException("WHERE 目前仅支持单个条件，例如：where Id = 1。");
        }

        return new Filter(
            UnquoteIdentifier(match.Groups["column"].Value),
            match.Groups["operator"].Value.ToUpperInvariant(),
            Unquote(match.Groups["value"].Value.Trim()));
    }

    private static IReadOnlyList<OrderBy> ParseOrderBy(string text)
    {
        if (string.IsNullOrWhiteSpace(text))
        {
            return Array.Empty<OrderBy>();
        }

        return SplitCsv(text)
            .Select(part => OrderByRegex().Match(part))
            .Select(match => match.Success
                ? new OrderBy(
                    UnquoteIdentifier(match.Groups["column"].Value),
                    string.Equals(match.Groups["direction"].Value, "DESC", StringComparison.OrdinalIgnoreCase))
                : throw new InvalidOperationException($"无法识别 ORDER BY 片段：{match.Value}"))
            .ToList();
    }

    private static IReadOnlyList<string> SplitCsv(string text)
    {
        var result = new List<string>();
        var token = new StringBuilder();
        var inQuote = false;

        // SQL-like 片段允许字符串里包含逗号，所以这里按引号状态拆分，而不是直接 string.Split(',')。
        foreach (var ch in text)
        {
            if (ch == '\'')
            {
                inQuote = !inQuote;
                token.Append(ch);
                continue;
            }

            if (ch == ',' && !inQuote)
            {
                result.Add(Unquote(token.ToString().Trim()));
                token.Clear();
                continue;
            }

            token.Append(ch);
        }

        if (token.Length > 0)
        {
            result.Add(Unquote(token.ToString().Trim()));
        }

        return result;
    }

    private static string Unquote(string value)
    {
        if (value.Length >= 2 && value[0] == '\'' && value[^1] == '\'')
        {
            return value[1..^1].Replace("''", "'");
        }

        return value;
    }

    private static string UnquoteIdentifier(string value)
    {
        var trimmed = value.Trim();
        var bracketStart = trimmed.IndexOf('[');
        if (bracketStart >= 0
            && trimmed.EndsWith(']')
            && (bracketStart == 0 || trimmed[bracketStart - 1] == '.'))
        {
            // 同时支持 [列名] 和 alias.[列名]；方括号内的 ]] 表示列名中的单个 ]。
            var prefix = trimmed[..bracketStart];
            var identifier = trimmed[(bracketStart + 1)..^1].Replace("]]", "]");
            return prefix + identifier;
        }

        return trimmed;
    }

    [GeneratedRegex(@"^select\s+(?<columns>.+?)\s+from\s+(?<from>.+?)(?:\s+where\s+(?<where>.+?))?(?:\s+order\s+by\s+(?<orderBy>.+))?$", RegexOptions.IgnoreCase)]
    private static partial Regex SelectRegex();

    [GeneratedRegex(@"\s+join\s+(?<table>[\w. -]+(?:\s+(?:as\s+)?\w+)?)\s+on\s+(?<left>[\w. -]+)\s*=\s*(?<right>[\w. -]+)", RegexOptions.IgnoreCase)]
    private static partial Regex JoinRegex();

    [GeneratedRegex(@"^show\s+tables$", RegexOptions.IgnoreCase)]
    private static partial Regex ShowTablesRegex();

    // Excel 表名可以包含全角括号等 Unicode 符号；这里只按语句边界截取，具体名称交给 ResolveTable 精确匹配。
    [GeneratedRegex(@"^describe\s+(?<table>.+)$", RegexOptions.IgnoreCase)]
    private static partial Regex DescribeRegex();

    [GeneratedRegex(@"^insert\s+into\s+(?<table>.+?)\s*\((?<columns>[^()]*)\)\s*values\s*\((?<values>.+?)\)(?:\s+at\s+row\s+(?<row>\S+))?$", RegexOptions.IgnoreCase)]
    private static partial Regex InsertRegex();

    [GeneratedRegex(@"^update\s+(?<table>.+?)\s+set\s+(?<set>.+?)(?:\s+where\s+(?<where>.+))?$", RegexOptions.IgnoreCase)]
    private static partial Regex UpdateRegex();

    [GeneratedRegex(@"^delete\s+from\s+(?<table>.+?)(?:\s+where\s+(?<where>.+))?$", RegexOptions.IgnoreCase)]
    private static partial Regex DeleteRegex();

    [GeneratedRegex(@"^(?<column>.+?)\s*=\s*(?<value>.+)$", RegexOptions.IgnoreCase)]
    private static partial Regex AssignmentRegex();

    // 列名由比较运算符划定边界，允许 [系统/玩法 ID] 这类 Excel 特殊表头。
    [GeneratedRegex(@"^(?<column>.+?)\s*(?<operator>LIKE|!=|<>|>=|<=|=|>|<)\s*(?<value>.+)$", RegexOptions.IgnoreCase)]
    private static partial Regex WhereRegex();

    [GeneratedRegex(@"^(?<column>.+?)(?:\s+(?<direction>ASC|DESC))?\s*$", RegexOptions.IgnoreCase)]
    private static partial Regex OrderByRegex();
}

internal sealed class ExcelDatabase
{
    private readonly string folder;
    private readonly ExcelReadOptions readOptions;

    public ExcelDatabase(string folder, ExcelReadOptions readOptions)
    {
        if (!Directory.Exists(folder))
        {
            throw new DirectoryNotFoundException($"Excel 文件夹不存在：{folder}");
        }

        this.folder = folder;
        this.readOptions = readOptions;
    }

    public ExecutionResult Execute(SqlCommand command)
    {
        return command switch
        {
            SelectCommand select => Select(select),
            InsertCommand insert => Insert(ResolveTable(insert.TableName), insert),
            UpdateCommand update => Update(ResolveTable(update.TableName), update),
            DeleteCommand delete => Delete(ResolveTable(delete.TableName), delete),
            ShowTablesCommand => ShowTables(),
            DescribeCommand describe => Describe(ResolveTable(describe.TableName)),
            _ => throw new InvalidOperationException("未知命令类型。")
        };
    }

    private ExecutionResult Select(SelectCommand command)
    {
        var source = LoadRows(command.From);
        var joinedRows = source.Rows;
        var allColumns = source.Columns.ToList();

        foreach (var join in command.Joins)
        {
            var right = LoadRows(join.Table);
            allColumns.AddRange(right.Columns);
            joinedRows = JoinRows(joinedRows, right.Rows, join.LeftColumn, join.RightColumn);
        }

        var selectedRows = joinedRows.Where(row => command.Where?.Matches(row) ?? true).ToList();
        if (command.OrderBy.Count > 0)
        {
            selectedRows.Sort((left, right) => CompareRows(left, right, command.OrderBy));
        }

        var columns = command.Columns.Count == 1 && command.Columns[0] == "*"
            ? allColumns
            : command.Columns;

        return ExecutionResult.Query(columns, selectedRows.Select(row => columns.ToDictionary(column => column, column => RowValueResolver.Get(row, column), StringComparer.OrdinalIgnoreCase)).ToList());
    }

    private static int CompareRows(
        IReadOnlyDictionary<string, string> left,
        IReadOnlyDictionary<string, string> right,
        IReadOnlyList<OrderBy> orderBy)
    {
        // 多字段排序按 SQL 声明顺序比较，前一字段相等时才使用后一字段作为次级排序键。
        foreach (var order in orderBy)
        {
            var comparison = Filter.CompareValues(
                RowValueResolver.Get(left, order.Column),
                RowValueResolver.Get(right, order.Column));
            if (comparison != 0)
            {
                return order.Descending ? -comparison : comparison;
            }
        }

        return 0;
    }

    private ExecutionResult ShowTables()
    {
        var columns = new[] { "Table", "File", "Sheet", "Path" };
        var rows = GetTables()
            .Select(table => new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
            {
                ["Table"] = table.FullName,
                ["File"] = table.FileName,
                ["Sheet"] = table.SheetName,
                ["Path"] = table.Path
            })
            .ToList<IReadOnlyDictionary<string, string>>();

        return ExecutionResult.Query(columns, rows);
    }

    private ExecutionResult Describe(ExcelTable table)
    {
        using var package = OpenWorkbook(table.Path, FileAccess.Read);
        var sheet = package.Workbook.GetSheetAt(table.SheetIndex);
        var rows = ReadRows(sheet);
        var resultRows = rows.Headers
            .Select((header, index) => new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
            {
                ["Index"] = index.ToString(CultureInfo.InvariantCulture),
                ["Column"] = header
            })
            .ToList<IReadOnlyDictionary<string, string>>();

        return ExecutionResult.Query(new[] { "Index", "Column" }, resultRows);
    }

    private LoadedRows LoadRows(TableRef tableRef)
    {
        var table = ResolveTable(tableRef.Name);
        using var package = OpenWorkbook(table.Path, FileAccess.Read);
        var sheet = package.Workbook.GetSheetAt(table.SheetIndex);
        var rows = ReadRows(sheet);
        var qualifiedColumns = rows.Headers.Select(header => $"{tableRef.Alias}.{header}").ToList();
        var loadedRows = rows.Select(row =>
        {
            var values = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            foreach (var header in rows.Headers)
            {
                values[$"{tableRef.Alias}.{header}"] = RowValueResolver.Get(row.Values, header);
                values[header] = RowValueResolver.Get(row.Values, header);
            }

            return (IReadOnlyDictionary<string, string>)values;
        }).ToList();

        return new LoadedRows(qualifiedColumns, loadedRows);
    }

    private static IReadOnlyList<IReadOnlyDictionary<string, string>> JoinRows(
        IReadOnlyList<IReadOnlyDictionary<string, string>> leftRows,
        IReadOnlyList<IReadOnlyDictionary<string, string>> rightRows,
        string leftColumn,
        string rightColumn)
    {
        var result = new List<IReadOnlyDictionary<string, string>>();
        var rightLookup = rightRows.ToLookup(row => RowValueResolver.Get(row, rightColumn), StringComparer.OrdinalIgnoreCase);

        foreach (var left in leftRows)
        {
            var leftValue = RowValueResolver.Get(left, leftColumn);
            foreach (var right in rightLookup[leftValue])
            {
                var merged = new Dictionary<string, string>(left, StringComparer.OrdinalIgnoreCase);
                foreach (var pair in right)
                {
                    // 同名裸字段以左表为准，联表查询需要稳定字段时应使用 alias.column 避免歧义。
                    merged.TryAdd(pair.Key, pair.Value);
                }

                result.Add(merged);
            }
        }

        return result;
    }

    private ExecutionResult Insert(ExcelTable table, InsertCommand command)
    {
        using var package = OpenWorkbook(table.Path, FileAccess.ReadWrite);
        var sheet = package.Workbook.GetSheetAt(table.SheetIndex);
        var rows = ReadRows(sheet);
        var appendRowIndex = sheet.LastRowNum + 1;
        var targetRowIndex = command.TargetRowNumber.HasValue
            ? command.TargetRowNumber.Value - 1
            : appendRowIndex;

        if (targetRowIndex < readOptions.DataStartRowIndex)
        {
            throw new InvalidOperationException($"插入行不能早于数据起始行 {readOptions.DataStartRowNumber}。");
        }

        if (targetRowIndex > appendRowIndex)
        {
            throw new InvalidOperationException($"插入行不能晚于当前可追加行 {appendRowIndex + 1}。");
        }

        if (targetRowIndex < appendRowIndex)
        {
            // 先整体下移，避免覆盖目标行及其样式、公式和批注。
            sheet.ShiftRows(targetRowIndex, sheet.LastRowNum, 1, true, false);
        }

        var row = sheet.CreateRow(targetRowIndex);

        foreach (var pair in command.Values)
        {
            var columnIndex = rows.GetColumnIndex(pair.Key);
            var cell = row.CreateCell(columnIndex);
            ApplyColumnStyle(sheet, cell, targetRowIndex, columnIndex);
            cell.SetCellValue(pair.Value);
        }

        package.Save();
        return ExecutionResult.Affected(1);
    }

    private void ApplyColumnStyle(ISheet sheet, ICell targetCell, int targetRowIndex, int columnIndex)
    {
        // 指定位置插入后，原目标行已下移到下一行，优先复用它可保持该列的对齐等格式；
        // 末尾追加时则会自然回退到上方最近的数据行，避免为每次插入创建重复样式。
        for (var distance = 1; distance <= sheet.LastRowNum - readOptions.DataStartRowIndex + 1; distance++)
        {
            var lowerRowIndex = targetRowIndex + distance;
            if (lowerRowIndex <= sheet.LastRowNum
                && sheet.GetRow(lowerRowIndex)?.GetCell(columnIndex) is { } lowerCell)
            {
                targetCell.CellStyle = lowerCell.CellStyle;
                return;
            }

            var upperRowIndex = targetRowIndex - distance;
            if (upperRowIndex >= readOptions.DataStartRowIndex
                && sheet.GetRow(upperRowIndex)?.GetCell(columnIndex) is { } upperCell)
            {
                targetCell.CellStyle = upperCell.CellStyle;
                return;
            }
        }

        if (sheet.GetRow(readOptions.HeaderRowIndex)?.GetCell(columnIndex) is { } headerCell)
        {
            targetCell.CellStyle = headerCell.CellStyle;
        }
    }

    private ExecutionResult Update(ExcelTable table, UpdateCommand command)
    {
        using var package = OpenWorkbook(table.Path, FileAccess.ReadWrite);
        var sheet = package.Workbook.GetSheetAt(table.SheetIndex);
        var rows = ReadRows(sheet);
        var affected = 0;

        foreach (var rowInfo in rows.Where(row => command.Where?.Matches(row.Values) ?? true))
        {
            var row = sheet.GetRow(rowInfo.RowIndex) ?? sheet.CreateRow(rowInfo.RowIndex);
            foreach (var pair in command.Values)
            {
                var columnIndex = rows.GetColumnIndex(pair.Key);
                var cell = row.GetCell(columnIndex) ?? row.CreateCell(columnIndex);
                cell.SetCellValue(pair.Value);
            }

            affected++;
        }

        package.Save();
        return ExecutionResult.Affected(affected);
    }

    private ExecutionResult Delete(ExcelTable table, DeleteCommand command)
    {
        using var package = OpenWorkbook(table.Path, FileAccess.ReadWrite);
        var sheet = package.Workbook.GetSheetAt(table.SheetIndex);
        var rows = ReadRows(sheet);
        var deleteRows = rows.Where(row => command.Where?.Matches(row.Values) ?? true).Select(row => row.RowIndex).OrderDescending().ToList();

        foreach (var rowIndex in deleteRows)
        {
            RemoveRow(sheet, rowIndex);
        }

        package.Save();
        return ExecutionResult.Affected(deleteRows.Count);
    }

    private ExcelTable ResolveTable(string tableName)
    {
        var tables = GetTables()
            .Where(table => table.Matches(tableName))
            .ToList();

        if (tables.Count == 0)
        {
            throw new InvalidOperationException($"找不到表：{tableName}");
        }

        if (tables.Count > 1)
        {
            var names = string.Join(", ", tables.Select(x => x.FullName));
            throw new InvalidOperationException($"表名不唯一，请使用 file.sheet 格式指定：{names}");
        }

        return tables[0];
    }

    private IEnumerable<ExcelTable> GetTables()
    {
        return Directory.EnumerateFiles(folder, "*.*", SearchOption.AllDirectories)
            .Where(IsSupportedExcelWorkbook)
            .SelectMany(ReadTableNames);
    }

    private static bool IsSupportedExcelWorkbook(string path)
    {
        var fileName = Path.GetFileName(path);
        if (fileName.StartsWith("~$", StringComparison.Ordinal))
        {
            return false;
        }

        var extension = Path.GetExtension(path);
        // Unity projects keep .xlsx.meta sidecar files beside configs; match the final extension exactly before opening.
        return extension.Equals(".xls", StringComparison.OrdinalIgnoreCase)
            || extension.Equals(".xlsx", StringComparison.OrdinalIgnoreCase);
    }

    private static IEnumerable<ExcelTable> ReadTableNames(string path)
    {
        using var package = OpenWorkbook(path, FileAccess.Read);
        for (var i = 0; i < package.Workbook.NumberOfSheets; i++)
        {
            yield return new ExcelTable(path, Path.GetFileNameWithoutExtension(path), package.Workbook.GetSheetName(i), i);
        }
    }

    private RowSet ReadRows(ISheet sheet)
    {
        // 工作簿中的公式缓存可能过期；每次读取工作表复用一个求值器，确保公式链按当前单元格计算。
        var formulaEvaluator = sheet.Workbook.GetCreationHelper().CreateFormulaEvaluator();
        var headerRow = sheet.GetRow(readOptions.HeaderRowIndex) ?? throw new InvalidOperationException($"工作表 {sheet.SheetName} 缺少第 {readOptions.HeaderRowNumber} 行表头。");
        var headers = new List<string>();
        for (var columnIndex = 0; columnIndex < headerRow.LastCellNum; columnIndex++)
        {
            var header = GetCellText(headerRow.GetCell(columnIndex), sheet, readOptions.HeaderRowIndex, columnIndex, formulaEvaluator).Trim();
            if (string.IsNullOrWhiteSpace(header))
            {
                break;
            }

            headers.Add(header);
        }

        if (headers.Count == 0)
        {
            throw new InvalidOperationException($"工作表 {sheet.SheetName} 的第 {readOptions.HeaderRowNumber} 行没有有效表头。");
        }

        var rows = new List<RowData>();
        for (var rowIndex = readOptions.DataStartRowIndex; rowIndex <= sheet.LastRowNum; rowIndex++)
        {
            var row = sheet.GetRow(rowIndex);
            if (row is null)
            {
                continue;
            }

            var values = headers.ToDictionary(header => header, header => string.Empty, StringComparer.OrdinalIgnoreCase);
            for (var columnIndex = 0; columnIndex < headers.Count; columnIndex++)
            {
                values[headers[columnIndex]] = GetCellText(row.GetCell(columnIndex), sheet, rowIndex, columnIndex, formulaEvaluator);
            }

            if (values.Values.Any(value => !string.IsNullOrWhiteSpace(value)))
            {
                rows.Add(new RowData(rowIndex, values));
            }
        }

        return new RowSet(headers, rows);
    }

    private static string GetCellText(ICell? cell, ISheet sheet, int rowIndex, int columnIndex, IFormulaEvaluator formulaEvaluator)
    {
        if (cell is null)
        {
            return string.Empty;
        }

        try
        {
            return cell.CellType switch
            {
                CellType.Numeric when DateUtil.IsCellDateFormatted(cell) => cell.DateCellValue?.ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture) ?? string.Empty,
                CellType.Numeric => cell.NumericCellValue.ToString(CultureInfo.InvariantCulture),
                CellType.Boolean => cell.BooleanCellValue ? "true" : "false",
                CellType.Formula => ReadFormulaCell(cell, formulaEvaluator),
                CellType.Error => WarnInvalidCell(sheet, rowIndex, columnIndex, $"错误单元格：{cell.ErrorCellValue}"),
                CellType.Blank => string.Empty,
                _ => cell.ToString()?.Trim() ?? string.Empty
            };
        }
        catch (Exception ex)
        {
            return WarnInvalidCell(sheet, rowIndex, columnIndex, ex.Message);
        }
    }

    private static string ReadFormulaCell(ICell cell, IFormulaEvaluator formulaEvaluator)
    {
        var value = formulaEvaluator.Evaluate(cell);
        if (value is null)
        {
            return string.Empty;
        }

        return value.CellType switch
        {
            CellType.Numeric when DateUtil.IsCellDateFormatted(cell) => DateUtil.GetJavaDate(value.NumberValue).ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture),
            CellType.Numeric => value.NumberValue.ToString(CultureInfo.InvariantCulture),
            CellType.Boolean => value.BooleanValue ? "true" : "false",
            CellType.String => value.StringValue?.Trim() ?? string.Empty,
            CellType.Error => string.Empty,
            _ => string.Empty
        };
    }

    private static string WarnInvalidCell(ISheet sheet, int rowIndex, int columnIndex, string reason)
    {
        Console.Error.WriteLine($"警告：工作表 {sheet.SheetName} 单元格 {ToCellAddress(rowIndex, columnIndex)} 数据无法按原类型读取，已按空值处理。原因：{reason}");
        return string.Empty;
    }

    private static string ToCellAddress(int rowIndex, int columnIndex)
    {
        var dividend = columnIndex + 1;
        var columnName = new StringBuilder();
        while (dividend > 0)
        {
            var modulo = (dividend - 1) % 26;
            columnName.Insert(0, (char)('A' + modulo));
            dividend = (dividend - modulo) / 26;
        }

        return $"{columnName}{rowIndex + 1}";
    }

    private static WorkbookPackage OpenWorkbook(string path, FileAccess access)
    {
        var stream = new FileStream(path, FileMode.Open, access, FileShare.Read);
        IWorkbook workbook = Path.GetExtension(path).Equals(".xls", StringComparison.OrdinalIgnoreCase)
            ? new HSSFWorkbook(stream)
            : new XSSFWorkbook(stream);

        return new WorkbookPackage(path, workbook, stream, access == FileAccess.ReadWrite);
    }

    private static void RemoveRow(ISheet sheet, int rowIndex)
    {
        var row = sheet.GetRow(rowIndex);
        if (row is not null)
        {
            sheet.RemoveRow(row);
        }

        // 从下往上删除，并把尾部行上移，避免跳行或破坏还未处理的行号。
        if (rowIndex < sheet.LastRowNum)
        {
            sheet.ShiftRows(rowIndex + 1, sheet.LastRowNum, -1);
        }
    }
}

internal sealed record ExcelTable(string Path, string FileName, string SheetName, int SheetIndex)
{
    public string FullName => $"{FileName}.{SheetName}";

    public bool Matches(string tableName)
    {
        return string.Equals(tableName, SheetName, StringComparison.OrdinalIgnoreCase)
            || string.Equals(tableName, FullName, StringComparison.OrdinalIgnoreCase);
    }
}

internal sealed record RowData(int RowIndex, IReadOnlyDictionary<string, string> Values);

internal sealed record LoadedRows(IReadOnlyList<string> Columns, IReadOnlyList<IReadOnlyDictionary<string, string>> Rows);

internal static class RowValueResolver
{
    public static string Get(IReadOnlyDictionary<string, string> row, string column)
    {
        if (row.TryGetValue(column, out var value))
        {
            return value;
        }

        var suffix = "." + column;
        var matches = row.Where(pair => pair.Key.EndsWith(suffix, StringComparison.OrdinalIgnoreCase)).Take(2).ToList();
        return matches.Count switch
        {
            0 => string.Empty,
            1 => matches[0].Value,
            // 多表结果里同名字段不猜测，避免静默读错列；调用方可以写 alias.column 明确指定。
            _ => throw new InvalidOperationException($"字段名不唯一，请使用 表别名.字段名：{column}")
        };
    }
}

internal sealed class RowSet : List<RowData>
{
    public RowSet(IReadOnlyList<string> headers, IEnumerable<RowData> rows) : base(rows)
    {
        Headers = headers;
    }

    public IReadOnlyList<string> Headers { get; }

    public int GetColumnIndex(string column)
    {
        var index = Headers.ToList().FindIndex(header => string.Equals(header, column, StringComparison.OrdinalIgnoreCase));
        if (index < 0)
        {
            throw new InvalidOperationException($"找不到字段：{column}");
        }

        return index;
    }
}

internal sealed class WorkbookPackage : IDisposable
{
    private readonly string path;
    private readonly FileStream stream;
    private readonly bool writable;

    public WorkbookPackage(string path, IWorkbook workbook, FileStream stream, bool writable)
    {
        this.path = path;
        Workbook = workbook;
        this.stream = stream;
        this.writable = writable;
    }

    public IWorkbook Workbook { get; }

    public void Save()
    {
        if (!writable)
        {
            return;
        }

        // NPOI 写入时可能关闭目标流；保存阶段使用独立输出流，避免复用读取流导致 ObjectDisposedException。
        using var output = new FileStream(path, FileMode.Create, FileAccess.Write, FileShare.None);
        Workbook.Write(output, true);
    }

    public void Dispose()
    {
        Workbook.Close();
        stream.Dispose();
    }
}

internal sealed record ExecutionResult(IReadOnlyList<string> Columns, IReadOnlyList<IReadOnlyDictionary<string, string>> Rows, int? AffectedRows)
{
    public static ExecutionResult Query(IReadOnlyList<string> columns, IReadOnlyList<IReadOnlyDictionary<string, string>> rows) => new(columns, rows, null);

    public static ExecutionResult Affected(int rows) => new(Array.Empty<string>(), Array.Empty<IReadOnlyDictionary<string, string>>(), rows);
}

internal static class ResultPrinter
{
    public static void Print(ExecutionResult result)
    {
        if (result.AffectedRows is not null)
        {
            Console.WriteLine($"影响行数：{result.AffectedRows}");
            return;
        }

        if (result.Rows.Count == 0)
        {
            Console.WriteLine("查询结果为空。");
            return;
        }

        Console.WriteLine(string.Join("\t", result.Columns));
        foreach (var row in result.Rows)
        {
            Console.WriteLine(string.Join("\t", result.Columns.Select(column => row.TryGetValue(column, out var value) ? value : string.Empty)));
        }
    }
}
