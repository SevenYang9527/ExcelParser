using Newtonsoft.Json;
using OfficeOpenXml;

ExcelPackage.LicenseContext = LicenseContext.NonCommercial;

try
{
    Export();
    return 0;
}
catch (Exception error)
{
    Console.Error.WriteLine($"导出失败：{error.Message}");
    return 1;
}

static void Export()
{
    string applicationDirectory = Path.TrimEndingDirectorySeparator(AppContext.BaseDirectory);
    string configDirectory = Directory.GetParent(applicationDirectory)!.FullName;
    string configPath = Path.Combine(configDirectory, "导出配置.xlsx");
    string templatePath = Path.Combine(configDirectory, "生成C#模板.txt");

    var (inputDirectory, jsonDirectory, modelDirectory) = ReadConfig(configPath, applicationDirectory);
    string template = File.ReadAllText(templatePath);
    if (!template.Contains("{#}") || !template.Contains("{##}"))
        throw new InvalidDataException($"{templatePath} 必须包含 {{#}} 和 {{##}} 占位符。");

    using var batch = new ExportBatch();
    int count = 0;
    foreach (string file in Directory.EnumerateFiles(inputDirectory).Where(IsWorkbook)
                 .OrderBy(path => path, StringComparer.OrdinalIgnoreCase))
    {
        string name = Path.GetFileNameWithoutExtension(file);
        var (rows, columns) = ReadWorkbook(file);
        if (rows.Count == 0)
        {
            Console.WriteLine($"跳过空表：{Path.GetFileName(file)}");
            continue;
        }

        var json = JsonConvert.SerializeObject(
            new Dictionary<string, Dictionary<string, Dictionary<string, object?>>> { [name] = rows },
            Formatting.Indented);
        string fields = string.Join(Environment.NewLine, columns.Select(
            column => $"    public {column.TypeName} {column.Name};"));
        string modelName = name + "Config";
        string model = template.Replace("{#}", modelName).Replace("{##}", fields);

        batch.Stage(Path.Combine(jsonDirectory, name + ".json"), json);
        batch.Stage(Path.Combine(modelDirectory, modelName + "Model.cs"), model);
        count++;
    }

    batch.Publish();
    Console.WriteLine($"转换完成，共导出 {count} 张表。");
}

static (string InputDirectory, string JsonDirectory, string ModelDirectory) ReadConfig(
    string configPath, string applicationDirectory)
{
    if (!File.Exists(configPath))
        throw new FileNotFoundException($"找不到导出配置：{configPath}", configPath);

    using var package = new ExcelPackage(new FileInfo(configPath));
    if (package.Workbook.Worksheets.Count == 0)
        throw new InvalidDataException($"{configPath} 缺少配置工作表。");

    var sheet = package.Workbook.Worksheets[0];

    string ReadDirectory(int row)
    {
        string path = sheet.Cells[row, 2].Text;
        if (string.IsNullOrWhiteSpace(path))
            throw new InvalidDataException($"{configPath} 的 B{row} 缺少目录路径。");

        // 兼容已有配置：相对路径以 DLL 路径为基准，因此 ..\\.. 指向配置所在目录。
        return Path.GetFullPath(Path.Combine(applicationDirectory, "ExcelParser.dll", path));
    }

    return (ReadDirectory(1), ReadDirectory(2), ReadDirectory(3));
}

static bool IsWorkbook(string path)
{
    if (Path.GetFileName(path).StartsWith("~$", StringComparison.Ordinal))
        return false;

    return Path.GetExtension(path).ToLowerInvariant() is ".xlsx" or ".xlsm" or ".xltx" or ".xltm";
}

static (Dictionary<string, Dictionary<string, object?>> Rows, List<ExportColumn> Columns) ReadWorkbook(string path)
{
    using var package = new ExcelPackage(new FileInfo(path));
    if (package.Workbook.Worksheets.Count == 0)
        throw new InvalidDataException($"{path} 缺少数据工作表。");

    var sheet = package.Workbook.Worksheets[0];
    var rows = new Dictionary<string, Dictionary<string, object?>>(StringComparer.Ordinal);
    var idRows = new Dictionary<string, int>(StringComparer.Ordinal);
    List<ExportColumn>? columns = null;

    int lastRow = sheet.Dimension?.End.Row ?? 0;
    for (int row = 5; row <= lastRow; row++)
    {
        string id = sheet.Cells[row, 1].Text;
        if (id.Length == 0)
            continue;

        if (idRows.TryGetValue(id, out int previousRow))
            throw new InvalidDataException($"{path} 的 A{previousRow} 与 A{row} 的 ID 重复（{id}）。");
        idRows.Add(id, row);

        columns ??= ReadColumns(sheet, path);
        var values = new Dictionary<string, object?>(columns.Count, StringComparer.Ordinal);
        foreach (var column in columns)
        {
            var cell = sheet.Cells[row, column.Index];
            try
            {
                values.Add(column.Name, ReadValue(cell, column));
            }
            catch (Exception error) when (error is FormatException or InvalidCastException or OverflowException)
            {
                throw new InvalidDataException(
                    $"{path} 的 {cell.Address} 无法转换为 {column.TypeName}（{column.Name}）。{error.Message}", error);
            }
        }

        rows.Add(id, values);
    }

    return (rows, columns ?? []);
}

static List<ExportColumn> ReadColumns(ExcelWorksheet sheet, string path)
{
    var columns = new List<ExportColumn>();
    var names = new HashSet<string>(StringComparer.Ordinal);
    for (int index = 1; index <= sheet.Dimension.End.Column; index++)
    {
        if (sheet.Cells[4, index].Text != "C")
            continue;

        var typeCell = sheet.Cells[2, index];
        var nameCell = sheet.Cells[3, index];
        string typeName = typeCell.Text.Trim();
        string name = nameCell.Text;
        if (typeName.Length == 0)
            throw new InvalidDataException($"{path} 的 {typeCell.Address} 缺少字段类型。");
        if (string.IsNullOrWhiteSpace(name) || !names.Add(name))
            throw new InvalidDataException($"{path} 的 {nameCell.Address} 字段名为空或重复。");

        bool isArray = typeName.EndsWith("[]", StringComparison.Ordinal);
        string scalarName = isArray ? typeName[..^2] : typeName;
        Type? scalarType = scalarName switch
        {
            "int" => typeof(int),
            "long" => typeof(long),
            "float" => typeof(float),
            "double" => typeof(double),
            "bool" => typeof(bool),
            "char" => typeof(char),
            "string" => typeof(string),
            _ => null
        };
        if (scalarType is null)
            Console.Error.WriteLine($"警告：{path} 的 {typeCell.Address} 使用自定义类型 {typeName}，按文本导出。");

        columns.Add(new ExportColumn(index, name, typeName, scalarType, isArray));
    }

    return columns;
}

static object? ReadValue(ExcelRangeBase cell, ExportColumn column)
{
    Type scalarType = column.ScalarType ?? typeof(string);
    if (column.IsArray)
    {
        if (cell.Value is null)
            return Array.Empty<object>();

        return cell.Text.Split('^').Select(value => Convert.ChangeType(value, scalarType)).ToArray();
    }

    if (cell.Value is not null)
        return Convert.ChangeType(cell.Value, scalarType);
    if (column.ScalarType == typeof(string))
        return string.Empty;

    return column.ScalarType is null ? null : Activator.CreateInstance(column.ScalarType);
}

sealed record ExportColumn(int Index, string Name, string TypeName, Type? ScalarType, bool IsArray);
