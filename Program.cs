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

    var config = ExportConfiguration.Read(configPath, applicationDirectory);
    string inputDirectory = config.InputDirectory;
    string template = File.ReadAllText(templatePath);
    if (!template.Contains("{#}") || !template.Contains("{##}"))
        throw new InvalidDataException($"{templatePath} 必须包含 {{#}} 和 {{##}} 占位符。");

    var scanOptions = new EnumerationOptions
    {
        RecurseSubdirectories = true,
        IgnoreInaccessible = false,
        AttributesToSkip = FileAttributes.ReparsePoint // 避免跟随目录链接或循环扫描。
    };

    using var batch = new ExportBatch();
    var usedOutputs = new HashSet<OutputDirectories>();
    int count = 0;
    foreach (string file in Directory.EnumerateFiles(inputDirectory, "*", scanOptions).Where(IsWorkbook)
                 .OrderBy(path => path, StringComparer.OrdinalIgnoreCase))
    {
        string name = Path.GetFileNameWithoutExtension(file);
        string modelName = GetModelName(name, file) + "Config";
        var (rows, columns) = ReadWorkbook(file);
        if (rows.Count == 0)
        {
            Console.WriteLine($"跳过空表：{Path.GetRelativePath(inputDirectory, file)}");
            continue;
        }

        var json = JsonConvert.SerializeObject(
            new Dictionary<string, Dictionary<string, Dictionary<string, object?>>> { [name] = rows },
            Formatting.Indented);
        string fields = string.Join(Environment.NewLine, columns.Select(
            column => $"    public {column.TypeName} {column.Name};"));
        string model = template.Replace("{#}", modelName).Replace("{##}", fields);
        var binary = BinaryConfigWriter.Serialize(file, rows, columns);

        var outputs = config.GetOutputDirectories(file);
        batch.Stage(Path.Combine(outputs.Json, name + ".json"), json, file);
        batch.Stage(Path.Combine(outputs.Binary, name + ".bytes"), binary.Span, file);
        batch.StageModel(Path.Combine(outputs.Models, modelName + "Model.cs"), model, file);
        usedOutputs.Add(outputs);
        count++;
    }

    batch.Publish();
    Console.WriteLine($"转换完成，共导出 {count} 张表。");
    foreach (string directory in usedOutputs.Select(outputs => outputs.Json).Distinct().Order())
        Console.WriteLine($"JSON 输出目录：{directory}");
    foreach (string directory in usedOutputs.Select(outputs => outputs.Binary).Distinct().Order())
        Console.WriteLine($"二进制输出目录：{directory}");
    foreach (string directory in usedOutputs.Select(outputs => outputs.Models).Distinct().Order())
        Console.WriteLine($"C# 输出目录：{directory}");
}

static string GetModelName(string workbookName, string workbookPath)
{
    // 只对 LevelConfig/Level_N 下的表去掉模型后缀，普通表名保持原样。
    for (var folder = Directory.GetParent(workbookPath); folder?.Parent != null; folder = folder.Parent)
    {
        if (!folder.Parent.Name.Equals("LevelConfig", StringComparison.OrdinalIgnoreCase) ||
            !folder.Name.StartsWith("Level_", StringComparison.OrdinalIgnoreCase))
            continue;

        string number = folder.Name["Level_".Length..];
        if (number.Length == 0 || number.AsSpan().IndexOfAnyExceptInRange('0', '9') >= 0)
            throw new InvalidDataException($"关卡目录 {folder.FullName} 应命名为 Level_编号。");

        string suffix = "_" + number;
        if (workbookName.Length <= suffix.Length || !workbookName.EndsWith(suffix, StringComparison.Ordinal))
            throw new InvalidDataException($"关卡表 {workbookPath} 的文件名必须以 {suffix} 结尾，与目录 {folder.Name} 一致。");

        return workbookName[..^suffix.Length];
    }

    return workbookName;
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
        Type scalarType = scalarName switch
        {
            "int" => typeof(int),
            "long" => typeof(long),
            "float" => typeof(float),
            "double" => typeof(double),
            "bool" => typeof(bool),
            "char" => typeof(char),
            "string" => typeof(string),
            _ => throw new InvalidDataException($"{path} 的 {typeCell.Address} 使用了不支持的字段类型 {typeName}。")
        };

        columns.Add(new ExportColumn(index, name, typeName, scalarType, isArray));
    }

    return columns;
}

static object? ReadValue(ExcelRangeBase cell, ExportColumn column)
{
    Type scalarType = column.ScalarType;
    if (column.IsArray)
    {
        string[] values = cell.Value is null ? [] : cell.Text.Split('^');
        Array array = Array.CreateInstance(scalarType, values.Length);
        for (int index = 0; index < values.Length; index++)
            array.SetValue(Convert.ChangeType(values[index], scalarType), index);
        return array;
    }

    if (cell.Value is not null)
        return Convert.ChangeType(cell.Value, scalarType);
    if (column.ScalarType == typeof(string))
        return string.Empty;

    return Activator.CreateInstance(scalarType);
}

sealed record ExportColumn(int Index, string Name, string TypeName, Type ScalarType, bool IsArray)
{
    public Type ValueType { get; } = IsArray ? ScalarType.MakeArrayType() : ScalarType;
}
