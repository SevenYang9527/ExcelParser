using OfficeOpenXml;

sealed class ExportConfiguration(
    string inputDirectory,
    OutputDirectories defaultOutputs,
    Dictionary<string, OutputDirectories> folderOutputs,
    Dictionary<string, OutputDirectories> childFolderOutputs)
{
    private const string MappingSheetName = "目录映射";
    private static readonly StringComparer PathComparer = OperatingSystem.IsWindows()
        ? StringComparer.OrdinalIgnoreCase
        : StringComparer.Ordinal;

    public string InputDirectory { get; } = inputDirectory;

    public OutputDirectories GetOutputDirectories(string workbookPath)
    {
        for (string? directory = Path.GetDirectoryName(workbookPath); directory is not null;
             directory = Path.GetDirectoryName(directory))
        {
            if (folderOutputs.TryGetValue(directory, out var outputs))
                return outputs;
            if (PathComparer.Equals(directory, InputDirectory))
                break;

            string? parent = Path.GetDirectoryName(directory);
            if (parent is not null && childFolderOutputs.TryGetValue(parent, out var template))
                return template.ForLevel(Path.GetFileName(directory));
        }

        return defaultOutputs;
    }

    public static ExportConfiguration Read(string configPath, string applicationDirectory)
    {
        if (!File.Exists(configPath))
            throw new FileNotFoundException($"找不到导出配置：{configPath}", configPath);

        using var package = new ExcelPackage(new FileInfo(configPath));
        var sheet = package.Workbook.Worksheets.FirstOrDefault(sheet => sheet.Name != MappingSheetName);
        if (sheet is null)
            throw new InvalidDataException($"{configPath} 缺少配置工作表。");

        string ReadDefaultDirectory(int row)
        {
            string path = sheet.Cells[row, 2].Text;
            if (string.IsNullOrWhiteSpace(path))
                throw new InvalidDataException($"{configPath} 的 B{row} 缺少目录路径。");

            // 保留配置表的相对路径规则：从 DLL 路径算起，..\\.. 指向配置目录。
            return Path.TrimEndingDirectorySeparator(Path.GetFullPath(Path.Combine(applicationDirectory, "ExcelParser.dll", path)));
        }

        string inputDirectory = ReadDefaultDirectory(1);
        var defaultOutputs = new OutputDirectories(ReadDefaultDirectory(2), ReadDefaultDirectory(3), ReadDefaultDirectory(4));
        string configDirectory = Path.GetDirectoryName(configPath)!;
        var mappings = new Dictionary<string, OutputDirectories>(PathComparer);
        var childMappings = new Dictionary<string, OutputDirectories>(PathComparer);
        if (package.Workbook.Worksheets[MappingSheetName] is { } mappingSheet)
        {
            int lastRow = mappingSheet.Dimension?.End.Row ?? 0;
            for (int row = 2; row <= lastRow; row++)
            {
                string input = mappingSheet.Cells[row, 1].Text.Trim();
                string json = mappingSheet.Cells[row, 2].Text.Trim();
                string binary = mappingSheet.Cells[row, 3].Text.Trim();
                string models = mappingSheet.Cells[row, 4].Text.Trim();
                if (input.Length == 0 && json.Length == 0 && binary.Length == 0 && models.Length == 0)
                    continue;

                string location = $"{configPath} 的 {MappingSheetName} 第 {row} 行";
                if (input.Length == 0 || json.Length == 0)
                    throw new InvalidDataException($"{location} 必须填写 A 列输入目录和 B 列输出目录。");

                int wildcard = input.IndexOf('*');
                bool matchesChildren = wildcard >= 0;
                if (matchesChildren && (wildcard != input.Length - 1 || !Path.EndsInDirectorySeparator(input[..^1])))
                    throw new InvalidDataException($"{location} 的通配符必须是输入目录最后一级，例如 LevelConfig\\*。");

                string inputPath = matchesChildren ? input[..^1] : input;
                string directory = Path.TrimEndingDirectorySeparator(Path.GetFullPath(inputPath, inputDirectory));
                string relative = Path.GetRelativePath(inputDirectory, directory);
                if (Path.IsPathRooted(relative) || relative == ".." || relative.StartsWith(".." + Path.DirectorySeparatorChar, StringComparison.Ordinal))
                    throw new InvalidDataException($"{location} 的输入目录必须位于 B1 根目录内。");

                string jsonDirectory = Path.GetFullPath(json, configDirectory);
                // 兼容旧映射表中把 C 列明确标成 C# 的规则。
                if (models.Length == 0 && mappingSheet.Cells[1, 4].Text.Trim().Length == 0 &&
                    mappingSheet.Cells[1, 3].Text.Contains("C#", StringComparison.OrdinalIgnoreCase))
                {
                    models = binary;
                    binary = string.Empty;
                }

                string binaryDirectory = binary.Length == 0 ? jsonDirectory : Path.GetFullPath(binary, configDirectory);
                string modelDirectory = models.Length == 0 ? jsonDirectory : Path.GetFullPath(models, configDirectory);
                var rules = matchesChildren ? childMappings : mappings;
                if (!rules.TryAdd(directory, new OutputDirectories(jsonDirectory, binaryDirectory, modelDirectory)))
                    throw new InvalidDataException($"{location} 重复配置了输入目录规则 {input}。");
            }
        }

        return new ExportConfiguration(inputDirectory, defaultOutputs, mappings, childMappings);
    }
}

sealed record OutputDirectories(string Json, string Binary, string Models)
{
    private const string LevelPlaceholder = "{level}";

    public OutputDirectories ForLevel(string name) => new(
        Json.Replace(LevelPlaceholder, name, StringComparison.Ordinal),
        Binary.Replace(LevelPlaceholder, name, StringComparison.Ordinal),
        Models.Replace(LevelPlaceholder, name, StringComparison.Ordinal));
}
