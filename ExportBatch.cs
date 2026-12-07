using System.Security.Cryptography;
using System.Text;

sealed class ExportBatch : IDisposable
{
    private static readonly StringComparer PathComparer = OperatingSystem.IsWindows()
        ? StringComparer.OrdinalIgnoreCase
        : StringComparer.Ordinal;

    private readonly Dictionary<string, StagedFile> files = new(PathComparer);

    public void Stage(string destination, string contents, string sourceWorkbook) =>
        File.WriteAllText(Reserve(destination, sourceWorkbook), contents);

    public void StageModel(string destination, string contents, string sourceWorkbook)
    {
        // 不同关卡的同名工作簿可以共用完全相同的 C# 模型。
        if (files.TryGetValue(destination, out var existing) &&
            string.Equals(File.ReadAllText(existing.TemporaryPath), contents, StringComparison.Ordinal))
            return;

        Stage(destination, contents, sourceWorkbook);
    }

    public void Stage(string destination, ReadOnlySpan<byte> contents, string sourceWorkbook)
    {
        using var stream = File.Create(Reserve(destination, sourceWorkbook));
        stream.Write(contents);
    }

    private string Reserve(string destination, string sourceWorkbook)
    {
        string directory = Path.GetDirectoryName(destination)!;
        Directory.CreateDirectory(directory);
        string prefix = Path.Combine(directory, $".excelparser-{Guid.NewGuid():N}");
        var file = new StagedFile(destination, prefix + ".tmp", prefix + ".bak", sourceWorkbook);
        if (!files.TryAdd(destination, file))
            throw new InvalidDataException(
                $"两个工作簿将生成同一个文件 {destination}：{files[destination].SourceWorkbook} 与 {sourceWorkbook}。");

        return file.TemporaryPath;
    }

    public void Publish()
    {
        var locks = new List<Mutex>();
        var published = new Stack<(StagedFile File, bool HadOriginal)>();
        try
        {
            foreach (string directory in files.Keys.Select(path => Path.GetDirectoryName(path)!)
                         .Distinct(PathComparer).Order(PathComparer))
            {
                locks.Add(LockDirectory(directory));
            }

            foreach (var file in files.Values)
            {
                bool hadOriginal = File.Exists(file.Destination);
                if (hadOriginal)
                {
                    published.Push((file, hadOriginal));
                    File.Replace(file.TemporaryPath, file.Destination, file.BackupPath);
                }
                else
                {
                    File.Move(file.TemporaryPath, file.Destination);
                    published.Push((file, hadOriginal));
                }
            }

            foreach (var (file, hadOriginal) in published)
            {
                if (hadOriginal)
                    DeleteTemporaryFile(file.BackupPath);
            }
        }
        catch
        {
            while (published.TryPop(out var entry))
            {
                var file = entry.File;
                try
                {
                    if (entry.HadOriginal)
                    {
                        if (File.Exists(file.BackupPath))
                            File.Move(file.BackupPath, file.Destination, overwrite: true);
                    }
                    else
                    {
                        File.Delete(file.Destination);
                    }
                }
                catch (Exception error) when (error is IOException or UnauthorizedAccessException)
                {
                    string backup = entry.HadOriginal ? $"原文件备份位于 {file.BackupPath}。" : string.Empty;
                    Console.Error.WriteLine($"无法还原 {file.Destination}。{backup}{error.Message}");
                }
            }

            throw;
        }
        finally
        {
            foreach (var mutex in locks)
            {
                mutex.ReleaseMutex();
                mutex.Dispose();
            }
        }
    }

    public void Dispose()
    {
        foreach (var file in files.Values)
            DeleteTemporaryFile(file.TemporaryPath);
    }

    private static Mutex LockDirectory(string directory)
    {
        string key = OperatingSystem.IsWindows() ? directory.ToUpperInvariant() : directory;
        string hash = Convert.ToHexString(SHA256.HashData(Encoding.UTF8.GetBytes(key)));
        var mutex = new Mutex(initiallyOwned: false, "ExcelParser-" + hash);
        try
        {
            if (mutex.WaitOne(0))
                return mutex;
        }
        catch (AbandonedMutexException)
        {
            return mutex;
        }
        catch
        {
            mutex.Dispose();
            throw;
        }

        mutex.Dispose();
        throw new IOException($"另一个导出正在写入 {directory}，请稍后重试。");
    }

    private static void DeleteTemporaryFile(string path)
    {
        try
        {
            File.Delete(path);
        }
        catch (Exception error) when (error is IOException or UnauthorizedAccessException)
        {
            Console.Error.WriteLine($"无法删除临时文件 {path}。{error.Message}");
        }
    }

    private sealed record StagedFile(string Destination, string TemporaryPath, string BackupPath, string SourceWorkbook);
}
