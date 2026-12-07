using System.Buffers;
using MemoryPack;

static class BinaryConfigWriter
{
    public static ReadOnlyMemory<byte> Serialize(
        string workbookPath,
        IReadOnlyDictionary<string, Dictionary<string, object?>> rows,
        IReadOnlyList<ExportColumn> columns)
    {
        const int maxMemoryPackMembers = 249;
        if (columns.Count > maxMemoryPackMembers)
            throw new InvalidDataException($"{workbookPath} 的导出字段超过 MemoryPack 限制（{maxMemoryPackMembers} 列）。");

        var buffer = new ArrayBufferWriter<byte>();
        using var state = MemoryPackWriterOptionalStatePool.Rent(MemoryPackSerializerOptions.Default);
        var writer = new MemoryPackWriter<ArrayBufferWriter<byte>>(ref buffer, state);

        // 与 C# 模板中的模型结构一致：单个字典成员，字典的值按表格列顺序写字段。
        writer.WriteObjectHeader(1);
        writer.WriteCollectionHeader(rows.Count);
        foreach (var (id, fields) in rows)
        {
            writer.WriteString(id);
            writer.WriteObjectHeader((byte)columns.Count);
            foreach (var column in columns)
                writer.WriteValue(column.ValueType, fields[column.Name]);
        }

        writer.Flush();
        return buffer.WrittenMemory;
    }
}
