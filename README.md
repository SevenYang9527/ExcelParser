# ExcelParser 使用说明

ExcelParser 将 Excel 数据表批量导出为 JSON 和 C# 配置模型。每个包含数据的工作簿会生成一个 JSON 文件和一个 C# 模型文件。

## 下载和运行

1. 在 [GitHub Releases](https://github.com/SevenYang9527/ExcelParser/releases) 下载 `ExcelParser-v1.0.0-win-x64.zip`，完整解压到可写目录。此压缩包适用于 Windows x64，自带 .NET 8 运行时。
2. 双击解压目录中的 `生成配置.bat`。自带的 `ClubActiveTask.xlsx` 和 `Globle.xlsx` 可以直接试跑。`CommonConfig.xlsx` 和 `PropConfig.xlsx` 可作为填写模板，补充数据行后即可导出。
3. 窗口显示「转换完成」后，到 `JsonData\Json` 查看 JSON，到 `JsonData\Byte` 查看 C# 模型。

如果从源码运行，安装能构建 .NET 8 项目的 .NET SDK，再双击 `bin\Debug\生成配置.bat`。首次运行时脚本会构建程序，配置、输入和输出目录均位于 `bin\Debug` 下。

## 填写 Excel 数据表

将数据表放到 `数据表` 目录。支持 `.xlsx`、`.xlsm`、`.xltx` 和 `.xltm`。程序读取该目录下每个工作簿的第一个工作表。下面是 `Items.xlsx` 的完整示例。

| Excel 行号 | A 列 | B 列 | C 列 | D 列 |
| --- | --- | --- | --- | --- |
| 1（说明，可留空） | 道具编号 | 道具名称 | 奖励列表 | 策划备注 |
| 2（类型） | `int` | `string` | `int[]` | `string` |
| 3（字段名） | `ID` | `Name` | `Rewards` | `Note` |
| 4（导出标记） | `C` | `C` | `C` | 留空 |
| 5（第一条数据） | `1001` | 木剑 | `10^20^30` | 新手道具 |

- 第 5 行起每行是一条记录。A 列的显示文本用作 JSON 中的记录 ID，必须唯一。A 列留空会跳过该行。若 ID 包含前导零，可将 A 列设为文本格式。
- 第 4 行填大写 `C` 的列会进入 JSON 和 C# 模型。A 列即使没有标记 `C`，仍用作记录 ID。
- 支持 `int`、`long`、`float`、`double`、`bool`、`char`、`string` 及其一维数组类型。数组元素用 `^` 分隔，例如 `10^20^30`。空数组单元格导出为 `[]`。
- 工作簿文件名和第 3 行的字段名会参与生成 C# 类型或字段。使用可作为 C# 标识符的名称，例如 `Items` 和 `Rewards`。导出的字段名必须唯一。

示例生成 `Items.json` 和 `ItemsConfigModel.cs`。JSON 最外层是工作簿文件名，下一层按记录 ID 索引。

```json
{
  "Items": {
    "1001": {
      "ID": 1001,
      "Name": "木剑",
      "Rewards": [10, 20, 30]
    }
  }
}
```

附带的 C# 模板使用 UnityEngine 和 MemoryPack。将生成的模型加入 Unity 项目时，项目需提供 MemoryPack。

## 修改输入和输出目录

打开 `导出配置.xlsx` 的第一个工作表，按需修改以下单元格。自定义目录时可以直接填写绝对路径。

| 单元格 | 用途 | 默认目录 |
| --- | --- | --- |
| `B1` | Excel 输入 | `数据表` |
| `B2` | JSON 输出 | `JsonData\Json` |
| `B3` | C# 输出 | `JsonData\Byte` |

保存配置和数据表后重新运行。所有表校验通过后，程序才替换本次生成的同名文件。源表删除或改名后，可以手动清理对应的旧产物。

## 排查导出失败

- 报告 ID 重复时，按窗口显示的两个单元格地址检查 A 列。
- 报告值无法转换时，对照报错单元格与第 2 行的类型。数组需使用半角 `^`，数值应按对应类型填写。
- 找不到配置时，确认 `生成配置.bat`、`导出配置.xlsx`、`生成C#模板.txt` 和程序子目录一起解压，并检查配置中的输入路径。
- 提示文件被占用时，关闭正在使用该输出文件的应用后重试。如果另一个导出正在运行，等它完成后再尝试。

Excel 读取依赖 EPPlus，程序使用其非商业许可模式。商业使用需遵守 EPPlus 的商业许可条款。
