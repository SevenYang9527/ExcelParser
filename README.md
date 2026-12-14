# ExcelParser 使用说明

ExcelParser 将 Excel 数据表批量导出为 JSON、MemoryPack 二进制和 C# 配置模型。每个包含数据的工作簿会生成一个 `.json` 和一个 `.bytes` 文件。同类关卡表共用一个 C# 模型文件。

## 下载和运行

1. 在 [GitHub Releases](https://github.com/SevenYang9527/ExcelParser/releases) 下载 `ExcelParser-v1.0.0-win-x64.zip`，完整解压到可写目录。此压缩包适用于 Windows x64，自带 .NET 8 运行时。
2. 双击解压目录中的 `生成配置.bat`。自带的 `ClubActiveTask.xlsx` 和 `Globle.xlsx` 可以直接试跑。`CommonConfig.xlsx` 和 `PropConfig.xlsx` 可作为填写模板，补充数据行后即可导出。
3. v1.0.0 的 JSON 位于 `JsonData\Json`，C# 模型位于 `JsonData\Byte`。三路导出使用下面的当前源码版本。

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
- 工作簿文件名和第 3 行的字段名会参与生成 C# 类型或字段。使用可作为 C# 标识符的名称，例如 `Items` 和 `Rewards`。导出的字段名必须唯一。

示例生成 `Items.json`、`Items.bytes` 和 `ItemsConfigModel.cs`。JSON 最外层是工作簿文件名，下一层按记录 ID 索引。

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

`.bytes` 使用 MemoryPack。将同一次导出的 C# 模型加入 Unity 项目后，可以用 `MemoryPackSerializer.Deserialize<ItemsConfigModel>(textAsset.bytes)` 读取 `Items.bytes`。自定义 C# 模板时，模型应保留一个字典成员，记录的序列化字段应按表格列顺序排列。

### 各字段类型怎么填

第 2 行填写类型名，从第 5 行起按下表填写数据。每个数组放在**一个单元格**里，元素用半角 `^` 分隔。直接输入示例中的内容即可。

| 单值类型 | 单值填写示例 | 数组类型 | 一个单元格内的数组示例 | 空白单值的默认值 |
| --- | --- | --- | --- | --- |
| `int`（32 位整数） | `-12` | `int[]` | `10^20^30` | `0` |
| `long`（64 位整数） | `9007199254740993` | `long[]` | `9007199254740993^9007199254740995` | `0` |
| `float`（单精度小数） | `0.75` | `float[]` | `0.75^1.5^-2.25` | `0` |
| `double`（双精度小数） | `3.14159265358979` | `double[]` | `3.14159265358979^0.125` | `0` |
| `bool`（布尔值） | `TRUE` 或 `FALSE` | `bool[]` | `TRUE^FALSE^TRUE` | `false` |
| `char`（单字符） | `甲` 或 `A` | `char[]` | `甲^乙^A` | `"\u0000"`（空字符的 JSON 表示） |
| `string`（文本） | `木剑` 或 `00123` | `string[]` | `木剑^盾牌^00123` | `""`（空字符串） |

- `int` 和 `long` 填整数，`float` 和 `double` 可填小数。小数分隔符应与运行程序的系统区域设置一致，上表使用小数点 `.`。
- 填写 16 位及以上的 `long` 单值，或填写要保留前导零的编号时，先把 Excel 数据单元格设为「文本」，再输入原值。Excel 对数值单元格只保留 15 位有效数字。 [Microsoft 的 Excel 数字与文本说明](https://support.microsoft.com/en-us/excel/keeping-leading-zeros-and-large-numbers)
- `char` 填单个字母、数字或常用汉字，例如 `A`、`7` 或 `甲`。填写数字字符时，将单元格设为「文本」。`char[]` 的每个元素也按单个字符填写。
- 数组可以把数据单元格设为「文本」后再填。元素直接用 `^` 相连。这个符号会拆分元素，因此 `string[]` 的单个元素中也应避免使用它。整个数组单元格留空会导出为 `[]`。

## 修改输入和输出目录

打开 `导出配置.xlsx` 的第一个工作表，按需修改以下单元格。自定义目录时可以直接填写绝对路径。

| 单元格 | 用途 | 默认目录 |
| --- | --- | --- |
| `B1` | Excel 输入根目录 | `数据表` |
| `B2` | JSON 输出 | `JsonData\Json` |
| `B3` | MemoryPack `.bytes` 输出 | `JsonData\Byte` |
| `B4` | C# `.cs` 输出 | `JsonData\Cs` |

`B1` 填一次根目录即可。程序会扫描根目录及其各级子目录。只想导出某一个目录的表时，可以直接把 `B1` 指向那个目录。三种输出路径可以填同一个目录。旧配置如果只有 `B1` 到 `B3`，请在 `B4` 补填 C# 输出路径。

保存配置和数据表后重新运行。所有表校验通过后，程序才替换本次生成的同名文件，并在窗口中列出三种实际输出目录。源表删除、改名或调整输出目录后，可以手动清理对应的旧产物。

### 按输入目录指定输出位置

需要一次扫描整个根目录，同时把部分子目录的表导出到单独的位置时，在 `导出配置.xlsx` 中新增名为 `目录映射` 的工作表。第 1 行填写列名，从第 2 行起每行填写一条规则。

| A 列　输入目录 | B 列　JSON 输出目录 | C 列　二进制输出目录 | D 列　C# 输出目录 |
| --- | --- | --- | --- |
| `LevelConfig` | `JsonData\关卡` | 留空 | 留空 |
| `LevelConfig\Level_1` | `JsonData\第一关\Json` | `JsonData\第一关\Byte` | `JsonData\第一关\Cs` |

- A 列的相对路径以 `B1` 为基准，可填 `.` 表示根目录。绝对路径也可以使用，输入目录须在 `B1` 的扫描范围内。
- B 列接收 JSON。C 列或 D 列留空时，对应的文件也放到 B 列目录。三个输出列都可以填绝对路径，相对路径以 `导出配置.xlsx` 所在目录为基准。
- 规则适用于所填目录和它的子目录。上例中，`Level_1` 下的工作簿走第二条规则，`LevelConfig` 下的其他工作簿走第一条规则。没有匹配的工作簿使用 `B2`、`B3`、`B4`。
- 旧映射表如果把 `C1` 写成 `C# 输出目录` 且 D 列未填写，该条规则继续把 C 列用于 C#，二进制放到 B 列。改用四列时，请将原来的 C# 路径移到 D 列，再设置 C 列的二进制路径。
- 不同工作簿生成到同一条 JSON 或 `.bytes` 路径时，程序会报出两个源路径并停止整批导出。导出到同一路径且内容相同的 `.cs` 会合并为一份，字段结构有差异则会报错。

#### 按关卡目录名自动分配路径

在 `目录映射` 中填一条规则就能处理 `LevelConfig` 下的所有直接子目录及其后代。末尾的 `*` 匹配这一层目录，输出路径中的 `{level}` 会替换为实际目录名，例如 `Level_2`。有多条匹配时使用最深一层的规则。同一层中精确匹配优先于通配规则。

| A 列　输入目录 | B 列　JSON 输出目录 | C 列　二进制输出目录 | D 列　C# 输出目录 |
| --- | --- | --- | --- |
| `LevelConfig\*` | `..\..\Client\WhatsHidden_UnityProject\Assets\CustomRes\LevelConfigs\{level}\Config\Json` | `..\..\Client\WhatsHidden_UnityProject\Assets\CustomRes\LevelConfigs\{level}\Config\Byte` | `..\..\Client\WhatsHidden_UnityProject\Assets\Scripts\GameScripts\ConfigModel` |

示例相对路径以 `Common\Design` 下的 `导出配置.xlsx` 为基准。程序会自动创建缺少的输出目录。直接放在 `LevelConfig` 目录中的工作簿使用针对 `LevelConfig` 的普通映射或默认输出。

#### 关卡表命名和 Unity 加载

在 `数据表/LevelConfig/Level_N/` 下，所有工作簿的文件名都要以当前目录的 `_N` 结尾，子目录内也适用。漏写编号或与目录不符时，导表会报告源文件名并停止发布。关卡目录外的普通表沿用原名。

| 第 2 关工作簿 | JSON 文件、JSON 根键与二进制的基础名 | 各关共用的 C# 模型 |
| --- | --- | --- |
| `LevelNode_2.xlsx` | `LevelNode_2` | `LevelNodeConfigModel.cs` |
| `LevelOperation_2.xlsx` | `LevelOperation_2` | `LevelOperationConfigModel.cs` |
| `LevelGoal_2.xlsx` | `LevelGoal_2` | `LevelGoalConfigModel.cs` |
| `LevelEvent_2.xlsx` | `LevelEvent_2` | `LevelEventConfigModel.cs` |
| `LevelEventDialog_2.xlsx` | `LevelEventDialog_2` | `LevelEventDialogConfigModel.cs` |
| `LevelEventChangePicture_2.xlsx` | `LevelEventChangePicture_2` | `LevelEventChangePictureConfigModel.cs` |
| `LevelScene_2.xlsx` | `LevelScene_2` | `LevelSceneConfigModel.cs` |

新增的表也采用同一规则。例如 `LevelEventStoryboard_12.xlsx` 生成 `LevelEventStoryboard_12.json` 和 `LevelEventStoryboard_12.bytes`，与其他关卡共享 `LevelEventStoryboardConfigModel.cs`。各关同类表的导出字段名称、类型、顺序必须一致，C# 输出路径应指向同一个目录。

WhatsHidden 的 YooAsset 将关卡配置收集为 `LevelConfigs/Level_<编号>/Config/Byte/<表名>`。下面的调用分别加载第二关的事件和场景，解析结果按模型类型和资源地址缓存。

```csharp
var events = await ConfigManager.Instance.GetLevelConfigAsync<LevelEventConfigModel>(2);
var scene = await ConfigManager.Instance.GetLevelConfigAsync<LevelSceneConfigModel>(2);
```

如需按自定义表名加载，可将地址传给 `GetConfigAsync<T>(address)`。使用 YooAsset 离线或远程资源包时，需用更新后的收集规则重建资源包，使新增关卡配置进入资源清单。

## 排查导出失败

- 报告 ID 重复时，按窗口显示的两个单元格地址检查 A 列。
- 报告值无法转换时，对照报错单元格与第 2 行的类型。数组需使用半角 `^`，数值应按对应类型填写。
- 找不到配置时，确认 `生成配置.bat`、`导出配置.xlsx`、`生成C#模板.txt` 和程序子目录一起解压，并检查配置中的输入路径。
- 提示文件被占用时，关闭正在使用该输出文件的应用后重试。如果另一个导出正在运行，等它完成后再尝试。

Excel 读取依赖 EPPlus，程序使用其非商业许可模式。商业使用需遵守 EPPlus 的商业许可条款。
