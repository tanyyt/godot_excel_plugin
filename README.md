# GodotExcelPlugin

Godot 4（.NET / C#）的 Excel 导入插件：在 **Godot 编辑器**中把 `.xlsx` / `.xls` / `.xlsb` 文件自动导入为 Godot 原生的 `Resource`（`.res`，类型为 `ExcelResource`），运行时直接用 `ResourceLoader` 读取，游戏代码里不需要再解析 Excel。

工作流程：

```text
Excel(.xlsx / .xls / .xlsb)
        │  编辑器内自动导入（ExcelImportPlugin）
        ▼
ExcelResource(.res，每个 sheet 一张表)
        │  运行时 ResourceLoader.Load
        ▼
C# 代码按 sheet 名 + 行字典读取数据
```

## 环境要求

- Godot 4.x 的 **.NET（C# / Mono）版本**，普通 GDScript 版 Godot 无法使用本插件；
- 已安装对应版本的 .NET SDK（首次构建/还原 NuGet 时需要联网）；
- 本仓库开发环境为 `Godot.NET.Sdk 4.7.1` + `net10.0`，集成到你的项目后按主项目自身的 Godot 版本和目标框架编译；
- 插件源码使用了 C# 12 的集合表达式，主项目目标框架建议为 .NET 8.0 及以上；若使用更低版本的目标框架，需要在主项目 `.csproj` 中显式开启 `<LangVersion>12</LangVersion>`。

## 安装

### 1. 把插件源码放进主项目的 addons 目录

Godot 只会扫描 `res://addons/` 下的插件，因此需要把本仓库（至少以下 4 个文件）放到你的 Godot 主项目中：

```text
你的Godot项目/
├── project.godot
├── 你的项目.csproj          ← 第 2 步需要修改
└── addons/
    └── GodotExcelPlugin/
        ├── plugin.cfg
        ├── GodotExcelPlugin.cs
        ├── ExcelImportPlugin.cs
        └── ExcelResource.cs
```

如果整仓库拷贝，可以删掉 `atrifacts/`、`.git/`、`bin/`、`obj/` 等目录。仓库自带的 `GodotExcelPlugin.csproj`、`.sln`、`Directory.Build.props` 只用于本仓库独立开发/编译时使用，**主项目不会引用它们**。

### 2. 在主项目的 .csproj 中添加 ExcelDataReader 依赖（必须）

Godot 会把主项目目录下（包括 `addons/`）的所有 `.cs` 文件编译进**同一个程序集**，而 `ExcelImportPlugin.cs` 在编辑器里解析 Excel 时依赖 `ExcelDataReader`。因此只把插件文件放进 addons 是不够的，必须让 **Godot 主项目的 `.csproj`**（不是本仓库自带的 `GodotExcelPlugin.csproj`）显式引用该 NuGet 包。

在 `<Project>` 根节点内加入：

```xml
<ItemGroup Condition="'$(Configuration)' == 'Debug'">
    <PackageReference Include="ExcelDataReader" Version="3.9.0" />
</ItemGroup>
```

说明：

- 引用只放在 **Debug** 条件下即可：Excel 导入只发生在编辑器里，Godot 编辑器默认以 Debug 配置编译 C# 程序集；
- 插件入口与导入器整体被 `#if TOOLS` 包裹，导出游戏（Release）时不会编译这部分编辑器代码，而 `ExcelResource.cs` 本身不依赖 ExcelDataReader，所以 Release 导出不需要这个包；
- 如果你把编辑器的构建配置改成了 Release（很少见），编译会因缺少该引用而失败，需要自行放宽条件；
- 添加引用后重新构建一次，Godot 会自动执行 NuGet 还原。

### 3. 构建并启用插件

1. 用 Godot **.NET 版**打开主项目（新增的 C# 文件会被自动扫描）；
2. 先构建一次：点击编辑器右上角的 Build 按钮，或直接运行任意场景触发构建；
3. 打开 **Project → Project Settings → Plugins** 选项卡，找到 **GodotExcelPlugin**，勾选 **Enable**。

启用后，把 `.xlsx` 等文件放进项目任意目录，Godot 会自动用 **GodotExcel** 导入器导入，无需其它操作。

## Excel 文件格式

导入规则由 [ExcelImportPlugin.cs](ExcelImportPlugin.cs) 定义，要点如下：

- 每个工作表（sheet）会独立成为一张表，sheet 名就是运行时读取数据的 key；名为 `_links` 的工作表是跨表跳转辅助表，会被跳过；
- **第 1 行**：列名（字段名），必须是文本单元格；列名为空或被合并的列会被忽略；
- **第 2 行**：列类型，填写 `Variant.Type` 的枚举名（区分大小写，例如 `Int`、`String` 而不是 `int`）；
- **第 3 行起**：数据行；
- 某行**第一列为空**时整行被跳过，整行都为空的行也会被跳过；
- 空白单元格：`String` 列写入空字符串，其它类型直接跳过该字段（读取出来的行里可能没有这个 key）；
- `Bool` / `Int` / `Float` / `String` 列会校验 Excel 单元格的真实类型（例如 Bool 列必须是真正的布尔单元格、String 列不要填成数字格式），不一致的单元格会打警告并跳过该字段。

支持的字段类型：

- 基础类型：`Bool`、`Int`、`Float`、`String`；
- 几何/数学类型：`Vector2`、`Vector2I`、`Vector3`、`Vector3I`、`Vector4`、`Vector4I`、`Quaternion`；
- 数组类型：`PackedByteArray`、`PackedInt32Array`、`PackedInt64Array`、`PackedFloat32Array`、`PackedFloat64Array`、`PackedStringArray`、`PackedVector2Array`、`PackedVector3Array`、`PackedColorArray`、`PackedVector4Array`；
- 字典类型：`Dictionary;KeyType:ValueType`，其中 KeyType / ValueType 取上述基础或几何类型名。

分隔符规则（写在单元格文本里）：

- 数组元素之间用 `|` 分隔，例如 `武器|近战`；
- 字典的键值对之间用 `;` 分隔，键与值之间用 `:` 分隔，例如 `攻击:5;耐久:10`；
- 带多个参数的构造类型（如 `Vector2`）参数之间用 `,` 分隔，例如 `1,2`。

示例（一个 sheet 的实际内容，A1 为第一个单元格）：

```text
       A          B          C         D                  E
1      id         name       price     tags               attrs
2      Int        String     Float     PackedStringArray  Dictionary;String:Int
3      1          剑          100.5     武器|近战           攻击:5;耐久:10
4      2          盾          50        防具               防御:3
```

## 运行时读取

把 Excel 文件放进项目（例如 `res://data/items.xlsx`）并确认已导入成功后，运行时仍然**用 `.xlsx` 源文件路径加载**，Godot 会重定向到导入生成的 `.res`：

```csharp
using Godot;
using GodotExcelPlugin;

public partial class ItemTable : Node
{
    public override void _Ready()
    {
        // 加载路径写 Excel 源文件路径，Godot 会重定向到 .godot/imported 下的导入产物
        var excel = ResourceLoader.Load<ExcelResource>("res://data/items.xlsx");
        if (excel == null)
        {
            GD.PushError("加载 items.xlsx 失败");
            return;
        }

        // 推荐：用 TryGetSheet 避免 sheet 不存在时抛异常
        if (!excel.TryGetSheet("装备", out var rows))
        {
            GD.PushError("表格中不存在 sheet：装备");
            return;
        }

        foreach (var row in rows)
        {
            var id = row["id"].AsInt32();
            var name = row["name"].AsString();
            var price = row["price"].AsSingle();
            GD.Print($"{id} / {name} / {price}");
        }

        // 也可以直接下标访问：var rows = excel["装备"];
    }
}
```

几点说明：

- `ExcelResource` 属于 `GodotExcelPlugin` 命名空间，需要 `using GodotExcelPlugin;`；插件源码与主项目代码编译在同一个程序集里，所以可以直接使用；
- 空白单元格对应的字段不会写入行字典，取值前建议先 `row.ContainsKey(...)` 或用 `TryGetValue` 判断；
- 修改 Excel 内容并保存后，编辑器会检测到文件变化并自动重新导入；也可以在文件系统面板选中文件，在 **Import** 面板点击 **Reimport**。

## 常见问题

**编译报错找不到 ExcelDataReader / `ExcelDataReader` 命名空间不存在**

确认是在 **Godot 主项目的 `.csproj`**（而非本仓库自带的 csproj）中添加了第 2 步的 `PackageReference`，并重新构建过一次。

**导入时报 `FieldType is not correct`**

第 2 行的类型名写错或大小写不对（例如写了 `int` 而不是 `Int`），检查类型名是否与 `Variant.Type` 枚举一致。

**导入时报 `FieldType not match`**

Excel 单元格的真实类型与第 2 行声明的类型不一致，例如 `Bool` 列里填了文本、`String` 列里填了数字格式。把单元格类型改成与声明一致即可。

**为什么导出游戏不需要 ExcelDataReader？**

导入只发生在编辑器里；插件入口和导入器都被 `#if TOOLS` 包裹，Release 导出时不会编译，运行时读取的是导入后的 `ExcelResource` 数据。
