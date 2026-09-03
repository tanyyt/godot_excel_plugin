using System.Collections;
using System.Diagnostics.CodeAnalysis;
using Godot;
using Godot.Collections;

namespace GodotExcelPlugin;

/// <summary>
/// Excel导出后的结果
/// </summary>
[GlobalClass]
internal sealed partial class ExcelResource : Resource,
    IEnumerable<KeyValuePair<string, Array<Godot.Collections.Dictionary<string, Variant>>>>
{
    [Export] private Godot.Collections.Dictionary<string, Array<Godot.Collections.Dictionary<string, Variant>>> _sheets;

    /// <summary>
    /// 获取表格
    /// </summary>
    /// <param name="sheetName"></param>
    public Array<Godot.Collections.Dictionary<string, Variant>> this[string sheetName]
    {
        get => _sheets[sheetName];
    }

    /// <summary>
    /// 尝试获取表格
    /// </summary>
    /// <param name="sheetName"></param>
    /// <param name="sheet"></param>
    /// <returns></returns>
    public bool TryGetSheet(string sheetName,
        [NotNullWhen(true)] out Array<Godot.Collections.Dictionary<string, Variant>>? sheet) =>
        _sheets.TryGetValue(sheetName, out sheet);

    public ExcelResource(
        Godot.Collections.Dictionary<string, Array<Godot.Collections.Dictionary<string, Variant>>> sheets)
    {
        _sheets = sheets;
    }

    // ReSharper disable once EmptyConstructor
    public ExcelResource()
    {
    }

    IEnumerator<KeyValuePair<string, Array<Godot.Collections.Dictionary<string, Variant>>>>
        IEnumerable<KeyValuePair<string, Array<Godot.Collections.Dictionary<string, Variant>>>>.GetEnumerator() =>
        _sheets.GetEnumerator();

    IEnumerator IEnumerable.GetEnumerator() => _sheets.GetEnumerator();
}
