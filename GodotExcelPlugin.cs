#if TOOLS
using System.Text;
using Godot;

namespace GodotExcelPlugin;

/// <summary>
/// Godot用于适配Excel的插件
/// </summary>
[Tool]
internal sealed partial class GodotExcelPlugin : EditorPlugin
{
    private ExcelImportPlugin _excelImportPlugin;

    public override void _EnterTree()
    {
        base._EnterTree();
        Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);
        _excelImportPlugin = new ExcelImportPlugin();
        AddImportPlugin(_excelImportPlugin);
    }

    public override void _ExitTree()
    {
        base._ExitTree();
        RemoveImportPlugin(_excelImportPlugin);
        _excelImportPlugin = null;
    }
}
#endif
