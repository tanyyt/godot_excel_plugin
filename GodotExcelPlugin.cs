#if TOOLS
using System.Text;
using Godot;

namespace GodotExcelPlugin;

/// <summary>
/// Godot用于适配Excel的插件
/// </summary>
[Tool]
internal sealed partial class GodotExcelPlugin : EditorPlugin, ISerializationListener
{
    private ExcelImportPlugin? _excelImportPlugin;

    public override void _EnterTree()
    {
        base._EnterTree();
        Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);
        RegisterImportPlugin();
    }

    public override void _ExitTree()
    {
        base._ExitTree();
        UnregisterImportPlugin();
    }

    /// <summary>
    /// C# 热重载会重建脚本实例并丢失字段，节点不会重新 _EnterTree，所以要在重载前后手动摘挂导入插件
    /// </summary>
    public void OnBeforeSerialize()
    {
        UnregisterImportPlugin();
    }

    public void OnAfterDeserialize()
    {
        RegisterImportPlugin();
    }

    private void RegisterImportPlugin()
    {
        _excelImportPlugin = new ExcelImportPlugin();
        AddImportPlugin(_excelImportPlugin);
    }

    private void UnregisterImportPlugin()
    {
        if (_excelImportPlugin == null)
        {
            return;
        }

        RemoveImportPlugin(_excelImportPlugin);
        _excelImportPlugin = null;
    }
}
#endif
