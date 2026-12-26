#if TOOLS
using System.Diagnostics;
using System.Diagnostics.CodeAnalysis;
using System.Reflection;
using ExcelDataReader;
using Godot;
using Godot.Collections;
using Array = System.Array;
using FileAccess = Godot.FileAccess;

namespace GodotExcelPlugin;

/// <summary>
/// 用来给导出二进制数据用的Excel导入插件
/// </summary>
internal sealed partial class ExcelImportPlugin : EditorImportPlugin
{
    /// <summary>
    /// 构造器的参数分隔符
    /// </summary>
    private const char ConstructorSplit = ',';

    /// <summary>
    /// 数组的元素分隔符
    /// </summary>
    private const char ArraySplit = '|';

    /// <summary>
    /// 键和值的分隔符
    /// </summary>
    private const char KeyValueSplit = ':';

    /// <summary>
    /// 键值对的完结分隔符
    /// </summary>
    private const char KeyValuePairSplit = ';';

    /// <summary>
    /// 跨表跳转辅助工作表的名字，里面没有配置数据，不参与导入
    /// </summary>
    private const string LinksSheetName = "_links";

    public override string _GetImporterName() => "excel.importer";

    public override string _GetVisibleName() => "GodotExcel";

    public override string[] _GetRecognizedExtensions() => ["xlsx", "xls", "xlsb"];

    public override string _GetSaveExtension() => "res";

    public override string _GetResourceType() => nameof(Resource);

    /// <summary>
    /// 默认的优先级是1.0f，要比默认的高
    /// </summary>
    /// <returns></returns>
    public override float _GetPriority() => 2.0f;

    public override int _GetPresetCount() => 1;

    public override string _GetPresetName(int presetIndex) => "Default";

    public override int _GetImportOrder() => 0;

    public override Array<Dictionary> _GetImportOptions(string path, int presetIndex) => new();

    public override Error _Import(string sourceFile, string savePath, Dictionary options,
        Array<string> platformVariants, Array<string> genFiles)
    {
        var bytes = FileAccess.GetFileAsBytes(sourceFile);
        if (null == bytes)
        {
            return Error.Failed;
        }

        using var memoryStream = new MemoryStream(bytes);
        using var reader = ExcelReaderFactory.CreateReader(memoryStream);
        var content = new Godot.Collections.Dictionary<string, Array<Godot.Collections.Dictionary<string, Variant>>>();
        do
        {
            var sheetName = reader.Name;
            // 跨表跳转的辅助表不是配置表，跳过读取
            if (sheetName == LinksSheetName)
            {
                continue;
            }

            var sheetArray = new Array<Godot.Collections.Dictionary<string, Variant>>();
            // 第一行是用来标识名字的
            reader.Read();
            var ignoreIndices = new HashSet<int>();
            var fieldNames = new List<string>();
            for (var i = 0; i < reader.FieldCount; i++)
            {
                var fieldType = reader.GetFieldType(i);
                // 如果列类型为空，证明被合并了，忽略该列
                // ReSharper disable once ConditionIsAlwaysTrueOrFalseAccordingToNullableAPIContract
                if (fieldType == null)
                {
                    ignoreIndices.Add(i);
                    fieldNames.Add(string.Empty);
                    continue;
                }

                if (fieldType != typeof(string))
                {
                    GD.PrintErr(
                        $"FieldName is not a string! It is {fieldType} File:{sourceFile} SheetName:{sheetName} Column:{i}");
                    return Error.Failed;
                }

                var str = reader.GetString(i);
                // 如果列名是空白，则忽略掉该列
                if (string.IsNullOrWhiteSpace(str))
                {
                    ignoreIndices.Add(i);
                }

                fieldNames.Add(str);
            }

            // 第二行是用来标识类型的
            reader.Read();
            var fieldTypes = new List<(Variant.Type mainType, Variant.Type? keyType, Variant.Type? valueType)>();
            for (var i = 0; i < reader.FieldCount; i++)
            {
                if (ignoreIndices.Contains(i))
                {
                    fieldTypes.Add((Variant.Type.Nil, null, null));
                    continue;
                }

                if (reader.GetFieldType(i) != typeof(string))
                {
                    GD.PrintErr(
                        $"FieldType is not a string! It is a {reader.GetFieldType(i)} File:{sourceFile} SheetName:{sheetName} Column:{i}");
                    return Error.Failed;
                }

                var typeName = reader.GetString(i);
                // 如果是字典类型，则做额外的处理
                if (typeName.StartsWith(nameof(Variant.Type.Dictionary)))
                {
                    var kvp = typeName.Split(KeyValuePairSplit);
                    if (kvp.Length <= 1)
                    {
                        GD.PrintErr(
                            $"FieldType is Dictionary without key value type! It is a {typeName} File:{sourceFile} SheetName:{sheetName} Column:{i}");
                        return Error.Failed;
                    }

                    var kvpSplit = kvp[1].Split(KeyValueSplit);
                    if (kvpSplit.Length != 2)
                    {
                        GD.PrintErr(
                            $"FieldType is Dictionary without key or value type! It is a {kvp[1]} TypeName:{typeName} File:{sourceFile} SheetName:{sheetName} Column:{i}");
                        return Error.Failed;
                    }

                    if (!Enum.TryParse(kvpSplit[0], out Variant.Type keyType))
                    {
                        GD.PrintErr(
                            $"Dictionary KeyType is not correct! It is a {kvpSplit[0]} TypeName:{typeName} File:{sourceFile} SheetName:{sheetName} Column:{i}");
                        return Error.Failed;
                    }

                    if (!Enum.TryParse(kvpSplit[1], out Variant.Type valueType))
                    {
                        GD.PrintErr(
                            $"Dictionary ValueType is not correct! It is a {kvpSplit[1]} TypeName:{typeName} File:{sourceFile} SheetName:{sheetName} Column:{i}");
                        return Error.Failed;
                    }

                    fieldTypes.Add((Variant.Type.Dictionary, keyType, valueType));
                    continue;
                }

                if (!Enum.TryParse(typeName, out Variant.Type type))
                {
                    GD.PrintErr(
                        $"FieldType is not correct! It is a {typeName} File:{sourceFile} SheetName:{sheetName} Column:{i}");
                    return Error.Failed;
                }

                fieldTypes.Add((type, null, null));
            }

            while (reader.Read())
            {
                // 开始读表格
                var map = new Godot.Collections.Dictionary<string, Variant>();
                var isAllEmpty = true;
                for (var i = 0; i < reader.FieldCount; i++)
                {
                    var value = reader.GetValue(i);
                    // ReSharper disable once ConditionalAccessQualifierIsNonNullableAccordingToAPIContract
                    var str = value?.ToString();
                    // 如果开头是空白或者为空（为空可能是被合并），则忽略掉整行
                    if (i == 0 && string.IsNullOrWhiteSpace(str))
                    {
                        break;
                    }

                    // 忽略掉该忽略的部分
                    if (ignoreIndices.Contains(i))
                    {
                        continue;
                    }

                    // 如果是空白的，则忽略
                    if (string.IsNullOrWhiteSpace(str))
                    {
                        // 如果是字符串，则写入空白字符串
                        if (fieldTypes[i].mainType == Variant.Type.String)
                        {
                            map.Add(fieldNames[i], string.Empty);
                        }

                        continue;
                    }

                    var excelFieldType = reader.GetFieldType(i);
                    isAllEmpty = false;
                    // 每种类型的读法不一样
                    switch (fieldTypes[i].mainType)
                    {
                        case Variant.Type.Bool:
                            if (!TryMatchType<bool>(excelFieldType))
                            {
                                GD.PushWarning(
                                    $"FieldType not match! Expected:{typeof(bool)} but was:{excelFieldType} File:{sourceFile} SheetName:{sheetName} Column:{i} Row:{reader.Depth}");
                                continue;
                            }

                            map.Add(fieldNames[i], reader.GetBoolean(i));
                            continue;
                        case Variant.Type.Int:
                            if (TryMatchType<int>(excelFieldType))
                            {
                                map.Add(fieldNames[i], reader.GetInt32(i));
                                continue;
                            }

                            if (TryMatchType<double>(excelFieldType))
                            {
                                map.Add(fieldNames[i], (int)reader.GetDouble(i));
                                continue;
                            }

                            GD.PushWarning(
                                $"FieldType not match! Expected:{typeof(int)} or {typeof(double)} but was:{excelFieldType} File:{sourceFile} SheetName:{sheetName} Column:{i} Row:{reader.Depth}");
                            continue;
                        case Variant.Type.Float:
                            if (!TryMatchType<double>(excelFieldType))
                            {
                                GD.PushWarning(
                                    $"FieldType not match! Expected:{typeof(double)} but was:{excelFieldType} File:{sourceFile} SheetName:{sheetName} Column:{i} Row:{reader.Depth}");
                                continue;
                            }

                            map.Add(fieldNames[i], (float)reader.GetDouble(i));
                            continue;
                        case Variant.Type.String:
                            if (!TryMatchType<string>(excelFieldType))
                            {
                                GD.PushWarning(
                                    $"FieldType not match! Expected:{typeof(string)} but was:{excelFieldType} File:{sourceFile} SheetName:{sheetName} Column:{i} Row:{reader.Depth}");
                                continue;
                            }

                            map.Add(fieldNames[i], reader.GetString(i));
                            continue;
                        default:
                            var type = fieldTypes[i];
                            if (!TryConvertFromString(type.mainType, type.keyType, type.valueType, str, out var result))
                            {
                                GD.PushWarning(
                                    $"Convert Failed! File:{sourceFile} SheetName:{sheetName} Column:{i} Row:{reader.Depth}");
                                continue;
                            }

                            map.Add(fieldNames[i], result.Value);
                            continue;
                    }
                }

                if (!isAllEmpty)
                {
                    sheetArray.Add(map);
                }
            }

            content.Add(sheetName, sheetArray);
        } while (reader.NextResult());

        var dataContainer = new ExcelResource(content);
        var filename = $"{savePath}.{_GetSaveExtension()}";
        return ResourceSaver.Save(dataContainer, filename);
    }

    private bool TryMatchType<TExpected>(Type excelFieldType)
    {
        if (excelFieldType != typeof(TExpected))
        {
            return false;
        }

        return true;
    }

    private bool TryParse([DynamicallyAccessedMembers(DynamicallyAccessedMemberTypes.PublicMethods)] Type targetType,
        string str, [NotNullWhen(true)] out object? result)
    {
        // 如果本来就是字符串，则直接返回
        if (targetType == typeof(string))
        {
            result = str;
            return true;
        }

        // 如果是字符数组，则直接返回
        if (targetType == typeof(char[]))
        {
            result = str.ToCharArray();
            return true;
        }

        // 找到TryParse函数
        var tryParseMethod = targetType.GetMethod("TryParse",
            BindingFlags.Static | BindingFlags.Public | BindingFlags.Default,
            [typeof(string), targetType.MakeByRefType()]);
        if (null == tryParseMethod)
        {
            GD.Print($"Could not find TryParse method for type {targetType}");
            result = null;
            return false;
        }

        var parameters = new object?[] { str, null };
        var ret = (bool)tryParseMethod.Invoke(null, parameters)!;
        // out参数
        result = parameters[1];
        return ret;
    }

    private bool TryConvertFromString(Variant.Type type, Variant.Type? keyType, Variant.Type? valueType, string str,
        [NotNullWhen(true)] out Variant? result)
    {
        // 如果是空白字符串，并且不是字符串本身，则返回NilResult
        if (string.IsNullOrWhiteSpace(str) && type != Variant.Type.String)
        {
            result = default(Variant);
            return true;
        }

        switch (type)
        {
            case Variant.Type.Bool:
                if (!TryConvertTo(str, out bool boolValue))
                {
                    GD.PushWarning($"Convert Failed! type:{type} content:{str}");
                    result = null;
                    return false;
                }

                result = boolValue;
                return true;
            case Variant.Type.Int:
                if (!TryConvertTo(str, out int intValue))
                {
                    GD.PushWarning($"Convert Failed! type:{type} content:{str}");
                    result = null;
                    return false;
                }

                result = intValue;
                return true;
            case Variant.Type.Float:
                if (!TryConvertTo(str, out float floatValue))
                {
                    GD.PushWarning($"Convert Failed! type:{type} content:{str}");
                    result = null;
                    return false;
                }

                result = floatValue;
                return true;
            case Variant.Type.String:
                result = str;
                return true;
            // Dictionary特殊处理，要放在这里处理
            case Variant.Type.Dictionary:
                if (keyType == null || valueType == null)
                {
                    GD.PushWarning(
                        $"Convert To Dictionary but key or value type is null! keyType:{keyType} valueType:{valueType} content{str}");
                    result = null;
                    return false;
                }

                var dict = new Dictionary();
                var kvpPairs = str.Split(KeyValuePairSplit);
                for (var i = 0; i < kvpPairs.Length; i++)
                {
                    var kvpPair = kvpPairs[i];
                    if (string.IsNullOrEmpty(kvpPair))
                    {
                        continue;
                    }

                    var kvp = kvpPair.Split(KeyValueSplit);
                    if (kvp.Length != 2 && kvp.Length != 1)
                    {
                        GD.PushWarning($"Key value pair not paired! kvpLength:{kvp.Length} kvpIndex:{i} content{str}");
                        result = null;
                        return false;
                    }

                    if (!TryConvertFromString(keyType.Value, null, null, kvp[0], out var key))
                    {
                        GD.PushWarning(
                            $"Key convert failed! keyType:{keyType} key:{kvp[0]} kvpIndex:{i} content{str}");
                        result = null;
                        return false;
                    }

                    if (kvp.Length == 1)
                    {
                        dict.Add(key.Value, new Variant());
                        continue;
                    }

                    if (!TryConvertFromString(valueType.Value, null, null, kvp[1], out var value))
                    {
                        GD.PushWarning(
                            $"Value convert failed! valueType:{valueType} key:{kvp[1]} kvpIndex:{i} content{str}");
                        result = null;
                        return false;
                    }

                    dict.Add(key.Value, value.Value);
                }

                result = dict;
                return true;
            case Variant.Type.Vector2:
                if (!TryConvertTo(str, out Vector2 vector2))
                {
                    GD.PushWarning($"Convert Failed! type:{type} content{str}");
                    result = null;
                    return false;
                }

                result = vector2;
                return true;
            case Variant.Type.Vector2I:
                if (!TryConvertTo(str, out Vector2I vector2I))
                {
                    GD.PushWarning($"Convert Failed! type:{type} content{str}");
                    result = null;
                    return false;
                }

                result = vector2I;
                return true;
            case Variant.Type.Vector3:
                if (!TryConvertTo(str, out Vector3 vector3))
                {
                    GD.PushWarning($"Convert Failed! type:{type} content{str}");
                    result = null;
                    return false;
                }

                result = vector3;
                return true;
            case Variant.Type.Vector3I:
                if (!TryConvertTo(str, out Vector3I vector3I))
                {
                    GD.PushWarning($"Convert Failed! type:{type} content{str}");
                    result = null;
                    return false;
                }

                result = vector3I;
                return true;
            case Variant.Type.Vector4:
                if (!TryConvertTo(str, out Vector4 vector4))
                {
                    GD.PushWarning($"Convert Failed! type:{type} content{str}");
                    result = null;
                    return false;
                }

                result = vector4;
                return true;
            case Variant.Type.Vector4I:
                if (!TryConvertTo(str, out Vector4I vector4I))
                {
                    GD.PushWarning($"Convert Failed! type:{type} content{str}");
                    result = null;
                    return false;
                }

                result = vector4I;
                return true;
            case Variant.Type.Quaternion:
                if (!TryConvertTo(str, out Quaternion quaternion))
                {
                    GD.PushWarning($"Convert Failed! type:{type} content{str}");
                    result = null;
                    return false;
                }

                result = quaternion;
                return true;
            case Variant.Type.PackedByteArray:
                if (!TryConvertTo(str, out byte[]? byteArray))
                {
                    GD.PushWarning($"Convert Failed! type:{type} content{str}");
                    result = null;
                    return false;
                }

                result = byteArray;
                return true;
            case Variant.Type.PackedInt32Array:
                if (!TryConvertTo(str, out int[]? intArray))
                {
                    GD.PushWarning($"Convert Failed! type:{type} content{str}");
                    result = null;
                    return false;
                }

                result = intArray;
                return true;
            case Variant.Type.PackedInt64Array:
                if (!TryConvertTo(str, out long[]? longArray))
                {
                    GD.PushWarning($"Convert Failed! type:{type} content{str}");
                    result = null;
                    return false;
                }

                result = longArray;
                return true;
            case Variant.Type.PackedFloat32Array:
                if (!TryConvertTo(str, out float[]? floatArray))
                {
                    GD.PushWarning($"Convert Failed! type:{type} content{str}");
                    result = null;
                    return false;
                }

                result = floatArray;
                return true;
            case Variant.Type.PackedFloat64Array:
                if (!TryConvertTo(str, out double[]? doubleArray))
                {
                    GD.PushWarning($"Convert Failed! type:{type} content{str}");
                    result = null;
                    return false;
                }

                result = doubleArray;
                return true;
            case Variant.Type.PackedStringArray:
                if (!TryConvertTo(str, out string[]? stringArray))
                {
                    GD.PushWarning($"Convert Failed! type:{type} content{str}");
                    result = null;
                    return false;
                }

                result = stringArray;
                return true;
            case Variant.Type.PackedVector2Array:
                if (!TryConvertTo(str, out Vector2[]? vector2Array))
                {
                    GD.PushWarning($"Convert Failed! type:{type} content{str}");
                    result = null;
                    return false;
                }

                result = vector2Array;
                return true;
            case Variant.Type.PackedVector3Array:
                if (!TryConvertTo(str, out Vector3[]? vector3Array))
                {
                    GD.PushWarning($"Convert Failed! type:{type} content{str}");
                    result = null;
                    return false;
                }

                result = vector3Array;
                return true;
            case Variant.Type.PackedColorArray:
                if (!TryConvertTo(str, out Color[]? colorArray))
                {
                    GD.PushWarning($"Convert Failed! type:{type} content{str}");
                    result = null;
                    return false;
                }

                result = colorArray;
                return true;
            case Variant.Type.PackedVector4Array:
                if (!TryConvertTo(str, out Vector4[]? vector4Array))
                {
                    GD.PushWarning($"Convert Failed! type:{type} content{str}");
                    result = null;
                    return false;
                }

                result = vector4Array;
                return true;
        }

        GD.PushWarning($"Not supported field type: {type} content:{str}");
        result = null;
        return false;
    }

    private bool TryConvertTo<[DynamicallyAccessedMembers(DynamicallyAccessedMemberTypes.PublicMethods)] T>(string str,
        [NotNullWhen(true)] out T? result)
    {
        if (!TryConvertTo(str, typeof(T), out var rawResult))
        {
            result = default;
            return false;
        }

        result = (T)rawResult;
        return true;
    }

    [UnconditionalSuppressMessage("AOT",
        "IL3050:Calling members annotated with 'RequiresDynamicCodeAttribute' may break functionality when AOT compiling.",
        Justification = "<Pending>")]
    private object ArrayEmpty(Type type)
    {
        var genericMethodInfo = typeof(Array).GetMethod(nameof(Array.Empty), BindingFlags.Public | BindingFlags.Static);
        if (null == genericMethodInfo)
        {
            throw new NotSupportedException($"Generic Method {nameof(Array.Empty)} could not be found!");
        }

        var methodInfo = genericMethodInfo.MakeGenericMethod(type);
        var ret = methodInfo.Invoke(null, null);
        if (null == ret)
        {
            throw new NotSupportedException("Method return a null result!");
        }

        return ret;
    }

    [UnconditionalSuppressMessage("AOT",
        "IL3050:Calling members annotated with 'RequiresDynamicCodeAttribute' may break functionality when AOT compiling.",
        Justification = "<Pending>")]
    private bool TryConvertTo(string str,
        [DynamicallyAccessedMembers(DynamicallyAccessedMemberTypes.PublicMethods)]
        Type targetType,
        [NotNullWhen(true)] out object? result)
    {
        // 如果是基元类型，则直接转换
        if (targetType.IsPrimitive)
        {
            if (!TryParse(targetType, str, out result))
            {
                GD.PushWarning(
                    $"Parse Primitive failed! TargetType:{targetType} String:{str} StackTrace:{new StackTrace()}");
                return false;
            }

            return true;
        }

        // 如果是数组，则对其分下标处理
        if (targetType.IsArray)
        {
            var elementType = targetType.GetElementType();
            if (null == elementType)
            {
                throw new NotSupportedException($"{targetType} could not find elementType!");
            }

            if (string.IsNullOrEmpty(str))
            {
                result = ArrayEmpty(elementType);
                return true;
            }

            var arrayStr = str.Split(ArraySplit);
            var array = Array.CreateInstance(elementType, arrayStr.Length);
            for (var i = 0; i < arrayStr.Length; i++)
            {
#pragma warning disable IL2072
                if (!TryConvertTo(arrayStr[i], elementType, out var element))
#pragma warning restore IL2072
                {
                    continue;
                }

                array.SetValue(element, i);
            }

            result = array;
            return true;
        }

        // 找到对应的构造函数
        var constructors =
#pragma warning disable IL2070
            targetType.GetConstructors(BindingFlags.Default | BindingFlags.Instance | BindingFlags.Public);
#pragma warning restore IL2070
        // 将字符串分隔开
        var splitStr = str.Split(ConstructorSplit);
        var constructorWithPrimitive =
            constructors.FirstOrDefault(x =>
            {
                var parameters = x.GetParameters();
                // string 则需要char[]作为输入
                if (targetType == typeof(string) && splitStr.Length == 1)
                {
                    return parameters.Length == 1 && parameters[0].ParameterType == typeof(char[]);
                }

                return parameters.Length == splitStr.Length && parameters.All(static y => y.ParameterType.IsPrimitive);
            });
        if (null == constructorWithPrimitive)
        {
            GD.PushWarning($"Could not find ConstructorWithPrimitive for type:{targetType}");
            result = null;
            return false;
        }

        var parameterInfos = constructorWithPrimitive.GetParameters();
        // 根据分开的字符串，Parse成对应的数据
        var parameters = new object[parameterInfos.Length];
        for (var i = 0; i < parameters.Length; i++)
        {
#pragma warning disable IL2072
            if (!TryParse(parameterInfos[i].ParameterType, splitStr[i], out var parameter))
#pragma warning restore IL2072
            {
                continue;
            }

            parameters[i] = parameter;
        }

        // 调用构造函数
        result = constructorWithPrimitive.Invoke(parameters);
        return true;
    }
}
#endif
