namespace FreeSlate.Vba;

/// <summary>What a value is, as VarType and TypeName tell it.</summary>
static class VbaInformation
{
    public static string TypeName(in VbaValue value) => value.kind switch
    {
        VbaKind.Object => value.o == null ? "Nothing" : ((VbaObject)value.o).TypeName,
        VbaKind.Array => ((VbaArray)value.o!).type switch { { Kind: VbaKind.Object } => "Object()", { Kind: VbaKind.Record } record => record.Name + "()", var type => type.Kind + "()" },
        VbaKind.Record => value.RecordValue.Type.Name,
        _ => value.kind.ToString(),
    };

    /// <summary>The number of a value's type: 8192 and more for an array. An object counts as what its default member gives (left to whoever asks).</summary>
    public static int VarType(in VbaValue value) => value.kind == VbaKind.Array ? 8192 + (int)((VbaArray)value.o!).Kind : (int)value.kind;
}
