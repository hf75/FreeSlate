namespace FreeSlate.Vba.Library;

/// <summary>The functions that tell what a value is, and two for colors (measured: tests/corpus/xlsx/questions/vba/08-math).</summary>
static partial class VbaStandard
{
    static void DescribeInformation(VbaModuleBuilder m)
    {
        m.Function("Err As ErrObject", a => a.Machine.Error, "The error that happened last.");
        m.Function("Erl As Long", a => a.Machine.Error.Line, "The number of the line in which the last error happened.");
        m.Function("IMEStatus As VbIMEStatus", _ => 0, "How the user types East Asian characters: not at all.");
        m.Function("IsArray(VarName As Any) As Boolean", a => Meant(a).IsArray, "Whether a variable is an array.");
        m.Function("IsDate(Expression As Any) As Boolean", a => Meant(a) is var value && (value.kind == VbaKind.Date || value.kind == VbaKind.String && VbaDates.TryRead(value.Characters, a.Region, out _)), "Whether a value is a date or reads as one.");
        m.Function("IsEmpty(Expression As Any) As Boolean", a => Meant(a).IsEmpty, "Whether a variable was never given a value.");
        m.Function("IsError(Expression As Any) As Boolean", a => Meant(a).IsError, "Whether a value is an error.");
        m.Function("IsMissing(ArgName As Any) As Boolean", a => a[0].IsMissing, "Whether an argument was left out.");
        m.Function("IsNull(Expression As Any) As Boolean", a => Meant(a).IsNull, "Whether a value is Null.");
        m.Function("IsNumeric(Expression As Any) As Boolean", a => IsNumeric(Meant(a), a.Region), "Whether a value is a number or reads as one.");
        m.Function("IsObject(Expression As Any) As Boolean", a => a[0].IsObject, "Whether a value is an object.");
        m.Function("TypeName(VarName As Any) As String", a => VbaInformation.TypeName(a[0]), "The name of a value's type.");
        m.Function("VarType(VarName As Any) As VbVarType", a => VbaInformation.VarType(Meant(a)),
            "The number of a value's type, of an object's default member where it has one.");
        m.Function("QBColor(Color As Integer) As Long", a => a[0].bits is >= 0 and < 16 and var number ? Colors[number] : throw VbaErrors.Invalid(), "One of sixteen old colors.");
        m.Function("RGB(Red As Integer, Green As Integer, Blue As Integer) As Long", a => Shade(a, 0) | Shade(a, 1) << 8 | Shade(a, 2) << 16, "A color from its parts of red, green and blue.");
        m.Hide("Erl, IMEStatus");
    }

    static readonly int[] Colors = [0, 0x800000, 0x008000, 0x808000, 0x000080, 0x800080, 0x008080, 0xC0C0C0, 0x808080, 0xFF0000, 0x00FF00, 0xFFFF00, 0x0000FF, 0xFF00FF, 0x00FFFF, 0xFFFFFF];

    static int Shade(in VbaArguments a, int index) => a[index].bits is >= 0 and var shade ? (int)Math.Min(shade, 255) : throw VbaErrors.Invalid();

    /// <summary>
    /// What these functions look at: of an object with a default member the value of that, so that IsEmpty, IsError and VarType tell of a cell what is in it; else the object itself.
    /// </summary>
    static VbaValue Meant(in VbaArguments a)
    {
        if (a[0].AsObject is not { HasDefault: true } o)
            return a[0];
        try
        {
            return o.GetDefault();
        }
        catch (VbaException)
        {
            return o;
        }
    }

    static bool IsNumeric(in VbaValue value, VbaRegion region)
    {
        switch (value.kind)
        {
            case VbaKind.Empty or VbaKind.Boolean:
                return true;
            case VbaKind.String:
                try
                {
                    return region.TryParseDouble(value.Characters, out var number) && double.IsFinite(number);
                }
                catch (VbaException)
                {
                    return false;
                }
            default:
                return value.IsNumber;
        }
    }
}
