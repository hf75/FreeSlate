namespace FreeSlate.Vba.Library;

/// <summary>The library stdole ("OLE Automation"): fonts and pictures, and the names of types old signatures use.</summary>
static class StandardOle
{
    public static readonly VbaLibrary Library = new("stdole", l =>
    {
        l.Add(VbaFont.Described, VbaPicture.Described, Alias("StdFont", VbaFont.Described, () => new VbaFont()), Alias("StdPicture", VbaPicture.Described, () => new VbaPicture([])), Alias("IFontDisp", VbaFont.Described, null),
            Alias("IPictureDisp", VbaPicture.Described, null), VbaType.Module("StdFunctions", DescribeFunctions));
        // What every object is; a program sees no members of these.
        l.Alias("IUnknown, IDispatch, IEnumVARIANT", "Object");
        l.Alias("OLE_COLOR, OLE_HANDLE, OLE_XPOS_PIXELS, OLE_YPOS_PIXELS, OLE_XSIZE_PIXELS, OLE_YSIZE_PIXELS, OLE_XPOS_HIMETRIC, OLE_YPOS_HIMETRIC, OLE_XSIZE_HIMETRIC, OLE_YSIZE_HIMETRIC", "Long");
        l.Alias("OLE_XPOS_CONTAINER, OLE_YPOS_CONTAINER, OLE_XSIZE_CONTAINER, OLE_YSIZE_CONTAINER", "Single");
        l.Alias("OLE_OPTEXCLUSIVE, OLE_CANCELBOOL, OLE_ENABLEDEFAULTBOOL, FONTBOLD, FONTITALIC, FONTUNDERSCORE, FONTSTRIKETHROUGH", "Boolean");
        l.Alias("FONTNAME", "String");
        l.Alias("FONTSIZE", "Currency");
        l.Enum("OLE_TRISTATE", "Unchecked = 0, Checked, Gray");
        l.Enum("LoadPictureConstants", "Default = 0, Monochrome, VgaColor, Color = 4");
    }, "OLE Automation");

    /// <summary>Another name for a type: a variable declared with either takes objects of both.</summary>
    static VbaType Alias(string name, VbaType type, Func<VbaObject>? create) => VbaType.Of<VbaObject>(name, t =>
    {
        if (create != null)
            t.Create(create);
        t.Inherits(type);
    });

    static void DescribeFunctions(VbaModuleBuilder m)
    {
        m.Function("LoadPicture([FileName], [WidthDesired As Long = 0], [HeightDesired As Long = 0], [Flags As LoadPictureConstants = 0]) As IPictureDisp", a =>
        {
            // Without a name it is an empty picture, which takes one away from where it was.
            if (!a.Has(0) || a.Region.ToText(a[0]) is not { Length: > 0 } path)
                return new VbaPicture([]);
            var files = a.Machine.Files;
            using var stream = files.System.Open(files.Whole(path), FileMode.Open, FileAccess.Read);
            if (stream.Length > 1 << 28)
                throw VbaErrors.Raise(VbaErrors.OutOfMemory);
            var data = new byte[stream.Length];
            stream.ReadExactly(data);
            return new VbaPicture(data) is { Kind: not 0 } picture ? picture : throw VbaErrors.Raise(481);
        }, "The picture of a file.");
        m.Sub("SavePicture(Picture As IPictureDisp, FileName As String)", a =>
        {
            var picture = a.Object<VbaPicture>(0) ?? throw VbaErrors.Raise(VbaErrors.ObjectNotSet);
            using var stream = a.Machine.Files.System.Open(a.Machine.Files.Whole(a[1]), FileMode.Create, FileAccess.Write);
            stream.Write(picture.Data.Span);
        }, "Writes a picture into a file, as it was read.");
    }
}
