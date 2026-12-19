namespace FreeSlate.Pdf;

sealed partial class PdfFile
{
    // 8.6.6.5 has no 32-component validity threshold. Use the same
    // implementation limit as the content operand list, including in
    // images, shadings, palette lookups and individual plate output.
    internal const int MaxColorComponents = 65_536;

    // 8.6.5.1. Only a family in a colour space definition has legacy
    // CalCMYK semantics. A resource *key* with that spelling is arbitrary.
    internal string PaintFamily(object? space)
    {
        if (Resolve(space) is not object?[] items) return Name(space);
        var family = Name(items.FirstOrDefault());
        return family == "CalCMYK" ? "DeviceCMYK" : family;
    }

    // 11.6.5 (soft-mask images). A matte is specified after Decode
    // and before conversion to the transparency group's blending space.
    // Indexed images use the components of the palette's base space.
    internal object? MatteSpace(object? space) =>
        Resolve(space) is object?[] { Length: >= 2 } items && Name(items[0]) is "Indexed" or "I" ?
            Resolve(items[1]) : space;

    internal double[] ImageRanges(object? space, int channels, int maximum = 1)
    {
        if (channels is < 1 or > MaxColorComponents) throw new InvalidDataException("PDF image component limit.");
        var list = Resolve(space) as object?[] ?? [];
        string family = PaintFamily(space);
        if (family is "Lab" or "ICCBased")
        {
            var declared = Numbers(Dictionary(list.ElementAtOrDefault(1))?.Get("Range"));
            if (family == "Lab" && channels == 3)
                return declared.Length == 4 ? [0,100,.. declared] : [0,100,-100,100,-100,100];
            if (declared.Length == 2*channels) return declared;
        }
        var range = new double[channels*2];
        for (int c = 0; c < channels; c++)
            range[c*2+1] = family is "I" or "Indexed" ? maximum : 1;
        return range;
    }

    int DeclaredChannels(object? space)
    {
        var p = Resolve(space) as object?[] ?? [];
        return PaintFamily(space) switch
        {
            "DeviceGray" or "CalGray" or "Indexed" or "Separation" => 1,
            "DeviceRGB" or "CalRGB" or "Lab" => 3,
            "DeviceCMYK" => 4,
            "DeviceN" when p.Length > 1 => Array(p[1]).Length,
            "ICCBased" when p.Length > 1 && Num(Dictionary(p[1])?.Get("N")) is 1 or 3 or 4 =>
                (int)Num(Dictionary(p[1])?.Get("N")),
            _ => 0
        };
    }

    bool MatteInRange(object? space, object? values, int n)
    {
        if (n == 0) return true; // Resource aliases need the invoking scope.
        double[] limits = ImageRanges(space,n);
        var matte = Numbers(values);
        for (int i = 0; i < n; i++)
            if (matte[i] < limits[2*i] || matte[i] > limits[2*i+1]) return false;
        return true;
    }
}
