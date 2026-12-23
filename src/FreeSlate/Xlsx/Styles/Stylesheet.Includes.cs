namespace FreeSlate.Xlsx.Styles;

// Which parts of a format a named style gives to cells.
public sealed partial class Stylesheet
{
    /// <summary>
    /// Says whether a named style includes a part of the format. The style keeps what it says of the part; its cells follow it in the part from now on, or
    /// no longer do (the cells with the style that have not a part of their own take over what the style says).
    /// </summary>
    internal void Include(NamedStyle style, FormatParts part, bool included)
    {
        Begin();
        var index = style.FormatIndex;
        if ((uint)index >= (uint)namedFormats.Count || ((namedFormats[index].Own & part) != 0) == included)
            return;
        Keeping();
        var format = namedFormats[index];
        var parts = included ? format.Own | part : format.Own & ~part;
        var markup = namedFormatMarkup[index] ??= NewFormat(named: true);
        Write(markup, Of(format), false, -1, parts);
        namedFormats[index] = Format(Of(format), false, false, -1, parts);
        replacedNamedFormats.Add(index);
        for (var i = 0; i < namedStyles.Count; i++)
        {
            if (namedStyles[i] is var named && named.FormatIndex == index)
                Put(i, new NamedStyle
                {
                    Name = named.Name, FormatIndex = index, Format = namedFormats[index], BuiltinId = named.BuiltinId, OutlineLevel = named.OutlineLevel, Hidden = named.Hidden,
                    CustomBuiltin = named.BuiltinId >= 0,
                });
        }
        for (var i = 0; included && i < cellFormats.Count; i++)
        {
            if (cellFormats[i].NamedFormatIndex == index)
                Replace(i, Taken(Of(cellFormats[i]), Of(namedFormats[index]), part & ~cellFormats[i].Own), index, cellFormats[i].Own);
        }
    }
}
