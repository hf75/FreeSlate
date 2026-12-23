using FreeSlate;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Styles;

namespace XlsxCheck.Make;

/// <summary>The word of 21-texts: `effects A1 outline=1 shadow=1` for the effects of fonts.</summary>
sealed class TextWords : MakeWords
{
    public override bool Engine(Workbook book, Worksheet sheet, MakeLine line)
    {
        if (line.Op != "effects")
            return false;
        sheet.Format(line[0], new FormatChange { FontOutline = line.Flag("outline"), FontShadow = line.Flag("shadow") });
        return true;
    }

    public override bool Excel(dynamic app, dynamic book, dynamic sheet, MakeLine line)
    {
        if (line.Op != "effects")
            return false;
        if (line.Flag("outline") is { } outline)
            sheet.Range[line[0]].Font.OutlineFont = outline;
        if (line.Flag("shadow") is { } shadow)
            sheet.Range[line[0]].Font.Shadow = shadow;
        return true;
    }
}
