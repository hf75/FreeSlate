using System.Text;

namespace FreeSlate.Pdf;

/// <summary>Sheets whose first column is the one at the right, as Arabic and Hebrew ones have it.</summary>
sealed partial class FlowDocument
{
    // Most of what such pages say goes from right to left, and what they leave empty is at the left.
    static bool FromRight(List<CellPage> pages)
    {
        int right = 0, left = 0;
        foreach (var piece in pages.SelectMany(p => p.Strips).SelectMany(s => s.Pieces))
            // UAX #9, P2 and P3. The first letter with a direction decides.
            foreach (var rune in piece.Said.EnumerateRunes())
            {
                if (!Rune.IsLetter(rune)) continue;
                if (rune.Value is >= 0x590 and <= 0x8ff or >= 0xfb1d and <= 0xfdff or >= 0xfe70 and <= 0xfeff or >= 0x10800 and <= 0x10fff) right++;
                else left++;
                break;
            }
        if (right <= left) return false;
        var filled = pages.FindAll(p => p.Over == 0 && !p.Empty);
        return filled.Min(p => p.Sheet.Width-p.Box.R) < filled.Min(p => p.Box.X)+.1*filled[0].Sheet.Width;
    }

    // Excel lays such a sheet out like any other and shows the mirror image of it. Only what stands in the cells is as it was.
    static void Mirror(CellSheet sheet)
    {
        if (!sheet.Backwards) return;
        double wide = sheet.Wide = sheet.Pages.Count == 0 ? 0 : sheet.Pages[0].Sheet.Width;
        int last = sheet.Columns.Length-2;
        sheet.Columns = [.. sheet.Columns.Reverse().Select(c => wide-c)];
        foreach (var piece in sheet.Pieces) (piece.Column,piece.LastColumn) = (last-piece.LastColumn,last-piece.Column);
        Turn(sheet.Grounds,last);
        Turn(sheet.Above,last);
        Turn(sheet.Tops,last);
        Turn(sheet.Before,last+1);
        foreach (var ((row,column),edge) in sheet.Starts) sheet.Before.TryAdd((row,last+1-column),edge);
        sheet.Starts.Clear();
        double[] walls = [.. sheet.Walls.Select(w => wide-w).Order()];
        sheet.Walls.Clear();
        sheet.Walls.AddRange(walls);

        static void Turn<T>(Dictionary<(int Row,int Column),T> places,int last)
        {
            var all = places.ToArray();
            places.Clear();
            foreach (var ((row,column),what) in all) places[(row,last-column)] = what;
        }
    }
}
