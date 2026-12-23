using FreeSlate.Vba;

namespace FreeSlate.Xlsx.Vba;

/// <summary>Objects of a sheet that macros copy and cut to put them in elsewhere.</summary>
static partial class DrawingClips
{
    /// <summary>Describes Copy, Cut and CopyPicture of something that stands for objects.</summary>
    public static void Describe<T>(VbaTypeBuilder<T> t, Func<T, IReadOnlyList<SheetDrawing>> drawings) where T : SheetPart
    {
        t.Method("Copy", async (o, _) => await CopyAsync(o.Excel, drawings(o), false));
        t.Method("Cut", async (o, _) => await CopyAsync(o.Excel, drawings(o), true));
        t.Method("CopyPicture([Appearance As XlPictureAppearance = 1], [Format As XlCopyPictureFormat = -4147])", async (o, _) => await CopyAsync(o.Excel, drawings(o), false));
    }

    /// <summary>Leaves objects ready to be put in elsewhere. What CopyPicture leaves is the object itself, not a picture of it.</summary>
    public static ValueTask CopyAsync(ExcelApplication excel, IReadOnlyList<SheetDrawing> drawings, bool cut)
    {
        var kept = false;
        Keep(excel, drawings, cut, ref kept);
        return kept ? default : throw ExcelErrors.NotDone("the clipboard");
    }

    /// <summary>Keeps the objects in the application's clipboard, by whoever describes that.</summary>
    static partial void Keep(ExcelApplication excel, IReadOnlyList<SheetDrawing> drawings, bool cut, ref bool kept);
}
