using FreeSlate.Vba;

namespace FreeSlate.Xlsx.Vba;

/// <summary>RecentFiles: the files that were open lately, as the program tells (<see cref="ExcelApplication.RecentFiles"/>).</summary>
sealed class RecentFilesObject(ExcelApplication excel) : ApplicationPart(excel)
{
    public static readonly VbaType Described = VbaType.Of<RecentFilesObject>("RecentFiles", t =>
    {
        t.Collection("RecentFile", o => o.Excel.RecentFiles.Count, (o, index) => ArgumentReading.Place(index, o.Excel.RecentFiles.Count) is >= 0 and var place ? new RecentFileObject(o.Excel, o.Excel.RecentFiles[place]) : throw ExcelErrors.OutOfRange(), index: "Index As Long");
        t.Property("Maximum As Long", o => o.Kept("Maximum", 50), (o, value) =>
        {
            o.Keep("Maximum", value.ToInt32() is >= 0 and <= 50 and var most ? most : throw ExcelErrors.CannotSet("Maximum", "RecentFiles"));
            o.Shorten();
        });
        t.Method("Add(Name As String) As RecentFile", (o, a) =>
        {
            var path = a[0].ToText();
            foreach (var known in o.Excel.RecentFiles.Where(f => f.Equals(path, StringComparison.OrdinalIgnoreCase)).ToArray())
                o.Excel.RecentFiles.Remove(known);
            o.Excel.RecentFiles.Insert(0, path);
            o.Shorten();
            return new RecentFileObject(o.Excel, path);
        });
        t.Inherits(Shared);
    });

    void Shorten()
    {
        var most = Kept("Maximum", 50).ToInt32();
        while (Excel.RecentFiles.Count > most)
            Excel.RecentFiles.RemoveAt(Excel.RecentFiles.Count - 1);
    }

    public override VbaType Type => Described;
}

sealed class RecentFileObject(ExcelApplication excel, string path) : ApplicationPart(excel)
{
    public static readonly VbaType Described = VbaType.Of<RecentFileObject>("RecentFile", t =>
    {
        // What the list shows, and the whole path of the file.
        t.Get("Name As String", o => o.Path);
        t.Get("Path As String", o => o.Path);
        t.Get("Index As Long", o => o.Excel.RecentFiles.IndexOf(o.Path) + 1);
        t.Method("Open As Workbook", async (o, _) => (VbaValue)new WorkbookObject(await o.Excel.OpenAsync(o.Path)));
        t.Method("Delete", o => o.Excel.RecentFiles.Remove(o.Path));
        t.Inherits(Shared);
    });

    string Path => path;

    public override VbaType Type => Described;
}

/// <summary>Watches: the cells whose values the user sees in a window of their own (<see cref="ExcelApplication.Watches"/>).</summary>
sealed class WatchesObject(ExcelApplication excel) : ApplicationPart(excel)
{
    public static readonly VbaType Described = VbaType.Of<WatchesObject>("Watches", t =>
    {
        t.Collection("Watch", o => o.All.Count, (o, index) => ArgumentReading.Place(index, o.All.Count) is >= 0 and var place ? new WatchObject(o.Excel, o.All[place]) : throw ExcelErrors.CannotGet("Item", "Watches"));
        t.Method("Add(Source) As Watch", (o, a) => o.Add(a[0]));
        t.Method("Delete", o => o.Excel.WatchedCells.Clear());
        t.Inherits(Shared);
    });

    /// <summary>The cells that are still there.</summary>
    List<RangeObject> All
    {
        get
        {
            Excel.WatchedCells.RemoveAll(w => !w.Exists);
            return Excel.WatchedCells;
        }
    }

    /// <summary>A range, or the address of cells of the sheet in front; each cell is watched once (measured).</summary>
    WatchObject Add(VbaValue source)
    {
        var cells = source.AsObject as RangeObject ?? (source.IsText && Excel.ActiveSheet is { HasCells: true } sheet ? Excel.CellsOf(sheet, source.ToText()) : null) ?? throw ExcelErrors.MethodFailed("Add", "Watches");
        RangeObject? first = null;
        foreach (var area in cells.Areas)
        {
            if ((long)area.Rows * area.Columns > 10000)
                throw ExcelErrors.MethodFailed("Add", "Watches");
            for (var row = area.First.Row; row <= area.Last.Row; row++)
            {
                for (var column = area.First.Column; column <= area.Last.Column; column++)
                {
                    var known = All.Find(w => w.Sheet == cells.Sheet && w.Area.First == new CellRef(row, column));
                    if (known == null)
                        Excel.WatchedCells.Add(known = new RangeObject(cells.Sheet, new RangeRef(row, column, row, column)));
                    first ??= known;
                }
            }
        }
        return new WatchObject(Excel, first!);
    }

    public override VbaType Type => Described;
}

sealed class WatchObject(ExcelApplication excel, RangeObject cell) : ApplicationPart(excel)
{
    public static readonly VbaType Described = VbaType.Of<WatchObject>("Watch", t =>
    {
        t.Method("Delete", o => o.Excel.WatchedCells.Remove(o.Cell));
        // Excel gives 1004 for it, whatever is watched (measured).
        t.Get("Source", _ => throw ExcelErrors.CannotGet("Source", "Watch"));
        t.Inherits(Shared);
    });

    RangeObject Cell => cell;

    public override VbaType Type => Described;

    public override object Identity => cell;
}

/// <summary>UsedObjects: what lies in memory: the open workbooks and their sheets.</summary>
sealed class UsedObjectsObject(ExcelApplication excel) : ApplicationPart(excel)
{
    public static readonly VbaType Described = VbaType.Of<UsedObjectsObject>("UsedObjects", t =>
    {
        t.Collection("Object", o => o.All.Count, (o, index) => ArgumentReading.Place(index, o.All.Count) is >= 0 and var place ? o.All[place] : throw ExcelErrors.OutOfRange());
        t.Inherits(Shared);
    });

    List<VbaValue> All => [.. Excel.Workbooks.SelectMany(b => b.Sheets.Select(s => (VbaValue)Excel.ObjectOf(s)).Prepend(new WorkbookObject(b)))];

    public override VbaType Type => Described;
}

/// <summary>ODBCErrors: what databases answered the last query that failed; there is none here.</summary>
sealed class OdbcErrorsObject(ExcelApplication excel) : ApplicationPart(excel)
{
    public static readonly VbaType Described = VbaType.Of<OdbcErrorsObject>("ODBCErrors", t =>
    {
        t.Get("Count As Long", _ => 0);
        t.Method("Item(Index As Long) As ODBCError", (_, _) => throw ExcelErrors.OutOfRange());
        t.Get("_Default(Index As Long) As ODBCError", (_, _) => throw ExcelErrors.OutOfRange());
        t.Default("_Default");
        t.Each(_ => Array.Empty<VbaValue>());
        t.Inherits(Shared);
    });

    public override VbaType Type => Described;
}

sealed class OledbErrorsObject(ExcelApplication excel) : ApplicationPart(excel)
{
    public static readonly VbaType Described = VbaType.Of<OledbErrorsObject>("OLEDBErrors", t =>
    {
        t.Get("Count As Long", _ => 0);
        t.Method("Item(Index As Long) As OLEDBError", (_, _) => throw ExcelErrors.OutOfRange());
        t.Get("_Default(Index As Long) As OLEDBError", (_, _) => throw ExcelErrors.OutOfRange());
        t.Default("_Default");
        t.Each(_ => Array.Empty<VbaValue>());
        t.Inherits(Shared);
    });

    public override VbaType Type => Described;
}

/// <summary>ProtectedViewWindows: windows in which files from elsewhere are only looked at. A program that opens a file here runs nothing of it, so that there is no need of them.</summary>
sealed class ProtectedViewWindowsObject(ExcelApplication excel) : ApplicationPart(excel)
{
    public static readonly VbaType Described = VbaType.Of<ProtectedViewWindowsObject>("ProtectedViewWindows", t =>
    {
        t.Collection("ProtectedViewWindow", _ => 0, (_, _) => throw ExcelErrors.OutOfRange());
        t.Refused("Open", "shows a file in a window for files from elsewhere, which there is not here");
        t.Inherits(Shared);
    });

    public override VbaType Type => Described;
}

/// <summary>FileExportConverters: programs that write files of other kinds, of which there are none.</summary>
sealed class FileExportConvertersObject(ExcelApplication excel) : ApplicationPart(excel)
{
    public static readonly VbaType Described = VbaType.Of<FileExportConvertersObject>("FileExportConverters", t =>
    {
        t.Collection("FileExportConverter", _ => 0, (_, _) => throw ExcelErrors.OutOfRange());
        t.Inherits(Shared);
    });

    public override VbaType Type => Described;
}

/// <summary>SmartTagRecognizers: programs that found names and dates in cells, up to Excel 2007.</summary>
sealed class SmartTagRecognizersObject(ExcelApplication excel) : ApplicationPart(excel)
{
    public static readonly VbaType Described = VbaType.Of<SmartTagRecognizersObject>("SmartTagRecognizers", t =>
    {
        t.Collection("SmartTagRecognizer", _ => 0, (_, _) => throw ExcelErrors.OutOfRange());
        t.Kept("Recognize As Boolean", false);
        t.Inherits(Shared);
    });

    public override VbaType Type => Described;
}

/// <summary>SmartTags: what those programs found. There is none any more: one that is added is Nothing, without an error (measured).</summary>
sealed class SmartTagsObject(ExcelObject holder) : ApplicationPart(holder.Excel)
{
    public static readonly VbaType Described = VbaType.Of<SmartTagsObject>("SmartTags", t =>
    {
        t.Get("Count As Long", _ => 0);
        t.Get("_Default(Index) As SmartTag", (_, _) => throw ExcelErrors.OutOfRange());
        t.Default("_Default");
        t.Hide("_Default");
        t.Each(_ => []);
        t.Method("Add(SmartTagType As String) As SmartTag", (_, _) => VbaValue.Nothing);
        t.Inherits(Shared);
    });

    public override VbaType Type => Described;

    public override VbaObject? Parent => holder;

    public override object Identity => (holder.Identity, "SmartTags");
}

/// <summary>SoundNote: the sound a cell could have up to Excel 95. It is there, but nothing it is asked to do has an effect (measured).</summary>
sealed class SoundNoteObject(RangeObject cells) : ApplicationPart(cells.Excel)
{
    public static readonly VbaType Described = VbaType.Of<SoundNoteObject>("SoundNote", t =>
    {
        foreach (var signature in new[] { "Delete As Variant", "Import(Filename As String) As Variant", "Play As Variant", "Record As Variant" })
            t.Method(signature, (_, _) => VbaValue.Empty);
        t.Harmless("Delete, Import, Play, Record");
        t.Inherits(Shared);
    });

    public override VbaType Type => Described;

    public override VbaObject? Parent => cells;
}

/// <summary>QuickAnalysis: the small window beside a selection, which a program shows as it likes.</summary>
sealed class QuickAnalysisObject(ExcelApplication excel) : ApplicationPart(excel)
{
    public static readonly VbaType Described = VbaType.Of<QuickAnalysisObject>("QuickAnalysis", t =>
    {
        t.Method("Show([XlQuickAnalysisMode As XlQuickAnalysisMode = 0])", (_, _) => { });
        t.Method("Hide([XlQuickAnalysisMode As XlQuickAnalysisMode = 0])", (_, _) => { });
        t.Harmless("Show, Hide");
        t.Inherits(Shared);
    });

    public override VbaType Type => Described;
}

/// <summary>NewFile: the page that offers new workbooks, up to Excel 2007 a pane beside the sheet.</summary>
sealed class NewFileObject(ExcelApplication excel) : ApplicationPart(excel)
{
    public static readonly VbaType Described = VbaType.Of<NewFileObject>("NewFile", t =>
    {
        t.Method("Add(FileName As String, [Section], [DisplayName], [Action]) As Boolean", (_, _) => true);
        t.Method("Remove(FileName As String, [Section], [DisplayName], [Action]) As Boolean", (_, _) => true);
        t.Harmless("Add, Remove");
        t.Inherits(Shared);
    });

    public override VbaType Type => Described;
}

/// <summary>IAssistance: the help of Office.</summary>
sealed class AssistanceObject(ExcelApplication excel) : ApplicationPart(excel)
{
    public static readonly VbaType Described = VbaType.Of<AssistanceObject>("IAssistance", t =>
    {
        t.Method("""ShowHelp([HelpId As String = ""], [Scope As String = ""])""", (_, _) => { });
        t.Method("""SearchHelp(Query As String, [Scope As String = ""])""", (_, _) => { });
        t.Method("SetDefaultContext(HelpId As String)", (_, _) => { });
        t.Method("ClearDefaultContext(HelpId As String)", (_, _) => { });
        t.Harmless("ShowHelp, SearchHelp, SetDefaultContext, ClearDefaultContext");
        t.Inherits(Shared);
    });

    public override VbaType Type => Described;
}
