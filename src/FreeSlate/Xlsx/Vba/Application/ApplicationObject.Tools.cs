using FreeSlate.Vba;

namespace FreeSlate.Xlsx.Vba;

// What the application does for macros beside its workbooks: calculating, times and keys, conversions, questions to the user.
sealed partial class ApplicationObject
{
    static void AddTools(VbaTypeBuilder<ApplicationObject> t)
    {
        t.Method("CalculateFull", async (o, _) => await o.Excel.CalculateAsync(all: true));
        t.Method("CalculateFullRebuild", async (o, _) => await o.Excel.CalculateAsync(all: true));
        t.Method("CalculateUntilAsyncQueriesDone", async (o, _) => await o.Excel.CalculateAsync());
        t.Method("CheckAbort([KeepAbort])", (_, _) => { });
        t.Get("Caller([Index])", o => o.Excel.CallerNow);
        t.Get("ThisCell As Range", o => o.Excel.ThisCell);
        t.Method("Volatile([Volatile])", (o, a) => o.Excel.SetVolatile(a.Flag(0, true)));
        t.Method("Goto([Reference], [Scroll])", async (o, a) => await o.Excel.GotoAsync(a[0], a.Flag(1, false)));
        t.Get("PreviousSelections([Index])", (o, a) => o.Excel.PreviousSelections(a[0]));
        t.Method("ConvertFormula(Formula, FromReferenceStyle As XlReferenceStyle, [ToReferenceStyle], [ToAbsolute], [RelativeTo]) As Variant", (o, a) => o.Excel.Converted(a));

        t.Method("OnTime(EarliestTime, Procedure As String, [LatestTime], [Schedule])", (o, a) => o.Excel.Schedule(a));
        t.Method("OnKey(Key As String, [Procedure])", (o, a) => o.Excel.SetKey(a));
        t.Method("OnUndo(Text As String, Procedure As String)", (o, a) => o.Excel.SetUndo(a[0].ToText(), a[1].ToText(), o.Excel.BookOf(a.Caller)));
        t.Method("OnRepeat(Text As String, Procedure As String)", (o, a) => o.Excel.SetRepeat(a[0].ToText(), a[1].ToText(), o.Excel.BookOf(a.Caller)));
        t.Method("Undo", async (o, _) => await o.Excel.UndoneAsync());
        t.Method("Repeat", async (o, _) => await o.Excel.RepeatAsync());
        t.Method("Wait(Time) As Boolean", async (o, a) =>
        {
            await o.Excel.WaitAsync(a[0]);
            return (VbaValue)true;
        });
        t.Method("_Wait(Time)", async (o, a) => { await o.Excel.WaitAsync(a[0]); });
        t.Method("Quit", o => o.Excel.Quit());
        t.Get("Quitting As Boolean", o => o.Excel.IsQuitting);
        t.Method("Save([Filename])", async (o, a) => await o.Excel.SaveFrontAsync(a));

        const string Options = "[Macro], [Description], [HasMenu], [MenuText], [HasShortcutKey], [ShortcutKey], [Category], [StatusBar], [HelpContextID], [HelpFile]";
        t.Method($"MacroOptions({Options}, [ArgumentDescriptions])", (o, a) => o.Excel.SetOptions(a));
        t.Method($"_MacroOptions({Options})", (o, a) => o.Excel.SetOptions(a));

        t.Method("CentimetersToPoints(Centimeters As Double) As Double", (_, a) => VbaValue.Double(a[0].ToDouble() * 72 / 2.54));
        t.Method("InchesToPoints(Inches As Double) As Double", (_, a) => VbaValue.Double(a[0].ToDouble() * 72));

        t.Get("CustomListCount As Long", o => o.Excel.ListCount);
        t.Method("GetCustomListContents(ListNum As Long) As Variant", (o, a) => o.Excel.ListWords(a[0].ToInt32()));
        t.Method("GetCustomListNum(ListArray) As Long", (o, a) => o.Excel.ListNumber(a[0]));
        t.Method("AddCustomList(ListArray, [ByRow])", (o, a) => o.Excel.AddList(a[0], a.Has(1) ? a[1].ToBoolean() : null));
        t.Method("DeleteCustomList(ListNum As Long)", (o, a) => o.Excel.DeleteList(a[0].ToInt32()));
    }

    static void AddAsking(VbaTypeBuilder<ApplicationObject> t)
    {
        t.Method("InputBox(Prompt As String, [Title], [Default], [Left], [Top], [HelpFile], [HelpContextID], [Type]) As Variant", async (o, a) => await o.Excel.InputBoxAsync(a));
        t.Method("GetOpenFilename([FileFilter], [FilterIndex], [Title], [ButtonText], [MultiSelect]) As Variant", async (o, a) => await o.Excel.OpenNameAsync(a));
        t.Method("GetSaveAsFilename([InitialFilename], [FileFilter], [FilterIndex], [Title], [ButtonText]) As Variant", async (o, a) => await o.Excel.SaveNameAsync(a));
        t.Method("FindFile As Boolean", async (o, _) => await o.Excel.FindFileAsync());
        t.Method("_FindFile", async (o, _) => { await o.Excel.FindFileAsync(); });
        t.Get("FileDialog(fileDialogType As MsoFileDialogType) As FileDialog", (o, a) => FileDialogObject.Of(o.Excel, a[0].ToInt32()));
        t.Get("Dialogs As Dialogs", o => new DialogsObject(o.Excel));
    }
}
