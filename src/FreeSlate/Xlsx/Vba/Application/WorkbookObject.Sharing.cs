using System.Globalization;
using FreeSlate.Opc;
using FreeSlate.Vba;
using FreeSlate.Xlsx.Sharing;

namespace FreeSlate.Xlsx.Vba;

// A workbook several people work in, and the list of what each of them changed.
sealed partial class WorkbookObject
{
    static partial void AddSharing(VbaTypeBuilder<WorkbookObject> t)
    {
        t.Get("MultiUserEditing As Boolean", o => o.Book.IsShared);
        t.Method("ExclusiveAccess() As Boolean", o =>
        {
            o.Book.StopSharing();
            return true;
        });
        t.Method("ProtectSharing([Filename], [Password], [WriteResPassword], [ReadOnlyRecommended], [CreateBackup], [SharingPassword], [FileFormat])", async (o, a) => await o.ProtectSharingAsync(a));
        t.Method("_ProtectSharing([Filename], [Password], [WriteResPassword], [ReadOnlyRecommended], [CreateBackup], [SharingPassword])", async (o, a) => await o.ProtectSharingAsync(a));
        t.Method("UnprotectSharing([SharingPassword])", (o, a) =>
        {
            try
            {
                o.Book.UnprotectSharing(a.Text(0));
            }
            catch (PasswordException)
            {
                throw ExcelErrors.Failed("The password is not the one the sharing is protected with.");
            }
        });
        t.Get("UserStatus", o => o.Users());
        t.Method("RemoveUser(Index As Long)", (o, a) =>
        {
            if (o.Book.SharedUsers.ElementAtOrDefault(a[0].ToInt32() - 1) is not { } user)
                throw ExcelErrors.MethodFailed("RemoveUser", "Workbook");
            o.Book.RemoveSharedUser(user);
        });

        t.Method("AcceptAllChanges([When], [Who], [Where])", (o, a) => { o.Book.AcceptChanges(o.Meant(a)); });
        t.Method("RejectAllChanges([When], [Who], [Where])", async (o, a) =>
        {
            o.Book.RejectChanges(o.Meant(a));
            await o.Excel.Affected(o.Book);
        });
        t.Method("HighlightChangesOptions([When], [Who], [Where])", (_, _) => { });
        t.Property("HighlightChangesOnScreen As Boolean", o => o.Kept("HighlightChangesOnScreen", false).ToBoolean(), (o, value) =>
        {
            if (value.ToBoolean() && !o.Book.IsShared)
                throw ExcelErrors.CannotSet("HighlightChangesOnScreen", "Workbook");
            o.Excel.KeptOf(o.KeptBy)["HighlightChangesOnScreen"] = value.ToBoolean();
        });
        t.Kept("ListChangesOnNewSheet As Boolean", false);
        t.Kept("KeepChangeHistory As Boolean", true);
        t.Property("ChangeHistoryDuration As Long", o => !o.Kept("KeepChangeHistory", true).ToBoolean() ? 0 : o.Book.IsShared ? o.Book.HistoryDays : o.Kept("ChangeHistoryDuration", 0), (o, value) =>
        {
            o.Excel.KeptOf(o.KeptBy)["ChangeHistoryDuration"] = value.ToInt32();
            if (o.Book.IsShared && value.ToInt32() is >= 1 and <= 32767 and var days)
                o.Book.HistoryDays = days;
        });
        t.Get("RevisionNumber As Long", _ => 0);
        t.Harmless("HighlightChangesOptions, RevisionNumber");
        t.Method("PurgeChangeHistoryNow(Days As Long, [SharingPassword])", (o, a) =>
        {
            if (!o.Book.IsShared)
                throw ExcelErrors.ObjectFailed("PurgeChangeHistoryNow", "Workbook");
            // More days than Excel keeps a history for raise an error of their own (measured).
            o.Book.ForgetChanges(a[0].ToInt32() is var days && days > 32767 ? throw ExcelErrors.Invalid() : days > 0 ? days : throw DrawingErrors.Bad());
        });
        t.Method("MergeWorkbook(Filename)", async (o, a) =>
        {
            Workbook copy;
            try
            {
                copy = Workbook.Open(o.Excel.ReadFile(ExcelApplication.PathOf(a, a[0].ToText())));
            }
            catch (Exception e) when (e is InvalidDataException or VbaException or IOException)
            {
                throw ExcelErrors.ObjectFailed("MergeWorkbook", "Workbook");
            }
            using (copy)
            {
                if (!o.Book.IsShared || !copy.IsShared)
                    throw ExcelErrors.ObjectFailed("MergeWorkbook", "Workbook");
                try
                {
                    o.Book.MergeChanges(copy);
                }
                catch (InvalidOperationException)
                {
                    throw ExcelErrors.Failed("The two workbooks are no copies of one shared workbook, or their histories do not go back far enough.");
                }
            }
            await o.Excel.Affected(o.Book);
            o.Book.Saved = true;
        });
    }

    /// <summary>Who has the workbook open: name, since when, 1 for alone and 2 for shared, by rows.</summary>
    VbaValue Users()
    {
        IReadOnlyList<(string Name, DateTime Since)> users = Book.IsShared && Book.SharedUsers is { Count: > 0 } several ? [.. several.Select(u => (u.Name, u.Since))] : [(Excel.UserName, Excel.Host.Now)];
        var all = new VbaArray(VbaKind.Variant, (1, users.Count), (1, 3));
        for (var i = 0; i < users.Count; i++)
        {
            all[i + 1, 1] = users[i].Name;
            all[i + 1, 2] = VbaValue.Date(users[i].Since);
            all[i + 1, 3] = Book.IsShared ? 2 : 1;
        }
        return all;
    }

    async ValueTask ProtectSharingAsync(VbaArguments a)
    {
        // Filename, Password, WriteResPassword, ReadOnlyRecommended, CreateBackup, SharingPassword, FileFormat
        Book.ProtectSharing(a.Text(5));
        if (a.Has(4))
            Book.KeepsBackup = a[4].ToBoolean();
        await Excel.SaveAsAsync(Book, a.Text(0) is { Length: > 0 } name ? ExcelApplication.PathOf(a, name) : Book.FileName ?? throw ExcelErrors.MethodFailed("ProtectSharing", "Workbook"), a.Text(1));
    }

    /// <summary>The changes a macro means by When, Who and Where.</summary>
    TrackedChangeFilter Meant(VbaArguments a)
    {
        if (!Book.IsShared)
            throw ExcelErrors.Failed("The workbook keeps no list of changes: it is not shared.");
        var filter = new TrackedChangeFilter();
        if (a.Has(0))
        {
            filter = a[0].IsText && !double.TryParse(a[0].ToText(), NumberStyles.Float, CultureInfo.InvariantCulture, out _) || a[0].Kind == VbaKind.Date
                ? filter with { Since = VbaValue.Date(a[0].ToDouble()).ToDateTime() }
                : a[0].ToInt32() switch { 1 => filter with { SinceSaveOf = Excel.UserName }, 3 => filter with { NotReviewed = true }, _ => filter };
        }
        if (a.Text(1) is { Length: > 0 } who)
        {
            // "Everyone", "Everyone but Me", or a name.
            filter = who.StartsWith("Everyone but", StringComparison.OrdinalIgnoreCase) ? filter with { But = Excel.UserName } : who.Equals("Everyone", StringComparison.OrdinalIgnoreCase) ? filter : filter with { Who = who };
        }
        if (a.Has(2))
        {
            var cells = a[2].AsObject as RangeObject ?? Excel.CellsOf(Book.ActiveSheet, a[2].ToText()) ?? throw ExcelErrors.Mismatch();
            filter = filter with { Sheet = cells.Sheet, Ranges = [.. cells.Areas] };
        }
        return filter;
    }
}
