using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx.Sharing;

/// <summary>Which changes of a history a filter means, and how Excel lists them.</summary>
static class ChangeList
{
    /// <summary>The changes a filter means, in the order they were made.</summary>
    public static IEnumerable<ChangeHistory.Entry> Of(ChangeHistory history, TrackedChangeFilter? filter)
    {
        if (filter == null)
            return history.Entries;
        var since = -1;
        if (filter.SinceSaveOf is { } user)
            since = history.Log.Saves.FindLastIndex(s => Same(s.User, user));
        var first = since < 0 ? null : history.Log.Saves.Take(since + 1).ToHashSet();
        return history.Entries.Where(e => Meant(history, e, filter) && first?.Contains(e.Record.Save) != true);
    }

    static bool Same(string a, string b) => string.Equals(a, b, StringComparison.OrdinalIgnoreCase);

    static bool Meant(ChangeHistory history, ChangeHistory.Entry entry, TrackedChangeFilter filter)
    {
        var save = entry.Record.Save;
        // A sheet that was added is never asked about: accepting all changes leaves it out of those reviewed, and none is left to be (measured).
        if (filter.Since is { } time && save.Time < time || filter.NotReviewed && (entry.Reviewed || history.Settled.Contains(entry.Record.Id) || entry.Kind == TrackedChangeKind.SheetAdded))
            return false;
        if (filter.Who is { } who && !Same(who, save.User) || filter.But is { } but && Same(but, save.User))
            return false;
        if (filter.Sheet is not { } sheet)
            return true;
        IEnumerable<ChangeHistory.Spot> spots = entry.From is { } from ? [.. entry.Spots, from] : entry.Spots;
        if (filter.Ranges.Count == 0)
            return ReferenceEquals(entry.Sheet, sheet) || spots.Any(s => ReferenceEquals(s.Sheet, sheet));
        // Lines that were put in are meant by whole lines only, those that were taken out by any cell of the place they had
        // (measured: row 5 put in is not among the changes of A5 or C1:C20, but of 5:5; row 10 taken out is among those of C1:C20).
        bool Means(RangeRef area, RangeRef range) => range.Intersects(area) && entry.Kind switch
        {
            TrackedChangeKind.RowsInserted => range.IsWholeRows,
            TrackedChangeKind.ColumnsInserted => range.IsWholeColumns,
            _ => true,
        };
        return spots.Any(s => !s.Gone && ReferenceEquals(s.Sheet, sheet) && filter.Ranges.Any(r => Means(s.Area, r)));
    }

    /// <summary>A change as Excel lists it, in the words of a culture.</summary>
    public static TrackedChange Of(ChangeHistory history, ChangeHistory.Entry entry, Culture culture)
    {
        var words = SharingWords.For(culture);
        var outcome = entry.Record.Undoes ? TrackedChangeOutcome.Undoing : entry.Losing.Count > 0 ? TrackedChangeOutcome.Won : TrackedChangeOutcome.None;
        var values = entry.Kind is TrackedChangeKind.Cell or TrackedChangeKind.Name;
        var renamed = entry.Kind == TrackedChangeKind.SheetRenamed;
        return new TrackedChange
        {
            Number = entry.Listed ? entry.Record.Id : 0,
            Time = entry.Record.Save.Time,
            Who = entry.Record.Save.User,
            Kind = entry.Kind,
            Change = words.Changes[(int)entry.Kind],
            Sheet = entry.Sheet ?? entry.Owner,
            // A sheet that was added is listed under the name it got then (measured), all others under those they have now.
            SheetNames = entry.Kind == TrackedChangeKind.Name ? "" : entry.Kind == TrackedChangeKind.SheetAdded ? entry.Name : string.Join(", ", new[] { entry.From?.Sheet, entry.Spots.Count > 0 ? entry.Spots[0].Sheet : entry.Sheet }.OfType<Worksheet>().Distinct().Select(s => s.Name)),
            Ranges = [.. entry.Spots.Where(s => !s.Gone).Select(s => s.Area)],
            FromSheet = entry.From?.Sheet,
            From = entry.From is { Gone: false } from ? from.Area : null,
            Place = Place(entry, culture),
            OldContent = Given(entry.Old),
            NewContent = Given(entry.New),
            // A change that takes another one back does not say what was there before it (measured), but for names.
            Old = entry.Record.Undoes && entry.Kind != TrackedChangeKind.Name ? "" : renamed ? entry.OldName : values ? Text(entry, entry.Old, culture, words) : "",
            New = renamed ? entry.Name : values ? Text(entry, entry.New, culture, words) : "",
            Outcome = outcome,
            Result = words.Outcomes[(int)outcome],
            Losing = entry.Losing,
            Reviewed = entry.Reviewed || history.Settled.Contains(entry.Record.Id),
        };
    }

    static string Place(ChangeHistory.Entry entry, Culture culture)
    {
        if (entry.Kind == TrackedChangeKind.Name)
            return entry.Owner == null ? entry.Name : culture.SheetName(entry.Owner.Name) + "!" + entry.Name;
        List<ChangeHistory.Spot> spots = entry.From is { } from ? [from, .. entry.Spots] : entry.Spots;
        return spots.Exists(s => s.Gone) ? culture.ErrorText(CellError.Reference) : string.Join(", ", spots.Select(s => s.Area.ToString()));
    }

    static TrackedContent Given(ChangeHistory.Content content) =>
        new(content.Value, content.Formula == null ? null : "=" + (content.Parts is { } written ? written.Text : content.Formula)) { Rich = content.Rich };

    static string Text(ChangeHistory.Entry entry, ChangeHistory.Content content, Culture culture, SharingWords words)
    {
        if (content.Parts is { } written)
            return "=" + FormulaWriter.Show(written.Parts, written.Home.Row, written.Home.Column, culture);
        if (content.Formula != null)
            return "=" + content.Formula;
        return content.Value.Kind switch
        {
            ValueKind.Number => LoggedFormat.Showing(ChangeLog.Number(entry.Record.Element, "numFmtId"), culture).Format(content.Value, culture).Text,
            ValueKind.Logical => culture.Logical(content.Value.Logical),
            ValueKind.Error => culture.ErrorText(content.Value.Error),
            ValueKind.Text => content.Value.Text,
            _ => words.Blank,
        };
    }
}
