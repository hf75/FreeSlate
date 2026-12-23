namespace FreeSlate.Xlsx.Pivot;

// What a cache says of its records beside them: whether they are kept in the file, when they were read, and what is kept
// of a source that changed (measured: tests/corpus/xlsx/questions/make, p8).
public sealed partial class PivotCache
{
    /// <summary>
    /// How many items each field on an axis keeps that the source no longer has when the cache is refreshed: null for all
    /// of them, as Excel does by itself, 0 for none, up to 1,048,576. Dates the source lost go in any case.
    /// </summary>
    public int? MissingItemsLimit
    {
        get => PivotMarkup.Int(Root, "missingItemsLimit");
        set
        {
            if (value is < 0 or > 1048576)
                throw new ArgumentOutOfRangeException(nameof(value), value, "A field keeps 0 to 1,048,576 items its source no longer has.");
            Note(() => Root.SetAttributeValue("missingItemsLimit", value is { } limit ? PivotMarkup.Text(limit) : null));
        }
    }

    /// <summary>Whether the cache may be refreshed. Switched off, <see cref="Refresh()"/> refuses, and so does Excel's command.</summary>
    public bool AllowRefresh
    {
        get => PivotMarkup.Flag(Root, "enableRefresh", true);
        set => Note(() => PivotMarkup.SetFlag(Root, "enableRefresh", value, true));
    }

    /// <summary>
    /// Whether the file keeps the cache's records. Without them it is smaller, but its tables can be changed again only once
    /// they were refreshed (<see cref="RefreshOnLoad"/> has Excel do so by itself); as long as the workbook is open the
    /// records are there.
    /// </summary>
    public bool SaveData
    {
        get => PivotMarkup.Flag(Root, "saveData", true);
        set
        {
            if (value == SaveData)
                return;
            var held = Records;
            if (!value && RecordsPart is { } part && Package.Relationships(Part).FirstOrDefault(r => !r.External && string.Equals(r.Target, part, StringComparison.OrdinalIgnoreCase)) is { } relationship)
            {
                Root.SetAttributeValue(System.Xml.Linq.XName.Get("id", RelationshipsNamespace), null);
                Editing.SheetParts.Remove(Package, Part, relationship);
            }
            PivotMarkup.SetFlag(Root, "saveData", value, true);
            if (held.Count > 0)
                SetRecords(held);
            Write();
            Workbook.Edited();
        }
    }

    /// <summary>Whether Excel is to need as little memory as it can for the cache, for which refreshing it takes longer.</summary>
    public bool OptimizeMemory
    {
        get => PivotMarkup.Flag(Root, "optimizeMemory", false);
        set => Note(() => PivotMarkup.SetFlag(Root, "optimizeMemory", value, false));
    }

    /// <summary>Whether a cache of an old version of Excel becomes one of today's with its next refresh, and its tables with it.</summary>
    public bool UpgradeOnRefresh
    {
        get => PivotMarkup.Flag(Root, "upgradeOnRefresh", false);
        set => Note(() => PivotMarkup.SetFlag(Root, "upgradeOnRefresh", value, false));
    }

    /// <summary>When the cache was refreshed last, in the local time of who did; null where the file does not tell.</summary>
    public DateTime? RefreshedDate
    {
        get
        {
            if ((string?)Root.Attribute("refreshedDateIso") is { } iso
                && DateTime.TryParse(iso, System.Globalization.CultureInfo.InvariantCulture, System.Globalization.DateTimeStyles.None, out var date))
                return date;
            return double.TryParse((string?)Root.Attribute("refreshedDate"), System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out var serial)
                && serial > 0 ? DateSerial.ToDateTime(serial) : null;
        }
    }

    /// <summary>Who refreshed the cache last, as Excel notes the name of its user; null where the file does not tell: refreshing it here leaves no name.</summary>
    public string? RefreshedBy => PivotMarkup.Decode((string?)Root.Attribute("refreshedBy"));

    void Note(Action change)
    {
        change();
        Write();
        Workbook.Edited();
    }
}
