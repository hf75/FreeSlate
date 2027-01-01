using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Opc;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Formulas;
using FreeSlate.Xlsx.Ods;
using FreeSlate.Xlsx.Sharing;

namespace FreeSlate;

// A shared workbook: several people work in one file, which keeps who changed what.
public sealed partial class Workbook
{
    /// <summary>
    /// Whether the workbook is shared, in Excel's older way of several people working in one file: the file keeps who
    /// changed what since then (see <see cref="TrackedChanges"/>). Saving it adds what was changed since to its history.
    /// </summary>
    public bool IsShared => ChangeLog.Shared(Package, part);

    /// <summary>
    /// Shares the workbook (Review &gt; Share Workbook): from now on the file keeps who changed what, with <see cref="UserName"/>
    /// for what is changed here, and several people can have it open in Excel. Excel shares no workbook with a table or an XML map, none
    /// that is saved without the names of who worked on it (<see cref="RemovesPersonalInformation"/>). While one is shared it refuses what
    /// its history cannot tell: merging cells, putting in or taking out blocks of them, deleting sheets, formats by condition, validations,
    /// links, charts, pictures. Those there are stay with their cells while these are cleared, copied or filled. So does the engine.
    /// </summary>
    /// <exception cref="InvalidOperationException">The workbook is shared already, or it holds what no shared workbook can hold.</exception>
    public void Share() => Whole(() =>
    {
        if (IsShared)
            throw new InvalidOperationException("The workbook is shared already.");
        if (Tables.Count > 0)
            throw new InvalidOperationException("A workbook with a table cannot be shared.");
        if (Package.Relationships(part).Any(r => r.Is("xmlMaps")))
            throw new InvalidOperationException("A workbook with an XML map cannot be shared.");
        if (RemovesPersonalInformation)
            throw new InvalidOperationException("A workbook that is saved without the names of who worked on it cannot be shared: its history names them.");
        var parts = NoParts();
        ChangeLog.Create(Package, parts, part, markup.Root!.Name.Namespace, UserName ?? "", Clock?.Invoke() ?? DateTime.Now, SheetIds(Numbered()));
        Put(Package, parts);
        (shared, written) = (new SharedState(With(SavedParts()), null), null);
        return 1;
    });

    /// <summary>
    /// Stops sharing the workbook (Review &gt; Unshare Workbook): its history goes with it. Nothing happens to one that is not shared.
    /// </summary>
    /// <exception cref="InvalidOperationException">The sharing is protected (see <see cref="ProtectSharing"/>).</exception>
    public void StopSharing()
    {
        if (!IsShared)
            return;
        if (IsSharingProtected)
            throw new InvalidOperationException("The sharing is protected: the protection has to be taken away first.");
        Whole(() =>
        {
            var parts = NoParts();
            ChangeLog.Delete(Package, parts, part);
            Put(Package, parts);
            (shared, written) = (SharedState.Opened, null);
            return 1;
        });
    }

    /// <summary>
    /// Has the workbook be shared with a history of its own: that of a file of another format it was read from. A workbook that cannot be shared
    /// stays as it is.
    /// </summary>
    /// <param name="tell">Tells what was changed, given what makes the records.</param>
    /// <param name="accepted">The numbers of the changes that were accepted, filled as they are told.</param>
    internal void Adopt(Func<ChangeRecords, List<OdsSave>> tell, IReadOnlySet<int> accepted, bool locked)
    {
        if (Tables.Count > 0 || IsShared)
            return;
        var main = markup.Root!.Name.Namespace;
        var numbers = Numbered();
        var ids = SheetIds(numbers);
        var saves = tell(new ChangeRecords(this, main, s => numbers.GetValueOrDefault(s)));
        var parts = NoParts();
        ChangeLog.Create(Package, parts, part, main, saves.FirstOrDefault()?.User ?? "", saves.FirstOrDefault()?.Time ?? default, ids);
        Put(Package, parts);
        if (ChangeLog.Read(Package, part) is not { } log)
            return;
        parts = NoParts();
        // The other format has no days after which changes are forgotten.
        log.Days = short.MaxValue;
        foreach (var (user, time, records) in saves)
        {
            var save = log.Begin(user, time, ids);
            save.Records.AddRange(records.Select(r => new ChangeLog.Record(save, r)));
            log.Write(Package, parts, save);
        }
        if (accepted.Count > 0)
            log.Review(accepted);
        log.WriteHeaders(parts);
        Put(Package, parts);
        if (locked)
            ProtectSharing();
    }

    /// <summary>Whether the sharing is protected: it cannot be stopped, and so the history stays.</summary>
    public bool IsSharingProtected => SheetSections.Flag(ProtectionElement, "lockRevision", false);

    /// <summary>Whether a password is needed to take the protection of the sharing away.</summary>
    internal bool SharingAsksPassword => IsSharingProtected && ProtectionElement is { } protection && Passwords.Has(protection, "revisions");

    /// <summary>
    /// Protects the sharing (Review &gt; Protect and Share Workbook): it cannot be stopped, which would take the history away. A
    /// workbook that is not shared is shared first. A password is asked for to take the protection away.
    /// </summary>
    /// <exception cref="InvalidOperationException">The sharing is protected with a password already, or the workbook cannot be shared.</exception>
    public void ProtectSharing(string? password = null) => Whole(() =>
    {
        if (ProtectionElement is { } there && Passwords.Has(there, "revisions"))
            throw new InvalidOperationException("The sharing is protected with a password already.");
        if (!IsShared)
            Share();
        var element = ProtectionElement ?? MadeProtection();
        if (!string.IsNullOrEmpty(password))
            Passwords.Write(element, password, "revisions", "revisionsAlgorithmName", "revisionsHashValue", "revisionsSaltValue", "revisionsSpinCount");
        element.SetAttributeValue("lockRevision", "1");
        ProtectHistory(true);
        return 1;
    });

    /// <summary>Takes the protection of the sharing away; one with a password asks for it. The workbook stays shared.</summary>
    /// <exception cref="PasswordException">The protection needs a password, or the password is wrong.</exception>
    public void UnprotectSharing(string? password = null)
    {
        if (!IsSharingProtected || ProtectionElement is not { } protection)
            return;
        Passwords.Check(protection, password, "revisions", "revisionsAlgorithmName", "revisionsHashValue", "revisionsSaltValue", "revisionsSpinCount");
        Whole(() =>
        {
            protection.Attributes().Where(a => a.Name.LocalName.StartsWith("revisions", StringComparison.Ordinal) || a.Name.LocalName == "lockRevision").Remove();
            if (!protection.HasAttributes)
                protection.Remove();
            ProtectHistory(false);
            return 1;
        });
    }

    /// <summary>Has the history say, too, whether the sharing is protected, as Excel does.</summary>
    void ProtectHistory(bool on)
    {
        if (ChangeLog.Read(Package, part, logs: false) is { } log)
        {
            log.Root.SetAttributeValue("protected", on ? "1" : null);
            var parts = NoParts();
            log.WriteHeaders(parts);
            Put(Package, parts);
        }
        partChanged = true;
        Touched();
    }

    /// <summary>
    /// Who has the shared workbook open, as the file says it (Review &gt; Share Workbook, "Who has this workbook open now"): every
    /// Excel that opens a shared workbook enters its user there and takes them out as it closes it. An engine that only
    /// reads the file is not among them.
    /// </summary>
    public IReadOnlyList<SharedUser> SharedUsers => ChangeLog.Users(Package, part);

    /// <summary>Takes a user off the list of those who have the workbook open (Excel's "Remove User"): what they changed and did not save is lost to them.</summary>
    /// <returns>Whether the user was on the list.</returns>
    public bool RemoveSharedUser(SharedUser user)
    {
        ArgumentNullException.ThrowIfNull(user);
        return SharedUsers.Contains(user) && Whole(() =>
        {
            var parts = NoParts();
            ChangeLog.Remove(Package, parts, part, user);
            Put(Package, parts);
            return 1;
        }) > 0;
    }

    /// <summary>
    /// The name of the workbook's user, under which a shared workbook keeps the changes (Excel's File &gt; Options &gt; General &gt;
    /// User name). It is the host's to give: the engine does not take it from the machine.
    /// </summary>
    public string? UserName { get; set; }

    /// <summary>
    /// The changes a shared workbook keeps, the oldest first, as Excel lists them (Review &gt; Track Changes &gt; Highlight
    /// Changes, with When, Who and Where, "List changes on a new sheet"), and with them the changes of formats and notes,
    /// which Excel keeps without listing them. What was changed since the workbook was opened is part of it once it was saved, as in Excel.
    /// An empty list for a workbook that is not shared.
    /// </summary>
    public IReadOnlyList<TrackedChange> TrackedChanges(TrackedChangeFilter? filter = null) =>
        Tracked() is { } history ? [.. ChangeList.Of(history, filter).Select(e => ChangeList.Of(history, e, Culture))] : [];

    /// <summary>
    /// Accepts changes of a shared workbook (Review &gt; Track Changes &gt; Accept/Reject Changes): they stay as they are and are not
    /// asked about again (<see cref="TrackedChange.Reviewed"/>). Those the filter means and that were not reviewed yet; how many. What was changed
    /// since the workbook was saved is taken as saved first, as in Excel.
    /// </summary>
    /// <exception cref="InvalidOperationException">The workbook is not shared, or its history cannot be read.</exception>
    public int AcceptChanges(TrackedChangeFilter? filter = null) => Review(filter, (history, meant) =>
    {
        var accepted = meant.Where(e => e.Listed && !e.Reviewed && e.Kind != TrackedChangeKind.SheetAdded).Select(e => e.Record.Id).ToHashSet();
        history.Log.Review(accepted);
        var parts = NoParts();
        history.Log.WriteHeaders(parts);
        Put(Package, parts);
        return accepted.Count;
    });

    /// <summary>
    /// Rejects changes of a shared workbook: those the filter means and that were not reviewed yet. Each is taken back as if it had not been
    /// made: a cell holds again what it held before, wherever it is now, rows and columns that were put in go with what was typed into them,
    /// those taken out come back with their cells, moved cells go back. Later changes that build on it go with it, whoever made them. What
    /// takes a change back is a change of the history itself. Added sheets stay, as do formats and notes. Gives how many changes were made to take them back.
    /// </summary>
    /// <remarks>
    /// Excel gives formulas the cells they lost to a deletion back only where its history says the place of the reference; the engine finds
    /// the others where the formula leaves no doubt. It saves the workbook before it rejects anything: what was changed since it was saved is taken as saved here, too.
    /// </remarks>
    /// <exception cref="InvalidOperationException">The workbook is not shared, its history cannot be read or followed, or a sheet's protection forbids it: nothing is changed then.</exception>
    public int RejectChanges(TrackedChangeFilter? filter = null) => Review(filter, (history, meant) =>
    {
        var numbers = Numbered();
        var save = history.Log.Begin(UserName ?? "", Clock?.Invoke() ?? DateTime.Now, SheetIds(numbers));
        var count = Rejection.Of(this, history, meant, save, s => numbers.GetValueOrDefault(s));
        if (count == 0)
            return 0;
        history.Log.Review(save.Records.Where(r => r.Id > 0 && r.Name != "rcft").Select(r => r.Id).ToHashSet());
        var parts = NoParts();
        history.Log.Write(Package, parts, save);
        Put(Package, parts);
        return count;
    });

    /// <summary>
    /// Takes over what was changed in a copy of this shared workbook (Compare and Merge Workbooks), behind what was changed here: where both changed a cell it
    /// is then as in the copy. What was changed here since the workbook was saved is taken as saved first, as in Excel. The changes stay those of the people who made them
    /// (<see cref="TrackedChanges"/>), and a copy that is merged again changes nothing more. Formulas are to be calculated afterwards.
    /// </summary>
    /// <param name="copy">The copy as it was saved: a workbook made of the same one after it was shared, both with a history that goes back to that day.</param>
    /// <returns>How many changes were taken over.</returns>
    /// <exception cref="InvalidOperationException">The two are no copies of one shared workbook.</exception>
    public int MergeChanges(Workbook copy)
    {
        ArgumentNullException.ThrowIfNull(copy);
        if (ReferenceEquals(copy, this) || !IsShared || copy.Tracked() is not { } theirs)
            throw new InvalidOperationException("Only copies of one shared workbook can be merged.");
        return Whole(() =>
        {
            Keep(null);
            var log = ChangeLog.Read(Package, part) ?? throw new InvalidOperationException("The history of the workbook cannot be read.");
            var (ours, known) = (log.Saves.Select(s => s.Id).ToHashSet(), theirs.Log.Saves.Select(s => s.Id).ToHashSet());
            if (!ours.Overlaps(known))
                throw new InvalidOperationException("The two workbooks are no copies of one, or their histories do not go back far enough.");
            var merging = new Merging(this, SheetNumbers());
            foreach (var record in log.Saves.Where(s => !known.Contains(s.Id)).SelectMany(s => s.Records))
                merging.Known(record);
            var count = 0;
            foreach (var save in theirs.Log.Saves.Where(s => !ours.Contains(s.Id)))
            {
                count += theirs.Entries.Count(e => e.Record.Save == save && merging.Take(e));
                merging.Settle();
                Keep(save);
            }
            return count;
        });
    }

    /// <summary>Makes what was changed since the workbook was saved a save of its history, of the user's or of the one who saved it elsewhere.</summary>
    void Keep(ChangeLog.Save? of)
    {
        var parts = NoParts();
        WriteHistory(parts, of);
        Put(Package, parts);
        (shared, written) = (new SharedState(With(SavedParts()), null), null);
    }

    /// <summary>
    /// Forgets what was changed in a shared workbook, but for what was saved in the last days and the last save of all; the workbook itself stays as it is.
    /// Changes that are forgotten cannot be rejected any more, and copies that were made before them cannot be merged.
    /// </summary>
    /// <returns>How many saves were forgotten.</returns>
    /// <exception cref="InvalidOperationException">The workbook is not shared, or its history cannot be read.</exception>
    public int ForgetChanges(int days)
    {
        ArgumentOutOfRangeException.ThrowIfLessThan(days, 1);
        if (!IsShared)
            throw new InvalidOperationException("The workbook is not shared: it keeps no changes.");
        return Whole(() =>
        {
            Keep(null);
            var log = ChangeLog.Read(Package, part, logs: false) ?? throw new InvalidOperationException("The history of the workbook cannot be read.");
            var parts = NoParts();
            var count = log.Forget(Package, parts, (Clock?.Invoke() ?? DateTime.Now).AddDays(-days));
            Put(Package, parts);
            (shared, written) = (new SharedState(With(SavedParts()), null), null);
            return count;
        });
    }

    /// <summary>
    /// For how many days a shared workbook keeps who changed what (Review &gt; Share Workbook, Advanced), 30 at first: what was saved before leaves the
    /// history when the workbook is saved with new changes. 0 for a workbook that is not shared.
    /// </summary>
    /// <exception cref="InvalidOperationException">Set while the workbook is not shared.</exception>
    public int HistoryDays
    {
        get => IsShared && ChangeLog.Read(Package, part, logs: false) is { } log ? log.Days : 0;
        set
        {
            ArgumentOutOfRangeException.ThrowIfLessThan(value, 1);
            ArgumentOutOfRangeException.ThrowIfGreaterThan(value, 32767);
            if (!IsShared || ChangeLog.Read(Package, part, logs: false) is not { } log)
                throw new InvalidOperationException("The workbook is not shared: it keeps no changes.");
            if (log.Days == value)
                return;
            log.Days = value;
            var parts = NoParts();
            log.WriteHeaders(parts);
            Put(Package, parts);
            Saved = false;
        }
    }

    // ---------------------------------------------------------------- the history

    SharedState shared = SharedState.Opened;
    SharedSaves? written;

    /// <summary>Whether what moves cells is not to be kept: it takes changes back, or the workbook is one to hold another against.</summary>
    bool quiet;

    /// <summary>Whether the workbook refuses what a shared one cannot have changed (see <see cref="Refusals.Unshared"/>).</summary>
    internal bool Refuses => !quiet && IsShared;

    /// <summary>Keeps rows and columns put in or taken out, or cells moved, before they are, for the history of a shared workbook.</summary>
    internal void Sharing(CellEdit edit)
    {
        if (quiet || !IsShared)
            return;
        IReadOnlyList<LoggedCell> gone = edit switch
        {
            LineEdit { Insert: false } lines => LoggedCell.Of(lines.Sheet, ChangeHistory.Area(lines)),
            BlockMove move => [.. LoggedCell.Of(move.Target, move.Destination).Where(c => !move.OnItsSheet || !move.Block.Contains(c.Cell))],
            _ => [],
        };
        shared = shared with { Last = new CellsEdited(shared.Last, edit, gone) };
    }

    /// <summary>Keeps that a sheet was added to a shared workbook, or is about to be renamed.</summary>
    void Sharing(Worksheet sheet, string? newName)
    {
        if (!quiet && IsShared)
            shared = shared with { Last = newName == null ? new SheetMade(shared.Last, sheet, sheets.IndexOf(sheet)) : new SheetNamed(shared.Last, sheet, newName) };
    }

    /// <summary>What new changes are told from: the workbook as it was saved last, or as it was when its history was written last; what moved its cells since; and what was saved since then.</summary>
    (OpcPackage Then, List<SharedEdit> Edits, IReadOnlyList<ChangeLog.Save> Saves) Told()
    {
        if (written is { } saved && ReferenceEquals(saved.From.Base, shared.Base) && SharedEdit.Since(shared.Last, saved.From.Last) is { } since)
            return (saved.Package, since, saved.Saves);
        return (shared.Base ?? Package.Opened(), SharedEdit.Since(shared.Last, null)!, []);
    }

    /// <summary>The history of a shared workbook, followed to what the workbook holds now; null for one without.</summary>
    ChangeHistory? Tracked()
    {
        if (!IsShared || ChangeLog.Read(Package, part) is not { } log)
            return null;
        var (_, edits, saves) = Told();
        log.Saves.AddRange(saves);
        return new ChangeHistory(this, log, SheetNumbers(), edits);
    }

    /// <summary>
    /// The history of a shared workbook as a file of another format is to tell it: with what was changed since the workbook was saved, which is taken as
    /// saved now. Null for a workbook without a history.
    /// </summary>
    internal ChangeHistory? ToldHistory()
    {
        if (!IsShared)
            return null;
        var parts = WithHistory(SavedParts());
        return ChangeLog.Read(parts.Count > 0 ? With(parts) : Package, part) is { } log ? new ChangeHistory(this, log, SheetNumbers(), [], still: true) : null;
    }

    /// <summary>Adds what was changed in a shared workbook to its history, for the parts that are saved.</summary>
    Dictionary<string, byte[]?> WithHistory(Dictionary<string, byte[]?> parts)
    {
        if (parts.Count == 0 && shared.Last == null || !IsShared)
            return parts;
        try
        {
            if (WriteHistory(parts, forgets: true) is { Count: > 0 } saves)
                written = new SharedSaves(shared, With(parts), saves);
        }
        // A workbook whose changes cannot be told is saved all the same: its history says nothing of them.
        catch (Exception e) when (e is InvalidOperationException or ArgumentException or FormatException or InvalidDataException) { }
        return parts;
    }

    /// <summary>
    /// Writes what was changed since the history was written last as a save of the user's with its log, behind what was saved since then.
    /// None where nothing was changed that a history tells.
    /// </summary>
    /// <param name="of">The save of a copy whose changes were made here; null for the user's own.</param>
    /// <param name="forgets">Whether what is older than the days changes are kept for goes, as it does when the workbook is saved.</param>
    IReadOnlyList<ChangeLog.Save> WriteHistory(Dictionary<string, byte[]?> parts, ChangeLog.Save? of = null, bool forgets = false)
    {
        if (ChangeLog.Read(Package, part, logs: false) is not { } log)
            return [];
        var (then, edits, saves) = Told();
        foreach (var save in saves)
        {
            log.Saves.Add(save);
            log.Write(Package, parts, save);
        }
        var numbers = Numbered();
        var before = new Workbook(then.Copy()) { quiet = true, Culture = Culture, Faces = Faces, fileName = fileName };
        var records = OwnChanges.Of(this, before, edits, log.Main, numbers, log.Last);
        if (records.Count > 0 || of != null)
        {
            var save = log.Begin(of?.User ?? UserName ?? "", of?.Time ?? Clock?.Invoke() ?? DateTime.Now, SheetIds(numbers));
            if (of != null)
                save.Header.SetAttributeValue("guid", of.Id);
            save.Records.AddRange(records.Select(r => new ChangeLog.Record(save, r)));
            log.Write(Package, parts, save);
            saves = [.. saves, save];
        }
        if (forgets && saves.Count > 0)
            log.Forget(Package, parts, (Clock?.Invoke() ?? DateTime.Now).AddDays(-log.Days));
        return saves;
    }

    /// <summary>The package as it would be with other parts.</summary>
    OpcPackage With(Dictionary<string, byte[]?> parts)
    {
        var copy = Package.Copy();
        Put(copy, parts);
        return copy;
    }

    static void Put(OpcPackage package, Dictionary<string, byte[]?> parts)
    {
        foreach (var (name, bytes) in parts)
        {
            if (bytes != null)
                package.Replace(name, bytes);
            else
                package.Remove(name);
        }
    }

    static Dictionary<string, byte[]?> NoParts() => new(StringComparer.OrdinalIgnoreCase);

    /// <summary>
    /// Reviews changes: with those the user made since the workbook was saved taken as saved, wholly or not at all.
    /// </summary>
    int Review(TrackedChangeFilter? filter, Func<ChangeHistory, IReadOnlyList<ChangeHistory.Entry>, int> work)
    {
        if (!IsShared)
            throw new InvalidOperationException("The workbook is not shared: it keeps no changes.");
        return Whole(() =>
        {
            // The history gets what is in none of its logs yet.
            var parts = NoParts();
            WriteHistory(parts);
            Put(Package, parts);
            if (ChangeLog.Read(Package, part) is not { } log)
                throw new InvalidOperationException("The history of the workbook cannot be read.");
            var history = new ChangeHistory(this, log, SheetNumbers(), []);
            var count = work(history, [.. ChangeList.Of(history, filter)]);
            if (count > 0)
                (shared, written) = (new SharedState(With(SavedParts()), null), null);
            return count;
        });
    }

    /// <summary>Does what takes many changes whole or not at all: where it does nothing or fails, the workbook is as it was.</summary>
    int Whole(Func<int> work)
    {
        LoadAll();
        var journal = Keep();
        var before = Take(null);
        var (step, edited, saves, wasQuiet) = (journal.Step, journal.Edited, written, quiet);
        var changes = new List<Change>();
        journal.Step = changes;
        journal.Next();
        var count = 0;
        try
        {
            quiet = true;
            return count = work();
        }
        finally
        {
            quiet = wasQuiet;
            journal.Step = null;
            if (count == 0)
            {
                journal.Revert(changes);
                Restore(before);
                (journal.Edited, written) = (edited, saves);
            }
            else
                step?.AddRange(changes);
            journal.Step = step;
            journal.Next();
        }
    }

    /// <summary>The sheets by the numbers the file gives them (sheetId), which the history names them by.</summary>
    Dictionary<int, Worksheet> SheetNumbers()
    {
        var numbers = new Dictionary<int, Worksheet>();
        IEnumerable<(Worksheet Sheet, XElement Entry)> entries = sheetEntries != null ? sheetEntries.Where(e => sheets.Contains(e.Key)).Select(e => (e.Key, e.Value))
            : sheets.Zip(markup.Root!.Elements(markup.Root.Name.Namespace + "sheets").Elements());
        foreach (var (sheet, entry) in entries)
        {
            if (int.TryParse((string?)entry.Attribute("sheetId"), NumberStyles.None, CultureInfo.InvariantCulture, out var number))
                numbers.TryAdd(number, sheet);
        }
        return numbers;
    }

    /// <summary>The numbers of the sheets, those added since the workbook was opened among them.</summary>
    Dictionary<Worksheet, int> Numbered()
    {
        WriteSheets();
        return SheetNumbers().ToDictionary(e => e.Value, e => e.Key);
    }

    List<int> SheetIds(Dictionary<Worksheet, int> numbers) => [.. sheets.Where(numbers.ContainsKey).Select(s => numbers[s])];
}
