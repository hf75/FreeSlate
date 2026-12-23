using System.Xml.Linq;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Editing;

namespace FreeSlate;

/// <summary>The program that saved a file, as the file says it.</summary>
public sealed record SavedWith
{
    /// <summary>Its name: "Microsoft Excel".</summary>
    public string? Program { get; init; }

    /// <summary>Its version: "16.0300".</summary>
    public string? Version { get; init; }

    /// <summary>The version of Excel that saved the file last, as a number of its own: 4 is Excel 2007, 5 is 2010, 6 is 2013, 7 is 2016 and what came since.</summary>
    public int? LastEdited { get; init; }

    /// <summary>The oldest version that ever saved it.</summary>
    public int? LowestEdited { get; init; }

    /// <summary>The build of the version that saved it last.</summary>
    public int? Build { get; init; }
}

// Who may write the file: a workbook can ask to be opened for reading only, and keep a password for those who write.
public sealed partial class Workbook
{
    XElement? SharingElement
    {
        get
        {
            var root = markup.Root!;
            return root.Element(root.Name.Namespace + "fileSharing");
        }
    }

    XElement EnsureSharing()
    {
        if (SharingElement is { } there)
            return there;
        var root = markup.Root!;
        var made = new XElement(root.Name.Namespace + "fileSharing");
        // The schema's place: behind the version of the file, before all else.
        if (root.Element(root.Name.Namespace + "fileVersion") is { } version)
            version.AddAfterSelf(made);
        else
            root.AddFirst(made);
        return made;
    }

    /// <summary>Whether the workbook asks whoever opens it to do so for reading only.</summary>
    public bool ReadOnlyRecommended
    {
        get => SheetSections.Flag(SharingElement, "readOnlyRecommended", false);
        set
        {
            if (value == ReadOnlyRecommended)
                return;
            SheetSections.Flag(EnsureSharing(), "readOnlyRecommended", value, false);
            SharingChanged();
        }
    }

    /// <summary>Whether a password is wanted from those who write the file; everybody may read it.</summary>
    public bool IsWriteReserved => SharingElement is { } sharing && (Passwords.Has(sharing, "") || Passwords.Has(sharing, "reservation"));

    /// <summary>The name of the user who keeps the file for those who know the password; null where it is not kept, or names nobody.</summary>
    public string? WriteReservedBy => IsWriteReserved ? (string?)SharingElement!.Attribute("userName") : null;

    /// <summary>Keeps the file for those who know a password: others open it for reading only. The file is not encrypted by it.</summary>
    /// <param name="password">The password; null or an empty one lets everybody write.</param>
    /// <param name="user">The name others read of who keeps it.</param>
    public void ReserveWriting(string? password, string? user = null)
    {
        if (string.IsNullOrEmpty(password) && !IsWriteReserved)
            return;
        var recommended = ReadOnlyRecommended;
        SharingElement?.Remove();
        if (!string.IsNullOrEmpty(password))
        {
            var made = EnsureSharing();
            if (!string.IsNullOrEmpty(user))
                made.SetAttributeValue("userName", user);
            Passwords.Write(made, password, "", "algorithmName", "hashValue", "saltValue", "spinCount");
        }
        if (recommended)
            SheetSections.Flag(EnsureSharing(), "readOnlyRecommended", true, false);
        SharingChanged();
    }

    /// <summary>Whether a password is the one the file is kept for; true for every one where it is not kept.</summary>
    public bool CheckWriting(string? password)
    {
        if (!IsWriteReserved)
            return true;
        var sharing = SharingElement!;
        try
        {
            Passwords.Check(sharing, password, Passwords.Has(sharing, "") ? "" : "reservation", "algorithmName", "hashValue", "saltValue", "spinCount");
            return true;
        }
        catch (Opc.PasswordException)
        {
            // Excel takes a hash of a kind it does not know for a wrong password too (measured).
            return false;
        }
    }

    /// <summary>
    /// Whether the author marked the workbook as final (File &gt; Info &gt; Protect Workbook &gt; Mark as Final): Excel shows such a file for reading, and lets the user edit it anyway once
    /// he says so, which takes the mark away. It protects nothing, and the engine changes the workbook as any other: a program asks before it lets the user edit, as it does for one that
    /// <see cref="ReadOnlyRecommended"/> or <see cref="IsWriteReserved"/> says so of.
    /// </summary>
    public bool IsFinal
    {
        get => CustomProperties.TryGetValue(FinalMark, out var mark) && mark is true;
        set
        {
            if (value == IsFinal)
                return;
            // The mark is a property of the file that Word and PowerPoint write too, and the file's status says it in the user's language; Excel takes both out where the
            // workbook is final no more (measured).
            SetCustomProperty(FinalMark, value ? true : null);
            if (value || Properties.Status is { } status && (status == Culture.Language.Final || status == "Final"))
                SetProperties(new DocumentProperties { Status = value ? Culture.Language.Final : "" });
            Edited();
        }
    }

    const string FinalMark = "_MarkAsFinal";

    /// <summary>
    /// Which program saved the file last, and which versions of Excel had it before; what the file does not say is null.
    /// </summary>
    public SavedWith SavedWith
    {
        get
        {
            var root = markup.Root!;
            var version = root.Element(root.Name.Namespace + "fileVersion");
            int? Number(string name) => int.TryParse((string?)version?.Attribute(name), System.Globalization.NumberStyles.None, System.Globalization.CultureInfo.InvariantCulture, out var number) ? number : null;
            return new SavedWith { Program = PropertyText(false, "Application"), Version = PropertyText(false, "AppVersion"), LastEdited = Number("lastEdited"), LowestEdited = Number("lowestEdited"), Build = Number("rupBuild") };
        }
    }

    /// <summary>Whether Excel found the file damaged when it was opened last and saved what it could make of it; it says so until the file is sound again.</summary>
    public bool WasRepaired
    {
        get
        {
            var root = markup.Root!;
            return SheetSections.Flag(root.Element(root.Name.Namespace + "fileRecoveryPr"), "repairLoad", false);
        }
    }

    void SharingChanged()
    {
        if (SharingElement is { HasAttributes: false } empty)
            empty.Remove();
        // The file's properties say it too, for programs that open no workbook: 2 stands for the reading that is recommended (measured; a password alone leaves 0).
        var said = int.TryParse(PropertyText(false, "DocSecurity"), System.Globalization.NumberStyles.None, System.Globalization.CultureInfo.InvariantCulture, out var number) ? number : 0;
        if (ReadOnlyRecommended != ((said & 2) != 0))
            SetPropertyText(false, "DocSecurity", (said ^ 2).ToString(System.Globalization.CultureInfo.InvariantCulture));
        partChanged = true;
        Touched();
    }
}
