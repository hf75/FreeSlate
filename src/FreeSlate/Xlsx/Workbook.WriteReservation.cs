using System.Xml.Linq;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Editing;

namespace FreeSlate;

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
            return false;
        }
    }

    void SharingChanged()
    {
        if (SharingElement is { HasAttributes: false } empty)
            empty.Remove();
        partChanged = true;
        Touched();
    }
}
