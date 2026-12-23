using FreeSlate.Xlsx.Strings;

namespace FreeSlate.Xlsx.Xls;

// Passwords and protection.
sealed partial class BookWriter
{
    /// <summary>How the file is encrypted; null for one that is not.</summary>
    XlsCrypto.Seal? seal;

    /// <summary>
    /// Says that the file cannot be written without a password, and that it is encrypted. Excel encrypts with a password of
    /// its own, which every version tries, where the structure of the workbook is protected by one: measured, also where
    /// the .xlsx keeps that password in a way this format cannot, so that the structure is then protected without one.
    /// </summary>
    void Encryption()
    {
        if (SheetRecords.Verifier(Child(root, "fileSharing"), "reservationPassword") != 0)
            output.Record(Rt.WriteProtect);
        var protection = Child(root, "workbookProtection");
        if (!string.IsNullOrEmpty(password))
            seal = XlsCrypto.Seal.For(password);
        else if (Flag(protection, "lockStructure") && (Text(protection, "workbookPassword") ?? Text(protection, "workbookHashValue")) != null)
            seal = XlsCrypto.Seal.Usual();
        if (seal != null)
            output.Record(Rt.FilePass, seal.Record);
    }

    /// <summary>Whether Excel suggests opening the file for reading, and the password without which it is only read.</summary>
    void Sharing()
    {
        if (Child(root, "fileSharing") is not { } sharing)
            return;
        var (recommended, verifier) = (Flag(sharing, "readOnlyRecommended"), SheetRecords.Verifier(sharing, "reservationPassword"));
        // Nothing where the password is known only as a hash of later versions, as Excel does it.
        if (!recommended && verifier == 0)
            return;
        output.Begin(Rt.FileSharing).U16(recommended ? 1 : 0).U16(verifier);
        if (verifier == 0)
            output.U16(0);
        else
            output.Text(SheetRecords.Cut(XString.Decode(Text(sharing, "userName") ?? ""), 54));
        output.End();
    }

    /// <summary>Whether windows and structure stay as they are, and the numbers of the passwords; those of later versions, which are kept as hashes, the format has no place for.</summary>
    void Protection()
    {
        var protection = Child(root, "workbookProtection");
        output.Record(Rt.WinProtect, Flag(protection, "lockWindows"));
        output.Record(Rt.Protect, Flag(protection, "lockStructure"));
        output.Record(Rt.Password, SheetRecords.Verifier(protection, "workbookPassword"));
        // Whether the log of changes stays: only of a workbook that is shared, which one of a newer format is not any more.
        output.Record(Rt.Prot4Rev, 0);
        output.Record(Rt.Prot4RevPass, SheetRecords.Verifier(protection, "revisionsPassword"));
    }
}
