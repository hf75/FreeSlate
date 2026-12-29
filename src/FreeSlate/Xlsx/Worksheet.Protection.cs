using System.Xml.Linq;
using FreeSlate.Opc;
using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Editing;

namespace FreeSlate.Xlsx;

/// <summary>What the users of a protected sheet may still do.</summary>
[Flags]
public enum SheetAllowances
{
    None = 0,
    SelectLockedCells = 1,
    SelectUnlockedCells = 2,
    FormatCells = 4,
    FormatColumns = 8,
    FormatRows = 16,
    InsertColumns = 32,
    InsertRows = 64,
    InsertHyperlinks = 128,
    DeleteColumns = 256,
    DeleteRows = 512,
    Sort = 1024,
    AutoFilter = 2048,
    PivotTables = 4096,

    /// <summary>Change pictures, charts, shapes and notes.</summary>
    EditObjects = 8192,

    EditScenarios = 16384,

    /// <summary>What Excel allows where nothing else is asked for: cells may be selected.</summary>
    Usual = SelectLockedCells | SelectUnlockedCells,
}

// Protection of the sheet: its locked cells cannot be changed, nor what is not allowed.
public sealed partial class Worksheet
{
    // What the attribute names, and whether it forbids (1) where the sheet does not say (0 or left out).
    static readonly (SheetAllowances Allowance, string Name, bool Forbidden)[] Allowed =
    [
        (SheetAllowances.SelectLockedCells, "selectLockedCells", false), (SheetAllowances.SelectUnlockedCells, "selectUnlockedCells", false), (SheetAllowances.EditObjects, "objects", false),
        (SheetAllowances.EditScenarios, "scenarios", false), (SheetAllowances.FormatCells, "formatCells", true), (SheetAllowances.FormatColumns, "formatColumns", true), (SheetAllowances.FormatRows, "formatRows", true),
        (SheetAllowances.InsertColumns, "insertColumns", true), (SheetAllowances.InsertRows, "insertRows", true), (SheetAllowances.InsertHyperlinks, "insertHyperlinks", true),
        (SheetAllowances.DeleteColumns, "deleteColumns", true), (SheetAllowances.DeleteRows, "deleteRows", true), (SheetAllowances.Sort, "sort", true), (SheetAllowances.AutoFilter, "autoFilter", true),
        (SheetAllowances.PivotTables, "pivotTables", true),
    ];

    /// <summary>Whether the sheet is protected: its locked cells (all, unless a format says otherwise) cannot be changed.</summary>
    public bool IsProtected
    {
        get
        {
            Load();
            return Refusals.ProtectionOf(this) != null;
        }
    }

    /// <summary>What the sheet's protection allows; everything where it has none.</summary>
    public SheetAllowances Allowances
    {
        get
        {
            Load();
            if (Refusals.ProtectionOf(this) is not { } protection)
                return (SheetAllowances)((1 << Allowed.Length) - 1);
            return Allowed.Where(a => !SheetSections.Flag(protection, a.Name, a.Forbidden)).Aggregate(SheetAllowances.None, (all, a) => all | a.Allowance);
        }
    }

    /// <summary>
    /// Whether a user may change a cell: always where the sheet is not protected, else where the cell's format does not
    /// lock it, or where it belongs to a range users may change (<see cref="EditableRanges"/>). <see cref="Enter(int, int, string)"/> refuses other cells; a program that sets a cell's value itself is
    /// not held back.
    /// </summary>
    public bool CanEdit(int row, int column)
    {
        Check(row, column);
        Load();
        return Refusals.Protection(this) == null || !Style(row, column).Protection.Locked || OpenRanges().Exists(r => r.Contains(row, column));
    }

    /// <summary>Whether a user may change every cell of a range (see <see cref="CanEdit(int, int)"/>).</summary>
    public bool CanEdit(RangeRef range)
    {
        Check(range.Row, range.Column);
        Check(range.LastRow, range.LastColumn);
        Load();
        if (Refusals.Protection(this) == null)
            return true;
        return OpenRanges() is { Count: > 0 } open ? Rest(range, open).TrueForAll(IsUnlocked) : IsUnlocked(range);
    }

    /// <summary>Whether no cell of a range is locked by its format.</summary>
    bool IsUnlocked(RangeRef range)
    {
        // Cells the sheet does not have look as their row does, where it has a format of its own, else as their column.
        var formats = Workbook.Styles;
        bool? columns = null;
        for (var r = range.Row; r <= range.LastRow; r++)
        {
            var line = r < Cells.RowCount ? Cells.Row(r) : null;
            var held = 0;
            for (var i = 0; line != null && i < line.Count; i++)
            {
                if (line.Cells[i].Column < range.Column || line.Cells[i].Column > range.LastColumn)
                    continue;
                held++;
                if (formats.CellFormat(line.Cells[i].Style).Protection.Locked)
                    return false;
            }
            if (held == range.Columns)
                continue;
            if (line != null && (line.Flags & RowFlags.CustomFormat) != 0)
            {
                if (formats.CellFormat(line.Style).Protection.Locked)
                    return false;
                continue;
            }
            if (line == null || held == 0)
            {
                columns ??= Enumerable.Range(range.Column, range.Columns).All(c => !formats.CellFormat(Column(c)?.Style ?? 0).Protection.Locked);
                if (columns == false)
                    return false;
                // Below its last row all rows of the sheet are alike.
                if (r >= Cells.RowCount)
                    break;
                continue;
            }
            for (var c = range.Column; c <= range.LastColumn; c++)
            {
                if (formats.CellFormat(FormatIndex(r, c)).Protection.Locked)
                    return false;
            }
        }
        return true;
    }

    /// <summary>
    /// Whether the protection holds back users and the program that works for them, but no macros: what a macro asks for when it protects the sheet (UserInterfaceOnly), so that it can go on
    /// itself. No file says it: the next time the workbook is opened the protection holds for macros too, as in Excel.
    /// </summary>
    internal bool ProtectsUsersOnly { get; set; }

    /// <summary>
    /// Protects the sheet: its locked cells cannot be changed, and nothing else that is not allowed. A password is asked
    /// for to take the protection away; it does not encrypt the file. A sheet protected with one already refuses.
    /// Of a chart sheet the chart and the page setup cannot be changed, unless <see cref="SheetAllowances.EditObjects"/> allows it.
    /// </summary>
    public void Protect(string? password = null, SheetAllowances allow = SheetAllowances.Usual)
    {
        if (Kind == SheetKind.Chart)
        {
            ProtectChart(password, true, (allow & SheetAllowances.EditObjects) == 0);
            return;
        }
        RangeEditor.Ready(this);
        Refusals.Unshared(Workbook);
        if (AsksPassword)
            throw new InvalidOperationException("The sheet is protected with a password already.");
        Unlocked.Clear();
        Key = string.IsNullOrEmpty(password) ? null : Ods.OdsKey.Of(password);
        SheetSections.Change(this, "sheetProtection", protection =>
        {
            protection.RemoveAll();
            if (!string.IsNullOrEmpty(password))
                Passwords.Write(protection, password, "", "algorithmName", "hashValue", "saltValue", "spinCount");
            protection.SetAttributeValue("sheet", "1");
            foreach (var (allowance, name, forbidden) in Allowed)
                SheetSections.Flag(protection, name, (allow & allowance) == 0, forbidden);
        });
    }

    /// <summary>Protects a chart sheet. Changes are held back by the protection of its objects; that of its contents alone refuses nothing (measured).</summary>
    internal void ProtectChart(string? password, bool contents, bool objects)
    {
        Refusals.Unshared(Workbook);
        if (AsksPassword)
            throw new InvalidOperationException("The sheet is protected with a password already.");
        Key = string.IsNullOrEmpty(password) ? null : Ods.OdsKey.Of(password);
        SheetSections.Change(this, "sheetProtection", protection =>
        {
            protection.RemoveAll();
            if (!contents && !objects)
                return;
            if (!string.IsNullOrEmpty(password))
                Passwords.Write(protection, password, "", "algorithmName", "hashValue", "saltValue", "spinCount");
            SheetSections.Flag(protection, "content", contents, false);
            SheetSections.Flag(protection, "objects", objects, false);
        });
    }

    /// <summary>Takes the sheet's protection away; one with a password asks for it.</summary>
    /// <exception cref="PasswordException">The protection needs a password, or the password is wrong.</exception>
    public void Unprotect(string? password = null)
    {
        Load();
        if (Refusals.ProtectionOf(this) is not { } protection)
            return;
        Refusals.Unshared(Workbook);
        if (Passwords.Has(protection, ""))
            Passwords.Check(protection, password, "", "algorithmName", "hashValue", "saltValue", "spinCount");
        else
            Key?.Check(password);
        SheetSections.Change(this, "sheetProtection", p => p.RemoveAll());
    }

    /// <summary>
    /// The password of the sheet's protection as an OpenDocument file keeps it: of such a file it is the only thing known of the password, and a password that was just given is kept for one,
    /// since it cannot be made of what Excel's files say. It counts only while the sheet is protected.
    /// </summary>
    internal Ods.OdsKey? Key { get; set; }

    /// <summary>Whether the sheet is protected with a password.</summary>
    internal bool AsksPassword => Refusals.ProtectionOf(this) is { } protection && (Passwords.Has(protection, "") || Key != null);

    /// <summary>Gives the protection of a sheet read from an OpenDocument file its password: the short hash of Excel's where the file has that one, else what the file says.</summary>
    internal void Ask(Ods.OdsKey key, Lazy<Dictionary<string, int>> hashes)
    {
        if (key.Hash(hashes) is { } hash)
            SheetSections.Change(this, "sheetProtection", protection => protection.SetAttributeValue("password", hash.ToString("X4", System.Globalization.CultureInfo.InvariantCulture)));
        else
            Key = key;
    }
}

/// <summary>The passwords of protected sheets and workbooks: hashes that say whether a password is right.</summary>
static class Passwords
{
    const int Spins = 100000;

    /// <summary>Whether a protection has a password, in either of the ways files write one.</summary>
    public static bool Has(XElement protection, string prefix) =>
        protection.Attributes().Any(a => !a.IsNamespaceDeclaration && a.Value.Length > 0 && (a.Name.LocalName.Equals(prefix + "hashValue", StringComparison.OrdinalIgnoreCase) || a.Name.LocalName.Equals(prefix + "password", StringComparison.OrdinalIgnoreCase) && a.Value != "0000"));

    /// <summary>Writes a password's hash: SHA-512 over a salt and the password, then a hundred thousand times over the hash and a count.</summary>
    public static void Write(XElement protection, string password, string prefix, string algorithm, string hash, string salt, string spins)
    {
        var bytes = System.Security.Cryptography.RandomNumberGenerator.GetBytes(16);
        protection.SetAttributeValue(algorithm, "SHA-512");
        protection.SetAttributeValue(hash, Convert.ToBase64String(OfficeCrypto.PasswordHash("SHA-512", bytes, password, Spins)));
        protection.SetAttributeValue(salt, Convert.ToBase64String(bytes));
        protection.SetAttributeValue(spins, Spins);
    }

    /// <summary>Refuses a password that is not the protection's.</summary>
    public static void Check(XElement protection, string? password, string prefix, string algorithm, string hash, string salt, string spins)
    {
        if (!Has(protection, prefix))
            return;
        if (string.IsNullOrEmpty(password))
            throw new PasswordException("The protection needs a password.");
        if ((string?)protection.Attribute(hash) is { Length: > 0 } wanted)
        {
            // A file is not trusted: more rounds than Excel ever takes are none, and a salt that is damaged fits no password.
            var rounds = SheetSections.Number(protection, spins) ?? 0;
            var text = (string?)protection.Attribute(salt) ?? "";
            var bytes = new byte[text.Length];
            if (rounds is not (>= 0 and <= 10_000_000) || !Convert.TryFromBase64String(text, bytes, out var length))
                throw new PasswordException("The password is wrong.", wrongPassword: true);
            var made = OfficeCrypto.PasswordHash((string?)protection.Attribute(algorithm) ?? "SHA-512", bytes[..length], password, (int)rounds);
            if (Convert.ToBase64String(made) == wanted)
                return;
        }
        else if (Short(protection, prefix) is { } old && (old == Old(password) || old == Old(password, whole: true)))
            return;
        throw new PasswordException("The password is wrong.", wrongPassword: true);
    }

    /// <summary>The hash of sixteen bits a protection has; null for none.</summary>
    internal static int? Short(XElement protection, string prefix) =>
        int.TryParse((string?)protection.Attribute(prefix.Length == 0 ? "password" : prefix + "Password"), System.Globalization.NumberStyles.HexNumber, System.Globalization.CultureInfo.InvariantCulture, out var hash) ? hash : null;

    /// <summary>The hash of sixteen bits that Excel wrote before 2013 (and that .xls files have): of fifteen letters, or of the whole password, as LibreOffice takes it (measured).</summary>
    internal static int Old(string password, bool whole = false)
    {
        var hash = 0;
        var text = password.Length > 15 && !whole ? password[..15] : password;
        for (var i = text.Length - 1; i >= 0; i--)
        {
            hash ^= text[i] & 0xFF;
            hash = hash << 1 & 0x7FFF | hash >> 14 & 1;
        }
        return hash ^ text.Length ^ 0xCE4B;
    }
}
