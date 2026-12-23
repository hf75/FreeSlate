using System.Buffers.Binary;
using System.Globalization;
using System.Text;

namespace FreeSlate.Xlsx.Xls;

/// <summary>
/// Who may change a protected range without its password: an .xlsx writes the security descriptor of Windows as text
/// ("O:WDG:WDD:(A;;CC;;;S-1-5-21-…)", [MS-DTYP] 2.5.1), an .xls its bytes ([MS-DTYP] 2.4.6). What a descriptor of a range
/// has: an owner, a group and a list of who is allowed or denied.
/// </summary>
static class SecurityText
{
    /// <summary>The names the text has for well-known accounts, with the authority and the numbers of each.</summary>
    static readonly (string Name, string Number)[] Accounts =
    [
        ("WD", "S-1-1-0"), ("CO", "S-1-3-0"), ("CG", "S-1-3-1"), ("NU", "S-1-5-2"), ("IU", "S-1-5-4"), ("SU", "S-1-5-6"), ("AN", "S-1-5-7"), ("ED", "S-1-5-9"),
        ("PS", "S-1-5-10"), ("AU", "S-1-5-11"), ("RC", "S-1-5-12"), ("SY", "S-1-5-18"), ("LS", "S-1-5-19"), ("NS", "S-1-5-20"), ("BA", "S-1-5-32-544"), ("BU", "S-1-5-32-545"),
        ("BG", "S-1-5-32-546"), ("PU", "S-1-5-32-547"), ("AO", "S-1-5-32-548"), ("SO", "S-1-5-32-549"), ("PO", "S-1-5-32-550"), ("BO", "S-1-5-32-551"), ("RE", "S-1-5-32-552"),
        ("RU", "S-1-5-32-554"), ("RD", "S-1-5-32-555"), ("NO", "S-1-5-32-556"),
    ];

    /// <summary>The names of rights, one bit for each.</summary>
    static readonly (string Name, uint Bit)[] Rights =
    [
        ("CC", 0x1), ("DC", 0x2), ("LC", 0x4), ("SW", 0x8), ("RP", 0x10), ("WP", 0x20), ("DT", 0x40), ("LO", 0x80), ("CR", 0x100),
        ("SD", 0x10000), ("RC", 0x20000), ("WD", 0x40000), ("WO", 0x80000), ("GA", 0x10000000), ("GX", 0x20000000), ("GW", 0x40000000), ("GR", 0x80000000),
    ];

    /// <summary>The bytes of a descriptor from its text; null where the text says what is not known here.</summary>
    public static byte[]? Read(string text)
    {
        if (text.Length > 65_000)
            return null;
        byte[]? owner = null, group = null, list = null;
        for (var at = 0; at + 1 < text.Length;)
        {
            var kind = text[at];
            if (text[at + 1] != ':')
                return null;
            at += 2;
            switch (kind)
            {
                case 'O' or 'G':
                    {
                        // An account ends where the next part's letter and colon stand.
                        var end = at;
                        while (end < text.Length && !(end + 1 < text.Length && text[end + 1] == ':'))
                            end++;
                        if (Account(text[at..end]) is not { } account)
                            return null;
                        if (kind == 'O')
                            owner = account;
                        else
                            group = account;
                        at = end;
                        break;
                    }
                case 'D':
                    {
                        // Whether the list is handed down says nothing for a range of cells.
                        while (at < text.Length && text[at] is >= 'A' and <= 'Z')
                            at++;
                        var entries = new List<byte[]>();
                        while (at < text.Length && text[at] == '(')
                        {
                            var end = text.IndexOf(')', at);
                            if (end < 0 || entries.Count >= 1000 || Entry(text[(at + 1)..end]) is not { } entry)
                                return null;
                            entries.Add(entry);
                            at = end + 1;
                        }
                        list = new byte[8 + entries.Sum(e => e.Length)];
                        if (list.Length > 0xFFFF)
                            return null;
                        list[0] = 2;
                        BinaryPrimitives.WriteUInt16LittleEndian(list.AsSpan(2), (ushort)list.Length);
                        BinaryPrimitives.WriteUInt16LittleEndian(list.AsSpan(4), (ushort)entries.Count);
                        var place = 8;
                        foreach (var entry in entries)
                        {
                            entry.CopyTo(list, place);
                            place += entry.Length;
                        }
                        break;
                    }
                default:
                    return null;
            }
        }
        // The head names the places of the list, the owner and the group, which follow in this order.
        const int Head = 20;
        var ownerAt = Head + (list?.Length ?? 0);
        var groupAt = ownerAt + (owner?.Length ?? 0);
        var bytes = new byte[groupAt + (group?.Length ?? 0)];
        bytes[0] = 1;
        BinaryPrimitives.WriteUInt16LittleEndian(bytes.AsSpan(2), (ushort)(0x8000 | (list != null ? 4 : 0)));
        BinaryPrimitives.WriteInt32LittleEndian(bytes.AsSpan(4), owner == null ? 0 : ownerAt);
        BinaryPrimitives.WriteInt32LittleEndian(bytes.AsSpan(8), group == null ? 0 : groupAt);
        BinaryPrimitives.WriteInt32LittleEndian(bytes.AsSpan(16), list == null ? 0 : Head);
        list?.CopyTo(bytes, Head);
        owner?.CopyTo(bytes, ownerAt);
        group?.CopyTo(bytes, groupAt);
        return bytes.Length > Head ? bytes : null;
    }

    /// <summary>One line of the list: allowed or denied; flags; rights; two kinds of objects; the account.</summary>
    static byte[]? Entry(string text)
    {
        var parts = text.Split(';');
        if (parts.Length != 6 || parts[0] is not ("A" or "D") || parts[1].Length > 0 || parts[3].Length > 0 || parts[4].Length > 0 || Account(parts[5]) is not { } account)
            return null;
        uint rights = 0;
        if (parts[2].StartsWith("0x", StringComparison.OrdinalIgnoreCase))
        {
            if (!uint.TryParse(parts[2].AsSpan(2), NumberStyles.HexNumber, CultureInfo.InvariantCulture, out rights))
                return null;
        }
        else
        {
            for (var i = 0; i < parts[2].Length; i += 2)
            {
                var name = i + 1 < parts[2].Length ? parts[2].Substring(i, 2) : "";
                var right = Array.Find(Rights, r => r.Name == name);
                if (right.Name == null)
                    return null;
                rights |= right.Bit;
            }
        }
        var entry = new byte[8 + account.Length];
        entry[0] = (byte)(parts[0] == "A" ? 0 : 1);
        BinaryPrimitives.WriteUInt16LittleEndian(entry.AsSpan(2), (ushort)entry.Length);
        BinaryPrimitives.WriteUInt32LittleEndian(entry.AsSpan(4), rights);
        account.CopyTo(entry, 8);
        return entry;
    }

    /// <summary>An account's number (S-1-authority-numbers…) as bytes: the version, how many numbers, the authority in six bytes from the highest on, the numbers.</summary>
    static byte[]? Account(string text)
    {
        if (Array.Find(Accounts, a => a.Name == text) is { Name: not null } known)
            text = known.Number;
        var parts = text.Split('-');
        if (parts.Length is < 3 or > 18 || parts[0] != "S" || parts[1] != "1" || !ulong.TryParse(parts[2], NumberStyles.None, CultureInfo.InvariantCulture, out var authority) || authority >> 48 != 0)
            return null;
        var bytes = new byte[8 + 4 * (parts.Length - 3)];
        bytes[0] = 1;
        bytes[1] = (byte)(parts.Length - 3);
        for (var i = 0; i < 6; i++)
            bytes[2 + i] = (byte)(authority >> 8 * (5 - i));
        for (var i = 3; i < parts.Length; i++)
        {
            if (!uint.TryParse(parts[i], NumberStyles.None, CultureInfo.InvariantCulture, out var number))
                return null;
            BinaryPrimitives.WriteUInt32LittleEndian(bytes.AsSpan(8 + 4 * (i - 3)), number);
        }
        return bytes;
    }

    /// <summary>The text of a descriptor from its bytes; null where they are damaged or say what is not known here.</summary>
    public static string? Write(ReadOnlySpan<byte> bytes)
    {
        if (bytes.Length < 20 || bytes[0] != 1)
            return null;
        var control = BinaryPrimitives.ReadUInt16LittleEndian(bytes[2..]);
        var text = new StringBuilder();
        foreach (var (name, place) in new[] { ('O', 4), ('G', 8) })
        {
            var at = BinaryPrimitives.ReadUInt32LittleEndian(bytes[place..]);
            if (at == 0)
                continue;
            if (at >= bytes.Length || Name(bytes[(int)at..], out _) is not { } account)
                return null;
            text.Append(name).Append(':').Append(account);
        }
        if ((control & 4) == 0)
            return text.Length > 0 ? text.ToString() : null;
        var start = BinaryPrimitives.ReadUInt32LittleEndian(bytes[16..]);
        text.Append("D:");
        if (start == 0)
            return text.ToString();
        if (start > bytes.Length - 8)
            return null;
        var list = bytes[(int)start..];
        var count = BinaryPrimitives.ReadUInt16LittleEndian(list[4..]);
        list = list[8..];
        for (var i = 0; i < count; i++)
        {
            if (list.Length < 8 || list[0] > 1)
                return null;
            var size = BinaryPrimitives.ReadUInt16LittleEndian(list[2..]);
            if (size < 16 || size > list.Length || Name(list[8..size], out _) is not { } account)
                return null;
            var rights = BinaryPrimitives.ReadUInt32LittleEndian(list[4..]);
            text.Append('(').Append(list[0] == 0 ? 'A' : 'D').Append(";;");
            var left = rights;
            var names = new StringBuilder();
            foreach (var (name, bit) in Rights)
            {
                if ((left & bit) != 0)
                    names.Append(name);
                left &= ~bit;
            }
            text.Append(left == 0 ? names.ToString() : "0x" + rights.ToString("x", CultureInfo.InvariantCulture)).Append(";;;").Append(account).Append(')');
            list = list[size..];
        }
        return text.ToString();
    }

    static string? Name(ReadOnlySpan<byte> bytes, out int size)
    {
        size = 0;
        if (bytes.Length < 8 || bytes[0] != 1 || bytes[1] > 15 || bytes.Length < 8 + 4 * bytes[1])
            return null;
        ulong authority = 0;
        for (var i = 0; i < 6; i++)
            authority = authority << 8 | bytes[2 + i];
        var text = new StringBuilder("S-1-").Append(authority.ToString(CultureInfo.InvariantCulture));
        for (var i = 0; i < bytes[1]; i++)
            text.Append('-').Append(BinaryPrimitives.ReadUInt32LittleEndian(bytes[(8 + 4 * i)..]).ToString(CultureInfo.InvariantCulture));
        size = 8 + 4 * bytes[1];
        var number = text.ToString();
        return Array.Find(Accounts, a => a.Number == number).Name ?? number;
    }
}
