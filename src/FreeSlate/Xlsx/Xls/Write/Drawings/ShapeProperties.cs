namespace FreeSlate.Xlsx.Xls;

/// <summary>
/// The properties of a shape as Office Art keeps them ([MS-ODRAW] 2.2.9): each a number of four bytes under a number of its
/// own, in rising order; texts, lists and what else is longer stand behind the table, which then says how long they are.
/// Marks of yes or no share one number for each group, in its lower half the marks and in its upper which of them count.
/// What Excel 2007 added stands in a table of its own, which older versions pass over.
/// </summary>
sealed class ShapeProperties
{
    /// <summary>The records of the two tables.</summary>
    const ushort Table = 0xF00B, LaterTable = 0xF122;

    /// <summary>The length that stands for points of two numbers of two bytes each.</summary>
    public const int Short = 0xFFF0;

    readonly record struct Property(uint Value, byte[]? Data, bool Picture);

    readonly SortedDictionary<int, Property> first = [], later = [];

    /// <summary>The numbers Excel writes into the table of later versions (counted in its files).</summary>
    static bool IsLater(int id) => id is 0x8C or 0x8D or 0x8E or 0x21C or 0x38D or 0x3A9;

    SortedDictionary<int, Property> TableOf(int id) => IsLater(id) ? later : first;

    /// <summary>A number: a length in EMU, a color, a part of a whole in 65,536ths, a choice.</summary>
    public ShapeProperties Set(int id, long value)
    {
        TableOf(id)[id] = new Property(unchecked((uint)value), null, false);
        return this;
    }

    /// <summary>The number of a property; null where it is not set.</summary>
    public int? this[int id] => TableOf(id).TryGetValue(id, out var property) ? (int)property.Value : null;

    public void Remove(int id) => TableOf(id).Remove(id);

    /// <summary>Marks of a group, given as the group's number holds them: which count, and which are set.</summary>
    /// <param name="recent">Whether the marks are some of those that stand in the table of later versions.</param>
    public ShapeProperties Marks(int group, uint marks, bool recent = false)
    {
        var table = recent ? later : first;
        var had = table.TryGetValue(group, out var before) ? before.Value : 0;
        // What is said anew replaces what was said of the same marks before.
        var used = marks & 0xFFFF0000;
        table[group] = new Property(had & ~(used >> 16) | marks, null, false);
        return this;
    }

    /// <summary>A picture of the workbook by its number in the store, from one.</summary>
    public ShapeProperties Picture(int id, int number)
    {
        first[id] = new Property((uint)number, null, true);
        return this;
    }

    /// <summary>A text, which ends with a zero.</summary>
    public ShapeProperties Text(int id, string text)
    {
        var output = new BiffWriter();
        return Data(id, output.Characters(text, true).U16(0).ToArray());
    }

    public ShapeProperties Data(int id, byte[] data)
    {
        TableOf(id)[id] = new Property((uint)data.Length, data, false);
        return this;
    }

    /// <summary>
    /// A list ([MS-ODRAW] 2.2.51 IMsoArray): how many elements it has, for how many there is room, how long each is, and the
    /// elements. Points of two numbers of two bytes each have the length FFF0; the property's own number then leaves out the
    /// six bytes before the elements, as Excel has it.
    /// </summary>
    public ShapeProperties List(int id, int count, int size, ReadOnlySpan<byte> elements)
    {
        var data = count == 0 ? [] : new BiffWriter().U16(count).U16(count).U16(size).Bytes(elements).ToArray();
        TableOf(id)[id] = new Property((uint)(size == Short ? elements.Length : data.Length), data, false);
        return this;
    }

    public bool Has(int id) => TableOf(id).ContainsKey(id);

    /// <summary>Writes the tables as the records of a shape's container.</summary>
    public void Write(BiffWriter output)
    {
        Write(output, Table, first);
        if (later.Count > 0)
            Write(output, LaterTable, later);
    }

    static void Write(BiffWriter output, ushort record, SortedDictionary<int, Property> table)
    {
        var length = table.Count * 6 + table.Values.Sum(p => p.Data?.Length ?? 0);
        output.U16(table.Count << 4 | 3).U16(record).I32(length);
        foreach (var (id, property) in table)
            output.U16(id | (property.Picture ? 0x4000 : 0) | (property.Data != null ? 0x8000 : 0)).U32(property.Value);
        foreach (var property in table.Values)
        {
            if (property.Data != null)
                output.Bytes(property.Data);
        }
    }
}
