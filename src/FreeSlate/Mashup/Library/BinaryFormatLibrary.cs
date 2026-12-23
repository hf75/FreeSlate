using System.Buffers.Binary;

namespace FreeSlate.Mashup;

/// <summary>
/// The formats that read values out of bytes (<c>BinaryFormat</c>). Each is a function of bytes; many are made of others,
/// which then read one behind the other.
/// </summary>
static class BinaryFormatLibrary
{
    public static void Add(LibraryBuilder to)
    {
        to.Choices("ByteOrder", "LittleEndian", "BigEndian");
        to.Choices("BinaryOccurrence", "Optional", "Required", "Repeating");
        Numbers(to);
        to.Value("BinaryFormat.Null", new BinaryFormat(_ => MNull.Value));

        to.Function("BinaryFormat.ByteOrder", "(binaryFormat as function, byteOrder as number) as function", c =>
        {
            var (format, little) = (Format(c[0]), c.Whole(1) switch
            {
                0 => true,
                1 => false,
                _ => throw MException.Expression("The number stands for nothing here: ByteOrder.LittleEndian and ByteOrder.BigEndian do.", c[1]),
            });
            return new BinaryFormat(from =>
            {
                var before = from.LittleEndian;
                from.LittleEndian = little;
                var value = format.Read(from);
                from.LittleEndian = before;
                return value;
            });
        });
        to.Function("BinaryFormat.Binary", "(optional length as any) as function", c =>
        {
            var length = LengthOf(c[0]);
            return new BinaryFormat(from => new MBinary(from.Take(length(from)).ToArray()));
        });
        to.Function("BinaryFormat.Text", "(length as any, optional encoding as nullable number) as function", c =>
        {
            var (length, code) = (c.Has(0) ? LengthOf(c[0]) : throw MException.NotOfType(c[0], MType.Number), c.Has(1) ? TextCode.Of(c, 1) : null);
            return new BinaryFormat(from => MText.Of(from.Take(length(from)) is var bytes && code == null ? TextCode.Text(bytes) : TextCode.Text(bytes, code)));
        });
        to.Function("BinaryFormat.Length", "(binaryFormat as function, length as any) as function", c =>
        {
            var (format, length) = (Format(c[0]), LengthOf(c[1]));
            return new BinaryFormat(from =>
            {
                // The format may read no further; what it leaves is not passed over (measured).
                var (count, all) = (length(from), from.End);
                from.End = count <= from.Left ? from.At + (int)count : all;
                var value = format.Read(from);
                from.End = all;
                return value;
            });
        });
        to.Function("BinaryFormat.List", "(binaryFormat as function, optional countOrCondition as any) as function", c =>
        {
            var format = Format(c[0]);
            if (c.Has(1) && c[1] is not (MNumber or MFunction))
                throw MException.Expression("A number of items, a format that reads it or a condition is asked for.", c[1]);
            var condition = c[1] is MFunction function and not BinaryFormat ? function : null;
            var count = condition == null && c.Has(1) ? LengthOf(c[1]) : null;
            var cancel = c.Engine.Cancellation;
            // Alone the list is read as somebody goes through it, and may have no end; in another format it has to end
            // before the next part can be read.
            return new BinaryFormat(from => MList.Of([.. Items(from, true)]), from => MList.Stream(() => Items(from.Again(), false)));

            IEnumerable<MReference> Items(ByteReader from, bool ends)
            {
                var empty = 0;
                for (var left = count?.Invoke(from) ?? long.MaxValue; left > 0; left--)
                {
                    cancel.ThrowIfCancellationRequested();
                    var before = from.At;
                    // Without a number or a condition the list ends with the bytes; items that take none go on (measured).
                    var item = count != null || condition != null || from.Left > 0 ? format.Read(from) : More(from);
                    if (item == null)
                        break;
                    if (ends && from.At == before && ++empty > MostEmpty)
                        throw MException.Format("The list has too many items that take no bytes.");
                    yield return item;
                    if (condition != null && !ListLibrary.Holds(condition, item))
                        break;
                }
            }

            MValue? More(ByteReader from)
            {
                try
                {
                    return format.Read(from);
                }
                catch (MException)
                {
                    return null;
                }
            }
        });
        to.Function("BinaryFormat.Record", "(record as record) as function", c =>
        {
            var record = c.Record(0);
            return new BinaryFormat(from =>
            {
                var values = new MReference[record.Count];
                for (var i = 0; i < values.Length; i++)
                    values[i] = record[i].Value is BinaryFormat format ? format.Read(from) : record[i];
                return new MRecord(record.Names, values);
            });
        });
        to.Function("BinaryFormat.Choice", "(binaryFormat as function, chooseFunction as function, optional type as nullable type, optional combineFunction as nullable function) as function", c =>
        {
            var (format, choose, combine) = (Format(c[0]), c.Callback(1), c[3] as MFunction);
            return new BinaryFormat(from =>
            {
                var first = format.Read(from);
                var second = Format(choose.Invoke(first)).Read(from);
                return combine == null ? second : combine.Invoke(first, second);
            });
        });
        to.Function("BinaryFormat.Transform", "(binaryFormat as function, function as function) as function", c =>
        {
            var (format, function) = (Format(c[0]), c.Callback(1));
            return new BinaryFormat(from => function.Invoke(format.Read(from)));
        });
        to.Function("BinaryFormat.Group", "(binaryFormat as function, group as list, optional extra as nullable function, optional lastKey as any) as function", Group);
    }

    /// <summary>How many items without bytes a list may have in another format: nothing else would end one that has no count.</summary>
    const int MostEmpty = 1_000_000;

    static BinaryFormat Format(MValue value) => value as BinaryFormat ?? throw MException.Expression("The function is none that reads a value out of bytes.", value);

    /// <summary>How many bytes or items there are: a number, one that is read first, or all that is left.</summary>
    static Func<ByteReader, long> LengthOf(MValue length) => length switch
    {
        MNull => from => from.Left,
        MNumber => Call.Whole(length) is var fixedLength && fixedLength >= 0 ? _ => fixedLength : throw MException.Expression("The number must not be negative.", length),
        BinaryFormat format => from => format.Read(from) is MNumber number && number.TryWhole(out var read) && read >= 0 ? read : throw MException.Format("A length is a whole number that is not negative."),
        _ => throw MException.NotOfType(length, MType.Number),
    };

    static void Numbers(LibraryBuilder to)
    {
        Number("Byte", 1, (bytes, _) => MNumber.Of(bytes[0]));
        Number("SignedInteger16", 2, (bytes, little) => MNumber.Of(little ? BinaryPrimitives.ReadInt16LittleEndian(bytes) : BinaryPrimitives.ReadInt16BigEndian(bytes)));
        Number("UnsignedInteger16", 2, (bytes, little) => MNumber.Of(little ? BinaryPrimitives.ReadUInt16LittleEndian(bytes) : BinaryPrimitives.ReadUInt16BigEndian(bytes)));
        Number("SignedInteger32", 4, (bytes, little) => MNumber.Of(little ? BinaryPrimitives.ReadInt32LittleEndian(bytes) : BinaryPrimitives.ReadInt32BigEndian(bytes)));
        Number("UnsignedInteger32", 4, (bytes, little) => MNumber.Of((long)(little ? BinaryPrimitives.ReadUInt32LittleEndian(bytes) : BinaryPrimitives.ReadUInt32BigEndian(bytes))));
        Number("SignedInteger64", 8, (bytes, little) => MNumber.Of(little ? BinaryPrimitives.ReadInt64LittleEndian(bytes) : BinaryPrimitives.ReadInt64BigEndian(bytes)));
        Number("UnsignedInteger64", 8, (bytes, little) => Unsigned(little ? BinaryPrimitives.ReadUInt64LittleEndian(bytes) : BinaryPrimitives.ReadUInt64BigEndian(bytes)));
        Number("Single", 4, (bytes, little) => MNumber.Of((double)(little ? BinaryPrimitives.ReadSingleLittleEndian(bytes) : BinaryPrimitives.ReadSingleBigEndian(bytes))));
        Number("Double", 8, (bytes, little) => MNumber.Of(little ? BinaryPrimitives.ReadDoubleLittleEndian(bytes) : BinaryPrimitives.ReadDoubleBigEndian(bytes)));
        // Four numbers of 32 bits: the digits from the lowest on, then sign and point. The lowest byte comes first in
        // each, whatever order is asked for (measured: with 1 as the last byte but one the point is one place in).
        Number("Decimal", 16, (bytes, _) =>
        {
            Span<int> parts = stackalloc int[4];
            for (var i = 0; i < 4; i++)
                parts[i] = BinaryPrimitives.ReadInt32LittleEndian(bytes[(i * 4)..]);
            return (parts[3] & 0x7F00FFFF) == 0 && (parts[3] >> 16 & 0xFF) <= 28 ? MNumber.Of(new decimal(parts)) : throw MException.Format("The bytes are no decimal number.");
        });
        to.Value("BinaryFormat.7BitEncodedUnsignedInteger", new BinaryFormat(from => Unsigned(Encoded(from))));
        // The sign is the lowest bit: 0, -1, 1, -2.
        to.Value("BinaryFormat.7BitEncodedSignedInteger", new BinaryFormat(from => Encoded(from) is var bits && (bits & 1) == 0 ? MNumber.Of((long)(bits >> 1)) : MNumber.Of(~(long)(bits >> 1))));

        void Number(string name, int size, ReadNumber read) => to.Value("BinaryFormat." + name, new BinaryFormat(from => read(from.Take(size), from.LittleEndian)));
    }

    delegate MNumber ReadNumber(ReadOnlySpan<byte> bytes, bool littleEndian);

    static MNumber Unsigned(ulong value) => value <= long.MaxValue ? MNumber.Of((long)value) : MNumber.Of((decimal)value);

    /// <summary>A number in groups of seven bits, the lowest first; the highest bit of a byte says that more follow.</summary>
    static ulong Encoded(ByteReader from)
    {
        var value = 0UL;
        for (var shift = 0; ; shift += 7)
        {
            var next = from.Take(1)[0];
            if (shift > 63 || shift == 63 && (next & 0x7F) > 1)
                throw MException.Format("The number has more than 64 bits.");
            value |= (ulong)(next & 0x7F) << shift;
            if (next < 0x80)
                return value;
        }
    }

    /// <summary>One item of a group: the key it stands behind, how it is read and how often it may be there.</summary>
    sealed record GroupItem(MValue Key, BinaryFormat Format, int Occurrence, MReference? Default, MFunction? Transform);

    static BinaryFormat Group(Call call)
    {
        var (keys, extra, last, cancel) = (Format(call[0]), call[2] as MFunction, call[3], call.Engine.Cancellation);
        GroupItem[] items = [.. call.List(1).Values.Select(value =>
        {
            var parts = (value as MList ?? throw MException.NotOfType(value, MType.List)).ToArray();
            if (parts.Length is < 3 or > 5)
                throw MException.Expression("An item of a group is a list of a key, a format and how often it may be there, then what stands for it where it is not there and a function.", value);
            var occurrence = Call.Whole(parts[2].Value);
            if (occurrence is < 0 or > 2)
                throw MException.Expression("The number stands for nothing here: BinaryOccurrence.Optional, BinaryOccurrence.Required and BinaryOccurrence.Repeating do.", parts[2].Value);
            return new GroupItem(parts[0].Value, Format(parts[1].Value), occurrence, parts.Length > 3 && !parts[3].Value.IsNull ? parts[3] : null, parts.Length > 4 ? parts[4].Value as MFunction : null);
        })];
        var places = new Dictionary<MValue, int>(ValueEquality.Default);
        for (var i = 0; i < items.Length; i++)
        {
            if (!places.TryAdd(items[i].Key, i))
                throw MException.Expression("A key comes twice in the group.", call.List(1).At(i)!.Value);
        }
        return new BinaryFormat(from =>
        {
            var found = new List<MReference>?[items.Length];
            while (from.Left > 0)
            {
                cancel.ThrowIfCancellationRequested();
                var key = keys.Read(from);
                // A second item of a key that may be there once is like one of a key nobody expects.
                if (places.TryGetValue(key, out var place) && (found[place] == null || items[place].Occurrence == 2))
                    (found[place] ??= []).Add(items[place].Format.Read(from));
                else if (!last.IsNull && MOperators.Equal(key, last))
                    break;
                else if (extra != null)
                    Format(extra.Invoke(key)).Read(from);
                else
                    throw MException.Format("The group has a key nobody expects.", key);
            }
            return MList.Of([.. items.Select((item, i) => found[i] is { } values
                ? item.Occurrence == 2 ? Transformed(item, MList.Of([.. values])) : Transformed(item, values[0].Value)
                : item.Default ?? (item.Occurrence switch
                {
                    0 => MNull.Value,
                    1 => throw MException.Format("An item of the group is missing.", item.Key),
                    _ => (MReference)MList.Empty,
                }))]);
        });

        static MReference Transformed(GroupItem item, MValue value) => item.Transform is { } transform ? transform.Invoke(value) : value;
    }
}

/// <summary>Bytes as formats read them: where the next one is, where they end, and which byte of a number comes first.</summary>
sealed class ByteReader(byte[] bytes)
{
    public int At { get; set; }

    public int End { get; set; } = bytes.Length;

    public int Left => End - At;

    /// <summary>Whether the lowest byte of a number comes first; without a word about it the highest does.</summary>
    public bool LittleEndian { get; set; }

    /// <summary>The same bytes from where this one stands now.</summary>
    public ByteReader Again() => new(bytes) { At = At, End = End, LittleEndian = LittleEndian };

    /// <summary>The next bytes; an error where there are fewer.</summary>
    public ReadOnlySpan<byte> Take(long count)
    {
        if (count > Left)
            throw MException.Format("The bytes end too early.");
        At += (int)count;
        return bytes.AsSpan(At - (int)count, (int)count);
    }
}

/// <summary>A format: a function that reads a value out of bytes. Other formats let it read where they stand.</summary>
/// <param name="read">Reads the value where a reader stands and leaves it behind the value.</param>
/// <param name="readAlone">Reads it where nothing comes after it; null for the same way.</param>
sealed class BinaryFormat(Func<ByteReader, MValue> read, Func<ByteReader, MValue>? readAlone = null) : MFunction
{
    static readonly MFunctionType Reading = LibraryBuilder.Signature("(binary as binary) as any");

    public override MFunctionType Signature => Reading;

    internal override object Identity => read;

    public override MValue Invoke(params MValue[] arguments) => (readAlone ?? Read)(new ByteReader(((MBinary)Checked(arguments)[0]).Bytes));

    /// <summary>Formats may hold themselves, by way of a choice: so they need room as functions do that call themselves.</summary>
    public MValue Read(ByteReader from) => DeepStack.IsLow ? DeepStack.Go(() => read(from), MException.TooDeep) : read(from);
}
