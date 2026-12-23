using System.Buffers.Binary;
using System.Text;

namespace FreeSlate.Vba.Storage;

/// <summary>Reads the numbers, texts and pieces of a project's records one after the other; a record that leads out of its stream is damage.</summary>
sealed class VbaBytes(byte[] data, int start = 0)
{
    public int At { get; private set; } = start;

    public int Left => data.Length - At;

    public ushort Word() => BinaryPrimitives.ReadUInt16LittleEndian(Next(2));

    public uint Long() => BinaryPrimitives.ReadUInt32LittleEndian(Next(4));

    public Guid Guid() => new(Next(16));

    /// <summary>The next bytes, as many as a number of the file says.</summary>
    public ReadOnlySpan<byte> Next(uint count)
    {
        if (count > (uint)Left)
            throw new InvalidDataException("A record of the project leads out of its stream.");
        var next = data.AsSpan(At, (int)count);
        At += (int)count;
        return next;
    }

    /// <summary>Bytes behind a number that says how many they are.</summary>
    public ReadOnlySpan<byte> Counted() => Next(Long());

    /// <summary>All that is left.</summary>
    public ReadOnlySpan<byte> Rest() => Next((uint)Left);

    /// <summary>The bytes read since a place.</summary>
    public byte[] From(int start) => data[start..At];

    /// <summary>Goes on at the next place whose number is one of the multiples.</summary>
    public void Align(int multiple) => Next((uint)((multiple - At % multiple) % multiple));
}

/// <summary>Writes records of a project.</summary>
sealed class VbaRecords
{
    readonly MemoryStream output = new();

    public byte[] ToArray() => output.ToArray();

    public void Word(int value)
    {
        Span<byte> bytes = stackalloc byte[2];
        BinaryPrimitives.WriteUInt16LittleEndian(bytes, (ushort)value);
        output.Write(bytes);
    }

    public void Long(uint value)
    {
        Span<byte> bytes = stackalloc byte[4];
        BinaryPrimitives.WriteUInt32LittleEndian(bytes, value);
        output.Write(bytes);
    }

    public void Bytes(ReadOnlySpan<byte> bytes) => output.Write(bytes);

    /// <summary>Fills up with zeros to a multiple of so many bytes.</summary>
    public void Align(int multiple)
    {
        while (output.Length % multiple != 0)
            output.WriteByte(0);
    }

    /// <summary>Bytes behind the number that says how many they are.</summary>
    public void Counted(ReadOnlySpan<byte> bytes)
    {
        Long((uint)bytes.Length);
        output.Write(bytes);
    }

    public void Record(int id, ReadOnlySpan<byte> data)
    {
        Word(id);
        Counted(data);
    }

    public void Record(int id, uint value)
    {
        Word(id);
        Long(4);
        Long(value);
    }

    public void Short(int id, int value)
    {
        Word(id);
        Long(2);
        Word(value);
    }

    /// <summary>A text twice: by the project's code page and in Unicode, in a record of its own behind it.</summary>
    public void Text(int id, int wide, string text, Encoding encoding)
    {
        Record(id, encoding.GetBytes(text));
        Record(wide, Encoding.Unicode.GetBytes(text));
    }
}
