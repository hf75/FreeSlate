using System.Buffers.Binary;
using System.Text;
using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx.Xlsb;

/// <summary>
/// The header of records newer than the format (FRTHeader, [MS-XLSB] 2.5.61): the ranges, formulas and the
/// relationship such a record uses stand there, so that an older Excel moves them with the cells without knowing
/// the record.
/// </summary>
sealed partial class Exchange
{
    /// <summary>What the header of a record holds.</summary>
    public sealed class Newer
    {
        /// <summary>One area; null for none.</summary>
        public RangeRef? Area;

        /// <summary>Areas with blanks between them; null for none.</summary>
        public string? Areas;

        /// <summary>The first cell of the areas, which relative references count from.</summary>
        public CellRef First;

        public List<(byte[] Tokens, byte[] Extra)> Formulas = [];

        /// <summary>The identifier of a relationship; null for none.</summary>
        public string? Relationship;
    }

    /// <summary>A header that says nothing.</summary>
    public void Header() => Skip(4);

    /// <summary>Reads the header of a record.</summary>
    public Newer ReadHeader()
    {
        var flags = BinaryPrimitives.ReadUInt32LittleEndian(Take(4));
        var header = new Newer();
        if ((flags & 1) != 0)
        {
            var count = Counted(20);
            for (var i = 0; i < count; i++)
            {
                Take(4);
                var area = Area(Take(16));
                header.Area ??= area;
            }
        }
        if ((flags & 2) != 0)
        {
            var count = Counted(8);
            for (var i = 0; i < count; i++)
            {
                Take(4);
                var (text, first) = ReadAreas();
                if (header.Areas != null)
                    continue;
                (header.Areas, header.First) = (text, first);
            }
        }
        if ((flags & 4) != 0)
        {
            var count = Counted(12);
            for (var i = 0; i < count; i++)
            {
                Take(4);
                var tokens = BinaryPrimitives.ReadUInt32LittleEndian(Take(4));
                var extra = BinaryPrimitives.ReadUInt32LittleEndian(Take(4));
                if (tokens > (uint)Left || extra > (uint)Left - tokens)
                    throw new InvalidDataException("A record is cut short.");
                header.Formulas.Add((Take((int)tokens).ToArray(), Take((int)extra).ToArray()));
            }
        }
        if ((flags & 8) != 0)
        {
            var count = BinaryPrimitives.ReadUInt16LittleEndian(Take(2));
            header.Relationship = Encoding.Unicode.GetString(Take(count * 2));
        }
        return header;
    }

    /// <summary>A count of items that each take at least the given bytes of the record.</summary>
    int Counted(int size)
    {
        var count = BinaryPrimitives.ReadUInt32LittleEndian(Take(4));
        if (count > (uint)Left / (uint)size)
            throw new InvalidDataException("A record is cut short.");
        return (int)count;
    }

    /// <summary>Writes the header of a record.</summary>
    /// <param name="area">One area; null for none.</param>
    /// <param name="areas">Areas; null for none.</param>
    /// <param name="formulas">Formulas, the place each is written for, and the cell its relative references count from.</param>
    /// <param name="relationship">The identifier of a relationship; null for none.</param>
    public void PutHeader(RangeRef? area = null, List<RangeRef>? areas = null, List<(string Text, TokenPlace Place)>? formulas = null, CellRef origin = default, string? relationship = null)
    {
        var writer = records!;
        writer.I32((area != null ? 1 : 0) | (areas != null ? 2 : 0) | (formulas is { Count: > 0 } ? 4 : 0) | (relationship != null ? 8 : 0));
        // The second flag of each says that it moves with the cells.
        if (area is { } one)
        {
            writer.I32(1).I32(2);
            Put(writer, one);
        }
        if (areas != null)
        {
            writer.I32(1).I32(2);
            Put(writer, areas);
        }
        if (formulas is { Count: > 0 })
        {
            writer.I32(formulas.Count);
            foreach (var (text, place) in formulas)
            {
                Context.Encode(text, place, origin.Row, origin.Column);
                writer.I32(2).I32(Context.Tokens!.Tokens.Length).I32(Context.Tokens.Extra.Length).Bytes(Context.Tokens.Tokens).Bytes(Context.Tokens.Extra);
            }
        }
        if (relationship != null)
        {
            writer.U16(relationship.Length);
            writer.Bytes(Encoding.Unicode.GetBytes(relationship));
        }
    }
}
