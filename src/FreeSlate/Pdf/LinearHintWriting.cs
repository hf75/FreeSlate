using System.Buffers.Binary;
using System.Numerics;

namespace FreeSlate.Pdf;

sealed partial class PdfFile
{
    sealed partial class LinearExport
    {
        // F.4. Store one field for each entry, then the next field for all
        // entries. Every column ends on an octet boundary. A constant column
        // can be represented entirely by its minimum in the header.
        sealed class HintFields : MemoryStream
        {
            public void Header(int value,int width=4)
            {
                Span<byte> bytes = stackalloc byte[4];
                BinaryPrimitives.WriteUInt32BigEndian(bytes,checked((uint)value));
                Write(bytes[(4-width)..]);
            }

            public void Column(IEnumerable<int> entries,int bits,int minimum=0)
            {
                if (bits == 0) return;
                int used = 0;
                ulong accumulator = 0;
                foreach (int value in entries)
                {
                    uint n = checked((uint)(value-minimum));
                    if ((n >> bits) != 0) throw new InvalidDataException("Linearized PDF column overflow.");
                    accumulator = (accumulator << bits) | n;
                    used += bits;
                    while (used >= 8)
                    {
                        used -= 8;
                        WriteByte((byte)(accumulator >> used));
                    }
                }
                if (used != 0) WriteByte((byte)(accumulator << (8-used)));
            }
        }

        static int Bits(int value) => 32-BitOperations.LeadingZeroCount((uint)value);

        Dict Hints(int[] offsets,int[] lengths)
        {
            using var fields = new HintFields();
            int Range(int id,int count) => offsets[id+count-1]+lengths[id+count-1]-offsets[id];
            int[] counts = pages.Select(p=>p.Objects.Count).ToArray();
            int[] sizes = pages.Select(p=>Range(numbers[p.Id],p.Objects.Count)).ToArray();
            int[] starts = pages.Select(p=>offsets[numbers[p.Contents]]-offsets[numbers[p.Id]]).ToArray();
            int[] contents = pages.Select(p=>offsets[numbers[p.LastContents]]+
                lengths[numbers[p.LastContents]]-offsets[numbers[p.Contents]]).ToArray();
            int wc = Bits(counts.Max()-counts.Min()), wl = Bits(sizes.Max()-sizes.Min());
            int wo = Bits(starts.Max()-starts.Min()), wt = Bits(contents.Max()-contents.Min());
            int ws = Bits(pages.Max(p=>p.Shares.Count)), wi = Bits(groups.Count-1);

            fields.Header(counts.Min());
            fields.Header(offsets[numbers[pages[0].Id]]);
            fields.Header(wc,2);
            fields.Header(sizes.Min());
            fields.Header(wl,2);
            fields.Header(starts.Min());
            fields.Header(wo,2);
            fields.Header(contents.Min());
            fields.Header(wt,2);
            fields.Header(ws,2);
            fields.Header(wi,2);
            // Table F.4 approximates first use in the decoded program.
            // The denominator applies to every page, including small pages
            // sharing a resource with a segmented program.
            int bits=Math.Max(Bits(fractionScale-1),1);
            fields.Header(bits,2);
            fields.Header(fractionScale,2);
            fields.Column(counts,wc,counts.Min());
            fields.Column(sizes,wl,sizes.Min());
            fields.Column(pages.Select(p=>p.Shares.Count),ws);
            fields.Column(pages.SelectMany(p=>p.Shares),wi);
            fields.Column(pages.SelectMany(p=>p.Numerators),bits);
            fields.Column(starts,wo,starts.Min());
            fields.Column(contents,wt,contents.Min());

            var hintStream = new Dict { ["S"] = checked((int)fields.Length) };
            int firstShared = shared.Count == 0 ? 0 : numbers[shared[0]];
            int[] groupSizes = groups.Select(g=>Range(g.Id,g.Count)).ToArray();
            int wObjects = Bits(groups.Max(g=>g.Count)-1);
            int wBytes = Bits(groupSizes.Max()-groupSizes.Min());
            fields.Header(firstShared);
            fields.Header(offsets[firstShared]);
            fields.Header(firstGroups);
            fields.Header(groups.Count);
            fields.Header(wObjects,2);
            fields.Header(groupSizes.Min());
            fields.Header(wBytes,2);
            fields.Column(groupSizes,wBytes,groupSizes.Min());
            fields.Column(Enumerable.Repeat(0,groups.Count),1); // No group signatures.
            fields.Column(groups.Select(g=>g.Count),wObjects,1);

            if (source.Version == "1.7")
            {
                hintStream["I"] = checked((int)fields.Length);
                fields.Header(metadata);
                fields.Header(offsets[metadata]);
                fields.Header(1);
                fields.Header(lengths[metadata]);
            }
            hintStream.Stream = fields.ToArray();
            return hintStream;
        }
    }
}
