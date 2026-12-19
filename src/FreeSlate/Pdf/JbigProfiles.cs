namespace FreeSlate.Pdf;

internal static partial class Jbig2
{
    // T.88 7.4.12 and Annex F. A page may add constraints after some of
    // its data has been read. Accumulate uses, then check every declared
    // profile against the complete page, including its global dictionaries.
    sealed class ProfileCheck(PdfDiagnostics report)
    {
        readonly HashSet<int> global = [], local = [];
        bool unknownReported, huffman, numericArithmetic, mmr, arithmetic, full, refined, largeRefinement;
        bool skip, intermediate, text, other, mixed, nonGeneric, ordinary, extended, far;
        int stripeEnd = -1, stripes;

        public void Profiles(Input data, int count, bool shared)
        {
            if (count > 65536) throw new NotSupportedException("JBIG2 profile count limit.");
            var names = shared ? global : local;
            for (int i = 0; i < count; i++) names.Add(data.Int());
            if (!shared && !names.IsSupersetOf(global))
                report.Add("7.4.7", "jbig2.profileSet", "Page profiles must include every global profile.");
        }

        public void EndStripe(int row)
        {
            stripes++;
            stripeEnd = row;
            text = other = false;
        }

        public void Observe(int kind, Input bytes, int tables)
        {
            void Flags() => report.Add("7.4.7", "jbig2.flags", "Invalid coding flags in a JBIG2 segment.");
            void TableCount(int expected)
            {
                if (tables != expected)
                    report.Add("7.4.7", "jbig2.tables", "The number of JBIG2 table references disagrees with the selectors.");
            }
            void Numbers(bool coded)
            {
                huffman |= coded;
                numericArithmetic |= !coded;
            }
            void Direct(bool fax, int template, bool expanded = false)
            {
                mmr |= fax;
                arithmetic |= !fax;
                full |= !fax && template == 0;
                extended |= expanded;
                ordinary |= !expanded;
            }
            void Refine(int template)
            {
                refined = true;
                largeRefinement |= template == 0;
                if (template == 0)
                {
                    At(1);
                    bytes.Word(); // RA2 may address any signed offset in the reference.
                }
            }
            void At(int count)
            {
                for (int i = 0; i < count; i++)
                {
                    int x = bytes.Signed(), y = bytes.Signed();
                    if (y > 0 || y == 0 && x >= 0)
                        report.Add("7.4.7", "jbig2.adaptive", "An adaptive pixel must precede the current pixel.");
                    far |= y < -31;
                }
            }

            intermediate |= kind is 4 or 20 or 36 or 40;
            nonGeneric |= kind is 0 or 4 or 6 or 7 or 16 or 20 or 22 or 23 or 40 or 42 or 43;
            switch (kind)
            {
                case 0:
                    int s = bytes.Word();
                    bool coded = (s & 1) != 0, aggregate = (s & 2) != 0;
                    int template = s >> 10 & 3;
                    Numbers(coded);
                    if ((s & 0xe000) != 0 || !coded && (s & 0xfc) != 0 || coded && template != 0 ||
                        coded && !aggregate && (s & 0x300) != 0 || !aggregate && (s & 0x1080) != 0 ||
                        (s & 12) == 8 || (s & 48) == 32) Flags();
                    TableCount(((s & 12) == 12 ? 1 : 0) + ((s & 48) == 48 ? 1 : 0) +
                        ((s & 64) != 0 ? 1 : 0) + ((s & 128) != 0 ? 1 : 0));
                    if (!coded) At(template == 0 ? 4 : 1);
                    if (aggregate) Refine(s >> 12 & 1);
                    else Direct(coded, template);
                    break;
                case 4 or 6 or 7:
                    text = true;
                    int t = bytes.Word();
                    Numbers((t & 1) != 0);
                    int custom = 0;
                    if ((t & 1) != 0)
                    {
                        int f = bytes.Word();
                        if ((f & 0x8000) != 0) Flags();
                        for (int i = 0; i < 7; i++)
                        {
                            int select = (f >> (i * 2)) & 3;
                            if (select == 2 && i is not (1 or 2)) Flags();
                            if (select == 3) custom++;
                        }
                        if ((f & 0x4000) != 0) custom++;
                    }
                    TableCount(custom);
                    if ((t & 2) != 0) Refine(t >> 15);
                    break;
                case 16:
                    int p = bytes.Byte();
                    if (p > 7 || (p & 1) != 0 && (p & 6) != 0) Flags();
                    Direct((p & 1) != 0, (p >> 1) & 3);
                    break;
                case 20 or 22 or 23:
                    other = true;
                    int h = bytes.Byte();
                    if (((h >> 4) & 7) > 4 || (h & 1) != 0 && (h & 14) != 0) Flags();
                    Direct((h & 1) != 0, (h >> 1) & 3);
                    skip |= (h & 8) != 0;
                    break;
                case 36 or 38 or 39:
                    other = true;
                    int g = bytes.Byte();
                    if (g > 31 || (g & 1) != 0 && (g & 6) != 0 || (g & 16) != 0 && (g & 7) != 0)
                    {
                        Flags();
                        break;
                    }
                    Direct((g & 1) != 0, (g >> 1) & 3, (g & 16) != 0);
                    At(AdaptiveCount(g));
                    break;
                case 40 or 42 or 43:
                    int r = bytes.Byte();
                    if (r > 3) Flags();
                    Refine(r & 1);
                    break;
                case 53:
                    if ((bytes.Byte() & 128) != 0) Flags();
                    break;
            }
            mixed |= text && other;
        }

        public void Finish(double height)
        {
            bool fewerThanTwo = stripes + (stripeEnd < height - 1 ? 1 : 0) < 2;
            foreach (int id in global.Union(local))
            {
                if (id is < 1 or > 8)
                {
                    if (!unknownReported)
                        report.Add("7.4.7", "jbig2.profileUnknown", "Unrecognized JBIG2 profile constraints.", "Limitation");
                    unknownReported = true;
                    continue;
                }
                bool invalid = id switch
                {
                    1 => extended,
                    2 => mmr || huffman || extended,
                    3 or 6 => mmr || huffman || full || largeRefinement || skip,
                    4 => arithmetic || numericArithmetic || largeRefinement || skip,
                    5 or 7 => arithmetic || numericArithmetic || refined || skip,
                    8 => nonGeneric || ordinary || far || fewerThanTwo,
                    _ => false
                };
                if (invalid || id is 6 or 7 && (fewerThanTwo || intermediate || mixed))
                    report.Add("7.4.7", "jbig2.profileUse", $"Data does not satisfy declared JBIG2 profile {id}.");
            }
        }
    }
}
