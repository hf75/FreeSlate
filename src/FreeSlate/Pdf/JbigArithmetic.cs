namespace FreeSlate.Pdf;

internal static partial class Jbig2
{
    // Annex E, Table E.1 and §E.3. A context byte stores 2 * state + MPS.
    sealed class Arithmetic
    {
        static readonly (uint Qe, int Nmps, int Nlps, int Switch)[] states =
        [
            (0x5601,  1,  1, 1), (0x3401,  2,  6, 0), (0x1801,  3,  9, 0),
            (0x0AC1,  4, 12, 0), (0x0521,  5, 29, 0), (0x0221, 38, 33, 0),
            (0x5601,  7,  6, 1), (0x5401,  8, 14, 0), (0x4801,  9, 14, 0),
            (0x3801, 10, 14, 0), (0x3001, 11, 17, 0), (0x2401, 12, 18, 0),
            (0x1C01, 13, 20, 0), (0x1601, 29, 21, 0), (0x5601, 15, 14, 1),
            (0x5401, 16, 14, 0), (0x5101, 17, 15, 0), (0x4801, 18, 16, 0),
            (0x3801, 19, 17, 0), (0x3401, 20, 18, 0), (0x3001, 21, 19, 0),
            (0x2801, 22, 19, 0), (0x2401, 23, 20, 0), (0x2201, 24, 21, 0),
            (0x1C01, 25, 22, 0), (0x1801, 26, 23, 0), (0x1601, 27, 24, 0),
            (0x1401, 28, 25, 0), (0x1201, 29, 26, 0), (0x1101, 30, 27, 0),
            (0x0AC1, 31, 28, 0), (0x09C1, 32, 29, 0), (0x08A1, 33, 30, 0),
            (0x0521, 34, 31, 0), (0x0441, 35, 32, 0), (0x02A1, 36, 33, 0),
            (0x0221, 37, 34, 0), (0x0141, 38, 35, 0), (0x0111, 39, 36, 0),
            (0x0085, 40, 37, 0), (0x0049, 41, 38, 0), (0x0025, 42, 39, 0),
            (0x0015, 43, 40, 0), (0x0009, 44, 41, 0), (0x0005, 45, 42, 0),
            (0x0001, 45, 43, 0), (0x5601, 46, 46, 0),
        ];

        readonly Input input;
        uint a = 0x8000, c;
        int previous, available, padding;

        public Arithmetic(Input data)
        {
            input = data;
            previous = input.Byte();
            c = (uint)previous << 16;
            ByteIn();
            c <<= 7;
            available -= 7;
        }

        void ByteIn()
        {
            // After FF, the next byte contributes seven bits or starts a marker.
            if (input.Rest.IsEmpty || (previous == 255 && input.Rest[0] > 0x8f))
            {
                if (++padding > 8) throw Invalid();
                c += 0xff00;
                available = 8;
                return;
            }
            available = previous == 255 ? 7 : 8;
            previous = input.Byte();
            c += (uint)previous << (16 - available);
        }

        public int Bit(byte[] contexts, int index)
        {
            int state = contexts[index], mps = state & 1;
            var (q, nmps, nlps, flip) = states[state >> 1];
            a -= q;
            bool lps;
            if ((c >> 16) < q)
            {
                lps = a >= q;
                a = q;
            }
            else
            {
                c -= q << 16;
                if (a >= 0x8000) return mps;
                lps = a < q;
            }

            contexts[index] = (byte)(lps ? 2 * nlps + (mps ^ flip) : 2 * nmps + mps);
            do
            {
                if (available == 0) ByteIn();
                a <<= 1;
                c <<= 1;
                available--;
            }
            while (a < 0x8000);
            return lps ? mps ^ 1 : mps;
        }

        // Annex A. Each integer procedure has its own set of adaptive contexts.
        public int? Integer(byte[] contexts)
        {
            int prefix = 1;
            int Next()
            {
                int bit = Bit(contexts, prefix);
                prefix = (prefix << 1 | bit) & 511 | (prefix & 256);
                return bit;
            }

            int sign = Next(), group = 0;
            while (group < 5 && Next() != 0) group++;
            ReadOnlySpan<int> lengths = [2, 4, 6, 8, 12, 32], starts = [0, 4, 20, 84, 340, 4436];
            long magnitude = 0;
            for (int i = 0; i < lengths[group]; i++) magnitude = magnitude * 2 + Next();
            magnitude += starts[group];
            if (sign == 1 && magnitude == 0) return null;
            return checked((int)(sign == 1 ? -magnitude : magnitude));
        }

        public int Id(byte[] contexts)
        {
            int prefix = 1;
            while (prefix < contexts.Length) prefix = prefix * 2 + Bit(contexts, prefix);
            return prefix - contexts.Length;
        }
    }
}
