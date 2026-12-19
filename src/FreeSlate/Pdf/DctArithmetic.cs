namespace FreeSlate.Pdf;

internal sealed partial class Dct
{
    // ITU-T T.81, Table D.3. A negative next-LPS index means the
    // most probable symbol changes polarity on this transition.
    readonly record struct Estimate(int Qe, int Lps, int Mps);
    static readonly Estimate[] Estimates =
    [
        new(0x5A1D,  -1,   1), new(0x2586,  14,   2), new(0x1114,  16,   3), new(0x080B,  18,   4),
        new(0x03D8,  20,   5), new(0x01DA,  23,   6), new(0x00E5,  25,   7), new(0x006F,  28,   8),
        new(0x0036,  30,   9), new(0x001A,  33,  10), new(0x000D,  35,  11), new(0x0006,   9,  12),
        new(0x0003,  10,  13), new(0x0001,  12,  13), new(0x5A7F, -15,  15), new(0x3F25,  36,  16),
        new(0x2CF2,  38,  17), new(0x207C,  39,  18), new(0x17B9,  40,  19), new(0x1182,  42,  20),
        new(0x0CEF,  43,  21), new(0x09A1,  45,  22), new(0x072F,  46,  23), new(0x055C,  48,  24),
        new(0x0406,  49,  25), new(0x0303,  51,  26), new(0x0240,  52,  27), new(0x01B1,  54,  28),
        new(0x0144,  56,  29), new(0x00F5,  57,  30), new(0x00B7,  59,  31), new(0x008A,  60,  32),
        new(0x0068,  62,  33), new(0x004E,  63,  34), new(0x003B,  32,  35), new(0x002C,  33,   9),
        new(0x5AE1, -37,  37), new(0x484C,  64,  38), new(0x3A0D,  65,  39), new(0x2EF1,  67,  40),
        new(0x261F,  68,  41), new(0x1F33,  69,  42), new(0x19A8,  70,  43), new(0x1518,  72,  44),
        new(0x1177,  73,  45), new(0x0E74,  74,  46), new(0x0BFB,  75,  47), new(0x09F8,  77,  48),
        new(0x0861,  78,  49), new(0x0706,  79,  50), new(0x05CD,  48,  51), new(0x04DE,  50,  52),
        new(0x040F,  50,  53), new(0x0363,  51,  54), new(0x02D4,  52,  55), new(0x025C,  53,  56),
        new(0x01F8,  54,  57), new(0x01A4,  55,  58), new(0x0160,  56,  59), new(0x0125,  57,  60),
        new(0x00F6,  58,  61), new(0x00CB,  59,  62), new(0x00AB,  61,  63), new(0x008F,  61,  32),
        new(0x5B12, -65,  65), new(0x4D04,  80,  66), new(0x412C,  81,  67), new(0x37D8,  82,  68),
        new(0x2FE8,  83,  69), new(0x293C,  84,  70), new(0x2379,  86,  71), new(0x1EDF,  87,  72),
        new(0x1AA9,  87,  73), new(0x174E,  72,  74), new(0x1424,  72,  75), new(0x119C,  74,  76),
        new(0x0F6B,  74,  77), new(0x0D51,  75,  78), new(0x0BB6,  77,  79), new(0x0A40,  77,  48),
        new(0x5832, -80,  81), new(0x4D1C,  88,  82), new(0x438E,  89,  83), new(0x3BDD,  90,  84),
        new(0x34EE,  91,  85), new(0x2EAE,  92,  86), new(0x299A,  93,  87), new(0x2516,  86,  71),
        new(0x5570, -88,  89), new(0x4CA9,  95,  90), new(0x44D9,  96,  91), new(0x3E22,  97,  92),
        new(0x3824,  99,  93), new(0x32B4,  99,  94), new(0x2E17,  93,  86), new(0x56A8, -95,  96),
        new(0x4F46, 101,  97), new(0x47E5, 102,  98), new(0x41CF, 103,  99), new(0x3C3D, 104, 100),
        new(0x375E,  99,  93), new(0x5231, 105, 102), new(0x4C0F, 106, 103), new(0x4639, 107, 104),
        new(0x415E, 103,  99), new(0x5627,-105, 106), new(0x50E7, 108, 107), new(0x4B85, 109, 103),
        new(0x5597, 110, 109), new(0x504F, 111, 107), new(0x5A10,-110, 111), new(0x5522, 112, 109),
        new(0x59EB,-112, 111),
    ];

    // B.2.4.3. The four DC entries hold L + 16*U, followed by four AC
    // entries holding Kx. Conditioning persists across scans, bins do not.
    readonly byte[] conditioning = [16, 16, 16, 16, 5, 5, 5, 5];
    byte[] dcBins = [], acBins = [];
    int range, code;

    static bool ReadConditioning(ReadOnlySpan<byte> dac, Span<byte> values)
    {
        if (dac.IsEmpty || dac.Length % 2 != 0) return false;
        for (int i = 0; i < dac.Length; i += 2)
        {
            int id = dac[i];
            byte value = dac[i+1];
            if ((id & ~0x13) != 0) return false;
            if (id < 16 ? (value & 15) > (value >> 4) : value is < 1 or > 63) return false;
            if (!values.IsEmpty) values[id < 16 ? id : id - 12] = value;
        }
        return true;
    }

    void StartArithmetic(Component[] scan)
    {
        int dcLength = 4 * (lossless ? 158 : 49);
        if (dcBins.Length != dcLength) dcBins = new byte[dcLength];
        else Array.Clear(dcBins);
        if (!lossless && acBins.Length == 0) acBins = new byte[4 * 245];
        else Array.Clear(acBins);
        foreach (var c in scan)
        {
            c.DcContext = 0;
            Array.Clear(c.Above);
        }
        range = 65536;
        code = (ArithmeticByte() << 8) | ArithmeticByte();
        remaining = 0;
    }

    // D.2. The encoder can omit trailing zero bytes. Supply implicit
    // zeroes at a marker, leaving it for the scan/restart reader.
    int ArithmeticByte()
    {
        if (position >= data.Length) throw Invalid();
        if (data[position] != 255) return data[position++];
        if (position + 1 == data.Length) throw Invalid();
        if (data[position+1] != 0) return 0;
        position += 2;
        return 255;
    }

    int Decision(ref byte bin)
    {
        int symbol = bin >> 7;
        var state = Estimates[bin & 127];
        int lower = range - state.Qe;
        bool upper = code >= lower;
        if (upper) code -= lower;
        range = upper ? state.Qe : lower;
        if (range >= 32768) return symbol;

        // The smaller partition represents the less probable symbol.
        // Equal partitions retain the default ordering, MPS then LPS.
        bool lps = upper != (lower < state.Qe);
        int next = lps ? state.Lps : state.Mps;
        bin = (byte)((next < 0 ? 1 - symbol : symbol) * 128 + Math.Abs(next));
        do
        {
            if (remaining == 0)
            {
                buffer = ArithmeticByte();
                remaining = 8;
            }
            range <<= 1;
            code = (code << 1) | ((buffer >> --remaining) & 1);
        } while (range < 32768);
        return lps ? 1 - symbol : symbol;
    }

    int FixedDecision()
    {
        byte initial = 0;
        return Decision(ref initial);
    }

    // F.2.4.3. The coded quantity Sz is abs(value)-1. Decode its
    // category, then its lower bits using a single adaptive estimate.
    int Magnitude(byte[] bins, int start, int x1, int x2)
    {
        if (Decision(ref bins[start]) == 0) return 1;
        if (Decision(ref bins[x1]) == 0) return 2;
        int leading = 2, index = x2;
        while (Decision(ref bins[index]) != 0)
        {
            if (leading == 16384) throw Invalid();
            leading *= 2;
            index++;
        }
        int value = leading;
        for (int bit = leading >> 1; bit != 0; bit >>= 1)
            if (Decision(ref bins[index+14]) != 0) value |= bit;
        return value + 1;
    }

    int Delta(int context, int x1)
    {
        if (Decision(ref dcBins[context]) == 0) return 0;
        int sign = Decision(ref dcBins[context+1]);
        int value = Magnitude(dcBins, context+2+sign, x1, x1+1);
        return sign == 0 ? value : -value;
    }

    int Classify(int table, int delta)
    {
        int limits = conditioning[table], magnitude = Math.Abs(delta);
        if (magnitude <= ((1 << (limits & 15)) >> 1)) return 0;
        int size = magnitude > (1 << (limits >> 4)) ? 12 : 4;
        return delta < 0 ? size + 4 : size;
    }

    // H.1.2.3. The statistics model uses previous *differences*, not
    // previous pixel values. Keep a rolling line and one left bin per
    // vertical sampling position so interleaved MCUs work as well.
    int LosslessDifference(Component c, int x, int dy)
    {
        int left = x == 0 ? 0 : c.Left[dy], above = c.Above[x], start = 158 * c.DcTable;
        int delta = Delta(start + 5*left + above, start + (above < 12 ? 100 : 129));
        c.Above[x] = c.Left[dy] = (byte)Classify(c.DcTable, delta);
        return delta;
    }

    // Tables F.4, F.5 and G.2. Components can share statistics tables,
    // but their DC predictors and difference categories are independent.
    void ArithmeticBlock(Component c, Span<short> block, int first, int last, int high, int low)
    {
        if (first == 0)
        {
            if (high == 0)
            {
                int start = 49 * c.DcTable;
                int delta = Delta(start + c.DcContext, start + 20);
                c.DcContext = Classify(c.DcTable, delta);
                c.Predictor = differential ? delta : c.Predictor + delta;
                block[0] = checked((short)(c.Predictor << low));
            }
            else block[0] |= (short)(FixedDecision() << low);
            if (last == 0) return;
            first = 1;
        }

        int oldLast = first - 1;
        if (high != 0)
            for (int k = last; k >= first; k--)
                if (block[k] != 0) { oldLast = k; break; }

        int ac = 245 * c.AcTable;
        bool testEnd = true;
        for (int k = first; k <= last; k++)
        {
            int se = ac + 3*(k-1);
            if (testEnd && k > oldLast && Decision(ref acBins[se]) != 0) return;
            if (block[k] != 0)
            {
                int correction = Decision(ref acBins[se+2]) << low;
                block[k] = checked((short)(block[k] + (block[k] < 0 ? -correction : correction)));
            }
            else if (Decision(ref acBins[se+1]) != 0)
            {
                int sign = FixedDecision();
                int x2 = ac + (k <= conditioning[c.AcTable+4] ? 189 : 217);
                int value = high == 0 ? Magnitude(acBins, se+2, se+2, x2) : 1;
                block[k] = checked((short)((sign == 0 ? value : -value) << low));
            }
            else if (k == last) throw Invalid();
            testEnd = block[k] != 0;
        }
    }
}
