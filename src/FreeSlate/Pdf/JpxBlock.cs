namespace FreeSlate.Pdf;

// ITU-T T.800 (JPEG 2000 Part 1), Annexes C and D. All state belongs to a
// single code-block. A segment restarts the arithmetic engine, not its contexts.
internal static partial class Jpx
{
    sealed class Codeword(byte[] bytes, int start, int end, bool raw, byte[] states, byte[] predictions)
    {
        // Qe and next state on a less probable symbol, Table C.2.
        public static ReadOnlySpan<ushort> Qe => [
            0x5601, 0x3401, 0x1801, 0x0ac1, 0x0521, 0x0221, 0x5601, 0x5401,
            0x4801, 0x3801, 0x3001, 0x2401, 0x1c01, 0x1601, 0x5601, 0x5401,
            0x5101, 0x4801, 0x3801, 0x3401, 0x3001, 0x2801, 0x2401, 0x2201,
            0x1c01, 0x1801, 0x1601, 0x1401, 0x1201, 0x1101, 0x0ac1, 0x09c1,
            0x08a1, 0x0521, 0x0441, 0x02a1, 0x0221, 0x0141, 0x0111, 0x0085,
            0x0049, 0x0025, 0x0015, 0x0009, 0x0005, 0x0001, 0x5601];
        public static ReadOnlySpan<byte> NextLps => [
            1, 6, 9, 12, 29, 33, 6, 14, 14, 14, 17, 18, 20, 21, 14, 14,
            15, 16, 17, 18, 19, 19, 20, 21, 22, 23, 24, 25, 26, 27, 28, 29,
            30, 31, 32, 33, 34, 35, 36, 37, 38, 39, 40, 41, 42, 43, 46];

        public static byte NextMps(int state) => (byte)(state switch
        {
            5 => 38, 13 => 29, 45 or 46 => state, _ => state + 1
        });

        int at = start, left;
        uint a, c;
        int ByteAt(int p) => p < end ? bytes[p] : 255;
        void ByteIn()
        {
            bool escape = ByteAt(at) == 255;
            int next = ByteAt(at + 1);
            left = 8;
            if (escape && next > 0x8f)
                c += 0xff00;
            else
            {
                at++;
                if (escape) left--;
                c += (uint)next << (16 - left);
            }
        }

        public int Bit(int context)
        {
            if (raw)
            {
                if (left == 0)
                {
                    left = c == 255 ? 7 : 8;
                    c = (uint)ByteAt(at++);
                }
                return (int)(c >> --left) & 1;
            }
            if (a == 0)
            {
                a = 0x8000;
                c = (uint)ByteAt(at) << 16;
                ByteIn();
                c <<= 7;
                left -= 7;
            }
            int state = states[context], prediction = predictions[context];
            uint q = Qe[state];
            a -= q;
            bool lps;
            if (c >> 16 < q)
            {
                lps = a >= q;
                a = q;
            }
            else
            {
                c -= q << 16;
                if (a >= 0x8000) return prediction;
                lps = a < q;
            }
            if (lps)
            {
                if (state is 0 or 6 or 14) predictions[context] ^= 1;
                states[context] = NextLps[state];
            }
            else
                states[context] = NextMps(state);
            do
            {
                if (left == 0) ByteIn();
                a <<= 1;
                c <<= 1;
                left--;
            } while (a < 0x8000);
            return lps ? 1 - prediction : prediction;
        }
    }

    sealed partial class Coefficients(int width, int height, int band, int style)
    {
        // A zero border gives samples outside this code-block no significance.
        // Store twice each reconstruction midpoint, keeping the final half bit.
        readonly int pitch = width + 2;
        readonly long[] values = new long[(width + 2) * (height + 2)];
        readonly bool[] visited = new bool[(width + 2) * (height + 2)];
        readonly byte[] states = new byte[19], predictions = new byte[19];

        void Reset()
        {
            Array.Clear(states);
            Array.Clear(predictions);
            states[0] = 4;
            states[17] = 3;
            states[18] = 46;
        }

        // Table D.1. In vertically causal mode the next stripe is ignored.
        int Context(int i, bool causal)
        {
            int h = Nonzero(i-1) + Nonzero(i+1);
            int v = Nonzero(i-pitch) + (causal ? 0 : Nonzero(i+pitch));
            int d = Nonzero(i-pitch-1) + Nonzero(i-pitch+1) +
                (causal ? 0 : Nonzero(i+pitch-1) + Nonzero(i+pitch+1));
            if (band == 3)
                return d switch
                {
                    0 => Math.Min(2, h+v), 1 => 3 + Math.Min(2, h+v),
                    2 => h+v > 0 ? 7 : 6, _ => 8
                };
            if (band == 1) (h, v) = (v, h);
            if (h == 2) return 8;
            if (h == 1) return v > 0 ? 7 : d > 0 ? 6 : 5;
            return v == 0 ? Math.Min(d, 2) : v + 2;
        }
        int Nonzero(int i) => values[i] != 0 ? 1 : 0;

        int Sign(Codeword bits, int i, bool causal, bool raw)
        {
            if (raw) return bits.Bit(0);
            int ctx = SignContext(i,causal,out int predicted);
            return bits.Bit(ctx) ^ predicted;
        }

        int SignContext(int i,bool causal,out int predicted)
        {
            int h = Math.Sign(Math.Sign(values[i-1]) + Math.Sign(values[i+1]));
            int v = Math.Sign(Math.Sign(values[i-pitch]) + (causal ? 0 : Math.Sign(values[i+pitch])));
            predicted = h < 0 || h == 0 && v < 0 ? 1 : 0;
            return h == 0 ? 9 + Math.Abs(v) : 12 + h*v;
        }

        bool CanRun(int start)
        {
            for (int j = 0; j < 4; j++)
            {
                int i = start + pitch*j;
                if (visited[i] || values[i] != 0 || Context(i, j == 3 && (style & 8) != 0) != 0) return false;
            }
            return true;
        }

        void Pass(Codeword bits, int kind, int plane, bool raw)
        {
            for (int y = 0; y < height; y += 4)
            for (int x = 0; x < width; x++)
            {
                int start = (y+1)*pitch + x+1, rows = Math.Min(4, height-y);
                int run = -1;
                if (kind == 0 && rows == 4 && CanRun(start))
                {
                    if (bits.Bit(17) == 0) continue;
                    run = 2*bits.Bit(18) + bits.Bit(18);
                }
                for (int j = Math.Max(0, run); j < rows; j++)
                {
                    int i = start + pitch*j;
                    bool causal = j == 3 && (style & 8) != 0;
                    if (visited[i]) continue;
                    long value = values[i];
                    if (kind == 2) // magnitude refinement
                    {
                        if (value == 0) continue;
                        int ctx = Math.Abs(value) >= (8L << plane) ? 16 : Context(i, causal) != 0 ? 15 : 14;
                        values[i] += Math.Sign(value) * ((2L*bits.Bit(ctx)-1) << plane);
                        continue;
                    }
                    if (value != 0) continue;
                    if (j != run)
                    {
                        int ctx = Context(i, causal);
                        if (kind == 1) // significance propagation
                        {
                            if (ctx == 0) continue;
                            visited[i] = true;
                        }
                        if (bits.Bit(ctx) == 0) continue;
                    }
                    values[i] = (Sign(bits, i, causal, raw) == 0 ? 3L : -3L) << plane;
                }
            }
            if (kind == 0) // cleanup
            {
                Array.Clear(visited);
                if ((style & 32) != 0)
                    for (int j = 0; j < 4; j++)
                        Require(bits.Bit(18) == 1 - j%2, "segmentation symbol");
            }
        }

        public void Decode(Block block, double[] target, int stride, bool reversible, int roi)
        {
            Reset();
            int pass = 0;
            foreach (var segment in block.Segments)
            {
                var bits = new Codeword(segment.Data, segment.Start, segment.End, segment.Raw, states, predictions);
                for (int j = 0; j < segment.Count; j++, pass++)
                {
                    if ((style & 2) != 0) Reset();
                    Pass(bits, pass%3, block.Planes - 1 - (pass+2)/3, segment.Raw);
                }
            }
            for (int y = 0; y < height; y++)
            for (int x = 0; x < width; x++)
            {
                long v = values[(y+1)*pitch+x+1];
                if (roi != 0 && (Math.Abs(v) >> 1) >= (1L << roi)) v = Math.Sign(v) * (Math.Abs(v) >> roi);
                target[block.Offset + y*stride+x] = reversible ? v/2 : v*block.Step*0.5;
            }
        }
    }
}
