namespace FreeSlate.Pdf;

sealed partial class PdfFile
{
    long meshRecords = 8_000_000;

    // Check record boundaries even in an unused resource. Checking the
    // structure does not require rendering the mesh or running its function.
    internal void CheckMeshRecords(Dict mesh, int type, int channels)
    {
        if (diagnostics == null || mesh.Stream == null || Resolve(mesh.Get("F")) != null ||
            channels < 1) return;
        if (channels > MaxColorComponents) throw new NotSupportedException("PDF mesh component limit.");
        int coord = (int)Num(mesh.Get("BitsPerCoordinate"));
        int component = (int)Num(mesh.Get("BitsPerComponent"));
        int flag = type == 5 ? 0 : (int)Num(mesh.Get("BitsPerFlag"));
        if (coord is not (1 or 2 or 4 or 8 or 12 or 16 or 24 or 32) ||
            component is not (1 or 2 or 4 or 8 or 12 or 16) ||
            type != 5 && flag is not (2 or 4 or 8)) return;
        string clause = $"8.7.4.5.{type+1}";
        void Error(string tag, string message) => Violation(clause,"shading."+tag,message);
        try
        {
            byte[] data = Decode(mesh);
            if (type >= 6)
            {
                if (Interpreter.PatchAlignment(data,type,coord,component,flag,channels,ref meshRecords) == null)
                    Error("patch","Supply complete patches. The first patch cannot reuse a previous edge.");
                return;
            }

            // Type 4 and 5 vertex padding runs to a byte boundary. All
            // unused bits are ignored, including the two continuation flags
            // immediately following a type 4 triangle's initial vertex.
            int bytes = (2*coord + component*channels + flag + 7)/8;
            if (data.Length % bytes != 0)
            {
                Error("vertex","Incomplete byte-aligned mesh vertex.");
                return;
            }
            int vertices = data.Length/bytes;
            if (type == 5)
            {
                var count = Resolve(mesh.Get("VerticesPerRow"));
                if (IntegerValue(count,2) && count is double n && vertices % (int)n != 0)
                    Error("row","Incomplete row of a lattice mesh.");
                return;
            }
            int at = 0;
            while (at < vertices)
            {
                if (--meshRecords < 0) throw new InvalidDataException("PDF mesh record limit.");
                int edge = data[at*bytes] >> (8-flag) & 3;
                if (edge == 3 || at == 0 && edge != 0)
                {
                    Error("edge","A triangle must start with flag 0 or continue a previous triangle with 1 or 2.");
                    return;
                }
                at += edge == 0 ? 3 : 1;
            }
            if (at != vertices) Error("triangle","A new triangle requires three vertices.");
        }
        catch (Exception ex) when (PdfDiagnostics.CanReport(ex)) { diagnostics.Failure(ex); }
    }
}

sealed partial class Interpreter
{
    // Bit-packed patches occur both with and without inter-record padding.
    // Prefer contiguous fields. Never try the second reading over pixels
    // already painted by the first one.
    internal static bool? PatchAlignment(byte[] data, int type, int coord, int component,
        int flag, int channels, ref long budget)
    {
        bool Fits(bool padded, ref long remaining)
        {
            long at = 0, end = data.LongLength*8;
            while (end-at > 7)
            {
                if (--remaining < 0) throw new InvalidDataException("PDF patch record limit.");
                bool first = at == 0;
                bool reuse = (ReadField(data,ref at,flag) & 3) != 0;
                if (reuse && first) return false;
                int points = (type == 6 ? 12 : 16) - (reuse ? 4 : 0);
                at += 2*points*coord + (reuse ? 2 : 4)*channels*component;
                if (padded) at = (at+7) & ~7L;
            }
            return at > 0 && at <= end;
        }
        if (Fits(false,ref budget)) return false;
        return Fits(true,ref budget) ? true : null;
    }
}
