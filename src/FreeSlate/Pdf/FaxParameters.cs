namespace FreeSlate.Pdf;

// Inline image framing and actual decoding must interpret DecodeParms alike.
readonly record struct FaxParameters(int Columns, int Rows, int K, bool EndOfLine, bool Align, bool EndOfBlock,
    bool BlackIsOne, int Tolerance)
{
    public static FaxParameters Read(PdfFile file, Dict p) => new(
        (int)file.Num(p.Get("Columns"), 1728), (int)file.Num(p.Get("Rows")), (int)file.Num(p.Get("K")),
        file.Resolve(p.Get("EndOfLine")) is true, file.Resolve(p.Get("EncodedByteAlign")) is true,
        file.Resolve(p.Get("EndOfBlock")) is not false, file.Resolve(p.Get("BlackIs1")) is true,
        (int)file.Num(p.Get("DamagedRowsBeforeError")));
}
