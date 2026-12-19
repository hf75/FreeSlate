namespace FreeSlate.Pdf;

sealed partial class PdfFile
{
    internal Dict IndexedDictionary(int number)
    {
        if (index.TryGetValue(number,out var address) && address.Offset>=0 &&
            Dictionary(new Reference(number,address.Generation)) is { Stream:null } body)
            return body;
        throw new InvalidDataException("Missing named page.");
    }

    internal bool MatchesFdfId(string id) =>
        Array(trailer.Get("ID")).FirstOrDefault() is byte[] key && Convert.ToHexString(key)==id;
}
