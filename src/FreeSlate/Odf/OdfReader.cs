using System.Xml.Linq;

namespace FreeSlate.Odf;

/// <summary>
/// Reads OpenDocument files by making Office Open XML packages of them in memory: presentations and drawings become
/// presentations, texts become text documents; a chart or a picture that is a file by itself becomes a slide of its size, a formula a
/// text that holds nothing else. Everything that opens, draws, searches, edits and saves those files works with
/// OpenDocument's as well. Workbooks have a reader of their own (Xlsx/Ods), which fills cells without a package in between.
/// </summary>
static class OdfReader
{
    /// <summary>How many bytes of a file tell whether it is one of OpenDocument's.</summary>
    public const int Head = 16384;

    /// <summary>The package a document becomes; null for a file that is no OpenDocument file, and for a spreadsheet.</summary>
    /// <exception cref="PasswordException">The file is encrypted, and the password is missing or a wrong one.</exception>
    /// <exception cref="InvalidDataException">The file's archive or markup cannot be read.</exception>
    public static byte[]? Package(byte[] bytes, string? password) => Package(bytes, password, out _, out _);

    /// <summary>
    /// The package a document becomes, and the file itself as it is without its password: what of it is not changed is saved as it was
    /// (see <see cref="OdfMerge"/>); with its signatures, where it has any.
    /// </summary>
    public static byte[]? Package(byte[] bytes, string? password, out byte[]? plain, out OdfSigned? signed)
    {
        (plain, signed) = (null, null);
        if (!OdfPackage.Is(bytes))
            return null;
        using var package = OdfPackage.Open(bytes, password);
        if (OdfPackage.KindOf(package.MediaType) is OdfKind.Spreadsheet)
            return null;
        var document = OdfDocument.Open(package);
        (plain, signed) = (package.Plain(), OdfSigned.Of(package));
        return document.Kind switch
        {
            OdfKind.Presentation or OdfKind.Drawing => OdfPresentation.Translate(document),
            OdfKind.Text or OdfKind.Master or OdfKind.Web => OdfWords.Translate(document),
            OdfKind.Chart or OdfKind.Image => OdfPresentation.Translate(document.Shown()),
            OdfKind.Formula => OdfWords.Translate(document.Shown()),
            _ => null,
        };
    }

    /// <summary>What a document says of itself, as a package's core properties say it; null for a file that is no OpenDocument file.</summary>
    /// <exception cref="PasswordException">The file is encrypted, and the password is missing or a wrong one.</exception>
    /// <exception cref="InvalidDataException">The file's archive or markup cannot be read.</exception>
    public static XElement? Properties(byte[] bytes, string? password)
    {
        if (!OdfPackage.Is(bytes))
            return null;
        using var package = OdfPackage.Open(bytes, password);
        var core = new XElement("properties");
        OdfProperties.Core(OdfDocument.Open(package), core);
        return core;
    }
}
