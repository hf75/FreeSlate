using System.Text;
using FreeSlate.Opc;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Xlsb;

namespace FreeSlate.Xlsx
{
    /// <summary>The kinds of files a workbook opens from.</summary>
    public enum WorkbookFormat
    {
        /// <summary>A workbook in Office Open XML: .xlsx, .xlsm, .xltx, .xltm.</summary>
        OpenXml,

        /// <summary>A binary workbook of Excel 2007 on: .xlsb.</summary>
        Binary,

        /// <summary>A workbook of Excel 97 to 2003: .xls, .xlt.</summary>
        Excel97,

        /// <summary>An OpenDocument spreadsheet: .ods, .ots and the flat .fods.</summary>
        OpenDocument,
    }
}

namespace FreeSlate
{
    public sealed partial class Workbook
    {
        /// <summary>The kind of file the workbook was opened from; Office Open XML for a new one.</summary>
        public WorkbookFormat Format { get; private init; }

        /// <summary>
        /// Opens a workbook from the bytes of its file, whatever its name says: a workbook in Office Open XML, a binary
        /// workbook (.xlsb), one of Excel 97 to 2003 (.xls) or an OpenDocument spreadsheet (.ods, .fods), told apart by
        /// what the file begins with and holds. <see cref="Format"/> says which it was. Text files are opened with
        /// <see cref="OpenCsv(byte[], string, CsvOptions?)"/>: nothing in them tells how they are to be read.
        /// </summary>
        /// <exception cref="PasswordException">The file needs a password, or the password is wrong.</exception>
        /// <exception cref="InvalidDataException">The file is no workbook of these kinds, or it is damaged.</exception>
        public static Workbook Open(byte[] bytes, string? password = null)
        {
            ArgumentNullException.ThrowIfNull(bytes);
            if (CompoundFile.IsCompoundFile(bytes))
            {
                // A compound file is a workbook of Excel 97 to 2003 or holds a package encrypted with a password.
                if (!OpcPackage.IsEncrypted(bytes))
                    return OpenXls(bytes, password);
                bytes = OpcPackage.Decrypt(bytes, password);
            }
            else if (bytes is not [(byte)'P', (byte)'K', ..])
            {
                // A flat OpenDocument file is one XML document; the older kinds of .xls are record streams without a file around them.
                return IsFlatDocument(bytes) ? OpenOds(bytes)
                    : bytes is [0x09, 0x00 or 0x02 or 0x04 or 0x08, _, 0x00, ..]
                    ? throw new InvalidDataException("The file is a workbook of an Excel before Excel 5.0 (.xls), which is not read.")
                    : throw new InvalidDataException("The file is no workbook: it is neither a package nor a compound file.");
            }
            var package = OpcPackage.Open(bytes);
            if (XlsbPackage.Is(package))
                return OpenXlsb(bytes);
            return package.FirstRelationship("/", "officeDocument") == null && package.Exists("/content.xml") ? OpenOds(bytes) : new Workbook(package);
        }

        /// <summary>Whether the bytes begin as an XML document of OpenDocument does.</summary>
        static bool IsFlatDocument(byte[] bytes)
        {
            var head = Encoding.UTF8.GetString(bytes, 0, Math.Min(bytes.Length, 4096)).TrimStart('\uFEFF', ' ', '\t', '\r', '\n');
            return head.StartsWith('<') && head.Contains("urn:oasis:names:tc:opendocument:xmlns:office:1.0", StringComparison.Ordinal);
        }
    }
}
