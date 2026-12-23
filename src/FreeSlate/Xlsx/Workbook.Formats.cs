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

        /// <summary>A file of an Excel before Excel 97: a workbook of Excel 5.0 or 95, one of Excel 4 or a single sheet of Excel 2, 3 or 4 (.xls, .xlw, .xlm).</summary>
        OlderExcel,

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
        /// workbook (.xlsb), one of Excel 97 to 2003 or of an older Excel (.xls) or an OpenDocument spreadsheet (.ods,
        /// .fods), told apart by what the file begins with and holds. <see cref="Format"/> says which it was. Text files
        /// are opened with <see cref="OpenCsv(byte[], string, CsvOptions?)"/>: nothing in them tells how they are to be read.
        /// </summary>
        /// <exception cref="PasswordException">The file needs a password, or the password is wrong.</exception>
        /// <exception cref="InvalidDataException">The file is no workbook of these kinds, or it is damaged.</exception>
        public static Workbook Open(byte[] bytes, string? password = null) => Open(bytes, password, "Sheet1");

        /// <summary>Opens a workbook; <paramref name="sheetName"/> is what the sheet of a file is called that is a single sheet and does not name it (Excel 2, 3 and 4).</summary>
        static Workbook Open(byte[] bytes, string? password, string sheetName)
        {
            ArgumentNullException.ThrowIfNull(bytes);
            if (CompoundFile.IsCompoundFile(bytes))
            {
                // A compound file is a workbook of Excel 5.0 to 2003 or holds a package encrypted with a password.
                if (!OpcPackage.IsEncrypted(bytes))
                    return OpenXls(bytes, password);
                bytes = OpcPackage.Decrypt(bytes, password);
            }
            else if (bytes is not [(byte)'P', (byte)'K', ..])
            {
                // A flat OpenDocument file is one XML document; the older kinds of .xls are record streams without a file around them.
                return Xlsx.Xls.XlsFile.IsRecords(bytes) ? OpenXls(bytes, password, sheetName)
                    : IsFlatDocument(bytes) ? OpenOds(bytes)
                    : throw new InvalidDataException("The file is no workbook: it is neither a package nor a compound file.");
            }
            var package = OpcPackage.Open(bytes);
            if (XlsbPackage.Is(package))
                return OpenXlsb(bytes);
            return package.FirstRelationship("/", "officeDocument") == null && package.Exists("/content.xml") ? OpenOds(bytes) : new Workbook(package);
        }

        /// <summary>
        /// Saves the workbook as a file of the kind its name says: .xlsx and .xltx, which hold no macros (the workbook's
        /// stay out of the file, not out of the workbook), .xlsm, .xltm and .xlam, which may, and .ods. Any other name
        /// gives a file in Office Open XML of the kind the workbook is of. Binary workbooks (.xlsb, .xls) are read, not written.
        /// </summary>
        /// <param name="path">The file.</param>
        /// <param name="password">A password the file is encrypted with, as Excel does it; it is asked for on opening.</param>
        /// <exception cref="NotSupportedException">The name of a binary workbook, or a password for a file of another kind than Office Open XML.</exception>
        public void Save(string path, string? password = null)
        {
            ArgumentNullException.ThrowIfNull(path);
            var bytes = Path.GetExtension(path).ToLowerInvariant() switch
            {
                ".xlsx" => Bytes("application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml", macros: false),
                ".xltx" => Bytes("application/vnd.openxmlformats-officedocument.spreadsheetml.template.main+xml", macros: false),
                ".xlsm" => Bytes("application/vnd.ms-excel.sheet.macroEnabled.main+xml"),
                ".xltm" => Bytes("application/vnd.ms-excel.template.macroEnabled.main+xml"),
                ".xlam" => Bytes("application/vnd.ms-excel.addin.macroEnabled.main+xml"),
                ".xlsb" or ".xls" or ".xlt" => throw new NotSupportedException("Binary workbooks are read, not written: save the workbook as .xlsx, or as .xlsm with its macros."),
                ".ods" when !string.IsNullOrEmpty(password) => throw new NotSupportedException("OpenDocument spreadsheets are not saved with a password."),
                ".ods" => ToOds(),
                _ => Bytes(null),
            };
            File.WriteAllBytes(path, string.IsNullOrEmpty(password) ? bytes : OfficeCrypto.Encrypt(bytes, password));
        }

        /// <summary>The workbook as the bytes of its file in Office Open XML, of the kind the workbook is of.</summary>
        /// <param name="password">A password the file is encrypted with; it is asked for on opening.</param>
        public byte[] ToArray(string? password = null) => string.IsNullOrEmpty(password) ? Bytes(null) : OfficeCrypto.Encrypt(Bytes(null), password);

        /// <summary>The bytes of the file with another content type of its main part, which tells the kind of file, and without the macros where they do not go with it.</summary>
        byte[] Bytes(string? type, bool macros = true)
        {
            var parts = SavedParts();
            if (type != null && !string.Equals(type, Package.ContentType(part), StringComparison.OrdinalIgnoreCase))
                PackageParts.Retype(Package, parts, part, type);
            if (!macros && Package.FirstRelationship(part, "vbaProject") is { External: false } project)
            {
                foreach (var own in Package.Relationships(project.Target).Where(r => !r.External && Package.Exists(r.Target)))
                    PackageParts.Remove(Package, parts, project.Target, own);
                parts[OpcPackage.RelationshipsPart(project.Target)] = null;
                PackageParts.Remove(Package, parts, part, project);
            }
            using var buffer = new MemoryStream();
            Package.Save(buffer, parts);
            return buffer.ToArray();
        }

        /// <summary>Whether the bytes begin as an XML document of OpenDocument does.</summary>
        static bool IsFlatDocument(byte[] bytes)
        {
            var head = Encoding.UTF8.GetString(bytes, 0, Math.Min(bytes.Length, 4096)).TrimStart('\uFEFF', ' ', '\t', '\r', '\n');
            return head.StartsWith('<') && head.Contains("urn:oasis:names:tc:opendocument:xmlns:office:1.0", StringComparison.Ordinal);
        }
    }
}
