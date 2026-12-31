using System.Text;
using FreeSlate.Opc;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Xls;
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

        /// <summary>A database of OpenDocument (.odb), each of its tables a sheet (see <see cref="Workbook.OpenOdb(byte[], Fonts.FontLocator?)"/>).</summary>
        Database,
    }
}

namespace FreeSlate
{
    public sealed partial class Workbook
    {
        /// <summary>The kind of file the workbook was opened from; Office Open XML for a new one.</summary>
        public WorkbookFormat Format { get; private set; }

        /// <summary>
        /// Opens a workbook from the bytes of its file, whatever its name says: a workbook in Office Open XML, a binary
        /// workbook (.xlsb), one of Excel 97 to 2003 or of an older Excel (.xls), an OpenDocument spreadsheet (.ods, .ots,
        /// .fods) or database (.odb), told apart by what the file begins with and holds. <see cref="Format"/> says which it was. Text files
        /// are opened with <see cref="OpenCsv(byte[], string, CsvOptions?)"/>: nothing in them tells how they are to be read.
        /// </summary>
        /// <param name="fonts">Where its fonts are; the computer's when null (see <see cref="Fonts"/>).</param>
        /// <exception cref="PasswordException">The file needs a password, or the password is wrong.</exception>
        /// <exception cref="InvalidDataException">The file is no workbook of these kinds, or it is damaged.</exception>
        public static Workbook Open(byte[] bytes, string? password = null, Fonts.FontLocator? fonts = null) => Open(bytes, password, "Sheet1", fonts);

        /// <summary>
        /// Opens a spreadsheet of OpenDocument that is encrypted for the holders of OpenPGP keys, as LibreOffice saves one, with one of these
        /// keys; any other workbook opens as Open opens it.
        /// </summary>
        /// <param name="key">The key with its secret part, opened with its passphrase (see <see cref="OpenPgpKey.Open(string, string?)"/>).</param>
        /// <param name="fonts">Where its fonts are; the computer's when null (see <see cref="Fonts"/>).</param>
        /// <exception cref="PasswordException">The file is not encrypted for this key, whose secret part may be missing or locked; or it needs a password.</exception>
        /// <exception cref="InvalidDataException">The file is no workbook, or it is damaged.</exception>
        public static Workbook OpenWithKey(string path, OpenPgpKey key, Fonts.FontLocator? fonts = null)
        {
            ArgumentNullException.ThrowIfNull(path);
            return OpenWithKey(File.ReadAllBytes(path), key, fonts);
        }

        /// <summary>Opens a spreadsheet of OpenDocument that is encrypted for the holders of OpenPGP keys from its bytes; see <see cref="OpenWithKey(string, OpenPgpKey, Fonts.FontLocator?)"/>.</summary>
        /// <exception cref="PasswordException">The file is not encrypted for this key, whose secret part may be missing or locked; or it needs a password.</exception>
        /// <exception cref="InvalidDataException">The file is no workbook, or it is damaged.</exception>
        public static Workbook OpenWithKey(byte[] bytes, OpenPgpKey key, Fonts.FontLocator? fonts = null)
        {
            var plain = Odf.OdfPackage.Unlocked(bytes, key, out var signed);
            var book = Open(plain, null, fonts);
            // Its signatures were made of the file as it was enciphered.
            if (!ReferenceEquals(plain, bytes))
                book.Package.Signed = signed;
            return book;
        }

        /// <summary>Opens a workbook; <paramref name="sheetName"/> is what the sheet of a file is called that is a single sheet and does not name it (Excel 2, 3 and 4).</summary>
        static Workbook Open(byte[] bytes, string? password, string sheetName, Fonts.FontLocator? fonts)
        {
            ArgumentNullException.ThrowIfNull(bytes);
            if (CompoundFile.IsCompoundFile(bytes))
            {
                // A compound file is a workbook of Excel 5.0 to 2003 or holds a package encrypted with a password.
                if (!OpcPackage.IsEncrypted(bytes))
                    return OpenXls(bytes, password, fonts);
                bytes = OpcPackage.Decrypt(bytes, password);
            }
            else if (bytes is not [(byte)'P', (byte)'K', ..])
            {
                // A flat OpenDocument file is one XML document; the older kinds of .xls are record streams without a file around them.
                return Xlsx.Xls.XlsFile.IsRecords(bytes) ? OpenXls(bytes, password, sheetName, fonts)
                    : IsFlatDocument(bytes) ? OpenOds(bytes, password, fonts)
                    : throw new InvalidDataException("The file is no workbook: it is neither a package nor a compound file.");
            }
            if (Odf.OdfPackage.KindIn(bytes) is not Odf.OdfKind.Unknown and var kind)
                return kind == Odf.OdfKind.Database ? OpenOdb(bytes, password, fonts) : OpenOds(bytes, password, fonts);
            var package = OpcPackage.Open(bytes);
            if (XlsbPackage.Is(package))
                return OpenXlsb(bytes, fonts);
            return package.FirstRelationship("/", "officeDocument") == null && package.Exists("/content.xml") ? OpenOds(bytes, password, fonts)
                : new Workbook(package) { Faces = BookFonts.Of(fonts) };
        }

        /// <summary>
        /// Saves the workbook as a file of the kind its name says: .xlsx and .xltx, which hold no macros (the workbook's
        /// stay out of the file, not out of the workbook), .xlsm, .xltm and .xlam, which may, .xlsb, .xls and .xlt, .ods, its
        /// template .ots and .fods, which is one XML document, and the database .odb (<see cref="ToOdb"/>). Any other name gives a file in Office Open XML of the kind the workbook is of.
        /// </summary>
        /// <param name="path">The file.</param>
        /// <param name="password">
        /// A password the file is encrypted with; it is asked for on opening. OpenDocument spreadsheets are encrypted as
        /// LibreOffice does it: Excel opens none that has a password (measured), nor any flat one.
        /// </param>
        /// <exception cref="NotSupportedException">A password for a flat document or a database, whose files have none, or a text or a presentation of OpenDocument.</exception>
        public void Save(string path, string? password = null)
        {
            ArgumentNullException.ThrowIfNull(path);
            File.WriteAllBytes(path, FileOf(Path.GetExtension(path).ToLowerInvariant(), password));
            Saved = true;
        }

        /// <summary>
        /// Saves the workbook as a file of the kind its name says, encrypted and signed. Signed are those of Excel 2007 and later
        /// (.xlsx, .xlsm, .xlsb, templates and add-ins) and of OpenDocument (.ods, .ots, .odb), not those of Excel 97 to 2003 nor
        /// those that are one XML document (.fods); encrypted for the holders of OpenPGP keys are .ods and .ots alone.
        /// </summary>
        /// <exception cref="NotSupportedException">The name says a kind of file that is not signed, or one a workbook cannot be saved as (see <see cref="Save(string, string?)"/>).</exception>
        /// <exception cref="InvalidOperationException">The macros are to be signed, and the file has none; or a recipient's key encrypts nothing, or is no longer good.</exception>
        public void Save(string path, OpenDocumentSecurity security)
        {
            ArgumentNullException.ThrowIfNull(path);
            var ending = Path.GetExtension(path).ToLowerInvariant();
            File.WriteAllBytes(path, Odf.OdfWriter.Of(ending) is { } kind ? Odf.OdfSigner.Secured(security, kind.Flat, (Foreign, Package.Signed), password => FileOf(ending, password)) : PackageSigner.Secured(security, password => FileOf(ending, password)));
            Saved = true;
        }

        /// <summary>The bytes of a file of the kind an ending says (".xlsx").</summary>
        internal byte[] FileOf(string ending, string? password) => ending switch
            {
                ".xlsx" => Encrypted(Bytes("application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml", macros: false), password),
                ".xltx" => Encrypted(Bytes("application/vnd.openxmlformats-officedocument.spreadsheetml.template.main+xml", macros: false), password),
                ".xlsm" => Encrypted(Bytes("application/vnd.ms-excel.sheet.macroEnabled.main+xml"), password),
                ".xltm" => Encrypted(Bytes("application/vnd.ms-excel.template.macroEnabled.main+xml"), password),
                ".xlam" => Encrypted(Bytes("application/vnd.ms-excel.addin.macroEnabled.main+xml"), password),
                ".xlsb" => ToArray(WorkbookFormat.Binary, password),
                ".xls" => ToArray(WorkbookFormat.Excel97, password),
                ".xlt" => XlsWriter.Write(this, password, template: true),
                ".ods" => ToArray(WorkbookFormat.OpenDocument, password),
                ".ots" => InOpenDocument(true, false, password),
                ".fods" => string.IsNullOrEmpty(password) ? InOpenDocument(false, true, null) : throw new NotSupportedException("Flat OpenDocument files are not saved with a password."),
                ".odb" => ToArray(WorkbookFormat.Database, password),
                _ when Odf.OdfWriter.Of(ending) != null => throw new NotSupportedException("A workbook is saved as a spreadsheet or a database of OpenDocument, not as a text, a presentation, a drawing or an object of one."),
                _ => ToArray(password),
            };

        /// <summary>The workbook as the bytes of its file in Office Open XML, of the kind the workbook is of.</summary>
        /// <param name="password">A password the file is encrypted with; it is asked for on opening.</param>
        public byte[] ToArray(string? password = null) => Encrypted(Bytes(null), password);

        /// <summary>The workbook as the bytes of a file of a kind, with its macros where the kind has any.</summary>
        /// <param name="format">The kind; in Office Open XML the one the workbook is of (.xlsx, .xlsm, a template).</param>
        /// <param name="password">A password the file is encrypted with; it is asked for on opening.</param>
        /// <exception cref="NotSupportedException">A password for a database, or a format from before Excel 97, which is read alone.</exception>
        public byte[] ToArray(WorkbookFormat format, string? password = null) => format switch
        {
            WorkbookFormat.OpenXml => ToArray(password),
            WorkbookFormat.Binary => Encrypted(XlsbWriter.Write(this), password),
            WorkbookFormat.Excel97 => XlsWriter.Write(this, password, template: false),
            WorkbookFormat.OpenDocument => InOpenDocument(false, false, password),
            WorkbookFormat.Database => string.IsNullOrEmpty(password) ? ToOdb() : throw new NotSupportedException("OpenDocument databases are not saved with a password."),
            WorkbookFormat.OlderExcel => throw new NotSupportedException("The formats from before Excel 97 are read, not written; WorkbookFormat.Excel97 is the one Excel 97 to 2003 write."),
            _ => throw new ArgumentOutOfRangeException(nameof(format)),
        };

        /// <summary>The workbook as the bytes of a file of a kind, encrypted and signed; only OpenDocument is encrypted for the holders of OpenPGP keys.</summary>
        /// <exception cref="NotSupportedException">A file of Excel 97 to 2003 is to be signed, one of Excel's encrypted for such ones, or a database encrypted.</exception>
        /// <exception cref="InvalidOperationException">The macros are to be signed, and the file has none; or a recipient's key encrypts nothing, or is no longer good.</exception>
        public byte[] ToArray(WorkbookFormat format, OpenDocumentSecurity security) =>
            format is WorkbookFormat.OpenDocument or WorkbookFormat.Database ? Odf.OdfSigner.Secured(security, false, (Foreign, Package.Signed), password => ToArray(format, password)) : PackageSigner.Secured(security, password => ToArray(format, password));

        static byte[] Encrypted(byte[] file, string? password) => string.IsNullOrEmpty(password) ? file : OfficeCrypto.Encrypt(file, password);

        /// <summary>The bytes of the file with another content type of its main part, which tells the kind of file, and without the macros where that holds none.</summary>
        byte[] Bytes(string? type, bool macros = true)
        {
            var parts = LostSheets.Bare(Package.Changes.Replaced, WithHistory(SavedParts(macros)));
            if (type != null && !string.Equals(type, Package.ContentType(part), StringComparison.OrdinalIgnoreCase))
                PackageParts.Retype(Package, parts, part, type);
            using var buffer = new MemoryStream();
            Package.Save(buffer, PackageSignatures.Settled(Package, parts));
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
