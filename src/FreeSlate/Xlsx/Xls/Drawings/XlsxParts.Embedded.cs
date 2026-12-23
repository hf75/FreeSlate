using System.Buffers.Binary;
using System.Globalization;
using System.IO.Compression;
using System.Text;
using FreeSlate.Opc;

namespace FreeSlate.Xlsx.Xls;

sealed partial class XlsxParts
{
    int embeddings;

    sealed partial class XlsxSheet
    {
        /// <summary>An object of another program in the workbook: a document with a picture of it.</summary>
        /// <param name="Program">What its program calls it.</param>
        /// <param name="Extension">What kind of file it is.</param>
        /// <param name="Package">Whether it is a package (a file of Office 2007 or later), and no compound file.</param>
        /// <param name="Data">What the older drawing says of it alone.</param>
        sealed record EmbeddedObject(string Program, byte[] Bytes, string Extension, string ContentType, bool Package, int Flags, int Format, string Data);

        readonly Dictionary<ArtShape, EmbeddedObject?> embedded = [];

        /// <summary>
        /// The object a picture shows, or null where it is a picture alone: also one that is tied to a file outside, and a
        /// control that runs a program of its own, which stay as the pictures they show.
        /// </summary>
        EmbeddedObject? Embedded(ArtShape shape)
        {
            if (!embedded.TryGetValue(shape, out var found))
            {
                try
                {
                    found = (shape.Flags & 0x10) != 0 ? Embedding(shape.Object!) : null;
                }
                catch (InvalidDataException)
                {
                    // Its storage is damaged: the picture stays.
                }
                embedded[shape] = found;
            }
            return found;
        }

        /// <summary>The object of a picture's source ([MS-XLS] 2.5.153): a token that stands for it, the name of its class, the number of its storage.</summary>
        EmbeddedObject? Embedding(XlsObject o)
        {
            if (o.Part(0x09) is not { Length: >= 16 } part)
                return null;
            int size = BinaryPrimitives.ReadUInt16LittleEndian(part), tokens = BinaryPrimitives.ReadUInt16LittleEndian(part.AsSpan(2)) & 0x7FFF;
            var flags = o.Part(0x08) is { Length: >= 2 } own ? BinaryPrimitives.ReadUInt16LittleEndian(own) : 0;
            if (tokens < 5 || part[8] != 0x02 || (flags & 0x10) != 0 || 2 + size + 4 > part.Length || 8 + tokens + 4 > 2 + size || part[8 + tokens] != 0x03)
                return null;
            int length = part[9 + tokens], at = 12 + tokens;
            var wide = (part[11 + tokens] & 1) != 0;
            if (at + (wide ? length * 2 : length) > part.Length)
                return null;
            var program = wide ? Encoding.Unicode.GetString(part, at, length * 2) : Encoding.Latin1.GetString(part, at, length);
            var number = BinaryPrimitives.ReadUInt32LittleEndian(part.AsSpan(2 + size));
            if (owner.book.Storage?.Invoke("MBD" + number.ToString("X8", CultureInfo.InvariantCulture)) is not { } storage)
                return null;
            // The file need not name the class; the object does itself.
            if (length == 0)
                program = Program(storage);

            var format = o.Part(0x07) is { Length: >= 2 } clipboard ? BinaryPrimitives.ReadUInt16LittleEndian(clipboard) : 0xFFFF;
            var data = new StringBuilder();
            data.Append(format == 9 ? "<x:CF>Bitmap</x:CF>" : "<x:CF>Pict</x:CF>");
            if ((flags & 1) != 0)
                data.Append("<x:AutoPict/>");
            if ((flags & 2) != 0)
                data.Append("<x:DDE/>");
            if (storage.Stream("Package") is { } package && Kind(package) is { } kind)
                return new EmbeddedObject(program, package, kind.Extension, kind.ContentType, true, flags, format, data.ToString());
            // Files of their programs are the documents of Word 97, Excel 97 and PowerPoint 97 alone, by their class; a chart of
            // Graph or a single slide, whose streams have the same names, is an object like any other, and Excel refuses a
            // package that says otherwise (measured).
            var (extension, type) = storage.ClassId switch
            {
                var id when id == wordDocument => ("doc", "application/msword"),
                var id when id == excelSheet => ("xls", "application/vnd.ms-excel"),
                var id when id == powerPointShow => ("ppt", "application/vnd.ms-powerpoint"),
                _ => ("bin", "application/vnd.openxmlformats-officedocument.oleObject"),
            };
            return new EmbeddedObject(program, storage.As(CompoundStorage.RootName).ToArray(), extension, type, false, flags, format, data.ToString());
        }

        /// <summary>The classes of the programs' documents ("Word.Document.8", "Excel.Sheet.8", "PowerPoint.Show.8").</summary>
        static readonly Guid wordDocument = new("00020906-0000-0000-c000-000000000046"), excelSheet = new("00020820-0000-0000-c000-000000000046"), powerPointShow = new("64818d10-4f9b-11cf-86ea-00aa00b929e8");

        /// <summary>The class an object names itself ([MS-OLEDS] 2.3.8): after a head of 28 bytes the third of its texts, each behind its length.</summary>
        static string Program(CompoundStorage storage)
        {
            var data = storage.Stream("\u0001CompObj") ?? [];
            var at = 28;
            for (var i = 0; i < 3 && at + 4 <= data.Length; i++)
            {
                var length = BinaryPrimitives.ReadUInt32LittleEndian(data.AsSpan(at));
                at += 4;
                // In place of its format's name the second may have the format's number.
                if (i == 1 && length >= 0xFFFFFFFE)
                    length = 4;
                if (length > data.Length - at)
                    break;
                if (i == 2)
                    return Encoding.Latin1.GetString(data, at, (int)length).TrimEnd('\0');
                at += (int)length;
            }
            return "";
        }

        /// <summary>What a package holds, by the folder of its main part and whether it has macros; null for none of Office's.</summary>
        static (string Extension, string ContentType)? Kind(byte[] package)
        {
            try
            {
                using var zip = new ZipArchive(new MemoryStream(package), ZipArchiveMode.Read);
                const string open = "application/vnd.openxmlformats-officedocument.";
                foreach (var entry in zip.Entries)
                {
                    switch (entry.FullName)
                    {
                        case "word/document.xml":
                            return zip.GetEntry("word/vbaProject.bin") != null ? ("docm", "application/vnd.ms-word.document.macroEnabled.12") : ("docx", open + "wordprocessingml.document");
                        case "xl/workbook.xml":
                            return zip.GetEntry("xl/vbaProject.bin") != null ? ("xlsm", "application/vnd.ms-excel.sheet.macroEnabled.12") : ("xlsx", open + "spreadsheetml.sheet");
                        case "xl/workbook.bin":
                            return ("xlsb", "application/vnd.ms-excel.sheet.binary.macroEnabled.12");
                        case "ppt/presentation.xml":
                            return zip.GetEntry("ppt/vbaProject.bin") != null ? ("pptm", "application/vnd.ms-powerpoint.presentation.macroEnabled.12") : ("pptx", open + "presentationml.presentation");
                    }
                }
            }
            catch (InvalidDataException)
            {
            }
            return null;
        }

        /// <summary>The embedded objects of the sheet, each with its file; the element of the sheet's part, or nothing.</summary>
        string EmbeddedObjects()
        {
            var markup = new StringBuilder();
            ShapeMarkup? shapes = null;
            foreach (var shape in Shapes)
            {
                if (shape.Anchor is not { } anchor || RoleOf(shape) != Role.Embedded || Embedded(shape) is not { } embedded)
                    continue;
                shapes ??= new ShapeMarkup(owner, index, "xdr", Relationship);
                var name = "object" + (++owner.embeddings).ToString(CultureInfo.InvariantCulture) + "." + embedded.Extension;
                owner.Entry("xl/embeddings/" + name, embedded.Bytes);
                // Printer settings have the same extension as objects of unknown programs, and its type.
                if (embedded.Extension == "bin")
                    owner.Override("/xl/embeddings/" + name, embedded.ContentType);
                else if (owner.mediaKinds.Add(embedded.Extension))
                    owner.types.Append("<Default Extension=\"").Append(embedded.Extension).Append("\" ContentType=\"").Append(embedded.ContentType).Append("\"/>");
                var id = Relationship(OfficeRelationships + (embedded.Package ? "/package" : "/oleObject"), "../embeddings/" + name);
                var head = "<oleObject progId=\"" + XmlOut.Escape(embedded.Program, attribute: true) + "\"" + ((embedded.Flags & 8) != 0 ? " dvAspect=\"DVASPECT_ICON\"" : "")
                    + " shapeId=\"" + shape.Id.ToString(CultureInfo.InvariantCulture) + "\" r:id=\"" + id + "\"";
                if (shapes.Shown(shape) is not { } picture)
                {
                    markup.Append(head).Append("/>");
                    continue;
                }
                markup.Append("<mc:AlternateContent><mc:Choice Requires=\"x14\">").Append(head).Append("><objectPr").Append(ObjectFlags(shape.Object!))
                    .Append((embedded.Flags & 1) == 0 ? " autoPict=\"0\"" : "").Append(Described(shape)).Append((embedded.Flags & 2) != 0 ? " dde=\"1\"" : "").Append(" r:id=\"").Append(picture).Append("\">")
                    .Append(Placed(anchor)).Append("</objectPr></oleObject></mc:Choice><mc:Fallback>").Append(head).Append("/></mc:Fallback></mc:AlternateContent>");
            }
            return markup.Length == 0 ? "" : "<oleObjects" + ObjectNamespaces + ">" + markup + "</oleObjects>";
        }
    }
}
