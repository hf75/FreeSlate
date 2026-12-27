using System.Xml;
using System.Xml.Linq;
using FreeSlate.Opc;
using FreeSlate.Vba;

namespace FreeSlate.Xlsx.Xls;

sealed partial class BookWriter
{
    /// <summary>The storages of embedded objects.</summary>
    readonly List<CompoundStorage> embedded = [];

    /// <summary>What the controls of ActiveX keep, one behind the other in a stream for all of them.</summary>
    readonly BiffWriter controls = new();

    /// <summary>Puts the content of embedded objects and controls into the file, in one with a password into the stream that encrypts them.</summary>
    void Storages(CompoundStorage file)
    {
        if (!string.IsNullOrEmpty(password) && seal != null)
        {
            List<(string, byte[], bool)> pieces = [.. embedded.Select(s => (s.Name, s.As(CompoundStorage.RootName).ToArray(), false))];
            if (controls.Length > 0)
                pieces.Add(("Ctls", controls.ToArray(), true));
            if (pieces.Count > 0)
                file.Set(XlsCrypto.Seal.Hidden, seal.Close(pieces));
            return;
        }
        foreach (var storage in embedded)
            file.Add(storage);
        if (controls.Length > 0)
            file.Set("Ctls", controls.ToArray());
    }

    /// <summary>
    /// The storage of an embedded object by its number: a compound file as it is, with the class of its root; a document of
    /// the newer formats, which are packages, as a stream beside one that says which program it belongs to. Null for
    /// content of another kind.
    /// </summary>
    int? Embed(byte[] content)
    {
        CompoundStorage storage;
        var number = embedded.Count + 1;
        var name = $"MBD{number:X8}";
        if (CompoundFile.IsCompoundFile(content))
        {
            try
            {
                storage = CompoundStorage.Read(content).As(name);
                if (storage.ClassId == Guid.Empty)
                    storage.ClassId = ClassOf(storage);
            }
            catch (InvalidDataException)
            {
                return null;
            }
        }
        else if (content is [(byte)'P', (byte)'K', ..])
        {
            if (PackageOf(content) is not { } known)
                return null;
            var (type, words, format) = known;
            storage = new CompoundStorage(name) { ClassId = type };
            storage.Set("Package", content);
            storage.Set("\u0001CompObj", KindOf(Guid.Empty, words, format));
        }
        else
            return null;
        embedded.Add(storage);
        return number;
    }

    /// <summary>
    /// The class of a document of the newer formats as Windows registers it, its name, and the name of its format on the
    /// clipboard. The content says which it is, not the program's id beside it, which may be any word: under the class of
    /// another kind Excel takes the whole drawing out of the sheet, without a message (measured). Null for other packages.
    /// </summary>
    static (Guid Class, string Name, string Format)? PackageOf(byte[] content)
    {
        string type;
        try
        {
            using var package = OpcPackage.Open(content);
            if (package.FirstRelationship("/", "officeDocument") is not { External: false } main)
                return null;
            type = package.ContentType(main.Target);
        }
        catch (Exception e) when (e is InvalidDataException or XmlException or FormatException or NotSupportedException or KeyNotFoundException)
        {
            return null;
        }
        return type.ToLowerInvariant() switch
        {
            "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml" => (new("F4754C9B-64F5-4B40-8AF4-679732AC0607"), "Microsoft Word Document", "MSWordDocx"),
            "application/vnd.ms-word.document.macroenabled.main+xml" => (new("18A06B6B-2F3F-4E2B-A611-52BE631B2D22"), "Microsoft Word Macro-Enabled Document", "MSWordDocx"),
            "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml" => (new("CF4F55F4-8F87-4D47-80BB-5808164BB3F8"), "Microsoft PowerPoint Presentation", "MSPresentation"),
            "application/vnd.ms-powerpoint.presentation.macroenabled.main+xml" => (new("DC020317-E6E2-4A62-B9FA-B3EFE16626F4"), "Microsoft PowerPoint Macro-Enabled Presentation", "MSPresentation"),
            "application/vnd.openxmlformats-officedocument.presentationml.slide.main+xml" => (new("048EB43E-2059-422F-95E0-557DA96038AF"), "Microsoft PowerPoint Slide", "MSPresentation"),
            "application/vnd.ms-powerpoint.slide.macroenabled.main+xml" => (new("3C18EAE4-BC25-4134-B7DF-1ECA1337DDDC"), "Microsoft PowerPoint Macro-Enabled Slide", "MSPresentation"),
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml" => (new("00020830-0000-0000-C000-000000000046"), "Microsoft Excel Worksheet", "ExcelML12"),
            "application/vnd.ms-excel.sheet.macroenabled.main+xml" => (new("00020832-0000-0000-C000-000000000046"), "Microsoft Excel Macro-Enabled Worksheet", "ExcelML12"),
            "application/vnd.ms-excel.sheet.binary.macroenabled.main" => (new("00020833-0000-0000-C000-000000000046"), "Microsoft Excel Binary Worksheet", "ExcelML12"),
            _ => null,
        };
    }

    /// <summary>The class of a compound file that says none: that of the program whose streams it has, as Excel finds it.</summary>
    static Guid ClassOf(CompoundStorage storage)
    {
        bool Has(string name) => storage.Streams.Any(s => string.Equals(s.Name, name, StringComparison.OrdinalIgnoreCase));
        return Has("WordDocument") ? new("00020906-0000-0000-C000-000000000046")
            : Has("Workbook") ? new("00020820-0000-0000-C000-000000000046")
            : Has("Book") ? new("00020810-0000-0000-C000-000000000046")
            : Has("PowerPoint Document") ? new("64818D10-4F9B-11CF-86EA-00AA00B929E8")
            : Guid.Empty;
    }

    /// <summary>What an object is ([MS-OLEDS] 2.3.8 CompObjStream): its class, its name for people, the name of its format.</summary>
    static byte[] KindOf(Guid type, string name, string format)
    {
        var data = new BiffWriter();
        void Text(string text) => data.I32(text.Length + 1).Characters(text, false).U8(0);
        data.U16(1).U16(0xFFFE).U32(0x0A03).I32(-1).Bytes(type.ToByteArray());
        Text(name);
        Text(format);
        // No program's id, and the mark that names in wide letters may follow; none do.
        return data.I32(0).U32(0x71B2_39F4).Zeros(12).ToArray();
    }

    /// <summary>What a part says as texts of a control of Microsoft's forms, as the stream an .xls file has of it; null for one of another program, and one that holds others.</summary>
    byte[]? StreamOf(XElement control, string part)
    {
        try
        {
            return VbaControl.FromPart(control, id => VbaControl.LinkedPart(book.Package, part, id)) is { Kind: not (VbaControlKind.Other or VbaControlKind.Frame or VbaControlKind.MultiPage) } known ? known.ToStream() : null;
        }
        catch (InvalidDataException)
        {
            return null;
        }
    }

    // Embedded objects, controls of ActiveX and pictures of cells.
    sealed partial class SheetArt
    {
        /// <summary>An object of another program, shown by a picture of it.</summary>
        void Embedded(OldObject old, ShapeProperties properties, int id, int flags, in Spot place, string? macro)
        {
            const int KeepsShape = 0x01, IsIcon = 0x08, IsControl = 0x10, InStream = 0x20, IsCamera = 0x80, Loads = 0x200;
            var (shape, element) = (old.Shape, old.Element);
            // What the sheet says of it goes before the older markup, and where it says nothing the size is Excel's to find.
            var facts = element?.Elements().FirstOrDefault(e => e.Name.LocalName is "objectPr" or "controlPr");
            var marks = (facts != null ? Flag(facts, "autoPict", true) : shape.Is("AutoPict")) ? KeepsShape : 0;
            byte[]? formula = null;
            var target = sheet.Part != null && RelationshipId(element) is { } link && owner.book.Package.Relationship(sheet.Part, link) is { External: false } relationship && owner.Exists(relationship.Target)
                ? relationship.Target : null;
            if (element?.Name.LocalName == "oleObject")
            {
                marks |= (Text(element, "dvAspect") == "DVASPECT_ICON" ? IsIcon : 0) | (Flag(element, "autoLoad") ? Loads : 0);
                var kind = Text(element, "progId") ?? "";
                if (target != null && owner.Embed(owner.Bytes(target)) is { } number)
                    formula = Content(kind).I32(number).ToArray();
            }
            else if (element != null && target != null && owner.Root(target) is { } control)
            {
                var type = Guid.TryParse(Text(control, "classid") ?? control.Attributes().FirstOrDefault(a => a.Name.LocalName == "classid")?.Value, out var known) ? known : Guid.Empty;
                var data = RelationshipId(control) is { } content && owner.book.Package.Relationship(target, content) is { External: false } part && owner.Exists(part.Target) ? owner.Bytes(part.Target) : null;
                // One whose part has its properties as texts gets the stream that says the same.
                data ??= owner.StreamOf(control, target);
                if (data != null && data.Length > 0)
                {
                    marks |= IsControl;
                    var (place1, size) = (owner.controls.Length, data.Length);
                    var written = Content(ProgramOf(type));
                    if (CompoundFile.IsCompoundFile(data) && owner.Embed(data) is { } number)
                        written.I32(number);
                    else
                    {
                        marks |= InStream;
                        owner.controls.Bytes(data);
                        written.I32(place1).I32(size);
                    }
                    // No key; then the cell it is linked with and those it takes its entries from.
                    written.I32(0);
                    ShapeWords.ObjectFormula(written, owner.ObjectFormula(Text(facts, "linkedCell"), index));
                    ShapeWords.ObjectFormula(written, owner.ObjectFormula(Text(facts, "listFillRange"), index));
                    formula = written.ToArray();
                }
            }
            else if (shape.Fact("FmlaPict") is { Length: > 0 } cells && owner.ObjectFormula(cells, index) is { } camera)
            {
                marks |= IsCamera;
                var written = new BiffWriter();
                ShapeWords.ObjectFormula(written, camera);
                formula = written.ToArray();
            }
            if (target != null && formula == null)
                owner.Lost(CompatibilityProblem.ObjectContents, CompatibilityLoss.Content, sheet);
            // The number of the picture the object draws itself.
            properties.Set(0x10B, 1);
            var form = shape.Form is > 0 and var said ? said : PictureForm;
            if (form == PictureForm)
                properties.Marks(ShapeMarks, 0x0010_0010);
            Add(id, form, flags | IsObject, properties, place, Known(Picture, shape.Marks, o =>
            {
                o.U16(0x07).U16(2).U16(0xFFFF).U16(0x08).U16(2).U16(marks);
                Macro(o, macro);
                if (formula != null)
                    o.U16(0x09).U16(formula.Length).Bytes(formula);
            }));
        }

        /// <summary>The start of what leads to an object's content ([MS-XLS] 2.5.198.83 PtgTbl, 2.5.202 PictFmlaEmbedInfo): a formula that is none, and the name of the object's program.</summary>
        static BiffWriter Content(string program)
        {
            program = Cut(program, 255);
            var name = new BiffWriter();
            name.U8(0x03).U8(program.Length).U8(0);
            if (program.Length > 0)
                name.Uncounted(program);
            var length = 2 + 4 + 5 + name.Length;
            var output = new BiffWriter();
            return output.U16(length + (length & 1)).U16(5).U32(0).U8(0x02).U32(0).Bytes(name.Written).Zeros(length & 1);
        }

        /// <summary>The id of the program that has a control, by its class ([MS-OFORMS] 1.9, as Windows registers them); empty for one of another program.</summary>
        static string ProgramOf(Guid type) => type.ToString("D").ToUpperInvariant() switch
        {
            "D7053240-CE69-11CD-A777-00DD01143C57" => "Forms.CommandButton.1",
            "4C599241-6926-101B-9992-00000B65C6F9" => "Forms.Image.1",
            "8BD21D10-EC42-11CE-9E0D-00AA006002F3" => "Forms.TextBox.1",
            "8BD21D20-EC42-11CE-9E0D-00AA006002F3" => "Forms.ListBox.1",
            "8BD21D30-EC42-11CE-9E0D-00AA006002F3" => "Forms.ComboBox.1",
            "8BD21D40-EC42-11CE-9E0D-00AA006002F3" => "Forms.CheckBox.1",
            "8BD21D50-EC42-11CE-9E0D-00AA006002F3" => "Forms.OptionButton.1",
            "8BD21D60-EC42-11CE-9E0D-00AA006002F3" => "Forms.ToggleButton.1",
            "978C9E23-D4B0-11CE-BF2D-00AA003F40D0" => "Forms.Label.1",
            "DFD181E0-5E2F-11CE-A449-00AA004A803D" => "Forms.ScrollBar.1",
            "79176FB0-B7F2-11CE-97EF-00AA006D2776" => "Forms.SpinButton.1",
            "6E182020-F460-11CE-9BCD-00AA00608E01" => "Forms.Frame.1",
            "46E31370-3F7A-11CE-BED6-00AA00611080" => "Forms.MultiPage.1",
            "EAE50EB0-4A62-11CE-BED6-00AA00611080" => "Forms.TabStrip.1",
            _ => "",
        };
    }
}
