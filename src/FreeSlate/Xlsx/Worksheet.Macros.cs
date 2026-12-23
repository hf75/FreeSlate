using System.Xml;
using System.Xml.Linq;
using FreeSlate.Opc;
using FreeSlate.Vba;
using FreeSlate.Xlsx.Editing;

namespace FreeSlate.Xlsx;

// The sheet as macros know it.
public sealed partial class Worksheet
{
    /// <summary>The code name in the sheet's part while its cells are not read, and what the package held when it was looked up: parts can be large.</summary>
    (PackageChanges At, string? Name)? partCodeName;

    /// <summary>
    /// The name macros call the sheet by, which stays when the sheet is renamed ("Sheet1"); null where the file gives none. It is the name of the
    /// module behind the sheet: the two change together, and the code that names it is left as it is, as in Excel.
    /// </summary>
    /// <exception cref="InvalidOperationException">It is no name for a module, or something else has it.</exception>
    public string? CodeName
    {
        get
        {
            if (loaded && HasCells)
                return (string?)SheetSections.Find(this, "sheetPr")?.Attribute("codeName");
            if (Part == null)
                return null;
            var now = Workbook.Package.Changes;
            if (partCodeName is not { } known || !ReferenceEquals(known.At, now))
                partCodeName = known = (now, (string?)Properties(Workbook.Package.ReadBytes(Part))?.Attribute("codeName"));
            return known.Name;
        }
        set
        {
            ArgumentNullException.ThrowIfNull(value);
            if (value == CodeName)
                return;
            if (Part == null || !Workbook.Sheets.Contains(this))
                throw new InvalidOperationException($"The sheet {Name} is not in the workbook.");
            if (Module is { } module)
            {
                module.Name = value;
                return;
            }
            Workbook.CheckCodeName(value, this);
            SetCodeName(value);
        }
    }

    /// <summary>The module behind the sheet, which holds what runs when its cells are changed or selected; null where it has none (<see cref="Workbook.AddMacros"/> gives it one).</summary>
    public VbaModule? Module => Workbook.ModuleOf(CodeName);

    /// <summary>Whether a formula of the sheet was calculated since this was set to false: macros are told which sheets were.</summary>
    internal bool WasCalculated { get; set; }

    internal void SetCodeName(string? name)
    {
        if (name == CodeName)
            return;
        if (HasCells)
        {
            SheetSections.Change(this, "sheetPr", properties => properties.SetAttributeValue("codeName", name));
            return;
        }
        var document = Workbook.Package.ReadXml(Part!);
        var root = document.Root!;
        var properties = root.Element(root.Name.Namespace + "sheetPr");
        if (properties == null)
            root.AddFirst(properties = new XElement(root.Name.Namespace + "sheetPr"));
        properties.SetAttributeValue("codeName", name);
        Workbook.Package.Replace(Part!, PackageParts.Bytes(document));
    }

    /// <summary>The first element of a sheet's part, which says what the sheet is apart from its cells: read without them.</summary>
    static XElement? Properties(byte[] sheet)
    {
        try
        {
            using var reader = XmlReader.Create(new MemoryStream(sheet, false), new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit });
            reader.MoveToContent();
            if (reader.IsEmptyElement)
                return null;
            reader.Read();
            return reader.MoveToContent() == XmlNodeType.Element && reader.LocalName == "sheetPr" ? (XElement)XNode.ReadFrom(reader) : null;
        }
        catch (XmlException)
        {
            return null;
        }
    }
}
