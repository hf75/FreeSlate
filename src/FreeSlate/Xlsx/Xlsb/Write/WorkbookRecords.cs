using System.Xml.Linq;
using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx.Xlsb;

/// <summary>
/// The workbook's own part as records ([MS-XLSB] 2.1.7.61): its sheets, the tables its formulas refer to, its names,
/// and everything else from its markup by the shapes that describe both. It is written when all formulas are, since
/// they add to the tables.
/// </summary>
sealed class WorkbookRecords
{
    readonly XElement root;
    readonly ExchangeContext context;
    readonly RecordWriter records = new(16384);

    WorkbookRecords(XElement root, ExchangeContext context) => (this.root, this.context) = (root, context);

    /// <summary>The part.</summary>
    /// <param name="root">Its markup.</param>
    /// <param name="names">The records of its names (see <see cref="Names"/>).</param>
    /// <param name="context">What its formulas refer to.</param>
    public static byte[] Write(XElement root, ReadOnlySpan<byte> names, ExchangeContext context)
    {
        var part = new WorkbookRecords(root, context);
        part.Head();
        part.records.Bytes(names);
        part.Tail();
        return part.records.ToArray();
    }

    XElement? Child(string name) => Exchange.Children(root).FirstOrDefault(e => e.Name.LocalName == name);

    void Put(Shape shape, bool always = false)
    {
        var name = shape.Element[(shape.Element.IndexOf(':') + 1)..];
        var any = false;
        foreach (var element in Exchange.Children(root))
        {
            if (element.Name.LocalName != name)
                continue;
            shape.Write(records, element, context);
            any = true;
        }
        if (!any && always)
            shape.Write(records, new XElement(name), context);
    }

    /// <summary>Writes an element whose record only newer versions read.</summary>
    void Alternate(Shape shape, int version)
    {
        if (Child(shape.Element) is not { } element)
            return;
        Shape.Alternate(records, version);
        shape.Write(records, element, context);
        records.Empty(Brt.ACEnd);
    }

    static readonly Shape Sheet = new("sheet", Brt.BundleSh, 0, x =>
    {
        x.Flags(4, "state/32=visible|hidden|veryHidden");
        x.U32("sheetId", null);
        x.NullableText("r:id");
        x.Text("name");
    });

    static readonly Shape Sheets = new("sheets", Brt.BeginBundleShs, Brt.EndBundleShs, null, Sheet);

    void Head()
    {
        records.Empty(Brt.BeginBook);
        Put(WorkbookShapes.FileVersion);
        Put(WorkbookShapes.FileSharing);
        Put(WorkbookShapes.Properties, always: true);
        Alternate(WorkbookShapes.Path, 0xF03);
        Alternate(WorkbookShapes.Revision, 0x1000);
        Put(WorkbookShapes.Protection);
        Put(WorkbookShapes.Windows);
        Put(Sheets, always: true);
        if (Child("functionGroups") is { } groups && groups.Elements().Any(e => e.Name.LocalName == "functionGroup"))
            WorkbookShapes.FunctionGroups.Write(records, groups, context);
        Externals();
    }

    void Tail()
    {
        Put(WorkbookShapes.Calculation);
        Put(WorkbookShapes.VisibleObject);
        Put(WorkbookShapes.CustomViews);
        Put(WorkbookShapes.Caches);
        Put(WorkbookShapes.SmartTags);
        Put(WorkbookShapes.WebPublishing);
        Put(WorkbookShapes.Recovery, always: true);
        Put(WorkbookShapes.WebItems);
        if (Child("extLst") is { } extensions)
            WorkbookShapes.Extensions.WriteExtensions(records, extensions, context);
        records.Empty(Brt.EndBook);
    }

    /// <summary>The workbooks formulas refer to, this one first, and the pairs of sheets references name; a workbook whose formulas stay on their sheets has none.</summary>
    void Externals()
    {
        var tables = context.Tables!;
        if (tables.Places.Count == 0 && tables.Links.Count < 2)
            return;
        // The workbook's own sheets have a link of their own only where a place is on one of them.
        var own = tables.Places.Exists(p => tables.Links[p.Link].Kind == FormulaTables.LinkKind.Own);
        var books = Child("externalReferences")?.Elements().Where(e => e.Name.LocalName == "externalReference").Select(e => Exchange.Attribute(e, "r:id")).ToList() ?? [];
        records.Empty(Brt.BeginExternals);
        foreach (var link in tables.Links)
        {
            switch (link.Kind)
            {
                case FormulaTables.LinkKind.Own:
                    if (own)
                        records.Empty(Brt.SupSelf);
                    break;
                case FormulaTables.LinkKind.AddIn:
                    records.Empty(Brt.SupAddin);
                    foreach (var (name, _) in link.Names)
                        records.Begin(Brt.PlaceholderName).Text(name).End();
                    break;
                default:
                    records.Begin(Brt.SupBookSrc).Text(link.Number <= books.Count ? books[link.Number - 1] ?? "" : "").End();
                    break;
            }
        }
        records.Begin(Brt.ExternSheet).I32(tables.Places.Count);
        foreach (var (link, first, last) in tables.Places)
            records.I32(own ? link : link - 1).I32(first).I32(last);
        records.End();
        records.Empty(Brt.EndExternals);
    }

    // ----------------------------------------------------------------------------------------------------------------
    // Names

    /// <summary>
    /// The functions that can give back several values: a name whose formula calls one is marked, which tells Excel to
    /// calculate it as an array.
    /// </summary>
    static readonly HashSet<string> Several = new(StringComparer.OrdinalIgnoreCase)
    {
        "IF", "CHOOSE", "IFERROR", "IFNA", "IFS", "SWITCH", "INDEX", "ROW", "COLUMN", "TRANSPOSE", "MMULT", "MINVERSE", "MUNIT", "FREQUENCY", "LINEST", "LOGEST", "TREND", "GROWTH",
        "LOOKUP", "HLOOKUP", "VLOOKUP", "XLOOKUP", "MATCH", "MODE.MULT", "LET", "LAMBDA", "ANCHORARRAY", "SEQUENCE", "RANDARRAY", "SORT", "SORTBY", "FILTER", "UNIQUE", "HSTACK", "VSTACK",
        "TOROW", "TOCOL", "WRAPROWS", "WRAPCOLS", "TAKE", "DROP", "EXPAND", "CHOOSEROWS", "CHOOSECOLS", "TEXTSPLIT", "MAP", "REDUCE", "SCAN", "BYROW", "BYCOL", "MAKEARRAY",
    };

    static bool Computes(Node node)
    {
        switch (node)
        {
            case UnaryNode unary:
                return Computes(unary.Operand);
            case PostfixNode postfix:
                return Computes(postfix.Operand);
            case BinaryNode binary:
                return Computes(binary.Left) || Computes(binary.Right);
            case ParenNode paren:
                return Computes(paren.Inner);
            case FunctionNode function:
                // What a function of the user gives back is not known.
                return Several.Contains(Calc.Functions.Plain(function.Name)) || function.Name.StartsWith("_xludf.", StringComparison.OrdinalIgnoreCase) || function.Arguments.Any(Computes);
            case CallNode call:
                return Computes(call.Target) || call.Arguments.Any(Computes);
            default:
                return false;
        }
    }

    /// <summary>
    /// The records of all names: those of the workbook, and behind them what formulas name and nothing defines.
    /// A name's formula may name more of these, so they are written before the part they stand in.
    /// </summary>
    public static byte[] Names(ExchangeContext context)
    {
        var records = new RecordWriter();
        var tables = context.Tables!;
        tables.Stand(null);
        for (var i = 0; i < tables.Names.Count; i++)
        {
            var name = tables.Names[i];
            records.Begin(Brt.Name);
            if (name.Defined is { } defined)
                Defined(records, defined, name.Scope, context);
            else if (name.Kind == FormulaTables.NameKind.Undefined)
                records.I32(0).U8(0).I32(name.Scope).Text(name.Name).I32(0).I32(0).NullableText(null);
            else
            {
                // What a formula calls and an older Excel does not know: a name that is #NAME? there.
                records.I32(name.Kind == FormulaTables.NameKind.Future ? 0x2000B : 0x20019).U8(0).I32(-1).Text(name.Name).I32(2).U8(0x1C).U8(0x1D).I32(0);
                for (var text = 0; text < 5; text++)
                    records.NullableText(null);
            }
            records.End();
        }
        return records.ToArray();
    }

    static void Defined(RecordWriter records, Xlsx.DefinedName name, int scope, ExchangeContext context)
    {
        var markup = name.Markup ?? new XElement("definedName");
        var fields = new Exchange(records, markup, context);
        var parts = name.Parts;
        // Excel's own names stand without what marks them in markup, and are told by a flag.
        var own = name.IsBuiltIn;
        var flags = Exchange.Gather(markup, "- xlm vbProcedure function -2 functionGroupId/9 publishToServer workbookParameter") | (name.Hidden ? 1u : 0) | (own ? 0x20u : 0)
            | (parts != null && Computes(parts.Root) ? 0x10u : 0);
        records.U32((uint)flags).U8((flags & 8) != 0 && fields.Attribute("shortcutKey") is { Length: > 0 } key ? key[0] & 0xFF : 0).I32(scope).Text(own ? name.Name[6..] : name.Name);
        context.Part = "name " + name.Name;
        context.Put(records, name.Text, TokenPlace.Name, 0, 0);
        records.NullableText(name.Comment is { Length: > 0 } comment ? Strings.XString.Decode(comment) : null);
        if ((flags & 8) == 0)
            return;
        fields.NullableText("customMenu");
        fields.NullableText("description");
        fields.NullableText("help");
        fields.NullableText("statusBar");
    }
}
