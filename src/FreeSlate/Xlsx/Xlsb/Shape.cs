using System.Xml.Linq;

namespace FreeSlate.Xlsx.Xlsb;

/// <summary>
/// An element of a part and the records that stand for it: one record, or one that begins it and one that ends it with
/// those of its children between. What the format has no record for is passed over, as Excel passes over it. A part
/// that is described this way is read and written by the same description. An element without records of its own
/// (<see cref="Begin"/> is 0) is stood for by those of its children; a record without an element ("") adds to the one
/// it stands in.
/// </summary>
sealed class Shape
{
    /// <summary>The element, with the prefix it is written with.</summary>
    public readonly string Element;

    /// <summary>The record that begins it, and the one that ends it; 0 where it is one record. One whose children have no record behind them ends with what lets an older Excel pass over all of them.</summary>
    public readonly int Begin, End;

    /// <summary>The fields of the first record.</summary>
    public readonly Action<Exchange>? Fields;

    /// <summary>The elements that may stand in it.</summary>
    public IReadOnlyList<Shape> Children = [];

    /// <summary>The version records before it are marked with that give it a mark of its own (xr:uid); 0 for none.</summary>
    public int Marked;

    /// <summary>The attribute that holds the mark.</summary>
    public string Mark = "xr:uid";

    /// <summary>For what newer versions added: the version its records are marked with, and the address of the extension in markup.</summary>
    public int Version;
    public string? Extension;

    /// <summary>The version of records that let an older Excel pass over the element, though markup has it as any other; 0 for none.</summary>
    public int Framed;

    /// <summary>The names of the children in the order they have in markup, where that of their records is another: <see cref="Children"/> has that one.</summary>
    public string[]? Order;

    /// <summary>The name of the children whose records come first, where those of all others stand in the reverse of their order in markup: what lines that went held is listed from its end.</summary>
    public string? Backwards;

    /// <summary>How the children are written, where not each as its own description says: <see cref="Children"/> are for reading then.</summary>
    public Action<Exchange>? Own;

    /// <summary>The fields of the last record, where the format puts them there.</summary>
    public Action<Exchange>? Last;

    /// <summary>What is written before the first record.</summary>
    public Action<Exchange>? Before;

    /// <summary>What is written after the first record and is no child of the element's own.</summary>
    public Action<Exchange>? Inside;

    /// <summary>Whether an element is one of these, where others have its name.</summary>
    public Func<XElement, bool>? Fits;

    /// <summary>Whether a record is one of these, where another element has the same.</summary>
    public Func<RecordReader, bool>? Meant;

    /// <summary>Gives an element with what the format needs and markup leaves out.</summary>
    public Func<XElement, XElement>? Complete;

    /// <summary>Whether this describes only how the element is written: another reads its record.</summary>
    public bool Written;

    /// <summary>The version of the records that let an older Excel pass over the element's one, where that is no mark of another but says something itself; 0 for none.</summary>
    public int Alone;

    /// <summary>Whether the element is left out of the markup where its record says nothing that is not so without it.</summary>
    public bool Quiet;

    /// <summary>For a record that says more of the element whose record follows it: the attributes it adds to that one.</summary>
    public string[]? Ahead;

    /// <summary>For the root of a part: the prefix its own namespace has in the descriptions of other parts; none for the main one.</summary>
    public string? Space;

    /// <summary>For the root of a part: the prefixes it declares, those of versions an older one may ignore behind a bar.</summary>
    public string? Declares;

    /// <summary>A prefix of its children that nothing around it declares.</summary>
    public string? Uses;

    /// <summary>How the element is read, where its fields and children do not say it: from its first record, which was read, to its last.</summary>
    public Action<RecordReader, Markup, ExchangeContext>? Reading;

    /// <summary>How the element is written, where its fields and children do not say it: all its records.</summary>
    public Action<RecordWriter, XElement, ExchangeContext>? Writing;

    readonly string local;

    public Shape(string element, int begin, int end = 0, Action<Exchange>? fields = null, params Shape[] children)
    {
        (Element, Begin, End, Fields, Children) = (element, begin, end, fields, children);
        local = element[(element.IndexOf(':') + 1)..];
    }

    /// <summary>The same element as an extension: marked with a version, between the records that let an older Excel pass over it.</summary>
    public Shape Of(int version, string extension)
    {
        (Version, Extension) = (version, extension);
        return this;
    }

    // ----------------------------------------------------------------------------------------------------------------
    // Writing

    /// <summary>Writes the records that stand for an element.</summary>
    public void Write(RecordWriter records, XElement element, ExchangeContext context)
    {
        if (Complete != null)
            element = Complete(element);
        if (Writing != null)
        {
            Writing(records, element, context);
            return;
        }
        if (Begin == 0)
        {
            WriteChildren(records, element, context);
            return;
        }
        if (Framed != 0)
            records.Begin(Brt.FRTBegin).I32(Framed).End();
        if (Marked != 0 && element.Attribute(XName.Get("uid", Exchange.Namespace(Mark[..Mark.IndexOf(':')]))) != null)
            WriteMark(records, element, context, Marked, Mark);
        Before?.Invoke(new Exchange(records, element, context));
        records.Begin(Begin);
        Fields?.Invoke(new Exchange(records, element, context));
        records.End();
        Inside?.Invoke(new Exchange(records, element, context));
        if (Own != null)
            Own(new Exchange(records, element, context));
        else if (Children.Count > 0)
            WriteChildren(records, element, context);
        if (End is not (0 or Brt.FRTEnd))
        {
            records.Begin(End);
            Last?.Invoke(new Exchange(records, element, context));
            records.End();
        }
        if (Framed != 0)
            records.Empty(Brt.FRTEnd);
    }

    /// <summary>The mark a version of Excel gives an element, in records an older one passes over.</summary>
    public static void WriteMark(RecordWriter records, XElement element, ExchangeContext context, int version, string attribute)
    {
        Alternate(records, version);
        records.Begin(Brt.Uid);
        new Exchange(records, element, context).Guid(attribute);
        records.End();
        records.Empty(Brt.ACEnd);
    }

    /// <summary>Begins records that only a version of Excel and those after it read.</summary>
    public static void Alternate(RecordWriter records, int version) => records.Begin(Brt.ACBegin).U16(1).U16(version).U16(0x8000).End();

    public void WriteChildren(RecordWriter records, XElement element, ExchangeContext context)
    {
        if (Order != null)
        {
            var given = Exchange.Children(element).ToList();
            foreach (var shape in Children)
            {
                foreach (var child in given)
                {
                    if (Find(child) == shape)
                        shape.Write(records, child, context);
                }
            }
            foreach (var child in given)
            {
                if (child.Name.LocalName == "extLst")
                    WriteExtensions(records, child, context);
            }
            return;
        }
        if (Backwards != null)
        {
            var given = Exchange.Children(element).ToList();
            var others = given.Where(child => child.Name.LocalName != Backwards).Reverse();
            foreach (var child in given.Where(child => child.Name.LocalName == Backwards).Concat(others))
                Find(child)?.Write(records, child, context);
            return;
        }
        foreach (var child in Exchange.Children(element))
        {
            if (child.Name.LocalName == "extLst")
                WriteExtensions(records, child, context);
            else
                Find(child)?.Write(records, child, context);
        }
    }

    /// <summary>Writes what newer versions added to the element, in the order of the format, each between the records that let an older Excel pass over it.</summary>
    public void WriteExtensions(RecordWriter records, XElement list, ExchangeContext context)
    {
        foreach (var shape in Children)
        {
            if (shape.Extension == null)
                continue;
            foreach (var extension in list.Elements())
            {
                if (!string.Equals(shape.Extension, (string?)extension.Attribute("uri"), StringComparison.OrdinalIgnoreCase))
                    continue;
                foreach (var inner in extension.Elements())
                {
                    if (inner.Name.LocalName != shape.local)
                        continue;
                    records.Begin(Brt.FRTBegin).I32(shape.Version).End();
                    shape.Write(records, inner, context);
                    records.Empty(Brt.FRTEnd);
                }
            }
        }
        foreach (var extension in list.Elements())
        {
            if (!Children.Any(s => string.Equals(s.Extension, (string?)extension.Attribute("uri"), StringComparison.OrdinalIgnoreCase)))
                context.Diagnostics.Note(Element, $"left out the extension {extension.Elements().FirstOrDefault()?.Name.LocalName} {(string?)extension.Attribute("uri")}");
        }
    }

    /// <summary>The description of a child; null for one the format has no record for.</summary>
    Shape? Find(XElement child)
    {
        foreach (var shape in Children)
        {
            if (shape.Extension == null && shape.local == child.Name.LocalName && (shape.Fits == null || shape.Fits(child)))
                return shape;
        }
        return null;
    }

    // ----------------------------------------------------------------------------------------------------------------
    // Reading

    const string Main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

    /// <summary>The markup of a part whose root this is; without its records nothing but the root.</summary>
    public byte[] ReadPart(byte[] part, ExchangeContext context)
    {
        var reader = new RecordReader(part);
        var markup = new Markup();
        string? mark = null;
        while (reader.Read())
        {
            // Before the root stands nothing but its mark; what a damaged part has there goes.
            if (reader.Type == Brt.ACBegin)
                mark = ReadAlternate(reader, Markup.Piece(), context);
            else if (Starts(reader.Type))
            {
                Read(reader, markup, context, mark);
                return markup.ToArray();
            }
        }
        Root(markup);
        return markup.ToArray();
    }

    /// <summary>Begins the root of a part with the namespaces it declares.</summary>
    public void Root(Markup markup)
    {
        markup.Start(Element).Attr("xmlns", Space == null ? Main : Exchange.Namespace(Space));
        var lists = Declares!.Split('|');
        foreach (var prefix in lists[0].Split(' ', StringSplitOptions.RemoveEmptyEntries))
            markup.Attr("xmlns:" + prefix, Exchange.Namespace(prefix));
        if (lists.Length < 2)
            return;
        markup.Attr("xmlns:mc", Exchange.Namespace("mc")).Attr("mc:Ignorable", lists[1].Trim());
        foreach (var prefix in lists[1].Split(' ', StringSplitOptions.RemoveEmptyEntries))
            markup.Attr("xmlns:" + prefix, Exchange.Namespace(prefix));
    }

    /// <summary>Reads the element whose first record was read, up to its last.</summary>
    /// <param name="mark">The mark that stood before it.</param>
    public void Read(RecordReader reader, Markup markup, ExchangeContext context, string? mark = null)
    {
        if (Ahead != null)
        {
            ReadAhead(reader, context);
            return;
        }
        if (Reading != null)
        {
            Reading(reader, markup, context);
            return;
        }
        var named = Element.Length > 0;
        if (Declares != null)
            Root(markup);
        else if (named)
            markup.Start(Element, Quiet);
        if (Uses != null)
            markup.Attr("xmlns:" + Uses, Exchange.Namespace(Uses));
        if (Begin == 0)
        {
            ReadMembers(reader, markup, context, mark);
            if (named)
                markup.End();
            return;
        }
        Read(Fields, reader, markup, context, Marked != 0 ? mark : null);
        context.Asides.Clear();
        if (End != 0)
        {
            ReadChildren(reader, markup, context);
            if (reader.Type == End)
                Read(Last, reader, markup, context, null);
        }
        else if (Children.Count > 0)
        {
            // Children of an element that has one record stand behind that one.
            var next = reader.Next;
            if (reader.Read() && Known(reader) != null)
                ReadMembers(reader, markup, context, null);
            else
                reader.Seek(next);
        }
        if (named)
            markup.End();
    }

    void Read(Action<Exchange>? fields, RecordReader reader, Markup markup, ExchangeContext context, string? mark)
    {
        if (fields == null && mark == null && context.Held == null)
            return;
        var exchange = new Exchange(reader.Part, reader.Start, reader.Length, markup, context) { Uid = mark, Reader = reader };
        try
        {
            fields?.Invoke(exchange);
        }
        catch (InvalidDataException e)
        {
            // A record that is cut short says no more than what was read of it.
            context.Diagnostics.Note(Element, e.Message);
        }
        exchange.Marked(Mark);
        if (context.Held is { } held)
        {
            foreach (var (name, value) in held)
                markup.Attr(name, value);
            context.Held = null;
        }
        exchange.Finish();
    }

    /// <summary>Reads a record that says more of the element whose record follows: what it adds to that one is kept for it.</summary>
    void ReadAhead(RecordReader reader, ExchangeContext context)
    {
        var piece = Markup.Piece().Start("ahead");
        Read(Fields, reader, piece, context, null);
        var element = XElement.Parse(System.Text.Encoding.UTF8.GetString(piece.ToArray()));
        context.Held = [.. Ahead!.Where(name => element.Attribute(name) != null).Select(name => (name, element.Attribute(name)!.Value))];
    }

    /// <summary>Reads the children that stand for an element without records of its own: from the one whose first record was read as many as follow each other.</summary>
    void ReadMembers(RecordReader reader, Markup markup, ExchangeContext context, string? mark)
    {
        while (Known(reader) is { } child)
        {
            child.Read(reader, markup, context, mark);
            mark = null;
            var next = reader.Next;
            var follows = reader.Read();
            if (follows && reader.Type == Brt.ACBegin)
            {
                mark = ReadAlternate(reader, markup, context);
                follows = reader.Read();
            }
            if (follows && Known(reader) != null)
                continue;
            context.Asides.Clear();
            reader.Seek(next);
            return;
        }
    }

    /// <summary>Reads what stands between the first and the last record of the element. What newer versions added comes last in markup.</summary>
    public void ReadChildren(RecordReader reader, Markup markup, ExchangeContext context)
    {
        string? mark = null;
        Markup? extensions = null;
        var pieces = Order == null && Backwards == null ? null : new List<(int Place, byte[] Markup)>();
        while (reader.Read() && reader.Type != End)
        {
            switch (reader.Type)
            {
                case Brt.ACBegin:
                    mark = ReadAlternate(reader, markup, context) ?? mark;
                    continue;
                case Brt.FRTBegin:
                    var version = reader.Length >= 4 ? reader.Data.I32() : 0;
                    if (!reader.Read())
                        break;
                    if (Known(reader) is { Framed: not 0 } framed)
                        framed.Read(reader, markup, context, mark);
                    else if (Newer(reader.Type, version) is { } extension)
                        extension.ReadExtension(reader, extensions ??= Markup.Piece().Start("extLst"), context, mark);
                    else if (reader.Type != Brt.FRTEnd)
                        context.Diagnostics.Skipped(Element, reader.Type);
                    Pass(reader);
                    break;
                default:
                    if (Known(reader) is not { } child)
                        context.Diagnostics.Skipped(Element, reader.Type);
                    else if (pieces != null && child.Element.Length > 0)
                    {
                        var piece = Markup.Piece();
                        child.Read(reader, piece, context, mark);
                        pieces.Add((Order != null ? Array.IndexOf(Order, child.local) : child.local == Backwards ? int.MinValue : -pieces.Count, piece.ToArray()));
                    }
                    else
                        child.Read(reader, markup, context, mark);
                    break;
            }
            mark = null;
            context.Asides.Clear();
        }
        if (Declares != null)
            context.Mark = mark;
        // Children that were read in the order of their records in that of markup.
        foreach (var (_, piece) in pieces?.OrderBy(p => p.Place) ?? Enumerable.Empty<(int, byte[])>())
            markup.Raw(piece);
        if (extensions != null)
            markup.Raw(extensions.ToArray());
    }

    /// <summary>What begins with a record; null for none that is known.</summary>
    Shape? Known(RecordReader reader)
    {
        foreach (var child in Children)
        {
            if (!child.Written && child.Extension == null && child.Starts(reader.Type) && (child.Meant == null || child.Meant(reader)))
                return child;
        }
        return null;
    }

    /// <summary>What newer versions added and begins with a record; the version tells those apart that have the same.</summary>
    public Shape? Newer(int type, int version)
    {
        Shape? found = null;
        foreach (var child in Children)
        {
            if (child.Written || child.Extension == null || !child.Starts(type))
                continue;
            if (child.Version == version)
                return child;
            found ??= child;
        }
        return found;
    }

    /// <summary>Whether a record begins this.</summary>
    public bool Starts(int type) => Begin == type || Begin == 0 && Children.Any(c => c.Begin == type);

    /// <summary>Reads what stands between the records that let an older Excel pass over it, from its first record on, as an extension of markup.</summary>
    public void ReadExtension(RecordReader reader, Markup markup, ExchangeContext context, string? mark = null)
    {
        markup.Start("ext").Attr("uri", Extension);
        if (Element.IndexOf(':') is > 0 and var colon)
            markup.Attr("xmlns:" + Element[..colon], Exchange.Namespace(Element[..colon]));
        if (Begin != 0)
            Read(reader, markup, context, mark);
        else
        {
            markup.Start(Element);
            do
            {
                if (reader.Type == Brt.ACBegin)
                {
                    mark = ReadAlternate(reader, markup, context);
                    continue;
                }
                if (Known(reader) is { } child)
                    child.Read(reader, markup, context, mark);
                else
                    context.Diagnostics.Skipped(Element, reader.Type);
                mark = null;
                context.Asides.Clear();
            }
            while (reader.Read() && reader.Type != Brt.FRTEnd);
            markup.End();
        }
        markup.End();
    }

    /// <summary>Passes over what is left of records an older Excel does not know.</summary>
    public static void Pass(RecordReader reader)
    {
        while (reader.Type != Brt.FRTEnd && reader.Read())
        {
        }
    }

    /// <summary>
    /// Reads records that only newer versions read: the mark of the element that follows, which is given back (none where
    /// it is all zeros), elements that stand there alone, and what else is said of the one that follows, which the
    /// context keeps for its fields.
    /// </summary>
    string? ReadAlternate(RecordReader reader, Markup markup, ExchangeContext context)
    {
        string? mark = null;
        while (reader.Read() && reader.Type != Brt.ACEnd)
        {
            if (reader.Type == Brt.Uid)
            {
                if (reader.Length >= 16 && new Guid(reader.Bytes[..16]) is var guid && guid != Guid.Empty)
                    mark = guid.ToString("B").ToUpperInvariant();
            }
            else if (Known(reader) is { Alone: not 0 } alone)
                alone.Read(reader, markup, context);
            else
                context.Asides.Add((reader.Type, reader.Bytes.ToArray()));
        }
        return mark;
    }
}
