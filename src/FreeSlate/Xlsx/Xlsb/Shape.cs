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

    /// <summary>Reads the element whose first record was read, up to its last.</summary>
    /// <param name="mark">The mark that stood before it.</param>
    public void Read(RecordReader reader, Markup markup, ExchangeContext context, string? mark = null)
    {
        var named = Element.Length > 0;
        if (named)
            markup.Start(Element);
        if (Begin == 0)
        {
            ReadMembers(reader, markup, context, mark);
            if (named)
                markup.End();
            return;
        }
        Read(Fields, reader, markup, context, Marked != 0 ? mark : null);
        if (End != 0)
        {
            ReadChildren(reader, markup, context);
            if (reader.Type == End)
                Read(Last, reader, markup, context, null);
        }
        if (named)
            markup.End();
    }

    void Read(Action<Exchange>? fields, RecordReader reader, Markup markup, ExchangeContext context, string? mark)
    {
        if (fields == null && mark == null)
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
        exchange.Finish();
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
                mark = ReadMark(reader);
                follows = reader.Read();
            }
            if (follows && Known(reader) != null)
                continue;
            reader.Seek(next);
            return;
        }
    }

    /// <summary>Reads what stands between the first and the last record of the element.</summary>
    public void ReadChildren(RecordReader reader, Markup markup, ExchangeContext context)
    {
        string? mark = null;
        var extended = false;
        var pieces = Order == null ? null : new List<(int Place, byte[] Markup)>();
        while (reader.Read() && reader.Type != End)
        {
            switch (reader.Type)
            {
                case Brt.ACBegin:
                    mark = ReadMark(reader) ?? mark;
                    continue;
                case Brt.FRTBegin:
                    var version = reader.Length >= 4 ? reader.Data.I32() : 0;
                    if (!reader.Read())
                        return;
                    if (Known(reader) is { Framed: not 0 } framed)
                    {
                        framed.Read(reader, markup, context, mark);
                        Pass(reader);
                        break;
                    }
                    if (Newer(reader.Type, version) is { } extension)
                    {
                        Put(pieces, markup);
                        if (!extended)
                            markup.Start("extLst");
                        extended = true;
                        extension.ReadExtension(reader, markup, context, mark);
                        break;
                    }
                    context.Diagnostics.Skipped(Element, reader.Type);
                    Pass(reader);
                    break;
                default:
                    if (Known(reader) is { } child)
                    {
                        if (extended)
                            markup.End();
                        extended = false;
                        if (pieces != null && child.Element.Length > 0)
                        {
                            var piece = Markup.Piece();
                            child.Read(reader, piece, context, mark);
                            pieces.Add((Array.IndexOf(Order!, child.local), piece.ToArray()));
                        }
                        else
                            child.Read(reader, markup, context, mark);
                    }
                    else
                        context.Diagnostics.Skipped(Element, reader.Type);
                    break;
            }
            mark = null;
        }
        if (extended)
            markup.End();
        Put(pieces, markup);
    }

    /// <summary>Puts children that were read in the order of their records in that of markup.</summary>
    static void Put(List<(int Place, byte[] Markup)>? pieces, Markup markup)
    {
        if (pieces == null)
            return;
        foreach (var (_, piece) in pieces.OrderBy(p => p.Place))
            markup.Raw(piece);
        pieces.Clear();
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
        {
            Read(reader, markup, context, mark);
            Pass(reader);
        }
        else
        {
            markup.Start(Element);
            do
            {
                if (reader.Type == Brt.ACBegin)
                    mark = ReadMark(reader);
                else if (Known(reader) is { } child)
                {
                    child.Read(reader, markup, context, mark);
                    mark = null;
                }
                else
                    context.Diagnostics.Skipped(Element, reader.Type);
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

    /// <summary>The mark among records that only newer versions read; null where they say something else.</summary>
    public static string? ReadMark(RecordReader reader)
    {
        string? mark = null;
        while (reader.Read() && reader.Type != Brt.ACEnd)
        {
            if (reader.Type == Brt.Uid && reader.Length >= 16)
                mark = new Guid(reader.Bytes[..16]).ToString("B").ToUpperInvariant();
        }
        return mark;
    }
}
