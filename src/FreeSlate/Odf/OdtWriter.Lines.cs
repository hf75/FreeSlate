using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Docx;
using FreeSlate.Docx.Layout;
using FreeSlate.Equations;

namespace FreeSlate.Odf;

// What stands in the lines of a paragraph.
sealed partial class OdtWriter
{
    readonly Dictionary<(OdfSaid Ground, OdfSaid Said, string? Style, bool Master), string?> spans = [];

    /// <summary>What the styles of spans that have no name of their own say, with the named ones they stand on.</summary>
    readonly Dictionary<(string Name, bool Master), OdfSaid> spoken = [];

    sealed partial class Flow
    {
        /// <summary>A paragraph while its lines are written.</summary>
        sealed class Line
        {
            readonly Flow flow;
            readonly Func<XElement> begun;

            /// <summary>What nodes are put into now: the paragraph, or a link or a control in it.</summary>
            XElement holder;

            /// <summary>The style of letters of the link the text stands in.</summary>
            string? linked;
            readonly Stack<(OdfSaid Ground, string? Linked)> grounds = new();

            /// <summary>Whether the last thing written was a blank: more of them, and those at the beginning, have to be said.</summary>
            bool spaced = true;

            /// <summary>The page or column that begins before what comes next.</summary>
            string? broken;

            public Line(Flow flow, Look look, Func<XElement> begun, bool quiet = false)
            {
                (this.flow, this.begun, Look, StyleId, Ground, Quiet) = (flow, begun, look, look.StyleId, look.Mark, quiet);
                holder = begun();
                Pieces.Add((holder, null));
            }

            public Look Look { get; }

            /// <summary>The style of paragraphs whose letters the text has: of several that run on in one each part has its own.</summary>
            public string? StyleId { get; set; }

            /// <summary>Whether runs from right to left stand in it, or it runs so itself.</summary>
            public bool Turns { get; init; }

            /// <summary>The letters what follows is said against: those of the paragraph's end, and of a link.</summary>
            public OdfSaid Ground { get; private set; }

            /// <summary>Whether it holds text that was taken away: it begins and ends no changes.</summary>
            public bool Quiet { get; }

            /// <summary>How the paragraph is aligned for the formula that stands in it alone.</summary>
            public string? Aligned { get; set; }

            /// <summary>The paragraph, in as many pieces as pages or columns begin in it.</summary>
            public List<(XElement Piece, string? Kind)> Pieces { get; } = [];
            public XElement Paragraph => Pieces[^1].Piece;

            /// <summary>Whether the last piece shows anything yet.</summary>
            public bool Shows { get; private set; }

            /// <summary>The break the paragraph begins with, and the one it leaves to what follows it.</summary>
            public string? Begins { get; private set; }
            public string? Left { get; private set; }

            /// <summary>The tab stops its tabs to places of their own call for, in place of its others.</summary>
            public List<TabStop>? Stops { get; set; }

            public XElement Holder => holder;

            /// <summary>The style for letters of a look; null for those that look like the ground.</summary>
            /// <param name="character">The style of letters they name.</param>
            public string? SpanOf(OdfSaid said, string? character)
            {
                if (character == linked)
                    character = null;
                var writer = flow.writer;
                var key = (Ground, said, character, writer.output.OnMaster);
                if (writer.spans.TryGetValue(key, out var known))
                    return known;
                string? result;
                if (character != null && writer.letters.TryGetValue(character, out var named))
                {
                    var apart = said.Less(Ground.With(named.Said));
                    var less = apart.Element(Style("text-properties"));
                    result = less == null ? named.Name : writer.output.Styles.Style("text", new XAttribute(Style("parent-style-name"), named.Name), less);
                    if (less != null)
                        writer.spoken[(result, writer.output.OnMaster)] = named.Said.With(apart);
                }
                else
                {
                    var apart = said.Where(part => part != "hyphens").Less(Ground);
                    var less = apart.Element(Style("text-properties"));
                    result = less == null ? null : writer.output.Styles.Style("text", less);
                    if (result != null)
                        writer.spoken[(result, writer.output.OnMaster)] = apart;
                }
                return writer.spans[key] = result;
            }

            public void Say(string text, string? style)
            {
                if (text.Length > 0)
                    Put(style, OdfTextWriter.Written(text, ref spaced));
            }

            /// <summary>Puts something to be seen into the text.</summary>
            public void Put(string? style, IEnumerable<XNode> nodes)
            {
                Begin();
                if (style == null)
                    holder.Add(nodes);
                else if (holder.LastNode is XElement last && last.Name == Text("span") && (string?)last.Attribute(Text("style-name")) == style)
                    last.Add(nodes);
                else
                    holder.Add(new XElement(Text("span"), new XAttribute(Text("style-name"), style), nodes));
                Shows = true;
            }

            /// <summary>Puts one element into the text; a blank behind it has to be said.</summary>
            public void Put(string? style, XElement element)
            {
                Put(style, (IEnumerable<XNode>)[element]);
                spaced = true;
            }

            /// <summary>Puts something nobody sees where the text has come to: a mark, a change's end.</summary>
            public void Note(XElement mark) => holder.Add(mark);

            /// <summary>Puts something that stands beside the text at the paragraph.</summary>
            public void Stand(XElement frame)
            {
                Begin();
                holder.Add(frame);
            }

            void Begin()
            {
                if (broken != null)
                    Split();
                if (!Quiet)
                    flow.Turn(this);
            }

            /// <summary>Opens an element the text goes on in.</summary>
            public void Open(XElement wrapper)
            {
                Begin();
                holder.Add(wrapper);
                holder = wrapper;
            }

            public void Close()
            {
                if (holder != Paragraph && holder.Parent != null)
                    holder = holder.Parent;
            }

            /// <summary>Opens a link, whose own style of letters stands below those of its text.</summary>
            public void OpenLink(string href, string? title, string? frame, string? character)
            {
                var named = character != null && flow.writer.letters.TryGetValue(character, out var known) ? known : ((string Name, OdfSaid Said)?)null;
                var style = named?.Name ?? Neutral;
                Open(new XElement(Text("a"), new XAttribute(OdfNs.XLink + "type", "simple"), new XAttribute(OdfNs.XLink + "href", href), title is { Length: > 0 } ? new XAttribute(OdfNs.Office + "title", title) : null,
                    frame is { Length: > 0 } ? new XAttribute(OdfNs.Office + "target-frame-name", frame) : null, new XAttribute(Text("style-name"), style), new XAttribute(Text("visited-style-name"), style)));
                grounds.Push((Ground, linked));
                if (named is var (_, said))
                    (Ground, linked) = (Ground.With(said), character);
            }

            public void CloseLink()
            {
                Close();
                if (grounds.TryPop(out var before))
                    (Ground, linked) = before;
            }

            /// <summary>What comes next begins a page or a column.</summary>
            public void Break(string kind)
            {
                if (Quiet)
                    return;
                if (broken != null)
                    Split();
                broken = kind;
            }

            /// <summary>Goes on in another paragraph of the text that was taken away.</summary>
            public XElement Next()
            {
                holder = begun();
                Pieces.Add((holder, null));
                spaced = true;
                return holder;
            }

            void Split()
            {
                var kind = broken!;
                broken = null;
                if (!Shows && Pieces.Count == 1 && Begins == null)
                {
                    Begins = kind;
                    return;
                }
                var chain = new List<XElement>();
                for (var e = holder; e != Paragraph; e = e.Parent!)
                    chain.Insert(0, e);
                holder = begun();
                Pieces.Add((holder, kind));
                foreach (var wrapper in chain)
                {
                    var copy = new XElement(wrapper.Name, wrapper.Attributes());
                    holder.Add(copy);
                    holder = copy;
                }
                (spaced, Shows) = (true, false);
            }

            /// <summary>Ends the paragraph: a page that begins after all of it begins with what follows, but where its end goes along.</summary>
            public void End()
            {
                holder = Paragraph;
                if (broken == null)
                    return;
                if (broken == "column" || flow.writer.context.Profile.SplitPageBreak)
                    Split();
                else
                    (Left, broken) = (broken, null);
            }

            /// <summary>Whether a blank that comes now has to be said.</summary>
            public void Spaced() => spaced = true;
        }

        /// <summary>The direction the text is told to run in, whatever its letters: the sign that says so and the one that ends it.</summary>
        static (string Sign, string End) Direction(string name, string? to) => ((name, to) switch { ("bdo", "rtl") => "\u202E", ("bdo", _) => "\u202D", (_, "rtl") => "\u202B", _ => "\u202A" }, "\u202C");

        void Inlines(IEnumerable<XElement> elements, Line line)
        {
            foreach (var e in elements)
            {
                if (e.Name.Namespace == MathLayout.M)
                {
                    if (e.Name.LocalName is "oMath" or "oMathPara")
                        Formula(e, line, display: false);
                    continue;
                }
                if (e.Name.Namespace != W)
                    continue;
                switch (e.Name.LocalName)
                {
                    case "r":
                        Run(e, line);
                        break;
                    case "br":
                        Run(new XElement(W + "r", new XElement(e)), line);
                        break;
                    case "hyperlink":
                    {
                        var target = (string?)e.Attribute(Target) ?? (e.Attr(Wml.R + "id") is { } id && writer.context.Package.Relationship(Part, id) is { External: true } relationship ? relationship.Target : null);
                        if (e.Attr("anchor") is { } bookmark)
                            target += "#" + bookmark;
                        if (target == null || Instructing)
                        {
                            Inlines(e.Elements(), line);
                            break;
                        }
                        line.OpenLink(Address(target), e.Attr("tooltip"), e.Attr("tgtFrame"), LinkStyle(e.Descendants(W + "r")));
                        Inlines(e.Elements(), line);
                        line.CloseLink();
                        break;
                    }
                    case "bookmarkStart" or "bookmarkEnd" or "commentRangeStart" or "commentRangeEnd":
                        Mark(e, line);
                        break;
                    case "ins" or "moveTo":
                    {
                        var before = inserted;
                        inserted = ChangeOf("insertion", e);
                        Inlines(e.Elements(), line);
                        inserted = before;
                        break;
                    }
                    case "del" or "moveFrom":
                        Deleted(e, line);
                        break;
                    case "smartTag" or "customXml":
                        Inlines(e.Elements(), line);
                        break;
                    case "bdo" or "dir":
                    {
                        var (sign, end) = Direction(e.Name.LocalName, e.Val());
                        line.Put(null, (IEnumerable<XNode>)[new XText(sign)]);
                        Inlines(e.Elements(), line);
                        line.Put(null, (IEnumerable<XNode>)[new XText(end)]);
                        break;
                    }
                    case "fldSimple":
                    {
                        var run = e.Descendants(W + "r").FirstOrDefault();
                        BeginField(null, line);
                        fields.Peek().Code.Append(e.Attr("instr"));
                        fields.Peek().Properties ??= run.Child("rPr");
                        BeginResult(line);
                        Inlines(e.Elements(), line);
                        EndField(line, run.Child("rPr"));
                        break;
                    }
                    case "sdt" when e.Child("sdtContent") is { } content:
                        Control(e, content, line);
                        break;
                }
            }
        }

        /// <summary>The style of letters most of a link's text has.</summary>
        static string? LinkStyle(IEnumerable<XElement> runs) => runs.Select(r => r.Child("rPr").Child("rStyle").Val()).GroupBy(s => s).OrderByDescending(g => g.Count()).FirstOrDefault()?.Key;

        /// <summary>Where a link leads in the words of OpenDocument: a file beside the document stands outside its package.</summary>
        internal static string Address(string target)
        {
            if (target.StartsWith('#') || target.Length == 0)
                return target;
            target = target.Replace('\\', '/').Replace(" ", "%20", StringComparison.Ordinal);
            if (target.StartsWith("//", StringComparison.Ordinal))
                return "file:" + target;
            if (target.Length > 1 && target[1] == ':' && char.IsAsciiLetter(target[0]))
                return "file:///" + target;
            return target.IndexOf(':', StringComparison.Ordinal) is > 1 and var colon && target[..colon].All(c => char.IsAsciiLetterOrDigit(c) || c is '+' or '-' or '.') ? target : "../" + target;
        }

        void Run(XElement r, Line line)
        {
            if (signs.Contains(r))
                return;
            var properties = r.Child("rPr");
            var (format, said) = writer.LooksOf(line.StyleId, properties, tableRun);
            if (line.Turns || format.RightToLeft == true)
                said = writer.Turned(said, format, r, line.Look.Format.Bidi == true, o => writer.LooksOf(line.StyleId, o.Child("rPr"), tableRun).Format.RightToLeft == true);
            var character = properties.Child("rStyle").Val();
            var hidden = format.Vanish == true;
            string? style = null;
            var known = false;
            string? Look()
            {
                if (!known)
                    (style, known) = (line.SpanOf(said, character), true);
                return style;
            }
            var before = reformatted;
            if (properties.Child("rPrChange") is { } change)
                reformatted = ChangeOf("format-change", change);
            foreach (var e in r.Elements())
            {
                if (e.Name.Namespace != W)
                    continue;
                if (Instructing && e.Name.LocalName is not ("fldChar" or "instrText" or "delInstrText" or "t"))
                    continue;
                switch (e.Name.LocalName)
                {
                    case "fldChar":
                        switch (e.Attr("fldCharType"))
                        {
                            case "begin" when !writer.reader.Unclosed(e):
                                BeginField(e, line);
                                break;
                            case "separate" when fields.Count > 0 && !fields.Peek().InResult:
                                BeginResult(line);
                                break;
                            case "end" when fields.Count > 0:
                                EndField(line, properties);
                                break;
                        }
                        break;
                    case "instrText" or "delInstrText" or "t" when Instructing:
                        Gather(e.Value, properties);
                        break;
                    case "instrText" when fields.Count > 0:
                        line.Say(e.Value, Look());
                        break;
                    case "t" or "delText":
                        line.Say(ModelReader.Text(e).Replace("\r\n", " ").Replace('\r', ' ').Replace('\n', ' '), Look());
                        break;
                    case "tab" when !hidden:
                        line.Put(Look(), new XElement(Text("tab")));
                        break;
                    case "ptab" when !hidden:
                        Positional(e, line);
                        line.Put(Look(), new XElement(Text("tab")));
                        break;
                    case "br" when !hidden:
                    {
                        var type = e.Attr("type");
                        if (type is "page" or "column")
                        {
                            if (Kind == FlowKind.Body && !(type == "page" && unseen))
                                line.Break(type);
                            else if (Kind is not (FlowKind.Body or FlowKind.Cell))
                                line.Put(Look(), new XElement(Text("line-break")));
                            break;
                        }
                        line.Put(Look(), new XElement(Text("line-break"), e.Attr("clear") is ("left" or "right" or "all") and var clear ? new XAttribute(Loext("clear"), clear) : null));
                        break;
                    }
                    case "cr" when !hidden:
                        line.Put(Look(), new XElement(Text("line-break")));
                        break;
                    case "noBreakHyphen":
                        line.Say("\u2011", Look());
                        break;
                    case "softHyphen":
                        line.Say("\u00AD", Look());
                        break;
                    case "sym" when e.Attr("char") is { } code && int.TryParse(code, NumberStyles.HexNumber, CultureInfo.InvariantCulture, out var sign) && sign is >= 0x20 and < 0xD800 or >= 0xE000 and <= 0xFFFD:
                    {
                        var symbol = format.Clone();
                        symbol.Ascii = symbol.HAnsi = e.Attr("font") ?? symbol.Ascii;
                        symbol.AsciiTheme = symbol.HAnsiTheme = null;
                        line.Say(((char)sign).ToString(), line.SpanOf(writer.Letters(symbol), character));
                        break;
                    }
                    case "pgNum":
                        line.Put(Look(), new XElement(Text("page-number"), new XAttribute(Text("select-page"), "current"), "1"));
                        break;
                    case "dayShort" or "dayLong" or "monthShort" or "monthLong" or "yearShort" or "yearLong":
                    {
                        var picture = e.Name.LocalName switch { "dayShort" => "d", "dayLong" => "dddd", "monthShort" => "M", "monthLong" => "MMMM", "yearShort" => "yy", _ => "yyyy" };
                        line.Put(Look(), writer.DateField("date", picture, format.Language, ""));
                        break;
                    }
                    case "ruby":
                        Ruby(e, line, Look());
                        break;
                    case "footnoteReference" or "endnoteReference" when e.Attr("id") is { } id:
                        Note(e, id, line, Look(), r);
                        if (e.Attr("customMarkFollows") is "1" or "true" or "on")
                        {
                            // The sign that stands for the number is the note's.
                            reformatted = before;
                            return;
                        }
                        break;
                    case "commentReference":
                        Referred(e, line);
                        break;
                    case "drawing" or "pict" or "object" when !hidden:
                        Drawn(e, line, Look(), format);
                        break;
                    case "r":
                        Run(e, line);
                        break;
                }
            }
            reformatted = before;
        }

        void Ruby(XElement ruby, Line line, string? style)
        {
            var properties = ruby.Child("rubyPr");
            var align = properties.Child("rubyAlign").Val() switch { "left" => "left", "right" => "right", "distributeLetter" => "distribute-letter", "distributeSpace" => "distribute-space", _ => "center" };
            var half = properties.Child("hps").Number("val") ?? 10;
            var size = half / 2;
            line.Open(new XElement(Text("ruby"), properties.Child("hpsRaise").Val() is { } raised ? new XAttribute(W + "hpsRaise", raised) : null, new XAttribute(Text("style-name"), output.Styles.Style("ruby", new XElement(Style("ruby-properties"), new XAttribute(Style("ruby-align"), align), new XAttribute(Style("ruby-position"), "above"))))));
            line.Open(new XElement(Text("ruby-base")));
            Inlines(ruby.Child("rubyBase")?.Elements() ?? [], line);
            line.Close();
            // What stands above has its letters as a whole.
            var first = ruby.Child("rt")?.Descendants(W + "r").FirstOrDefault(r => r.Child("t") != null);
            var format = writer.LooksOf(line.StyleId, first.Child("rPr"), tableRun).Format.Clone();
            format.Size = format.SizeComplex = size;
            var text = string.Concat(ruby.Child("rt")?.Descendants(W + "t").Select(t => t.Value) ?? []);
            line.Note(new XElement(Text("ruby-text"), output.Styles.Style("text", writer.Letters(format).Less(line.Ground).Element(Style("text-properties"))) is var name ? new XAttribute(Text("style-name"), name) : null, text));
            line.Close();
            line.Spaced();
        }

        /// <summary>A tab that leads to a place of the line whatever stops there are: the paragraph gets a stop there.</summary>
        void Positional(XElement tab, Line line)
        {
            var format = line.Look.Format;
            var indented = tab.Attr("relativeTo") == "indent";
            var (from, to) = indented ? (format.Left ?? 0, Width - (format.Right ?? 0)) : (0.0, Width);
            var (place, side) = tab.Attr("alignment") switch { "center" => ((from + to) / 2, "center"), "right" => (to, "right"), _ => (from, "left") };
            line.Stops ??= [];
            if (place > 0.5 && !line.Stops.Any(s => Math.Abs(s.Position - place) < 0.5))
                line.Stops.Add(new TabStop(place, side, tab.Attr("leader") ?? "none"));
        }

        /// <summary>A control for contents in the line, with what kind it is.</summary>
        void Control(XElement control, XElement content, Line line)
        {
            var said = control.Child("sdtPr");
            var bound = said != null ? new DataBinding(writer.context).Text(said) : null;
            // What Word keeps round a citation says no more than the citation itself.
            if (Instructing || said == null || said.Child("citation") != null)
            {
                Inlines(content.Elements(), line);
                return;
            }
            string? Value(string name) => said.Child(name).Val() is { Length: > 0 } value ? value : null;
            var wrapper = new XElement(Loext("content-control"));
            void Say(string name, string? value)
            {
                if (value != null)
                    wrapper.SetAttributeValue(Loext(name), value);
            }
            Say("id", Value("id"));
            Say("alias", Value("alias"));
            Say("tag", Value("tag"));
            Say("lock", Value("lock"));
            Say("tab-index", Value("tabIndex"));
            if (said.Child("showingPlcHdr").OnOff() == true)
                Say("showing-place-holder", "true");
            XNamespace w14 = Wml.W14;
            var (box, list, date) = (said.Element(w14 + "checkbox"), said.Child("dropDownList") ?? said.Child("comboBox"), said.Child("date"));
            if (box != null)
            {
                static string? Sign(XElement? state) => (string?)state?.Attribute(Wml.W14 + "val") is { } code && int.TryParse(code, NumberStyles.HexNumber, CultureInfo.InvariantCulture, out var sign) && sign is > 0x20 and < 0xD800 or >= 0xE000 and < 0xFFFE ? ((char)sign).ToString() : null;
                Say("checkbox", "true");
                Say("checked", (string?)box.Element(w14 + "checked")?.Attribute(w14 + "val") is "1" or "true" or "on" ? "true" : "false");
                Say("checked-state", Sign(box.Element(w14 + "checkedState")) ?? "\u2612");
                Say("unchecked-state", Sign(box.Element(w14 + "uncheckedState")) ?? "\u2610");
            }
            else if (list != null)
            {
                Say(list.Name.LocalName == "comboBox" ? "combobox" : "dropdown", "true");
                foreach (var item in list.Elements(W + "listItem"))
                    wrapper.Add(new XElement(Loext("list-item"), item.Attr("displayText") is { } shown ? new XAttribute(Loext("display-text"), shown) : null, new XAttribute(Loext("value"), item.Attr("value") ?? item.Attr("displayText") ?? "")));
            }
            else if (date != null)
            {
                Say("date", "true");
                Say("date-format", date.Child("dateFormat").Val());
                Say("date-rfc-language-tag", date.Child("lid").Val());
                Say("current-date", date.Attr("fullDate"));
            }
            else if (said.Child("picture") != null)
                Say("picture", "true");
            else if (said.Child("text") != null)
                Say("plain-text", "true");
            line.Open(wrapper);
            if (bound != null && bound != DataBinding.Empty)
            {
                var run = content.Descendants(W + "r").FirstOrDefault(r => r.Child("t") != null);
                var properties = said.Child("showingPlcHdr") != null ? said.Child("rPr") : run.Child("rPr");
                line.Say(bound, line.SpanOf(writer.LooksOf(line.StyleId, properties, tableRun).Said, properties.Child("rStyle").Val()));
            }
            else
                Inlines(writer.reader.Shown(control, content, block: false).Elements(), line);
            line.Close();
        }
    }
}
