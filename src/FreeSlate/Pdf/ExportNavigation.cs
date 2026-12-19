using System.Globalization;
using System.Text;
using FreeSlate.Html;
using FreeSlate.Pdf;
using FreeSlate.Rendering;

namespace FreeSlate.Pdf
{
    sealed partial class Interpreter
    {
        internal bool LinkLayerVisible(Dict link) => Visible(link.Get("OC"));
    }
}

namespace FreeSlate
{
    public sealed partial class PdfDocument
    {
        // ISO 32000, 12.3 and 12.5.6.5. Rebuild a fresh graph using only explicit
        // local destinations. No source object or action is serialized verbatim.
        internal sealed partial class ExportNavigation(PdfDocument source, int firstId, bool modern, CancellationToken cancel)
        {
            sealed record OutputPage(int Id, PdfPage Input, Matrix ToPdf);
            readonly Dictionary<int, OutputPage> included = [];
            readonly PdfFile reader = source.file;
            internal readonly List<string> Objects = [];
            internal readonly Dictionary<int, string> Annotations = [];
            internal int? Outlines { get; private set; }
            int remaining = 32 * 1024 * 1024;

            internal void AddPage(PdfExportPage scene, int id, double top, double unit)
            {
                var page = source.Page(scene.Number);
                if (page.Width != scene.Width || page.Height != scene.Height ||
                    scene.CanvasPage != scene.Number || scene.Origin != reader.ExportIdentity ||
                    !included.TryAdd(scene.Number, new(id, page, new(1 / unit, 0, 0, -1 / unit, 0, top))))
                    throw new ArgumentException("Expected distinct scenes from the navigation source.");
                selection.Add(scene.Number);
            }

            // Restrict both the work and the generated data for unusually large trees or repeated arrays.
            int Reserve()
            {
                int id = firstId + Objects.Count;
                if (id >= 2_000_000 || Objects.Count >= 250_000)
                    throw new InvalidDataException("PDF navigation object limit.");
                Objects.Add("");
                return id;
            }

            void Store(int id, string value)
            {
                if ((remaining -= value.Length) < 0) throw new InvalidDataException("PDF navigation size limit.");
                Objects[id - firstId] = value;
            }

            static string Number(double? value)
            {
                if (!value.HasValue) return "null";
                if (!double.IsFinite(value.Value) || Math.Abs(value.Value) > 1e15)
                    throw new InvalidDataException("PDF navigation coordinate out of range.");
                return PdfFile.NumberText(value.Value);
            }

            static (double X, double Y) Point(Matrix m, double x, double y) =>
                (m.A * x + m.C * y + m.E, m.B * x + m.D * y + m.F);

            static string Box(Matrix m, double x, double y, double r, double t)
            {
                // All supported page maps are right-angle rotations and axis scales.
                var a = Point(m, x, y);
                var b = Point(m, r, t);
                return $"{Number(Math.Min(a.X, b.X))} {Number(Math.Min(a.Y, b.Y))} " +
                    $"{Number(Math.Max(a.X, b.X))} {Number(Math.Max(a.Y, b.Y))}";
            }

            sealed class OutlineOutput
            {
                internal int Id, First, Last, Prev, Next, Visible;
                internal string? Target;
            }

            void WriteOutline(Dict root)
            {
                var entries = reader.OutlineNodes(root,cancel);
                var output = new OutlineOutput[entries.Count];
                for (int i = 0; i < entries.Count; i++) output[i] = new();
                bool open = false;
                // Discard a grouping heading only after all of its children
                // have been tested against the selected output pages.
                for (int i = entries.Count-1; i > 0; i--)
                {
                    cancel.ThrowIfCancellationRequested();
                    var item = entries[i];
                    var node = output[i];
                    node.Target = Destination(item.Source);
                    if (node.Target == null && node.First == 0) continue;
                    if (node.First != 0 && item.Open) open = true;
                    var parent = output[item.Parent];
                    parent.Visible += 1 + (item.Open ? node.Visible : 0);
                    if (parent.First != 0) output[parent.First].Prev = i;
                    else parent.Last = i;
                    node.Next = parent.First;
                    parent.First = i;
                }
                if (output[0].First == 0) return;
                output[0].Id = Reserve();
                Outlines = output[0].Id;
                for (int i = 1; i < output.Length; i++)
                    if (output[i].Target != null || output[i].First != 0) output[i].Id = Reserve();
                for (int i = 0; i < output.Length; i++)
                {
                    var node = output[i];
                    if (node.Id == 0) continue;
                    cancel.ThrowIfCancellationRequested();
                    var body = new StringBuilder("<<");
                    if (i == 0) body.Append(" /Type /Outlines");
                    else
                    {
                        var item = entries[i].Source;
                        string text = reader.Text(item.Get("Title"));
                        if (!modern && text.Length > 16382 || (remaining -= text.Length) < 0)
                            throw new InvalidDataException("PDF outline title limit.");
                        string title = Convert.ToHexString(Encoding.BigEndianUnicode.GetBytes(text));
                        body.Append($" /Title <FEFF{title}> /Parent {output[entries[i].Parent].Id} 0 R");
                        body.Append(reader.Num(item.Get("F")) switch
                        {
                            1 => " /F 1", 2 => " /F 2", 3 => " /F 3", _ => ""
                        });
                        if (reader.Array(item.Get("C")) is { Length: 3 } rgb &&
                            rgb.All(v => reader.Resolve(v) is double value && value is >= 0 and <= 1))
                            body.Append($" /C [{Number(reader.Num(rgb[0]))} {Number(reader.Num(rgb[1]))} {Number(reader.Num(rgb[2]))}]");
                        if (node.Prev != 0) body.Append($" /Prev {output[node.Prev].Id} 0 R");
                        if (node.Next != 0) body.Append($" /Next {output[node.Next].Id} 0 R");
                        if (node.Target != null) body.Append(' ').Append(node.Target);
                    }
                    if (node.First != 0)
                    {
                        body.Append($" /First {output[node.First].Id} 0 R /Last {output[node.Last].Id} 0 R");
                        if (i != 0 || open)
                        {
                            int count = entries[i].Open ? node.Visible : -node.Visible;
                            body.Append(" /Count ").Append(count.ToString(CultureInfo.InvariantCulture));
                        }
                    }
                    Store(node.Id,body.Append(" >>").ToString());
                }
            }

            string Quads(Dict link, Matrix m, double l, double b, double r, double t)
            {
                var raw = reader.Array(link.Get("QuadPoints"));
                if (raw.Length > 32760) throw new InvalidDataException("PDF link quadrilateral limit.");
                if (Interpreter.LinkPoints(reader, link, l, b, r, t) is not { } values) return "";
                var args = new StringBuilder(" /QuadPoints [");
                for (int i = 0; i < values.Length; i += 2)
                {
                    var p = Point(m, values[i], values[i + 1]);
                    args.Append(Number(p.X)).Append(' ').Append(Number(p.Y)).Append(' ');
                }
                return args.Append(']').ToString();
            }

            void Links(int number, OutputPage output)
            {
                var page = output.Input;
                var items = reader.Array(page.Page.Get("Annots"));
                if (items.Length == 0) return;
                var interpreter = new Interpreter(reader, source.fonts, source.hidden, page, _ => null);
                var references = new StringBuilder();
                for (int i = 0; i < items.Length; i++)
                {
                    cancel.ThrowIfCancellationRequested();
                    if (reader.Dictionary(items[i]) is not { Stream:null } link || reader.Name(link.Get("Subtype")) != "Link" ||
                        link.Get("P") != null && reader.Dictionary(link.Get("P")) != page.Page) continue;
                    int flags = reader.DisplayFlags(link, number, i);
                    bool view = source.activeLayerUsage == "View";
                    bool noView = (flags & 32) != 0;
                    if ((flags & 256) != 0 && view && reader.AppearanceModes.GetValueOrDefault((number, i)) != PdfAppearanceMode.Normal)
                        noView = !noView;
                    if ((flags & 2) != 0 || (source.activeLayerUsage == "Print" ? (flags & 4) == 0 : noView) ||
                        !interpreter.LinkLayerVisible(link) || Destination(link, number) is not { } target ||
                        reader.Array(link.Get("Rect")) is not { Length: 4 } rect ||
                        rect.Any(v => reader.Resolve(v) is not double)) continue;
                    double l = Math.Min(reader.Num(rect[0]), reader.Num(rect[2])), r = Math.Max(reader.Num(rect[0]), reader.Num(rect[2]));
                    double b = Math.Min(reader.Num(rect[1]), reader.Num(rect[3])), t = Math.Max(reader.Num(rect[1]), reader.Num(rect[3]));
                    if (l == r || b == t) continue;
                    var transform = page.Transform;
                    bool noZoom = view && (flags & 8) != 0 && source.viewZoom != 1;
                    if ((flags & 16) != 0 || noZoom)
                    {
                        var pivot = transform.Then(Matrix.Translate(l, t));
                        if ((flags & 16) != 0)
                        {
                            double scale = Math.Sqrt(pivot.A * pivot.A + pivot.B * pivot.B);
                            pivot = new(scale, 0, 0, -scale, pivot.E, pivot.F);
                        }
                        if (noZoom) pivot = pivot.Then(Matrix.Scale(1 / source.viewZoom, 1 / source.viewZoom));
                        transform = pivot.Then(Matrix.Translate(-l, -t));
                    }
                    var m = output.ToPdf.Then(transform);
                    string area = Box(m, l, b, r, t);
                    string points = Quads(link, m, l, b, r, t);
                    int id = Reserve();
                    // The visual appearance is already part of the static artwork.
                    Store(id, $"<< /Type /Annot /Subtype /Link /P {output.Id} 0 R /Rect [{area}]{points} /Border [0 0 0] {target} >>");
                    references.Append($"{id} 0 R ");
                }
                if (references.Length > 0) Annotations.Add(output.Id, references.ToString());
            }

            internal void Build()
            {
                Directories();
                if (reader.Dictionary(reader.Catalog.Get("Outlines")) is { } root) WriteOutline(root);
                foreach (int number in selection) Links(number, included[number]);
            }
        }
    }
}
