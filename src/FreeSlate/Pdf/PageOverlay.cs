using System.Globalization;
using System.Text;
using FreeSlate.Html;

namespace FreeSlate.Pdf;

/// <summary>7.8. What is drawn on a page in addition to its stored content, before it or behind it. The stored
/// programs stay as they are.</summary>
sealed class PageOverlay
{
    readonly PdfFile.PlannedObjects objects;
    readonly Reference page;
    readonly Dict resources;
    readonly HashSet<string> own = [];
    readonly StringBuilder under = new(), over = new();

    /// <param name="shared">The resources the page has so far, also from the page tree.</param>
    internal PageOverlay(PdfFile.PlannedObjects objects,Reference page,object? shared)
    {
        (this.objects,this.page) = (objects,page);
        resources = ObjectPlan.Copy(objects.Dictionary(shared));
    }

    internal StringBuilder Under => under;
    internal StringBuilder Over => over;

    /// <summary>The name by which a program of the page refers to a resource.</summary>
    internal string Use(string category,object value,string prefix)
    {
        if (resources.Get(category) is not Dict || !own.Contains(category))
        {
            // Other pages can draw from the same dictionary.
            resources[category] = ObjectPlan.Copy(objects.Dictionary(resources.Get(category)));
            own.Add(category);
        }
        var names = (Dict)resources[category]!;
        foreach (var (known,item) in names)
            if (Equals(item,value) || value is Reference a && item is Reference b && objects.Final(a) == objects.Final(b)) return PdfFile.PdfName(known);
        int number = 1;
        string name;
        do name = prefix+number++.ToString(CultureInfo.InvariantCulture); while (names.ContainsKey(name));
        names[name] = value;
        return PdfFile.PdfName(name);
    }

    internal static string Number(double value)
    {
        if (!double.IsFinite(value) || Math.Abs(value) > 1e9) throw new InvalidDataException("PDF coordinate out of range.");
        string text = value.ToString("0.######",CultureInfo.InvariantCulture);
        return text == "-0" ? "0" : text;
    }

    internal static string Numbers(params ReadOnlySpan<double> values)
    {
        var text = new StringBuilder();
        foreach (double value in values) text.Append(text.Length == 0 ? "" : " ").Append(Number(value));
        return text.ToString();
    }

    internal static string Numbers(Matrix m) => Numbers(m.A,m.B,m.C,m.D,m.E,m.F);

    /// <summary>12.5.5. How a stored appearance is drawn so that its box fills the rectangle of its annotation.</summary>
    internal static Matrix? Placement(PdfFile file,Dict form,double[] rect)
    {
        if (file.Rectangle(form.Get("BBox")) is not [var x,var y,var r,var t] || r <= x || t <= y) return null;
        var m = file.Numbers(form.Get("Matrix")) is { Length:6 } a ? new Matrix(a[0],a[1],a[2],a[3],a[4],a[5]) : Matrix.Identity;
        var corners = new[] { m.Map((x,y)),m.Map((r,y)),m.Map((x,t)),m.Map((r,t)) };
        double left = corners.Min(c => c.X), right = corners.Max(c => c.X), bottom = corners.Min(c => c.Y), top = corners.Max(c => c.Y);
        if (!(right > left && top > bottom)) return null;
        double sx = (rect[2]-rect[0])/(right-left), sy = (rect[3]-rect[1])/(top-bottom);
        return new(sx,0,0,sy,rect[0]-sx*left,rect[1]-sy*bottom);
    }

    /// <param name="isolation">What <see cref="Interpreter.Isolation"/> says about the content so far.</param>
    internal void Write((int Save,int Restore)? isolation)
    {
        if (under.Length == 0 && over.Length == 0) return;
        var raw = objects.Dictionary(page)!.Get("Contents");
        var contents = new List<object?>(objects.Resolve(raw) switch { object?[] several => several, null => [], _ => [raw] });
        var before = under.ToString();
        var behind = over.ToString();
        if (contents.Count != 0 && isolation is var (save,restore) && behind.Length != 0)
        {
            before += string.Concat(Enumerable.Repeat("q\n",save));
            behind = string.Concat(Enumerable.Repeat("Q\n",restore))+behind;
        }
        if (before.Length != 0) contents.Insert(0,Program(before));
        if (behind.Length != 0) contents.Add(Program(behind));
        objects.Set(page,"Contents",contents.Count == 1 ? contents[0] : contents.ToArray());
        objects.Set(page,"Resources",resources);

        Reference Program(string text) => objects.Add(Stream(Encoding.Latin1.GetBytes(text)));
    }

    internal static Dict Stream(byte[] program,Dict? entries = null)
    {
        var stream = entries ?? new Dict();
        byte[] packed = PdfFile.Deflated(program);
        if (packed.Length < program.Length)
        {
            stream.Stream = packed;
            stream["Filter"] = "FlateDecode";
        }
        else stream.Stream = program;
        return stream;
    }
}
