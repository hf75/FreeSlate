using System.Text;
using FreeSlate.Pdf;

namespace FreeSlate;

// 12.3.2, 12.6. What links, bookmarks and buttons lead to, in the terms of the API and in those of the file.
public sealed partial class PdfDocument
{
    /// <summary>Null for what leads nowhere, also because the place it names does not exist.</summary>
    PdfTarget? ReadTarget(Dict owner)
    {
        if (file.Resolve(owner.Get("Dest")) is { } place) return Seen(ResolveDestination(place));
        if (file.Dictionary(owner.Get("A")) is not { Stream:null } action) return null;
        string type = file.Name(action.Get("S"));
        switch (type)
        {
            case "GoTo" or "GoToDp": return Seen(ActionDestination(action,null));
            case "URI" when file.Resolve(action.Get("URI")) is byte[] address: return new PdfWebTarget(file.UriString(address) ?? AnnotationWriter.TextOf(Encoding.Latin1.GetString(address)));
            case "Named": return new PdfCommandTarget(file.Name(action.Get("N")));
            case "GoToR" or "Launch":
                var spec = action.Get("F") ?? file.Dictionary(action.Get("Win"))?.Get("F");
                string path = file.Resolve(spec) is Dict { Stream:null } d ? file.Text(d.Get("UF") ?? d.Get("F")) : file.Text(spec);
                if (path.Length == 0) break;
                bool? window = file.Resolve(action.Get("NewWindow")) as bool?;
                if (type == "Launch") return new PdfFileTarget(path) { NewWindow = window };
                return file.Resolve(action.Get("D")) switch
                {
                    object?[] { Length:>0 } view when file.Resolve(view[0]) is double and >= 0 and < 1e7 and var n => new PdfFileTarget(path) { NewWindow = window,Page = (int)n+1 },
                    string name => new PdfFileTarget(path) { NewWindow = window,Place = name },
                    byte[] name => new PdfFileTarget(path) { NewWindow = window,Place = file.Text(name) },
                    _ => new PdfFileTarget(path) { NewWindow = window }
                };
            case "ResetForm": return new PdfResetTarget(Fields("Fields"),((int)file.Num(action.Get("Flags")) & 1) != 0);
            case "Hide" when Fields("T") is { } hidden: return new PdfHideTarget(hidden,file.Resolve(action.Get("H")) is not false);
            case "JavaScript" when ScriptText(action.Get("JS")) is { } script: return new PdfScriptTarget(script);
            case "SubmitForm":
                int flags = (int)file.Num(action.Get("Flags"));
                return new PdfSubmitTarget(file.Dictionary(action.Get("F")) is { } url ? file.Text(url.Get("F")) : "",
                    (flags & 256) != 0 ? PdfSubmitFormat.Pdf : (flags & 32) != 0 ? PdfSubmitFormat.Xfdf : (flags & 4) != 0 ? PdfSubmitFormat.Html : PdfSubmitFormat.Fdf)
                    { Fields = Fields("Fields"),Others = (flags & 1) != 0 };
        }
        return new PdfOtherTarget(type);

        PdfTarget? Seen(PdfDestination? destination) => ViewTarget(destination) is { } view ? new PdfPageTarget(view) : null;

        IReadOnlyList<string>? Fields(string key)
        {
            var value = file.Resolve(action.Get(key));
            if (value == null) return null;
            return (value as object?[] ?? [value]).Select(i => file.Resolve(i) switch { byte[] name => file.Text(name), Dict field => file.QualifiedFieldName(field), _ => "" })
                .Where(n => n.Length != 0).ToArray();
        }
    }

    /// <summary>The entries that make an annotation or a bookmark lead somewhere, of which one is null.</summary>
    /// <param name="direct">Whether a place in the document may stand in Dest, as it can everywhere but in a form field.</param>
    (object? Destination,Dict? Action) WrittenTarget(PdfTarget? target,bool direct = true)
    {
        if (target is PdfPageTarget page)
        {
            var place = WrittenDestination(page.View);
            return direct ? (place,null) : (null,new Dict { ["Type"] = "Action",["S"] = "GoTo",["D"] = place });
        }
        return (null,target == null ? null : WrittenAction(target));
    }

    // 12.6.4
    Dict WrittenAction(PdfTarget target)
    {
        var action = new Dict { ["Type"] = "Action" };
        switch (target)
        {
            case PdfWebTarget web:
                action["S"] = "URI";
                action["URI"] = Encoding.ASCII.GetBytes(PdfFile.LinkAddress(web.Address ?? "") ?? throw new ArgumentException("Expected an address that does not run a script.",nameof(target)));
                break;
            case PdfCommandTarget command:
                if (command.Name is not { Length:>0 and <= 127 } || command.Name.Any(c => c is <= ' ' or >= '\x7f')) throw new ArgumentException("Expected the name of a command.",nameof(target));
                action["S"] = "Named";
                action["N"] = command.Name;
                break;
            case PdfFileTarget other:
                if (other.Path is not { Length:>0 and <= 32767 } || other.Path.Contains('\0')) throw new ArgumentException("Expected the path of a file.",nameof(target));
                // 7.11.2.1. Paths have slashes, and a drive is their first part.
                string path = other.Path.Replace('\\','/');
                if (path is [var drive,':','/',..] && char.IsAsciiLetter(drive)) path = "/"+drive+path[2..];
                bool pdf = other.Page != null || other.Place != null || path.EndsWith(".pdf",StringComparison.OrdinalIgnoreCase);
                action["S"] = pdf ? "GoToR" : "Launch";
                action["F"] = new Dict { ["Type"] = "Filespec",["F"] = Encoding.ASCII.GetBytes(PdfCollectionSession.Companions.Fallback(path)),["UF"] = PdfFile.TextBytes(path) };
                if (other is { Page:not null,Place:not null } || other.Page is < 1 or > 10_000_000 || other.Place is { Length:0 or > 32767 })
                    throw new ArgumentException("Expected a page or a named place in the other file.",nameof(target));
                if (pdf) action["D"] = other.Place != null ? PdfFile.TextBytes(other.Place) : new object?[] { (other.Page ?? 1)-1,"XYZ",null,null,null };
                if (other.NewWindow is { } window) action["NewWindow"] = window;
                break;
            case PdfResetTarget reset:
                action["S"] = "ResetForm";
                if (Fields(reset.Fields) is { } names) (action["Fields"],action["Flags"]) = (names,reset.Others ? 1 : 0);
                break;
            case PdfSubmitTarget submit:
                if (!Enum.IsDefined(submit.Format)) throw new ArgumentException("Unknown format of a submission.",nameof(target));
                action["S"] = "SubmitForm";
                action["F"] = new Dict
                {
                    ["Type"] = "Filespec",["FS"] = "URL",
                    ["F"] = Encoding.ASCII.GetBytes(PdfFile.LinkAddress(submit.Address ?? "") ?? throw new ArgumentException("Expected an address that values can be sent to.",nameof(target)))
                };
                if (Fields(submit.Fields) is { } sent) action["Fields"] = sent;
                action["Flags"] = (submit.Fields != null && submit.Others ? 1 : 0)|submit.Format switch { PdfSubmitFormat.Html => 4, PdfSubmitFormat.Xfdf => 32, PdfSubmitFormat.Pdf => 256, _ => 0 };
                break;
            case PdfHideTarget hide:
                action["S"] = "Hide";
                action["T"] = Fields(hide.Fields ?? []) is { Length:>0 } others ? others.Length == 1 ? others[0] : others : throw new ArgumentException("Expected the full names of fields.",nameof(target));
                if (!hide.Hidden) action["H"] = false;
                break;
            case PdfScriptTarget script:
                action["S"] = "JavaScript";
                action["JS"] = WrittenScript(script.Script);
                break;
            default: throw new ArgumentException("An action of this kind cannot be made.",nameof(target));
        }
        return action;

        static object[]? Fields(IReadOnlyList<string>? names)
        {
            if (names == null) return null;
            if (names.Any(n => n is not { Length:>0 and <= 32767 })) throw new ArgumentException("Expected the full names of fields.");
            return names.Select(n => (object)PdfFile.TextBytes(n)).ToArray();
        }
    }

    static byte[] WrittenScript(string script) => script is { Length:>0 and <= 1_000_000 } && !script.Contains('\0') ? PdfFile.TextBytes(script) :
        throw new ArgumentException("Expected a script.",nameof(script));

    /// <summary>12.3.2.2. The inverse of <see cref="ViewTarget"/>.</summary>
    object?[] WrittenDestination(PdfViewTarget view)
    {
        if (view == null || view.Page < 1 || view.Page > PageCount) throw new ArgumentException("Expected a target on a page of the document.",nameof(view));
        var page = Page(view.Page);
        if (page.Xfa != null) throw new NotSupportedException("Nothing can lead to the pages of a dynamic form.");
        var m = page.Transform;
        bool swap = page.Rotation is 90 or 270;
        static double Fine(double value) => Math.Round(value,4) is var n && n == 0 ? 0 : n;
        object? Left(double? x,double? y) => (swap ? (y-m.F)/m.B : (x-m.E)/m.A) is { } n ? Fine(n) : null;
        object? Top(double? x,double? y) => (swap ? (x-m.E)/m.C : (y-m.F)/m.D) is { } n ? Fine(n) : null;
        bool Sound(double? value) => value == null || Math.Abs(value.Value) <= 1e6;
        if (!Sound(view.X) || !Sound(view.Y) || view.Zoom is not (null or >= 0 and <= 1000)) throw new ArgumentException("Expected a place on the page.",nameof(view));
        string mode = (view.Mode,swap) switch
        {
            ("FitH",true) => "FitV", ("FitV",true) => "FitH", ("FitBH",true) => "FitBV", ("FitBV",true) => "FitBH", _ => view.Mode
        };
        object target = file.ReferenceTo(page.Page);
        switch (mode)
        {
            case "XYZ": return [target,mode,Left(view.X,view.Y),Top(view.X,view.Y),view.Zoom is { } zoom ? Math.Round(zoom,4) : null];
            case "Fit" or "FitB": return [target,mode];
            case "FitH" or "FitBH": return [target,mode,Top(view.X,view.Y)];
            case "FitV" or "FitBV": return [target,mode,Left(view.X,view.Y)];
            case "FitR" when view.Rectangle is { Valid:true } box && Sound(box.Left) && Sound(box.Top) && Sound(box.Width) && Sound(box.Height):
                var back = m.Invert();
                var (a,b) = back.Map((box.Left,box.Top));
                var (c,d) = back.Map((box.Left+box.Width,box.Top+box.Height));
                return [target,mode,Fine(Math.Min(a,c)),Fine(Math.Min(b,d)),Fine(Math.Max(a,c)),Fine(Math.Max(b,d))];
            default: throw new ArgumentException("Unknown view of a page, or one without its area.",nameof(view));
        }
    }
}
