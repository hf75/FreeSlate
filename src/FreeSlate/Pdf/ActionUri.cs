using System.Text;
using FreeSlate.Pdf;

namespace FreeSlate.Pdf
{
    sealed partial class PdfFile
    {
        internal Uri? DocumentAddress;
        static readonly UTF8Encoding StrictUriEncoding = new(false,true);

        // Table 206 of the first edition uses 7-bit ASCII. The value
        // description in Table 210 of the second edition specifies UTF-8.
        internal string? UriString(object? value)
        {
            if (value is not byte[] data) return null;
            if (data.AsSpan().IndexOfAnyInRange((byte)128,(byte)255) < 0) return Encoding.ASCII.GetString(data);
            if (Version != "2.0") return null;
            try { return StrictUriEncoding.GetString(data); }
            catch (DecoderFallbackException) { return null; }
        }

        internal Uri? WebAddress(string? text)
        {
            if (string.IsNullOrWhiteSpace(text) || text.Any(char.IsControl) || text.Contains('\\')) return null;
            Uri? uri;
            string prefix = Text(Dictionary(Catalog.Get("URI"))?.Get("Base"));
            Uri? basis = DocumentAddress;
            if (prefix.Length != 0 && !Uri.TryCreate(basis,prefix,out basis) &&
                !Uri.TryCreate(prefix,UriKind.Absolute,out basis)) basis = null;
            if (basis?.Scheme is "http" or "https")
            {
                if (!Uri.TryCreate(basis,text,out uri)) return null;
            }
            else if (!Uri.TryCreate(text,UriKind.Absolute,out uri)) return null;
            return uri.Scheme is "http" or "https" or "mailto" ? uri : null;
        }
    }
}

namespace FreeSlate
{
    /// <summary>A point from the top left of the displayed page in points
    /// after cropping and page rotation, before additional viewer scaling.</summary>
    public readonly record struct PdfPointerPosition(double X, double Y);

    public sealed partial class PdfDocument
    {
        /// <summary>Optional original address for relative web links when the
        /// catalog lacks a URI base. No request is made to this address.</summary>
        public Uri? DocumentAddress
        {
            get => file.DocumentAddress;
            set
            {
                if (value != null && (!value.IsAbsoluteUri || value.Scheme is not ("http" or "https")))
                    throw new ArgumentException("Expected an absolute HTTP or HTTPS document address.", nameof(value));
                file.DocumentAddress = value;
            }
        }

        internal static string? ActionUri(PdfFile source, Dict? action)
        {
            if (action == null || source.Name(action.Get("S")) != "URI") return null;
            var text = source.UriString(source.Resolve(action.Get("URI")));
            return source.WebAddress(text)?.AbsoluteUri;
        }

        PdfFormPoint? FormPoint(int page,int index,PdfPointerPosition position)
        {
            var a = file.Array(Page(page).Page.Get("Annots"));
            if ((uint)index >= a.Length || file.Dictionary(a[index]) is not { } item ||
                file.Name(item.Get("Subtype")) != "Widget" ||
                file.Rectangle(item.Get("Rect")) is not [var x,_,_,var top]) return null;
            fieldList ??= ReadFields();
            if (!fieldNames.TryGetValue(item,out var name) &&
                (file.FieldParent(item) is not { } owner || !fieldNames.TryGetValue(owner,out name))) return null;
            var map = Interpreter.AnnotationTransform(Page(page).Transform,file.DisplayFlags(item,page,index),
                "Widget",x,top,viewZoom);
            var (u,v) = new PdfPageCoordinates(map,72).ToUser(position.X,position.Y);
            return new(name,Math.Round(u-x,MidpointRounding.AwayFromZero),Math.Round(top-v,MidpointRounding.AwayFromZero));
        }

        string? ActivatedUri(PdfAnnotationRef key, Dict item, PdfPointerPosition? point)
        {
            return MappedUri(key,item,file.Dictionary(item.Get("A")),point);
        }

        string? MappedUri(PdfAnnotationRef key,Dict item,Dict? action,PdfPointerPosition? point)
        {
            var value = ActionUri(file,action);
            if (value == null || point is not { } position || file.Resolve(action?.Get("IsMap")) is not true ||
                file.Rectangle(item.Get("Rect")) is not [var x, _, _, var top]) return value;
            var map = Interpreter.AnnotationTransform(Page(key.Page).Transform,
                file.DisplayFlags(item,key.Page,key.Index),file.Name(item.Get("Subtype")),x,top,viewZoom);
            var (u,v) = new PdfPageCoordinates(map,72).ToUser(position.X,position.Y);
            if (!double.IsFinite(u+v)) return null;
            string suffix = FormattableString.Invariant(
                $"?{Math.Round(u-x,MidpointRounding.AwayFromZero):0},{Math.Round(top-v,MidpointRounding.AwayFromZero):0}");
            int fragment = value.IndexOf('#');
            return fragment < 0 ? value+suffix : value.Insert(fragment,suffix);
        }
    }
}
