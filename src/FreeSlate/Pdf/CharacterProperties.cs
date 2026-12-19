using FreeSlate.Pdf;

namespace FreeSlate
{
    /// <summary>Font characteristics for tagged text and conversion to other formats.
    /// These describe the font named in the document, independent of local substitutes.</summary>
    public sealed record PdfFontCharacteristics(string FontFamily,string GenericFontFamily,
        int FontWeight,string FontStretch,bool Serifed,bool Proportional,bool Italic,bool SmallCap)
    {
        public bool ForceBold { get; init; }
        public string FontStyle => Italic ? "Italic" : "Normal";
        public string FontVariant => SmallCap ? "SmallCaps" : "Normal";
    }
}

namespace FreeSlate.Pdf
{
    // ISO 32000-1, Tables 331 and 332. Descriptor flags identify the
    // characteristics. Family, stretch and weight have name-based fallbacks.
    static class CharacterProperties
    {
        static readonly string[] stretches=["UltraCondensed","ExtraCondensed","SemiCondensed","Condensed",
            "UltraExpanded","ExtraExpanded","SemiExpanded","Expanded","Normal"];

        // PDF 1.7 uses a discrete set of numbers. PDF 2.0 EC3 #152 and
        // #474 allow the whole integer interval, with the old preference.
        internal static bool ValidWeight(PdfFile file,object? raw) =>
            file.Version=="2.0" ? raw is >=1d and <=1000d && file.IsInteger(raw) :
            raw is double n && n is >=100 and <=900 && n%100==0;

        internal static PdfFontCharacteristics Read(PdfFile file,Dict? descriptor,string name)
        {
            int split=name.IndexOfAny(['-',',']);
            string baseName=split>0 ? name[..split] : name;
            string suffix=split>0 ? name[(split+1)..] : name;
            string family=file.Resolve(descriptor?.Get("FontFamily")) is byte[] {Length:>0 and <=65536} bytes
                ? file.Text(bytes).Trim() : "";
            if (family.Length==0) family=baseName;
            bool Has(string token) => suffix.Contains(token,StringComparison.OrdinalIgnoreCase);
            int flags=(int)file.Num(descriptor?.Get("Flags"));
            if (descriptor==null)
            {
                if (baseName=="Times") flags|=2;
                if (baseName=="Courier") flags|=1;
                if (Has("Italic") || Has("Oblique")) flags|=64;
            }
            bool fixedPitch=(flags&1)!=0, serif=(flags&2)!=0;
            string generic=fixedPitch ? "Monospace" : (flags&8)!=0 ? "Cursive" : serif ? "Serif" : "SansSerif";
            var declared=file.Resolve(descriptor?.Get("FontWeight"));
            int weight=ValidWeight(file,declared)
                ? (int)(double)declared! : Has("Black") || Has("Heavy") ? 900 :
                Has("ExtraBold") || Has("UltraBold") ? 800 : Has("SemiBold") || Has("Demi") ? 600 :
                Has("Bold") ? 700 : Has("Medium") ? 500 : Has("Thin") ? 100 :
                Has("ExtraLight") || Has("UltraLight") ? 200 : Has("Light") ? 300 : 400;
            var stretch=file.Name(descriptor?.Get("FontStretch"));
            if (!stretches.Contains(stretch)) stretch=stretches.FirstOrDefault(Has) ?? "Normal";
            return new(family,generic,weight,stretch,serif,!fixedPitch,(flags&64)!=0,(flags&131072)!=0) { ForceBold=(flags&262144)!=0 };
        }

        // Height of the em perpendicular to the transformed baseline.
        // Project out italic shear and keep the result positive on reflection.
        internal static double Height(Html.Matrix matrix)
        {
            var (a,b,c,d,_,_)=matrix;
            double length=double.Hypot(a,b);
            double result=length==0 ? double.Hypot(c,d) : Math.Abs((a/length)*d-(b/length)*c);
            return double.IsFinite(result) ? result : 0;
        }
    }
}
