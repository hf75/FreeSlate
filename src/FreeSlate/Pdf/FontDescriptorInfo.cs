using FreeSlate.Pdf;

namespace FreeSlate
{
    /// <summary>Font-wide attributes and optional metric overrides selected
    /// by a CID glyph class. All lengths are in the descriptor's units.</summary>
    public sealed record PdfFontDescriptorInfo(
        string? FontName,PdfFontCharacteristics Characteristics,uint Flags,
        IReadOnlyList<double>? FontBBox,double ItalicAngle,double? Ascent,double? Descent,
        double? CapHeight,double? XHeight,double? StemV,double? StemH,
        double Leading,double AvgWidth,double MaxWidth,double MissingWidth,
        string? Language,string? GlyphClass,bool ClassApplied,IReadOnlyList<string> AvailableClasses,
        bool StandardMetrics);

    public sealed partial class PdfDocument
    {
        /// <summary>Read a simple, Type 0 or CID font's descriptor by its
        /// font object number. A requested FD key selects a glyph class
        /// identified by the caller's character collection. An absent key
        /// preserves the font-wide values. No external font is loaded.</summary>
        public PdfFontDescriptorInfo? ReadFontDescriptor(int objectNumber,string? glyphClass=null)
        {
            ObjectDisposedException.ThrowIf(disposed,this);
            CheckExtraction();
            return file.DescribeFont(file.ActiveObject(objectNumber) as Dict,glyphClass);
        }

        /// <summary>Look up a named page font, including an inline font
        /// dictionary. The decoded resource key excludes the leading slash.</summary>
        public PdfFontDescriptorInfo? ReadPageFontDescriptor(int page,string name,string? glyphClass=null)
        {
            ObjectDisposedException.ThrowIf(disposed,this);
            CheckExtraction();
            ArgumentNullException.ThrowIfNull(name);
            var fonts=file.Dictionary(Page(page).Resources.Get("Font"));
            return file.DescribeFont(file.Dictionary(fonts?.Get(name)),glyphClass);
        }
    }
}

namespace FreeSlate.Pdf
{
    sealed partial class PdfFile
    {
        internal Dict? FontDetails(Dict font,out bool standard)
        {
            standard=false;
            var raw=Resolve(font.Get("FontDescriptor"));
            if (raw!=null || Version=="2.0" || Name(font.Get("Subtype"))!="Type1" ||
                Resolve(font.Get("FirstChar"))!=null || Resolve(font.Get("LastChar"))!=null ||
                Resolve(font.Get("Widths"))!=null) return raw as Dict;
            var builtIn=StandardFontMetrics.For(Name(font.Get("BaseFont")));
            standard=builtIn!=null;
            return builtIn;
        }

        internal PdfFontDescriptorInfo? DescribeFont(Dict? font,string? glyphClass)
        {
            if (font is not { Stream:null } || Name(font.Get("Type"))!="Font")
                throw new ArgumentException("Expected a PDF font dictionary.");
            if (Name(font.Get("Subtype"))=="Type0")
            {
                if (Array(font.Get("DescendantFonts")) is not [var only] ||
                    Dictionary(only) is not { Stream:null } child ||
                    Name(child.Get("Subtype")) is not ("CIDFontType0" or "CIDFontType2"))
                    throw new InvalidDataException("Expected one CIDFont descendant.");
                font=child;
            }
            bool cid=Name(font.Get("Subtype")) is "CIDFontType0" or "CIDFontType2";
            if (!cid && glyphClass!=null)
                throw new ArgumentException("A glyph class requires a CIDFont.",nameof(glyphClass));
            if (FontDetails(font,out bool standard) is not { Stream:null } main) return null;
            var fd=cid?Dictionary(main.Get("FD")):null;
            if (fd is { Count:>65536 }) throw new InvalidDataException("Too many glyph classes.");
            var classes=fd?.Where(x=>Dictionary(x.Value) is { Stream:null })
                .Select(x=>x.Key).Order(StringComparer.Ordinal).ToList().AsReadOnly();
            Dict? local=glyphClass==null?null:Dictionary(fd?.Get(glyphClass));
            if (local?.Stream!=null) throw new InvalidDataException("Expected a partial class descriptor.");
            // Resolve nulls before inheritance. Never let a class override
            // replace the embedded program, language or a different class.
            object? Item(string key) => Resolve(local?.Get(key)) ?? Resolve(main.Get(key));
            double? Number(string key) => Item(key) as double?;
            string? name=Item("FontName") as string;
            var effective=new Dict();
            foreach (string key in new[]{"Flags","FontFamily","FontStretch","FontWeight"})
                effective[key]=key=="Flags" ? Item(key) : Resolve(main.Get(key));
            var characteristics=CharacterProperties.Read(this,effective,PdfNameText.Display(name ?? Name(font.Get("BaseFont"))));
            var box=Numbers(Item("FontBBox"));
            var flags=Number("Flags");
            return new(name==null?null:PdfNameText.Display(name),characteristics,
                flags is >=0 and <=uint.MaxValue ? (uint)flags.Value : 0,
                box.Length==4 ? System.Array.AsReadOnly(box) : null,Number("ItalicAngle")??0,
                Number("Ascent"),Number("Descent"),Number("CapHeight"),Number("XHeight"),Number("StemV"),Number("StemH"),
                Number("Leading")??0,Number("AvgWidth")??0,Number("MaxWidth")??0,Number("MissingWidth")??0,
                cid?Resolve(main.Get("Lang")) as string:null,glyphClass,local!=null,
                classes is null ? System.Array.Empty<string>() : classes,standard);
        }
    }
}
