using System.Text;

namespace FreeSlate.Pdf;

/// <summary>12.7.3, 12.7.4.3. The fonts of a document that default appearance strings refer to by their names. Programs
/// that edit the text of a field or a text box draw it with them. They are some of the fonts every reader has.</summary>
static class DefaultFonts
{
    /// <summary>The name for the default font that is closest to a format, and the font itself.</summary>
    internal static (string Resource,string Font) Closest(PdfTextFormat format,bool serif,bool fixedPitch)
    {
        int style = (format.Bold ? 1 : 0)+(format.Italic ? 2 : 0);
        if (fixedPitch) return style switch { 1 => ("CoBo","Courier-Bold"), 2 => ("CoOb","Courier-Oblique"), 3 => ("CoBO","Courier-BoldOblique"), _ => ("Cour","Courier") };
        if (serif) return style switch { 1 => ("TiBo","Times-Bold"), 2 => ("TiIt","Times-Italic"), 3 => ("TiBI","Times-BoldItalic"), _ => ("TiRo","Times-Roman") };
        return style switch { 1 => ("HeBo","Helvetica-Bold"), 2 => ("HeOb","Helvetica-Oblique"), 3 => ("HeBO","Helvetica-BoldOblique"), _ => ("Helv","Helvetica") };
    }

    /// <summary>The name of the font of a document that comes closest to one, or the usual name if it has none.</summary>
    internal static string Known(PdfFile.PlannedObjects objects,Reference catalog,string resource,string font)
    {
        var fonts = objects.Dictionary(objects.Dictionary(objects.Dictionary(objects.Dictionary(catalog)!.Get("AcroForm"))?.Get("DR"))?.Get("Font"));
        if (fonts == null || fonts.Count == 0) return resource;
        string family = font.Split('-')[0];
        return fonts.Select(f => (Name:f.Key,Font:objects.Name(objects.Dictionary(f.Value)?.Get("BaseFont"))))
            .OrderByDescending(f => f.Font == font ? 4 : f.Font.StartsWith(family,StringComparison.Ordinal) ? 3 : f.Font == "Helvetica" ? 2 : f.Font is "ZapfDingbats" or "Symbol" ? 0 : 1)
            .First().Name;
    }

    /// <summary>Make sure that a font can be found under a name, or under another one if that is taken.</summary>
    internal static string Ensure(PdfFile.PlannedObjects objects,Reference catalog,string resource,string font)
    {
        var form = objects.Own(catalog,"AcroForm") is { } existing ? existing : New();
        var resources = ObjectPlan.Copy(objects.Dictionary(objects.Dictionary(form)!.Get("DR")));
        var fonts = ObjectPlan.Copy(objects.Dictionary(resources.Get("Font")));
        string name = resource;
        for (int i = 2; fonts.TryGetValue(name,out var known); i++)
        {
            if (objects.Dictionary(known) is { } d && objects.Name(d.Get("BaseFont")) == font) return name;
            name = resource+i.ToString(System.Globalization.CultureInfo.InvariantCulture);
        }
        fonts[name] = Core(objects,font);
        resources["Font"] = fonts;
        objects.Set(form,"DR",resources);
        return name;

        Reference New()
        {
            var form = objects.Add(new Dict { ["Fields"] = Array.Empty<object?>() });
            objects.Set(catalog,"AcroForm",form);
            return form;
        }
    }

    // 9.6.2.2. PDF 2.0 wants the widths and a descriptor for these fonts as well.
    static Reference Core(PdfFile.PlannedObjects objects,string font)
    {
        var d = new Dict { ["Type"] = "Font",["Subtype"] = "Type1",["BaseFont"] = font };
        bool symbols = font is "ZapfDingbats" or "Symbol";
        if (!symbols) d["Encoding"] = "WinAnsiEncoding";
        var letters = PdfFontTables.Encoding(symbols ? font+"Encoding" : "WinAnsiEncoding");
        d["FirstChar"] = 32;
        d["LastChar"] = 255;
        d["Widths"] = Enumerable.Range(32,224).Select(i => (object)Math.Max(0,PdfFontTables.StandardWidth(font,letters[i]))).ToArray();
        var descriptor = StandardFontMetrics.For(font)!;
        foreach (string empty in descriptor.Where(e => e.Value == null).Select(e => e.Key).ToArray()) descriptor.Remove(empty);
        d["FontDescriptor"] = objects.Add(descriptor);
        return objects.Add(d);
    }

    /// <summary>A default appearance string with another size and color. It keeps its font and whatever else it says.</summary>
    internal static byte[] Restyled(byte[] program,double size,uint color)
    {
        string font = "Helv";
        var rest = new StringBuilder();
        try
        {
            var lex = new Lexer(program);
            int start = 0;
            string? name = null;
            while (true)
            {
                lex.Skip();
                if (lex.Peek < 0) break;
                switch (lex.Read(false))
                {
                    case string face: name = face; break;
                    case Keyword word:
                        if (word.Value == "Tf") font = name ?? font;
                        else if (word.Value is not ("g" or "rg" or "k" or "cs" or "sc" or "scn")) rest.Append(Encoding.Latin1.GetString(program,start,lex.Position-start).Trim()).Append(' ');
                        (start,name) = (lex.Position,null);
                        break;
                }
            }
        }
        catch (InvalidDataException) { rest.Clear(); }
        return [.. Encoding.Latin1.GetBytes(rest.ToString()),.. Appearance(font,size,color)];
    }

    /// <summary>A default appearance string.</summary>
    internal static byte[] Appearance(string resource,double size,uint color) =>
        Encoding.ASCII.GetBytes(PdfFile.PdfName(resource)+" "+PageOverlay.Number(size)+" Tf "+
            (color == 0 ? "0 g" : PageOverlay.Numbers(Math.Round((color>>16 & 255)/255d,4),Math.Round((color>>8 & 255)/255d,4),Math.Round((color & 255)/255d,4))+" rg"));
}
