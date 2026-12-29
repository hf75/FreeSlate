using System.Text;
using FreeSlate.Html;
using FreeSlate.Pdf;

namespace FreeSlate;

public sealed partial class PdfDocument
{
    /// <summary>8.10. The content of a page of another file as a form: text stays text, and drawings stay drawings. Comments, fields,
    /// links and tags are left behind.</summary>
    /// <param name="group">Whether it is drawn as a whole, because something behind it can be seen through it.</param>
    internal static WrittenPicture PageForm(PdfFile.PlannedObjects objects,byte[] data,int number,bool group,CancellationToken token)
    {
        using var source = Open(new MemoryStream(data,false));
        // Only what is taken over with its document asks for the other one.
        return new PageImport(null!,source,objects,[number],PdfImportOptions.Default,token).Form(group);
    }

    internal static (double Width,double Height,Matrix Upright) MeasurePage(byte[] data,int number)
    {
        using var source = Open(new MemoryStream(data,false));
        return Measured(source.Page(number));
    }

    static (double Width,double Height,Matrix Upright) Measured(PdfPage page) =>
        (page.Width,page.Height,new Matrix(1/page.Width,0,0,-1/page.Height,0,1).Then(page.Transform));

    sealed partial class PageImport
    {
        internal WrittenPicture Form(bool group)
        {
            using var part = from.Part();
            var page = source.pages[numbers[0]-1];
            var reader = source.Reader(page,token);
            byte[] program = Untagged(reader,reader.PageProgram().Program ?? [],page.Resources);
            if (reader.Isolation(program,page.Resources,token) is var (save,restore))
                program = [..Encoding.ASCII.GetBytes(string.Concat(Enumerable.Repeat("q\n",save-1))),..program,..Encoding.ASCII.GetBytes(string.Concat(Enumerable.Repeat("\nQ",restore-1)))];
            var form = new Dict
            {
                ["Type"] = "XObject",["Subtype"] = "Form",["BBox"] = page.CropBox.Select(v => (object?)v).ToArray(),["Resources"] = Needed(reader,program,page.Resources)
            };
            // 11.4.7. Its objects mix among themselves and not with what they are drawn on.
            var mixing = origin.Dictionary(page.Page.Get("Group"));
            if (mixing != null || group)
            {
                var copy = mixing == null ? new Dict { ["S"] = "Transparency" } : (Dict)Convert(ObjectPlan.Copy(mixing))!;
                copy["I"] = true;
                form["Group"] = copy;
            }
            var id = objects.Add(PageOverlay.Stream(program,form));
            TakeVersion();
            Drain();
            FillLayers();
            var (width,height,upright) = Measured(page);
            return new(id,width,height,upright);
        }

        // 14.7.4. Nothing says to which element of the other document the content belonged.
        byte[] Untagged(Interpreter reader,byte[] program,Dict resources)
        {
            var cuts = new List<(int From,int To,string Text)>();
            foreach (var op in reader.Operations(program,resources,out _,token))
            {
                if (op is not { Name:"BDC",Operands:[string tag,var list] }) continue;
                var known = list as Dict ?? (list is string name ? origin.Dictionary(origin.Dictionary(resources.Get("Properties"))?.Get(name)) : null);
                if (known?.ContainsKey("MCID") != true) continue;
                var rest = ObjectPlan.Copy(known,"MCID");
                cuts.Add((op.Start,op.End,PdfFile.PdfName(tag)+(rest.Count == 0 ? " BMC" : " "+ProgramEdit.Written(rest)+" BDC")));
            }
            return ProgramEdit.Spliced(program,cuts);
        }

        // 7.8.3. The page can name everything the document has.
        object? Needed(Interpreter reader,byte[] program,Dict resources)
        {
            var used = new HashSet<(string Category,string Name)>();
            ProgramEdit.Used(reader.Operations(program,resources,out bool complete,token),used);
            if (!complete || ProgramEdit.Shares(from,resources,used)) return Convert(resources);
            // 8.6.5.6.
            foreach (string name in new[] { "DefaultGray","DefaultRGB","DefaultCMYK" }) used.Add(("ColorSpace",name));
            var result = new Dict();
            foreach (var (category,name) in used)
                if (origin.Dictionary(resources.Get(category))?.Get(name) is { } raw && Convert(raw) is { } kept)
                    ((Dict)(result.TryGetValue(category,out var names) ? names! : result[category] = new Dict()))[name] = kept;
            return result;
        }
    }
}
