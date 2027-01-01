using System.IO.Compression;
using System.Text;
using System.Xml.Linq;
using FreeSlate;
using FreeSlate.Vba;

namespace XlsxCheck.Slides;

// The kinds of files PowerPoint has, by the names they are saved under.
sealed partial class SlideSteps
{
    static byte[] Entry(byte[] file, string name)
    {
        using var zip = new ZipArchive(new MemoryStream(file));
        if (zip.GetEntry(name) is not { } entry)
            return [];
        using var stream = entry.Open();
        using var copy = new MemoryStream();
        stream.CopyTo(copy);
        return copy.ToArray();
    }

    /// <summary>A presentation's file with a macro project in it, as a .pptm of PowerPoint's holds one.</summary>
    static byte[] WithMacros(byte[] file, byte[] project)
    {
        using var buffer = new MemoryStream();
        buffer.Write(file);
        using (var zip = new ZipArchive(buffer, ZipArchiveMode.Update, leaveOpen: true))
        {
            void Put(string name, byte[] bytes)
            {
                zip.GetEntry(name)?.Delete();
                using var stream = zip.CreateEntry(name).Open();
                stream.Write(bytes);
            }
            var types = Encoding.UTF8.GetString(Entry(file, "[Content_Types].xml"));
            Put("[Content_Types].xml", Encoding.UTF8.GetBytes(types.Replace("application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml", "application/vnd.ms-powerpoint.presentation.macroEnabled.main+xml", StringComparison.Ordinal)
                .Replace("</Types>", "<Override PartName=\"/ppt/vbaProject.bin\" ContentType=\"application/vnd.ms-office.vbaProject\"/></Types>", StringComparison.Ordinal)));
            Put("ppt/_rels/presentation.xml.rels", Encoding.UTF8.GetBytes(Encoding.UTF8.GetString(Entry(file, "ppt/_rels/presentation.xml.rels"))
                .Replace("</Relationships>", "<Relationship Id=\"rIdMacros\" Type=\"http://schemas.microsoft.com/office/2006/relationships/vbaProject\" Target=\"vbaProject.bin\"/></Relationships>", StringComparison.Ordinal)));
            Put("ppt/vbaProject.bin", project);
        }
        return buffer.ToArray();
    }

    void Kinds()
    {
        var folder = Directory.CreateTempSubdirectory("xlsxcheck").FullName;
        try
        {
            static string Kind(byte[] file)
            {
                var types = XDocument.Load(new MemoryStream(Entry(file, "[Content_Types].xml"))).Root!.Elements();
                var main = (string?)types.Single(t => (string?)t.Attribute("PartName") == "/ppt/presentation.xml").Attribute("ContentType") ?? "";
                return main[(main.LastIndexOf("presentationml.", StringComparison.Ordinal) is var at and >= 0 ? at + 15 : main.IndexOf("powerpoint.", StringComparison.Ordinal) + 11)..^"main+xml".Length] + (Entry(file, "ppt/vbaProject.bin").Length > 0 ? " macros" : "");
            }
            var project = new VbaProject();
            project.Add(VbaModuleKind.Standard, "Module1", "Sub Hello()\r\nEnd Sub\r\n");
            var deck = PresentationDocument.Open(WithMacros(File.ReadAllBytes(Corpus("text-basic")), project.ToArray()));
            Is("kinds: a file with macros", "presentation.macroEnabled. macros", Kind(deck.ToArray()));
            deck.Placeholder(deck.Slides[0], PlaceholderKind.Title)?.Format(new TextFormatting { Italic = true });
            foreach (var (ending, wanted) in new[]
            {
                (".pptx", "presentation."), (".potx", "template."), (".ppsx", "slideshow."), (".pptm", "presentation.macroEnabled. macros"), (".potm", "template.macroEnabled. macros"), (".ppsm", "slideshow.macroEnabled. macros"),
                (".bin", "presentation.macroEnabled. macros"),
            })
            {
                var path = Path.Combine(folder, "deck" + ending);
                deck.Save(path);
                var file = File.ReadAllBytes(path);
                Is($"kinds: saved as {ending}", wanted, Kind(file));
                using var again = PresentationDocument.Open(file);
                Is($"kinds: {ending} read again", deck.Slides.Count, again.Slides.Count);
                deck.Save(path, "harbour");
                Is($"kinds: {ending} with a password", wanted, Kind(PresentationDocument.Open(path, "harbour").ToArray()));
                if (Environment.GetEnvironmentVariable("SLIDE_KINDS") is { Length: > 0 } kept)
                    File.WriteAllBytes(Path.Combine(kept, "deck" + ending), file);
            }
            var plain = PresentationDocument.Open(Corpus("text-basic"));
            plain.Save(Path.Combine(folder, "same.pptx"));
            Is("kinds: one of the same kind stays byte for byte", true, File.ReadAllBytes(Path.Combine(folder, "same.pptx")).AsSpan().SequenceEqual(plain.ToArray()));
            Is("layouts by their names", deck.Layouts[1].Name, deck.LayoutOf(deck.AddSlide(0, deck.Layouts[1].Name.ToUpperInvariant())).Name);
            Refused<ArgumentException>("a layout of no name", () => deck.AddSlide(0, "No such layout"));
        }
        finally
        {
            Directory.Delete(folder, true);
        }
    }
}
