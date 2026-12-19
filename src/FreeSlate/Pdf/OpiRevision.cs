using System.Text;
using FreeSlate.Pdf;

namespace FreeSlate;

/// <summary>Assign a new proxy description to one named XObject resource
/// on one page. Null attributes remove the existing proxy information.</summary>
public sealed record PdfOpiEdit(int Page,string Resource,PdfOpiData? Attributes);

public sealed partial class PdfDocument
{
    /// <summary>Write an incremental PDF with a page-local proxy update.
    /// The caller provides a simple external file specification. The source
    /// image or form is preserved and its external file is never accessed.</summary>
    public void WriteOpiCopy(Stream output,PdfOpiEdit edit,bool compressObjects=false,CancellationToken cancellationToken=default)
    {
        ArgumentNullException.ThrowIfNull(edit);
        WriteIncrementalCopy(output,new PdfRevisionEdit { OpiEdit=edit,CompressObjects=compressObjects },cancellationToken);
    }

    void BuildOpiChanges(ObjectPlan plan,PdfOpiEdit edit,DateTime utc,CancellationToken token)
    {
        RequireDocumentChange();
        if (string.CompareOrdinal(Version,"1.2")<0) throw new NotSupportedException("OPI requires PDF 1.2.");
        var page=Page(edit.Page);
        if (ReadTraps(edit.Page).Count>0)
            throw new NotSupportedException("Changing this OPI resource would invalidate saved trap networks.");
        if (page.Resources is not { Stream:null } resources ||
            file.Dictionary(resources.Get("XObject")) is not { Stream:null } objects ||
            file.Dictionary(objects.Get(edit.Resource)) is not { Stream:{ } bytes } owner ||
            file.Name(owner.Get("Subtype")) is not ("Image" or "Form") ||
            file.Resolve(owner.Get("ImageMask")) is true)
            throw new InvalidDataException("Expected an image or form XObject resource.");
        if (owner.Get("StructParent")!=null || owner.Get("StructParents")!=null ||
            owner.Get("Ref")!=null || owner.Get("F")!=null || owner.OpenEmbedded!=null)
            throw new NotSupportedException("Cannot detach a structured, referenced or external resource.");
        file.CheckAssetGrant(owner);
        if (edit.Attributes==null && owner.Get("OPI")==null)
            throw new ArgumentException("This XObject does not have proxy data.");
        // Copy the decrypted encoded stream once. A new object number uses
        // the destination security handler and its default stream filter.
        var copy=ObjectPlan.Copy(owner,"OPI","Length");
        copy.Stream=bytes;
        if (owner.ExplicitCryptFilter!=null)
            foreach (var key in new[]{"Filter","DecodeParms"})
                if (file.Resolve(owner.Get(key)) is object?[] { Length:>1 } filters) copy[key]=filters[1..];
                else copy.Remove(key);
        if (edit.Attributes is { } data)
        {
            var dict=OpiValues(data,token);
            var wrapper=new Dict { [data.Version]=dict };
            file.RequireOpi(copy,wrapper,token);
            wrapper[data.Version]=plan.Add(dict);
            copy["OPI"]=wrapper;
        }
        var names=ObjectPlan.Copy(objects);
        names[edit.Resource]=plan.Add(copy);
        var local=ObjectPlan.Copy(resources);
        local["XObject"]=names;
        var patch=plan.Patch(page.Page);
        patch["Resources"]=local;
        if (page.Page.Get("PieceInfo")!=null || page.Page.Get("LastModified")!=null)
            patch["LastModified"]=InfoStamp(utc);
    }

    // Emit the values in comment order for the selected OPI version. The
    // PDF dictionary reader accepts the same keys in any order.
    static Dict OpiValues(PdfOpiData data,CancellationToken token)
    {
        bool legacy=data.Version=="1.3";
        if (!legacy && data.Version!="2.0") throw new ArgumentException("Unknown OPI version.");
        if (data.File is not { Length:>0 } || data.File.Contains((byte)0))
            throw new ArgumentException("A proxy requires a simple external file specification.");
        long remaining=8_000_000;
        void Charge(int count)
        {
            token.ThrowIfCancellationRequested();
            if ((remaining-=count)<0) throw new InvalidDataException("OPI update limit.");
        }
        var result=new Dict { ["Type"]="OPI", ["Version"]=legacy ? 1.3 : 2d, ["F"]=data.File };
        Charge(data.File.Length);
        void Put(string name,object? value)
        {
            if (value==null) return;
            if (value is Array a) Charge(a.Length);
            result[name]=value switch
            {
                double[] array => array.Cast<object>().ToArray(),
                int[] array => array.Select(n=>(object)(double)n).ToArray(),
                ushort[] array => array.Select(n=>(object)(double)n).ToArray(),
                _ => value
            };
        }
        void Tags()
        {
            if (data.Tags==null) return;
            var array=new List<object>();
            foreach (var tag in data.Tags)
            {
                if (tag?.Values==null || legacy && tag.Values.Length!=1)
                    throw new ArgumentException("Invalid TIFF tag values.");
                Charge(2+tag.Values.Length);
                var fields=new List<object>();
                foreach (string value in tag.Values)
                {
                    if (value==null || value.Any(c=>c>127))
                        throw new ArgumentException("A TIFF tag value requires ASCII text.");
                    Charge(value.Length);
                    fields.Add(Encoding.ASCII.GetBytes(value));
                }
                array.Add((double)tag.Number);
                array.Add(fields.Count==1 ? fields[0] : fields.ToArray());
            }
            result["Tags"]=array.ToArray();
        }
        if (legacy)
        {
            if (data.MainImage!=null || data.InkMode!=null || data.Inks!=null ||
                data.IncludedImageDimensions!=null || data.IncludedImageQuality!=null)
                throw new ArgumentException("An OPI 2.0 entry cannot be used with version 1.3.");
            Put("ID",data.Id);
            if (data.Comments!=null) Put("Comments",PdfFile.TextBytes(data.Comments));
            Put("Size",data.Size);
            Put("CropRect",data.CropRect);
            Put("CropFixed",data.CropFixed);
            Put("Position",data.Position);
            Put("Resolution",data.Resolution);
            Put("ColorType",data.ColorType);
            if (data.Color is { } c)
            {
                ArgumentNullException.ThrowIfNull(c.Name);
                Charge(c.Name.Length);
                result["Color"]=new object[] { c.Cyan,c.Magenta,c.Yellow,c.Black,c.Name };
            }
            Put("Tint",data.Tint);
            result["Overprint"]=data.Overprint;
            Put("ImageType",data.ImageType);
            Put("GrayMap",data.GrayMap);
            Put("Transparency",data.Transparency);
            Tags();
        }
        else
        {
            if (data.Id!=null || data.Comments!=null || data.CropFixed!=null || data.Position!=null ||
                data.Resolution!=null || data.ColorType!=null || data.Color!=null || data.Tint!=null ||
                data.ImageType!=null || data.GrayMap!=null || data.Transparency!=null)
                throw new ArgumentException("An OPI 1.3 entry cannot be used with version 2.0.");
            Put("MainImage",data.MainImage);
            Tags();
            Put("Size",data.Size);
            Put("CropRect",data.CropRect);
            result["Overprint"]=data.Overprint;
            if (data.Inks!=null)
            {
                if (data.InkMode is not (null or "monochrome"))
                    throw new ArgumentException("Named inks require monochrome mode.");
                var inks=new List<object> { "monochrome" };
                foreach (var ink in data.Inks)
                {
                    if (ink?.Name==null) throw new ArgumentException("Expected a colourant name.");
                    Charge(ink.Name.Length+2);
                    inks.Add(ink.Name);
                    inks.Add(ink.Tint);
                }
                result["Inks"]=inks.ToArray();
            }
            else Put("Inks",data.InkMode);
            Put("IncludedImageDimensions",data.IncludedImageDimensions);
            if (data.IncludedImageQuality is int quality) result["IncludedImageQuality"]=(double)quality;
        }
        return result;
    }
}
