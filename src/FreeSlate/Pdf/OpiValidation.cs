namespace FreeSlate.Pdf;

sealed partial class PdfFile
{
    // ISO 32000-1 tables 368-370 and ISO 32000-2 tables 405-407.
    // Inspect the proxy and its passive file specification. No OPI server
    // is contacted and a high-resolution replacement is never opened.
    internal void RequireOpi(Dict owner,object raw,CancellationToken token) =>
        new OpiChecks(this,token,true).Check(owner,raw);

    sealed class OpiChecks(PdfFile file,CancellationToken token,bool failFast=false)
    {
        readonly HashSet<(Dict,bool)> visited = [];
        long remaining = 8_000_000;

        void Charge(int count)
        {
            token.ThrowIfCancellationRequested();
            if ((remaining-=count)<0) throw new InvalidDataException("PDF OPI validation limit.");
        }

        public void Check(Dict owner,object raw)
        {
            int? number=owner.Number;
            void Error(string code,string message)
            {
                if (failFast) throw new InvalidDataException("opi."+code+" "+message);
                file.ContentViolation("14.11.7","opi."+code,message,number);
            }
            if (raw is not Dict { Stream:null, Count:1 } versions ||
                versions.Keys.First() is not ("1.3" or "2.0") ||
                file.Dictionary(versions.Values.First()) is not { Stream:null } d)
            {
                Error("dictionary","Expected exactly one OPI version 1.3 or 2.0 dictionary.");
                return;
            }
            bool second=versions.ContainsKey("2.0");
            string subtype=file.Name(owner.Get("Subtype"));
            if (owner.Stream==null || subtype is not ("Image" or "Form"))
                Error("owner","An OPI proxy requires an image or form XObject.");
            else if (second && subtype != "Form")
                Error("owner","An OPI 2.0 proxy requires a form XObject.");
            if (!visited.Add((d,second))) return;
            number=d.Number ?? versions.Number ?? number;
            object? Get(string key) => file.Resolve(d.Get(key));
            bool Unit(object? item) => file.Resolve(item) is double v && v is >=0 and <=1;
            bool AllNumbers(object? item,int count,bool whole=false,bool positive=false)
            {
                if (item is not object?[] values || values.Length != count) return false;
                foreach (var value in values)
                {
                    var n=file.Resolve(value);
                    if (n is not double x || !double.IsFinite(x) || whole && !file.IsInteger(n) || positive && x<=0) return false;
                }
                return true;
            }
            bool Ascii(object? item)
            {
                if (file.Resolve(item) is not byte[] data) return false;
                Charge(data.Length);
                return data.AsSpan().IndexOfAnyInRange((byte)128,byte.MaxValue)<0;
            }
            bool Tags(object? item)
            {
                if (item is not object?[] values || values.Length%2 != 0) return false;
                Charge(values.Length);
                for (int i=0;i<values.Length;i+=2)
                {
                    if (file.Resolve(values[i]) is not { } id || !file.IntegerValue(id) || (double)id>65535) return false;
                    if (second && file.Resolve(values[i+1]) is object?[] texts)
                    {
                        Charge(texts.Length);
                        if (!texts.All(Ascii)) return false;
                    }
                    else if (!Ascii(values[i+1])) return false;
                }
                return true;
            }
            bool Inks(object? item)
            {
                if (item is "registration" or "full_color") return true;
                if (item is not object?[] {Length:>=3} values || values.Length%2 != 1 ||
                    file.Name(values[0])!="monochrome") return false;
                Charge(values.Length);
                for (int i=1;i<values.Length;i+=2)
                    if (file.Resolve(values[i]) is not byte[] || !Unit(values[i+1])) return false;
                return true;
            }

            if (Get("Type") is not (null or "OPI") || Get("Version") is not double v || v!=(second?2:1.3))
                Error("version","The numeric OPI Version must match its version key and Type must be OPI if present.");
            if (Get("F") is Dict { Stream:null } spec) file.NoteFileSpec(spec,number);
            else if (Get("F") is not byte[]) Error("file","An OPI proxy needs a file specification.");
            if (Get("Overprint") is not (null or bool)) Error("overprint","Overprint must be boolean.");
            if (Get("Tags") is { } tags && !Tags(tags)) Error("tags","Expected TIFF tag numbers paired with ASCII text.");
            object? size=Get("Size"),crop=Get("CropRect");
            if (second)
            {
                if (Get("MainImage") is not (null or byte[])) Error("mainImage","MainImage must be a byte string.");
                if (size != null || crop != null)
                {
                    if (!AllNumbers(size,2,positive:true) || !AllNumbers(crop,4))
                        Error("pair","Size and CropRect must occur together with two and four numbers.");
                    else
                    {
                        var s=file.Numbers(size);
                        var c=file.Numbers(crop);
                        if (c[0]<0 || c[1]<0 || c[0]>=c[2] || c[1]>=c[3] || c[2]>s[0] || c[3]>s[1])
                            Error("crop","The crop must have positive dimensions and lie within the image.");
                    }
                }
                if (Get("Inks") is { } inks && !Inks(inks)) Error("inks","Invalid OPI colourant list or tint.");
                if (Get("IncludedImageDimensions") is { } dims && !AllNumbers(dims,2,true,true))
                    Error("includedSize","Included image dimensions require two positive integers.");
                if (Get("IncludedImageQuality") is not (null or 1.0 or 2.0 or 3.0))
                    Error("quality","Included image quality must be 1, 2 or 3.");
                return;
            }
            if (Get("ID") is not (null or byte[])) Error("id","ID must be a byte string.");
            if (Get("Comments") is byte[] comments) file.CheckedText(comments,owner:number);
            else if (Get("Comments") != null) Error("comments","Comments must be a text string.");
            if (!AllNumbers(size,2,true,true)) Error("size","Size must give two positive integers.");
            if (!AllNumbers(crop,4,true)) Error("crop","CropRect requires four integers.");
            if (Get("CropFixed") is { } fixedCrop && !AllNumbers(fixedCrop,4))
                Error("fixedCrop","CropFixed requires four numbers.");
            if (!AllNumbers(Get("Position"),8)) Error("position","Position must contain four coordinate pairs.");
            else
            {
                var p=file.Numbers(Get("Position"));
                // Accommodate round-off in two subtractions of PDF real numbers.
                bool Equal(int i)
                {
                    double a=p[i+2]-p[i],b=p[i+4]-p[i+6];
                    return double.IsFinite(a) && double.IsFinite(b) &&
                        Math.Abs(a-b)<=1e-13*Math.Max(1,Math.Max(Math.Abs(a),Math.Abs(b)));
                }
                if (!Equal(0) || !Equal(1)) Error("position","Position must describe a parallelogram.");
            }
            if (Get("Resolution") is { } resolution && !AllNumbers(resolution,2,positive:true))
                Error("resolution","Resolution requires two positive numbers.");
            if (Get("ColorType") is not (null or "Process" or "Separation" or "Spot"))
                Error("colorType","Invalid OPI colour type.");
            if (Get("Color") is { } color && (color is not object?[] values ||
                values is not [var cyan,var m,var y,var k,var name] ||
                file.Resolve(name) is not byte[] || !Unit(cyan) || !Unit(m) || !Unit(y) || !Unit(k)))
                Error("color","Expected four CMYK fractions followed by a byte string.");
            if (Get("Tint") is { } tint && !Unit(tint)) Error("tint","Tint must be in the unit interval.");
            if (Get("Transparency") is not (null or bool)) Error("transparency","Transparency must be boolean.");
            double? bits=null;
            if (Get("ImageType") is { } type)
            {
                if (!AllNumbers(type,2,true,true)) Error("imageType","ImageType needs two positive integers.");
                else bits=file.Numbers(type)[1];
            }
            if (Get("GrayMap") is { } map)
            {
                if (map is not object?[] items || items.Length<2 || (items.Length & (items.Length-1))!=0 ||
                    bits != null && (bits>=31 || items.Length!=(1 << (int)bits)))
                    Error("grayMap","GrayMap must contain one entry per possible sample.");
                else
                {
                    Charge(items.Length);
                    foreach (var item in items)
                    {
                        var rawValue=file.Resolve(item);
                        if (file.IntegerValue(rawValue) && (double)rawValue!<=65535) continue;
                        Error("grayMap","GrayMap requires integers in the range from 0 to 65535.");
                        break;
                    }
                }
            }
        }
    }
}
