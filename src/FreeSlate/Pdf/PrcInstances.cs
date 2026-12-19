namespace FreeSlate.Pdf;

sealed partial class PrcReader
{
    readonly Dictionary<Id,Structure> structures=[];
    int work=8_000_000;
    readonly HashSet<(Id,int)> active=[];

    static bool Shown(Label label) => (label.Flags&0x2001)==1;
    static Appearance? Inherit(Structure s,Label label,Appearance? ancestor)
    {
        Appearance? own=Paint(s,label.Style);
        if (ancestor==null || own==null) return own??ancestor;
        Appearance result=(label.Flags&24)==16?ancestor:own;
        return result with { Opacity=(label.Flags&384)==256?ancestor.Opacity:own.Opacity };
    }
    int Add(string name,int? parent,PdfMatrix3 transform,bool visible,IReadOnlyList<PdfArtworkMesh> meshes,
        string? address=null,string? occurrence=null)
    {
        string? identifier=address==null?null:string.Concat(name,".",address,occurrence);
        if (parts.Count>=250000 || (work-=1+name.Length+(identifier?.Length??0))<0)
            throw new InvalidDataException("PRC scene size limit.");
        parts.Add(new(name,parent,transform,meshes) { Visible=visible?null:false, Identifier=identifier });
        return parts.Count-1;
    }

    void Instantiate(Structure s,Item item,int parent,Appearance? style,int ordinal,Product product,string? occurrence)
    {
        int n=item.Geometry;
        var local=item.Matrix;
        if (item.Coordinate>0)
        {
            if (item.Coordinate<s.Coordinates.Count) local=local.Then(s.Coordinates[item.Coordinate]);
            else warnings.Add("Missing PRC local coordinate system.");
        }
        style=Inherit(s,item.Label,style);
        List<PdfArtworkMesh>? meshes=null;
        if (n>0)
        {
            if (n>s.Tess.Count) throw new InvalidDataException("Unknown PRC shape.");
            meshes=s.Tess[n-1];
        }
        else if (item.Body>0) s.Exact.TryGetValue((item.Context,item.Body),out meshes);
        string name=item.Label.Name.Length>0?item.Label.Name:$"node {ordinal+1}";
        int index=Add(name,parent,local,Shown(item.Label),meshes==null?[]:Style(s,meshes,style,item,product.FaceOverrides),
            s.Id.Address(item.Type,item.Label.Key),occurrence);
        for (int i=0;i<item.Children.Length;i++)
            Instantiate(s,item.Children[i],index,style,i,product,occurrence);
    }

    void ProductInstance(Id file,int index,int? parent,Appearance? inherited,int depth,double units,
        string? prototypeOwner=null,bool prototype=false)
    {
        if (!structures.TryGetValue(file,out var s))
        {
            warnings.Add("External PRC assembly is inactive.");
            return;
        }
        if (depth>=128 || !active.Add((file,index))) throw new InvalidDataException("Cyclic or deep PRC assembly.");
        if ((uint)index>=s.Products.Count) throw new InvalidDataException("Unknown PRC product.");
        var node=s.Products[index];
        var style=Inherit(s,node.Label,inherited);
        // An occurrence inherits definition data from its prototype.
        // The prototype's location belongs to its own parent. Applying
        // it to this occurrence again would rotate or translate twice.
        var occurrence=prototype?prototypeOwner:file.Address(310,node.Label.Key);
        int here;
        if (prototype) here=parent!.Value;
        else
        {
            var pose=node.Matrix;
            double scale=units>0 && node.Unit>0?node.Unit/units:1;
            pose=pose with { X=pose.X*scale,Y=pose.Y*scale,Z=pose.Z*scale };
            string name=node.Label.Name.Length>0?node.Label.Name:$"Product {s.Number+1}.{index+1}";
            here=Add(name,parent,pose,Shown(node.Label) && !node.Suppressed,[],occurrence);
        }
        if (node.Part>0)
        {
            var group=s.Groups[node.Part-1];
            int owner=here;
            if (group.Label.Name.Length>0 || !Shown(group.Label))
                owner=Add(group.Label.Name,here,PdfMatrix3.Identity,Shown(group.Label),[],
                    s.Id.Address(311,group.Label.Key),occurrence);
            var groupStyle=Inherit(s,group.Label,style);
            for (int i=0;i<group.Items.Length;i++) Instantiate(s,group.Items[i],owner,groupStyle,i,node,occurrence);
        }
        // A product occurrence already carries its own copy of the
        // prototype's children (PRC 7.3.10). Only inherit the prototype
        // geometry if it was not supplied by the occurrence.
        if (node.Prototype>0 && node.Children.Length==0 && node.Part==0)
            ProductInstance(node.PrototypeFile,node.Prototype-1,here,style,depth+1,node.Unit,occurrence,true);
        if (node.External>0) ProductInstance(node.ExternalFile,node.External-1,here,style,depth+1,node.Unit);
        foreach (int child in node.Children) ProductInstance(file,child,here,style,depth+1,node.Unit);
        active.Remove((file,index));
    }

    void Unplaced()
    {
        foreach (var s in structures.Values)
            for (int k=0;k<s.Tess.Count;k++)
                Add($"PRC {s.Number+1}.{k+1}",null,PdfMatrix3.Identity,true,s.Tess[k]);
    }
}
