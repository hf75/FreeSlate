using FreeSlate.Pdf;

namespace FreeSlate;

public sealed partial class PdfDocument
{
    /// <summary>Write the document as a complete new file with one revision. Text, fonts
    /// and pictures keep their stored form. Earlier revisions, deleted objects and
    /// everything else that is not reachable any more stay behind, and a file with a
    /// damaged directory gets a correct one. The stream must be empty and writable and
    /// receives nothing before the new file has been read and checked.</summary>
    public void WriteFullCopy(Stream output,PdfSaveOptions? options = null,CancellationToken cancellationToken = default)
    {
        ObjectDisposedException.ThrowIf(disposed,this);
        CheckNewOutput(output);
        output.Write(FullCopy(options ?? new(),null,cancellationToken));
    }

    /// <summary>Write a complete new file to a path. An existing file is replaced
    /// after the new one has been written completely, also the source itself.</summary>
    public void WriteFullCopy(string path,PdfSaveOptions? options = null,CancellationToken cancellationToken = default)
    {
        ObjectDisposedException.ThrowIf(disposed,this);
        ArgumentException.ThrowIfNullOrEmpty(path);
        ReplaceFile(path,FullCopy(options ?? new(),null,cancellationToken));
    }

    // A crash or a full disk while writing must not destroy an existing file.
    internal static void ReplaceFile(string path,byte[] bytes)
    {
        path = Path.GetFullPath(path);
        string staged = path+"."+Guid.NewGuid().ToString("N")[..8]+".tmp";
        try
        {
            using (var stream = new FileStream(staged,FileMode.CreateNew,FileAccess.Write,FileShare.None))
            {
                stream.Write(bytes);
                stream.Flush(flushToDisk:true);
            }
            File.Move(staged,path,overwrite:true);
        }
        catch
        {
            try { File.Delete(staged); } catch (IOException) { } catch (UnauthorizedAccessException) { }
            throw;
        }
    }

    byte[] FullCopy(PdfSaveOptions options,ObjectPlan? plan,CancellationToken token)
    {
        token.ThrowIfCancellationRequested();
        if (file.ExternalInputs is { Count:>0 })
            throw new NotSupportedException("A complete copy requires a document without supplied external streams.");
        if (options.Protection != null && file.IsEncrypted && !AccessRights.CanChangeEncryption)
            throw new UnauthorizedAccessException("Changing the protection needs the owner password.");
        if (!AccessRights.CanModify) throw new UnauthorizedAccessException("PDF permissions prohibit document changes.");
        if (HasSignedContent)
        {
            if (!options.DiscardSignatures)
                throw new NotSupportedException("A complete copy breaks the signatures of this document. Save a revision instead or discard them.");
            plan ??= file.CreateWholePlan();
            ClearSignatures(plan);
        }
        return PdfFile.WholeFile.Write(file,plan,options,token);
    }

    // What a complete copy would break: signatures in fields, permissions
    // granted by a signature and the evidence stored for them.
    bool HasSignedContent
    {
        get
        {
            _ = DisplayFields;
            return signatures.Count > 0 || file.Catalog.Get("Perms") != null;
        }
    }

    void ClearSignatures(ObjectPlan plan)
    {
        _ = DisplayFields;
        var catalog = plan.Patch(file.Catalog);
        catalog["Perms"] = catalog["DSS"] = null;
        // The value can also stand on a parent and hold for all of its fields.
        foreach (var signed in signatureOwners.OfType<Dict>())
        {
            var path = new HashSet<Dict>();
            for (Dict? node = signed; node != null && path.Add(node); node = file.FieldParent(node))
                if (node.Get("V") != null)
                {
                    if (node.Number == null) throw new NotSupportedException("Cannot clear a signature stored in a direct field.");
                    plan.Patch(node)["V"] = null;
                }
        }
        foreach (var field in signatureOwners.OfType<Dict>())
            foreach (var widget in SignatureWidgets(field))
            {
                if (widget.Number == null || file.Dictionary(widget.Get("AP")) == null) continue;
                // An unsigned field is an empty place on the page. PDF 2.0
                // still wants an appearance for it.
                var box = file.Rectangle(widget.Get("Rect"));
                bool visible = box is [var x,var y,var x2,var y2] && x2 > x && y2 > y;
                plan.Patch(widget)["AP"] = !visible ? null : new Dict
                {
                    ["N"] = plan.Add(new Dict
                    {
                        ["Type"] = "XObject", ["Subtype"] = "Form", ["Resources"] = new Dict(),
                        ["BBox"] = new object[] { 0,0,box[2]-box[0],box[3]-box[1] }, Stream = []
                    })
                };
                plan.Patch(widget)["AS"] = null;
            }
        if (file.Dictionary(file.Catalog.Get("AcroForm")) is not { } form || form.Get("SigFlags") == null) return;
        // Bit 1 only says that there are signature fields. Bit 2 asks for
        // appending instead of rewriting, which protects nothing any more.
        FormPatch(plan,form)["SigFlags"] = 1;
    }

    IEnumerable<Dict> SignatureWidgets(Dict field)
    {
        if (file.Name(field.Get("Subtype")) == "Widget") yield return field;
        foreach (var kid in file.Array(field.Get("Kids")))
            if (file.Dictionary(kid) is { } widget && file.Name(widget.Get("Subtype")) == "Widget") yield return widget;
    }
}
