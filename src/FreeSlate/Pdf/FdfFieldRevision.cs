using System.Security.Cryptography.X509Certificates;
using FreeSlate.Pdf;

namespace FreeSlate;

public sealed partial class PdfDocument
{
    /// <summary>Apply a field-only FDF to an independent copy of the stored PDF,
    /// including flags, choice formatting and push-button graphics. Named files
    /// are resolved only against caller-supplied documents. Local actions require
    /// separate authorization and are never run during import. For values alone
    /// use ImportFdf. Supply credentials again to verify an encrypted result.</summary>
    public IReadOnlyList<string> WriteFdfFieldsCopy(Stream output,PdfFdfDocument data,
        IReadOnlyDictionary<string,PdfDocument>? appearanceFiles=null,bool allowLocalActions=false,
        string? password=null,X509Certificate2? certificate=null,CancellationToken cancellationToken=default)
    {
        ObjectDisposedException.ThrowIf(disposed,this);
        CheckNewOutput(output);
        ArgumentNullException.ThrowIfNull(data);
        cancellationToken.ThrowIfCancellationRequested();
        if (inActionCallback) throw new InvalidOperationException("Reentrant FDF field import.");
        if (data.Fields.Count==0 || data.Pages.Count!=0 || data.Annotations.Count!=0 ||
            data.HasDifferences || data.HasScripts || data.EmbeddedCount!=0 || data.HasEmbeddedForm)
            throw new NotSupportedException("Expected a field-only FDF without scripts or embedded files.");
        if (HasXfa) throw new NotSupportedException("Changing attributes in a linked XFA form needs a package update.");
        if (!AccessRights.CanFillForms || !AccessRights.CanEditForms)
            throw new UnauthorizedAccessException("PDF permissions prohibit editing interactive fields.");
        RequireDocumentChange();
        if (data.Identifiers.Count>0 && !file.MatchesFdfId(data.Identifiers[0]))
            throw new InvalidDataException("This FDF names a different PDF identifier.");

        var plan=file.CreatePlan();
        var composer=new FdfComposer(this,plan,cancellationToken);
        var names=composer.UpdateFields(data,appearanceFiles,allowLocalActions);
        CommitFdfCopy(output,plan,composer,names,0,password,certificate,cancellationToken);
        return data.Fields.Select(f=>f.Name).ToList().AsReadOnly();
    }

    sealed partial class FdfComposer
    {
        readonly Dictionary<string,PdfDocument> given=new(StringComparer.Ordinal);
        readonly Dictionary<string,byte[]?[]> optionStyles=new(StringComparer.Ordinal);
        readonly HashSet<string> changedIcons=new(StringComparer.Ordinal);
        PdfFile input=null!;
        bool localActions;

        void AuthorizeSources(PdfFdfDocument data,IReadOnlyDictionary<string,PdfDocument>? templateFiles)
        {
            input=data.Source;
            // Exact keys only, even when the caller uses a case-insensitive map.
            if (templateFiles!=null)
                foreach (var (key,doc) in templateFiles)
                {
                    Charge();
                    ArgumentNullException.ThrowIfNull(doc);
                    given.Add(key,doc);
                }
        }

        PdfDocument PageSource(PdfFdfPageReference page) => page.File==null ? target :
            given.TryGetValue(page.File,out var source) ? source :
            throw new InvalidDataException("No authorized document for the external FDF template.");

        internal List<string> UpdateFields(PdfFdfDocument data,IReadOnlyDictionary<string,PdfDocument>? files,bool authorized)
        {
            AuthorizeSources(data,files);
            localActions=authorized;
            var file=target.file;
            var form=file.Dictionary(file.Catalog.Get("AcroForm"));
            file.WalkFields(file.Array(form?.Get("Fields")),(Prefix:"",Root:true),IndexField);
            var checkedWidgets=new HashSet<Dict>();
            var terminals=new List<string>();
            foreach (var attr in data.Fields)
            {
                Charge();
                if (!names.TryGetValue(attr.Name,out var node))
                    throw new InvalidDataException("Unknown FDF field name.");
                if (node.Terminal)
                {
                    var field=target.Binding(attr.Name).Field;
                    if (field.Type is not ("Tx" or "Ch" or "Btn") ||
                        field.Type=="Tx" && (field.Flags & (1<<13 | 1<<20))!=0)
                        throw new NotSupportedException("Cannot replace a password, file selection or signature.");
                    if (field.Type=="Ch" && attr.Options==null)
                        throw new InvalidDataException("A choice field in a structural FDF import requires Opt.");
                    terminals.Add(attr.Name);
                    if (node.Kids.Count==0 && file.Name(node.Body.Get("Subtype"))=="Widget")
                        node.Widgets.Add(node.Body);
                    if (node.Kids.Count!=0 && node.Kids.Count!=node.Widgets.Count)
                        throw new InvalidDataException("Invalid FDF target widget list.");
                    foreach (var widget in node.Widgets)
                    {
                        Charge();
                        if (widget.Number==null || !checkedWidgets.Add(widget) || file.Name(widget.Get("Subtype"))!="Widget" ||
                            widget!=node.Body && file.FieldParent(widget)!=node.Body)
                            throw new InvalidDataException("Unattached, direct or shared FDF target widget.");
                    }
                }
                ApplyAttributes(attr.Name,node,attr);
            }
            return terminals;
        }

        void OptionFormatting(string name,FieldNode node,PdfFdfField attr)
        {
            string? type=node.Original ? target.Binding(name).Field.Type : node.Body.Get("FT") as string;
            if (type!="Ch" || attr.OptionDetails==null)
                throw new InvalidDataException("FDF options require a choice field.");
            int effective=node.Flags ?? (node.Original ? target.Binding(name).Field.Flags :
                (int)target.file.Num(node.Body.Get("Ff")));
            var items=attr.OptionDetails.ToArray();
            Charge(items.Length);
            // Keep each DA with its item. PDF Opt pairs denote export and
            // display strings and must never contain a formatting program.
            if ((effective & (1<<19))!=0)
                items=items.OrderBy(o=>o.Text,StringComparer.InvariantCulture).ToArray();
            if (items.Any(o=>o.AppearanceHex?.Length>131072))
                throw new InvalidDataException("FDF option default appearance limit.");
            optionStyles[name]=items.Select(o=>o.AppearanceHex==null ? null : Convert.FromHexString(o.AppearanceHex)).ToArray();
            Set(node,"Opt",items.Select(o=>(object)PdfFile.TextBytes(o.Text)).ToArray());
            Set(node,"I",null);
            Set(node,"TI",null);
            refresh.Add(name);
        }

        void ApplyOptionStyles(PdfDocument assembled)
        {
            foreach (var (name,styles) in optionStyles)
                foreach (var widget in assembled.Binding(name).Widgets)
                {
                    Charge();
                    if (assembled.widgetOverrides.TryGetValue(widget,out var copy))
                        copy.ChoiceAppearance=styles;
                }
        }
    }
}
