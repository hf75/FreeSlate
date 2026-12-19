namespace FreeSlate;

/// <summary>Optional host for a single RichMedia annotation. Supply a separate
/// runtime context for each annotation. The stock viewer does not attach a
/// script runtime. State data is opaque and must not be evaluated as code.</summary>
public interface IPdfRichMediaRuntime
{
    /// <summary>Called before reading any activation script. Returning false
    /// leaves script assets untouched. The request uses local asset indices.</summary>
    bool AllowScripts(int mediaIndex,int configuration,IReadOnlyList<int?> assets);

    /// <summary>Deliver a script in array order to the same host environment.
    /// The host controls interpretation and isolation of untrusted data.</summary>
    void ExecuteScript(int position,ReadOnlyMemory<byte> program);

    /// <summary>Supply a copy of the instance data for a load state event.</summary>
    void LoadState(PdfRichInstance instance,PdfRichState state);

    /// <summary>Request data for a save state event. Null omits that instance.</summary>
    PdfRichState? SaveState(int index,PdfRichInstance instance);
}

public sealed partial class PdfRichMediaSession
{
    readonly IPdfRichMediaRuntime? runtime;
    bool invoking;
    internal int MediaIndex => index;

    void Deliver(int id,IReadOnlyList<PdfRichState> state)
    {
        if (runtime==null) return;
        invoking=true;
        try
        {
            var entries=Media.Configurations[id].Instances;
            if ((!Active || Configuration!=id) && Media.ScriptAssets.Count!=0 &&
                runtime.AllowScripts(index,id,Media.ScriptAssets))
            {
                // Check the entire list before handing any script to the host.
                // A reference to an unlisted file is invalid even when the file
                // is used by a playable instance or aliases a known stream.
                var scripts=new List<byte[]>();
                long left=16*1024*1024;
                foreach (var asset in Media.ScriptAssets)
                {
                    if (asset is not int at || document.Media[index].Assets[at].Format.ToLowerInvariant() is not
                        ("" or "application/octet-stream" or "text/javascript" or "application/javascript" or
                         "text/ecmascript" or "application/ecmascript" or "application/x-javascript" or "text/x-javascript"))
                        throw new InvalidDataException("Invalid RichMedia activation script reference.");
                    var bytes=document.ReadMediaAsset(index,at);
                    if ((left-=bytes.Length)<0) throw new InvalidDataException("RichMedia script size limit.");
                    scripts.Add(bytes);
                }
                for (int i=0;i<scripts.Count;i++)
                {
                    ObjectDisposedException.ThrowIf(closed,this);
                    runtime.ExecuteScript(i,scripts[i]);
                }
            }
            foreach (var data in CloneState(state,entries.Count))
            {
                ObjectDisposedException.ThrowIf(closed,this);
                runtime.LoadState(entries[data.Instance],data);
            }
            ObjectDisposedException.ThrowIf(closed,this);
        }
        finally { invoking=false; }
    }
}
