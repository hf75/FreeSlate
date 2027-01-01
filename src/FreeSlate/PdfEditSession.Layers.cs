using FreeSlate.Pdf;

namespace FreeSlate;

public sealed partial class PdfEditSession
{
    int[] ChosenLayers(IReadOnlyList<int> layers)
    {
        ArgumentNullException.ThrowIfNull(layers);
        int count = document.Layers.Count;
        if (layers.Any(l => l < 0 || l >= count)) throw new ArgumentOutOfRangeException(nameof(layers),"Expected numbers of layers of the document.");
        return layers.Distinct().ToArray();
    }

    /// <summary>Give a layer another name.</summary>
    /// <param name="layer">Its <see cref="PdfLayer.Index"/> among <see cref="PdfDocument.Layers"/>.</param>
    public void RenameLayer(int layer,string name)
    {
        ChosenLayers([layer]);
        ArgumentException.ThrowIfNullOrWhiteSpace(name);
        if (name.Length > 1000) throw new ArgumentException("Expected a shorter name.",nameof(name));
        if (document.Layers[layer].Name == name) return;
        Step("Rename layer",(pdf,plan) => pdf.BuildLayerName(plan,layer,name));
    }

    /// <summary>Take layers away with everything that stands on them, whether it is shown at the moment or not. What can be seen as long
    /// as one of them is off stays. The numbers of the layers behind them change.</summary>
    /// <param name="layers">Some <see cref="PdfLayer.Index"/> among <see cref="PdfDocument.Layers"/>.</param>
    public void DeleteLayers(params IReadOnlyList<int> layers)
    {
        if (ChosenLayers(layers) is not { Length:>0 } some) return;
        Settle(some.Length == 1 ? "Delete layer" : "Delete layers",some.ToDictionary(l => l,_ => false));
    }

    /// <summary>Make layers a part of their pages. What stands on them and is shown stays, and nobody can switch it off any more. What is
    /// hidden at the moment (<see cref="PdfDocument.SetLayerVisible"/>) goes. Layers that are shown on the screen only, or on paper only, are
    /// what they are on the screen.</summary>
    /// <param name="layers">Some <see cref="PdfLayer.Index"/> among <see cref="PdfDocument.Layers"/>, all without it.</param>
    public void FlattenLayers(IReadOnlyList<int>? layers = null)
    {
        var now = document.Layers;
        if (ChosenLayers(layers ?? now.Select(l => l.Index).ToArray()) is not { Length:>0 } some) return;
        Settle("Flatten layers",some.ToDictionary(l => l,l => now[l].Visible));
    }

    void Settle(string name,IReadOnlyDictionary<int,bool> layers)
    {
        document.RequireContentChange();
        Step(name,(pdf,plan) => pdf.BuildHiddenData(plan,PdfHiddenData.HiddenLayers,remove:true,default,CancellationToken,layers));
    }
}
