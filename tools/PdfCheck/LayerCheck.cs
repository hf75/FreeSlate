using FreeSlate;

/// <summary>Layers that get another name, go, or become a part of their pages.</summary>
static class LayerCheck
{
    internal static bool Apply(PdfEditSession session,EditCheck.Change step)
    {
        if (step.Do is not ("rename layer" or "delete layers" or "flatten layers")) return false;
        foreach (var (layer,shown) in step.Layers ?? []) session.Document.SetLayerVisible(layer,shown);
        switch (step.Do)
        {
            case "rename layer": session.RenameLayer(step.Index,step.To!); break;
            case "delete layers": session.DeleteLayers(step.Indices!); break;
            default: session.FlattenLayers(step.Indices); break;
        }
        ReadingCheck.Read = session.Document.Layers.Select(l => new { l.Name,l.Visible }).ToArray();
        return true;
    }
}
