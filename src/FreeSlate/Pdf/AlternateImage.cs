namespace FreeSlate.Pdf;

sealed partial class Interpreter
{
    // 8.9.5.4 differs by edition. In 1.7 an invisible base can be
    // replaced. The corrected PDF 2.0 algorithm (#79) instead treats
    // the base OC as a gate, and considers variants only without that
    // gate. The selected stream is not a second invocation of Do.
    readonly Dictionary<Dict, Dict?> selectedImages = [];
    int alternateWork = 1_000_000;

    Dict? AlternateImage(Dict source)
    {
        if (selectedImages.TryGetValue(source, out var cached)) return cached;
        var membership = hidden.MissingProperties ? null : file.Resolve(source.Get("OC"));
        bool modern = file.Version == "2.0";
        if (membership != null)
        {
            if (Visible(membership)) return selectedImages[source] = source;
            if (modern) return selectedImages[source] = null;
        }
        bool printing = membership == null && LayerUsage == "Print";
        bool selectByLayer = !hidden.MissingProperties && (membership != null || modern);
        if (!printing && !selectByLayer) return source;
        var variants = file.Array(source.Get("Alternates"));
        if ((alternateWork -= variants.Length) < 0) throw new InvalidDataException("PDF alternate image limit.");
        Dict? firstVisible = null;
        foreach (var item in variants)
        {
            if (file.Dictionary(item) is not { Stream: null } variant ||
                file.Dictionary(variant.Get("Image")) is not { Stream: not null } image ||
                file.Name(image.Get("Subtype")) != "Image") continue;
            if (printing && file.Resolve(variant.Get("DefaultForPrinting")) is true)
                return selectedImages[source] = image;
            if (selectByLayer && firstVisible == null && file.Resolve(variant.Get("OC")) is { } oc && Visible(oc))
            {
                firstVisible = image;
                if (!printing) break;
            }
        }
        return selectedImages[source] = firstVisible ?? (membership == null ? source : null);
    }
}
