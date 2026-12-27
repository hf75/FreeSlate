using FreeSlate.Models;

namespace FreeSlate;

/// <summary>
/// Draws 3D models (binary glTF 2.0, .glb) as Office draws them in its documents: in its studio light, seen from the front
/// or as wanted. Documents take models too: <see cref="PresentationDocument.AddModel"/>,
/// <see cref="WordDocument.InsertModel"/>, <see cref="Xlsx.Worksheet.AddModel"/>.
/// </summary>
public static class ModelConverter
{
    /// <summary>The pose a document gives a new model: seen from the front, all of it.</summary>
    /// <exception cref="ArgumentException">The bytes are no model file, or have nothing to see.</exception>
    public static ModelPose Pose(byte[] model) => StandingModel.New(model, 1).Pose;

    /// <summary>A picture (PNG) of the model, as large as it can be in so many pixels, on a clear ground.</summary>
    /// <param name="pose">How it stands: <see cref="Pose"/>, changed as wanted; null for a new model's.</param>
    /// <exception cref="ArgumentException">The bytes are no model file, or have nothing to see.</exception>
    public static byte[] ToPng(byte[] model, int width, int height, ModelPose? pose = null)
    {
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(width);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(height);
        if ((long)width * height > 100_000_000)
            throw new ArgumentOutOfRangeException(nameof(width), "The picture would have more than 100 million pixels.");
        return StandingModel.New(model, 1).Drawn(width, height, pose);
    }
}
