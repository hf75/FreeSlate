namespace FreeSlate;

/// <summary>
/// How a 3D model stands in a document and how its camera sees it, as Office's Format 3D Model pane has it. A meter is as
/// long as the model's longest side; the model's middle lies at (0, 0, 0), x goes to the right, y up and z toward the
/// viewer.
/// </summary>
public sealed record ModelPose
{
    /// <summary>The degrees the model is turned about its axes, from 0 up to 360: about X first, then Y, then Z.</summary>
    public double RotationX { get; init; }

    public double RotationY { get; init; }
    public double RotationZ { get; init; }

    /// <summary>Where the camera stands, in meters.</summary>
    public (double X, double Y, double Z) Camera { get; init; }

    /// <summary>What the camera looks at, in meters.</summary>
    public (double X, double Y, double Z) LookAt { get; init; }

    /// <summary>The angle the camera sees, in degrees; 0 for one to which far things look as large as near ones.</summary>
    public double FieldOfView { get; init; }

    /// <summary>Whether the frame goes with the model when it is turned, so that all of it shows. Moving the camera ends it.</summary>
    public bool AutoFit { get; init; } = true;

    /// <summary>The pose with the model turned further about one of its own axes, as the arrows of Office's 3D control turn it.</summary>
    /// <param name="axis">'X', 'Y' or 'Z'.</param>
    public ModelPose Turned(char axis, double degrees)
    {
        var (x, y, z) = Models.StandingModel.Further((RotationX, RotationY, RotationZ), axis, degrees);
        return this with { RotationX = x, RotationY = y, RotationZ = z };
    }
}
