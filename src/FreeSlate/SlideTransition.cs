namespace FreeSlate;

/// <summary>
/// How a slide comes in when the show goes on to it, by the names of PowerPoint's gallery. Of its two zooms the one is <see cref="Zoom"/> and the one that turns as well <see cref="ZoomAndRotate"/>; the forms
/// of its Shape are <see cref="Circle"/>, <see cref="Diamond"/>, <see cref="Plus"/> and <see cref="Rectangle"/>.
/// </summary>
public enum SlideTransitionKind
{
    /// <summary>The slide is there at once.</summary>
    None,
    Cut, Fade, Push, Wipe, Split, Reveal, RandomBars, Circle, Diamond, Plus, Rectangle, Uncover, Cover, Flash, Morph,
    FallOver, Drape, Curtains, Wind, Prestige, Fracture, Crush, PeelOff, PageCurl, Airplane, Origami, Dissolve, Checkerboard, Blinds, Clock, Wedge, Ripple, Honeycomb, Glitter, Vortex, Shred, Switch, Flip, Gallery, Cube,
    Doors, Box, Comb, Zoom, ZoomAndRotate,
    Pan, FerrisWheel, Conveyor, Rotate, Window, Orbit, FlyThrough,
    /// <summary>One of the others, a new one for each show.</summary>
    Random,
    /// <summary>One that FreeSlate has no name for. Given back to <see cref="PresentationDocument.SetTransition"/> it stays what it is.</summary>
    Other,
}

/// <summary>
/// Where a transition moves to, as PowerPoint's object model and the file say it: what goes <see cref="Left"/> is From Right in PowerPoint's menu.
/// </summary>
public enum TransitionDirection
{
    Left, Up, Right, Down, LeftUp, RightUp, LeftDown, RightDown,
    Horizontal, Vertical, In, Out,
    /// <summary>Two halves, divided by a level line, that come together (<see cref="SlideTransitionKind.Split"/>).</summary>
    HorizontalIn,
    HorizontalOut, VerticalIn, VerticalOut,
    /// <summary>From the middle (<see cref="SlideTransitionKind.Ripple"/>).</summary>
    Center,
    Clockwise, Counterclockwise,
}

/// <summary>What else distinguishes the transitions of one kind.</summary>
public enum TransitionVariant
{
    Usual,
    /// <summary>The slide before goes to black first (<see cref="SlideTransitionKind.Cut"/>, <see cref="SlideTransitionKind.Fade"/>, <see cref="SlideTransitionKind.Reveal"/>).</summary>
    ThroughBlack,
    /// <summary>Six-sided pieces instead of diamonds (<see cref="SlideTransitionKind.Glitter"/>).</summary>
    Hexagons,
    /// <summary>Small rectangles instead of strips (<see cref="SlideTransitionKind.Shred"/>).</summary>
    Rectangles,
    /// <summary>The slide swings back at the end (<see cref="SlideTransitionKind.FlyThrough"/>).</summary>
    Bounce,
    /// <summary>The slide turns over like the pages of a book, both halves of it (<see cref="SlideTransitionKind.PageCurl"/>).</summary>
    Double,
    /// <summary>Texts change word by word (<see cref="SlideTransitionKind.Morph"/>).</summary>
    ByWord,
    /// <summary>Texts change letter by letter (<see cref="SlideTransitionKind.Morph"/>).</summary>
    ByCharacter,
}

/// <summary>
/// How a slide follows the one before it, as the Transitions tab sets it (catalog: transition): the movement, its length and its sound, and what ends the slide.
/// </summary>
/// <param name="Direction">Where it moves to; null for the one the file takes where none is said (to the left, level, outward …). Which a kind has is what PowerPoint's Effect Options show.</param>
public sealed record SlideTransition(SlideTransitionKind Kind, TransitionDirection? Direction = null, TransitionVariant Variant = TransitionVariant.Usual)
{
    /// <summary>A slide that is there at once and waits for a click.</summary>
    public static SlideTransition None { get; } = new(SlideTransitionKind.None);

    /// <summary>In how many places a <see cref="SlideTransitionKind.Clock"/> begins: 1, 2, 3, 4 or 8, and 1 where it goes counterclockwise.</summary>
    public int Spokes { get; init; } = 1;

    /// <summary>How long it takes.</summary>
    public double Seconds { get; init; } = 1;

    /// <summary>Whether a click goes on to the next slide.</summary>
    public bool OnClick { get; init; } = true;

    /// <summary>After how many seconds the show goes on by itself; null for not at all.</summary>
    public double? After { get; init; }

    /// <summary>The sound that plays with it.</summary>
    public SlideSound? Sound { get; init; }

    /// <summary>Whether the sound of a slide before ends here.</summary>
    public bool StopsSound { get; init; }
}
