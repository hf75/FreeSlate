namespace FreeSlate.Mashup;

/// <summary>
/// What formulas are given from outside: the time, the region, the time zone, and whatever they read. A host gives only
/// what it says it gives; everything else is refused, and the formula that asked for it has an error in its place.
/// </summary>
public interface IMashupHost
{
    /// <summary>The region whose way of writing numbers and dates formulas follow where they name none (<c>Culture.Current</c>): "en-US", "de-DE".</summary>
    string Region => "en-US";

    /// <summary>The moment it is, in the time of the place the formulas run for (<c>DateTimeZone.LocalNow</c>).</summary>
    DateTimeOffset Now => throw Refused("the clock");

    /// <summary>The time zone of that place, by which moments are told in local time (<c>DateTimeZone.ToLocal</c>).</summary>
    TimeZoneInfo TimeZone => throw Refused("the time zone");

    /// <summary>The error of a formula that asks for what the host does not give.</summary>
    static MException Refused(string what, MValue? detail = null) => new("DataSource.Error", $"The formula asked for {what}, which it is not given here.", detail);
}
