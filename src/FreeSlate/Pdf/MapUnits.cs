namespace FreeSlate;

/// <summary>Preferred horizontal, area and angular units in a geospatial
/// registration. Elevations and source registration values are unchanged.</summary>
public sealed record PdfMapUnits(string Linear,string Area,string Angular)
{
    const double Foot=.3048,SurveyFoot=1200d/3937,Mile=5280*Foot;

    public double MetresPerUnit => Linear switch
    {
        "M"=>1,"KM"=>1000,"FT"=>Foot,"USFT"=>SurveyFoot,"MI"=>Mile,"NM"=>1852,
        _=>throw new InvalidDataException("Invalid geospatial length unit.")
    };

    // SQFT is the survey square foot. A uses the international acre.
    public double SquareMetresPerUnit => Area switch
    {
        "SQM"=>1,"HA"=>10000,"SQKM"=>1_000_000,"SQFT"=>SurveyFoot*SurveyFoot,
        "A"=>43560*Foot*Foot,"SQMI"=>Mile*Mile,
        _=>throw new InvalidDataException("Invalid geospatial area unit.")
    };

    public double DegreesPerUnit => Angular switch
    {
        "DEG"=>1,"GRD"=>.9,_=>throw new InvalidDataException("Invalid geospatial angular unit.")
    };

    internal static PdfMapUnits? Read(string[] values)
    {
        if (values is not ["M" or "KM" or "FT" or "USFT" or "MI" or "NM",
            "SQM" or "HA" or "SQKM" or "SQFT" or "A" or "SQMI","DEG" or "GRD"]) return null;
        return new(values[0],values[1],values[2]);
    }
}
