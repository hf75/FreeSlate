using System.Numerics;

namespace FreeSlate.Pdf;

// ISO 32000, 11.3.5. Process components here are additive lightnesses.
// CMYK uses (1-C,1-M,1-Y,1-K), including the independent fourth channel.
// Alpha is separate. A black-only colour therefore cannot be confused with
// a visually similar combination of three other inks.
static class ComponentBlends
{
    // ISO 32000-1 Table 136 tests the source endpoint first. The two
    // corners with both numerator and denominator zero change in -2 Table 134.
    static float Dodge(float b, float s, bool modern) =>
        s >= 1 ? modern && b <= 0 ? 0 : 1 : Math.Min(1, b / (1-s));
    static float Burn(float b, float s, bool modern) =>
        s <= 0 ? modern && b >= 1 ? 1 : 0 : 1 - Math.Min(1, (1-b) / s);
    static float Hard(float b, float s) => s <= .5f ? 2*b*s : 1-2*(1-b)*(1-s);
    static float Soft(float b, float s)
    {
        if (s <= .5f) return b - (1-2*s)*b*(1-b);
        float d = b <= .25f ? ((16*b-12)*b+4)*b : MathF.Sqrt(b);
        return b+(2*s-1)*(d-b);
    }

    static float Lum(Vector3 v) => .3f*v.X + .59f*v.Y + .11f*v.Z;
    static float Low(Vector3 v) => Math.Min(v.X, Math.Min(v.Y,v.Z));
    static float High(Vector3 v) => Math.Max(v.X, Math.Max(v.Y,v.Z));

    static Vector3 Saturation(Vector3 v, Vector3 target)
    {
        float low = Low(v), high = High(v);
        return high <= low ? Vector3.Zero : (v-new Vector3(low))*((High(target)-Low(target))/(high-low));
    }

    static Vector3 Luminosity(Vector3 v, Vector3 target)
    {
        float y = Lum(target);
        v += new Vector3(y-Lum(v));
        float low = Low(v), high = High(v);
        if (low < 0 && y > low) v = new Vector3(y) + (v-new Vector3(y))*(y/(y-low));
        if (high > 1 && high > y) v = new Vector3(y) + (v-new Vector3(y))*((1-y)/(high-y));
        return Vector3.Clamp(v,Vector3.Zero,Vector3.One);
    }

    internal static Vector4 Apply(Vector4 b, Vector4 s, string mode, bool modern)
    {
        switch (mode)
        {
            case "multiply": return b*s;
            case "screen": return b+s-b*s;
            case "darken": return Vector4.Min(b,s);
            case "lighten": return Vector4.Max(b,s);
            case "difference": return Vector4.Abs(b-s);
            case "exclusion": return b+s-2*b*s;
            case "overlay": return new(Hard(s.X,b.X), Hard(s.Y,b.Y), Hard(s.Z,b.Z), Hard(s.W,b.W));
            case "hard-light": return new(Hard(b.X,s.X), Hard(b.Y,s.Y), Hard(b.Z,s.Z), Hard(b.W,s.W));
            case "soft-light": return new(Soft(b.X,s.X), Soft(b.Y,s.Y), Soft(b.Z,s.Z), Soft(b.W,s.W));
            case "color-dodge": return new(Dodge(b.X,s.X,modern), Dodge(b.Y,s.Y,modern), Dodge(b.Z,s.Z,modern), Dodge(b.W,s.W,modern));
            case "color-burn": return new(Burn(b.X,s.X,modern), Burn(b.Y,s.Y,modern), Burn(b.Z,s.Z,modern), Burn(b.W,s.W,modern));
            case "hue": case "saturation": case "color": case "luminosity":
                // 11.3.5.3. Apply the nonseparable function to the CMY
                // complements. Neither luminosity nor saturation includes K.
                Vector3 dst = new(b.X,b.Y,b.Z), src = new(s.X,s.Y,s.Z);
                return mode switch
                {
                    "hue" => new(Luminosity(Saturation(src,dst),dst),b.W),
                    "saturation" => new(Luminosity(Saturation(dst,src),dst),b.W),
                    "color" => new(Luminosity(src,dst),b.W),
                    _ => new(Luminosity(dst,src),s.W)
                };
            default: return s;
        }
    }
}
