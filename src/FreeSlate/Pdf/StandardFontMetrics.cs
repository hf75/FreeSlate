namespace FreeSlate.Pdf;

// Numeric measurements extracted from the 14 Adobe core AFM files.
// See Adobe-AFM-NOTICE.txt. Symbol and ZapfDingbats lack Latin baseline
// metrics. Their outer vertical bounds serve as ascender and descender.
static class StandardFontMetrics
{
    internal static Dict? For(string name)
    {
        Dict Face(double flags,double left,double bottom,double right,double top,double angle,
            double ascent,double descent,double stemV,double stemH,double? cap=null,double? xHeight=null) =>
            new()
            {
                ["Type"]="FontDescriptor",["FontName"]=name,["Flags"]=flags,
                ["FontBBox"]=new object[] {left,bottom,right,top},["ItalicAngle"]=angle,
                ["Ascent"]=ascent,["Descent"]=descent,["StemV"]=stemV,["StemH"]=stemH,
                ["CapHeight"]=cap,["XHeight"]=xHeight
            };
        return name switch
        {
            "Courier" => Face(33,-23,-250,715,805,0,629,-157,51,51,562,426),
            "Courier-Bold" => Face(33,-113,-250,749,801,0,629,-157,106,84,562,439),
            "Courier-BoldOblique" => Face(97,-57,-250,869,801,-12,629,-157,106,84,562,439),
            "Courier-Oblique" => Face(97,-27,-250,849,805,-12,629,-157,51,51,562,426),
            "Helvetica" => Face(32,-166,-225,1000,931,0,718,-207,88,76,718,523),
            "Helvetica-Bold" => Face(32,-170,-228,1003,962,0,718,-207,140,118,718,532),
            "Helvetica-BoldOblique" => Face(96,-174,-228,1114,962,-12,718,-207,140,118,718,532),
            "Helvetica-Oblique" => Face(96,-170,-225,1116,931,-12,718,-207,88,76,718,523),
            "Symbol" => Face(4,-180,-293,1090,1010,0,1010,-293,85,92),
            "Times-Bold" => Face(34,-168,-218,1000,935,0,683,-217,139,44,676,461),
            "Times-BoldItalic" => Face(98,-200,-218,996,921,-15,683,-217,121,42,669,462),
            "Times-Italic" => Face(98,-169,-217,1010,883,-15.5,683,-217,76,32,653,441),
            "Times-Roman" => Face(34,-168,-218,1000,898,0,683,-217,84,28,662,450),
            "ZapfDingbats" => Face(4,-1,-143,981,820,0,820,-143,90,28),
            _ => null
        };
    }
}
