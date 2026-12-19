namespace FreeSlate.Pdf;

sealed partial class PdfFile
{
    sealed partial class FontChecks
    {
        readonly HashSet<Dict> checkedUnicodeMaps = [];

        // ISO 32000-2 EC3, Table 125a. The four keys are optional even
        // on a base stream. Check the collection here independently of
        // the font's Encoding (notably for Identity-H and Identity-V).
        void CheckUnicodeMaps(Dict first)
        {
            for (Dict? map=first; map is { Stream:not null } && checkedUnicodeMaps.Add(map);
                 map=Get(map,"UseCMap") as Dict)
            {
                Charge();
                if (Get(map,"Type") is not (null or "CMap"))
                    Error(map,"9.10.3","cmapType","Expected CMap as ToUnicode stream type.");
                if (Get(map,"CMapName") is not (null or string))
                    Error(map,"9.10.3","cmapName","A ToUnicode CMapName must be a name.");
                if (Get(map,"CIDSystemInfo")!=null) SystemInfo(map);
                if (Get(map,"WMode") is { } mode && (!file.IsInteger(mode) || mode is not (0.0 or 1.0)))
                    Error(map,"9.10.3","cmapMode","A ToUnicode WMode must be integer 0 or 1.");
            }
        }
    }
}

sealed partial class PdfFont
{
    // Compare each level with its own immediate parent. A second local
    // declaration needs the original inherited value, not the result
    // of the first declaration in the same level.
    sealed class BaseMappings(PdfFont font)
    {
        readonly Dictionary<(int Size,int Code,bool Notdef),int?> ids = [];
        readonly Dictionary<(int Size,int Code),string?> text = [];

        public bool SameId((int Size,int Code) key,bool notdef,int id)
        {
            var index=(key.Size,key.Code,notdef);
            if (!ids.TryGetValue(index,out var original))
            {
                var values=notdef ? font.notdefs : font.cids;
                ids[index]=original=values.TryGetValue(key,out var local) ? local :
                    font.predefined?.Cid(key.Size,(uint)key.Code,notdef) ??
                    (!notdef && font.identity && key.Size==2 ? key.Code : null);
            }
            return original==id;
        }

        public bool SameText((int Size,int Code) key,string mapped)
        {
            if (!text.TryGetValue(key,out var original))
            {
                text[key]=original=font.unicode.TryGetValue(key,out var local) ? local :
                    font.unicodeParent is { } parent && key.Size==2 && (uint)key.Code<parent.Length ?
                    parent[key.Code] : null;
            }
            return original==mapped;
        }
    }
}
