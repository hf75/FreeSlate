"""Independent, passive graph checks on a new FreeSlate navigation copy."""
from collections import Counter
import math

from pypdf.generic import ArrayObject,ByteStringObject,DictionaryObject,FloatObject
from pypdf.generic import IndirectObject,NameObject,NullObject,NumberObject,TextStringObject


def require(condition,reason):
    if not condition:
        raise ValueError(reason)


def number(n):
    return isinstance(n,(NumberObject,FloatObject)) and math.isfinite(float(n))


def identity(ref):
    require(isinstance(ref,IndirectObject) and ref.generation==0 and ref.idnum>0,"expected an indirect object")
    return ref.idnum


def inspect_navigation(read):
    root = read.root_object
    counts = Counter()
    pages = {identity(p.indirect_reference) for p in read.pages}
    require(len(pages)==len(read.pages),"repeated page")
    used = set(pages)

    def visit(ref):
        key = identity(ref)
        require(key not in used,"shared or cyclic owner")
        used.add(key)
        node = ref.get_object()
        require(isinstance(node,DictionaryObject),"expected a dictionary")
        return key,node

    def destination(array):
        require(isinstance(array,ArrayObject) and len(array)>=2 and identity(array[0]) in pages,
                "destination outside page tree")
        mode = array[1]
        args = array[2:]
        expected = {"/Fit":0,"/FitB":0,"/XYZ":3,"/FitH":1,"/FitV":1,"/FitBH":1,"/FitBV":1,"/FitR":4}
        require(isinstance(mode,NameObject) and len(args)==expected.get(mode),"destination mode or arity")
        require(all(number(n) or isinstance(n,NullObject) and mode!="/FitR" for n in args),"invalid coordinates")
        if mode=="/FitR":
            require(args[0]<args[2] and args[1]<args[3],"empty fit rectangle")
        if mode=="/XYZ":
            require(isinstance(args[2],NullObject) or args[2]>=0,"negative zoom")
        counts["view"+mode] += 1

    def lookup(ref,numeric,depth=0):
        require(depth<16,"excessive tree depth")
        key,node = visit(ref)
        field = "/Nums" if numeric else "/Names"
        require(set(node.keys())==({"/Limits"} if depth else set()) |
                ({"/Kids"} if "/Kids" in node else {field}),"unexpected tree entry")

        def convert(value):
            if numeric:
                require(isinstance(value,NumberObject) and 0<=value<len(pages),"invalid page index")
                return int(value)
            require(isinstance(value,(ByteStringObject,TextStringObject)),"missing byte-string key")
            return value.original_bytes

        if "/Kids" in node:
            kids = node["/Kids"]
            require(1<=len(kids)<=64,"empty or excessive Kids")
            ranges = [lookup(x,numeric,depth+1) for x in kids]
            require(all(a[1]<b[0] for a,b in zip(ranges,ranges[1:])),"overlapping ranges")
            limits = (ranges[0][0],ranges[-1][1])
        else:
            fields = node[field]
            require(0<len(fields)<=128 and len(fields)%2==0,"bad pair count")
            keys = [convert(v) for v in fields[::2]]
            require(all(a<b for a,b in zip(keys,keys[1:])),"keys out of order")
            for ref in fields[1::2]:
                if isinstance(ref,IndirectObject):
                    member=identity(ref)
                    require(member not in used,"shared or cyclic lookup value")
                    used.add(member)
                    value=ref.get_object()
                else:
                    value=ref
                if numeric:
                    require(isinstance(value,DictionaryObject) and value.keys() <= {"/S","/P","/St"},"unsafe label")
                    require(value.get("/S") in (None,"/D","/R","/r","/A","/a"),"unknown numbering style")
                    if "/St" in value:
                        require(isinstance(value["/St"],NumberObject) and value["/St"]>=1,"bad starting value")
                    if "/P" in value:
                        require(isinstance(value["/P"],(TextStringObject,ByteStringObject)),"bad prefix")
                    counts["labelRanges"] += 1
                else:
                    destination(value)
                    counts["byteDestinations"] += 1
            limits = (keys[0],keys[-1])
        if depth:
            require(tuple(convert(x) for x in node["/Limits"])==limits,"incorrect tree limits")
        elif numeric:
            require(limits[0]==0,"no label for the first page")
        counts["numberNodes" if numeric else "nameNodes"] += 1
        return limits

    def outlines(owner,parent):
        # Check each sibling chain independently. A visible child contributes
        # itself plus its positive count. Validate that count in its own turn.
        levels = [(owner,parent)]
        any_open = False
        root_visible = 0
        for key,entry in levels:
            require("/First" in entry and "/Last" in entry,"missing outline endpoints")
            prev = None
            ref = entry.raw_get("/First")
            visible = 0
            while ref is not None:
                current,node = visit(ref)
                require(node.keys()<={"/Title","/Parent","/Prev","/Next","/First","/Last","/Count","/C","/F","/Dest"},
                        "unexpected outline entry")
                require(identity(node.raw_get("/Parent"))==key,"outline parent")
                require((identity(node.raw_get("/Prev")) if "/Prev" in node else None)==prev,"outline previous sibling")
                require(isinstance(node["/Title"],TextStringObject),"missing outline title")
                if "/Dest" in node:
                    destination(node["/Dest"])
                    counts["targetedBookmarks"] += 1
                else:
                    require("/First" in node,"empty grouping heading")
                if "/First" in node:
                    levels.append((current,node))
                    any_open |= node["/Count"]>0
                else:
                    require("/Last" not in node and "/Count" not in node,"leaf with children")
                visible += 1 + max(0,node.get("/Count",0))
                counts["bookmarks"] += 1
                prev = current
                ref = node.raw_get("/Next") if "/Next" in node else None
            require(identity(entry.raw_get("/Last"))==prev,"outline last sibling")
            if key==owner:
                root_visible=visible
            else:
                require(abs(entry["/Count"])==visible,"outline visible count")
        require(("/Count" in parent)==any_open,"outline root count presence")
        require(parent.get("/Count",root_visible)==root_visible,"outline root count")

    if "/Names" in root:
        _,names = visit(root.raw_get("/Names"))
        require(names.keys()=={"/Dests"},"non-navigation name tree")
        lookup(names.raw_get("/Dests"),False)
    if "/Dests" in root:
        _,legacy = visit(root.raw_get("/Dests"))
        for target in legacy.values():
            destination(target)
            counts["legacyDestinations"] += 1
    if "/PageLabels" in root:
        lookup(root.raw_get("/PageLabels"),True)
    if "/Outlines" in root:
        outline,head = visit(root.raw_get("/Outlines"))
        require(head.get("/Type")=="/Outlines" and head.keys()<={"/Type","/First","/Last","/Count"},
                "unexpected outline root")
        outlines(outline,head)

    for page in read.pages:
        for ref in page.get("/Annots",[]):
            _,entry = visit(ref)
            require(entry.keys()<={"/Type","/Subtype","/P","/Dest","/Rect","/Border","/QuadPoints"},
                    "unexpected link entry")
            require((entry["/Type"],entry["/Subtype"])==("/Annot","/Link") and entry["/Border"]==[0,0,0],
                    "unexpected interactive component")
            require(identity(entry.raw_get("/P"))==identity(page.indirect_reference),"wrong link page")
            destination(entry["/Dest"])
            box = entry["/Rect"]
            require(len(box)==4 and all(number(x) for x in box) and box[0]<box[2] and box[1]<box[3],"link box")
            if "/QuadPoints" in entry:
                points = entry["/QuadPoints"]
                require(len(points)>0 and len(points)%8==0,"quad count")
                for i,x in enumerate(points):
                    require(number(x) and box[i%2]<=x<=box[2+i%2],"quad outside link")
                for start in range(0,len(points),8):
                    q = list(zip(points[start:start+8:2],points[start+1:start+8:2]))
                    a,b,c,d = q
                    area = (b[0]-d[0])*(c[1]-a[1])-(b[1]-d[1])*(c[0]-a[0])
                    require(area>0,"link quadrilateral order or area")
                    counts["quads"] += 1
            counts["links"] += 1
    return dict(counts)
