"""F.3.10, F.4. Match thumbnail and attachment intervals to actual edges."""
import struct
import unittest
import zlib

import test_pdf as core
import test_validation as diag
import test_linearization_hints as hints
from test_linear_layout import obj


def package(modern,*,shared=False,foreign=False,orphan=False,file_count=4,unused=False):
    # Opening page, second page, optional shared file groups, then part 9.
    # Both thumbnails refer to one indexed palette with an indirect lookup.
    shift=4 if shared else 0
    tree,thumb,palette,spec=3+shift,4+shift,6+shift,8+shift
    asset=3 if shared else 9
    params=spec+1 if shared else 13
    high=params+1
    opening=high+2
    hint=high+4
    def page(number,image):
        return obj(number,b"<< /Type /Page /Parent %d 0 R /MediaBox [0 0 120 90] "
                   b"/Resources << >> /Thumb %d 0 R /Contents %d 0 R >>"%(tree,image,number+1))
    first=[page(opening,thumb),obj(opening+1,core.stream(core.RED))]
    low={1:page(1,thumb+1),2:obj(2,core.stream(b"0 1 0 rg 0 0 120 90 re f"))}
    extra=b"/Resources << /ColorSpace << /Also %d 0 R >> >>"%palette if foreign else b""
    low[tree]=obj(tree,b"<< /Type /Pages /Count 2 /Kids [%d 0 R 1 0 R] "%opening+extra+b" >>")
    for number in (thumb,thumb+1):
        header=(b"/Type /XObject /Subtype /Image /ColorSpace %d 0 R /Width 1 /Height 1 "
                b"/BitsPerComponent 8"%palette)
        low[number]=obj(number,core.stream(b"\x00",header))
    link=b"<5BADAF>" if orphan else b"%d 0 R"%(palette+1)
    low[palette]=obj(palette,b"[/Indexed /DeviceRGB 0 "+link+b"]")
    low[palette+1]=obj(palette+1,b"<5BADAF>")
    low[spec]=obj(spec,b"<< /Type /Filespec /F (ASSET.BIN) /UF (ASSET.BIN) /Desc (Asset) "
                  b"/EF << /F %d 0 R /UF %d 0 R >> >>"%(asset,asset))
    packed=zlib.compress(b"A")
    parameter=b"" if unused else b"/Params %d 0 R"%params
    header=(b"<< /Type /EmbeddedFile /Length %d 0 R /Filter %d 0 R /DecodeParms %d 0 R "
            b"/Subtype /application#2Foctet-stream "%(asset+1,asset+2,asset+3))
    low[asset]=obj(asset,header+parameter+b" >>\nstream\n"+packed+b"\nendstream")
    low[asset+1]=obj(asset+1,str(len(packed)).encode())
    low[asset+2]=obj(asset+2,b"/FlateDecode")
    low[asset+3]=obj(asset+3,b"<< /Predictor 1 >>")
    low[params]=obj(params,b"<< /Size 1 >>")
    assert set(low)==set(range(1,high))
    offsets=[0]*(hint+1)
    total=main=boundary=length=0
    def bytes_for(begin,count):
        return sum(len(low[n]) for n in range(begin,begin+count))
    for _ in range(5):
        body=bytearray(core.HEADER.replace(b"1.7",b"2.0") if modern else core.HEADER)
        def put(number,data):
            offsets[number]=len(body)
            body.extend(data)
        def rows(begin,end):
            return b"".join(b"%010d 00000 n \n"%offsets[i] for i in range(begin,end))
        directory=b"xref\n0 %d\n"%high
        declaration=(b"<< /Linearized 1 /L %010d /H [%010d %010d] /O %d /E %010d /N 2 /T %010d >>"%
                     (total,offsets[hint],length,opening,boundary,main+len(directory)-1))
        put(high,obj(high,declaration))
        front=len(body)
        body+=b"xref\n%d 5\n"%high+rows(high,hint+1)
        body+=(b"trailer\n<< /Size %d /Root %d 0 R /ID [<11223344556677889900aabbccddeeff>"
               b"<11223344556677889900aabbccddeeff>] /Prev %010d >>\nstartxref\n0\n%%%%EOF\n"%
               (hint+1,high+1,main))
        put(high+1,obj(high+1,b"<< /Type /Catalog /Pages %d 0 R /Names << /EmbeddedFiles "
                       b"<< /Names [(ASSET.BIN) %d 0 R] >> >> >>"%(tree,spec)))
        logical=len(body)
        size=sum(map(len,first))
        def location(id):
            return logical+size+bytes_for(1,id-1)
        payload=struct.pack(">IIHIHIHIHHHHH",2,logical,0,0,16,0,16,0,16,0,2,0,1)
        payload+=hints.column(16,[size,bytes_for(1,2)])
        payload+=hints.column(16,[len(first[0]),len(low[1])])
        payload+=hints.column(16,[len(first[1]),len(low[2])])
        entries=b"/S %d "%len(payload)
        lengths=[size]+([bytes_for(3,2),bytes_for(5,2)] if shared else [])
        payload+=struct.pack(">IIIIHIH",3 if shared else 0,location(3) if shared else 0,
                             1,len(lengths),2,0,16)
        payload+=hints.column(16,lengths)+hints.column(1,[0]*len(lengths))+hints.column(2,[1]*len(lengths))
        entries+=b"/T %d "%len(payload)
        payload+=struct.pack(">IIIHIHIHIIII",thumb,location(thumb),2,0,0,16,1,0,
                             palette,location(palette),2,bytes_for(palette,2))
        payload+=hints.column(16,[len(low[thumb]),len(low[thumb+1])])
        entries+=b"/B %d "%len(payload)
        payload+=struct.pack(">IIIHHHH",asset,location(asset),1,4,3,16,2)
        links=([1,2] if file_count==4 else [1]) if shared else []
        count=0 if shared else file_count
        payload+=hints.column(4,[asset])+hints.column(3,[count])
        payload+=hints.column(16,[bytes_for(asset,count)])+hints.column(2,[len(links)])
        if links:payload+=hints.column(2,links)
        primary=obj(hint,core.stream(payload,entries))
        length=len(primary)
        put(hint,primary)
        for i,chunk in enumerate(first,opening):put(i,chunk)
        boundary=len(body)
        for i in range(1,high):put(i,low[i])
        main=len(body)
        body+=directory+b"0000000000 65535 f \n"+rows(1,high)
        body+=b"trailer\n<< /Size %d >>\nstartxref\n%d\n%%%%EOF\n"%(high,front)
        total=len(body)
    return bytes(body)


class TestLinearAuxiliaryGraph(unittest.TestCase):
    setUp=core.TestImport.setUp
    validate=diag.TestValidation.validate
    call=hints.TestLinearizedHints.call

    def test_linearized_thumbnail_reachability_and_exclusive_ownership(self):
        for modern in (False,True):
            self.validate(package(modern))
            groups=self.call("hints")
            self.assertEqual(groups["DocumentGroups"]["T"]["ObjectCount"],2)
            self.assertEqual([item["Page"] for item in groups["Thumbnails"]],[1,2])
            foreign=self.validate(package(modern,foreign=True),"LinearThumbnailReference")
            self.assertEqual(foreign["LinearThumbnailReference"]["ObjectNumber"],3)
            orphan=self.validate(package(modern,orphan=True),"LinearThumbnailUnused")
            self.assertEqual(orphan["LinearThumbnailUnused"]["ObjectNumber"],7)

    def test_linearized_attachment_access_objects_require_coverage(self):
        for modern in (False,True):
            for count in (1,2,3):
                issues=self.validate(package(modern,file_count=count),"LinearEmbeddedDependency")
                issue=issues["LinearEmbeddedDependency"]
                self.assertEqual(issue["ObjectNumber"],9+count)
                self.assertEqual(issue["Clause"],"F.4.7" if modern else "F.4.6")
            self.validate(package(modern,file_count=4))
            self.validate(package(modern,file_count=5))
            issues=self.validate(package(modern,file_count=5,unused=True),"LinearEmbeddedUnrelated")
            self.assertEqual(issues["LinearEmbeddedUnrelated"]["ObjectNumber"],13)

    def test_linearized_shared_file_references_supply_filter_and_parameters(self):
        for modern in (False,True):
            self.validate(package(modern,shared=True))
            attachment,=self.call("hints")["EmbeddedFiles"]
            self.assertEqual(attachment["SharedIds"],[1,2])
            self.assertIsNone(attachment["Group"])
            issue=self.validate(package(modern,shared=True,file_count=2),"LinearEmbeddedDependency")
            self.assertEqual(issue["LinearEmbeddedDependency"]["ObjectNumber"],5)
