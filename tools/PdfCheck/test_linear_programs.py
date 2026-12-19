"""F.3.7 and F.4. Advance through long generated programs at operator boundaries."""
import json
import random
import re
import subprocess
import unittest

import pymupdf as mu
from PIL import Image

import test_pdf as core
import test_linear_writing as writer
import test_validation as diag


def strokes(n=2600,second=None):
    # The first translucent resource is shared. Two later resources are
    # local to the individual output pages. Their exact names are assigned
    # by the graphics exporter and are discovered in the emitted program.
    def drawing(page,n):
        items=[b"1 0 0 rg 0 0 120 90 re f\n"]
        for i in range(n):
            if i==n//2:items.append(b"/A gs\n")
            if i==3*n//4:items.append(b"/B gs\n")
            if i==7*n//8:items.append(b"/C gs\n")
            values=((i*19%251)/251,(i*47%251)/251,(i*3%251)/251,(i*37+page*5)%117,i*69%88)
            items.append(("%.3f %.3f %.3f rg %d %d 2 2 re f\n"%values).encode())
        items.append(b"0 1 0 rg 50 30 55 42 re f\n")
        return b"".join(items)
    def page(i):
        return (b"<< /Type /Page /Parent 2 0 R /Resources << /ExtGState << "
                b"/A << /ca 0.79 >> /B << /ca 0.%d >> /C << /ca 0.%d >> >> >> "
                b"/Contents %d 0 R >>"%(65+i,23+i,4+2*i))
    pages=b"<< /Type /Pages /MediaBox [0 0 120 90] /Count 2 /Kids [3 0 R 5 0 R] >>"
    return core.pdf(drawing(0,n),extra={2:pages,3:page(0),5:page(1),6:core.stream(drawing(1,second or n))})


class TestLinearPrograms(unittest.TestCase):
    setUp=core.TestImport.setUp
    write=writer.TestLinearWriting.write
    positions=writer.TestLinearWriting.positions
    validate=diag.TestValidation.validate

    def hints(self):
        result=subprocess.run([*core.CHECK,"hints",self.target],capture_output=True,timeout=60)
        self.assertEqual(result.returncode,0,result.stderr)
        return json.loads(result.stdout)

    def test_linearized_large_program_ranges_interleave_new_resources(self):
        for options in ((),("--pdf20",)):
            source=strokes()
            data=self.write(source,*options)
            rows=self.positions(data,1,2)
            self.validate(data)
            hints=self.hints()
            self.assertEqual(hints["Denominator"],16)
            self.source.write_bytes(source)
            control=self.out/("reference-%d.pdf"%len(options))
            proc=subprocess.run([*core.CHECK,"static-copy",self.source,control,*options],
                                capture_output=True,timeout=60)
            self.assertEqual(proc.returncode,0,proc.stderr)
            # Recreate the unsplit program from the original source.
            with mu.open(stream=data,filetype="pdf") as doc,mu.open(control) as original:
                self.assertFalse(doc.is_repaired)
                for page,entry in zip(doc,hints["Pages"],strict=True):
                    group=entry["Group"]
                    parts=page.get_contents()
                    self.assertGreaterEqual(len(parts),3)
                    self.assertEqual(rows[parts[0]],group["Offset"]+entry["ContentOffset"])
                    last=data.index(b"\nendstream\nendobj\n",rows[parts[-1]])+len(b"\nendstream\nendobj\n")
                    self.assertEqual(last,rows[parts[0]]+entry["ContentLength"])
                    program=b"".join(doc.xref_stream(obj) for obj in parts)
                    old=original[page.number]
                    self.assertEqual(program,b"".join(original.xref_stream(obj) for obj in old.get_contents()))
                    self.assertTrue(page.get_pixmap().samples==old.get_pixmap().samples)
                    self.assertTrue(any(parts[i+1]>parts[i]+1 for i in range(len(parts)-1)))
                    for part in parts[:-1]:
                        self.assertTrue(doc.xref_stream(part).endswith(b"f\n"))

    def test_linearized_shared_fraction_tracks_the_generated_operator(self):
        for count,other in ((80,80),(80,2600),(2600,2600)):
            data=self.write(strokes(count,other),"--pdf20","--open","2")
            rows=self.positions(data,2,2)
            hints=self.hints()
            denominator=hints["Denominator"]
            self.assertEqual(denominator,1 if other==80 else 16)
            self.assertEqual(hints["Pages"][1]["Numerators"],[])
            with mu.open(stream=data,filetype="pdf") as doc:
                page=doc[0]
                parts=page.get_contents()
                self.assertEqual(len(parts)==1,count==80)
                programs=[doc.xref_stream(obj) for obj in parts]
                program=b"".join(programs)
                first_uses={}
                for item in re.finditer(rb"/(\w+) gs\b",program):
                    kind,ref=doc.xref_get_key(page.xref,"Resources/ExtGState/"+item[1].decode())
                    self.assertEqual(kind,"xref")
                    obj=int(ref.split()[0])
                    first_uses.setdefault(obj,item.start())
                left=0
                for part,chunk in zip(parts,programs,strict=True):
                    for obj,pos in first_uses.items():
                        if left<=pos<left+len(chunk):
                            self.assertLess(rows[obj],rows[part])
                    left+=len(chunk)
                entry=hints["Pages"][0]
                expected=[]
                for shared in entry["Group"]["SharedIds"]:
                    obj=hints["SharedGroups"][shared]["FirstObject"]
                    expected.append(first_uses[obj]*denominator//len(program))
                self.assertEqual(entry["Numerators"],expected)
                self.assertEqual(any(expected),other>80)

    def test_linearized_generated_progress_reuses_split_page_bytes(self):
        for options in ((),("--pdf20",)):
            data=self.write(strokes(),*options)
            preview=self.out/("progress-%d"%len(options))
            reference=self.out/("render-%d"%len(options))
            ordinary=self.out/("static-%d.pdf"%len(options))
            def run(*values):
                proc=subprocess.run([*core.CHECK,*values],capture_output=True,timeout=120)
                self.assertEqual(proc.returncode,0,proc.stderr[:250])
                return proc.stdout
            run("static-copy",self.source,ordinary,*options)
            run("render",ordinary,reference,"72")
            report=json.loads(run("preview-session",self.target,preview,"1,2,2","--progress"))
            first,second,repeat=report["Results"]
            self.assertLess(first["BytesRead"],second["BytesRead"])
            self.assertEqual(second["BytesRead"],repeat["BytesRead"])
            self.assertEqual(repeat["Plan"],[])
            for row in (first,second):
                stages=row["Stages"]
                self.assertEqual(stages[0]["Stage"],"Interaction")
                self.assertGreaterEqual(len(stages),4)
                self.assertLess(stages[1]["BytesRead"],stages[-1]["BytesRead"])
                self.assertTrue(all(stage["Stage"]=="Content" for stage in stages[1:]))
                path=reference/("page-%d.png"%row["Number"])
                with Image.open(path) as old,Image.open(preview/row["Image"]) as fresh:
                    self.assertTrue(old.convert("RGBA").tobytes()==fresh.convert("RGBA").tobytes())
            self.assertEqual(self.target.read_bytes(),data)

    def test_linearized_deferred_images_follow_their_first_paint(self):
        rng=random.Random(286)
        def image():
            return core.stream(rng.randbytes(16*16*3),b"/Type /XObject /Subtype /Image "
                               b"/ColorSpace /DeviceRGB /Width 16 /Height 16 /BitsPerComponent 8")
        page=(b"<< /Type /Page /Parent 2 0 R /Resources << /XObject "
              b"<< /Alpha 5 0 R /Beta 6 0 R /Gamma 7 0 R >> >> /Contents 4 0 R >>")
        drawing=b"".join(b"q 30 0 0 30 %d 20 cm /%s Do Q\n"%(30*i,name)
                         for i,name in enumerate((b"Gamma",b"Alpha",b"Gamma",b"Beta")))
        data=self.write(core.pdf(drawing,extra={3:page,5:image(),6:image(),7:image()}),"--pdf20")
        self.validate(data)
        rows=self.positions(data,1,1)
        with mu.open(stream=data,filetype="pdf") as doc:
            page=doc[0]
            bindings={item[7].encode():item[0] for item in page.get_images()}
            invoked=re.findall(rb"/(\w+) Do\b",page.read_contents())
            offsets=list(dict.fromkeys(rows[bindings[name]] for name in invoked))
            self.assertGreaterEqual(len(offsets),3)
            self.assertEqual(offsets,sorted(offsets))
            self.assertGreater(min(offsets),rows[page.get_contents()[-1]])
