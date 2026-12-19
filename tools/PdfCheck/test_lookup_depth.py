"""7.9.6 and 7.9.7. Synthetic lookups with known byte and integer ranges."""
import unittest

from pypdf.generic import IndirectObject
import test_document as doc
import test_navigation_copy as copies
import test_validation as checks
import test_incremental_copy as increments


def branch(parts,first,depth,numeric=False,broken=None):
    low,high,field,pairs=((b"0",b"0",b"Nums",b"0 6 0 R") if numeric else
        (b"(a)",b"<ff>",b"Names",b"(a) 5 0 R (aA) 5 0 R <ff> 5 0 R"))
    last=first+depth
    for i in range(first,last+1):
        bounds=b"" if i==first else b"/Limits ["+low+b" "+(b"1" if broken==i else high)+b"]"
        data=b"/Kids [%d 0 R]"%(i+1) if i<last else b"/"+field+b" ["+pairs+b"]"
        parts[i]=b"<< "+bounds+b" "+data+b" >>"


def nested(modern,depth,broken=None):
    top=8+depth
    items={1:doc.catalog(b"/Names << /Dests 7 0 R >> /PageLabels %d 0 R"%top),
           5:b"[3 0 R /Fit]",6:b"<< /S /D /P (Leaf-) /St 44 >>"}
    branch(items,7,depth)
    branch(items,top,depth,True,broken)
    return checks.base(extra=items,v20=modern)


class TestLookupDepth(unittest.TestCase):
    setUp=checks.TestValidation.setUp
    inspect=doc.TestDocument.inspect
    validate=checks.TestValidation.validate
    report_for=increments.TestIncrementalCopy.validate
    export=copies.TestNavigationCopy.export

    def test_long_branches_reach_name_and_number_values(self):
        for modern in (False,True):
            source=nested(modern,2048)
            self.validate(source)
            self.assertEqual(self.report["ObjectsExamined"],4104)
            self.assertEqual(self.inspect(source,"1")["Page"]["Label"],"Leaf-44")
            read=self.export(source,modern=modern)
            root=read.root_object
            names=root["/Names"]["/Dests"]["/Names"]
            self.assertEqual([x.original_bytes for x in names[::2]],[b"a",b"aA",b"\xff"])
            for ref in names[1::2]:
                self.assertIsInstance(ref,IndirectObject)
                self.assertEqual(ref.get_object()[0],read.pages[0].indirect_reference)
            number,ref=root["/PageLabels"]["/Nums"]
            self.assertEqual(number,0)
            self.assertIsInstance(ref,IndirectObject)
            self.assertEqual(ref.get_object()["/St"],44)
            self.validate(self.last_copy.read_bytes())
            self.assertNotIn("TreeCompositeValue",{a["Code"] for a in self.report["PortabilityAdvice"]})

    def test_deep_limit_location_and_invalid_revisits(self):
        for modern in (False,True):
            bad=nested(modern,512,888)
            self.assertEqual(self.validate(bad,"TreeLimits")["TreeLimits"]["ObjectNumber"],888)
            for child in (b"7 0 R",b"null",b"8 0 R 8 0 R"):
                data=checks.base(extra={1:doc.catalog(b"/Names << /Dests 5 0 R >>"),
                    5:b"<< /Kids [6 0 R] >>",6:b"<< /Limits [(x)(x)] /Kids [7 0 R] >>",
                    7:b"<< /Limits [(x)(x)] /Kids ["+child+b"] >>",
                    8:b"<< /Names [(x) [3 0 R /Fit]] /Limits [(x)(x)] >>"},v20=modern)
                self.validate(data,"TreeKids" if child==b"null" else "TreeNode")

    def test_exact_numeric_order_and_limits_past_binary64(self):
        for modern in (False,True):
            def codes(a,b,high):
                data=checks.base(extra={
                    1:doc.catalog(b"/StructTreeRoot << /Type /StructTreeRoot /ParentTree 5 0 R >>"),
                    5:b"<< /Kids [6 0 R] >>",6:b"<< /Limits [%d %d] /Nums [%d [] %d []] >>"%(a,high,a,b)},
                    v20=modern)
                report=self.report_for(data)
                self.assertTrue(report["Completed"],report["Issues"][:3])
                return {i["Code"] for i in report["Issues"] if i["Clause"]=="7.9.7"}
            for first in (2**53,2**61,-2**62):
                self.assertEqual(codes(first,first+1,first+1),set())
                self.assertEqual(codes(first,first+1,first),{"TreeLimits"})
                self.assertEqual(codes(first+1,first,first),{"TreeOrder"})

    def test_null_keys_wrong_field_and_storage_advice(self):
        for modern in (False,True):
            for entry,field,key,valid in ((b"/Names << /Dests 5 0 R >>",b"Names",b"(A)",b"[3 0 R /Fit]"),
                                           (b"/PageLabels 5 0 R",b"Nums",b"0",b"<< /S /r >>")):
                def make(k,v=valid,extra=b""):
                    return checks.base(extra={1:doc.catalog(entry),5:b"<< /"+field+b" ["+k+b" "+v+b"] "+extra+b" >>",
                                              6:b"null"},v20=modern)
                self.validate(make(key))
                code=[a for a in self.report["PortabilityAdvice"] if a["Code"]=="TreeCompositeValue"]
                self.assertEqual(code[0]["Clause"],"7.9.6" if field==b"Names" else "7.9.7")
                for bad in (b"null",b"6 0 R"):
                    self.validate(make(bad),"TreeKey")
                self.validate(make(key,extra=b"/Nums []" if field==b"Names" else b"/Names []"),"TreeShape")

    def test_direct_and_indirect_primitive_value_advice(self):
        # The AP directory also has a type restriction. Use a simple name to
        # verify that this error and the generic storage advice stay distinct.
        for modern in (False,True):
            for value,indirect in ((b"6 0 R",True),(b"/Simple",False)):
                source=checks.base(extra={1:doc.catalog(b"/Names << /AP 5 0 R >>"),
                    5:b"<< /Names [(key) "+value+b"] >>",6:b"/Simple"},v20=modern)
                self.validate(source,"NameTreeTarget")
                self.assertEqual("TreeSimpleValue" in {r["Code"] for r in self.report["PortabilityAdvice"]},indirect)
