"""12.4.2 and EC3 593. A page index never depends on displayed labels."""
import json
import subprocess
import unittest

import test_pdf as core
import test_document as doc
import test_navigation_copy as copies
import test_validation as checks


def labeled(n,ranges,modern):
    ids=[3]+list(range(5,n+4))
    items={i:copies.leaf() for i in ids}
    items[2]=copies.pages(ids)
    numbers=[]
    for i,(start,style,value) in enumerate(ranges):
        k=n+4+i
        items[k]=b"<< /Type /PageLabel /P (p-) /S /%s /St %d >>"%(style.encode(),value)
        numbers.append(b"%d %d 0 R"%(start,k))
    items[1]=doc.catalog(b"/PageLabels << /Nums ["+b" ".join(numbers)+b"] >>")
    return copies.as_pdf(items,modern)


class TestNumberedLabels(unittest.TestCase):
    setUp=core.TestImport.setUp
    validate=checks.TestValidation.validate
    inspect=doc.TestDocument.inspect
    export=copies.TestNavigationCopy.export

    def labels(self,data,*args):
        self.source.write_bytes(data)
        r=subprocess.run([*core.CHECK,"page-labels",self.source,*map(str,args)],capture_output=True,timeout=60)
        self.assertEqual(r.returncode,0,r.stderr[:196])
        return [json.loads(s) for s in r.stdout.splitlines()]

    def test_alpha_blocks_and_index_boundaries(self):
        for modern in (False,True):
            source=labeled(208,[(0,"A",1),(104,"a",1)],modern)
            self.validate(source)
            rows=self.labels(source)
            expect=["p-"+chr(ord(letter)+i)*run for letter in "Aa" for run in range(1,5) for i in range(26)]
            self.assertEqual([x["Text"] for x in rows],expect)
            self.assertEqual([x["Page"] for x in rows],list(range(1,209)))

    def test_repeated_labels_have_no_decimal_substitution(self):
        count=10**22+3
        start=26*(count-1)+2
        for modern in (False,True):
            data=labeled(4,[(0,"R",102499),(1,"a",26*4096+1),(2,"A",start),(3,"r",1000*count+944)],modern)
            self.validate(data)
            rows=self.labels(data)
            self.assertEqual(rows[0]["Text"],"p-"+"M"*102+"CDXCIX")
            self.assertEqual(rows[1]["Text"],"p-"+"a"*4097)
            self.assertEqual(rows[2]["Length"],str(count+2))
            self.assertEqual(rows[3]["Length"],str(count+8))
            self.assertEqual(len(rows[2]["Text"]),16384)
            self.assertEqual(rows[2]["Text"][-64:],"…"+"B"*63)
            self.assertTrue(self.inspect(data,"3")["Page"]["LabelTruncated"])
            self.assertEqual(self.labels(data,3,count-4,9)[0]["Text"],"B"*6)
            self.assertEqual(self.labels(data,4,count-2,99)[0]["Text"],"mmmmcmxliv")
            self.assertEqual(self.labels(data,4,count+8,15)[0]["Text"],"")
            self.assertEqual(self.labels(data,4,count+4,2)[0]["Text"],"xl")

    def test_wide_start_survives_reordering(self):
        start=2**53-1
        for modern in (False,True):
            data=labeled(6,[(0,"D",start),(3,"D",10**70-1)],modern)
            expect=[start+i for i in range(3)]+[10**70-1+i for i in range(3)]
            self.validate(data)
            self.assertEqual([r["Text"] for r in self.labels(data)],["p-"+str(k) for k in expect])
            selection=[3,4,5,6,2,1]
            reader=self.export(data,selection,modern=modern)
            nums=reader.root_object["/PageLabels"]["/Nums"]
            self.assertEqual([int(x) for x in nums[::2]],[0,1,4,5])
            self.assertEqual([int(v.get_object()["/St"]) for v in nums[1::2]],[expect[i] for i in [2,3,1,0]])
            self.assertEqual([x["Text"] for x in self.labels(self.last_copy.read_bytes())],
                             ["p-"+str(expect[i-1]) for i in selection])
