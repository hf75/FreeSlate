"""ICCBased directory checks independent of the currently selected transform."""
import base64
import hashlib
import struct
import unittest

from PIL import ImageCms

import test_pdf as core
import test_plates as printing
import test_raster_writing as raster
import test_validation as checks


def replace(data,index,value):
    return data[:index]+value+data[index+len(value):]


def integer(data,index,value):
    return replace(data,index,struct.pack(">I",value))


def profile():
    raw=ImageCms.ImageCmsProfile(ImageCms.createProfile("sRGB")).tobytes()
    # Do not depend on clock, profile ID, version or rendering intent
    # chosen by the local colour management library.
    raw=replace(raw,24,struct.pack(">6H",2024,2,29,23,59,59))
    raw=replace(raw,8,bytes.fromhex("04300000"))
    raw=replace(raw,84,bytes(16))
    return integer(integer(raw,44,0),64,0)


def tags(raw):
    return {name:(i,start,length) for i in range(132,132+12*int.from_bytes(raw[128:132],"big"),12)
            for name,start,length in (struct.unpack_from(">4sII",raw,i),)}


def pdf(inputs,modern):
    items={}
    names=[]
    for i,raw in enumerate(inputs,5):
        names.append(b"/P%d [/ICCBased %d 0 R]"%(i,i))
        items[i]=core.stream(raw,b"/N 3")
    return printing.proof(b"q Q",extra=b"/ColorSpace << "+b" ".join(names)+b" >>",objects=items,modern=modern)


class TestIccDirectory(unittest.TestCase):
    setUp=core.TestImport.setUp
    render=core.TestImport.render
    validate=checks.TestValidation.validate
    write=raster.TestRasterWriting.write

    def defects(self,cases):
        for modern in (False,True):
            self.validate(pdf([data for _,data in cases],modern),*("color.icc."+key for key,_ in cases))
            failures={(x["Code"],x["ObjectNumber"]) for x in self.report["Issues"] if x["Clause"]=="8.6.5.5"}
            for i,(key,_) in enumerate(cases,5):
                self.assertIn(("color.icc."+key,i),failures)

    def test_icc_version_decimal_digits_and_reserved_tail(self):
        raw=profile()
        self.defects([("version",replace(raw,9,b"\xa0")), ("version",replace(raw,9,b"\x3f")),
                      ("version",replace(raw,10,b"\x01")), ("version",replace(raw,11,b"\x01"))])
        for modern in (False,True):
            self.validate(pdf([raw,replace(raw,9,b"\x21")],modern))

    def test_icc_shared_tone_curves_order_and_id_masking(self):
        raw=profile()
        table=tags(raw)
        self.assertEqual(len({table[k][1:] for k in (b"rTRC",b"gTRC",b"bTRC")}),1)
        shuffled=replace(raw,132,b"".join(raw[i:i+12] for i,_,_ in reversed(list(table.values()))))
        marked=replace(shuffled,84,hashlib.md5(shuffled).digest())
        flags=integer(integer(marked,44,1),64,3)
        for modern in (False,True):
            self.validate(pdf([raw,shuffled,marked,flags],modern))
        self.defects([("id",replace(flags,80,b"TEST")),("id",replace(marked,84,b"\x01"*16))])

    def test_unselected_profile_fields_and_class_requirements(self):
        raw=profile()
        table=tags(raw)
        self.defects([("date",replace(raw,24,struct.pack(">H",2023))),("intent",integer(raw,64,4)),
                      ("illuminant",integer(raw,68,0)),("reserved",integer(raw,124,1)),
                      ("common",replace(raw,table[b"wtpt"][0],b"cust")),("required",replace(raw,12,b"prtr")),
                      ("required",replace(raw,table[b"bTRC"][0],b"cust")),("required",replace(raw,12,b"spac"))])
        # ICC version 2 permits a shared table in an RGB monitor profile.
        old=replace(raw,8,bytes.fromhex("02400000"))
        self.defects([("duplicate",replace(old,table[b"gTRC"][0],b"rTRC")),
                      ("bounds",integer(old,table[b"desc"][0]+4,0xffffffff))])

    def test_unused_directory_rejects_bad_extents_without_touching_other_profiles(self):
        raw=profile()
        table=tags(raw)
        pos,start,length=table[b"chad"]
        a,b,c=next(row for row in table.values() if row[2]%4)
        self.defects([("size",raw+bytes(4)),("size",raw[:-8]),("table",integer(raw,128,0xffffffff)),
                      ("alignment",integer(raw,pos+4,start+1)),("bounds",integer(raw,pos+4,128)),
                      ("bounds",integer(raw,pos+8,0xffffffff)),("bounds",integer(raw,pos+8,4)),
                      ("overlap",integer(raw,pos+4,start-4)),("overlap",integer(raw,table[b"rTRC"][0]+8,12)),
                      ("padding",replace(raw,b+c,b"\x01")),("padding",integer(raw,pos+8,length-4)),
                      ("duplicate",replace(raw,pos,b"rXYZ"))])

    def test_raster_profile_roundtrip_and_rejection_before_publication(self):
        raw=profile()
        def entry(source):
            return raster.page(b"\x19\xab\xcd"*120*90,120,90,"DeviceRGB",iccProfile=base64.b64encode(source).decode())
        for modern in (False,True):
            data,images=self.write(modern,[entry(raw)])
            self.assertEqual(images[0]["/ColorSpace"][1].get_object().get_data(),raw)
            self.render(data)
            for got,want in zip(self.rgb.getpixel((60,45)),(25,171,205)):
                self.assertAlmostEqual(got,want,delta=2)
            self.write(modern,[entry(raw),entry(replace(raw,84,b"\x01"*16))],fail=True)
