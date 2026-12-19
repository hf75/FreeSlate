"""Simulated registration offsets applied independently to the output plates."""
import json
import unittest
import test_plates as printing
import test_trap_networks as stored


def job(width=1, **properties):
    return "--trapping", json.dumps(dict(Width=width, **properties))


PROOF = printing.proof(b"0 0 1 0 k 0 0 60 90 re f 1 0 0 0 k 60 0 60 90 re f")


class TestTrapJobs(unittest.TestCase):
    setUp = printing.core.TestImport.setUp
    plate = printing.TestPlateRendering.plate

    def test_misregistration_after_trapping_on_both_axes(self):
        for dpi in (72, 144, 216):
            k = dpi//72
            cases = [(PROOF, 60, lambda x:(x,k*18), 120),
                     (printing.proof(b"1 0 0 0 k 0 0 120 50 re f 0 0 1 0 k 0 50 120 40 re f"),
                      40, lambda y:(k*48,y), 90)]
            for data, at, pos, size in cases:
                cyan = self.plate(data,"Cyan",*job(), dpi=dpi)
                for args, gaps in [((),k), (job(),0)]:
                    yellow = self.plate(data,"Yellow",*args,dpi=dpi)
                    lightness = [min(yellow.getpixel(pos(i)),cyan.getpixel(pos(i-k))) for i in range(k,k*size)]
                    self.assertEqual(lightness.count(255), gaps)
                    self.assertEqual(yellow.getpixel(pos(at*k+k)), 255)

    def test_trap_zones_clip_coverage_in_display_points(self):
        zone = dict(Left=30,Top=15,Width=40,Height=20,Spread=2)
        thin = dict(Left=50,Top=40,Width=11,Height=90,Spread=5)
        image = self.plate(PROOF,"Yellow",*job(Zones=[zone,thin]))
        for y in range(90):
            width = 2 if 15 <= y < 35 else 1 if y >= 40 else 0
            self.assertEqual(image.crop((0,y,120,y+1)).tobytes(),bytes(60+width)+b"\xff"*(60-width))

    def test_black_width_shared_ink_and_no_spread_into_paper(self):
        data = printing.proof(b"0 .5 1 0 k 0 0 50 90 re f 0 .5 0 1 k 50 0 2 90 re f "
                              b"0 .5 0 1 k 55 0 5 90 re f")
        args = job(1,BlackWidth=8)
        image = self.plate(data,"Yellow",*args)
        self.assertEqual(image.crop((0,47,120,48)).tobytes(), bytes(52)+b"\xff"*68)
        for ink in ("Black","Magenta"):
            self.assertEqual(self.plate(data,ink).tobytes(), self.plate(data,ink,*args).tobytes())

    def test_trap_fraction_before_calibration_and_screening(self):
        curve = bytes(round(255*(i/255)**2) for i in range(256)).hex()
        args = job(1,InkFraction=0.5)
        self.assertEqual(self.plate(PROOF,"Yellow",*args).getpixel((60,15)),127)
        self.assertEqual(self.plate(PROOF,"Yellow",*args,"--calibration",curve).getpixel((60,15)),191)
        self.assertEqual(self.plate(PROOF,"Yellow",*args,"--calibration",curve,"--dots").getpixel((60,15)),255)
        self.assertEqual(self.plate(PROOF,"Yellow",*args,"--dots").getpixel((60,15)),0)

    def test_spot_densities_and_thresholds(self):
        data = printing.proof(b"1 0 0 0 k 0 0 60 90 re f /Spot cs .85 scn 60 0 60 90 re f", extra=printing.SPOT)
        for properties,x,want in [(dict(),(59,60),(0,0)),(dict(Densities={"RedInk":.1}),(59,60),(0,255)),
                                  (dict(InkThreshold=.95),(59,60),(0,255))]:
            cyan = self.plate(data,"Cyan",*job(**properties))
            self.assertEqual(tuple(cyan.getpixel((i,50)) for i in x),want)
        spot = self.plate(data,"RedInk",*job(Densities={"RedInk":.1}))
        self.assertEqual(spot.getpixel((59,30)),spot.getpixel((60,30)))
        self.assertEqual(spot.getpixel((58,30)),255)

    def test_trap_replacement_and_invalid_ticket_parameters(self):
        self.plate(stored.example(),"Cyan",*job(),reject="stored traps explicitly")
        self.assertEqual(self.plate(stored.example(),"Cyan",*job(),"--omit-traps").getextrema(),(255,255))
        self.plate(PROOF,"Gray",*job(),reject="multiple inks")
        for args in (job(-1),job(1,InkFraction=1.1),job(BlackWidth=-2),job(Densities={"Cyan":0}),
                     job(Zones=[dict(Left=1, Top=1, Width=-1, Height=16)])):
            self.plate(PROOF,"Cyan",*args,reject="Invalid trap")
