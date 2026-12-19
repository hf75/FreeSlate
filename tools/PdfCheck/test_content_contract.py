"""ISO 32000-2 EC3 issue 302, operand ownership and 7.8.2 inline scope."""
from itertools import combinations, permutations
import unittest

import test_pdf as core
import test_validation as checks


class TestContentContract(unittest.TestCase):
    setUp=core.TestImport.setUp
    render=core.TestImport.render
    validate=checks.TestValidation.validate

    def test_all_orders_of_four_operator_pairs(self):
        for modern in (False,True):
            for marked in (b"/Span BMC",b"/Span << >> BDC"):
                pairs=[(b"q",b"Q"),(marked,b"EMC"),(b"BX",b"EX"),(b"BT",b"ET")]
                programs=[]
                for order in permutations(pairs):
                    programs.extend([x for x,y in order]+[y for x,y in reversed(order)])
                valid=checks.base(b" ".join(programs)+b" "+core.RED,v20=modern)
                # All 24 sequences nest correctly. In the 12 with BT outside
                # q, both q and Q additionally hit the 1.7 operator restriction.
                if modern:
                    self.validate(valid)
                else:
                    self.validate(valid,"content.text.specialState")
                    codes=[r["Code"] for r in self.report["Issues"] if r["Severity"]=="Error"]
                    self.assertEqual(codes,["content.text.specialState"]*24)
                self.assertEqual(self.report["ContentOperators"]["BT"],24)
                self.assertEqual(self.report["ContentOperators"]["EMC"],24)
                self.assertEqual(self.render(valid),(255,0,0))
                # Both pairs close, but the first opener closes first.
                crossed=b" ".join(b" ".join((a,b,c,d)) for (a,c),(b,d) in combinations(pairs,2))
                self.validate(checks.base(crossed,v20=modern),"content.nesting")
                errors=[r for r in self.report["Issues"] if r["Code"]=="content.nesting"]
                self.assertEqual(len(errors),12 if modern else 2)
                self.assertTrue(all(r["Clause"]==("7.8.2" if modern else "14.6") for r in errors))

    def test_unknown_operators_consume_only_their_own_operands(self):
        for modern in (False,True):
            beginnings=(b"BX /New << /Items [true false null] >> Private BX 2 (Text) Future EX "
                        b"1 0 0 rg /ignored 42 Another EX ")
            body=b"0 0 120 90 re f"
            source=checks.base(beginnings+body,v20=modern)
            self.validate(source)
            self.assertEqual(self.render(source),(255,0,0))
            self.assertNotIn("Future",self.report["ContentOperators"])
            wrong=(b"BX q 1 0 rg Q EX /rg 0 0 1 rg << /N 4 >> w 1 2 Future 7")
            self.validate(checks.base(wrong,v20=modern),"content.operand.count","content.operand.type",
                          "content.operator.unknown","content.operand.trailing")

    def test_direct_only_at_every_depth_without_dereferencing(self):
        for modern in (False,True):
            data=checks.base(b"BX << /A [<< /X 5 0 R >>] >> Future EX "+core.RED,
                {5:b"<< /Type /Private >>"},modern)
            self.validate(data,"content.indirect")
            ordinary=checks.base(b"BX << /A [<< /X (5 0 R) /Key /R >>] >> Future EX "+core.RED,v20=modern)
            self.validate(ordinary)
            self.assertEqual(self.render(ordinary),(255,0,0))
