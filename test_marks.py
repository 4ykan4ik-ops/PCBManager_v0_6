import unittest
from dataclasses import replace
from mark_core import Frame,Font,Marker,reference_label,layout,duplicate_safe

class MarkTests(unittest.TestCase):
    def test_notes(self):
        self.assertEqual(reference_label("Neutral part","R1; old comment"),"R1")
        self.assertEqual(reference_label("Board","No reference"),"")
    def test_exact_bom_name(self):
        self.assertEqual(reference_label("C1","",("c1",)),"C1")
        self.assertEqual(reference_label("C10","",("c1",)),"")
    def test_frame(self):
        for a in (0,45,90,180,270):
            f=Frame(80,60,2,a)
            x,y=f.from_sheet(*f.to_sheet(3,4))
            self.assertAlmostEqual(x,3);self.assertAlmostEqual(y,4)
    def test_invalid_scale(self):
        with self.assertRaises(ValueError):Frame(0,0,0,0)
    def test_layout(self):
        r=layout(Marker("R1","Sample",(10,15,20,25)),Font(offset=2))
        self.assertEqual((r.x,r.y),(22,27))
        self.assertEqual(layout(replace(r,x=30,manual=True),Font(offset=5)).x,30)
    def test_duplicate(self):
        a=Marker("R1","Sample",(1,2,3,4),1,2)
        self.assertTrue(all(r.x is None for r in duplicate_safe([a,replace(a,tag="r1")])))
    def test_projection_side(self):
        from mark_core import projection_side,TOP,BOTTOM
        for p in ("#Спереди","#Сверху","Front","Top"):
            self.assertEqual(projection_side(p),TOP)
        for p in ("#Сзади","#Снизу","Rear","Back","Bottom"):
            self.assertEqual(projection_side(p),BOTTOM)
        self.assertEqual(projection_side("","#Сзади"),BOTTOM)
        self.assertIsNone(projection_side("#Слева"))
    def test_gerber_kind_layer(self):
        from mark_core import gerber_kind,gerber_side,marking_layer,TOP,BOTTOM
        self.assertEqual(gerber_kind(gerber_side("neutral.gTo")),"GTO")
        self.assertEqual(gerber_side("neutral.GBO"),BOTTOM)
        self.assertEqual(marking_layer(gerber_kind(TOP)),"PCB Manager - GTO")
        self.assertEqual(marking_layer(gerber_kind(BOTTOM)),"PCB Manager - GBO")
        with self.assertRaises(ValueError):gerber_side("unknown.txt")
    def test_height(self):
        with self.assertRaises(ValueError):Font(height=0)

if __name__=="__main__":unittest.main(verbosity=2)
