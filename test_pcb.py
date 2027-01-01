import unittest
from pathlib import Path
from tempfile import TemporaryDirectory
import zipfile
from pcb_core import *

class CoreTests(unittest.TestCase):
    def setUp(self):
        self.sheet=Sheet("Test",(("Designator","Description","Comment","Quantity"),
                  ("C1, C2","Neutral item","TST-01","2"),("R1","Neutral row","","1")))
        self.bom=load_bom(self.sheet,default_mapping(headers(self.sheet)[0]))
    def occ(self,name,path=(0,),notes="",quantity="1",writable=True):
        return Occ(path,name,"","Сборочные единицы",notes,True,path[0]+1,quantity,writable)
    def test_group(self):
        self.assertEqual(len(self.bom.index),3)
        self.assertEqual(self.bom.index["c2"].name,"Neutral item TST-01")
        self.assertEqual(self.bom.index["r1"].name,"Neutral row")
    def test_exact(self):
        self.assertEqual(candidate("c1","",self.bom)[0],"c1")
        self.assertIsNone(candidate("C10","",self.bom)[0])
    def test_note(self):
        changes,_=plan((self.occ("C1",notes="old"),),self.bom)
        self.assertEqual(changes[0].notes,"C1; old")
        self.assertEqual(candidate("Neutral item TST-01","C1; old",self.bom)[0],"c1")
    def test_duplicate(self):
        changes,_=plan((self.occ("C1"),self.occ("C1",(1,))),self.bom)
        self.assertTrue(all(c.status=="Повтор обозначения в модели" for c in changes))
    def test_conflicts(self):
        s=Sheet("x",self.sheet.rows+(("C1","Other","ABC","1"),))
        b=load_bom(s,default_mapping(headers(s)[0]))
        self.assertIn("c1",b.conflicts);self.assertNotIn("c1",b.index)
    def test_no_change(self):
        changes,_=plan((self.occ("Neutral item TST-01",notes="C1"),),self.bom)
        self.assertEqual(changes[0].status,"Уже обновлён")
        self.assertFalse(is_changed(changes[0],desired(changes[0],{})))
    def test_edit(self):
        c=plan((self.occ("C1"),),self.bom)[0][0]
        edits={("g",c.row.line):{"pn":"TST-02","section":"Прочие изделия","qty":"99"},("c",c.occ.path):{"notes":"extra","qty":"3"}}
        t=desired(c,edits)
        self.assertEqual(t["name"],"Neutral item TST-02")
        self.assertEqual(t["notes"],"C1; extra")
        self.assertEqual(t["qty"],"3")
        self.assertTrue(is_changed(c,t))
        self.assertEqual(desired(c,{("g",c.row.line):{"qty":"99"}})["qty"],"1")
    def test_restrict_external(self):
        c=plan((self.occ("C1",writable=False),),self.bom)[0][0]
        self.assertIn("только просмотр",c.status)
    def test_manual_extra_and_exclusion(self):
        c,u=plan((self.occ("C1"),self.occ("R9",(1,))),self.bom)
        edits={("m",(1,)):{"name":"Neutral extra","pn":"TST-09","notes":"manual","section":"Прочие изделия"}}
        targets=build_targets(c,u,edits,{("c",(0,))})
        self.assertEqual(len(targets),1)
        self.assertEqual(targets[0][2]["name"],"Neutral extra TST-09")
        self.assertEqual(targets[0][2]["notes"],"R9; manual")
        self.assertEqual(build_targets(c,u,edits,{("g",c[0].row.line),("m",(1,))}),[])
    def test_mismatch_preview(self):
        c,u=plan((self.occ("C1"),self.occ("R9",(1,))),self.bom)
        r=list(group_preview(self.bom,c,u))
        self.assertIn("BOM: 2 /",r[0][-1])
        self.assertIn("C2",r[0][-1])
        self.assertEqual(r[-1][0],"R9")
    def test_batch_selection(self):
        c,u=plan((self.occ("C1"),self.occ("C2",(1,)),self.occ("Board",(2,))),self.bom)
        group=("g",c[0].row.line);first=("c",(0,));second=("c",(1,));board=("m",(2,))
        targets=editable_targets((group,first,board),c,u,{second})
        self.assertEqual(set(targets),{first,board})
        edits={}
        apply_batch_edits(edits,targets,"section","Детали")
        self.assertEqual(set(edits),{first,board})
        self.assertEqual(len(build_targets(c,u,edits,{second})),2)
    def test_explicit_section_same_as_default(self):
        o=Occ((0,),"Board","","Детали","",True,1,"1",True,False)
        c,u=plan((o,),self.bom)
        edits={("m",(0,)):{"section":"Детали"}}
        t=build_targets(c,u,edits)
        self.assertEqual(len(t),1)
        self.assertTrue(t[0][2]["_write_section"])
    def test_native_section_codec(self):
        from section_codec import section_xml,native_pair,section_entry
        name,num=section_entry("Прочие изделия")
        self.assertEqual(num,30)
        self.assertEqual(native_pair(section_xml(name,num)),(name,num))
        self.assertIsNone(native_pair('<document value="'+name+'" type="string"/>'))
        self.assertIsNone(native_pair('<document><property id="sectionName" value="'+name+'" type="string"/></document>'))
    def test_native_style_override(self):
        from section_codec import section_entry
        self.assertEqual(section_entry("Custom",{"71":"Custom"}),("Custom",71))
        with self.assertRaises(ValueError):section_entry("Custom",{"71":"Custom","72":"Custom"})
        with self.assertRaises(ValueError):section_entry("Unknown",{"71":"Custom"})
    def test_native_verify_pair(self):
        from section_codec import write_section
        class Keeper:
            def SetComplexPropertyValue(self,p,xml):self.xml=xml;return True
            def GetComplexPropertyValue(self,p,o):return self.xml,False
        k=Keeper()
        self.assertEqual(write_section(k,None,"Стандартные изделия")[1],25)
        class Bad(Keeper):
            def GetComplexPropertyValue(self,p,o):return '<document value="text" type="string"/>',False
        with self.assertRaises(RuntimeError):write_section(Bad(),None,"Прочие изделия")
    def test_csv(self):
        with TemporaryDirectory() as tmp:
            p=Path(tmp)/"sample.csv"
            p.write_text('Designator;Description;Comment;Quantity\n"C1, C2";Neutral item;TST-01;2\n',encoding="utf-8-sig")
            s=read_sheets(p)[0];b=load_bom(s,default_mapping(headers(s)[0]))
            self.assertEqual(len(b.index),2)
    def test_xlsx(self):
        with TemporaryDirectory() as tmp:
            p=Path(tmp)/"sample.xlsx"
            ns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
            rns="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
            with zipfile.ZipFile(p,"w") as z:
                z.writestr("xl/workbook.xml",f'<workbook xmlns="{ns}" xmlns:r="{rns}"><sheets><sheet name="BOM" sheetId="1" r:id="rId1"/></sheets></workbook>')
                z.writestr("xl/_rels/workbook.xml.rels",'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Target="worksheets/sheet1.xml"/></Relationships>')
                z.writestr("xl/sharedStrings.xml",f'<sst xmlns="{ns}"><si><t>Designator</t></si><si><t>Description</t></si><si><t>Comment</t></si><si><t>Quantity</t></si></sst>')
                z.writestr("xl/worksheets/sheet1.xml",f'<worksheet xmlns="{ns}"><sheetData><row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c><c r="C1" t="s"><v>2</v></c><c r="D1" t="s"><v>3</v></c></row><row r="2"><c r="A2" t="inlineStr"><is><t>C1, C2</t></is></c><c r="B2" t="inlineStr"><is><t>Neutral item</t></is></c><c r="C2" t="inlineStr"><is><t>TST-01</t></is></c><c r="D2"><v>2</v></c></row></sheetData></worksheet>')
            s=read_sheets(p)[0];b=load_bom(s,default_mapping(headers(s)[0]))
            self.assertEqual(b.index["c2"].qty,"2")

if __name__=="__main__":unittest.main(verbosity=2)
