"""KOMPAS v25 adapter: ordinary textual occurrence properties only."""
from collections import Counter
from bom_kompas import Reader, array
from bom_core import classify
from section_codec import native_pair,section_entry,write_section,restore_section
from pcb_core import Occ, candidate, plan, clean, key, desired, is_changed, build_targets, looks_like_designator

PURCHASED={"стандартные изделия","прочие изделия","покупные изделия"}
class Session:
    def __init__(self):
        self.r=Reader()
        self.d=self.r.a7.ActiveDocument
        if self.d is None:raise RuntimeError("Откройте сборку в КОМПАС-3D")
        self.top=self.r.cast(self.d,"IKompasDocument3D").TopPart
        if self.top is None or bool(self.top.Detail):raise RuntimeError("Активный документ не сборка")
        self.r.style_cache={};self.r.setup(self.d)
        self.props=self.r.props
        self.section_style=self.r.style_sections(self.d)
        self.label=clean(self.top.Name) or "Сборка"
        self.handles={}
        self.snapshot=None

    def active(self):
        d=self.r.a7.ActiveDocument
        if d is None or d._oleobj_!=self.d._oleobj_:
            raise RuntimeError("Активная сборка изменилась. Выполните анализ заново.")

    def read(self,p,path,writable):
        r=self.r;k=r.cast(p,"IPropertyKeeper")
        def value(i):
            q=r.simple(k,self.props[i])
            return clean(q)
        standard=r.is_standard(p)
        try:
            xml,_=k.GetComplexPropertyValue(self.props[20],None)
            pair=native_pair(xml)
            raw=pair[0] if pair else r.resolve_code(r.raw_section(k,self.props[20],standard),self.d)
            explicit=bool(pair)
            if pair:
                try:explicit=section_entry(pair[0],self.section_style)==pair
                except ValueError:explicit=False
        except Exception:raw="";explicit=False
        section=classify(raw,bool(p.Detail),standard)[0]
        name=value(5) or clean(p.Name)
        return Occ(path,name,value(4) or clean(p.Marking),section,value(7),bool(p.IsLocal),int(p.Reference),value(6) or "1",writable,explicit),k

    def scan(self,bom,reveal=False):
        self.active()
        self.handles={};occs=[]
        stack=[(self.top,(),True,0)]
        while stack:
            parent,path,can_write,depth=stack.pop()
            if depth>80:raise RuntimeError("Слишком большая вложенность модели")
            children=array(parent.PartsEx(0))
            descend=[]
            for i,raw in enumerate(children):
                if raw is None:continue
                p=self.r.cast(raw,"IPart7");sub=path+(i,)
                o,k=self.read(p,sub,can_write)
                kref,why=candidate(o.name,o.notes,bom)
                # Matched imported electronic assembly is atomic: don't rename its internal bodies.
                occs.append(o);self.handles[sub]=(p,k,o)
                if kref is None and why=="Нет в BOM" and not bool(p.Detail) and not looks_like_designator(o.name):
                    if reveal or key(o.section) not in PURCHASED:
                        descend.append((p,sub,can_write and o.local,depth+1))
            stack.extend(reversed(descend))
        self.snapshot=tuple(occs)
        return plan(self.snapshot,bom)

    def apply(self,bom,reveal,expected,edits=None,excluded=()):
        self.active()
        edits=edits or {}
        old=self.snapshot
        changes,unmatched=self.scan(bom,reveal)
        if old!=self.snapshot or tuple(changes)!=tuple(expected):
            raise RuntimeError("Состав или свойства изменились. Выполните анализ заново.")
        todo=build_targets(changes,unmatched,edits,excluded)
        counts=Counter(o.ref for o in self.snapshot if o.ref)
        result=[]
        for original_occ,tag,t in todo:
            p,k,o=self.handles[original_occ.path]
            if o.ref and counts[o.ref]>1:
                result.append((tag,"Пропущено: общий идентификатор объекта"));continue
            changed=[]
            try:
                self.active()
                current,_=self.read(p,o.path,o.writable)
                if current!=o:
                    result.append((tag,"Пропущено: свойства изменились"));continue
                if not t["name"].strip():raise ValueError("Наименование пустое")
                # Quantity is per occurrence only when explicitly edited.
                values=[("notes",7),("name",5),("marking",4),("section",20),("qty",6)]
                for field,i in values:
                    value=t[field]
                    if value==getattr(o,field if field!="qty" else "quantity") and not (field=="section" and t.get("_write_section")):continue
                    if field=="qty":
                        value=float(value.replace(",","."))
                        if not 0<value<1e12:raise ValueError("Недопустимое количество")
                        if value.is_integer():value=int(value)
                    prop=self.props[i]
                    original=self.r.simple(k,prop)
                    if field=="section":
                        raw,_=k.GetComplexPropertyValue(prop,None)
                        original=("complex",raw) if raw else ("simple",original)
                    changed.append((prop,field,original))
                    if field=="section":write_section(k,prop,value,self.section_style)
                    elif not k.SetPropertyValue(prop,value,False):raise RuntimeError("Не записано: "+str(prop.Name))
                actual,_=self.read(p,o.path,o.writable)
                for field,_ in values:
                    actual_value=getattr(actual,field if field!="qty" else "quantity")
                    if field=="qty":
                        try:
                            if float(actual_value.replace(",","."))==float(t[field].replace(",",".")):continue
                        except ValueError:pass
                    if field=="section" and (t.get("_write_section") or t[field]!=o.section) and not actual.section_explicit:raise RuntimeError("section not stored")
                    if actual_value!=t[field]:raise RuntimeError("API не подтвердил: "+field)
                result.append((tag,"Обновлён"))
            except Exception as e:
                rollback=[]
                for prop,field,val in reversed(changed):
                    try:
                        if field=="section":
                            mode,v=val
                            ok=restore_section(k,prop,v) if mode=="complex" else k.SetPropertyValue(prop,v if v is not None else "",False)
                        else:ok=k.SetPropertyValue(prop,val if val is not None else "",False)
                        if not ok:rollback.append(str(prop.Name))
                    except Exception:rollback.append(str(prop.Name))
                result.append((tag,"Ошибка: "+str(e)+("; проверьте вручную "+", ".join(rollback) if rollback else "; изменения отменены")))
        return result
