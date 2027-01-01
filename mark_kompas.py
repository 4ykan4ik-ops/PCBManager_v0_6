"""Drawing labels from existing, visible associative 2D projections only."""
from pathlib import Path
import os,math
from collections import defaultdict
from bom_kompas import Reader,array
from mark_core import Frame,Marker,reference_label,layout,duplicate_safe,marking_layer

LEGACY_LAYER="PCB Manager - labels"
def require(v,msg):
    if not v:raise RuntimeError(msg)
    return v
def pathkey(p):return os.path.normcase(os.path.abspath(str(p)))
def seq(coll,name="Item"):
    for i in range(int(coll.Count)):yield getattr(coll,name)(i)

class DrawingSession:
    def __init__(self):
        self.r=Reader();self.a=self.r.a7
        self.doc=self.a.ActiveDocument
        require(self.doc is not None and int(self.doc.DocumentType)==1,"Откройте сборочный чертёж CDW")
        self.d2=self.r.cast(self.doc,"IKompasDocument2D")
        self.gab=self.r.cast(self.doc,"IKompasDocument2D1")
        self.views=self.d2.ViewsAndLayersManager.Views
        self.signature=None
    def active(self):
        d=self.a.ActiveDocument
        require(d is not None and d._oleobj_==self.doc._oleobj_,"Активный чертёж изменился. Считайте виды заново.")
    def get_view(self,number):
        for v in seq(self.views,"View"):
            if int(v.Number)==number:
                a=self.r.cast(v,"IAssociationView")
                require(str(a.SourceFileName).strip(),"Вид не связан с моделью")
                return v,a
        raise RuntimeError("Вид не найден")
    def list_views(self):
        self.active();out=[]
        for v in seq(self.views,"View"):
            if int(v.Number)<=0:continue
            try:
                a=self.r.cast(v,"IAssociationView")
                if str(a.SourceFileName).strip():out.append((int(v.Number),str(v.Name or ""),str(a.ProjectionName or ""),float(v.Scale)))
            except Exception:pass
        return out
    def source(self,a):
        path=str(a.SourceFileName)
        if not os.path.isabs(path):path=os.path.join(os.path.dirname(str(self.doc.PathName)),path)
        k=pathkey(path);docs=self.a.Documents
        for d in seq(docs):
            if d is not None and pathkey(str(d.PathName or ""))==k:
                return d
        raise RuntimeError("Откройте связанную сборку A3D в КОМПАС, затем активируйте чертёж.")
    def sign(self,v,a):
        return (int(v.Number),str(a.SourceFileName),float(v.X),float(v.Y),float(v.Scale),float(v.Angle))
    def bounds(self,objects):
        result=self.gab.GetObjectsGabarit(tuple(objects))
        if len(result)!=5 or not result[0]:return None
        b=tuple(float(x) for x in result[1:])
        if all(math.isfinite(x) for x in b) and b[0]<=b[2] and b[1]<=b[3]:return b
        return None
    def preview(self,number,font,allowed=()):
        self.active();v,a=self.get_view(number);Frame(float(v.X),float(v.Y),float(v.Scale),float(v.Angle));source=self.source(a);self.r.setup(source)
        top=self.r.cast(source,"IKompasDocument3D").TopPart
        require(top is not None and not top.Detail,"Источник вида должен быть сборкой")
        props=self.r.props;stack=[(top,0)];rows=[]
        style=int(a.VisibleLinesStyle)
        while stack:
            parent,depth=stack.pop()
            require(depth<80,"Слишком большая вложенность")
            for raw in array(parent.PartsEx(0)):
                if raw is None:continue
                p=self.r.cast(raw,"IPart7");k=self.r.cast(p,"IPropertyKeeper")
                notes=self.r.simple(k,props[7]);name=self.r.simple(k,props[5]) or p.Name
                tag=reference_label(name,notes,allowed)
                if not tag:
                    if not p.Detail:stack.append((p,depth+1))
                    continue
                try:
                    objects=[]
                    for obj in array(a.AssociationObjects(p)):
                        if obj is None:continue
                        try:
                            # Only native visible-line style; hidden-line projections are not labelled.
                            if int(obj.Style)==style:objects.append(obj)
                        except Exception:pass
                    b=self.bounds(objects) if objects else None
                    rows.append(layout(Marker(tag,str(name),b,status="Готов" if b else "Нет видимой проекции"),font))
                except Exception:
                    rows.append(Marker(tag,str(name),None,status="Границы не прочитаны"))
        self.signature=self.sign(v,a)
        return tuple(sorted(duplicate_safe(rows),key=lambda r:(r.tag.casefold(),r.name)))
    def layer(self,v,create,kind="GTO"):
        ls=v.Layers;name=marking_layer(kind)
        layers={str(layer.Name):layer for layer in seq(ls,"Layer")}
        target=layers.get(name);legacy=layers.get(LEGACY_LAYER)
        if target is not None:
            if legacy is not None and int(legacy.ObjectCount)>0:
                raise RuntimeError("На виде уже есть два слоя маркировки. Проверьте их перед записью.")
            return int(target.LayerNumber)
        if legacy is not None:
            # Rename the existing module layer, no objects are removed or recopied.
            number=int(legacy.LayerNumber);legacy.Name=name;legacy.Update()
            actual=next((l for l in seq(ls,"Layer") if str(l.Name)==name),None)
            require(actual is not None and int(actual.LayerNumber)==number,"Не подтверждено переименование слоя")
            return number
        if not create:return None
        layer=require(ls.Add(),"Не создан слой")
        layer.Name=name;require(layer.Update(),"Не записано имя слоя")
        return int(layer.LayerNumber)
    def verify(self,number):
        self.active();v,a=self.get_view(number)
        require(self.signature==self.sign(v,a),"Положение вида или источник изменились. Повторите предпросмотр.")
        return v,a
    def text_fonts(self,obj):
        t=self.r.cast(obj,"IText")
        for i in range(int(t.Count)):
            line=t.TextLine(i)
            for j in range(int(line.Count)):
                item=line.TextItem(j);yield item,self.r.cast(item,"ITextFont")
    @staticmethod
    def font_matches(requested,actual):
        # KOMPAS GOST type A/B can report the installed AU/BU alias.
        a,b=requested.casefold(),str(actual).casefold()
        return a==b or {a,b} in ({"gost type a","gost type au"},{"gost type b","gost type bu"})
    def apply_font(self,obj,font):
        items=list(self.text_fonts(obj));require(items,"Нет текста для настройки")
        for item,f in items:
            for k,val in font.values.items():setattr(f,k,val)
            item.Update() # false is normal for unchanged values; verify actual fields below
            for k,val in font.values.items():
                got=getattr(f,k)
                if k=="FontName":ok=self.font_matches(val,got)
                elif isinstance(val,bool):ok=bool(got)==val
                else:ok=abs(float(got)-float(val))<1e-5
                require(ok,"КОМПАС не подтвердил "+k)
    def apply(self,number,rows,font,font_only=False,kind="GTO"):
        v,a=self.verify(number);container=self.r.cast(v,"IDrawingContainer");texts=container.DrawingTexts
        layer=self.layer(v,not font_only,kind)
        if layer is None:return [("","Нет слоя маркировки для обновления")]
        existing=defaultdict(list)
        for obj in seq(texts):
            if int(obj.LayerNumber)==layer:
                key=str(self.r.cast(obj,"IText").Str).strip().casefold()
                existing[key].append(obj)
        frame=Frame(float(v.X),float(v.Y),float(v.Scale),float(v.Angle));result=[]
        for row in rows:
            if row.status!="Готов" or row.x is None or row.y is None:continue
            key=row.tag.casefold();found=existing.get(key,())
            if len(found)>1:
                result.append((row.tag,"В слое несколько меток; пропущено"));continue
            if font_only and not found:continue
            obj=self.r.cast(found[0],"IDrawingText") if found else None;created=obj is None
            prior=None
            try:
                if created:
                    obj=require(texts.Add(),"Не создан текст")
                    self.r.cast(obj,"IText").Str=row.tag
                else:
                    prior=(float(obj.X),float(obj.Y),float(obj.Angle),[{k:getattr(f,k) for k in font.values} for item,f in self.text_fonts(obj)])
                    t=self.r.cast(obj,"IText");t.Clear();t.Str=row.tag
                if not font_only:
                    obj.X,obj.Y=frame.from_sheet(row.x,row.y)
                    obj.Angle=(font.angle-float(v.Angle))%360
                require(obj.Update(),"Не пересоздан текст метки")
                if not font_only:
                    x,y=frame.from_sheet(row.x,row.y)
                    require(abs(float(obj.X)-x)<1e-5 and abs(float(obj.Y)-y)<1e-5,"Position not confirmed")
                self.apply_font(obj,font);obj.Update()
                # Re-read the committed text, not the transient ITextItem after editing.
                for _,actual in self.text_fonts(obj):
                    for field,wanted in font.values.items():
                        got=getattr(actual,field)
                        ok=self.font_matches(wanted,got) if field=="FontName" else bool(got)==wanted if isinstance(wanted,bool) else abs(float(got)-float(wanted))<1e-5
                        require(ok,"Font not confirmed after Update: "+field)
                if int(obj.LayerNumber)!=layer:
                    # API7 may create texts in the system layer even after assignment.
                    self.active()
                    d5=self.r.a5.ActiveDocument2D()
                    require(d5.ksChangeObjectLayer(int(obj.Reference),layer),"\u041d\u0435 \u0443\u0434\u0430\u043b\u043e\u0441\u044c \u043f\u0435\u0440\u0435\u043d\u0435\u0441\u0442\u0438 \u0442\u0435\u043a\u0441\u0442 \u043d\u0430 \u0441\u043b\u043e\u0439")
                require(int(obj.LayerNumber)==layer,"\u0421\u043b\u043e\u0439 \u043d\u0435 \u043f\u043e\u0434\u0442\u0432\u0435\u0440\u0436\u0434\u0451\u043d")
                require(str(self.r.cast(obj,"IText").Str).strip()==row.tag,"Текст не подтверждён")
                result.append((row.tag,"Создана" if created else "Обновлена"))
            except Exception as e:
                if created and obj is not None:
                    try:obj.Delete()
                    except Exception:pass
                elif prior:
                    try:
                        obj.X,obj.Y,obj.Angle=prior[:3]
                        t=self.r.cast(obj,"IText");t.Clear();t.Str=row.tag;obj.Update()
                        for (item,f),vals in zip(self.text_fonts(obj),prior[3]):
                            for k,val in vals.items():setattr(f,k,val)
                            item.Update()
                        obj.Update()
                    except Exception:pass
                result.append((row.tag,"Ошибка: "+str(e)))
        return result
