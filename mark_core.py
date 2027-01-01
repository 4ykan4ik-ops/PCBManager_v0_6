"""Generic 2D drawing label placement. Units in preview are paper millimetres."""
from dataclasses import dataclass,replace
import math,re

@dataclass(frozen=True)
class Frame:
    x:float;y:float;scale:float;angle:float
    def __post_init__(self):
        if self.scale<=0 or not all(map(math.isfinite,(self.x,self.y,self.scale,self.angle))):
            raise ValueError("Некорректный масштаб или положение вида")
    def from_sheet(self,x,y):
        a=math.radians(self.angle);c,s=math.cos(a),math.sin(a)
        dx,dy=(x-self.x)/self.scale,(y-self.y)/self.scale
        return c*dx+s*dy,-s*dx+c*dy
    def to_sheet(self,x,y):
        a=math.radians(self.angle);c,s=math.cos(a),math.sin(a)
        return self.x+self.scale*(c*x-s*y),self.y+self.scale*(s*x+c*y)

@dataclass(frozen=True)
class Font:
    name:str="GOST type A"
    height:float=3.5
    width:float=1.0
    italic:bool=False
    bold:bool=False
    angle:float=0.
    offset:float=1.0
    position:str="Сверху справа"
    def __post_init__(self):
        if not self.name.strip() or not all(map(math.isfinite,(self.height,self.width,self.angle,self.offset))):
            raise ValueError("Некорректные параметры текста")
        if not 0.5<=self.height<=40 or not 0.3<=self.width<=3 or not 0<=self.offset<=50:
            raise ValueError("Высота 0,5–40 мм; ширина 0,3–3; отступ 0–50 мм")
    @property
    def values(self):
        return dict(FontName=self.name,Height=self.height,WidthFactor=self.width,Italic=self.italic,Bold=self.bold,Underline=False)

@dataclass(frozen=True)
class Marker:
    tag:str
    name:str
    bounds:tuple|None
    x:float|None=None
    y:float|None=None
    status:str="Готов"
    manual:bool=False

def reference_label(name,notes,allowed=()):
    # Only exact position identifiers. Existing specification text is untouched.
    first=re.split(r"[;\n]",str(notes or "").strip(),maxsplit=1)[0].strip()
    if re.fullmatch(r"[A-Za-z]+[0-9]+[A-Za-z0-9_]*",first):return first
    if not first and str(name).casefold() in allowed:return str(name)
    return ""

def layout(row,font):
    if row.bounds is None or row.status!="Готов" or row.manual:return row
    x1,y1,x2,y2=row.bounds
    if not all(map(math.isfinite,row.bounds)) or x1>x2 or y1>y2:
        return replace(row,status="Некорректные границы")
    off=font.offset
    if font.position=="Над компонентом":
        x=(x1+x2)/2-font.height*font.width*len(row.tag)*0.3;y=y2+off
    elif font.position=="В центре":
        x=(x1+x2)/2-font.height*font.width*len(row.tag)*0.3;y=(y1+y2)/2
    else:x=x2+off;y=y2+off
    return replace(row,x=x,y=y)

def duplicate_safe(rows):
    from collections import Counter
    counts=Counter(r.tag.casefold() for r in rows)
    return tuple(replace(r,status="Повтор позиционного обозначения",x=None,y=None) if counts[r.tag.casefold()]>1 else r for r in rows)

TOP="Верхняя"
BOTTOM="Нижняя"
def projection_side(projection="",name=""):
    """Map standard KOMPAS front/rear and top/bottom orientations."""
    for text in (projection,name):
        text=str(text or "").casefold()
        if any(word in text for word in ("сзади","снизу","задний","нижний","rear","back","bottom")):return BOTTOM
        if any(word in text for word in ("спереди","сверху","передний","верхний","front","top")):return TOP
    return None
def gerber_kind(side):
    if side==TOP:return "GTO"
    if side==BOTTOM:return "GBO"
    raise ValueError("Select a board side")
def gerber_side(path):
    from pathlib import Path
    ext=Path(path).suffix.lower()
    if ext==".gto":return TOP
    if ext==".gbo":return BOTTOM
    raise ValueError("File must be GTO or GBO")
def marking_layer(kind):
    if kind not in ("GTO","GBO"):raise ValueError("Unknown overlay")
    return "PCB Manager - "+kind
