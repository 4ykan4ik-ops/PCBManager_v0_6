"""Native KOMPAS specification section serialization, confirmed in v25 UI."""
from xml.etree import ElementTree as ET

# Simple specification style GOST R 2.106-2019; verified on installed ASCON sample.
DEFAULT_SECTIONS={5:"\u0414\u043e\u043a\u0443\u043c\u0435\u043d\u0442\u0430\u0446\u0438\u044f",10:"\u041a\u043e\u043c\u043f\u043b\u0435\u043a\u0441\u044b",15:"\u0421\u0431\u043e\u0440\u043e\u0447\u043d\u044b\u0435 \u0435\u0434\u0438\u043d\u0438\u0446\u044b",20:"\u0414\u0435\u0442\u0430\u043b\u0438",23:"\u041f\u0440\u043e\u0433\u0440\u0430\u043c\u043c\u043d\u044b\u0435 \u0438\u0437\u0434\u0435\u043b\u0438\u044f \u0438 \u0431\u0430\u0437\u044b \u0434\u0430\u043d\u043d\u044b\u0445",25:"\u0421\u0442\u0430\u043d\u0434\u0430\u0440\u0442\u043d\u044b\u0435 \u0438\u0437\u0434\u0435\u043b\u0438\u044f",30:"\u041f\u0440\u043e\u0447\u0438\u0435 \u0438\u0437\u0434\u0435\u043b\u0438\u044f",32:"\u0418\u043d\u0441\u0442\u0440\u0443\u043c\u0435\u043d\u0442",33:"\u041f\u0440\u0438\u043d\u0430\u0434\u043b\u0435\u0436\u043d\u043e\u0441\u0442\u0438",34:"\u041f\u0440\u0438\u0441\u043f\u043e\u0441\u043e\u0431\u043b\u0435\u043d\u0438\u044f",35:"\u041c\u0430\u0442\u0435\u0440\u0438\u0430\u043b\u044b",40:"\u041a\u043e\u043c\u043f\u043b\u0435\u043a\u0442\u044b"}
SUBFIELDS=("subSectionNumb","addSectionNumb","addSecBlockNumb","nesSectionNumb","nesSecBlockNumb")

def normal(s):return " ".join(str(s or "").split())
def xml_root(raw):
    if not raw or len(raw)>100000 or "<!DOCTYPE" in raw.upper() or "<!ENTITY" in raw.upper():return None
    try:
        e=ET.fromstring(raw)
        return e if e.tag=="document" else None
    except (ET.ParseError,TypeError):return None

def native_pair(raw):
    """Return the actual section name and positive integer ID, never a plain string."""
    e=xml_root(raw)
    if e is None:return None
    fields={}
    for p in e.findall("property"):
        id=p.get("id")
        if id in ("sectionName","sectionNumb"):
            if id in fields:return None
            fields[id]=p
    try:
        name=fields["sectionName"];num=fields["sectionNumb"]
        if name.get("type")!="string" or num.get("type")!="int":return None
        v=normal(name.get("value"));i=int(num.get("value"))
        if v and i>0:return (v,i)
    except (KeyError,ValueError,TypeError):pass
    return None

def section_entry(name,active_style=None):
    source=active_style or DEFAULT_SECTIONS
    found=[(normal(n),int(code)) for code,n in source.items() if normal(n).casefold()==normal(name).casefold()]
    if len(found)!=1:raise ValueError("\u0420\u0430\u0437\u0434\u0435\u043b \u043d\u0435 \u043d\u0430\u0439\u0434\u0435\u043d \u043e\u0434\u043d\u043e\u0437\u043d\u0430\u0447\u043d\u043e \u0432 \u0441\u0442\u0438\u043b\u0435 \u0441\u043f\u0435\u0446\u0438\u0444\u0438\u043a\u0430\u0446\u0438\u0438: "+name)
    return found[0]

def section_xml(name,num):
    # API parses root attributes as a bogus child; omit them. Native UI reads typed children.
    e=ET.Element("document")
    for id,value,typ in [("sectionName",name,"string"),("sectionNumb",str(num),"int")]+[(x,"0","int") for x in SUBFIELDS]:
        ET.SubElement(e,"property",{"id":id,"value":value,"type":typ})
    return ET.tostring(e,encoding="unicode")

def write_section(keeper,prop,name,active_style=None):
    name,num=section_entry(name,active_style)
    if not keeper.SetComplexPropertyValue(prop,section_xml(name,num)):
        raise RuntimeError("\u041a\u041e\u041c\u041f\u0410\u0421 \u043d\u0435 \u0437\u0430\u043f\u0438\u0441\u0430\u043b \u0441\u043e\u0441\u0442\u0430\u0432\u043d\u043e\u0435 \u0441\u0432\u043e\u0439\u0441\u0442\u0432\u043e")
    raw,from_source=keeper.GetComplexPropertyValue(prop,None)
    if native_pair(raw)!=(name,num) or from_source:
        raise RuntimeError("\u041a\u041e\u041c\u041f\u0410\u0421 \u043d\u0435 \u043f\u043e\u0434\u0442\u0432\u0435\u0440\u0434\u0438\u043b \u0438\u043c\u044f \u0438 \u043d\u043e\u043c\u0435\u0440 \u0440\u0430\u0437\u0434\u0435\u043b\u0430")
    return name,num

def restore_section(keeper,prop,raw):
    e=xml_root(raw)
    if e is not None and list(e):
        # Retain native subsections but omit read-only root attributes.
        new=ET.Element("document")
        for child in e.findall("property"):
            if child.get("id")!="<xmlattr>":new.append(child)
        return keeper.SetComplexPropertyValue(prop,ET.tostring(new,encoding="unicode"))
    return keeper.SetPropertyValue(prop,e.get("value","") if e is not None else "",False)
