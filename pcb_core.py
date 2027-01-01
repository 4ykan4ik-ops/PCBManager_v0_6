"""Generic local BOM import and exact reference-designator matching."""
from dataclasses import dataclass
from pathlib import Path
from collections import Counter, defaultdict
import csv, io, posixpath, re, zipfile
import xml.etree.ElementTree as ET

FIELDS=("Designator","Description","Comment","Quantity")
ALIASES={
 "Designator":("designator","reference","refdes","reference designator","позиционное обозначение"),
 "Description":("description","описание","наименование"),
 "Comment":("comment","partnumber","part number","артикул"),
 "Quantity":("quantity","qty","кол-во","количество"),
}
def clean(v):return "" if v is None else str(v).strip()
def key(v):return clean(v).casefold()
def refs(s):
    return tuple(dict.fromkeys(x.strip() for x in re.split(r"[,;\s]+",clean(s)) if x.strip()))
def looks_like_designator(s):
    return bool(re.fullmatch(r"[A-Za-z]+[0-9]+[A-Za-z0-9_]*",clean(s)))
def natural(s):return tuple((0,int(x)) if x.isdecimal() else (1,x.casefold()) for x in re.split(r"(\d+)",s))
def full_name(description,comment):
    d,c=clean(description),clean(comment)
    if not d:return c
    if not c:return d
    return d+" "+c

@dataclass(frozen=True)
class Sheet:
    name:str
    rows:tuple

def read_sheets(path):
    p=Path(path)
    if p.suffix.lower()==".xlsx":return read_xlsx(p)
    if p.suffix.lower() not in (".csv",".tsv",".txt"):
        raise ValueError("Поддерживаются XLSX, CSV и TSV. XLS сохраните в XLSX.")
    data=p.read_bytes()
    for enc in ("utf-8-sig","utf-16","cp1251"):
        try:
            text=data.decode(enc)
            if "\x00" in text:continue
            break
        except UnicodeError:pass
    else:raise ValueError("Не распознана кодировка CSV")
    try:d=csv.Sniffer().sniff(text[:16384],delimiters=",;\t")
    except csv.Error:d=csv.excel_tab if p.suffix.lower()==".tsv" else csv.excel
    return (Sheet(p.stem,tuple(tuple(clean(x) for x in row) for row in csv.reader(io.StringIO(text),d))),)

def read_xlsx(p):
    ns={"m":"http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
    relns="{http://schemas.openxmlformats.org/package/2006/relationships}"
    rid="{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
    def col(s):
        n=0
        for c in re.match(r"[A-Z]+",s or "A").group():n=n*26+ord(c)-64
        return n-1
    def text_runs(el):
        return "".join(t.text or "" for t in el.findall(".//m:t",ns))
    with zipfile.ZipFile(p) as z:
        # Read XML only; no macros, external formulas or external links are executed.
        def xml(name):
            if z.getinfo(name).file_size>100_000_000:raise ValueError("Слишком большой XML")
            return ET.fromstring(z.read(name))
        names=set(z.namelist())
        strings=[]
        if "xl/sharedStrings.xml" in names:
            strings=[text_runs(e) for e in xml("xl/sharedStrings.xml").findall("m:si",ns)]
        targets={r.attrib["Id"]:r.attrib["Target"] for r in xml("xl/_rels/workbook.xml.rels") if r.attrib.get("TargetMode")!="External"}
        sheets=[]
        for s in xml("xl/workbook.xml").findall("m:sheets/m:sheet",ns):
            target=targets.get(s.get(rid),"")
            target=target.lstrip("/") if target.startswith("/") else posixpath.normpath(posixpath.join("xl",target))
            if target not in names:continue
            data=[]
            for row in xml(target).findall("m:sheetData/m:row",ns):
                vals=[]
                for c in row.findall("m:c",ns):
                    if c.get("t")=="inlineStr":v=text_runs(c)
                    else:
                        v=c.findtext("m:v",default="",namespaces=ns)
                        if c.get("t")=="s" and v:v=strings[int(v)]
                    idx=col(c.get("r","A"))
                    if idx>=16384:raise ValueError("Недопустимый столбец")
                    vals.extend([""]*max(0,idx+1-len(vals)));vals[idx]=clean(v)
                if any(vals):data.append(tuple(vals))
            sheets.append(Sheet(s.get("name","Лист"),tuple(data)))
        if not sheets:raise ValueError("В книге нет доступных листов")
        return tuple(sheets)

def headers(sheet):
    if not sheet.rows:raise ValueError("Лист пуст")
    def score(row):
        keys={key(x) for x in row}
        return sum(bool(keys.intersection(v)) for v in ALIASES.values())
    i=max(range(min(30,len(sheet.rows))),key=lambda n:score(sheet.rows[n]))
    raw=sheet.rows[i]; seen=Counter(); names=[]
    for j,v in enumerate(raw):
        v=v or f"Столбец {j+1}"
        seen[v]+=1;names.append(v if seen[v]==1 else f"{v} [{seen[v]}]")
    return tuple(names),sheet.rows[i+1:]

def default_mapping(cols):
    lookup={key(x):x for x in cols}
    return {f:next((lookup[a] for a in ALIASES[f] if a in lookup),"") for f in FIELDS}

@dataclass(frozen=True)
class BomRow:
    line:int; tags:tuple; name:str; pn:str; qty:str

@dataclass(frozen=True)
class Bom:
    rows:tuple
    index:dict
    conflicts:frozenset

def load_bom(sheet,mapping):
    cols,data=headers(sheet)
    for f in ("Designator","Description"):
        if mapping.get(f) not in cols:raise ValueError("Выберите столбец "+f)
    if len([v for v in mapping.values() if v])!=len(set(v for v in mapping.values() if v)):
        raise ValueError("Один столбец выбран для нескольких полей")
    ids={f:cols.index(mapping[f]) if mapping.get(f) in cols else -1 for f in FIELDS}
    rows=[]; matches=defaultdict(list)
    for i,r in enumerate(data,1):
        def get(f): j=ids[f]; return clean(r[j]) if 0<=j<len(r) else ""
        tags=refs(get("Designator"))
        if not tags:continue
        pn=get("Comment");desc=get("Description")
        x=BomRow(i,tags,full_name(desc,pn),pn,get("Quantity") or str(len(tags)))
        rows.append(x)
        for t in tags:matches[key(t)].append(x)
    if not rows:raise ValueError("Нет строк с позиционными обозначениями")
    conflict=frozenset(k for k,v in matches.items() if len(v)!=1)
    return Bom(tuple(rows),{k:v[0] for k,v in matches.items() if k not in conflict},conflict)

@dataclass(frozen=True)
class Occ:
    path:tuple; name:str; marking:str; section:str; notes:str; local:bool; ref:int
    quantity:str="1"; writable:bool=True; section_explicit:bool=True

@dataclass(frozen=True)
class Change:
    occ:Occ; row:BomRow; tag:str; notes:str; status:str

def candidate(name,notes,bom):
    # Exact match only; re-runs find the tag in the first note token.
    first=re.split(r"[;\n]",clean(notes),maxsplit=1)[0].strip()
    keys={x for x in (key(name),key(first)) if x in bom.index or x in bom.conflicts}
    if len(keys)!=1:return None,"Неоднозначное обозначение" if keys else "Нет в BOM"
    k=next(iter(keys))
    if k in bom.conflicts:return None,"Дубликат в BOM"
    return k,""

def plan(occs,bom):
    results=[]; unmatched=[]; groups=defaultdict(list)
    for occ in occs:
        k,why=candidate(occ.name,occ.notes,bom)
        if k is None:unmatched.append((occ,why));continue
        groups[k].append(occ)
    for k,items in groups.items():
        row=bom.index[k]
        tag=next(t for t in row.tags if key(t)==k)
        for occ in items:
            old=occ.notes
            first=re.split(r"[;\n]",clean(old),maxsplit=1)[0].strip()
            notes=old if key(first)==k else tag+("; "+old if old else "")
            if len(items)!=1:status="Повтор обозначения в модели"
            elif not row.name:status="Нет наименования в BOM"
            elif not occ.writable:status="Вложение внешней сборки: только просмотр"
            elif occ.notes==notes and occ.name==row.name:status="Уже обновлён"
            else:status="Готов"
            results.append(Change(occ,row,tag,notes,status))
    return tuple(results),tuple(unmatched)

def group_preview(bom,changes,unmatched):
    by_line=defaultdict(list)
    for c in changes:by_line[c.row.line].append(c)
    for row in bom.rows:
        cs=by_line[row.line]
        found={key(c.tag) for c in cs}
        missing=[t for t in row.tags if key(t) not in found]
        statuses=Counter(c.status for c in cs)
        parts=[f"BOM: {row.qty} / В модели: {len(cs)}"]+[f"{k}: {v}" for k,v in statuses.items()]
        if missing:parts.append("Нет в модели: "+", ".join(missing))
        try:
            if float(row.qty.replace(",","."))!=len(row.tags):parts.append("Кол-во BOM ≠ числу обозначений")
        except ValueError:parts.append("Кол-во не числовое")
        if any(key(t) in bom.conflicts for t in row.tags):parts.append("Дубли в BOM")
        marking=", ".join(sorted({c.occ.marking for c in cs if c.occ.marking},key=natural))
        section=", ".join(sorted({c.occ.section for c in cs if c.occ.section}))
        yield (row.name,marking,section,row.pn,row.qty,", ".join(row.tags),"; ".join(parts) or "Нет в модели")
    for o,why in unmatched:
        yield(o.name,o.marking,o.section,"",o.quantity,o.notes or o.name,why)

COLUMNS=("name","marking","section","pn","qty","notes")
def desired(c,edits):
    """Component edits override group edits; never propagate group quantity."""
    group=edits.get(("g",c.row.line),{})
    item=edits.get(("c",c.occ.path),{})
    o=c.occ
    pn=item.get("pn",group.get("pn",c.row.pn))
    name=item.get("name",group.get("name",c.row.name))
    if "name" not in item and "name" not in group and pn!=c.row.pn:
        old=c.row.pn
        base=name[:-len(old)].rstrip() if old and name.endswith(old) else name
        name=full_name(base,pn)
    note=item.get("notes",c.notes)
    first=re.split(r"[;\n]",clean(note),maxsplit=1)[0].strip()
    if key(first)!=key(c.tag):note=c.tag+("; "+note if note else "")
    return dict(name=name,marking=item.get("marking",group.get("marking",o.marking)),
                section=item.get("section",group.get("section",o.section)),
                pn=pn,qty=item.get("qty",o.quantity),notes=note,
                _write_section=("section" in item or "section" in group) and not o.section_explicit)

def is_changed(c,targets):
    return different(c.occ,targets)

def manual_desired(o,edits):
    """Manual edits for model occurrences without an unambiguous BOM match."""
    item=edits.get(("m",o.path),edits.get(("c",o.path),{}))
    pn=item.get("pn","")
    name=item.get("name",o.name)
    if pn and pn not in name:name=full_name(name,pn)
    note=item.get("notes",o.notes)
    if item and looks_like_designator(o.name) and (name!=o.name or "notes" in item):
        first=re.split(r"[;\n]",clean(note),maxsplit=1)[0].strip()
        if key(first)!=key(o.name):note=o.name+("; "+note if note else "")
    return dict(name=name,marking=item.get("marking",o.marking),
                section=item.get("section",o.section),pn=pn,
                qty=item.get("qty",o.quantity),notes=note,
                _write_section="section" in item and not o.section_explicit)

def different(o,t):
    return bool(t.get("_write_section")) or any(t[f]!=getattr(o,f if f!="qty" else "quantity") for f in ("name","marking","section","qty","notes"))

def build_targets(changes,unmatched,edits,excluded=()):
    """Automatic unambiguous matches plus explicit manual edits of model-only rows."""
    result=[]
    for c in changes:
        if ("g",c.row.line) in excluded or ("c",c.occ.path) in excluded:continue
        if c.status in ("Готов","Уже обновлён"):
            t=desired(c,edits)
        else:
            if not c.occ.writable or ("c",c.occ.path) not in edits:continue
            t=manual_desired(c.occ,edits)
        if c.occ.writable and different(c.occ,t):result.append((c.occ,c.tag,t))
    for o,why in unmatched:
        if ("m",o.path) in excluded:continue
        if not o.writable or ("m",o.path) not in edits:continue
        t=manual_desired(o,edits)
        if different(o,t):result.append((o,o.name,t))
    return result

def editable_targets(selected,changes,unmatched,excluded=()):
    """Expand group selection into unique actual writable model rows."""
    selected=set(selected)
    targets=[]
    for c in changes:
        gt,ct=("g",c.row.line),("c",c.occ.path)
        if not c.occ.writable or gt in excluded or ct in excluded:continue
        if gt in selected or ct in selected:targets.append(ct)
    for o,_ in unmatched:
        mt=("m",o.path)
        if o.writable and mt in selected and mt not in excluded:targets.append(mt)
    return tuple(dict.fromkeys(targets))

def apply_batch_edits(edits,targets,field,value):
    if field not in COLUMNS:raise ValueError("Unknown field")
    for t in targets:edits.setdefault(t,{})[field]=value
