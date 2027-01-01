# -*- coding: utf-8 -*-
"""KOMPAS PCB Manager 0.6, source version."""
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from pathlib import Path
import queue, threading, traceback, sys
from collections import defaultdict
from pcb_core import (FIELDS, COLUMNS, read_sheets, headers, default_mapping,
                      load_bom, group_preview, desired, is_changed, manual_desired, different, build_targets, editable_targets, apply_batch_edits)
from bom_core import SECTIONS
from stk_theme import STKTheme

TITLE="KOMPAS PCB Manager 0.6"
HEAD=("Наименование","Обозначение","Раздел спецификации","PartNumber","Кол-во","Примечание","Статус")

class Tip:
    def __init__(self,w,text):
        self.w=w;self.text=text;self.win=None;self.job=None
        w.bind("<Enter>",self.schedule,add="+");w.bind("<Leave>",self.hide,add="+")
        w.bind("<ButtonPress>",self.hide,add="+")
    def schedule(self,e):self.job=self.w.after(600,self.show)
    def show(self):
        self.job=None;self.win=tk.Toplevel(self.w);self.win.wm_overrideredirect(True)
        self.win.wm_geometry(f"+{self.w.winfo_rootx()+12}+{self.w.winfo_rooty()+self.w.winfo_height()+6}")
        ttk.Label(self.win,text=self.text,wraplength=430,padding=8).pack()
    def hide(self,e=None):
        if self.job:self.w.after_cancel(self.job);self.job=None
        if self.win:self.win.destroy();self.win=None

class Worker:
    # COM objects are created and retained in one STA thread.
    def __init__(self):
        self.requests=queue.Queue();self.results=queue.Queue()
        threading.Thread(target=self.run,daemon=True).start()
    def run(self):
        import pythoncom
        pythoncom.CoInitialize()
        session=None
        try:
            while True:
                job,args=self.requests.get()
                try:
                    if job=="scan":
                        from pcb_kompas import Session
                        session=Session()
                        changes,unmatched=session.scan(*args)
                        result=(session.label,changes,unmatched)
                    elif job=="apply":
                        if session is None:raise RuntimeError("Сначала выполните анализ")
                        result=session.apply(*args)
                    else:return
                    self.results.put((job,result,None))
                except Exception as e:self.results.put((job,None,str(e)+"\n"+traceback.format_exc()))
        finally:pythoncom.CoUninitialize()

class App:
    def __init__(self,root):
        self.root=root;root.title(TITLE);root.geometry("1460x780");root.minsize(880,520)
        self.theme=STKTheme(root);self.theme.header(self.journal)
        self.worker=Worker();self.sheets=();self.bom=None;self.changes=();self.unmatched=()
        self.edits={};self.excluded=set();self.targets={};self.editor=None;self.busy=False;self.valid=False
        self.log=[];self.file=Path();self.open_groups=False
        workspace=self.theme.workspace()
        self.notebook=ttk.Notebook(workspace);self.notebook.pack(fill="both",expand=True,padx=4,pady=4)
        work=ttk.Frame(self.notebook,style="Workspace.TFrame")
        self.notebook.add(work,text="Работа с BOM")
        from mark_ui import DrawingPanel
        draw=ttk.Frame(self.notebook,style="Workspace.TFrame")
        self.notebook.add(draw,text="Работа с чертежом")
        self.drawing_panel=DrawingPanel(root,draw,self.theme,lambda:self.bom.index.keys() if self.bom is not None else ())
        top=ttk.Frame(work,padding=12,style="Panel.TFrame");top.pack(fill="x",padx=10,pady=(10,5))
        self.filetext=tk.StringVar(value="BOM не загружен")
        ttk.Button(top,text="Загрузить BOM",image=self.theme.icons["files"],compound="left",command=self.open_file).grid(row=0,column=0,padx=(0,10),sticky="w")
        ttk.Label(top,textvariable=self.filetext,style="Section.TLabel").grid(row=0,column=1,columnspan=4,sticky="w")
        self.sheetvar=tk.StringVar()
        ttk.Label(top,text="Лист:").grid(row=1,column=0,sticky="w",pady=(10,2))
        self.sheetbox=ttk.Combobox(top,state="readonly",textvariable=self.sheetvar,width=25)
        self.sheetbox.grid(row=1,column=1,sticky="ew",pady=(10,2))
        self.sheetbox.bind("<<ComboboxSelected>>",lambda e:self.select_sheet())
        self.mapping={}
        self.maps={}
        for j,(f,label) in enumerate(zip(FIELDS,("Позиционное обозначение","Наименование","PartNumber","Количество")),1):
            ttk.Label(top,text=label).grid(row=2,column=j,sticky="w",padx=4,pady=(8,2))
            var=tk.StringVar();self.mapping[f]=var
            box=ttk.Combobox(top,state="readonly",textvariable=var,width=22);self.maps[f]=box
            box.grid(row=3,column=j,sticky="ew",padx=4)
            box.bind("<<ComboboxSelected>>",lambda e:self.invalidate())
            top.columnconfigure(j,weight=1)
        ttk.Label(top,text="Поля BOM",style="Section.TLabel").grid(row=3,column=0,sticky="w")
        self.reveal=tk.BooleanVar(value=False)
        toggle=ttk.Checkbutton(top,text="Раскрывать стандартные и покупные сборки",variable=self.reveal,command=self.invalidate)
        self.reveal_toggle=toggle
        toggle.grid(row=4,column=0,columnspan=5,sticky="w",pady=(12,0))
        Tip(toggle,"Включает поиск позиционных обозначений внутри стандартных и покупных сборок, если сама сборка не найдена в BOM. Уже сопоставленный компонент рассматривается как единое изделие.")
        bar=ttk.Frame(work,padding=10,style="Panel.TFrame");bar.pack(fill="x",padx=10,pady=5)
        self.analyze_btn=ttk.Button(bar,text="Анализ / обновить состав",image=self.theme.icons["restore"],compound="left",command=self.analyze);self.analyze_btn.pack(side="left",padx=(0,8))
        self.apply_btn=ttk.Button(bar,text="Применить изменения",style="Primary.TButton",image=self.theme.icons["play"],compound="left",command=self.apply,state="disabled")
        self.apply_btn.pack(side="left",padx=(0,8))
        ttk.Button(bar,text="Свернуть / раскрыть",command=self.toggle_all).pack(side="left",padx=(0,8))
        ttk.Button(bar,text="Сбросить правки",command=self.reset_edits).pack(side="left")
        exclusions=ttk.Frame(work,padding=(10,5),style="Panel.TFrame");exclusions.pack(fill="x",padx=10,pady=(0,5))
        self.batch_btn=ttk.Button(exclusions,text="Пакетное изменение",command=self.open_batch)
        self.batch_btn.pack(side="left",padx=(0,8))
        Tip(self.batch_btn,"Выделите строки Ctrl/Shift, выберите столбец и новое значение.")
        x=ttk.Button(exclusions,text="Исключить компонент",command=self.exclude_selected);x.pack(side="left",padx=(0,8))
        Tip(x,"Убирает выбранные строки из списка обработки. Не меняет сборку или спецификацию КОМПАС.")
        ttk.Button(exclusions,text="Вернуть компонент",command=self.restore_selected).pack(side="left",padx=(0,8))
        self.show_excluded=tk.BooleanVar(value=True)
        ttk.Checkbutton(exclusions,text="Показать исключённые",variable=self.show_excluded,command=self.render).pack(side="left",padx=8)
        self.search=tk.StringVar();ttk.Label(bar,text="Поиск").pack(side="left",padx=(18,5))
        ttk.Entry(bar,textvariable=self.search,width=28).pack(side="left",fill="x",expand=True)
        self.search.trace_add("write",lambda *_:self.render())
        self.status=tk.StringVar(value="Загрузите XLSX или CSV, затем выполните анализ.")
        text=ttk.Frame(work,padding=(10,5),style="Panel.TFrame");text.pack(fill="x",padx=10)
        ttk.Label(text,textvariable=self.status,style="Section.TLabel").pack(anchor="w")
        ttk.Label(text,text="Двойной щелчок по ячейке — редактирование. Количество группы — из BOM; количество вложенной строки — свойство отдельного компонента.",style="Muted.TLabel",wraplength=1200).pack(anchor="w",pady=2)
        box=ttk.Frame(work,style="Card.TFrame");box.pack(fill="both",expand=True,padx=10,pady=(5,10))
        self.tree=ttk.Treeview(box,columns=COLUMNS+("status",),show="tree headings",selectmode="extended",style="PCB.Treeview")
        ys=ttk.Scrollbar(box,orient="vertical",command=self.tree.yview);xs=ttk.Scrollbar(box,orient="horizontal",command=self.tree.xview)
        self.tree.configure(yscrollcommand=ys.set,xscrollcommand=xs.set)
        self.tree.grid(row=0,column=0,sticky="nsew");ys.grid(row=0,column=1,sticky="ns");xs.grid(row=1,column=0,sticky="ew")
        box.rowconfigure(0,weight=1);box.columnconfigure(0,weight=1)
        self.tree.heading("#0",text="Позиция");self.tree.column("#0",width=110,minwidth=80,stretch=False)
        for col,lab,width in zip(COLUMNS+("status",),HEAD,(350,135,170,180,80,175,240)):
            self.tree.heading(col,text=lab);self.tree.column(col,width=width,minwidth=60,stretch=col in ("name","notes","status"))
        st=ttk.Style(root)
        st.configure("PCB.Treeview",background="#FFFFFF",fieldbackground="#FFFFFF",foreground="#16273A",rowheight=28,borderwidth=1)
        st.configure("PCB.Treeview.Heading",background="#DDE6F0",foreground="#193A59",relief="flat",padding=(5,7))
        st.map("PCB.Treeview",background=[("selected","#C9DDF5")],foreground=[("selected","#102A43")])
        self.tree.tag_configure("error",foreground="#926216",background="#FFFFFF")
        self.tree.tag_configure("changed",foreground="#207142",background="#FFFFFF")
        self.tree.tag_configure("branch",font=self.theme.fonts["heading"],background="#F5F7FA")
        self.tree.tag_configure("excluded",foreground="#77828C",background="#F0F2F5")
        st.configure("PCB.TEntry",fieldbackground="#FFFFFF",foreground="#16273A",insertcolor="#16273A")
        st.configure("PCB.TCombobox",fieldbackground="#FFFFFF",foreground="#16273A")
        st.map("PCB.TCombobox",fieldbackground=[("readonly","#FFFFFF")],foreground=[("readonly","#16273A")])
        self.tree.bind("<Double-1>",self.start_edit)
        self.tree.bind("<F2>",lambda e:self.open_batch())
        self.tree.bind("<Control-c>",self.copy_rows)
        root.after(100,self.poll)
    def invalidate(self):
        self.valid=False;self.apply_btn.configure(state="disabled")
        self.status.set("Настройки изменены. Выполните анализ заново.")
    def open_file(self):
        if self.busy:return
        path=filedialog.askopenfilename(title="Файл BOM",filetypes=[("BOM XLSX / CSV","*.xlsx *.csv *.tsv *.txt"),("Все файлы","*.*")])
        if not path:return
        try:
            self.sheets=read_sheets(path);self.file=Path(path)
            self.filetext.set(self.file.name)
            self.sheetbox["values"]=[s.name for s in self.sheets]
            self.sheetbox.current(0);self.select_sheet()
            self.log.append("Загружен файл BOM: "+self.file.name)
        except Exception as e:messagebox.showerror(TITLE,str(e),parent=self.root)
    def select_sheet(self):
        if not self.sheets:return
        try:
            self.sheet=self.sheets[self.sheetbox.current()]
            names,_=headers(self.sheet);mapping=default_mapping(names)
            for f in FIELDS:self.maps[f]["values"]=("",)+names;self.mapping[f].set(mapping[f])
            self.invalidate();self.bom=None;self.changes=();self.unmatched=();self.edits={};self.excluded=set();self.render()
        except Exception as e:messagebox.showerror(TITLE,str(e),parent=self.root)
    def set_busy(self,value):
        self.busy=value
        self.sheetbox.configure(state="disabled" if value else "readonly")
        self.reveal_toggle.configure(state="disabled" if value else "normal")
        for box in self.maps.values():box.configure(state="disabled" if value else "readonly")
        self.analyze_btn.configure(state="disabled" if value else "normal")
        self.apply_btn.configure(state="normal" if self.valid and not value else "disabled")
    def analyze(self):
        if self.busy:return
        self.finish_editor(False)
        try:
            if not self.sheets:raise ValueError("Сначала загрузите BOM")
            self.bom=load_bom(self.sheet,{f:v.get() for f,v in self.mapping.items()})
            self.edits={};self.excluded=set();self.valid=False;self.set_busy(True);self.status.set("Чтение открытой сборки...")
            self.reveal_at_scan=self.reveal.get()
            self.worker.requests.put(("scan",(self.bom,self.reveal_at_scan)))
        except Exception as e:messagebox.showerror(TITLE,str(e),parent=self.root)
    def apply(self):
        if self.busy or not self.valid:return
        self.finish_editor(True)
        n=len(build_targets(self.changes,self.unmatched,self.edits,self.excluded))
        if not n:messagebox.showinfo(TITLE,"Нет изменений для применения.",parent=self.root);return
        if not messagebox.askyesno(TITLE,f"Изменить текстовые свойства {n} компонентов активной сборки?\n\nФайлы автоматически не сохраняются. Геометрия не меняется.",parent=self.root):return
        self.set_busy(True);self.status.set("Запись свойств...")
        self.worker.requests.put(("apply",(self.bom,self.reveal_at_scan,self.changes,{k:dict(v) for k,v in self.edits.items()},frozenset(self.excluded))))
    def poll(self):
        try:
            while True:
                job,result,error=self.worker.results.get_nowait()
                self.set_busy(False)
                if error:
                    self.valid=False;self.set_busy(False);self.status.set("Операция не завершена. См. журнал.")
                    self.log.append(error);messagebox.showerror(TITLE,error.split("\n")[0],parent=self.root)
                elif job=="scan":
                    self.model,self.changes,self.unmatched=result;self.valid=True;self.set_busy(False);self.render()
                    self.log.append("Анализ завершён: "+str(len(self.changes))+" сопоставлений.")
                else:
                    self.log.extend(tag+": "+status for tag,status in result)
                    ok=sum(status=="Обновлён" for _,status in result)
                    self.valid=False;self.set_busy(False)
                    self.status.set(f"Обновлено: {ok}; пропущено / ошибок: {len(result)-ok}. Сохраните сборку в КОМПАС при необходимости.")
                    messagebox.showinfo(TITLE,f"Обновлено: {ok}\nПропущено / ошибок: {len(result)-ok}\nПодробности в журнале.",parent=self.root)
        except queue.Empty:pass
        self.root.after(100,self.poll)
    def render(self):
        if self.busy:return
        self.finish_editor(False)
        opened={self.targets.get(i) for i in self.tree.get_children() if self.tree.item(i,"open")}
        selected={self.targets.get(i) for i in self.tree.selection()}
        self.tree.delete(*self.tree.get_children());self.targets={}
        if self.bom is None:return
        groups=defaultdict(list)
        for c in self.changes:groups[c.row.line].append(c)
        q=self.search.get().casefold().strip()
        def show(values):return not q or q in " ".join(str(v) for v in values).casefold()
        previews=list(group_preview(self.bom,self.changes,()))
        for row,preview in zip(self.bom.rows,previews):
            group_target=("g",row.line)
            group_excluded=group_target in self.excluded
            if group_excluded and not self.show_excluded.get():continue
            group=self.edits.get(group_target,{})
            v=list(preview)
            for j,f in enumerate(COLUMNS):
                if f in group:v[j]=group[f]
            cs=groups[row.line]
            children=[]
            for c in cs:
                child_excluded=group_excluded or ("c",c.occ.path) in self.excluded
                if child_excluded and not self.show_excluded.get():continue
                t=desired(c,self.edits) if c.status in ("Готов","Уже обновлён") else manual_desired(c.occ,self.edits)
                status=c.status
                if c.status in ("Готов","Уже обновлён"):status="Готов" if is_changed(c,t) else "Уже обновлён"
                vv=[t[f] for f in COLUMNS]+[status]
                if c.occ.writable and different(c.occ,t) and ("c",c.occ.path) in self.edits:vv[-1]="Ручные правки"
                if child_excluded:vv[-1]="Исключён из обработки"
                children.append((c,vv))
            if children:
                for j in (0,1,2,3):
                    vals=list(dict.fromkeys(vv[j] for _,vv in children if vv[j]))
                    if vals:v[j]=" / ".join(vals)
            if group_excluded:v[-1]="Исключена из обработки"
            elif any(("c",c.occ.path) in self.excluded for c in cs):v[-1]+="; Есть исключённые"
            if not show(v) and not any(show(vv) or show([c.tag]) for c,vv in children):continue
            iid=self.tree.insert("","end",text=f"{len(row.tags)} поз.",values=v,tags=("excluded",) if group_excluded else ("branch",),open=self.open_groups or ("g",row.line) in opened)
            self.targets[iid]=("g",row.line)
            for c,vv in children:
                j=self.tree.insert(iid,"end",text=c.tag,values=vv,tags=("excluded",) if group_excluded or ("c",c.occ.path) in self.excluded else ("changed",) if vv[-1]=="Готов" else ("error",) if c.status not in ("Готов","Уже обновлён") else ())
                self.targets[j]=("c",c.occ.path)
        for o,why in self.unmatched:
            excluded=("m",o.path) in self.excluded
            if excluded and not self.show_excluded.get():continue
            t=manual_desired(o,self.edits)
            status=why
            if not o.writable:status+="; Только просмотр"
            if o.writable and different(o,t):status+="; Ручные правки"
            if excluded:status="Исключён из обработки"
            v=tuple(t[f] for f in COLUMNS)+(status,)
            if show(v):
                j=self.tree.insert("","end",text=o.name,values=v,tags=("excluded",) if excluded else ("changed",) if o.writable and different(o,t) else ("error",))
                self.targets[j]=("m",o.path)
        if selected:
            keep=[i for i,t in self.targets.items() if t in selected]
            if keep:self.tree.selection_set(keep)
        if self.valid:
            n=len(build_targets(self.changes,self.unmatched,self.edits,self.excluded))
            self.status.set(f"{getattr(self,'model','Сборка')}  |  BOM: {len(self.bom.rows)} строк  |  Сопоставлено: {len(self.changes)}  |  К записи: {n}  |  Без пары: {len(self.unmatched)}  |  Исключено: {len(self.excluded)}")
    def exclude_selected(self):
        if self.busy or not self.valid:return
        self.finish_editor(True)
        for i in self.tree.selection():
            target=self.targets.get(i)
            if target:self.excluded.add(target)
        self.render()
    def restore_selected(self):
        if self.busy or not self.valid:return
        for i in self.tree.selection():
            target=self.targets.get(i)
            if target:
                self.excluded.discard(target)
                parent=self.tree.parent(i)
                if parent and self.targets.get(parent) in self.excluded:
                    self.excluded.discard(self.targets.get(parent))
                    for child in self.tree.get_children(parent):
                        if child!=i and self.targets.get(child):self.excluded.add(self.targets[child])
        self.render()
    def toggle_all(self):
        self.open_groups=not self.open_groups
        for item in self.tree.get_children():self.tree.item(item,open=self.open_groups)
    def reset_edits(self):
        if self.busy:return
        self.edits={};self.render()

    def start_edit(self,event):
        if self.busy or not self.valid:return
        iid=self.tree.identify_row(event.y);col=self.tree.identify_column(event.x)
        if not iid or iid not in self.targets or col in ("#0",""):return
        idx=int(col[1:])-1
        if idx<0 or idx>=len(COLUMNS):return
        t=self.targets[iid]
        if t in self.excluded or self.targets.get(self.tree.parent(iid)) in self.excluded:return
        self.open_edit((t,),COLUMNS[idx],single=True)
        return "break"

    def finish_editor(self,save):
        # Cell edits are committed by the explicit dialog button.
        return

    def open_batch(self):
        if self.busy or not self.valid:return
        selected=tuple(self.targets[i] for i in self.tree.selection() if i in self.targets)
        if not selected:
            messagebox.showinfo(TITLE,"Выделите одну или несколько строк (Ctrl/Shift).",parent=self.root);return
        self.open_edit(selected,"section")

    def open_edit(self,selected,field,single=False):
        targets=editable_targets(selected,self.changes,self.unmatched,self.excluded)
        preview_only=False
        if single and selected[0][0]=="g" and field=="qty":
            # Quantity on a BOM group is a comparison value, not the individual quantity.
            targets=selected;preview_only=True
        if not targets:
            if single and selected[0][0]=="g" and not any(c.row.line==selected[0][1] for c in self.changes):
                targets=selected;preview_only=True
            else:
                messagebox.showinfo(TITLE,"Нет доступных для записи компонентов. Исключённые и вложения внешних сборок не меняются.",parent=self.root);return
        win=tk.Toplevel(self.root);win.title("Изменить свойства");win.transient(self.root)
        win.geometry("590x250");win.resizable(True,False)
        panel=ttk.Frame(win,padding=16);panel.pack(fill="both",expand=True)
        label=("Только таблица BOM (в модели не записывается)" if preview_only else f"Выбрано компонентов: {len(targets)}")
        ttk.Label(panel,text=label,style="Section.TLabel").pack(anchor="w")
        ttk.Label(panel,text="Столбец").pack(anchor="w",pady=(8,2))
        fvar=tk.StringVar(value=HEAD[COLUMNS.index(field)])
        box=ttk.Combobox(panel,textvariable=fvar,values=HEAD[:6],state="disabled" if single else "readonly");box.pack(fill="x")
        ttk.Label(panel,text="Новое значение").pack(anchor="w",pady=(8,2))
        value=tk.StringVar(); holder=ttk.Frame(panel);holder.pack(fill="x")
        rows={t:i for i,t in self.targets.items()}
        def select_field(event=None):
            f=COLUMNS[HEAD.index(fvar.get())]
            found={self.tree.set(rows[t],f) for t in targets if t in rows}
            value.set(next(iter(found)) if len(found)==1 else "")
            for w in holder.winfo_children():w.destroy()
            if f=="section":
                widget=ttk.Combobox(holder,textvariable=value,values=SECTIONS,state="readonly")
            else:
                widget=ttk.Entry(holder,textvariable=value);widget.select_range(0,"end")
            widget.pack(fill="x");widget.focus_set()
        def commit():
            f=COLUMNS[HEAD.index(fvar.get())];v=value.get().strip()
            if f=="name" and not v:
                messagebox.showwarning(TITLE,"Наименование не должно быть пустым.",parent=win);return
            if f=="section" and v not in SECTIONS:
                messagebox.showwarning(TITLE,"Выберите раздел спецификации.",parent=win);return
            if f=="qty":
                try:
                    if not 0<float(v.replace(",","."))<1e12:raise ValueError()
                except ValueError:
                    messagebox.showwarning(TITLE,"Количество должно быть положительным.",parent=win);return
            apply_batch_edits(self.edits,targets,f,v)
            win.destroy();self.render()
        row=ttk.Frame(panel);row.pack(fill="x",pady=(12,0))
        self.edit_commit=ttk.Button(row,text="Принять",style="Primary.TButton",command=commit);self.edit_commit.pack(side="right")
        ttk.Button(row,text="Отмена",command=win.destroy).pack(side="right",padx=(0,8))
        self.edit_window=win;self.edit_field=fvar;self.edit_value=value;self.edit_field_changed=select_field
        box.bind("<<ComboboxSelected>>",select_field);win.bind("<Return>",lambda e:commit());win.bind("<Escape>",lambda e:win.destroy())
        select_field();win.grab_set()
    def copy_rows(self,event):
        text="\n".join("\t".join(str(v) for v in self.tree.item(i,"values")) for i in self.tree.selection())
        if text:self.root.clipboard_clear();self.root.clipboard_append(text)
        return "break"
    def journal(self):
        w=tk.Toplevel(self.root);w.title("Журнал операций");w.geometry("850x450")
        t=tk.Text(w,wrap="word");t.pack(fill="both",expand=True,padx=8,pady=8)
        t.insert("1.0","\n".join(self.log) or "Журнал пуст.");t.configure(state="disabled")

def main():
    root=tk.Tk();app=App(root)
    if "--self-test" in sys.argv:
        root.update_idletasks();root.update();print("UI_OK",root.title(),app.tree["columns"],len(app.notebook.tabs()));root.destroy()
    else:root.mainloop()

if __name__=="__main__":main()
