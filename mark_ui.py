"""Second tab: review and apply plain CAD drawing reference labels."""
import tkinter as tk
from tkinter import ttk,filedialog,messagebox,simpledialog
from pathlib import Path
import threading,queue
from dataclasses import replace
from mark_core import Font,layout,projection_side,gerber_kind,gerber_side,marking_layer,TOP,BOTTOM

class DrawingWorker:
    def __init__(self):
        self.inq=queue.Queue();self.outq=queue.Queue()
        threading.Thread(target=self.run,daemon=True).start()
    def run(self):
        import pythoncom
        pythoncom.CoInitialize()
        session=None
        try:
            while True:
                job,args=self.inq.get()
                try:
                    if job=="views":
                        from mark_kompas import DrawingSession
                        session=DrawingSession();out=session.list_views()
                    elif job=="preview":
                        if session is None:raise RuntimeError("Сначала считайте виды")
                        out=session.preview(*args)
                    elif job=="apply":
                        if session is None:raise RuntimeError("Сначала выполните предпросмотр")
                        out=session.apply(*args)
                    else:return
                    self.outq.put((job,out,None))
                except Exception as e:self.outq.put((job,None,str(e)))
        finally:pythoncom.CoUninitialize()

class DrawingPanel:
    def __init__(self,root,parent,theme,allowed):
        self.root=root;self.parent=parent;self.theme=theme;self.allowed=allowed
        self.worker=DrawingWorker();self.views=[];self.rows=();self.number=None;self.busy=False;self.valid=False;self.paths={}
        box=ttk.Frame(parent,style="Panel.TFrame",padding=12);box.pack(fill="x",padx=10,pady=(10,5))
        self.views_btn=ttk.Button(box,text="Считать виды чертежа",command=self.load_views)
        self.views_btn.grid(row=0,column=0,padx=(0,10),sticky="w")
        self.view=tk.StringVar(value="");self.viewbox=ttk.Combobox(box,textvariable=self.view,state="readonly",width=48)
        self.viewbox.grid(row=0,column=1,columnspan=4,sticky="ew")
        self.viewbox.bind("<<ComboboxSelected>>",lambda e:self.invalidate())
        self.side=tk.StringVar(value="Верхняя")
        ttk.Label(box,text="Сторона маркировки").grid(row=1,column=0,sticky="w",pady=(10,5))
        self.sidebox=ttk.Combobox(box,textvariable=self.side,values=("Верхняя","Нижняя"),state="readonly",width=16)
        self.sidebox.grid(row=1,column=1,sticky="w",padx=(0,10));self.sidebox.bind("<<ComboboxSelected>>",lambda e:self.update_ref())
        self.ref=tk.StringVar(value="Шелкография не выбрана")
        ttk.Button(box,text="Выбрать GTO/GBO (справочно)",command=self.pick_gerber).grid(row=1,column=2,sticky="w",padx=5)
        ttk.Label(box,textvariable=self.ref,style="Muted.TLabel").grid(row=1,column=3,columnspan=2,sticky="w")
        ttk.Label(box,text="Метки берутся из примечаний модели, а координаты — из видимых проекций выбранного вида. Gerber не распознаётся.",style="Muted.TLabel",wraplength=1250).grid(row=2,column=0,columnspan=5,sticky="w",pady=(2,0))
        box.columnconfigure(1,weight=1)
        controls=ttk.Frame(parent,style="Panel.TFrame",padding=12);controls.pack(fill="x",padx=10,pady=5)
        fields=[("Шрифт","name","GOST type A",("GOST type A","GOST Type AU","GOST type B","GOST Type BU")),
                ("Высота, мм","height","3.5",("2.5","3.5","5","7","10","14")),
                ("Ширина","width","1.0",("0.7","0.8","1.0","1.2")),
                ("Угол, °","angle","0",("0","90","180","270")),
                ("Отступ, мм","offset","1.0",("0","0.5","1.0","2.0","3.0")),
                ("Расположение","position","Сверху справа",("Сверху справа","Над компонентом","В центре"))]
        self.vars={}
        for j,(label,key,default,options) in enumerate(fields):
            v=tk.StringVar(value=default);self.vars[key]=v
            ttk.Label(controls,text=label).grid(row=0,column=j,sticky="w",padx=4)
            b=ttk.Combobox(controls,textvariable=v,values=options,width=18 if key in ("name","position") else 9,state="readonly" if key=="position" else "normal")
            b.grid(row=1,column=j,sticky="ew",padx=4,pady=(2,0))
            controls.columnconfigure(j,weight=1)
            b.bind("<<ComboboxSelected>>",lambda e:self.refresh_layout());b.bind("<Return>",lambda e:self.refresh_layout())
        self.italic=tk.BooleanVar(value=False);self.bold=tk.BooleanVar(value=False)
        ttk.Checkbutton(controls,text="Наклонный",variable=self.italic,command=self.refresh_layout).grid(row=2,column=0,sticky="w",padx=4,pady=(7,0))
        ttk.Checkbutton(controls,text="Жирный",variable=self.bold,command=self.refresh_layout).grid(row=2,column=1,sticky="w",padx=4,pady=(7,0))
        commands=ttk.Frame(parent,style="Panel.TFrame",padding=10);commands.pack(fill="x",padx=10,pady=5)
        self.preview_btn=ttk.Button(commands,text="Предпросмотр маркировки",command=self.preview);self.preview_btn.pack(side="left",padx=(0,8))
        self.apply_btn=ttk.Button(commands,text="Нанести / обновить маркировку",style="Primary.TButton",command=lambda:self.apply(False),state="disabled");self.apply_btn.pack(side="left",padx=(0,8))
        self.font_btn=ttk.Button(commands,text="Обновить шрифт",command=lambda:self.apply(True),state="disabled");self.font_btn.pack(side="left",padx=(0,8))
        ttk.Button(commands,text="Сбросить расположение",command=self.reset_layout).pack(side="left")
        self.status=tk.StringVar(value="Откройте сборку и связанный чертёж. Сделайте чертёж активным, затем считайте виды.")
        ttk.Label(parent,textvariable=self.status,style="Section.TLabel",wraplength=1250,padding=8).pack(fill="x",padx=10)
        ttk.Label(parent,text="Двойной щелчок по строке: изменить X/Y на листе. После нанесения текст можно перемещать в КОМПАС.",style="Muted.TLabel",padding=(8,3)).pack(fill="x",padx=10)
        area=ttk.Panedwindow(parent,orient="horizontal");area.pack(fill="both",expand=True,padx=10,pady=(5,10))
        table=ttk.Frame(area);canvasbox=ttk.Frame(area);area.add(table,weight=3);area.add(canvasbox,weight=2)
        style=ttk.Style(root)
        style.configure("Mark.Treeview",background="#ffffff",fieldbackground="#ffffff",foreground="#16273A",rowheight=28,borderwidth=1)
        style.configure("Mark.Treeview.Heading",background="#DDE6F0",foreground="#193A59",relief="flat")
        style.map("Mark.Treeview",background=[("selected","#C9DDF5")],foreground=[("selected","#102A43")])
        self.tree=ttk.Treeview(table,columns=("tag","name","x","y","status"),show="headings",style="Mark.Treeview")
        for f,h,w in zip(("tag","name","x","y","status"),("Поз. обозначение","Наименование","X, мм","Y, мм","Статус"),(115,205,75,75,170)):
            self.tree.heading(f,text=h);self.tree.column(f,width=w,minwidth=55)
        self.tree.tag_configure("warn",foreground="#926216")
        sy=ttk.Scrollbar(table,command=self.tree.yview,orient="vertical");self.tree.configure(yscrollcommand=sy.set)
        self.tree.pack(side="left",fill="both",expand=True);sy.pack(side="right",fill="y")
        self.tree.bind("<Double-1>",self.edit_position)
        ttk.Label(canvasbox,text="Предпросмотр границ проекций",style="Section.TLabel").pack(anchor="w",padx=6,pady=4)
        self.canvas=tk.Canvas(canvasbox,bg="#FFFFFF",highlightthickness=1,highlightbackground="#DDE6F0",width=400,height=300)
        self.canvas.pack(fill="both",expand=True,padx=5,pady=(0,5));self.canvas.bind("<Configure>",lambda e:self.draw_preview())
        self.update_ref()
        self.root.after(100,self.poll)
    def font(self):
        v={k:x.get().strip() for k,x in self.vars.items()}
        return Font(v["name"],float(v["height"].replace(",", ".")),float(v["width"].replace(",",".")),self.italic.get(),self.bold.get(),float(v["angle"].replace(",",".")),float(v["offset"].replace(",",".")),v["position"])
    def load_views(self):
        if self.busy:return
        self.valid=False;self.rows=();self.render();self.set_busy(True);self.status.set("Чтение ассоциативных видов...")
        self.worker.inq.put(("views",()))
    def choose_side_from_view(self):
        i=self.viewbox.current()
        if 0<=i<len(self.views):
            number,name,proj,scale=self.views[i]
            side=projection_side(proj,name)
            if side:self.side.set(side)
        self.update_ref()
    def invalidate(self):
        self.choose_side_from_view()
        self.valid=False;self.rows=();self.render();self.status.set("Выбран другой вид. Выполните предпросмотр.");self.set_busy(False)
    def pick_gerber(self):
        kind=gerber_kind(self.side.get())
        other="GBO" if kind=="GTO" else "GTO"
        filters=[("Gerber "+k,("*.%s"%k.lower(),"*.%s"%k)) for k in (kind,other)]
        filters.append(("Gerber GTO/GBO",("*.gto","*.GTO","*.gbo","*.GBO")))
        path=filedialog.askopenfilename(title="Шелкография "+kind,filetypes=filters)
        if not path:return
        try:side=gerber_side(path)
        except ValueError:
            messagebox.showwarning("PCB Manager","Выберите .GTO или .GBO.",parent=self.root);return
        if side!=self.side.get():
            if not messagebox.askyesno("PCB Manager",f"Выбран файл {gerber_kind(side)}, а текущая сторона {kind}. Переключить сторону?",parent=self.root):return
            self.side.set(side)
        self.paths[side]=Path(path);self.update_ref()
    def update_ref(self):
        p=self.paths.get(self.side.get());kind=gerber_kind(self.side.get())
        self.ref.set(f"{p.name if p else 'Файл не выбран'}  |  Слой: {marking_layer(kind)}")
    def set_busy(self,val):
        self.busy=val;self.views_btn.configure(state="disabled" if val else "normal")
        self.preview_btn.configure(state="disabled" if val else "normal")
        self.viewbox.configure(state="disabled" if val else "readonly")
        for button in (self.apply_btn,self.font_btn):button.configure(state="normal" if self.valid and not val else "disabled")
    def preview(self):
        if self.busy:return
        try:
            i=self.viewbox.current()
            if i<0 or i>=len(self.views):raise ValueError("Выберите ассоциативный вид")
            self.number=self.views[i][0];f=self.font()
            self.valid=False;self.set_busy(True);self.status.set("Поиск позиционных обозначений и видимых проекций...")
            self.worker.inq.put(("preview",(self.number,f,tuple(self.allowed()))))
        except Exception as e:messagebox.showerror("PCB Manager",str(e),parent=self.root)
    def refresh_layout(self):
        if self.busy or not self.rows:return
        try:self.rows=tuple(layout(r,self.font()) for r in self.rows);self.render()
        except (ValueError,TypeError):pass
    def reset_layout(self):
        self.rows=tuple(replace(r,manual=False) for r in self.rows);self.refresh_layout()
    def apply(self,font_only):
        if self.busy or not self.valid:return
        try:
            f=self.font()
            if not font_only:self.refresh_layout()
            n=sum(r.status=="Готов" for r in self.rows)
            if not n:raise ValueError("Нет позиций для маркировки")
            action="Обновить только шрифт" if font_only else "Нанести либо обновить маркировку"
            if not messagebox.askyesno("PCB Manager",f"{action} на выбранном виде ({n} поз.)?\nФайл чертежа автоматически не сохраняется.",parent=self.root):return
            self.set_busy(True);self.status.set("Запись текстовых обозначений...")
            self.worker.inq.put(("apply",(self.number,self.rows,f,font_only,gerber_kind(self.side.get()))))
        except Exception as e:messagebox.showerror("PCB Manager",str(e),parent=self.root)
    def poll(self):
        try:
            while True:
                job,out,error=self.worker.outq.get_nowait()
                self.set_busy(False)
                if error:
                    self.status.set(error);messagebox.showerror("PCB Manager",error,parent=self.root)
                elif job=="views":
                    self.views=out;self.viewbox["values"]=[f"{v}: {name} ({proj}, {scale:g}:1)" for v,name,proj,scale in out]
                    if out:self.viewbox.current(0);self.choose_side_from_view()
                    self.status.set(f"Найдено ассоциативных видов: {len(out)}. Выберите вид, нажмите «Предпросмотр маркировки».")
                elif job=="preview":
                    self.rows=out;self.valid=True;self.set_busy(False);self.render()
                    self.status.set(f"Позиций: {len(out)}, к маркировке: {sum(r.status=='Готов' for r in out)}. Проверьте координаты.")
                else:
                    n=sum(v in ("Создана","Обновлена") for _,v in out)
                    self.status.set(f"Записано: {n}; остальные: {len(out)-n}. Сохраните чертёж в КОМПАС.")
                    issues=[a+": "+b for a,b in out if b not in ("Создана","Обновлена")]
                    if issues:messagebox.showwarning("PCB Manager","\n".join(issues[:15]),parent=self.root)
        except queue.Empty:pass
        self.root.after(100,self.poll)
    def render(self):
        self.tree.delete(*self.tree.get_children())
        for i,r in enumerate(self.rows):
            self.tree.insert("","end",iid=str(i),values=(r.tag,r.name,f"{r.x:.2f}" if r.x is not None else "",f"{r.y:.2f}" if r.y is not None else "",r.status),tags=("warn",) if r.status!="Готов" else ())
        self.draw_preview()
    def edit_position(self,event):
        if not self.valid or self.busy:return
        item=self.tree.identify_row(event.y)
        if not item:return
        i=int(item);r=self.rows[i]
        if r.status!="Готов":return
        x=simpledialog.askfloat("Координата X",f"{r.tag} — X на листе, мм",initialvalue=r.x,parent=self.root)
        if x is None:return
        y=simpledialog.askfloat("Координата Y",f"{r.tag} — Y на листе, мм",initialvalue=r.y,parent=self.root)
        if y is None:return
        rows=list(self.rows);rows[i]=replace(r,x=x,y=y,manual=True);self.rows=tuple(rows);self.render()
    def draw_preview(self):
        c=self.canvas;c.delete("all")
        ms=[r for r in self.rows if r.bounds is not None and r.x is not None]
        if not ms:return
        xmin=min(min(r.bounds[0],r.x) for r in ms);xmax=max(max(r.bounds[2],r.x) for r in ms)
        ymin=min(min(r.bounds[1],r.y) for r in ms);ymax=max(max(r.bounds[3],r.y) for r in ms)
        w,h=max(40,c.winfo_width()),max(40,c.winfo_height())
        scale=min(max(1,w-36)/max(1,xmax-xmin),max(1,h-36)/max(1,ymax-ymin))
        def xy(x,y):return 18+(x-xmin)*scale,h-18-(y-ymin)*scale
        for r in ms:
            x1,y1,x2,y2=r.bounds;a,b=xy(x1,y2);x,y=xy(x2,y1)
            c.create_rectangle(a,b,x,y,outline="#9CAFC0",fill="#EBF1F5")
        for r in ms:
            x,y=xy(r.x,r.y);c.create_text(x,y,text=r.tag,fill="#173E59",anchor="sw",font=("Arial",9,"bold"))
