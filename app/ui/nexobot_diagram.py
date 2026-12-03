"""Vista Tk del grafo ABC, con navegación y relaciones consultables."""
import tkinter as tk
from tkinter import ttk

from ..nexobot.diagram import BACKGROUND, DIRECT, INDIRECT, METHOD, MUTED, NAVY, STYLES, layouts, route


class DiagramView(ttk.Frame):
    def __init__(self,parent,*,expandable=True):
        super().__init__(parent)
        self.model=None
        self.graph=None
        self.popup=None
        self.summary=False
        self.zoom=1.0
        self.selected=None
        self.edge_items=[]
        self.cards={}
        toolbar=ttk.Frame(self)
        toolbar.pack(fill='x',pady=(0,3))
        for label,action in (('−',lambda:self.scale(.8)),('+',lambda:self.scale(1.25)),
                             ('Ajustar',self.fit),('Restablecer',self.reset),('Ver todas',self.clear_selection)):
            ttk.Button(toolbar,text=label,command=action,width=3 if len(label)==1 else None).pack(side='left',padx=(0,3))
        if expandable:
            ttk.Button(toolbar,text='Ampliar',command=self.enlarge).pack(side='left')
        mode=ttk.Frame(self)
        mode.pack(fill='x',pady=(0,3))
        self.mode=ttk.Button(mode,text='Vista resumida',command=self.toggle)
        self.mode.pack(side='left')
        ttk.Label(mode,text='  Verde punteada: directo   ·   Azul: reparto',foreground=MUTED).pack(side='left')
        area=ttk.Frame(self)
        area.pack(fill='both',expand=True)
        self.canvas=tk.Canvas(area,bg=BACKGROUND,highlightthickness=0,height=250)
        self.canvas.grid(row=0,column=0,sticky='nsew')
        sx=ttk.Scrollbar(area,orient='horizontal',command=self.canvas.xview)
        sy=ttk.Scrollbar(area,orient='vertical',command=self.canvas.yview)
        sx.grid(row=1,column=0,sticky='ew')
        sy.grid(row=0,column=1,sticky='ns')
        self.canvas.configure(xscrollcommand=sx.set,yscrollcommand=sy.set)
        area.rowconfigure(0,weight=1)
        area.columnconfigure(0,weight=1)
        self.canvas.bind('<Control-MouseWheel>',lambda e:self.scale(1.2 if e.delta>0 else 1/1.2))
        self.canvas.bind('<MouseWheel>',lambda e:self.scroll(e,'y'))
        self.canvas.bind('<Shift-MouseWheel>',lambda e:self.scroll(e,'x'))
        self.canvas.bind('<ButtonPress-2>',lambda e:self.canvas.scan_mark(e.x,e.y))
        self.canvas.bind('<B2-Motion>',lambda e:self.canvas.scan_dragto(e.x,e.y,gain=1))
        self.canvas.bind('<Escape>',lambda _e:self.clear_selection())
        bottom=ttk.Frame(self)
        bottom.pack(fill='x',pady=(4,0))
        self.info=ttk.Label(bottom,text='Seleccione un nodo para explorar sus relaciones.',wraplength=420)
        self.info.pack(side='left',fill='x',expand=True)
        self.relations=ttk.Button(bottom,text='Relaciones',command=self.show_relations,state='disabled')
        self.relations.pack(side='right')

    def scroll(self,event,axis):
        move=self.canvas.xview_scroll if axis=='x' else self.canvas.yview_scroll
        move(-int(event.delta/120),'units')
        return 'break'

    def set_model(self,model):
        if self.popup is not None:
            if self.popup.winfo_exists():
                self.popup.destroy()
            self.popup=None
        self.model=model
        self.graph=layouts(model) if model else None
        self.reset()

    def reset(self):
        self.zoom=1
        self.selected=None
        self.summary=bool(self.graph and len(self.graph['cards'])>25)
        self.render()
        self.canvas.xview_moveto(0)
        self.canvas.yview_moveto(0)

    def toggle(self):
        if self.graph:
            self.summary=not self.summary
            self.zoom=1
            self.selected=None
            self.render()
            self.canvas.xview_moveto(0)
            self.canvas.yview_moveto(0)

    def scale(self,factor):
        if not self.graph:
            return 'break'
        canvas=self.canvas
        x,y=canvas.winfo_width()/2,canvas.winfo_height()/2
        focus=(canvas.canvasx(x)/self.zoom,canvas.canvasy(y)/self.zoom)
        self.zoom=max(.01,min(2.3,self.zoom*factor))
        self.render()
        canvas.xview_moveto(max(0,(focus[0]*self.zoom-x)/(self.graph['width']*self.zoom)))
        canvas.yview_moveto(max(0,(focus[1]*self.zoom-y)/(self.height()*self.zoom)))
        return 'break'

    def height(self):
        return 250 if self.summary else self.graph['height']

    def fit(self):
        if self.graph:
            self.zoom=max(.01,min(1.1,(self.canvas.winfo_width()-4)/self.graph['width'],
                                 (self.canvas.winfo_height()-4)/self.height()))
            self.render()
            self.canvas.xview_moveto(0)
            self.canvas.yview_moveto(0)

    def text(self,x,y,value,**kwargs):
        size=kwargs.pop('size',11)
        strong=kwargs.pop('strong',False)
        return self.canvas.create_text(x*self.zoom,y*self.zoom,text=value,anchor='nw',
            font=('Segoe UI',max(4,round(size*self.zoom)),'bold' if strong else 'normal'),**kwargs)

    def render(self):
        canvas=self.canvas
        canvas.delete('all')
        self.edge_items.clear()
        self.cards.clear()
        self.mode.configure(text='Vista detallada' if self.summary else 'Vista resumida')
        if not self.graph:
            self.clear_selection()
            return
        visible=self.graph['groups'] if self.summary else self.graph['cards']
        edges=self.graph['bundles'] if self.summary else self.graph['edges']
        canvas.configure(scrollregion=(0,0,self.graph['width']*self.zoom,self.height()*self.zoom))
        self.text(32,16,self.model['name'],fill=NAVY,size=14,strong=True)
        for kind,(x,count) in self.graph['headers'].items():
            title,_,ink=STYLES[kind]
            self.text(x,54,f'{kind} · {title} ({count})',fill=ink,strong=True)
        for index,(a,b,*_) in enumerate(edges):
            first,last=visible[a],visible[b]
            points=route(first,last,index)
            direct=first.kind=='EC' and last.kind=='OC'
            tag=canvas.create_line(*(coordinate*self.zoom for xy in points for coordinate in xy),
                smooth=True,splinesteps=20,arrow='last',arrowshape=(max(4,7*self.zoom),max(5,9*self.zoom),max(2,3*self.zoom)))
            self.edge_items.append((tag,a,b,direct))
            if self.summary:
                point=points[len(points)//2]
                self.text(point[0]-26,point[1]-18,str(edges[(a,b)]),fill=DIRECT if direct else INDIRECT,strong=True)
        for card in visible.values():
            x,y,w,h=card.x,card.y,card.width,card.height
            r=9
            _,fill,ink=STYLES[card.kind]
            points=(x,y+r,x,y,x+r,y,x+w-r,y,x+w,y,x+w,y+r,x+w,y+h-r,x+w,y+h,
                    x+w-r,y+h,x+r,y+h,x,y+h,x,y+h-r)
            tag='node_'+str(len(self.cards))
            shape=canvas.create_polygon(*(value*self.zoom for value in points),
                smooth=True,splinesteps=16,fill=fill,outline=ink,width=max(.6,self.zoom),tags=(tag,'nodes'))
            if self.summary or self.zoom>=.36:
                self.text(x+12,y+12,card.text,fill=NAVY,tags=(tag,'nodes'))
            self.cards[card.ident]=(shape,ink)
            canvas.tag_bind(tag,'<Button-1>',lambda _e,key=card.ident:self.select(key))
        self.highlight()

    def select(self,ident):
        self.selected=ident
        self.canvas.focus_set()
        self.highlight()

    def clear_selection(self):
        self.selected=None
        self.highlight()

    def highlight(self):
        selected=self.selected
        for item,a,b,direct in self.edge_items:
            active=selected is not None and selected in (a,b)
            color=(DIRECT if direct else INDIRECT) if active else (
                '#DCE5E8' if selected else '#75A89F' if direct else '#9BAFC9')
            self.canvas.itemconfigure(item,fill=color,width=max(.55,(2.2 if active else 1)*self.zoom),
                                      dash=(4,2) if direct else ())
            if active:
                self.canvas.tag_raise(item)
        self.canvas.tag_raise('nodes')
        for key,(shape,ink) in self.cards.items():
            self.canvas.itemconfigure(shape,width=max(.7,(2.7 if selected==key else 1)*self.zoom),outline=ink)
        matches=sum(selected in (a,b) for _,a,b,_ in self.edge_items)
        name=(STYLES[selected][0] if selected in STYLES and self.summary else
              self.graph['cards'][selected].text.replace('\n',' ') if selected and self.graph else '')
        self.info.configure(text=f'{name} · {matches} relaciones visibles' if selected else 'Seleccione un nodo para explorar sus relaciones.')
        self.relations.configure(state='normal' if selected else 'disabled')

    def show_relations(self):
        if not self.selected:
            return
        window=tk.Toplevel(self.winfo_toplevel())
        window.title('Relaciones del modelo ABC')
        window.geometry('720x450')
        text=tk.Text(window,wrap='word',padx=12,pady=10,font=('Segoe UI',10))
        text.pack(fill='both',expand=True)
        key=self.selected
        cards=self.graph['cards']
        for a,b,method,unit in self.graph['edges']:
            first,last=cards[a],cards[b]
            if key in ((first.kind,last.kind) if self.summary else (a,b)):
                text.insert('end',f'{first.text.replace(chr(10)," ")} → {last.text.replace(chr(10)," ")} · {METHOD[method]}'
                            + (f' ({unit})' if unit else '')+'\n')
        text.configure(state='disabled')

    def enlarge(self):
        if not self.model:
            return
        if self.popup is not None and self.popup.winfo_exists():
            self.popup.lift()
            return
        self.popup=tk.Toplevel(self.winfo_toplevel())
        self.popup.title('Diagrama ABC · '+self.model['name'])
        self.popup.geometry('1140x750')
        view=DiagramView(self.popup,expandable=False)
        view.pack(fill='both',expand=True,padx=12,pady=12)
        view.set_model(self.model)
        view.after_idle(view.fit)
