"""Pantalla de acceso de NEXO-COST con campos Tk nativos."""
import tkinter as tk
from PIL import Image, ImageDraw, ImageTk

from ..constants import RESOURCE_DIR
from ..nexobot.sectors import suggestions
from .nexobot_chat import AVATARS, NAVY, MUTED


LOGOS = RESOURCE_DIR / 'parte_visual' / 'LOGOS'
SURFACE = '#F7FAFD'
RIM = '#CFDAE6'
DARK_TEAL = '#007B81'
BRIGHT = '#1DE0D7'
UI = 'Segoe UI'


def rounded(canvas, x0, y0, x1, y1, radius, **style):
    points = (
        x0, y0+radius, x0, y0, x0+radius, y0, x1-radius, y0, x1, y0,
        x1, y0+radius, x1, y1-radius, x1, y1, x1-radius, y1,
        x0+radius, y1, x0, y1, x0, y1-radius,
    )
    return canvas.create_polygon(points, smooth=True, splinesteps=20, **style)


def image(path):
    try:
        with Image.open(path) as file:
            result = file.convert('RGBA')
        bounds = result.getbbox()
        return result.crop(bounds) if bounds else result
    except OSError:
        return None


class Brand(tk.Canvas):
    def __init__(self,parent):
        super().__init__(parent,bg=NAVY,highlightthickness=0)
        self.owl=image(AVATARS/'Nexi_10_Bienvenida.png')
        self.mark=image(LOGOS/'NEXOCOST_Isotipo_negativo_blanco.png')
        self.photo=[]
        self.repaint=None
        self.bind('<Configure>',self.schedule)

    def schedule(self,_event):
        if self.repaint is None:
            self.repaint=self.after_idle(self.draw)

    def draw(self):
        self.repaint=None
        w,h=self.winfo_width(),self.winfo_height()
        if min(w,h)<80:
            return
        self.delete('all')
        self.photo=[]
        swatch=Image.new('RGB',(50,50))
        swatch.putdata([
            (3, int(34+55*((x+y)/98)**1.6), int(69+34*(x/49)+12*(y/49)))
            for y in range(50) for x in range(50)
        ])
        self.paint_image(swatch.resize((w,h),Image.Resampling.BILINEAR),0,0)
        self.create_polygon(0,h*.78,w*.27,h*.89,w*.52,h*.98,w*.8,h*.82,w,h*.86,w,h,0,h,
                            fill='#008591',smooth=True,splinesteps=30)
        self.create_polygon(0,h*.92,w*.25,h*.99,w*.57,h*.99,w*.82,h*.88,w,h*.91,w,h,0,h,
                            fill='#00ADB2',smooth=True,splinesteps=30)
        self.create_arc(w*.08,h*.49,w*.23,h*.64,start=5,extent=290,style='arc',outline='#00BFC5',width=10)
        xy=[(w*.48,h*.70),(w*.61,h*.56),(w*.71,h*.59),(w*.82,h*.43),(w*.94,h*.38)]
        for idx,(x,y) in enumerate(xy[1:]):
            rounded(self,x-16,y+26,x+14,h*.77,5,fill=('#087F93' if idx%2 else '#076880'))
        self.create_line([point for pair in xy for point in pair],fill=BRIGHT,width=3)
        for x,y in xy:
            self.create_oval(x-4,y-4,x+4,y+4,fill='#D5FFFD',outline=BRIGHT,width=2)
        if self.owl:
            mascot=self.owl.copy()
            mascot.thumbnail((int(w*.83),int(h*.56)),Image.Resampling.LANCZOS)
            self.paint_image(mascot,w*.46,h*.95,'s')
        left=w*.084
        top=h*.088
        size=int(min(w*.11,55))
        if self.mark:
            mark=self.mark.copy()
            mark.thumbnail((size,size),Image.Resampling.LANCZOS)
            self.paint_image(mark,left,top)
        self.create_text(left+size+10,top,anchor='nw',text='NEXO-COST',
                         fill='white',font=(UI,max(25,min(49,int(w*.075))),'bold'))
        self.create_text(left,top+size+12,anchor='nw',text='Sistema ABC de Costeo',
                         fill='#E8F8FF',font=(UI,max(14,min(24,int(w*.044)))))
        self.create_line(left,top+size+53,left+w*.13,top+size+53,fill=BRIGHT,width=4,capstyle=tk.ROUND)
        self.create_text(left,top+size+68,anchor='nw',width=int(w*.78),
                         text='Analiza, asigna y gestiona los costos de tu empresa con la metodología ABC.',
                         fill='#E8F4FF',font=(UI,max(11,min(17,int(w*.028)))))

    def paint_image(self,asset,x,y,anchor='nw'):
        photo=ImageTk.PhotoImage(asset,master=self)
        self.photo.append(photo)
        self.create_image(x,y,image=photo,anchor=anchor)

    def destroy(self):
        if self.repaint is not None:
            self.after_cancel(self.repaint)
        super().destroy()


class Field(tk.Canvas):
    def __init__(self,parent,icon,secret=False,action=None):
        super().__init__(parent,height=39,bg=SURFACE,highlightthickness=0)
        self.secret=secret
        self.action=action
        self.symbol=icon
        self.entry=tk.Entry(self,relief='flat',borderwidth=0,highlightthickness=0,
                            bg='white',fg=NAVY,insertbackground=NAVY,font=(UI,11),show='•' if secret else '')
        self.slot=self.create_window(42,19,window=self.entry,anchor='w',height=28)
        self.toggle=None
        if secret or action:
            self.toggle=tk.Button(self,text='' if secret else '⌄',font=(UI,13),fg=MUTED,bg='white',
                                  activebackground='#EAF8F5',activeforeground=NAVY,relief='flat',bd=0,
                                  highlightthickness=0,takefocus=True,command=self.activate)
            if secret:
                self.eye_icon(False)
            self.control=self.create_window(0,19,window=self.toggle,anchor='e',width=35,height=29)
        self.bind('<Configure>',self.paint)
        self.entry.bind('<FocusIn>',self.paint)
        self.entry.bind('<FocusOut>',self.paint)
        self.bind('<Button-1>',lambda _event:self.entry.focus_set())

    def activate(self):
        if not self.secret:
            self.action()
            return
        showing=not self.entry.cget('show')
        self.entry.configure(show='•' if showing else '')
        self.eye_icon(not showing)
        self.entry.focus_set()

    def eye_icon(self,visible):
        image=Image.new('RGBA',(66,54))
        draw=ImageDraw.Draw(image)
        draw.arc((7,-6,59,37),13,167,fill=MUTED,width=5)
        draw.arc((7,17,59,60),193,347,fill=MUTED,width=5)
        draw.ellipse((24,18,42,36),outline=MUTED,width=4)
        if visible:
            draw.line((11,47,54,7),fill='white',width=11)
            draw.line((11,47,54,7),fill=MUTED,width=5)
        self.eye_photo=ImageTk.PhotoImage(image.resize((22,18),Image.Resampling.LANCZOS),master=self)
        self.toggle.configure(image=self.eye_photo)

    def paint(self,_event):
        w=self.winfo_width()
        self.delete('fascia')
        self.tag_lower(rounded(self,2,2,w-2,37,12,fill='white',outline=DARK_TEAL if self.entry==self.focus_get() else RIM,
                               width=1.5,tags='fascia'))
        if self.symbol=='user':
            self.create_oval(20,10,26,16,outline=MUTED,width=1.5,tags='fascia')
            self.create_arc(15,18,31,29,start=0,extent=180,style='arc',outline=MUTED,width=1.5,tags='fascia')
        elif self.symbol=='lock':
            self.create_arc(19,10,27,19,start=0,extent=180,style='arc',outline=MUTED,width=1.5,tags='fascia')
            rounded(self,17,15,29,27,2,outline=MUTED,width=1.5,tags='fascia')
            self.create_oval(22,19,24,21,fill=MUTED,outline=MUTED,tags='fascia')
        elif self.symbol=='building':
            self.create_rectangle(17,10,26,27,outline=MUTED,width=1.5,tags='fascia')
            self.create_rectangle(26,17,30,27,outline=MUTED,width=1.5,tags='fascia')
            for y in (14,18,22):
                self.create_line(20,y,23,y,fill=MUTED,width=1.5,tags='fascia')
        else:
            for y in (14,19,24):
                self.create_line(15,y,23,y-4,31,y,23,y+4,15,y,fill=MUTED,width=1.5,tags='fascia')
        self.itemconfigure(self.slot,width=max(20,w-(90 if self.toggle else 55)))
        if self.toggle:
            self.coords(self.control,w-9,19)


class SectorField(Field):
    def __init__(self,parent):
        super().__init__(parent,'sector',action=self.toggle_list)
        self.popup=None
        self.entry.bind('<KeyRelease>',self.typed)
        self.entry.bind('<Down>',lambda _e:self.navigate(1))
        self.entry.bind('<Up>',lambda _e:self.navigate(-1))
        self.entry.bind('<Escape>',lambda _e:self.close_popup())
        self.entry.bind('<Return>',self.enter)
        self.entry.bind('<Tab>',self.tab)
        self.entry.bind('<FocusOut>',self.focus_out,add='+')

    def typed(self,event):
        if event.keysym not in ('Up','Down','Return','Escape','Tab','ISO_Left_Tab','Shift_L','Shift_R',
                                'Control_L','Control_R','Alt_L','Alt_R'):
            matches=suggestions(self.entry.get())
            self.show(matches) if self.entry.get().strip() and matches else self.close_popup()

    def focus_out(self,_event):
        if self.popup and self.focus_get() not in (self.list,self.toggle):
            self.close_popup()

    def toggle_list(self):
        if self.popup:
            self.close_popup()
        else:
            self.entry.focus_set()
            self.show(suggestions())

    def show(self,items):
        if not self.popup:
            self.popup=tk.Toplevel(self)
            self.popup.overrideredirect(True)
            self.popup.transient(self.winfo_toplevel())
            box=tk.Frame(self.popup,bg=RIM,padx=1,pady=1)
            box.pack(fill='both',expand=True)
            self.list=tk.Listbox(box,exportselection=False,font=(UI,10),fg=NAVY,
                                 selectbackground=DARK_TEAL,selectforeground='white',bd=0,highlightthickness=0)
            self.list.pack(side='left',fill='both',expand=True)
            bar=tk.Scrollbar(box,command=self.list.yview)
            bar.pack(side='right',fill='y')
            self.list.configure(yscrollcommand=bar.set)
            self.list.bind('<ButtonRelease-1>',self.choose_mouse)
            self.list.bind('<Return>',self.enter)
            self.list.bind('<Escape>',lambda _e:self.close_popup())
        self.list.delete(0,'end')
        self.list.insert('end',*items)
        h=min(8,len(items))*22+5
        x,y=self.winfo_rootx(),self.winfo_rooty()
        origin=y+self.winfo_height() if y+self.winfo_height()+h<self.winfo_screenheight()-40 else y-h
        self.popup.geometry(f'{self.winfo_width()}x{h}+{x}+{origin}')
        self.popup.lift()

    def navigate(self,direction):
        if not self.popup:
            self.show(suggestions(self.entry.get()) or suggestions())
        current=self.list.curselection()
        first=0 if direction>0 else self.list.size()-1
        row=max(0,min(self.list.size()-1,current[0]+direction)) if current else first
        self.list.selection_clear(0,'end')
        self.list.selection_set(row)
        self.list.see(row)
        return 'break'

    def choose_mouse(self,event):
        self.select(self.list.nearest(event.y))

    def select(self,row):
        choice=self.list.get(row)
        self.entry.delete(0,'end')
        self.entry.insert(0,choice)
        self.close_popup()
        self.entry.focus_set()
        return 'break'

    def enter(self,_event):
        if self.popup:
            current=self.list.curselection()
            if current:
                return self.select(current[0])
            self.close_popup()
            return 'break'
        return None

    def tab(self,_event):
        if self.popup:
            current=self.list.curselection()
            if current:
                self.select(current[0])
            else:
                self.close_popup()

    def close_popup(self):
        if self.popup:
            popup,self.popup=self.popup,None
            popup.destroy()


class Action(tk.Canvas):
    def __init__(self,parent,text,command,primary=False):
        super().__init__(parent,height=43,bg=SURFACE,highlightthickness=0,takefocus=True,cursor='hand2')
        self.text,self.primary,self.command=text,primary,command
        for event in ('<Configure>','<FocusIn>','<FocusOut>','<Enter>','<Leave>'):
            self.bind(event,self.paint)
        self.bind('<Button-1>',self.invoke)
        self.bind('<space>',self.invoke)
        self.bind('<Return>',self.invoke)

    def invoke(self,_event):
        self.command()
        return 'break'

    def paint(self,event):
        w,h=self.winfo_width(),self.winfo_height()
        focused=self==self.focus_get()
        hover=event.type==tk.EventType.Enter
        fill=('#00656D' if hover or focused else DARK_TEAL) if self.primary else ('#E5F8F7' if hover or focused else SURFACE)
        self.delete('all')
        rounded(self,2,2,w-2,h-2,12,fill=fill,outline=DARK_TEAL,width=2.5 if focused else 1.5)
        self.create_text(w/2,h/2,text=self.text,fill='white' if self.primary else DARK_TEAL,font=(UI,12,'bold'))


def build_login(parent, authenticate):
    screen=tk.Frame(parent,bg='#DFEDF7')
    screen.pack(fill='both',expand=True)
    bar=tk.Frame(screen,bg='#06233F',height=43)
    bar.pack(fill='x')
    tk.Label(bar,text='NEXO-COST   |   Sistema ABC de Costeo',fg='white',bg='#06233F',
             font=(UI,11,'bold')).pack(side='left',padx=22,pady=11)
    body=tk.Frame(screen,bg='#DFEDF7')
    body.pack(fill='both',expand=True)
    body.rowconfigure(0,weight=1)
    body.columnconfigure(0,weight=10,uniform='login')
    body.columnconfigure(1,weight=10,uniform='login')
    Brand(body).grid(row=0,column=0,sticky='nsew')
    right=tk.Frame(body,bg='#DFEDF7',padx=26,pady=20)
    right.grid(row=0,column=1,sticky='nsew')
    card_bg=tk.Canvas(right,bg='#DFEDF7',highlightthickness=0)
    card_bg.pack(side='left',fill='both',expand=True)
    scrollbar=tk.Scrollbar(right,command=card_bg.yview)
    card_bg.configure(yscrollcommand=scrollbar.set)
    card=tk.Frame(card_bg,bg=SURFACE)
    card_id=card_bg.create_window(0,0,window=card,anchor='n')
    def layout(_event):
        w,h=card_bg.winfo_width(),card_bg.winfo_height()
        if min(w,h)<80:
            return
        required=card.winfo_reqheight()+30
        if required>h and not scrollbar.winfo_manager():
            scrollbar.pack(side='right',fill='y')
        elif required<=h and scrollbar.winfo_manager():
            scrollbar.pack_forget()
            card_bg.yview_moveto(0)
        height=max(h,required)
        card_bg.delete('rounded')
        card_bg.tag_lower(rounded(card_bg,1,1,w-1,height-1,24,fill=SURFACE,tags='rounded'))
        card_bg.coords(card_id,w/2,max(15,(h-card.winfo_reqheight())/2))
        card_bg.itemconfigure(card_id,width=min(520,w-48))
        card_bg.configure(scrollregion=(0,0,w,height))
    card_bg.bind('<Configure>',layout)
    card.bind('<Configure>',layout)
    card_bg.bind('<MouseWheel>',lambda event:card_bg.yview_scroll(-int(event.delta/120),'units'))
    heading=tk.Frame(card,bg=SURFACE)
    heading.pack(fill='x',pady=(0,12))
    logo=image(LOGOS/'NEXOCOST_Icono_movil.png')
    if logo:
        logo.thumbnail((55,55),Image.Resampling.LANCZOS)
        heading.logo=ImageTk.PhotoImage(logo,master=heading)
        tk.Label(heading,image=heading.logo,bg=SURFACE).pack(side='left',padx=(0,13),anchor='n')
    titles=tk.Frame(heading,bg=SURFACE)
    titles.pack(side='left',fill='x',expand=True)
    tk.Label(titles,text='Bienvenido',bg=SURFACE,fg=NAVY,font=(UI,25,'bold')).pack(anchor='w')
    tk.Label(titles,text='Inicia sesión para gestionar el costeo ABC de tu empresa.',wraplength=285,
             bg=SURFACE,fg=MUTED,font=(UI,10),justify='left').pack(anchor='w',pady=(1,0))
    fields={}
    for title,symbol in (('Usuario','user'),('Contraseña','lock'),('Empresa','building'),('Rubro','sector')):
        tk.Label(card,text=title,bg=SURFACE,fg=NAVY,font=(UI,10,'bold')).pack(anchor='w',pady=(0,2))
        field=SectorField(card) if title=='Rubro' else Field(card,symbol,secret=title=='Contraseña')
        field.pack(fill='x',pady=(0,7))
        fields[title]=field.entry
    tk.Label(card,text='Empresa y rubro se solicitan para el registro.',bg=SURFACE,fg=MUTED,
             font=(UI,9)).pack(anchor='w',pady=(0,10))
    Action(card,'Iniciar sesión',lambda:authenticate(False),primary=True).pack(fill='x',pady=(0,8))
    Action(card,'Registrarse',lambda:authenticate(True)).pack(fill='x')
    for title in ('Usuario','Contraseña'):
        fields[title].bind('<Return>',lambda _e:authenticate(False))
    fields['Usuario'].focus_set()
    return fields
