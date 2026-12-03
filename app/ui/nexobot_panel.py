"""Chat contextual disponible desde cualquier módulo del motor compatible."""
import queue
import threading
import json
from pathlib import Path
import tkinter as tk
from tkinter import ttk
from ..nexobot.accounts import local_root
from ..nexobot.client import Client
from .nexobot_chat import ChatView, timestamp


def active_context(app):
    """Solo el análisis activo, sin claves de meses en forma de tuplas ni otros proyectos."""
    from ..costing_views import estado_publico
    payload=getattr(app,'analisis_payload',None) or {}
    return {'nombre_registrado':getattr(app,'nombre_registrado',''),'periodo':app.analisis,'hoja_costos':payload.get('hoja',[]),
            'estado_resultados':estado_publico(payload.get('estado',[])),
            'actividades':payload.get('costos_actividad',[]),'alertas':payload.get('alertas',[]),
            'ec_ac':payload.get('proceso1',[]),'ac_oc_produccion':payload.get('proceso2_produccion',[]),
            'ac_oc_soporte':payload.get('proceso2_soporte',[]),
            'regla_del_caso':'Modelo compatible: materiales directos al producto; MOD por actividad. El margen bruto del caso incluye todo el costo de fabricación y soporte; no hay resultado operativo sin gastos.'}


def install(app, guide=None, account_root=None):
    root=account_root or local_root()
    window=tk.Toplevel(app);window.withdraw();window.title('NexoBot · Consulta del periodo activo');window.geometry('530x710')
    window.minsize(425,450)
    window.protocol('WM_DELETE_WINDOW',window.withdraw)
    chat=ChatView(window,lambda:send(),(lambda:guide(attach=True)) if guide else None)
    chat.pack(fill='both',expand=True,padx=8,pady=8)
    usage=ttk.Label(window,text=Client(root).usage_text(),wraplength=420);usage.pack(padx=10,pady=6)
    path=Path(app.db_path).parent/'conversacion_nexobot.json'
    pending=queue.Queue();history=json.loads(path.read_text(encoding='utf-8')) if path.exists() else [];busy=[False]
    def append(role,text,save=True,hour=None):
        hour=hour or (timestamp() if save else None)
        if save:
            history.append({'role':role,'text':text,'hora':hour})
            temporary=path.with_suffix('.tmp');temporary.write_text(json.dumps(history,ensure_ascii=False),encoding='utf-8');temporary.replace(path)
        label=(getattr(app,'nombre_registrado','') or 'Tú') if role=='Usuario' else role
        chat.append(role,text,label,hour,announce=save)
    for message in history:append(message['role'],message['text'],False,message.get('hora'))
    def send():
        if busy[0]:return
        question=chat.entry.get().strip()
        if not question:return
        chat.entry.delete(0,'end');append('Usuario',question)
        context=active_context(app);context['historial']=history[-6:]
        from ..nexobot.local_answers import answer
        local=answer(question,{'periodo':(app.analisis or {}).get('titulo','Sin seleccionar'),'moneda':'PEN',
                             'objetos':[{'Objeto':r.get('codigo_producto',r.get('codigo_ot','Objeto')),'Costo total':r['costo_total_ot'],
                                         'Cantidad':r['cantidad_producida'],'Costo unitario':r['costo_unitario_ot']} for r in context['hoja_costos']]})
        busy[0]=True
        chat.working('Consultando el periodo activo' if local else 'Analizando la consulta')
        def worker():
            try:pending.put(local or Client(root).ask(question,context)['respuesta'])
            except Exception as exc:pending.put(str(exc))
        threading.Thread(target=worker,daemon=True).start()
        window.after(150,poll)
    def poll():
        try:
            reply=pending.get_nowait()
        except queue.Empty:
            window.after(150,poll)
            return
        busy[0]=False
        chat.working()
        append('NexoBot',reply)
        usage.configure(text=Client(root).usage_text())
    if not history:append('NexoBot','Puede preguntar: ¿Qué compone el costo? ¿Qué periodo estoy analizando? ¿Qué actividad consume más recursos?')
    actions=ttk.Frame(app.header_frame)
    actions.grid(row=2,column=0,columnspan=3,padx=8,pady=(0,6),sticky='e')
    ttk.Button(actions,text='NexoBot',command=lambda:(window.deiconify(),window.lift())).pack(side='left')
    if guide:
        ttk.Button(actions,text='Preparar costeo con Nexi',command=guide).pack(side='left',padx=(6,0))
        ttk.Button(window,text='Abrir preparación de costeo',command=guide).pack(pady=(0,6))
