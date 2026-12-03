"""Chat contextual disponible desde cualquier módulo del motor compatible."""
import json
from time import perf_counter
from pathlib import Path
import tkinter as tk
from tkinter import ttk
from ..nexobot.accounts import local_root
from ..nexobot.client import Client
from ..nexobot.requests import Requests, measure
from .nexobot_chat import ChatView, timestamp


def active_context(app):
    """Solo el análisis activo, sin claves de meses en forma de tuplas ni otros proyectos."""
    if selection:=getattr(app,'nexi_selection',None):
        from ..nexobot.aggregate import present_objects
        result=app.nexi_result or {}
        return {'nombre_registrado':getattr(app,'nombre_registrado',''),
                'empresa':selection['empresa'],'periodo':selection['cobertura'],'modelo':selection['modelo']['name'],
                'hoja_costos':present_objects(result),'estado_resultados':result.get('estado_resultados',[]),
                'asignaciones':result.get('asignaciones',[]),'gastos':result.get('gastos',[]),
                'nota':'Use los resultados del modelo importado y sus supuestos aprobados.'}
    from ..costing_views import estado_publico
    payload=getattr(app,'analisis_payload',None) or {}
    return {'nombre_registrado':getattr(app,'nombre_registrado',''),'periodo':app.analisis,'hoja_costos':payload.get('hoja',[]),
            'estado_resultados':estado_publico(payload.get('estado',[])),
            'actividades':payload.get('costos_actividad',[]),'alertas':payload.get('alertas',[]),
            'ec_ac':payload.get('proceso1',[]),'ac_oc_produccion':payload.get('proceso2_produccion',[]),
            'ac_oc_soporte':payload.get('proceso2_soporte',[]),
            'regla_del_caso':'Modelo compatible: materiales directos al producto; MOD por actividad. El margen bruto del caso incluye todo el costo de fabricación y soporte; no hay resultado operativo sin gastos.'}


def install(app, guide=None, account_root=None, client=None):
    root=account_root or local_root()
    client=client or Client(root)
    requests=Requests()
    window=tk.Toplevel(app);window.withdraw();window.title('NexoBot · Consulta del periodo activo');window.geometry('530x710')
    window.minsize(425,450)
    chat=ChatView(window,lambda:send(),(lambda:guide(attach=True)) if guide else None,stop=lambda:stop())
    chat.pack(fill='both',expand=True,padx=8,pady=8)
    usage=ttk.Label(window,text=client.usage_text(),wraplength=420);usage.pack(padx=10,pady=6)
    path=Path(app.db_path).parent/'conversacion_nexobot.json'
    history=json.loads(path.read_text(encoding='utf-8')) if path.exists() else []
    timer=None
    def context_id():
        selected=getattr(app,'nexi_selection',None)
        return f'nexi-{selected["id"]}' if selected else None
    def append(role,text,save=True,hour=None):
        hour=hour or (timestamp() if save else None)
        if save:
            history.append({'role':role,'text':text,'hora':hour,'analisis':context_id()})
            temporary=path.with_suffix('.tmp');temporary.write_text(json.dumps(history,ensure_ascii=False),encoding='utf-8');temporary.replace(path)
        label=(getattr(app,'nombre_registrado','') or 'Tú') if role=='Usuario' else role
        chat.append(role,text,label,hour,announce=save)
    for message in history:append(message['role'],message['text'],False,message.get('hora'))
    def send():
        nonlocal timer
        if requests.current is not None:return
        question=chat.entry.get().strip()
        if not question:return
        chat.entry.delete(0,'end');append('Usuario',question)
        started=perf_counter()
        context=active_context(app)
        from ..nexobot.local_answers import answer
        if getattr(app,'nexi_selection',None):
            local=answer(question,app.nexi_result)
        else:
            local=answer(question,{'periodo':(app.analisis or {}).get('titulo','Sin seleccionar'),'moneda':'PEN',
                             'objetos':[{'Objeto':r.get('codigo_producto',r.get('codigo_ot','Objeto')),'Costo total':r['costo_total_ot'],
                                         'Cantidad':r['cantidad_producida'],'Costo unitario':r['costo_unitario_ot']} for r in context['hoja_costos']]})
        if local:
            append('NexoBot',local)
            return
        scoped=[message for message in history if message.get('analisis')==context_id()]
        context['historial']=[{'role':m['role'],'text':m['text'][:450]} for m in scoped[-4:]]
        for key in ('hoja_costos','estado_resultados','actividades','alertas','ec_ac','ac_oc_produccion','ac_oc_soporte','asignaciones'):
            rows=context.get(key,[])
            if len(rows)>50:
                context[key+'_total_filas']=len(rows)
                context[key]=rows[:50]
        measure(root,'contexto',started)
        chat.working('Analizando la consulta')
        requests.start(lambda request,publish:client.ask(question,context,request_state=request,
                                                          on_partial=publish,purpose='consulta')['respuesta'],
                       lambda reply:append('NexoBot',reply))
        if timer is None:
            timer=window.after(50,poll)

    def finished(callback,reply,error,requested):
        chat.working()
        started=perf_counter()
        if error:
            append('NexoBot',error)
        else:
            callback(reply)
        usage.configure(text=client.usage_text())
        measure(root,'presentacion',started)
        measure(root,'solicitud',requested)

    def poll():
        nonlocal timer
        timer=None
        requests.drain(chat.preview,finished)
        if requests.current is not None:
            timer=window.after(50,poll)

    def stop(announce=True):
        nonlocal timer
        if requests.cancel():
            chat.working()
            if announce:
                append('NexoBot','Análisis detenido por el usuario')
        if timer is not None:
            window.after_cancel(timer)
            timer=None

    def close():
        chat.stop_audio()
        stop(False)
        window.withdraw()

    def destroyed(event):
        if event.widget is window:
            requests.cancel()
            if timer is not None:
                window.after_cancel(timer)

    window.protocol('WM_DELETE_WINDOW',close)
    window.bind('<Destroy>',destroyed)
    if not history:append('NexoBot','Puede preguntar: ¿Qué compone el costo? ¿Qué periodo estoy analizando? ¿Qué actividad consume más recursos?')
    actions=ttk.Frame(app.header_frame)
    actions.grid(row=2,column=0,columnspan=3,padx=8,pady=(0,6),sticky='e')
    ttk.Button(actions,text='NexoBot',command=lambda:(window.deiconify(),window.lift())).pack(side='left')
    if guide:
        ttk.Button(actions,text='Preparar costeo con Nexi',command=guide).pack(side='left',padx=(6,0))
        ttk.Button(window,text='Abrir preparación de costeo',command=guide).pack(pady=(0,6))
