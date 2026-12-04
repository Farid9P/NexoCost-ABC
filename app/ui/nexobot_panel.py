"""Chat contextual disponible desde cualquier módulo del motor compatible."""
from sqlite3 import Error as DatabaseError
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
    payload=(getattr(app,'analisis_payload',None) or {}) if getattr(app,'calculo_ejecutado',True) else {}
    return {'nombre_registrado':getattr(app,'nombre_registrado',''),'periodo':app.analisis,'hoja_costos':payload.get('hoja',[]),
            'estado_resultados':estado_publico(payload.get('estado',[])),
            'actividades':payload.get('costos_actividad',[]),'alertas':payload.get('alertas',[]),
            'ec_ac':payload.get('proceso1',[]),'ac_oc_produccion':payload.get('proceso2_produccion',[]),
            'ac_oc_soporte':payload.get('proceso2_soporte',[]),
            'regla_del_caso':'Modelo compatible: materiales directos al producto; MOD por actividad. El margen bruto del caso incluye todo el costo de fabricación y soporte; no hay resultado operativo sin gastos.'}


def analysis_id(app):
    if selection := getattr(app, 'nexi_selection', None):
        return f'nexi-{selection["id"]}'
    if analysis := getattr(app, 'analisis', None):
        periods = ','.join(f'{year}-{month:02d}' for year, month in analysis['meses'])
        return f'clasico-{periods}'
    return 'sin-periodo'


def install(app, guide=None, account_root=None, client=None):
    root=account_root or local_root()
    client=client or Client(root)
    requests=Requests()
    window=tk.Toplevel(app);window.withdraw();window.title('NexoBot · Consulta del periodo activo');window.geometry('530x710')
    window.minsize(425,450)
    chat=ChatView(window,lambda:send(),(lambda:guide(attach=True)) if guide else None,stop=lambda:stop(),
                  transcribe=client.transcribe, on_dictation_done=lambda: usage.configure(text=client.usage_text()))
    chat.pack(fill='both',expand=True,padx=8,pady=8)
    usage=ttk.Label(window,text=client.usage_text(),wraplength=420);usage.pack(padx=10,pady=6)
    path=Path(app.db_path).parent/'conversacion_nexobot.json'
    path.unlink(missing_ok=True)
    path.with_suffix('.tmp').unlink(missing_ok=True)
    history = []
    timer=None
    requested_analysis = None
    def append(role,text,save=True,hour=None):
        hour=hour or (timestamp() if save else None)
        if save:
            history.append({'role':role,'text':text,'hora':hour,'analisis':analysis_id(app)})
        label=(getattr(app,'nombre_registrado','') or 'Tú') if role=='Usuario' else role
        chat.append(role,text,label,hour,announce=save)
    def send():
        nonlocal timer, requested_analysis
        if requests.current is not None:return
        question=chat.draft().strip()
        if not question:return
        chat.clear_draft();append('Usuario',question)
        started=perf_counter()
        from ..nexobot.app_context import enrich
        context=active_context(app)
        from ..nexobot.local_answers import answer
        dirty = getattr(app,'nexi_dirty',False) if getattr(app,'nexi_selection',None) else bool(getattr(app,'cambios_pendientes',0))
        if dirty:
            append('NexoBot','Hay cambios pendientes de recalcular. Los resultados disponibles corresponden a la última ejecución; pulse Ejecutar nuevos cálculos para actualizarlos.')
            local=None
        elif getattr(app,'nexi_selection',None):
            local=answer(question,app.nexi_result)
        else:
            local=answer(question,{'periodo':(app.analisis or {}).get('titulo','Sin seleccionar'),'moneda':'PEN',
                             'objetos':[{'Objeto':r.get('codigo_producto',r.get('codigo_ot','Objeto')),'Costo total':r['costo_total_ot'],
                                         'codigo_ot':r.get('codigo_ot'), 'Cantidad':r['cantidad_producida'],
                                         'Costo unitario':r['costo_unitario_ot']} for r in context['hoja_costos']],
                             'estado_resultados':[{'Objeto':r.get('codigo_producto',r.get('codigo_ot','Objeto')),
                                                   'Ventas':r.get('ventas_netas_soles'),'Margen bruto':r.get('margen_bruto')}
                                                  for r in context['estado_resultados']]})
        if local:
            append('NexoBot',local)
            return
        try:
            context = enrich(context, app, question)
        except (OSError, ValueError, DatabaseError) as exc:
            append('NexoBot', f'No pude leer los datos del análisis activo. {exc}')
            return
        requested_analysis = analysis_id(app)
        scoped=[message for message in history if message.get('analisis')==requested_analysis]
        context['historial']=[{'role':m['role'],'text':m['text'][:450]} for m in scoped[-4:]]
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
        if requested_analysis != analysis_id(app):
            if requests.cancel():
                chat.working()
                append('NexoBot','El periodo cambió durante la consulta. Envía la pregunta de nuevo para usar los datos actuales.')
            return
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
        chat.cancel_dictation()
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
