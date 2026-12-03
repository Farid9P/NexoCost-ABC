"""Aísla los resultados de cada solicitud y registra únicamente tiempos y contadores."""
import json
import re
from pathlib import Path
from queue import Empty, SimpleQueue
from threading import Event, Lock, Thread
from time import perf_counter


class Cancelled(Exception):
    pass


class Request:
    def __init__(self):
        self.cancelled = Event()

    def check(self):
        if self.cancelled.is_set():
            raise Cancelled()


class Requests:
    def __init__(self):
        self.current = None
        self.callback = None
        self.events = SimpleQueue()

    def cancel(self):
        old, self.current = self.current, None
        self.callback = None
        if old:
            old.cancelled.set()
        return old is not None

    def start(self, work, callback):
        self.cancel()
        request = self.current = Request()
        self.callback = callback
        events = self.events
        started = perf_counter()

        def publish(text):
            request.check()
            events.put((request, 'partial', text))

        def run():
            try:
                request.check()
                value = work(request, publish)
                request.check()
                events.put((request, 'done', (value, None, started)))
            except Cancelled:
                pass
            except Exception as exc:
                events.put((request, 'done', (None, str(exc), started)))

        Thread(target=run, daemon=True).start()

    def drain(self, on_partial, on_done):
        """Solo el hilo de Tk consume eventos. Concentra los deltas de cada intervalo."""
        while True:
            partial = None
            try:
                while True:
                    request, kind, payload = self.events.get_nowait()
                    if request is not self.current:
                        continue
                    if kind == 'partial':
                        partial = payload
                    else:
                        self.current = None
                        callback, self.callback = self.callback, None
                        on_done(callback,*payload)
                        break
                continue
            except Empty:
                if partial is not None:
                    on_partial(partial)
                return


_metrics_lock = Lock()
_fields = {'contexto', 'excel', 'validacion', 'calculo', 'api', 'primer_fragmento', 'presentacion', 'solicitud'}


def measure(root, stage, started, **counts):
    if stage not in _fields:
        return
    entry = {'etapa': stage, 'ms': round((perf_counter() - started) * 1000, 1)}
    for key in ('entrada', 'salida', 'cache', 'bytes', 'razonamiento', 'limite', 'codigo_http'):
        if isinstance(counts.get(key), (int, float)):
            entry[key] = counts[key]
    for key in ('estado','motivo'):
        value=counts.get(key)
        if isinstance(value,str) and re.fullmatch(r'[a-z0-9_]{1,64}',value):
            entry[key]=value
    path = Path(root) / 'rendimiento_nexobot.jsonl'
    try:
        with _metrics_lock:
            if path.exists() and path.stat().st_size >= 512_000:
                path.replace(path.with_suffix('.anterior.jsonl'))
            with path.open('a', encoding='utf-8') as file:
                file.write(json.dumps(entry, separators=(',', ':')) + '\n')
    except OSError:
        pass
