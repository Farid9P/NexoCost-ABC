"""Historial transaccional de entradas, versiones y resultados de cada empresa."""
import json
import sqlite3
from .storage import connection
from datetime import datetime
from pathlib import Path
import uuid


def save_run(folder,project,version,model,path,result):
    folder=Path(folder)/project/str(version);folder.mkdir(parents=True,exist_ok=True)
    with connection(folder/'proyecto.sqlite') as c:
        c.execute('CREATE TABLE IF NOT EXISTS ejecuciones (id INTEGER PRIMARY KEY, fecha TEXT, periodo TEXT, modelo TEXT, archivo BLOB, resultado TEXT)')
        c.execute('INSERT INTO ejecuciones(fecha,periodo,modelo,archivo,resultado) VALUES (?,?,?,?,?)',
                  (datetime.now().isoformat(),result['periodo'],json.dumps(model),Path(path).read_bytes(),json.dumps(result)))
    return folder


def save_version(folder,state):
    path=Path(folder)/state['project']/str(state['version'])/'preparacion.json'
    path.parent.mkdir(parents=True,exist_ok=True)
    temporary=path.with_suffix('.tmp')
    temporary.write_text(json.dumps(state,ensure_ascii=False,indent=2),encoding='utf-8')
    temporary.replace(path)


def next_version(folder,project,current=0):
    """Editar una versión histórica nunca debe sobrescribir una posterior."""
    directory=Path(folder)/project
    existing=[int(p.name) for p in directory.iterdir() if p.is_dir() and p.name.isdigit()] if directory.exists() else []
    return max([current,*existing])+1


def versions(folder):
    results=[]
    for p in Path(folder).glob('*/*/preparacion.json'):
        state=json.loads(p.read_text(encoding='utf-8'))
        results.append((f'{state.get("model",{}).get("name","Proyecto")} · v{state["version"]} · {state["project"][:8]}',p))
    return results


def history(folder,project,version):
    path=Path(folder)/project/str(version)/'proyecto.sqlite'
    if not path.exists():return []
    with connection(path) as c:
        return [dict(r) for r in c.execute('SELECT id,fecha,periodo FROM ejecuciones ORDER BY id DESC')]


def load_run(folder,project,version,ident):
    path=Path(folder)/project/str(version)/'proyecto.sqlite'
    with connection(path) as c:
        row=c.execute('SELECT modelo,archivo,resultado FROM ejecuciones WHERE id=?',(ident,)).fetchone()
        if row is None:raise ValueError('La ejecución ya no existe.')
        return json.loads(row['modelo']),row['archivo'],json.loads(row['resultado'])
