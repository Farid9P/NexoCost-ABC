"""Identidades locales y espacios separados. Sin contraseñas recuperables."""
from __future__ import annotations
import hashlib
import hmac
import json
import os
import secrets
import sqlite3
from .storage import connection
import unicodedata
import uuid
from pathlib import Path


def local_root():
    return Path(os.environ.get('LOCALAPPDATA', Path.home())) / 'SistemaABC'


class Accounts:
    def __init__(self, root=None):
        self.root = Path(root) if root else local_root()
        self.root.mkdir(parents=True, exist_ok=True)
        self.path = self.root / 'cuentas.sqlite'
        with self.connect() as c:
            c.execute('CREATE TABLE IF NOT EXISTS cuentas (id TEXT PRIMARY KEY, usuario TEXT UNIQUE NOT NULL, nombre TEXT NOT NULL, empresa TEXT NOT NULL, tipo TEXT NOT NULL, sal BLOB NOT NULL, clave BLOB NOT NULL)')

    def connect(self):
        return connection(self.path)

    @staticmethod
    def normalized(name):
        return unicodedata.normalize('NFKC', name).strip().casefold()

    def register(self, name, password, company, kind):
        if not all(str(v).strip() for v in (name, company, kind)):
            raise ValueError('Complete usuario, empresa y tipo de empresa.')
        if len(password) < 8:
            raise ValueError('La contraseña debe tener al menos 8 caracteres.')
        salt = secrets.token_bytes(32)
        digest = hashlib.scrypt(password.encode(), salt=salt, n=16384, r=8, p=1)
        ident = uuid.uuid4().hex
        try:
            with self.connect() as c:
                c.execute('INSERT INTO cuentas VALUES (?,?,?,?,?,?,?)', (ident,self.normalized(name),name.strip(),company.strip(),kind,salt,digest))
        except sqlite3.IntegrityError:
            raise ValueError('Ese nombre de usuario ya está registrado.') from None
        return self.login(name,password)

    def login(self, name, password):
        with self.connect() as c:
            row = c.execute('SELECT * FROM cuentas WHERE usuario=?',(self.normalized(name),)).fetchone()
        salt = row['sal'] if row else bytes(32)
        digest = hashlib.scrypt(password.encode(), salt=salt, n=16384, r=8, p=1)
        if row is None or not hmac.compare_digest(digest,row['clave']):
            raise ValueError('Usuario o contraseña incorrectos.')
        return {k:row[k] for k in ('id','nombre','empresa','tipo')}

    def workspace(self, account):
        # Nunca usar nombres introducidos por el usuario como rutas.
        ident = account['id']
        with self.connect() as c:
            if not c.execute('SELECT 1 FROM cuentas WHERE id=?',(ident,)).fetchone():
                raise ValueError('Cuenta desconocida.')
        folder = self.root / 'empresas' / ident
        folder.mkdir(parents=True,exist_ok=True)
        return folder


SESSION_FIELDS = {'mensajes', 'context_start', 'operacion_remota', 'ultimo_error_remoto', 'ultimo_error', 'alternativas'}


def read_preparation(path):
    state = json.loads(path.read_text(encoding='utf-8'))
    clean = {key: value for key, value in state.items() if key not in SESSION_FIELDS}
    if clean != state:
        write_preparation(path, clean)
    return {**clean, 'mensajes': []}


def read_state(folder):
    path = Path(folder) / 'preparacion.json'
    return read_preparation(path) if path.exists() else {'fase': 'fuentes', 'fuentes': [], 'mensajes': []}


def save_state(folder,state):
    write_preparation(Path(folder) / 'preparacion.json', state)


def write_preparation(path, state):
    data = {key: value for key, value in state.items() if key not in SESSION_FIELDS}
    temp=path.with_suffix('.tmp')
    temp.write_text(json.dumps(data,ensure_ascii=False,indent=2),encoding='utf-8')
    temp.replace(path)


def purge_old_conversations(folder):
    folder = Path(folder)
    for snapshot in [folder / 'preparacion.json', *folder.glob('*/*/preparacion.json')]:
        if snapshot.is_file():
            read_preparation(snapshot)
        snapshot.with_suffix('.tmp').unlink(missing_ok=True)
    for directory in (folder / 'frenosa', folder / 'frenosa' / 'migrado'):
        for suffix in ('.json', '.tmp'):
            (directory / f'conversacion_nexobot{suffix}').unlink(missing_ok=True)


def migrate_legacy(source, destination):
    """Copiar una base SQLite consistente sin modificar la fuente ni reemplazar proyectos."""
    source,destination=Path(source),Path(destination)
    if destination.exists():
        raise ValueError('El proyecto de destino ya existe.')
    if not source.is_file():
        raise ValueError('No existe la base de origen.')
    destination.parent.mkdir(parents=True,exist_ok=True)
    with connection(source.resolve().as_uri()+'?mode=ro',uri=True) as src:
        names={r[0] for r in src.execute("SELECT name FROM sqlite_master WHERE type='table'")}
        if not {'empresas','hoja_costos_ot'}<=names:
            raise ValueError('La base seleccionada no corresponde al sistema ABC anterior.')
        with connection(destination.with_suffix('.backup.sqlite')) as backup:
            src.backup(backup)
        with connection(destination) as dst:
            src.backup(dst)
