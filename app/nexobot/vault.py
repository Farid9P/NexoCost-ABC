"""Windows Credential Manager mediante la API nativa, sin archivos con claves."""
import ctypes
import os
from ctypes import wintypes


class Credential(ctypes.Structure):
    _fields_=[('Flags',wintypes.DWORD),('Type',wintypes.DWORD),('TargetName',wintypes.LPWSTR),('Comment',wintypes.LPWSTR),('LastWritten',wintypes.FILETIME),('CredentialBlobSize',wintypes.DWORD),('CredentialBlob',ctypes.POINTER(ctypes.c_ubyte)),('Persist',wintypes.DWORD),('AttributeCount',wintypes.DWORD),('Attributes',ctypes.c_void_p),('TargetAlias',wintypes.LPWSTR),('UserName',wintypes.LPWSTR)]


def api():
    if os.name!='nt':raise ValueError('Las credenciales de NexoBot requieren Windows.')
    dll=ctypes.WinDLL('Advapi32.dll',use_last_error=True)
    dll.CredWriteW.argtypes=[ctypes.POINTER(Credential),wintypes.DWORD];dll.CredWriteW.restype=wintypes.BOOL
    dll.CredReadW.argtypes=[wintypes.LPCWSTR,wintypes.DWORD,wintypes.DWORD,ctypes.POINTER(ctypes.POINTER(Credential))];dll.CredReadW.restype=wintypes.BOOL
    dll.CredFree.argtypes=[ctypes.c_void_p]
    return dll


def write(value):
    data=value.strip().encode('utf-16-le')
    if not data or len(data)>2500:raise ValueError('Clave vacía o demasiado larga.')
    buf=(ctypes.c_ubyte*len(data)).from_buffer_copy(data)
    c=Credential();c.Type=1;c.TargetName='SistemaABC.NexoBot';c.UserName='openai';c.Persist=2;c.CredentialBlobSize=len(data);c.CredentialBlob=buf
    if not api().CredWriteW(ctypes.byref(c),0):raise ctypes.WinError(ctypes.get_last_error())


def read():
    dll=api();ptr=ctypes.POINTER(Credential)()
    if not dll.CredReadW('SistemaABC.NexoBot',1,0,ctypes.byref(ptr)):
        if ctypes.get_last_error()==1168:return None
        raise ctypes.WinError(ctypes.get_last_error())
    try:return ctypes.string_at(ptr.contents.CredentialBlob,ptr.contents.CredentialBlobSize).decode('utf-16-le')
    finally:dll.CredFree(ptr)
