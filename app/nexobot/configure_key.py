"""Configuración local fuera de la interfaz. Nunca pegue una clave en este archivo."""
from getpass import getpass
from .vault import write


def main():
    # Introduzca la clave al ejecutar este comando, no como literal en el código.
    key=getpass('Clave OpenAI (entrada oculta): ').strip()
    if not key:
        print('No se modificó la configuración.');return
    write(key)
    print('Clave guardada en Credenciales de Windows. Puede abrir NexoBot.')


if __name__=='__main__':main()
