"""Evaluación real opcional: requiere clave configurada y consume el presupuesto local."""
import json
from pathlib import Path
from .accounts import local_root
from .client import Client
from .sources import inspect_excel
from .contracts import parse_profile
from .model import validate_model


def main():
    sources=Path(__file__).resolve().parents[2]/'data'/'Otras fuentas de otras empresas'
    client=Client(local_root());results=[]
    for path in sorted(sources.glob('*.xlsx')):
        profile=inspect_excel(path)
        response=client.ask('Analice la empresa, periodos, objetos de costo, duplicidades y datos pendientes. Prepare perfil_json y un modelo ABC propuesto sin inventar importes.',{'fuentes':[profile]})
        parsed=parse_profile(response['perfil_json'])
        if response['modelo_json']:validate_model(json.loads(response['modelo_json']))
        results.append({'archivo':path.name,'perfil':parsed,'respuesta':response})
        print(path.name+': respuesta estructurada válida; requiere revisión de contenido.')
    output=client.root/'evaluacion_casos.json';output.write_text(json.dumps(results,ensure_ascii=False,indent=2),encoding='utf-8')
    print('Evaluación guardada:',output)


if __name__=='__main__':main()
