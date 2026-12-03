"""Distribución y rutas comunes al diagrama interactivo y al PNG."""
from collections import Counter, defaultdict
from dataclasses import dataclass
from statistics import mean
from textwrap import wrap

from .model import validate_model


NAVY = '#082858'
BACKGROUND = '#F3F7F9'
MUTED = '#5B6878'
DIRECT = '#008A79'
INDIRECT = '#58759B'
STYLES = {
    'EC': ('Elementos de costo', '#E8F0FC', '#24508A'),
    'CA': ('Centros de costos', '#EAF8F5', '#007468'),
    'AC': ('Actividades', '#EEEDF9', '#574B86'),
    'OC': ('Objetos de costo', '#FFF3D8', '#815F16'),
}
METHOD = {'direct': 'Directa', 'percentage': 'Porcentaje', 'quantity': 'Cantidad'}
CARD_WIDTH = 220
PITCH = 340
TOP = 112


@dataclass(frozen=True)
class Card:
    ident: str
    kind: str
    text: str
    x: float
    y: float
    width: float
    height: float


def layouts(model):
    if not model.get('borrador'):
        validate_model(model)
    adjacency = defaultdict(set)
    cards_by_kind = {kind: [] for kind in STYLES}
    for node in model['nodes']:
        cards_by_kind[node['type']].append(node)
    for edge in model['edges']:
        a, b = edge['source'], edge['target']
        adjacency[a].add(b)
        adjacency[b].add(a)
    columns = tuple(kind for kind, nodes in cards_by_kind.items() if nodes)
    ranks = {}
    for _ in range(2):
        for sequence in (columns, tuple(reversed(columns))):
            for kind in sequence:
                nodes = cards_by_kind[kind]
                nodes.sort(key=lambda node: mean(
                    [ranks[other] for other in adjacency[node['id']] if other in ranks]
                    or [ranks.get(node['id'], 0.5)]
                ))
                for rank, node in enumerate(nodes):
                    ranks[node['id']] = (rank + .5) / len(nodes)
    cards, groups, headers = {}, {}, {}
    bottom = TOP
    for col, kind in enumerate(columns):
        nodes = cards_by_kind[kind]
        x, y = 32 + col * PITCH, TOP
        headers[kind] = (x, len(nodes))
        groups[kind] = Card(kind, kind, f'{len(nodes)} elementos\nPulse para ver el detalle', x, TOP, CARD_WIDTH, 83)
        for node in nodes:
            lines = wrap(node['name'], width=28, break_long_words=False) or [node['name']]
            # Dividir palabras largas evita ocultar identificadores o nombres completos.
            lines = [part for line in lines for part in (wrap(line,width=28) or [line])]
            height = max(52, 26 + 17 * len(lines))
            cards[node['id']] = Card(node['id'],kind,'\n'.join(lines),x,y,CARD_WIDTH,height)
            y += height + 18
        bottom = max(bottom,y)
    edges = tuple((edge['source'],edge['target'],edge['method'],edge.get('unit','')) for edge in model['edges'])
    bundles = Counter((cards[a].kind,cards[b].kind) for a,b,*_ in edges)
    return {
        'headers':headers,'cards':cards,'groups':groups,'edges':edges,'bundles':bundles,
        'width':64+(len(columns)-1)*PITCH+CARD_WIDTH,'height':bottom+38,
    }


def positions(model):
    """Centros de las tarjetas, para consumidores que solo necesitan coordenadas."""
    return {ident:(card.x+card.width/2,card.y+card.height/2)
            for ident,card in layouts(model)['cards'].items()}


def route(a,b,index=0):
    ay, by = a.y+a.height/2,b.y+b.height/2
    delta = b.x-a.x
    if delta == 0:
        side = a.x+a.width+28+(index%5)*6
        return ((a.x+a.width,ay),(side,ay),(side,by),(b.x+b.width,by))
    if delta < 0:
        start,end = a.x,b.x+b.width
    else:
        start,end = a.x+a.width,b.x
    if abs(delta) > PITCH:
        step = 30 if delta>0 else -30
        lane = 87+(index%4)*5
        return ((start,ay),(start+step,ay),(start+step,lane),(end-step,lane),(end-step,by),(end,by))
    gap=(end-start)*.56
    return ((start,ay),(start+gap,ay),(end-gap,by),(end,by))


def export_png(model,path):
    from matplotlib.figure import Figure
    from matplotlib.backends.backend_agg import FigureCanvasAgg
    from matplotlib.patches import FancyArrowPatch, FancyBboxPatch
    from matplotlib.path import Path

    graph=layouts(model)
    width,height=graph['width'],graph['height']
    fig=Figure(figsize=(width/100,(height+38)/100),dpi=110,facecolor=BACKGROUND)
    FigureCanvasAgg(fig)
    ax=fig.add_axes([0,0,1,1])
    ax.set_xlim(0,width)
    ax.set_ylim(height+38,0)
    ax.axis('off')
    ax.text(32,23,model['name'],color=NAVY,size=15,weight='bold',va='top')
    for index,(a,b,_,_) in enumerate(graph['edges']):
        first,last=graph['cards'][a],graph['cards'][b]
        points=route(first,last,index)
        codes=[Path.MOVETO]+([Path.CURVE4]*3 if len(points)==4 else [Path.LINETO]*(len(points)-1))
        direct=first.kind=='EC' and last.kind=='OC'
        ax.add_patch(FancyArrowPatch(path=Path(points,codes),arrowstyle='-|>',mutation_scale=6,
                                    color=DIRECT if direct else INDIRECT,linewidth=.55,alpha=.53,
                                    linestyle='--' if direct else '-'))
    for kind,(x,count) in graph['headers'].items():
        title,fill,ink=STYLES[kind]
        ax.text(x,60,f'{kind} · {title} ({count})',size=9,color=ink,weight='bold')
    for card in graph['cards'].values():
        _,fill,ink=STYLES[card.kind]
        ax.add_patch(FancyBboxPatch((card.x,card.y),card.width,card.height,boxstyle='round,pad=0,rounding_size=8',
                                   facecolor=fill,edgecolor=ink,linewidth=.63))
        ax.text(card.x+12,card.y+card.height/2,card.text,va='center',color=NAVY,size=8)
    ax.text(32,height+15,'Línea punteada verde: costo directo al objeto. Línea continua azul: reparto por el modelo.',
            size=8,color=MUTED)
    fig.savefig(path,facecolor=BACKGROUND)
