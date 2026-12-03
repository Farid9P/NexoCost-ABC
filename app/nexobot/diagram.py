"""El mismo grafo validado genera el diagrama visible y la imagen exportable."""
from .model import validate_model


def positions(model):
    order=validate_model(model);levels={};slots={};result={}
    for ident in order:
        parents=[e['source'] for e in model['edges'] if e['target']==ident]
        level=max((levels[p]+1 for p in parents),default=0);levels[ident]=level
        slot=slots.get(level,0);slots[level]=slot+1;result[ident]=(110+level*230,65+slot*120)
    return result


def export_png(model,path):
    from matplotlib.figure import Figure
    from matplotlib.backends.backend_agg import FigureCanvasAgg
    points=positions(model);width=max(x for x,y in points.values())+110;height=max(y for x,y in points.values())+80
    fig=Figure(figsize=(max(8,width/100),max(3,height/100)),dpi=120);FigureCanvasAgg(fig)
    ax=fig.add_subplot();ax.set_xlim(0,width);ax.set_ylim(height,0);ax.axis('off')
    for e in model['edges']:
        ax.annotate('',xy=points[e['target']],xytext=points[e['source']],arrowprops={'arrowstyle':'->','color':'#0F766E'})
    for n in model['nodes']:
        x,y=points[n['id']];ax.text(x,y,n['type']+' · '+n['name'],ha='center',va='center',wrap=True,fontsize=9,bbox={'boxstyle':'round','facecolor':'#CCFBF1','edgecolor':'#0F766E'})
    fig.savefig(path,bbox_inches='tight')
