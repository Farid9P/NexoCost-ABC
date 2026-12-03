"""Gráficos de resultados calculados; no introducen reglas de costeo."""
from decimal import Decimal
from matplotlib.figure import Figure


def figure(result):
    objects=result.get('objetos',[])
    chart=Figure(figsize=(10,7),dpi=100,layout='constrained',facecolor='#F0FDFA')
    names=[row['Objeto'] for row in objects]
    colors=['#0F766E','#0284C7','#7C3AED','#D97706']
    for index,(key,title) in enumerate((('Costo total','Costo total por objeto'),('Costo unitario','Costo unitario por objeto')),1):
        ax=chart.add_subplot(2,1,index)
        bars=ax.barh(names,[float(Decimal(row[key])) for row in objects],color=[colors[i%len(colors)] for i in range(len(objects))])
        ax.bar_label(bars,fmt='%.2f',padding=4,fontsize=9)
        ax.set_title(title,loc='left',color='#134E4A',fontweight='bold')
        ax.set_xlabel(result.get('moneda',''));ax.margins(x=.25)
        ax.spines[['top','right']].set_visible(False)
        ax.grid(axis='x',alpha=.15);ax.set_axisbelow(True)
    chart.suptitle('Costeo ABC · '+result.get('periodo',''),color='#134E4A')
    return chart


def export_png(path,result):
    from matplotlib.backends.backend_agg import FigureCanvasAgg
    chart=figure(result);FigureCanvasAgg(chart);chart.savefig(path,dpi=150,bbox_inches='tight')
