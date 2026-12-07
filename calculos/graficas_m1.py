# DataClara · M1 Aeropuerto · Gráficas 1 y 2 (PNG y Excel). Los números se leen del Excel de verificación
# recalculado (hoja "graficas", fórmulas SUMIFS), que coincide con Python y R.
# Uso: python graficas_m1.py "verificacion/Verificacion_Excel_formulas_M1.xlsx" (recalculado en Excel o LibreOffice)
import sys, openpyxl, matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
from matplotlib import font_manager as fm
from openpyxl.styles import Font
for f in ['Regular','Bold','SemiBold']: fm.fontManager.addfont(f'/usr/share/fonts/opentype/inter/Inter-{f}.otf')
plt.rcParams['font.family']='Inter'
BLUE='#2266B2'; GRAY='#9AA5B1'; INK='#1A2330'; MUTED='#5A6878'; GRID='#E3E8EE'; BG='#FCFCFB'
g=openpyxl.load_workbook(sys.argv[1],data_only=True)['graficas']
S,I={},{}
for r in g.iter_rows(min_row=2,values_only=True):
    if isinstance(r[1],int) and isinstance(r[2],(int,float)): (S if r[1]>100 else I)[r[1]]=(r[2],r[3])
FUENTE='Fuente: AFAC, Estadística Operativa de Aeropuertos 2006-2026 (datos a octubre de 2026), consultada el 30-nov-2026. Cálculo: DataClara.'
def excel(nombre, enc, filas, notas):
    wb=openpyxl.Workbook(); ws=wb.active; ws.title=nombre[:30]; ws.append(enc)
    for f in filas: ws.append(f)
    ws.append([]); [ws.append([n]) for n in notas]
    for row in ws.iter_rows():
        for c in row: c.font=Font(name='Arial',bold=(c.row==1))
    for col in 'ABCD': ws.column_dimensions[col].width=22
    wb.save(nombre+'.xlsx')
def _f(x,_):
    if x>=1e6:
        t=f'{x/1e6:.1f}'.replace('.0','')
        return '1 millón' if t=='1' else t+' millones'
    return f'{x/1e3:,.0f} mil' if x>0 else '0'
fmt=matplotlib.ticker.FuncFormatter(_f)
# Gráfica 1
años=list(range(2006,2027)); b=[S[y][0] for y in años]; q=[S[y][1] for y in años]
fig,ax=plt.subplots(figsize=(11.8,6.6),dpi=200); fig.patch.set_facecolor(BG); ax.set_facecolor(BG)
ax.plot(años,b,color=BLUE,lw=3); ax.plot(años,q,color=GRAY,lw=3)
ax.text(2026.3,b[-1],'Bajío\n2.61 millones',color=BLUE,fontsize=12,fontweight='semibold',va='center')
ax.text(2026.3,q[-1]-150000,'Querétaro\n2.18 millones',color=MUTED,fontsize=12,fontweight='semibold',va='center')
ax.annotate('2006: el Bajío tenía\n12.5 veces los pasajeros\nde Querétaro',xy=(2006,b[0]),xytext=(2006.3,1.9e6),fontsize=10.5,color=INK,arrowprops=dict(arrowstyle='-',color=MUTED,lw=0.8))
ax.annotate('2026: 1.2 veces',xy=(2026,b[-1]),xytext=(2021.6,2.95e6),fontsize=10.5,color=INK,arrowprops=dict(arrowstyle='-',color=MUTED,lw=0.8))
[s.set_visible(False) for s in ax.spines.values()]; ax.tick_params(length=0,colors=MUTED,labelsize=11)
ax.grid(axis='y',color=GRID,lw=0.8); ax.set_axisbelow(True); ax.set_ylim(0,3.2e6); ax.set_xlim(2005.5,2028.6)
ax.yaxis.set_major_formatter(fmt); ax.set_xticks([2006,2010,2014,2018,2022,2026])
fig.text(0.06,0.92,'En 20 años, Querétaro se acercó al Aeropuerto del Bajío en pasajeros',fontsize=16.5,fontweight='bold',color=INK)
fig.text(0.06,0.855,'Pasajeros nacionales e internacionales, enero a octubre de cada año, 2006 a 2026',fontsize=11,color=MUTED)
fig.text(0.06,0.04,'Se compara enero a octubre porque 2026 llega hasta octubre. La AFAC puede corregir las cifras. Las de Querétaro en 2006 y de 2009 a 2011 son mucho más bajas.\n'+FUENTE,fontsize=9.5,color=MUTED)
plt.subplots_adjust(left=0.11,right=0.97,top=0.8,bottom=0.17)
fig.savefig('Grafica 1 - Pasajeros Bajio y Queretaro 2006-2026.png',facecolor=BG); plt.close()
excel('Grafica 1 - Pasajeros Bajio y Queretaro 2006-2026',['Año','Bajío (ene-oct)','Querétaro (ene-oct)','Veces Bajío/Querétaro (fórmula)'],
      [[y,S[y][0],S[y][1],f'=ROUND(B{i}/C{i},1)'] for i,y in enumerate(años,2)],
      ['Pasajeros nacionales + internacionales, enero a octubre.',FUENTE,'Las cifras vienen de verificacion/Verificacion_Excel_formulas_M1.xlsx (hoja graficas).'])
# Gráfica 2
MES=['Ene','Feb','Mar','Abr','May','Jun','Jul','Ago','Sep','Oct']; x=range(10)
bi=[I[m][0] for m in range(1,11)]; qi=[I[m][1] for m in range(1,11)]
fig,ax=plt.subplots(figsize=(11.8,6.6),dpi=200); fig.patch.set_facecolor(BG); ax.set_facecolor(BG)
w=0.38
ax.bar([i-w/2 for i in x],bi,w,color=BLUE,label='Bajío'); ax.bar([i+w/2 for i in x],qi,w,color=GRAY,label='Querétaro')
for i in [5,7,8,9]: ax.text(i,max(bi[i],qi[i])+3500,'▲ Querétaro',ha='center',fontsize=9.5,color=INK,fontweight='semibold')
ax.set_xticks(list(x)); ax.set_xticklabels(MES,fontsize=12,color=INK)
[s.set_visible(False) for s in ax.spines.values()]; ax.tick_params(length=0,colors=MUTED,labelsize=11)
ax.grid(axis='y',color=GRID,lw=0.8); ax.set_axisbelow(True); ax.set_ylim(0,125000); ax.yaxis.set_major_formatter(fmt)
ax.legend(frameon=False,fontsize=12,loc='upper left',ncol=2)
fig.text(0.06,0.92,'En 4 meses de 2026, Querétaro tuvo más pasajeros internacionales que el Bajío',fontsize=16.5,fontweight='bold',color=INK)
fig.text(0.06,0.855,'Pasajeros internacionales por mes, enero a octubre de 2026',fontsize=11,color=MUTED)
fig.text(0.06,0.04,'En la serie de la AFAC, que empieza en 2006, no había pasado en ningún otro mes. Sumando nacionales e internacionales, el Bajío sigue arriba en todos los meses.\n'+FUENTE,fontsize=9.5,color=MUTED)
plt.subplots_adjust(left=0.11,right=0.97,top=0.8,bottom=0.17)
fig.savefig('Grafica 2 - Internacionales por mes 2026.png',facecolor=BG); plt.close()
excel('Grafica 2 - Internacionales por mes 2026',['Mes de 2026','Bajío (internacionales)','Querétaro (internacionales)','¿Querétaro más? (fórmula)'],
      [[MES[k-1],I[k][0],I[k][1],f'=IF(C{k+1}>B{k+1},"Sí","No")'] for k in range(1,11)],
      [FUENTE,'Las cifras vienen de verificacion/Verificacion_Excel_formulas_M1.xlsx (hoja graficas).'])
print('ok', round(b[-1]), round(q[-1]))
