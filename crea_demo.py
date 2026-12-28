"""Crea esempi/dati_demo.xlsx: un negozio di elettronica inventato, con alcuni casi difficili."""
import random
from openpyxl import Workbook
from openpyxl.styles import Font
random.seed(7)
mesi=['giu 2026','lug 2026','ago 2026','set 2026','ott 2026','nov 2026']
forn=[('Alfa Accessori',14,3,5,10),('Beta Cavi',30,5,7,5),('Gamma Audio',30,7,7,1),('Delta Custodie',45,10,10,6),('Epsilon Ricambi',60,14,10,1)]
nomi={'Alfa Accessori':['Pellicola vetro 6.1','Pellicola vetro 6.7','Cover trasparente S','Cover trasparente L','Supporto auto','Anello magnetico','Panno pulizia','Kit adattatori'],
'Beta Cavi':['Cavo USB-C 1 m','Cavo USB-C 2 m','Cavo HDMI 2 m','Cavo Ethernet 3 m','Caricatore 20W','Caricatore 65W','Multipresa USB','Adattatore HDMI'],
'Gamma Audio':['Auricolari base','Auricolari sport','Cuffie over-ear','Cassa portatile','Microfono USB','Cavo audio 3.5','Custodia cuffie'],
'Delta Custodie':['Custodia tablet 10','Custodia tablet 12','Borsa notebook 14','Borsa notebook 15','Zaino notebook','Sleeve 13'],
'Epsilon Ricambi':['Batteria tipo A','Batteria tipo B','Ventola 80 mm','Ventola 120 mm','Pasta termica','Kit cacciaviti']}
base={'Alfa Accessori':110,'Beta Cavi':45,'Gamma Audio':25,'Delta Custodie':14,'Epsilon Ricambi':6}
art,ven,n=[],[],100
for f,l in nomi.items():
    for d in l:
        n+=1; c=f'D{n}'; b=base[f]*random.uniform(.5,1.6)
        ven.append([c]+[max(0,round(b*random.uniform(.8,1.2))) for _ in mesi])
        art.append([c,d,f,round(b*random.uniform(.05,2.2))])
def v(i): return next(x for x in ven if x[0]==i)
def a(i): return next(x for x in art if x[0]==i)
v('D110')[1:]=[38,41,40,39,190,42]            # picco: un solo grosso ordine
v('D118')[1:]=[8,9,10,28,34,41]               # crescita vera
v('D122')[1:]=[None,None,None,None,18,22]     # articolo nuovo
a('D103')[3]=0                                # esaurito ma richiesto
v('D123')[1:]=[3,1,0,0,0,0]; a('D123')[3]=27  # fermo
v('D133')[1:]=[2,0,1,0,0,0]; a('D133')[3]=9   # fermo
v('D129')[1:]=[12,15,9,0,0,0]; a('D129')[3]=0 # esaurito da mesi
a('D115')[3]=-4                               # giacenza negativa
a('D127')[2]='Delta Custodia'                 # fornitore scritto male
ven.append(['D999',4,5,3,6,4,5])              # venduto ma non in anagrafica
wb=Workbook(); ws=wb.active; ws.title='Articoli'
def f(ws,test,rr,w):
    ws.append(test)
    for r in rr: ws.append(list(r))
    for row in ws.iter_rows():
        for c in row: c.font=Font(name='Arial',size=10,bold=c.row==1)
    for i,x in enumerate(w): ws.column_dimensions['ABCDEFG'[i]].width=x
    ws.freeze_panes='A2'
f(ws,['Codice','Descrizione','Fornitore','Giacenza'],art,[12,32,22,12])
f(wb.create_sheet('Vendite'),['Codice']+mesi,ven,[12]+[11]*6)
f(wb.create_sheet('Fornitori'),['Fornitore','Copertura (giorni)','Consegna (giorni)','Scorta (giorni)','Multiplo ordine'],forn,[22,18,18,16,16])

# Foglio per verifica_passato.py: com'era il magazzino a inizio novembre e cosa è stato ordinato allora
prova=[]
for x in ven:
    if x[0]=='D999': continue
    ott=x[5] or 0
    inizio=round(ott*random.uniform(0,1.6)); ordinato=max(0,round((ott*random.uniform(.9,2.4)-inizio)/10)*10)
    prova.append([x[0],inizio,ordinato])
f(wb.create_sheet('Prova'),['Codice','Giacenza iniziale','Ordinato'],prova,[12,18,12])
wb.save('esempi/dati_demo.xlsx')
