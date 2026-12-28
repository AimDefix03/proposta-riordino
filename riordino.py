"""Proposta di riordino: da giacenze e vendite mensili a un file Excel pronto da controllare.

Uso:   python riordino.py dati.xlsx proposta.xlsx
Serve: Python 3.9 o superiore e openpyxl (pip install openpyxl)

Il file dei dati ha tre fogli:
  Articoli   una riga per articolo: codice, descrizione, fornitore, giacenza
  Vendite    una riga per articolo e una colonna per ogni mese COMPLETO, dal più vecchio al più recente
             (cella vuota = articolo non ancora in vendita, 0 = in vendita ma non venduto)
  Fornitori  copertura, consegna e scorta in giorni, multiplo d'ordine (es. 10 = confezioni da 10)

Regola:  da ordinare = vendita al giorno x (copertura + consegna + scorta) - giacenza,
         arrotondato per eccesso al multiplo d'ordine.
"""
import math
import sys
from collections import Counter
from statistics import median

from openpyxl import Workbook, load_workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as lettera

# --- Impostazioni: se i file di Mexal hanno altri nomi di colonna, si cambiano solo qui ---
COL_ARTICOLI = {'codice': 'Codice', 'descrizione': 'Descrizione', 'fornitore': 'Fornitore', 'giacenza': 'Giacenza', 'escluso':'Non riordinare'}
COL_FORNITORI = {'nome': 'Fornitore', 'copertura': 'Copertura (giorni)', 'consegna': 'Consegna (giorni)',
                 'scorta': 'Scorta (giorni)', 'multiplo': 'Multiplo ordine'}
MESI_MEDIA = 3        # la media si calcola sugli ultimi 3 mesi completi
SOGLIA_PICCO = 2.5    # un mese è un picco se supera 2,5 volte la mediana degli altri...
MINIMO_PICCO = 10     # ...e vale almeno 10 pezzi (sotto, le oscillazioni sono normali)


def errore(testo):
    sys.exit(f'ERRORE: {testo}')


def codice_testo(valore):
    """1234.0 e 1234 diventano '1234'; un codice già scritto come testo conserva gli zeri iniziali."""
    if isinstance(valore, float) and valore.is_integer():
        valore = int(valore)
    return '' if valore is None else str(valore).strip()


def e_numero(valore):
    return isinstance(valore, (int, float)) and not isinstance(valore, bool)


def righe(wb, foglio):
    if foglio not in wb.sheetnames:
        errore(f'manca il foglio "{foglio}".')
    dati = list(wb[foglio].iter_rows(values_only=True))
    if not dati:
        errore(f'il foglio "{foglio}" è vuoto.')
    testata = ['' if c is None else str(c).strip() for c in dati[0]]
    return testata, [r for r in dati[1:] if any(c not in (None, '') for c in r)]


def posizioni(testata, colonne, foglio):
    mancanti = [nome for nome in colonne.values() if nome not in testata]
    if mancanti:
        errore(f'nel foglio "{foglio}" mancano le colonne: {", ".join(mancanti)}.')
    return {chiave: testata.index(nome) for chiave, nome in colonne.items()}


def leggi(percorso):
    wb = load_workbook(percorso, data_only=True)

    testata, dati = righe(wb, 'Fornitori')
    p = posizioni(testata, COL_FORNITORI, 'Fornitori')
    fornitori = {}
    for r in dati:
        nome = codice_testo(r[p['nome']])
        valori = {k: r[p[k]] for k in ('copertura', 'consegna', 'scorta', 'multiplo')}
        if not all(e_numero(v) and v >= 0 for v in valori.values()) or valori['multiplo'] < 1:
            errore(f'fornitore "{nome}": giorni e multiplo devono essere numeri (multiplo almeno 1).')
        fornitori[nome] = valori

    testata, dati = righe(wb, 'Vendite')
    if 'Codice' not in testata:
        errore('nel foglio "Vendite" manca la colonna Codice.')
    pc = testata.index('Codice')
    colonne_mesi = [i for i, nome in enumerate(testata) if i != pc and nome]
    if len(colonne_mesi) < MESI_MEDIA:
        errore(f'nel foglio "Vendite" servono almeno {MESI_MEDIA} mesi.')
    mesi = [testata[i] for i in colonne_mesi]
    vendite = {}
    for r in dati:
        codice = codice_testo(r[pc])
        if codice in vendite:
            errore(f'nel foglio "Vendite" il codice {codice} compare due volte.')
        vendite[codice] = [r[i] if e_numero(r[i]) else None for i in colonne_mesi]

    testata, dati = righe(wb, 'Articoli')
    if COL_ARTICOLI['escluso'] not in testata:
        testata.append(COL_ARTICOLI['escluso'])
        dati = [r + (None,) for r in dati]
    p = posizioni(testata, COL_ARTICOLI, 'Articoli')
    articoli = [{'codice': codice_testo(r[p['codice']]), 'descrizione': codice_testo(r[p['descrizione']]),
                 'fornitore': codice_testo(r[p['fornitore']]), 'giacenza': r[p['giacenza']], 'escluso': codice_testo(r[p['escluso']])} for r in dati]
    return articoli, vendite, mesi, fornitori


def quantita(media, giacenza, f):
    """Pezzi da ordinare. È la stessa formula scritta nel foglio "Proposta"."""
    giorni = f['copertura'] + f['consegna'] + f['scorta']
    serve = round(max(0, media / 30 * giorni - giacenza), 2)
    return math.ceil(serve / f['multiplo']) * f['multiplo']


def picchi(serie):
    """Posizioni dei mesi molto sopra il normale, per esempio per un solo grosso ordine."""
    trovati = []
    for i, v in enumerate(serie):
        altri = [x for j, x in enumerate(serie) if j != i and x is not None]
        if v is not None and len(altri) >= 3 and v >= MINIMO_PICCO and v > SOGLIA_PICCO * median(altri):
            trovati.append(i)
    return trovati


def analizza(articoli, vendite, mesi, fornitori):
    """Divide gli articoli in: attivi (proposta), fermi, da controllare. Nessuno sparisce in silenzio."""
    attivi, fermi, controllare = [], [], []
    ripetuti = {c for c, n in Counter(a['codice'] for a in articoli).items() if n > 1}
    recenti = range(len(mesi) - MESI_MEDIA, len(mesi))

    for a in articoli:
        serie = vendite.get(a['codice'])
        motivo = None
        if not a['codice']:
            motivo = 'Codice mancante'
        elif a['escluso'].lower() in ('sì','si'):
            motivo='Non riordinare'
        elif a['codice'] in ripetuti:
            motivo = 'Codice presente più volte tra gli articoli'
        elif a['fornitore'] not in fornitori:
            motivo = 'Fornitore mancante o assente dal foglio Fornitori'
        elif not e_numero(a['giacenza']):
            motivo = 'Giacenza mancante o non numerica'
        elif a['giacenza'] < 0:
            motivo = 'Giacenza negativa: correggila prima di ordinare'
        elif serie is None or all(serie[i] is None for i in recenti):
            motivo = 'Nessun dato di vendita negli ultimi mesi'
        if motivo:
            controllare.append({**a, 'motivo': motivo})
            continue

        if sum(serie[i] or 0 for i in recenti) <= 0:
            if a['giacenza'] > 0:
                fermi.append({**a, 'serie': serie})
            else:
                prima = sum(v or 0 for v in serie[:recenti.start])
                controllare.append({**a, 'motivo': 'Esaurito: le vendite a zero possono dipendere dalla merce mancante'
                                    if prima > 0 else 'Mai venduto e senza giacenza: da togliere?'})
            continue

        usati, note = [i for i in recenti if serie[i] is not None], []
        alti = [i for i in picchi(serie) if i in usati]
        if len(alti) == 1 and len(usati) == MESI_MEDIA:
            usati.remove(alti[0])
            note.append(f'{mesi[alti[0]]}: picco di {serie[alti[0]]:g} escluso dalla media')
        elif alti:
            note.append('Vendite in forte crescita: controlla la quantità')
        if len(usati) < MESI_MEDIA and not (len(alti) == 1 and note):
            note.append(f'Articolo nuovo: media su {len(usati)} mes{"e" if len(usati) == 1 else "i"}')
        if a['giacenza'] == 0:
            note.append('Esaurito: la vendita media può essere sottostimata')
        media = sum(serie[i] for i in usati) / len(usati)
        if media <= 0:
            controllare.append({**a, 'motivo': 'Vendita media a zero o negativa (resi?)'})
            continue
        f = fornitori[a['fornitore']]
        attivi.append({**a, 'serie': serie, 'usati': usati, 'media': media, 'note': '; '.join(note), 'autonomia': a['giacenza'] / (media / 30),
                       'margine': a['giacenza'] / (media / 30) - f['consegna'] - f['scorta']})
        a = attivi[-1]
        a['urgenza'] = (0 if a['autonomia'] < f['consegna'] else 1 if a['margine'] < 0 else 2, a['margine'])

    for codice in vendite.keys() - {a['codice'] for a in articoli}:
        controllare.append({'codice': codice, 'descrizione': '', 'fornitore': '', 'giacenza': None,
                            'motivo': 'Ha vendite ma non compare tra gli articoli'})

    # Prima il fornitore con l'articolo più urgente; dentro ogni fornitore, prima gli articoli più urgenti.
    peggiore = {}
    for a in attivi:
        peggiore[a['fornitore']] = min(peggiore.get(a['fornitore'], a['urgenza']), a['urgenza'])
    attivi.sort(key=lambda a: (peggiore[a['fornitore']], a['fornitore'], a['urgenza'], a['codice']))
    fermi.sort(key=lambda a: -a['giacenza'])
    controllare.sort(key=lambda a: (a['motivo'], a['codice']))
    return attivi, fermi, controllare


# --- Scrittura del file Excel ---
FONT = 'Arial'
BLU = PatternFill('solid', fgColor='1F3A5F')
GIALLO = PatternFill('solid', fgColor='FFF6CC')
ARANCIO = PatternFill('solid', fgColor='F8CBAD')
RIGA = Border(bottom=Side(style='thin', color='D9D9D9'))


def foglio(wb, nome, titolo, spiegazione, testata, larghezze):
    ws = wb.create_sheet(nome)
    ws.sheet_view.showGridLines = False
    ws['A1'], ws['A2'] = titolo, spiegazione
    ws['A1'].font = Font(name=FONT, size=14, bold=True)
    ws['A2'].font = Font(name=FONT, size=10, color='595959')
    for i, (testo, larghezza) in enumerate(zip(testata, larghezze), 1):
        c = ws.cell(4, i, testo)
        c.font, c.fill = Font(name=FONT, size=10, bold=True, color='FFFFFF'), BLU
        c.alignment = Alignment(wrap_text=True, vertical='center', horizontal='center')
        ws.column_dimensions[lettera(i)].width = larghezza
    ws.row_dimensions[4].height = 45
    ws.freeze_panes = 'A5'
    ws.page_setup.orientation, ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 'landscape', 1, 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_title_rows = '4:4'
    return ws


def scrivi_riga(ws, r, valori, formati=None):
    for i, v in enumerate(valori, 1):
        c = ws.cell(r, i, v)
        c.font, c.border = Font(name=FONT, size=10), RIGA
        testo = isinstance(v, str) and not (v.startswith('=') and i in (formati or {}))
        c.alignment = Alignment(vertical='center', horizontal='left' if testo else 'right', indent=1)
        if formati and formati.get(i):
            c.number_format = formati[i]


def scrivi(percorso, attivi, fermi, controllare, mesi, fornitori, letti):
    wb = Workbook()
    wb.remove(wb.active)
    usati = list(dict.fromkeys(a['fornitore'] for a in attivi)) + [f for f in fornitori if f not in {a['fornitore'] for a in attivi}]
    fine_p, fine_f, fine_v = 4 + max(len(attivi), 1), 4 + len(usati), 4 + max(len(attivi), 1)

    ws = foglio(wb, 'Riepilogo', 'Cosa ordinare, fornitore per fornitore',
                'Si aggiorna da solo se cambi le quantità in "Proposta" o i giorni in "Fornitori".',
                ['Fornitore', 'Decisione', 'Articoli urgenti', 'Articoli da ordinare ora', 'Articoli che possono aspettare', 'Pezzi totali'],
                [24, 18, 12, 14, 16, 12])
    for r, nome in enumerate(usati, 5):
        def conta(stato):
            return f'COUNTIFS(Proposta!$A$5:$A${fine_p},$A{r},Proposta!$G$5:$G${fine_p},"{stato}")'
        scrivi_riga(ws, r, [nome, f'=IF(C{r}>0,"Ordina subito",IF(D{r}>0,"Ordina ora",IF(E{r}>0,"Può aspettare","Niente da ordinare")))',
                            '=' + conta('Urgente'), '=' + conta('Ordina ora'), '=' + conta('Può aspettare'),
                            f'=SUMIFS(Proposta!$I$5:$I${fine_p},Proposta!$A$5:$A${fine_p},$A{r})'],
                    dict.fromkeys((3, 4, 5, 6), '#,##0'))
    r = fine_f + 1
    scrivi_riga(ws, r, ['Totale', None] + [f'=SUM({c}5:{c}{fine_f})' for c in 'CDEF'], dict.fromkeys((3, 4, 5, 6), '#,##0'))
    for c in ws[r]:
        c.font = Font(name=FONT, size=10, bold=True)
    legenda = ['Come leggerlo',
               'Urgente: la merce finisce prima che arrivi la consegna, anche ordinando oggi.',
               'Ordina ora: ordinando oggi arrivi in tempo, ma intacchi la scorta di sicurezza.',
               'Può aspettare: hai ancora margine; conviene aggiungerlo se fai comunque l\'ordine a quel fornitore.',
               f'Articoli letti: {letti}. In proposta: {len(attivi)}. Fermi: {len(fermi)}. Da controllare: '
               f'{len(controllare)} righe (vedi i fogli dedicati).']
    for i, testo in enumerate(legenda):
        ws.cell(r + 2 + i, 1, testo).font = Font(name=FONT, size=10, bold=(i == 0))

    ws = foglio(wb, 'Proposta', 'Proposta d\'ordine',
                'Celle gialle: scrivi la quantità che decidi tu. Le altre si calcolano da sole.',
                ['Fornitore', 'Codice', 'Descrizione', 'Giacenza', 'Vendita media al mese', 'Autonomia (giorni)', 'Stato',
                 'Quantità proposta', 'Quantità finale', 'Note'], [18, 11, 34, 10, 12, 12, 15, 11, 11, 52])
    for r, a in enumerate(attivi, 5):
        def par(colonna):
            return f'INDEX(Fornitori!${colonna}$5:${colonna}${fine_f},MATCH($A{r},Fornitori!$A$5:$A${fine_f},0))'
        scrivi_riga(ws, r, [
            a['fornitore'], a['codice'], a['descrizione'], a['giacenza'],
            f'=INDEX(Vendite!${lettera(3 + len(mesi))}$5:${lettera(3 + len(mesi))}${fine_v},MATCH($B{r},Vendite!$A$5:$A${fine_v},0))',
            f'=D{r}/(E{r}/30)',
            f'=IF(H{r}=0,"Non serve",IF(F{r}<{par("C")},"Urgente",IF(F{r}<{par("C")}+{par("D")},"Ordina ora","Può aspettare")))',
            f'=CEILING(ROUND(MAX(0,E{r}/30*({par("B")}+{par("C")}+{par("D")})-D{r}),2),{par("E")})',
            f'=H{r}', a['note']], {4: '#,##0', 5: '#,##0.0', 6: '#,##0', 8: '#,##0', 9: '#,##0'})
        ws.cell(r, 9).fill = GIALLO
        ws.cell(r, 9).font = Font(name=FONT, size=10, bold=True)
        ws.cell(r, 10).alignment = Alignment(wrap_text=True, vertical='center', horizontal='left', indent=1)
        if r > 5 and attivi[r - 6]['fornitore'] != a['fornitore']:
            for c in ws[r - 1]:
                c.border = Border(bottom=Side(style='medium', color='1F3A5F'))
    ws.freeze_panes = 'D5'
    ws.auto_filter.ref = f'A4:J{fine_p}'
    for stato, colore, testo in (('Urgente', 'F4B6B6', '8B0000'), ('Ordina ora', 'FFE08A', '6B4E00'), ('Non serve', 'EDEDED', '7F7F7F')):
        ws.conditional_formatting.add(f'G5:G{fine_p}', FormulaRule(formula=[f'$G5="{stato}"'], fill=PatternFill('solid', bgColor=colore),
                                                                 font=Font(color=testo)))

    ws = foglio(wb, 'Fermi', f'Articoli fermi: nessuna vendita negli ultimi {MESI_MEDIA} mesi',
                'Non riordinarli. I primi sono quelli con più merce bloccata in magazzino.',
                ['Codice', 'Descrizione', 'Fornitore', 'Giacenza'], [12, 40, 22, 12])
    for r, a in enumerate(fermi, 5):
        scrivi_riga(ws, r, [a['codice'], a['descrizione'], a['fornitore'], a['giacenza']], {4: '#,##0'})

    ws = foglio(wb, 'Da controllare', 'Articoli esclusi dalla proposta perché i dati non tornano',
                'Correggi il dato nel gestionale e rilancia lo script.',
                ['Codice', 'Descrizione', 'Fornitore', 'Giacenza', 'Motivo'], [12, 40, 22, 12, 66])
    for r, a in enumerate(controllare, 5):
        scrivi_riga(ws, r, [a['codice'], a['descrizione'], a['fornitore'], a['giacenza'], a['motivo']], {4: '#,##0'})

    ws = foglio(wb, 'Fornitori', 'Regole per fornitore',
                'Celle gialle: puoi cambiarle qui per fare prove. Per renderle definitive cambiale nel file dei dati.',
                ['Fornitore', 'Copertura (giorni)', 'Consegna (giorni)', 'Scorta (giorni)', 'Multiplo ordine'], [24, 13, 13, 13, 13])
    for r, nome in enumerate(usati, 5):
        f = fornitori[nome]
        scrivi_riga(ws, r, [nome, f['copertura'], f['consegna'], f['scorta'], f['multiplo']])
        for c in range(2, 6):
            ws.cell(r, c).fill, ws.cell(r, c).font = GIALLO, Font(name=FONT, size=10, color='0000FF')

    ws = foglio(wb, 'Vendite', 'Vendite mensili usate per la media',
                f'La media usa gli ultimi {MESI_MEDIA} mesi completi. In arancione i picchi esclusi.',
                ['Codice', 'Descrizione'] + mesi + ['Media al mese'], [12, 34] + [10] * len(mesi) + [12])
    for r, a in enumerate(attivi, 5):
        celle = ','.join(f'{lettera(3 + i)}{r}' for i in a['usati'])
        scrivi_riga(ws, r, [a['codice'], a['descrizione']] + a['serie'] + [f'=AVERAGE({celle})'], {3 + len(mesi): '#,##0.0'})
        for i in range(len(mesi) - MESI_MEDIA, len(mesi)):
            if a['serie'][i] is not None and i not in a['usati']:
                ws.cell(r, 3 + i).fill = ARANCIO
    wb.save(percorso)


def main():
    if len(sys.argv) != 3:
        errore('uso: python riordino.py dati.xlsx proposta.xlsx')
    if sys.argv[1] == sys.argv[2]:
        errore('il file della proposta deve avere un nome diverso da quello dei dati.')
    articoli, vendite, mesi, fornitori = leggi(sys.argv[1])
    attivi, fermi, controllare = analizza(articoli, vendite, mesi, fornitori)
    scrivi(sys.argv[2], attivi, fermi, controllare, mesi, fornitori, len(articoli))
    print(f'Articoli letti: {len(articoli)}. In proposta: {len(attivi)}, fermi: {len(fermi)}, da controllare: {len(controllare)}.')
    print(f'Creato {sys.argv[2]}')


if __name__ == '__main__':
    main()
