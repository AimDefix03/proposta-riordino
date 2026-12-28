"""Verifica sul passato: la proposta di riordino avrebbe funzionato il mese scorso?

Uso:   python verifica_passato.py dati.xlsx verifica.xlsx

Nasconde allo script l'ultimo mese di vendite, gli fa proporre l'ordine e lo confronta con le vendite
vere di quel mese e con l'ordine fatto a mano. Al file dei dati serve un foglio in più:
  Prova   Codice, Giacenza iniziale (a inizio dell'ultimo mese), Ordinato (a mano, a inizio mese)

La "quantità ideale" è quella che la stessa regola darebbe conoscendo già le vendite vere. Un ordine è
"Giusto" se se ne discosta al massimo del 20% del fabbisogno (o di una confezione).
"""
import sys

from openpyxl import Workbook, load_workbook

from riordino import (GIALLO, analizza, codice_testo, e_numero, errore, foglio, leggi, posizioni, quantita, righe,
                      scrivi_riga)

COL_PROVA = {'codice': 'Codice', 'giacenza': 'Giacenza iniziale', 'ordinato': 'Ordinato'}
TOLLERANZA = 0.20


def esito(ordinato, vendita_reale, giacenza, f, tolleranza=TOLLERANZA):
    fabbisogno = vendita_reale / 30 * (f['copertura'] + f['consegna'] + f['scorta'])
    ideale = max(0, fabbisogno - giacenza)
    if abs(ordinato - ideale) <= max(f['multiplo'], tolleranza * fabbisogno) + 1e-9:
        return 'Giusto'
    return 'Poco' if ordinato < ideale else 'Troppo'


def leggi_prova(percorso):
    testata, dati = righe(load_workbook(percorso, data_only=True), 'Prova')
    p = posizioni(testata, COL_PROVA, 'Prova')
    return {codice_testo(r[p['codice']]): (r[p['giacenza']], r[p['ordinato']]) for r in dati}


def confronta(articoli, vendite, mesi, fornitori, prova):
    """Restituisce le righe confrontabili e i codici saltati con il motivo."""
    passato = {c: serie[:-1] for c, serie in vendite.items()}
    di_allora = [{**a, 'giacenza': prova.get(a['codice'], (None, None))[0]} for a in articoli]
    attivi, fermi, controllare = analizza(di_allora, passato, mesi[:-1], fornitori)
    risultati, saltati = [], [(a['codice'], a['motivo']) for a in controllare]
    for a in attivi + fermi:
        reale, ordinato = vendite[a['codice']][-1], prova[a['codice']][1]
        if reale is None or not e_numero(ordinato):
            saltati.append((a['codice'], 'Manca la vendita vera del mese o la quantità ordinata'))
            continue
        f, prevista = fornitori[a['fornitore']], a.get('media', 0)
        proposta = quantita(prevista, a['giacenza'], f)
        risultati.append({**a, 'prevista': prevista, 'reale': reale, 'proposta': proposta, 'ordinato': ordinato, 'f': f,
                          'esito_script': esito(proposta, reale, a['giacenza'], f),
                          'esito_mano': esito(ordinato, reale, a['giacenza'], f)})
    return risultati, saltati


def scrivi_verifica(percorso, risultati, saltati, mese):
    wb = Workbook()
    wb.remove(wb.active)
    fine = 4 + len(risultati)
    ws = foglio(wb, 'Risultato', f'Verifica su {mese}: proposta dello script e ordine fatto a mano',
                'Giusto = vicino alla quantità che la regola darebbe conoscendo già le vendite vere.',
                ['', 'Script', 'A mano'], [44, 14, 14])
    for r, nome in enumerate(('Giusto', 'Poco', 'Troppo'), 5):
        scrivi_riga(ws, r, [f'Articoli con ordine: {nome.lower()}', f'=COUNTIF(Dettaglio!$L$5:$L${fine},"{nome}")',
                            f'=COUNTIF(Dettaglio!$M$5:$M${fine},"{nome}")'], {2: '0', 3: '0'})
    scrivi_riga(ws, 8, ['Percentuale di ordini giusti', '=IF(SUM(B5:B7)=0,0,B5/SUM(B5:B7))', '=IF(SUM(C5:C7)=0,0,C5/SUM(C5:C7))'],
                {2: '0%', 3: '0%'})
    scrivi_riga(ws, 9, ['Pezzi ordinati', f'=SUM(Dettaglio!$J$5:$J${fine})', f'=SUM(Dettaglio!$K$5:$K${fine})'],
                {2: '#,##0', 3: '#,##0'})
    scrivi_riga(ws, 10, ['Errore medio sulla vendita prevista',
                         f'=IF(SUM(Dettaglio!$F$5:$F${fine})=0,0,SUMPRODUCT(ABS(Dettaglio!$E$5:$E${fine}-Dettaglio!$F$5:$F${fine}))'
                         f'/SUM(Dettaglio!$F$5:$F${fine}))'], {2: '0%'})
    scrivi_riga(ws, 12, ['Tolleranza (modificabile)', TOLLERANZA], {2: '0%'})
    ws['B12'].fill = GIALLO
    ws['A14'] = f'Articoli confrontati: {len(risultati)}. Saltati: {len(saltati)} (vedi il foglio dedicato).'
    ws['A15'] = 'Se un articolo è rimasto esaurito nel mese, le vendite vere sono più basse della richiesta reale.'

    ws = foglio(wb, 'Dettaglio', 'Confronto articolo per articolo', 'Le ultime due colonne si aggiornano se cambi la tolleranza.',
                ['Fornitore', 'Codice', 'Descrizione', 'Giacenza iniziale', 'Vendita prevista', 'Vendita vera', 'Giorni da coprire',
                 'Multiplo', 'Quantità ideale', 'Proposta script', 'Ordine a mano', 'Esito script', 'Esito a mano'],
                [18, 10, 30, 11, 11, 11, 11, 10, 11, 11, 11, 11, 11])
    for r, a in enumerate(sorted(risultati, key=lambda a: (a['esito_script'] == 'Giusto', a['fornitore'], a['codice'])), 5):
        def formula(c):
            return (f'=IF(ABS({c}{r}-I{r})<=MAX(H{r},Risultato!$B$12*F{r}/30*G{r})+0.000001,"Giusto",IF({c}{r}<I{r},"Poco","Troppo"))')
        scrivi_riga(ws, r, [a['fornitore'], a['codice'], a['descrizione'], a['giacenza'], a['prevista'], a['reale'],
                            a['f']['copertura'] + a['f']['consegna'] + a['f']['scorta'], a['f']['multiplo'],
                            f'=MAX(0,F{r}/30*G{r}-D{r})', a['proposta'], a['ordinato'], formula('J'), formula('K')],
                    {4: '#,##0', 5: '#,##0.0', 6: '#,##0', 9: '#,##0.0', 10: '#,##0', 11: '#,##0'})
    ws.freeze_panes = 'D5'
    ws.auto_filter.ref = f'A4:M{max(fine, 5)}'

    ws = foglio(wb, 'Saltati', 'Articoli non confrontati', 'Dati mancanti o da correggere.', ['Codice', 'Motivo'], [12, 70])
    for r, riga in enumerate(sorted(saltati), 5):
        scrivi_riga(ws, r, list(riga))
    wb.save(percorso)


def main():
    if len(sys.argv) != 3 or sys.argv[1] == sys.argv[2]:
        errore('uso: python verifica_passato.py dati.xlsx verifica.xlsx')
    articoli, vendite, mesi, fornitori = leggi(sys.argv[1])
    if len(mesi) < 4:
        errore('per la verifica servono almeno 4 mesi di vendite.')
    risultati, saltati = confronta(articoli, vendite, mesi, fornitori, leggi_prova(sys.argv[1]))
    if not risultati:
        errore('nessun articolo confrontabile: controlla il foglio "Prova".')
    scrivi_verifica(sys.argv[2], risultati, saltati, mesi[-1])
    n = len(risultati)
    for nome, chiave in (('Script', 'esito_script'), ('A mano', 'esito_mano')):
        giusti = sum(a[chiave] == 'Giusto' for a in risultati)
        print(f'{nome}: {giusti} ordini giusti su {n} ({giusti / n:.0%})')
    print(f'Saltati: {len(saltati)}. Creato {sys.argv[2]}')


if __name__ == '__main__':
    main()
