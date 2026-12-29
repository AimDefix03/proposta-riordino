# Proposta di riordino

Legge giacenze e vendite mensili e prepara un file Excel con gli articoli da riordinare, le quantità e l'urgenza.

![Proposta d'ordine con i dati di esempio](esempi/schermata.png)

## Il problema

In un'azienda di distribuzione i riordini si preparano spesso incrociando a mano gli export del gestionale: giacenze da una
parte, vendite dall'altra. Con centinaia di articoli è lento, e un solo mese anomalo basta a far comprare merce che resta ferma.

## La regola

> **Da ordinare = vendita al giorno × (copertura + consegna + scorta) − giacenza**, arrotondata alle confezioni

Copertura, consegna e scorta sono in giorni e si impostano per ogni fornitore: un marchio veloce si riordina ogni due
settimane, uno lento ogni due mesi.

## Scelte

| Caso | Cosa succede | Perché |
|---|---|---|
| Un mese gonfiato da un solo grosso ordine | Escluso dalla media e segnalato | Il confronto è con la mediana: la media sarebbe già alterata dal picco |
| Vendite in crescita da più mesi | Non escluse, segnalate | La richiesta sta salendo e la media deve tenerne conto |
| Mese in corso | Non va inserito | È incompleto e abbasserebbe la media |
| Articolo esaurito | Segnalato | Le vendite sono basse perché mancava la merce, non la richiesta |
| Articolo con "sì" nella colonna facoltativa `Non riordinare` | Fuori dalla proposta, elencato a parte | Un prodotto fuori catalogo non va ricomprato, anche se si vendeva bene |
| Dati incoerenti (giacenza negativa, codice doppio) | Fuori dalla proposta, elencati con il motivo | Così si possono correggere nel gestionale |

Nel file Excel ci sono le formule: cambiando i giorni di un fornitore le quantità si aggiornano. La decisione
finale resta a chi ordina.

## Uso

Serve Python 3.9 o superiore.

```bash
python3 -m venv .venv
source .venv/bin/activate          # su Windows: .venv\Scripts\activate
pip install -r requirements.txt
python riordino.py esempi/dati_demo.xlsx proposta.xlsx
```

Il formato dei dati è quello di `esempi/dati_demo.xlsx`: fogli `Articoli`, `Vendite` e `Fornitori`. Nel foglio
`Articoli` si può aggiungere la colonna `Non riordinare`. Se le colonne del
gestionale hanno altri nomi, si cambiano in cima a `riordino.py`.

## Verifica sul passato

```bash
python verifica_passato.py esempi/dati_demo.xlsx verifica.xlsx
```

Nasconde l'ultimo mese di vendite, calcola la proposta e la confronta con quello che è stato venduto davvero e con l'ordine
fatto a mano. Dice in quanti casi la quantità era giusta, scarsa o eccessiva.

Il metro di giudizio è la regola stessa applicata alle vendite vere: misura quanto è buona la previsione, non se copertura e
scorta sono state scelte bene.

## Test

```bash
pip install -r requirements-dev.txt
python -m pytest
```

Un test confronta le formule di Excel con lo stesso calcolo in Python (richiede LibreOffice, altrimenti viene saltato).

## Limiti

- Non considera stagionalità e promozioni.
- Non conta la merce già ordinata e non ancora arrivata: è pensato per chi ordina a consegna ricevuta.
- Non si collega al gestionale e non invia ordini.

## Dati

Negozio, fornitori, vendite e ordini in `esempi/` sono inventati, quindi i risultati della verifica dimostrativa non hanno
valore statistico. Il file `.gitignore` impedisce di caricare per errore file Excel e CSV reali.

## Autore

Giovanni De Filippo
