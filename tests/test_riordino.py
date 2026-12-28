import shutil
import subprocess
from pathlib import Path

import pytest
from openpyxl import Workbook, load_workbook

import riordino
import verifica_passato

MESI = ['giu', 'lug', 'ago', 'set', 'ott', 'nov']
FORNITORI = {'Alfa': {'copertura': 30, 'consegna': 5, 'scorta': 5, 'multiplo': 10}}


def articolo(codice='A1', giacenza=10, fornitore='Alfa', escluso=''):
    return {'codice': codice, 'descrizione': 'Prova', 'fornitore': fornitore, 'giacenza': giacenza,'escluso':escluso}


def analizza(serie, giacenza=10, **altro):
    return riordino.analizza([articolo(giacenza=giacenza, **altro)], {'A1': serie}, MESI, FORNITORI)


@pytest.mark.parametrize('media, giacenza, attesa', [
    (30, 10, 30),     # 1 al giorno x 40 giorni - 10 = 30
    (30, 9, 40),      # 31 pezzi: si arrotonda alla confezione da 10
    (30, 40, 0),      # il magazzino basta esattamente
    (30, 500, 0),     # mai quantità negative
])
def test_quantita(media, giacenza, attesa):
    assert riordino.quantita(media, giacenza, FORNITORI['Alfa']) == attesa


def test_media_sugli_ultimi_tre_mesi():
    attivi, _, _ = analizza([90, 90, 90, 30, 33, 27])
    assert attivi[0]['media'] == 30


def test_un_solo_grosso_ordine_non_gonfia_la_media():
    attivi, _, _ = analizza([40, 42, 38, 40, 200, 40])
    assert attivi[0]['media'] == 40
    assert 'picco' in attivi[0]['note']


def test_una_crescita_vera_non_viene_esclusa():
    attivi, _, _ = analizza([10, 10, 10, 40, 45, 50])
    assert attivi[0]['media'] == 45
    assert 'crescita' in attivi[0]['note']


def test_articolo_nuovo_usa_solo_i_mesi_disponibili():
    attivi, _, _ = analizza([None, None, None, None, 20, 30])
    assert attivi[0]['media'] == 25
    assert 'nuovo' in attivi[0]['note']


def test_articolo_fermo_non_si_riordina():
    attivi, fermi, controllare = analizza([5, 3, 0, 0, 0, 0], giacenza=12)
    assert (len(attivi), len(fermi), len(controllare)) == (0, 1, 0)


def test_esaurito_da_mesi_non_e_un_articolo_fermo():
    _, fermi, controllare = analizza([12, 15, 9, 0, 0, 0], giacenza=0)
    assert not fermi and 'Esaurito' in controllare[0]['motivo']


@pytest.mark.parametrize('modifica, motivo', [
    ({'giacenza': -4}, 'negativa'), ({'giacenza': None}, 'mancante'), ({'fornitore': 'Alfaa'}, 'Fornitore')])
def test_dati_sbagliati_vanno_controllati(modifica, motivo):
    attivi, _, controllare = analizza([30] * 6, **modifica)
    assert not attivi and motivo in controllare[0]['motivo']


def test_nessun_articolo_sparisce():
    articoli = [articolo('A1'), articolo('A2'), articolo('A2'), articolo('A3', giacenza=-1)]
    vendite = {c: [30] * 6 for c in ('A1', 'A2', 'A3', 'SOLO_VENDITE')}
    attivi, fermi, controllare = riordino.analizza(articoli, vendite, MESI, FORNITORI)
    assert len(attivi) + len(fermi) + len(controllare) == len(articoli) + 1


def test_i_piu_urgenti_sono_in_cima():
    articoli = [articolo('A1', 30), articolo('A2', 0), articolo('A3', 8)]
    attivi, _, _ = riordino.analizza(articoli, {c: [30] * 6 for c in ('A1', 'A2', 'A3')}, MESI, FORNITORI)
    assert [a['codice'] for a in attivi] == ['A2', 'A3', 'A1']


def test_codici_numerici_e_zeri_iniziali():
    assert riordino.codice_testo(1234.0) == '1234'
    assert riordino.codice_testo('00123') == '00123'


def test_colonna_mancante_da_un_errore_chiaro(tmp_path):
    wb = Workbook()
    wb.active.title = 'Fornitori'
    wb.active.append(['Fornitore', 'Copertura (giorni)'])
    wb.save(tmp_path / 'dati.xlsx')
    with pytest.raises(SystemExit, match='Consegna'):
        riordino.leggi(tmp_path / 'dati.xlsx')


# Vendita vera 30 al mese, giacenza 0: ideale 40, tolleranza una confezione (10 pezzi)
@pytest.mark.parametrize('ordinato, atteso', [(40, 'Giusto'), (30, 'Giusto'), (50, 'Giusto'), (20, 'Poco'), (60, 'Troppo')])
def test_esito_della_verifica(ordinato, atteso):
    assert verifica_passato.esito(ordinato, 30, 0, FORNITORI['Alfa']) == atteso


def test_la_verifica_non_guarda_il_mese_da_prevedere():
    def proposta(ultimo_mese):
        risultati, _ = verifica_passato.confronta([articolo()], {'A1': [30, 30, 30, 30, 30, ultimo_mese]}, MESI, FORNITORI,
                                                  {'A1': (10, 30)})
        return risultati[0]['proposta']
    assert proposta(5) == proposta(500) == 30


@pytest.mark.skipif(not shutil.which('soffice'), reason='serve LibreOffice per calcolare le formule')
def test_le_formule_di_excel_danno_le_stesse_quantita(tmp_path):
    dati = Path(__file__).parent.parent / 'esempi' / 'dati_demo.xlsx'
    articoli, vendite, mesi, fornitori = riordino.leggi(dati)
    attivi, fermi, controllare = riordino.analizza(articoli, vendite, mesi, fornitori)
    riordino.scrivi(tmp_path / 'p.xlsx', attivi, fermi, controllare, mesi, fornitori, len(articoli))
    subprocess.run(['soffice', '--headless', '--convert-to', 'xlsx', '--outdir', tmp_path / 'calcolato', tmp_path / 'p.xlsx'],
                   check=True, capture_output=True)
    ws = load_workbook(tmp_path / 'calcolato' / 'p.xlsx', data_only=True)['Proposta']
    lette = {r[1]: r[7] for r in ws.iter_rows(min_row=5, values_only=True) if r[1]}
    assert lette == {a['codice']: riordino.quantita(a['media'], a['giacenza'], fornitori[a['fornitore']]) for a in attivi}
def test_articolo_escluso_non_si_riordina():
    attivi, _, controllare = analizza([30] * 6, escluso='sì')
    assert not attivi
    assert controllare[0]['motivo'] == 'Non riordinare'