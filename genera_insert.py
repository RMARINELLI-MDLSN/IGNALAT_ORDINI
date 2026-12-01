#!/usr/bin/env python3
"""Genera SQL per SQL Server da CSV (; , o tab) o Excel .xlsx.

Uso:
  python genera_insert.py ordini.csv -o sql_generati
  python genera_insert.py ordini.xlsx --foglio Foglio1

Tabella ordini predefinita: dbo.ORDINI; usare --tabella per cambiarla.
Solo per .xlsx: python -m pip install openpyxl
Non si connette al database e non esegue SQL. Crea un file per ordine: <cartella output>/<COD_CICLO>/<ORDINE>.sql.
La cartella output predefinita è quella del CSV/Excel; -o indica una cartella.
Genera anche esegui_tutti.sql con tutte le query incorporate in ordine CSV.
Aprirlo in SSMS sul database desiderato: non richiede modalità SQLCMD né
accesso ai singoli file. I blocchi ordine sono separati da GO; in caso di
errore SSMS può proseguire con i blocchi successivi. Non esiste rollback globale.
I file omonimi vengono sovrascritti dopo la validazione di tutto il file input.
QTA alimenta QTA_RICHIESTA, QTA_LANCIATA, QTA_VERSATA e QTA_COMPLETATA.
Gli altri campi assenti
mantengono i valori espliciti del modello (non i DEFAULT del database).
DATA_FINE non viene letta dal CSV: viene calcolata da DATA_INIZIO aggiungendo
TEFF_LAVORO e TEFF_SETUP (ore decimali) e SECONDI (secondi anche frazionari).
La durata totale viene arrotondata al millisecondo, senza arrotondare i singoli tempi.
Le colonne aggiuntive richieste sono CENTRO, MACCHINA, TEFF_LAVORO, TEFF_SETUP
e SECONDI (non usare durate HH:MM:SS), oltre a OPERATORE per gli eventi.
Per ogni ordine viene generato anche un
task in dbo.TASKS: TASK = ORDINE + '10', QTA_RICHIESTA = QTA.
I tempi vengono copiati nelle rispettive colonne MAC e MAN.
Le date del task vengono dall'ordine; DATA_UPD resta NULL come nel modello.
MACCHINA e MACCHINA_ASSEGNATA vengono entrambe dalla colonna MACCHINA;
CICLI_CONTATI resta 15 e QTA_CONTATA resta 0. Altre colonne CSV sono ignorate.
Viene generata anche una INSERT in dbo.Operazioni: OPERAZIONE e SEQUENZA = 10,
ID_OPER = TASK, CENTRO_ASSEGNATO e CENTRO_REALE = CENTRO del CSV.
QTA_RICHIESTA e QTA_COMPLETATA = QTA; macchina e tempi sono quelli del task.
Le date vengono dall'ordine; DATA_UPD = DATA_FINE, DATA_EMISSIONE resta NULL.
UTENTE_UPD dell'operazione resta WS, come nel modello fornito.
Infine viene generata una INSERT in dbo.jobset, collegata a ordine, task e
operazione: QTA_COMPLETATA e QTA_RICHIESTA = QTA, tempi effettivi dal task.
Gli altri valori seguono il modello jobset, inclusa SEQUENZA = 0.
In dbo.eventi vengono aggiunte dieci INSERT: OPNS, CLSS, OPN, UPD, CLS
per MAC e OPE. OPERATORE deriva dalla colonna OPERATORE del CSV e valorizza
anche OGGETTO degli eventi OPE; UTENTE deriva da UTENTE_UPD.
OPNS = DATA_INIZIO; CLSS = OPNS + TEFF_SETUP; OPN = CLSS + SECONDI;
UPD = OPN + TEFF_LAVORO - 6 secondi; CLS = DATA_FINE = UPD + 6 secondi.
QTA_COMPLETATA e QTA_CONTATA degli UPD derivano da QTA; gli altri eventi
mantengono le quantità del modello. ID_OPER degli eventi resta NULL.
Si aggiungono quattro eventi MAC con TASK = 'stato': WSET = OPNS, SET = CLSS,
WORK = OPN, IDLE = CLS. Gli eventi di stato riutilizzano FSERIAL del rispettivo
evento MAC, catturato tramite OUTPUT INSERTED durante la INSERT originale.
Per OPNS, CLSS, OPN, UPD e CLS, ogni INSERT MAC calcola sul DB il massimo
numerico corrente + 1, partendo da 1 se assente. La successiva INSERT OPE
riutilizza il seriale MAC dello stesso evento: cinque nuovi seriali per ordine.
NULL e valori non convertibili in bigint sono ignorati. Il numero è scritto
come testo con almeno sei cifre e zeri iniziali (000187 -> 000188).
Oltre sei cifre non viene troncato. Richiede SQL Server 2012+ (TRY_CONVERT).
La lettura del massimo blocca la tabella fino alla fine della INSERT per
serializzare le assegnazioni concorrenti effettuate con questa stessa logica.
SITUAZIONI: tre intervalli per MAC e tre per OPE:
OPNS -> CLSS (WSET, SETUP = TEFF_SETUP), OPN -> UPD (WORK), UPD -> CLS (WORK).
LAVORO è la durata in ore decimali arrotondata a cinque cifre.
DATA è il giorno di DATA_INIZIO a mezzanotte. QTA_RICHIESTA = QTA in tutte
le righe; QTA_COMPLETATA e QTA_CONTATA = QTA solo nella seconda riga.
CDCMACCHINA e CENTRO_COSTO derivano dalla colonna obbligatoria CDCMACCHINA.
FINSDATE = DATA + 3 giorni, alle ore 01:00:00.
PROGRESSIVO è condiviso tra MAC e OPE per gli stessi TIPO, ORA_INIZIO e
ORA_FINE. La riga MAC usa il massimo + 1 tra macchina e operatore nella stessa
DATA; la riga OPE riutilizza il progressivo catturato per quell’intervallo.
La lettura usa TABLOCKX/HOLDLOCK per serializzare le assegnazioni concorrenti.
MOVIMENTI: una riga per ordine, DATA e DATA_INS = ORA_EVENTO di UPD;
FSERIAL riutilizza il seriale UPD condiviso da MAC e OPE. UTENTE_UPD,
PART_NUMBER, ORDINE e QUANTITA derivano dal CSV (QUANTITA = QTA).
Gli altri valori seguono il modello, inclusi ALT_PART_NUMBER, LOTTO e COMMESSA = '0'.
CIC_POLIV usa il flusso ordinario, inclusi UPD e MOVIMENTI.
Per CIC_POLIV: LITRI_RICHIESTI -> QTA_LANCIATA e QTA_RICHIESTA;
RESA -> CODICE01, mantenuta come percentuale intera (60 resta '60').
QTA_COMPLETATA e QTA_VERSATA = LITRI_RICHIESTI * RESA / 100.
QTA non è richiesta né utilizzata per CIC_POLIV; resta obbligatoria negli altri cicli.
Le quantità derivate alimentano anche le altre tabelle secondo i mapping esistenti.
Ogni riga ordinaria produce venticinque INSERT, senza eseguirle.
Eccezione COD_CICLO = CIC_BARR (confronto senza distinzione maiuscole):
N_INGRESSI e N_USCITE sono obbligatori e vanno in TASKS.FVALUE01/FVALUE02.
Nessun evento UPD, nessuna sottrazione di 6 secondi, nessun MOVIMENTI.
SITUAZIONI ha solo WSET (OPNS -> CLSS) e WORK (OPN -> CLS) per MAC/OPE.
I cicli CIC_BARR producono venti INSERT per ordine.
CIC_CISTERNA: niente UPD/MOVIMENTI e lavoro continuo OPN -> CLS.
Temperature1..5 (intestazioni TEMPERATURA1..5) alimentano FNVALUE01..05
in FPROCESSDATA: campioni simulati ogni secondo da OPN, inclusivo, fino a CLS
senza oltrepassarlo. Se CLS non è sulla griglia di un secondo non viene aggiunto
un campione frazionario finale. Variazione predefinita +/-0.5, due decimali,
configurabile con --variazione-temperatura. Stesso ordine => stessi campioni.
Il primo campione coincide con le temperature di base arrotondate a due decimali.
FOBJECT e FMACHINE = macchina; FBATCH = task; FOBJTYPE=MAC, FCHANNEL=HIST,
FSTATUS=REL, FROW=0; gli altri campi FPROCESSDATA sono NULL come nel modello.
CIC_FIL3611 e CIC_FIL1507 seguono lo stesso flusso di CIC_CISTERNA e richiedono solo
TEMPERATURA1 e TEMPERATURA2. FNVALUE01 mantiene esattamente Temperatura1;
FNVALUE02 oscilla entro +/-0.2 (o il limite --variazione-temperatura se minore),
con due decimali. FNVALUE03..100 restano NULL.
Le temperature simulate non sono misurazioni reali.
"""

import argparse
import random
import csv
import re
import sys
from datetime import date, datetime, timedelta
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path


COLUMNS = """ORDINE ALT_CICLO AZIENDA C_ESTERNO C_FIX_MAC C_FIX_MAN C_MACCHINA C_MANODOPERA C_MATERIALE C_RECUPERO CARATTERISTICA1 CARATTERISTICA2 CARATTERISTICA3 CARATTERISTICA4 CARATTERISTICA5 CARATTERISTICA6 CARATTERISTICA7 CARATTERISTICA8 CARATTERISTICA9 CARATTERISTICA10 CAUSALE CEFF_ESTERNO CEFF_FIX_MAC CEFF_FIX_MAN CEFF_MACCHINA CEFF_MANODOPERA CEFF_MATERIALE CLASSE CLAV_CRITICO CLIENTE CMAT_CRITICO COD_CICLO CODICE01 CODICE02 CODICE03 CODICE04 CODICE05 CODICE06 CODICE07 CODICE08 CODICE09 CODICE10 COMMESSA DATA_EMISSIONE DATA_FINE DATA_FINE_PROG DATA_INIZ_PROG DATA_INIZIO DATA_INS DATA_UPD DESCRIZIONE DESCRIZIONE01 DESCRIZIONE02 DESCRIZIONE03 DESCRIZIONE04 DESCRIZIONE05 VALORE06 VALORE07 VALORE08 VALORE09 VALORE10 FALTPNUMB FEXTORDER FPLDUEDATE FPLSTDATE FRQDUEDATE FRQSTDATE GG_RITARDO LOCK_PLAN LOTTO MAGAZZINO MODIFICATO PART_NUMBER PRIORITA QTA_COMPLETATA QTA_LANCIATA QTA_RICHIESTA QTA_VERSATA QUANTITA1 QUANTITA2 QUANTITA3 QUANTITA4 REPARTO RIFERIMENTO STAMPATO STATO STATO_CAPACITA STATO_MATERIALI STATO_RITARDI TIPO UTENTE_UPD VALORE01 VALORE02 VALORE03 VALORE04 VALORE05 FPLANNED FLASTPLANDATE FLASTPLANUSER ATTIVO FFCNTPART FPROGRAM DATA_DOC FRFSTDATE FRFDUEDATE CEFF_INDIRECT C_INDIRECT ECCNETTYPE ECCNETQTY ECCNETDT FEXPORTDATE FQUALITY FWBS FMNGSTATUS FGENCOMM FRELDATE FPLSTMINDATE FPLLEADTIME FNATTACHMENT FNDESCS DATA01 DATA02 DATA03 DATA04 DATA05 DATA06 DATA07 DATA08 DATA09 DATA10 FBEPRODQTY FNOTE FHASALT FPERCSALEABILITY FSALEABILITYDATE FPNUMBPHASE FSOURCEORDER FSOURCEOPERATN FPNUMBBUF FALTPNUMBBUF FPSTATUSALERT FCLOSINGEXPDATE PWR_SETUP PWR_WORK EFF_PWR_SETUP EFF_PWR_WORK EFF_PWR_IDLE FAVOIDRSTPRIO""".split()

DEFAULTS = dict.fromkeys(COLUMNS)
DEFAULTS.update({
    'ORDINE': '260309', 'ALT_CICLO': 0, 'COD_CICLO': 'CIC_TERM176',
    'DESCRIZIONE': 'Vaschetta  250G termosigill176', 'FALTPNUMB': '0',
    'MODIFICATO': 'S', 'PART_NUMBER': '0', 'PRIORITA': 0,
    'QTA_COMPLETATA': Decimal('15.00000'), 'QTA_LANCIATA': Decimal('200.00000'),
    'QTA_RICHIESTA': Decimal('200.00000'), 'QTA_VERSATA': Decimal('15.00000'),
    'REPARTO': 'REP_1', 'STAMPATO': 'N', 'STATO': 'COM', 'TIPO': 'MAKE',
    'UTENTE_UPD': 'ADMIN', 'FPLANNED': 'N', 'ATTIVO': 'Y',
    'FPLLEADTIME': 0, 'FNATTACHMENT': 0, 'FNDESCS': 0,
    'FHASALT': 0, 'FALTPNUMBBUF': '0', 'FAVOIDRSTPRIO': 'N',
})
for field in ('QUANTITA1 QUANTITA2 QUANTITA3 QUANTITA4 '
              'VALORE01 VALORE02 VALORE03 VALORE04 VALORE05').split():
    DEFAULTS[field] = Decimal('0.00000')

REQUIRED = ('PART_NUMBER ORDINE COD_CICLO DATA_EMISSIONE DATA_INIZIO '
            'DESCRIZIONE REPARTO UTENTE_UPD TEFF_LAVORO TEFF_SETUP SECONDI MACCHINA CENTRO OPERATORE CDCMACCHINA').split()
TEXT_FIELDS = 'PART_NUMBER ORDINE COD_CICLO DESCRIZIONE REPARTO UTENTE_UPD'.split()

TASK_COLUMNS = """TASK CEFF_ESTERNO CEFF_FIX_MAC CEFF_FIX_MAN CEFF_MACCHINA CEFF_MANODOPERA CICLI_CONTATI CRITICO DATA_FINE DATA_FINE_PROG DATA_INIZ_PROG DATA_INIZIO DATA_INS DATA_UPD DESCRIZIONE INIZIO_MATRICOLE MACCHINA MACCHINA_ASSEGNATA MODIFICATO NUM_OPERAI_LAVORO NUM_OPERAI_SETUP POSIZIONE PRIORITA PROGRAMMA QTA_CICLO QTA_CONTATA QTA_SCARTATA STAMPATO STATO TEFF_GIUST_MAC TEFF_GIUST_MAN TEFF_LAVORO_MAC TEFF_LAVORO_MAN TEFF_SETUP_MAC TEFF_SETUP_MAN TIPO TOT_LAVORO_MAC TOT_LAVORO_MAN TOT_SETUP_MAC TOT_SETUP_MAN TOT_SUPPL_MAC TOT_SUPPL_MAN UTENTE_UPD FFIXSTDATE FFIXDUEDATE FNOTE FCAPSTATE FMATSTATE FLATESTATE FCODE01 FCODE02 FCODE03 FCODE04 FCODE05 FVALUE01 FVALUE02 FVALUE03 FVALUE04 FVALUE05 CEFF_INDIRECT FPRGDATE FMNGSTATUS FRESNOTAVAILABLE FRESCONFLICT FLOCKPLAN FPRDUESETDATE FGROUPTYPE FNATTACHMENT QTA_CONTATA_SCARTI FNDESCS FPERCADVANCEMENT FREFTYPE FREFERENCE CICLI_CONTATI_SCARTI QTA_RICHIESTA FSQPREVDTPRG FSQNEXTDTPRG FSQPREVMAC FSQNEXTMAC FSQPREVSTS FSQNEXTSTS FSQPREVTSK FSQNEXTTSK FSQPREVHOURS FSQNEXTHOURS FCODE06 FCODE07 FCODE08 FCODE09 FCODE10 FVALUE06 FVALUE07 FVALUE08 FVALUE09 FVALUE10 FTIMECHANGEDBYUSER FFORCEDTOTALMACWORKTIME FPARTPROGRAM FPARTPROGRAMQTY EFF_PWR_SETUP EFF_PWR_WORK EFF_PWR_IDLE CEFF_PWR_SETUP CEFF_PWR_WORK CEFF_PWR_IDLE""".split()
TASK_DEFAULTS = dict.fromkeys(TASK_COLUMNS)
for field in ('CEFF_ESTERNO CEFF_FIX_MAC CEFF_FIX_MAN CEFF_MACCHINA '
              'CEFF_MANODOPERA QTA_CICLO QTA_CONTATA TEFF_GIUST_MAC TEFF_GIUST_MAN '
              'TOT_LAVORO_MAC TOT_LAVORO_MAN TOT_SETUP_MAC TOT_SETUP_MAN '
              'TOT_SUPPL_MAC TOT_SUPPL_MAN CEFF_INDIRECT CICLI_CONTATI_SCARTI').split():
    TASK_DEFAULTS[field] = Decimal('0.00000')
TASK_DEFAULTS.update({
    'CICLI_CONTATI': Decimal('15.00000'), 'CRITICO': 'N',
    'NUM_OPERAI_LAVORO': Decimal('0.00'), 'NUM_OPERAI_SETUP': Decimal('0.00'),
    'STAMPATO': 'N', 'STATO': 'COM', 'TIPO': 'WRK', 'FLOCKPLAN': 'N',
    'FNATTACHMENT': 0, 'FNDESCS': 0,
})


def is_barrier(order):
    return str(order['COD_CICLO']).strip().upper() == 'CIC_BARR'


def is_cistern(order):
    return str(order['COD_CICLO']).strip().upper() == 'CIC_CISTERNA'


def is_filatrice(order):
    return str(order['COD_CICLO']).strip().upper() in ('CIC_FIL3611', 'CIC_FIL1507')


def has_process_data(order):
    return is_cistern(order) or is_filatrice(order)


def without_upd(order):
    return is_barrier(order) or has_process_data(order)


def build_task(row, order):
    task = TASK_DEFAULTS.copy()
    if is_barrier(order):
        task['FVALUE01'] = read_duration(row, 'N_INGRESSI')
        task['FVALUE02'] = read_duration(row, 'N_USCITE')
    if blank(row.get('MACCHINA')):
        raise ValueError('Campo obbligatorio vuoto: MACCHINA')
    task['MACCHINA'] = task['MACCHINA_ASSEGNATA'] = str(row['MACCHINA'])
    task['TASK'] = order['ORDINE'] + '10'
    task['QTA_RICHIESTA'] = order['QTA_RICHIESTA']
    for field in ('DATA_FINE', 'DATA_FINE_PROG', 'DATA_INIZ_PROG',
                  'DATA_INIZIO', 'DATA_INS', 'UTENTE_UPD'):
        task[field] = order[field]
    for source in ('TEFF_LAVORO', 'TEFF_SETUP'):
        value = read_duration(row, source)
        task[source + '_MAC'] = task[source + '_MAN'] = value
    return task


OP_COLUMNS = """ORDINE OPERAZIONE C_ESTERNO C_FIX_MAC C_FIX_MAN C_MACCHINA C_MANODOPERA CAUSALE CEFF_ESTERNO CEFF_FIX_MAC CEFF_FIX_MAN CEFF_MACCHINA CEFF_MANODOPERA CENTRO_ASSEGNATO CENTRO_REALE CENTRO_SUCCESSIVO CODICE01 CODICE02 CODICE03 CODICE04 CODICE05 CRITICA DATA_DOC DATA_EMISSIONE DATA_FINE DATA_FINE_PROG DATA_INIZ_PROG DATA_INIZIO DATA_INS DATA_UPD DESCRIZIONE DESCRIZIONE01 DESCRIZIONE02 DESCRIZIONE03 DESCRIZIONE04 DESCRIZIONE05 FASE FPLDUEDATE FPLSTDATE ID_OPER LOCALE LOCK_PLAN LOTTO MACCHINA_ASSEGNATA MODIFICATA NUM_OPERAI_LAVORO NUM_OPERAI_SETUP NUM_SPLIT PRIORITA QTA_BASE QTA_CICLO QTA_CODA QTA_COMPLETATA QTA_IMPIEGO QTA_PRELEVATA QTA_RECUPERATA QTA_RICHIESTA QTA_SCARTATA QTA_SOSPESA QUANTITA1 QUANTITA2 QUANTITA3 QUANTITA4 RESPONSABILE RIFERIMENTO SEQUENZA SPECIFICA STAMPATA STATO STATO_CAPACITA T_LAVORO_MAC T_LAVORO_MAN T_PREVENTIVO T_SETUP_MAC T_SETUP_MAN TEFF_GIUST_MAC TEFF_GIUST_MAN TEFF_LAVORO_MAC TEFF_LAVORO_MAN TEFF_SETUP_MAC TEFF_SETUP_MAN TIPO TIPO_RIFERIMENTO TIPO_TEMPO TOT_SUPPL_MAC TOT_SUPPL_MAN UTENTE_UPD VALORE01 VALORE02 VALORE03 VALORE04 VALORE05 VALORE06 VALORE07 VALORE08 VALORE09 VALORE10 MAGAZZINO STATO_MATERIALI STATO_RITARDI FPROCEDURE FEVENT FTIMING FRATE FFREQUENCY T_FIX_MAC T_FIX_MAN FPLSETDATE FPLWRKDATE SETUP1 SETUP2 SETUP3 SETUP4 SETUP5 SETUP6 SETUP7 FRFSTDATE FRFSETDATE FRFWRKDATE FRFDUEDATE C_INDIRECT CEFF_INDIRECT FOPEALT TYPE_OVER QTA_OVERLAP FPERCPROG FQUEUETIME FWAITTIME FMNGSTATUS FWRKCNTREF FWFL QTA_RILAVORATA FACTIVE FMINQTYSPL FEXPORTDATE FNATTACHMENT FNDESCS FALTFORCED FDAYCROSS FTMACSETBATCH FTMACWRKBATCH FCNTPART FORIGMACWRKTIME FORIGMACSETTIME PWR_SETUP PWR_WORK EFF_PWR_SETUP EFF_PWR_WORK EFF_PWR_IDLE CEFF_PWR_SETUP CEFF_PWR_WORK CEFF_PWR_IDLE FCLOSINGEXPDATE FSEGMENT CODICE06 CODICE07 CODICE08 CODICE09 CODICE10""".split()
OP_DEFAULTS = dict.fromkeys(OP_COLUMNS)
for field in ('C_ESTERNO CEFF_ESTERNO CEFF_FIX_MAC CEFF_FIX_MAN CEFF_MACCHINA '
              'CEFF_MANODOPERA QTA_CICLO QUANTITA1 QUANTITA2 QUANTITA3 QUANTITA4 '
              'T_LAVORO_MAC T_LAVORO_MAN T_PREVENTIVO T_SETUP_MAC T_SETUP_MAN '
              'TEFF_GIUST_MAC TEFF_GIUST_MAN TOT_SUPPL_MAC TOT_SUPPL_MAN '
              'VALORE01 VALORE02 VALORE03 VALORE04 VALORE05 T_FIX_MAC T_FIX_MAN '
              'CEFF_INDIRECT QTA_OVERLAP FQUEUETIME FWAITTIME').split():
    OP_DEFAULTS[field] = Decimal('0.00000')
OP_DEFAULTS.update({
    'OPERAZIONE': '10', 'SEQUENZA': 10, 'LOCALE': 'LOC',
    'NUM_OPERAI_LAVORO': Decimal('0.00'), 'NUM_OPERAI_SETUP': Decimal('0.00'),
    'QTA_BASE': Decimal('1.00000'), 'STATO': 'COM', 'TIPO': 'WRK',
    'UTENTE_UPD': 'WS', 'FOPEALT': 0, 'TYPE_OVER': 'P', 'FACTIVE': 'Y',
    'FNATTACHMENT': 0, 'FNDESCS': 0, 'FALTFORCED': 'N', 'FDAYCROSS': 0,
})


def build_operation(row, order, task):
    operation = OP_DEFAULTS.copy()
    if blank(row.get('CENTRO')):
        raise ValueError('Campo obbligatorio vuoto: CENTRO')
    operation['CENTRO_ASSEGNATO'] = operation['CENTRO_REALE'] = str(row['CENTRO'])
    operation['ID_OPER'] = task['TASK']
    for field in ('ORDINE', 'DATA_FINE', 'DATA_FINE_PROG', 'DATA_INIZ_PROG',
                  'DATA_INIZIO', 'DATA_INS', 'FPLDUEDATE', 'FPLSTDATE',
                  'QTA_RICHIESTA', 'QTA_COMPLETATA'):
        operation[field] = order[field]
    operation['DATA_UPD'] = order['DATA_FINE']
    for field in ('MACCHINA_ASSEGNATA', 'TEFF_LAVORO_MAC', 'TEFF_LAVORO_MAN',
                  'TEFF_SETUP_MAC', 'TEFF_SETUP_MAN'):
        operation[field] = task[field]
    return operation


JOBSET_COLUMNS = """TASK ORDINE OPERAZIONE CEFF_ESTERNO CEFF_FIX_MAC CEFF_FIX_MAN CEFF_MACCHINA CEFF_MANODOPERA DIMENSIONE ID_OPER LOTTO QTA_COMPLETATA QTA_CONTATA QTA_RECUPERATA QTA_RICHIESTA QTA_SCARTATA QTA_SOSPESA QUANTITA1 QUANTITA2 QUANTITA3 QUANTITA4 TEFF_GIUST_MAC TEFF_GIUST_MAN TEFF_LAVORO_MAC TEFF_LAVORO_MAN TEFF_SETUP_MAC TEFF_SETUP_MAN TOT_SUPPL_MAC TOT_SUPPL_MAN CEFF_INDIRECT QTA_RILAVORATA SEQUENZA EFF_PWR_SETUP EFF_PWR_WORK EFF_PWR_IDLE CEFF_PWR_SETUP CEFF_PWR_WORK CEFF_PWR_IDLE""".split()
JOBSET_DEFAULTS = dict.fromkeys(JOBSET_COLUMNS)
for field in ('CEFF_ESTERNO CEFF_FIX_MAC CEFF_FIX_MAN CEFF_MACCHINA '
              'CEFF_MANODOPERA QTA_SCARTATA QTA_SOSPESA QUANTITA1 QUANTITA2 '
              'QUANTITA3 QUANTITA4 TEFF_GIUST_MAC TEFF_GIUST_MAN '
              'TOT_SUPPL_MAC TOT_SUPPL_MAN CEFF_INDIRECT').split():
    JOBSET_DEFAULTS[field] = Decimal('0.00000')
JOBSET_DEFAULTS['SEQUENZA'] = 0


def build_jobset(order, task, operation):
    jobset = JOBSET_DEFAULTS.copy()
    for field in ('ORDINE', 'QTA_COMPLETATA', 'QTA_RICHIESTA'):
        jobset[field] = order[field]
    for field in ('TASK', 'TEFF_LAVORO_MAC', 'TEFF_LAVORO_MAN',
                  'TEFF_SETUP_MAC', 'TEFF_SETUP_MAN'):
        jobset[field] = task[field]
    for field in ('OPERAZIONE', 'ID_OPER'):
        jobset[field] = operation[field]
    return jobset


def blank(value):
    return value is None or (isinstance(value, str) and not value.strip())


def read_duration(row, field):
    if blank(row.get(field)):
        raise ValueError(f'Campo obbligatorio vuoto: {field}')
    try:
        value = Decimal(str(row[field]).strip().replace(',', '.'))
    except InvalidOperation:
        raise ValueError(f'{field} non valido: {row[field]!r}') from None
    if not value.is_finite() or value < 0:
        raise ValueError(f'{field} deve essere un numero finito non negativo')
    return value


def add_decimal_seconds(start, seconds):
    """Arrotonda una durata al millisecondo senza passare da float."""
    try:
        milliseconds = (seconds * 1000).to_integral_value(rounding=ROUND_HALF_UP)
        return start + timedelta(milliseconds=int(milliseconds))
    except (OverflowError, InvalidOperation):
        raise ValueError('Durata troppo grande per calcolare la data') from None


def calculate_end(row, start):
    try:
        seconds = ((read_duration(row, 'TEFF_LAVORO') + read_duration(row, 'TEFF_SETUP'))
                   * Decimal(3600) + read_duration(row, 'SECONDI'))
        return add_decimal_seconds(start, seconds)
    except (OverflowError, InvalidOperation):
        raise ValueError('Durata troppo grande per calcolare DATA_FINE') from None


EVENT_COLUMNS = """TASK TIPO_OGGETTO OGGETTO EVENTO ORA_EVENTO CAUSALE EXPORTDATE FOBJECT ID_OPER INFO1 INFO10 INFO11 INFO12 INFO13 INFO14 INFO15 INFO16 INFO17 INFO18 INFO19 INFO2 INFO20 INFO3 INFO4 INFO5 INFO6 INFO7 INFO8 INFO9 INFORMAZIONE LOTTO MACCHINA PART_NUMBER QTA_CICLO QTA_COMPLETATA QTA_CONTATA QTA_SCARTATA QTA_SOSPESA QUANTITA1 QUANTITA2 QUANTITA3 QUANTITA4 SOURCE TEMPO TEMPO_SETUP UTENTE OPERATORE FSERIAL PROGRESSIVO FALTPNUMB QTA_RILAVORATA FSKILL QTA_CONTATA_SCARTI PWR_WORK PWR_SETUP""".split()
EVENT_DEFAULTS = dict.fromkeys(EVENT_COLUMNS)
EVENT_DEFAULTS.update({
    'SOURCE': 'WS', 'PROGRESSIVO': 0,
    'QTA_COMPLETATA': Decimal('0.00000'), 'QTA_SCARTATA': Decimal('0.00000'),
})


def build_events(row, order, task):
    if blank(row.get('OPERATORE')):
        raise ValueError('Campo obbligatorio vuoto: OPERATORE')
    operator = str(row['OPERATORE'])
    start = order['DATA_INIZIO']
    setup_seconds = read_duration(row, 'TEFF_SETUP') * 3600
    pause_seconds = read_duration(row, 'SECONDI')
    # Offset cumulativi: evita che arrotondamenti intermedi alterino DATA_FINE.
    times = {
        'OPNS': start,
        'CLSS': add_decimal_seconds(start, setup_seconds),
        'OPN': add_decimal_seconds(start, setup_seconds + pause_seconds),
    }
    if not without_upd(order):
        times['UPD'] = order['DATA_FINE'] - timedelta(seconds=6)
    times['CLS'] = order['DATA_FINE']
    events = []
    for code, timestamp in times.items():
        for kind in ('MAC', 'OPE'):
            event = EVENT_DEFAULTS.copy()
            event.update({
                'TASK': task['TASK'], 'TIPO_OGGETTO': kind,
                'OGGETTO': task['MACCHINA'] if kind == 'MAC' else operator,
                'OPERATORE': operator,
                'MACCHINA': task['MACCHINA'], 'EVENTO': code,
                'ORA_EVENTO': timestamp, 'UTENTE': order['UTENTE_UPD'],
            })
            if code in ('OPNS', 'OPN'):
                event['QTA_CICLO'] = Decimal('0.00000')
            if code in ('UPD', 'CLS'):
                event['PART_NUMBER'] = order['PART_NUMBER']
                event['FALTPNUMB'] = order['FALTPNUMB']
                event['QTA_CONTATA_SCARTI'] = Decimal('0.00000')
                event['QTA_CONTATA'] = Decimal('0.00000')
            if code == 'UPD':
                event['LOTTO'] = '0'
                event['QTA_COMPLETATA'] = order['QTA_COMPLETATA']
                event['QTA_CONTATA'] = order['QTA_COMPLETATA']
            events.append(event)
    for code, source in (
        ('WSET', 'OPNS'),
        ('SET', 'CLSS'),
        ('WORK', 'OPN'),
        ('IDLE', 'CLS'),
    ):
        event = dict.fromkeys(EVENT_COLUMNS)
        event.update({
            'TASK': 'stato', 'TIPO_OGGETTO': 'MAC',
            'OGGETTO': task['MACCHINA'], 'MACCHINA': task['MACCHINA'],
            'EVENTO': code, 'ORA_EVENTO': times[source], 'SOURCE': 'WS',
            'UTENTE': order['UTENTE_UPD'], 'OPERATORE': operator,
            'FSERIAL': None, 'PROGRESSIVO': 0,
        })
        if code != 'IDLE':
            event['QTA_COMPLETATA'] = Decimal('0.00000')
            event['QTA_SCARTATA'] = Decimal('0.00000')
        events.append(event)
    return events


SITUATION_COLUMNS = """OGGETTO TIPO_OGGETTO DATA PROGRESSIVO CAUSALE CAUSALE_MAT CDCMACCHINA CENTRO_COSTO CHIUSURA DOCUMENTO EXPORTDATE FINSDATE ID_OPER INFO01 INFO02 INFO03 INFO04 INFO05 INFO06 INFO07 INFO08 INFO09 INFO10 INFORMAZIONI LAVORO LAVORO_GIUST LOTTO MACCHINA OPERATORE ORA_FINE ORA_INIZIO PART_NUMBER QTA_CICLO QTA_COMPLETATA QTA_CONTATA QTA_RICHIESTA QTA_SCARTATA QTA_SOSPESA QUADRATURA QUANTITA1 QUANTITA2 QUANTITA3 QUANTITA4 SETUP SETUP_GIUST SQUADRA TASK TIPO TURNO FALTPNUMB FSKILL FENDCAUSE""".split()
SITUATION_DEFAULTS = dict.fromkeys(SITUATION_COLUMNS)
for field in ('LAVORO LAVORO_GIUST QTA_CICLO QTA_COMPLETATA QTA_CONTATA '
              'QTA_SCARTATA QTA_SOSPESA QUANTITA1 QUANTITA2 QUANTITA3 QUANTITA4 '
              'SETUP SETUP_GIUST').split():
    SITUATION_DEFAULTS[field] = Decimal('0.00000')


def decimal_hours(start, end):
    duration = end - start
    microseconds = ((duration.days * 86400 + duration.seconds) * 1000000
                    + duration.microseconds)
    return (Decimal(microseconds) / Decimal(3600000000)).quantize(
        Decimal('0.00001'), rounding=ROUND_HALF_UP)


def build_situations(row, order, task, events):
    if blank(row.get('CDCMACCHINA')):
        raise ValueError('Campo obbligatorio vuoto: CDCMACCHINA')
    cost_center = str(row['CDCMACCHINA'])
    times = {e['EVENTO']: e['ORA_EVENTO'] for e in events
             if e['TASK'] == task['TASK'] and e['TIPO_OGGETTO'] == 'MAC'}
    situations = []
    barrier = without_upd(order)
    intervals = (('WSET', 'OPNS', 'CLSS'), ('WORK', 'OPN', 'CLS')) if barrier else (
        ('WSET', 'OPNS', 'CLSS'), ('WORK', 'OPN', 'UPD'), ('WORK', 'UPD', 'CLS'))
    for kind in ('MAC', 'OPE'):
        for progressive, (code, begin, end) in enumerate(intervals, 1):
            situation = SITUATION_DEFAULTS.copy()
            situation['CDCMACCHINA'] = situation['CENTRO_COSTO'] = cost_center
            situation.update({
                'OGGETTO': task['MACCHINA'] if kind == 'MAC' else str(row['OPERATORE']),
                'TIPO_OGGETTO': kind,
                'DATA': order['DATA_INIZIO'].replace(hour=0, minute=0, second=0, microsecond=0),
                'PROGRESSIVO': progressive,
                'ID_OPER': task['TASK'], 'TASK': task['TASK'],
                'MACCHINA': task['MACCHINA'], 'OPERATORE': str(row['OPERATORE']),
                'ORA_INIZIO': times[begin], 'ORA_FINE': times[end],
                'PART_NUMBER': order['PART_NUMBER'], 'FALTPNUMB': order['FALTPNUMB'],
                'QTA_RICHIESTA': order['QTA_RICHIESTA'], 'TIPO': code,
            })
            situation['FINSDATE'] = (situation['DATA'] + timedelta(days=3)).replace(
                hour=1, minute=0, second=0, microsecond=0)
            if progressive == 1:
                situation['SETUP'] = read_duration(row, 'TEFF_SETUP')
            else:
                situation['LAVORO'] = decimal_hours(times[begin], times[end])
            if progressive == 2 and not barrier:
                situation['LOTTO'] = '0'
                situation['QTA_COMPLETATA'] = order['QTA_COMPLETATA']
                situation['QTA_CONTATA'] = order['QTA_COMPLETATA']
            if progressive == len(intervals) and kind == 'MAC':
                situation['CHIUSURA'] = 'O'
            situations.append(situation)
    return situations


PROCESS_COLUMNS = (
    'FOBJECT FOBJTYPE FCHANNEL FTIMESTAMP FROW FBATCH FSTATUS'.split()
    + [f'FVALUE{i:02d}' for i in range(1, 101)]
    + 'FOPERATOR FMACHINE FTASK'.split()
    + [f'FNVALUE{i:02d}' for i in range(1, 21)]
    + ['FCALCTIME']
    + [f'FNVALUE{i:02d}' for i in range(21, 101)]
    + ['FCHARTSTATUS']
)


def build_process_data(row, order, task, events, variation=Decimal('0.5')):
    variation = Decimal(str(variation))
    if not variation.is_finite() or variation < 0:
        raise ValueError('La variazione temperatura deve essere finita e non negativa')
    filatrice = is_filatrice(order)
    if filatrice:
        variation = min(variation, Decimal('0.2'))
    base = []
    for i in range(1, 3 if filatrice else 6):
        name = f'TEMPERATURA{i}'
        if blank(row.get(name)):
            raise ValueError(f'Campo obbligatorio vuoto: {name}')
        try:
            value = Decimal(str(row[name]).strip().replace(',', '.'))
        except InvalidOperation:
            raise ValueError(f'{name} non valida: {row[name]!r}') from None
        if not value.is_finite():
            raise ValueError(f'{name} deve essere finita')
        base.append(value if filatrice and i == 1 else value.quantize(Decimal('0.01'), rounding=ROUND_HALF_UP))
    times = {e['EVENTO']: e['ORA_EVENTO'] for e in events
             if e['TIPO_OGGETTO'] == 'MAC' and e['TASK'] == task['TASK']}
    duration = times['CLS'] - times['OPN']
    if duration < timedelta(0):
        raise ValueError('CLS precede OPN')
    count = duration.days * 86400 + duration.seconds + 1
    rng = random.Random(('CIC_FIL3611:' if filatrice else 'CIC_CISTERNA:') + order['ORDINE'])
    radius = int(variation * 100)
    for index in range(count):
        record = dict.fromkeys(PROCESS_COLUMNS)
        record.update({
            'FOBJECT': task['MACCHINA'], 'FOBJTYPE': 'MAC', 'FCHANNEL': 'HIST',
            'FTIMESTAMP': times['OPN'] + timedelta(seconds=index), 'FROW': 0,
            'FBATCH': task['TASK'], 'FSTATUS': 'REL', 'FMACHINE': task['MACCHINA'],
        })
        for channel, value in enumerate(base, 1):
            offset = (Decimal(rng.randint(-radius, radius)) / 100
                      if index and not (filatrice and channel == 1) else Decimal(0))
            record[f'FNVALUE{channel:02d}'] = value + offset
        yield record


def parse_date(value):
    if isinstance(value, datetime):
        result = value
    elif isinstance(value, date):
        result = datetime.combine(value, datetime.min.time())
    else:
        text = str(value).strip()
        try:
            result = datetime.fromisoformat(text)
        except ValueError:
            for fmt in ('%d/%m/%Y %H:%M:%S', '%d/%m/%Y %H:%M', '%d/%m/%Y'):
                try:
                    result = datetime.strptime(text, fmt)
                    break
                except ValueError:
                    pass
            else:
                raise ValueError(f'Data non valida: {value!r}') from None
    if result.tzinfo is not None:
        raise ValueError('Usare date senza fuso orario')
    return result


def read_rows(path, sheet=None, encoding='utf-8-sig'):
    if path.suffix.lower() == '.csv':
        with path.open(encoding=encoding, newline='') as handle:
            sample = handle.read(8192)
            handle.seek(0)
            try:
                dialect = csv.Sniffer().sniff(sample, delimiters=';,\t')
            except csv.Error:
                raise ValueError('Separatore CSV non riconosciuto') from None
            yield from normalize_rows(csv.reader(handle, dialect))
    elif path.suffix.lower() == '.xlsx':
        try:
            import openpyxl
        except ImportError:
            raise ValueError('Per Excel installare: python -m pip install openpyxl') from None
        book = openpyxl.load_workbook(path, read_only=True, data_only=False)
        try:
            if sheet and sheet not in book.sheetnames:
                raise ValueError(f'Foglio {sheet!r} non presente')
            page = book[sheet] if sheet else book.worksheets[0]
            def values():
                for row in page.iter_rows():
                    if any(cell.data_type == 'f' for cell in row):
                        raise ValueError('Excel contiene formule: convertirle in valori prima di importare')
                    yield [cell.value for cell in row]
            yield from normalize_rows(values())
        finally:
            book.close()
    else:
        raise ValueError('Formato richiesto: .csv oppure .xlsx (convertire i vecchi .xls)')


def normalize_rows(rows):
    rows = iter(rows)
    headers = [str(v).strip().upper() if v is not None else ''
               for v in next(rows, [])]
    if len(headers) != len(set(headers)):
        raise ValueError('Intestazioni duplicate nel file')
    missing = set(REQUIRED) - set(headers)
    if missing:
        raise ValueError('Colonne mancanti: ' + ', '.join(sorted(missing)))
    for number, values in enumerate(rows, 2):
        if all(blank(v) for v in values):
            continue
        if len(values) > len(headers):
            raise ValueError(f'Riga {number}: più valori che intestazioni')
        yield number, dict(zip(headers, values))


def build_record(row):
    for field in REQUIRED:
        if blank(row.get(field)):
            raise ValueError(f'Campo obbligatorio vuoto: {field}')
    record = DEFAULTS.copy()
    for field in TEXT_FIELDS:
        record[field] = str(row[field])
    if str(record['COD_CICLO']).strip().upper() == 'CIC_POLIV':
        litres = read_duration(row, 'LITRI_RICHIESTI')
        yield_percent = read_duration(row, 'RESA')
        record['QTA_LANCIATA'] = record['QTA_RICHIESTA'] = litres
        record['CODICE01'] = str(row['RESA']).strip()
        completed = litres * yield_percent / Decimal(100)
        record['QTA_COMPLETATA'] = record['QTA_VERSATA'] = completed
    else:
        quantity = read_duration(row, 'QTA')
        for field in ('QTA_RICHIESTA', 'QTA_LANCIATA', 'QTA_VERSATA', 'QTA_COMPLETATA'):
            record[field] = quantity
    emission = parse_date(row['DATA_EMISSIONE'])
    for field in ('DATA_EMISSIONE', 'DATA_INS', 'DATA_UPD'):
        record[field] = emission
    end = emission.replace(hour=23, minute=59, second=59, microsecond=0)
    start = emission.replace(hour=0, minute=0, second=0, microsecond=0)
    for field in ('DATA_FINE_PROG', 'DATA_INIZ_PROG', 'FPLDUEDATE', 'FPLSTDATE'):
        record[field] = end
    for field in ('FRQDUEDATE', 'FRQSTDATE'):
        record[field] = start
    record['DATA_INIZIO'] = parse_date(row['DATA_INIZIO'])
    record['DATA_FINE'] = calculate_end(row, record['DATA_INIZIO'])
    return record


SERIAL_EVENTS = frozenset(('OPNS', 'CLSS', 'OPN', 'UPD', 'CLS'))
STATE_SERIAL_SOURCE = {'WSET': 'OPNS', 'SET': 'CLSS', 'WORK': 'OPN', 'IDLE': 'CLS'}
NEXT_EVENT_SERIAL_SQL = (
    "(SELECT RIGHT('000000' + [NuovoSeriale], "
    'CASE WHEN LEN([NuovoSeriale]) > 6 THEN LEN([NuovoSeriale]) ELSE 6 END) '
    'FROM (SELECT CONVERT(varchar(20), '
    'COALESCE(MAX(TRY_CONVERT(bigint, [FSERIAL])), CONVERT(bigint, 0)) + 1) '
    'AS [NuovoSeriale] FROM [dbo].[eventi] WITH (TABLOCKX, HOLDLOCK)) AS [Seriale])'
)


def event_sql_value(event, field):
    if field == 'FSERIAL' and event['TASK'] == 'stato' and event['EVENTO'] in STATE_SERIAL_SOURCE:
        source = STATE_SERIAL_SOURCE[event['EVENTO']]
        return f"(SELECT [FSERIAL] FROM @SerialiEventiMAC WHERE [EVENTO] = N'{source}')"
    if field == 'FSERIAL' and event['EVENTO'] in SERIAL_EVENTS:
        if event['TIPO_OGGETTO'] == 'OPE':
            source = event['EVENTO']
            return f"(SELECT [FSERIAL] FROM @SerialiEventiMAC WHERE [EVENTO] = N'{source}')"
        return NEXT_EVENT_SERIAL_SQL
    return sql_literal(event[field])


MOVEMENT_COLUMNS = """DATA PART_NUMBER ALT_PART_NUMBER LOTTO SEQUENZA CAUSALE CONTROPARTE DATA_INS DATA_UPD DOCUMENTO EXPORTDATE INFORMAZIONI LOTTO_ESTERNO MAGAZZINO OGGETTO OPERAZIONE ORDINE PESO POSIZIONE QTA_COLLAUDATA QTA_SCARTATA QUANTITA QUANTITA1 QUANTITA2 QUANTITA3 QUANTITA4 RIFERIMENTO TIPO_DOCUMENTO UNITA_MISURA UTENTE_UPD FSERIAL COMMESSA FFEATURE01 FFEATURE02 FFEATURE03 FFEATURE04 FINFO01 FINFO02 FINFO03 FINFO04 FINFO05 FDOCROW FEXTORDER FCOMPLETE FBOXES FUDMS FNOTE FUDMQTY FDOCDATE FCOST FSELLBYDATE FSTOREBYDATE PROGRESSIVO TIPO_ORDINE FINFO06 FINFO07 FINFO08 FINFO09 FINFO10 FINFO11 FINFO12 FINFO13 FINFO14 FINFO15 FINFO16 FINFO17 FINFO18 FINFO19 FINFO20""".split()
MOVEMENT_DEFAULTS = dict.fromkeys(MOVEMENT_COLUMNS)
MOVEMENT_DEFAULTS.update({
    'ALT_PART_NUMBER': '0', 'LOTTO': '0', 'SEQUENZA': 0, 'CAUSALE': 'PRD',
    'OPERAZIONE': '10', 'COMMESSA': '0', 'FCOMPLETE': 'O', 'PROGRESSIVO': 0,
})
UPD_SERIAL_SQL = "(SELECT [FSERIAL] FROM @SerialiEventiMAC WHERE [EVENTO] = N'UPD')"


def build_movement(order, task, events):
    upd = next(e for e in events if e['EVENTO'] == 'UPD'
               and e['TIPO_OGGETTO'] == 'MAC' and e['TASK'] == task['TASK'])
    movement = MOVEMENT_DEFAULTS.copy()
    movement['DATA'] = movement['DATA_INS'] = upd['ORA_EVENTO']
    for field in ('PART_NUMBER', 'ORDINE', 'UTENTE_UPD'):
        movement[field] = order[field]
    movement['QUANTITA'] = order['QTA_COMPLETATA']
    return movement


def situation_sql_value(situation, field):
    if field == 'PROGRESSIVO':
        if situation['TIPO_OGGETTO'] == 'OPE':
            conditions = ' AND '.join(
                f'[{key}] = {sql_literal(situation[key])}'
                for key in ('TIPO', 'ORA_INIZIO', 'ORA_FINE'))
            return f'(SELECT [PROGRESSIVO] FROM @ProgressiviSituazioni WHERE {conditions})'
        day = sql_literal(situation['DATA'])
        machine = sql_literal(situation['MACCHINA'])
        operator = sql_literal(situation['OPERATORE'])
        return ('(SELECT COALESCE(MAX(CONVERT(bigint, [PROGRESSIVO])), 0) + 1 '
                'FROM [dbo].[SITUAZIONI] WITH (TABLOCKX, HOLDLOCK) '
                f"WHERE [DATA] = {day} AND (([OGGETTO] = {machine} AND [TIPO_OGGETTO] = N'MAC') "
                f"OR ([OGGETTO] = {operator} AND [TIPO_OGGETTO] = N'OPE')))")
    return sql_literal(situation[field])


def sql_literal(value):
    if value is None:
        return 'NULL'
    if isinstance(value, datetime):
        return "'" + value.isoformat(timespec='milliseconds') + "'"
    if isinstance(value, (int, Decimal)):
        return str(value)
    return "N'" + str(value).replace("'", "''") + "'"


def sql_table(name):
    parts = name.split('.')
    if len(parts) > 3 or not all(re.fullmatch(r'[A-Za-z_][A-Za-z0-9_]*', p) for p in parts):
        raise ValueError('Tabella non valida: usare ad esempio dbo.ORDINI, senza parentesi')
    return '.'.join('[' + p + ']' for p in parts)


def path_component(value):
    """Mantiene il nome esatto, rifiutando nomi non validi su Windows/Linux."""
    name = str(value)
    if (not name or name in ('.', '..') or name.endswith((' ', '.'))
            or any(ord(c) < 32 or c in '<>:"/\\|?*' for c in name)
            or re.fullmatch(r'(?i:CON|PRN|AUX|NUL|COM[1-9]|LPT[1-9])', name.split('.')[0])):
        raise ValueError(f'Nome file/cartella non valido: {name!r}')
    return name


def generate(path, table, sheet=None, encoding='utf-8-sig', temperature_variation=Decimal('0.5')):
    target = sql_table(table)
    columns = ',\n    '.join('[' + field + ']' for field in COLUMNS)
    outputs, orders, destinations = [], set(), set()
    for number, row in read_rows(path, sheet, encoding):
        try:
            statements = []
            record = build_record(row)
            relative = Path(path_component(record['COD_CICLO'])) / (path_component(record['ORDINE']) + '.sql')
            destination_key = str(relative).casefold()
            if destination_key in destinations:
                raise ValueError(f'Nome output duplicato: {relative}')
            destinations.add(destination_key)
            if record['ORDINE'] in orders:
                raise ValueError(f"ORDINE duplicato nel file: {record['ORDINE']}")
            orders.add(record['ORDINE'])
            values = ',\n    '.join(sql_literal(record[field]) for field in COLUMNS)
            statements.append(f'-- Riga sorgente {number}\nINSERT INTO {target} (\n    {columns}\n)\nVALUES (\n    {values}\n);')
            task = build_task(row, record)
            task_columns = ',\n    '.join('[' + field + ']' for field in TASK_COLUMNS)
            task_values = ',\n    '.join(sql_literal(task[field]) for field in TASK_COLUMNS)
            statements.append(f'-- Task della riga sorgente {number}\nINSERT INTO [dbo].[TASKS] (\n    {task_columns}\n)\nVALUES (\n    {task_values}\n);')
            operation = build_operation(row, record, task)
            op_columns = ',\n    '.join('[' + field + ']' for field in OP_COLUMNS)
            op_values = ',\n    '.join(sql_literal(operation[field]) for field in OP_COLUMNS)
            statements.append(f'-- Operazione della riga sorgente {number}\nINSERT INTO [dbo].[Operazioni] (\n    {op_columns}\n)\nVALUES (\n    {op_values}\n);')
            jobset = build_jobset(record, task, operation)
            jobset_columns = ',\n    '.join('[' + field + ']' for field in JOBSET_COLUMNS)
            jobset_values = ',\n    '.join(sql_literal(jobset[field]) for field in JOBSET_COLUMNS)
            statements.append(f'-- Jobset della riga sorgente {number}\nINSERT INTO [dbo].[jobset] (\n    {jobset_columns}\n)\nVALUES (\n    {jobset_values}\n);')
            event_columns = ',\n    '.join('[' + field + ']' for field in EVENT_COLUMNS)
            events = build_events(row, record, task)
            for event in events:
                event_values = ',\n    '.join(event_sql_value(event, field) for field in EVENT_COLUMNS)
                capture = ''
                if event['TIPO_OGGETTO'] == 'MAC' and event['EVENTO'] in SERIAL_EVENTS:
                    capture = '\nOUTPUT INSERTED.[EVENTO], INSERTED.[FSERIAL] INTO @SerialiEventiMAC ([EVENTO], [FSERIAL])'
                statements.append(f'-- Evento {event["EVENTO"]} {event["TIPO_OGGETTO"]} della riga sorgente {number}\nINSERT INTO [dbo].[eventi] (\n    {event_columns}\n){capture}\nVALUES (\n    {event_values}\n);')
            situation_columns = ',\n    '.join('[' + field + ']' for field in SITUATION_COLUMNS)
            for situation in build_situations(row, record, task, events):
                situation_values = ',\n    '.join(situation_sql_value(situation, field) for field in SITUATION_COLUMNS)
                capture = ''
                if situation['TIPO_OGGETTO'] == 'MAC':
                    start = sql_literal(situation['ORA_INIZIO'])
                    end = sql_literal(situation['ORA_FINE'])
                    capture = (f'\nOUTPUT INSERTED.[TIPO], CAST({start} AS datetime2(3)), '
                               f'CAST({end} AS datetime2(3)), INSERTED.[PROGRESSIVO] '
                               'INTO @ProgressiviSituazioni ([TIPO], [ORA_INIZIO], [ORA_FINE], [PROGRESSIVO])')
                statements.append(f'-- Situazione {situation["PROGRESSIVO"]} {situation["TIPO_OGGETTO"]} della riga sorgente {number}\nINSERT INTO [dbo].[SITUAZIONI] (\n    {situation_columns}\n){capture}\nVALUES (\n    {situation_values}\n);')
            if not without_upd(record):
                movement = build_movement(record, task, events)
                movement_columns = ',\n    '.join('[' + field + ']' for field in MOVEMENT_COLUMNS)
                movement_values = ',\n    '.join(
                    UPD_SERIAL_SQL if field == 'FSERIAL' else sql_literal(movement[field])
                    for field in MOVEMENT_COLUMNS)
                statements.append(f'-- Movimento della riga sorgente {number}\nINSERT INTO [dbo].[MOVIMENTI] (\n    {movement_columns}\n)\nVALUES (\n    {movement_values}\n);')
            if has_process_data(record):
                process_columns = ', '.join('[' + field + ']' for field in PROCESS_COLUMNS)
                for sample in build_process_data(row, record, task, events, temperature_variation):
                    process_values = ', '.join(sql_literal(sample[field]) for field in PROCESS_COLUMNS)
                    statements.append(f'-- Campione temperatura SIMULATO della riga {number}\nINSERT INTO [dbo].[FPROCESSDATA] ({process_columns})\nVALUES ({process_values});')
            sql = ('-- SQL Server: INSERT generate, non eseguite.\n'
                   'DECLARE @SerialiEventiMAC TABLE ([EVENTO] nvarchar(10) PRIMARY KEY, [FSERIAL] nvarchar(128));\n'
                   'DECLARE @ProgressiviSituazioni TABLE ([TIPO] nvarchar(10), [ORA_INIZIO] datetime2(3), [ORA_FINE] datetime2(3), [PROGRESSIVO] bigint);\n\n') + '\n\n'.join(statements) + '\n'
            outputs.append((relative, sql, len(statements)))
        except ValueError as exc:
            raise ValueError(f'Riga {number}: {exc}') from exc
    if not outputs:
        raise ValueError('Nessun ordine nel file')
    return outputs


def build_master(output, outputs):
    # output resta nella firma per compatibilità; nessun percorso nel SQL.
    lines = [
        '-- Eseguire in SSMS sul database desiderato. Modalità SQLCMD non necessaria.',
        '-- Query incorporate: questo file non dipende dai file dei singoli ordini.',
        '-- Eseguire questo file OPPURE i singoli file, per evitare doppie INSERT.',
        '-- Blocchi separati da GO: SSMS può proseguire dopo errori; nessun rollback globale.',
        '',
    ]
    for relative, sql, _ in outputs:
        lines.extend([f'-- Ordine: {relative}', sql.rstrip(), 'GO', ''])
    return '\n'.join(lines)


def main():
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument('input', type=Path)
    parser.add_argument('--tabella', default='dbo.ORDINI', help='Tabella ordini (predefinito: dbo.ORDINI)')
    parser.add_argument('-o', '--output', '--output-dir', type=Path, help='Cartella base output; predefinito: cartella del CSV/Excel')
    parser.add_argument('--foglio', help='Foglio Excel; predefinito: primo foglio')
    parser.add_argument('--encoding', default='utf-8-sig', help='Encoding CSV; es. cp1252 per CSV Windows')
    parser.add_argument('--variazione-temperatura', default='0.5', help='Oscillazione massima simulata per CIC_CISTERNA (default 0.5)')
    args = parser.parse_args()
    output = args.output or args.input.parent
    try:
        if output.suffix.lower() == '.sql':
            raise ValueError('-o indica ora una cartella, non un file .sql')
        try:
            variation = Decimal(args.variazione_temperatura.replace(',', '.'))
        except InvalidOperation:
            raise ValueError('Variazione temperatura non valida') from None
        if not variation.is_finite() or variation < 0:
            raise ValueError('Variazione temperatura non valida')
        outputs = generate(args.input, args.tabella, args.foglio, args.encoding, variation)
        master_sql = build_master(output, outputs)
        for relative, sql, count in outputs:
            destination = output / relative
            destination.parent.mkdir(parents=True, exist_ok=True)
            destination.write_text(sql, encoding='utf-8-sig')
            print(f'Generate {count} INSERT in {destination}')
        master = output / 'esegui_tutti.sql'
        master.write_text(master_sql, encoding='utf-8-sig')
        print(f'Creato file principale: {master} (query incorporate, senza dipendenze da percorsi)')
    except (ValueError, OSError) as exc:
        parser.exit(1, f'Errore: {exc}\n')
    print(f'Creati {len(outputs)} file ordine e 1 file esegui_tutti.sql.')


if __name__ == '__main__':
    main()
