#!/usr/bin/env python3
"""
Dominio puro del Conta Pollinica: codici, date, soglie, concentrazioni,
interpretazione dei comandi e struttura del bollettino.

Nessuna funzione di questo modulo fa I/O (file, stdin, Excel, Word):
per questo e' interamente coperto da test (vedi tests/test_dominio.py).
"""

import math
import re
import unicodedata
from dataclasses import dataclass
from datetime import datetime, timedelta
from decimal import Decimal, ROUND_HALF_UP

# ============================================================
# Codici specie
# ============================================================
GIORNI_NOMI = {
    1: "lunedi", 2: "martedi", 3: "mercoledi",
    4: "giovedi", 5: "venerdi", 6: "sabato", 7: "domenica",
}
GIORNI_ABBREV = ["LUN", "MAR", "MER", "GIO", "VEN", "SAB", "DOM"]

CODICI_SPECIE = {
    "01": "ACERACEAE", "02": "ALTRI POLLINI", "03": "BETULACEAE",
    "04": "Alnus", "05": "Betula", "06": "CANNABACEAE",
    "07": "CHENO-AMAR", "08": "COMPOSITAE", "09": "Altre compositae",
    "10": "Ambrosia", "11": "Artemisia", "12": "CORYLACEAE (somma c+o)",
    "13": "Carpinus/Ostrya", "14": "Carpinus", "15": "Ostrya carpinifolia",
    "16": "Corylus avellana", "17": "CUP-TAXACEAE", "18": "ERICACEAE",
    "19": "EUPHORBIACEAE", "20": "FAGACEAE", "21": "Castanea sativa",
    "22": "Fagus sylvatica", "23": "Quercus", "24": "GRAMINEAE",
    "25": "HIPPOCASTANACEAE", "26": "JUGLANDACEAE", "27": "LAURACEAE",
    "28": "MIMOSACEAE", "29": "MORACEAE", "30": "MYRTACEAE",
    "31": "OLEACEAE", "32": "Altre oleaceae", "33": "Fraxinus",
    "34": "Ligustrum", "35": "Olea", "36": "PINACEAE",
    "37": "PLANTAGINACEAE", "38": "PLATANACEAE",
    "39": "POLLINI NON IDENTIFICATI", "40": "POLYGONACEAE",
    "41": "SALICACEAE", "42": "Populus", "43": "Salix",
    "44": "TILIACEAE", "45": "ULMACEAE", "46": "UMBELLIFERAE",
    "47": "URTICACEAE",
    "48": "Alternaria", "49": "Botrytis", "50": "Cladosporium",
    "51": "Curvularia", "52": "Epicoccum", "53": "Helminthosporium",
    "54": "Pithomyces", "55": "Pleospora", "56": "Polythrincium",
    "57": "Stemphylium", "58": "Tetraploa", "59": "Torula",
}

POLLINI_CODICI = [f"{i:02d}" for i in range(1, 48)]    # 47 pollini
SPORE_CODICI = [f"{i:02d}" for i in range(48, 60)]      # 12 spore
TUTTI_CODICI = POLLINI_CODICI + SPORE_CODICI

# Codici evidenziati in verde nei riepiloghi annuali (specie di interesse)
ANNUALE_VERDE_CODICI = {
    "05", "12", "13", "14", "15", "17", "18", "19",
    "22", "23", "24", "33", "35", "36", "47",
}
ANNUALE_VERDE_CHIARO_CODICI = {"48"}
ANNUALE_BOLD_CODICI = ANNUALE_VERDE_CODICI | ANNUALE_VERDE_CHIARO_CODICI

# ============================================================
# Struttura del bollettino pollinico (indipendente dal layout Excel)
# ============================================================
# (nome_ita, nome_eng, codici_da_sommare, famiglia_soglia)
# famiglia_soglia: nome della famiglia nel file soglie (concentrazioni_polliniche.xlsx)
BOLLETTINO_RIGHE = (
    ("ACERACEAE",           "ACERACEAE",             ("01",),                       "Aceracee"),
    ("BETULACEAE",          "BETULACEAE",             ("03", "04", "05"),            "Betulaceae"),
    ("Alnus",               "Alnus",                  ("04",),                       "Betulaceae"),
    ("Betula",               "Betula",                ("05",),                       "Betulaceae"),
    ("CHENO-AMAR",          "CHENO-AMAR",             ("07",),                       "Cheno-Amarantaceae"),
    ("COMPOSITAE",          "COMPOSITAE",             ("08", "09", "10", "11"),      "Composite"),
    ("Altre compositae",    "Other composites",       ("09",),                       "Composite"),
    ("Ambrosia",            "Ragweed",                ("10",),                       "Composite"),
    ("Artemisia",           "Mugwort",                ("11",),                       "Composite"),
    ("CORYLACEAE",          "CORYLACEAE",             ("12", "13", "14", "15", "16"), "Corilacee"),
    ("Carpinus/Ostrya",     "Hornbeam/Hop hornbeam",  ("13",),                       "Corilacee"),
    ("Carpinus",            "Hornbeam",               ("14",),                       "Corilacee"),
    ("Ostrya carpinifolia", "Hop hornbeam",           ("15",),                       "Corilacee"),
    ("Corylus avellana",    "Hazel",                  ("16",),                       "Corilacee"),
    ("CUP-TAXACEAE",        "Cup-Taxaceae",           ("17",),                       "Cupressaceae + Taxaceae"),
    ("FAGACEAE",            "FAGACEAE",               ("20", "21", "22", "23"),      "Fagaceae"),
    ("Castanea sativa",     "Sweet chestnut",         ("21",),                       "Fagaceae"),
    ("Fagus sylvatica",     "Beech",                  ("22",),                       "Fagaceae"),
    ("Quercus",             "Oak",                    ("23",),                       "Fagaceae"),
    ("GRAMINEAE",           "Grasses",                ("24",),                       "Graminaceae"),
    ("OLEACEAE",            "OLEACEAE",               ("31", "32", "33", "34", "35"), "Oleaceae"),
    ("Altre oleaceae",      "Other olive family",     ("32",),                       "Oleaceae"),
    ("Fraxinus",            "Ash",                    ("33",),                       "Oleaceae"),
    ("Ligustrum",           "Privet",                 ("34",),                       "Oleaceae"),
    ("Olea",                "Olive",                  ("35",),                       "Oleaceae"),
    ("PINACEAE",            "PINACEAE",               ("36",),                       "Pinaceae"),
    ("PLANTAGINACEAE",      "PLANTAGINACEAE",         ("37",),                       "Plantaginaceae"),
    ("PLATANACEAE",         "Plane tree",             ("38",),                       "Platanaceae"),
    ("SALICACEAE",          "SALICACEAE",             ("41", "42", "43"),            "Salicaceae"),
    ("Populus",             "Poplar",                 ("42",),                       "Salicaceae"),
    ("Salix",                "Willow",                ("43",),                       "Salicaceae"),
    ("ULMACEAE",            "Elm family",             ("45",),                       "Ulmaceae"),
    ("URTICACEAE",          "Nettle",                 ("47",),                       "Urticaceae"),
    ("Alternaria",          "Alternaria",             ("48",),                       "Alternaria"),
    ("Cladosporium",        "Cladosporium",           ("50",),                       "Cladosporium"),
)

# Famiglie il cui totale e' la somma di piu' codici: {codice_famiglia: codici}.
# Derivata da BOLLETTINO_RIGHE (unica fonte): il codice della famiglia conta i
# granuli "in dubbio" fra le specie, e il totale di famiglia li somma alle specie.
FAMIGLIE_SOMMA = {righe[2][0]: righe[2] for righe in BOLLETTINO_RIGHE if len(righe[2]) > 1}


def somma_codici(conteggi, codici):
    """Somma, giorno per giorno, i conteggi dei ``codici``: lista di 7 interi.
    ``conteggi``: {codice: [7 interi]} (i codici assenti contano 0)."""
    return [sum(giorni) for giorni in zip(*(conteggi.get(c, [0] * 7) for c in codici))]


def totali_famiglia(conteggi):
    """{codice_famiglia: [7 interi]} con la somma di dubbi e specie, solo per
    le famiglie con almeno un granulo. ``conteggi``: {codice: [7 interi]}."""
    totali = {}
    for famiglia, codici in FAMIGLIE_SOMMA.items():
        somma = somma_codici(conteggi, codici)
        if any(somma):
            totali[famiglia] = somma
    return totali


# Soglie di fallback (usate solo se concentrazioni_polliniche.xlsx non e' leggibile)
SOGLIE_FALLBACK = {
    "Aceracee": (0.9, 19.9, 39.9),
    "Betulaceae": (0.5, 15.9, 49.9),
    "Cheno-Amarantaceae": (0.0, 4.9, 24.9),
    "Composite": (0.0, 4.9, 24.9),
    "Corilacee": (0.5, 15.9, 49.9),
    "Cupressaceae + Taxaceae": (3.9, 29.9, 89.9),
    "Fagaceae": (0.9, 19.9, 39.9),
    "Graminaceae": (0.5, 9.9, 29.9),
    "Oleaceae": (0.5, 4.9, 24.9),
    "Pinaceae": (0.9, 14.9, 49.9),
    "Plantaginaceae": (0.0, 0.4, 1.9),
    "Platanaceae": (0.9, 19.9, 39.9),
    "Salicaceae": (0.9, 19.9, 39.9),
    "Ulmaceae": (0.9, 19.9, 39.9),
    "Urticaceae": (1.9, 19.9, 69.9),
    "Alternaria": (1.9, 19.0, 100.0),
    "Cladosporium": (99.9, 499.0, 1000.0),
}

FATTORE_DEFAULT = 0.4

# ============================================================
# Costanti bollettino Word
# ============================================================
MESI_ITA = ["Gennaio", "Febbraio", "Marzo", "Aprile", "Maggio", "Giugno",
            "Luglio", "Agosto", "Settembre", "Ottobre", "Novembre", "Dicembre"]
GIORNI_ITA_LONG = ["Luned\xec", "Marted\xec", "Mercoled\xec", "Gioved\xec",
                    "Venerd\xec", "Sabato", "Domenica"]
GIORNI_ENG_LONG = ["Monday", "Tuesday", "Wednesday", "Thursday",
                    "Friday", "Saturday", "Sunday"]


# ============================================================
# Codici e quantita'
# ============================================================
def normalizza_codice(codice):
    """Normalizza un codice a 2 cifre (es. '5' -> '05')."""
    if codice.isdigit() and len(codice) == 1:
        return codice.zfill(2)
    return codice


def codice_valido(codice):
    return codice in CODICI_SPECIE


def descrivi_inserimento(codice, quantita):
    """'[24] GRAMINACEAE' o '[24] GRAMINACEAE x3' (solo ASCII: CLI e GUI)."""
    testo = f"[{codice}] {CODICI_SPECIE[codice]}"
    return f"{testo} x{quantita}" if quantita > 1 else testo


def annullo_richiede_conferma(annulli_di_fila):
    """True ogni 5 annulli consecutivi oltre i primi 5 (dal sesto in poi)."""
    return annulli_di_fila > 5 and (annulli_di_fila - 1) % 5 == 0


# ============================================================
# Layout del foglio Excel 'riepilogo_settimana' (fisso, non modificare:
# vedi CLAUDE.md — pollini in righe 6-52, spore in 58-69)
# ============================================================
def posizione_codice(codice, inizio_pollini, inizio_spore):
    """Posizione (riga o colonna) di un codice in un foglio che elenca prima i
    47 pollini (da ``inizio_pollini``) e poi le 12 spore (da ``inizio_spore``)."""
    n = int(codice)
    if 1 <= n <= 47:          # Pollini
        return inizio_pollini + n - 1
    if 48 <= n <= 59:         # Spore
        return inizio_spore + n - 48
    return None


def codice_to_row(codice):
    """Codice specie -> riga nel foglio riepilogo_settimana."""
    return posizione_codice(codice, 6, 58)


def giorno_to_col(giorno_num):
    """Giorno (1=lun, 7=dom) -> colonna dati grezzi (G=7 ... M=13)."""
    return giorno_num + 6


# ============================================================
# Date
# ============================================================
_MESI_TXT = {
    "gen": 1, "gennaio": 1, "feb": 2, "febbraio": 2,
    "mar": 3, "marzo": 3, "apr": 4, "aprile": 4,
    "mag": 5, "maggio": 5, "giu": 6, "giugno": 6,
    "lug": 7, "luglio": 7, "ago": 8, "agosto": 8,
    "set": 9, "settembre": 9, "ott": 10, "ottobre": 10,
    "nov": 11, "novembre": 11, "dic": 12, "dicembre": 12,
}


def parse_data_flessibile(testo):
    """Cerca di estrarre una data da testo libero.

    Formati riconosciuti (giorno e mese anche a 1 cifra):
      9-2-2026    9/2/2026    09-02-2026    09/02/2026
      9-2-26      9/2/26      09-02-26      09/02/26
      9 febbraio 2026   9 feb 2026   (mesi italiani)
    Ritorna un datetime oppure None.
    """
    testo = testo.strip()

    match = re.search(r"(\d{1,2})[/\-](\d{1,2})[/\-](\d{2,4})", testo)
    if match:
        g, m, a = match.group(1), match.group(2), match.group(3)
        if len(a) == 2:
            a = "20" + a
        try:
            return datetime(int(a), int(m), int(g))
        except ValueError:
            pass

    match = re.search(r"(\d{1,2})\s+([a-zA-Z]+)\s+(\d{2,4})", testo)
    if match:
        g = int(match.group(1))
        m_txt = match.group(2).lower()
        a = match.group(3)
        if len(a) == 2:
            a = "20" + a
        m = _MESI_TXT.get(m_txt)
        if m:
            try:
                return datetime(int(a), m, g)
            except ValueError:
                pass

    return None


def lunedi_di(dt):
    """Ritorna il lunedi' della settimana che contiene dt."""
    return dt - timedelta(days=dt.weekday())


def numero_settimana(dt):
    """Numero di settimana ISO (1-53). Unica fonte: lo usano il nome dei fogli
    'Wnn' del riepilogo annuale e il nome della cartella della settimana
    nell'archivio, che devono coincidere."""
    return dt.isocalendar()[1]


_GIORNI_ACCENTATI = ["lunedì", "martedì", "mercoledì", "giovedì", "venerdì", "sabato", "domenica"]


def nome_giorno_accentato(dt):
    """'giovedì' per un giovedì (per i testi della GUI; i nomi senza accento
    di GIORNI_NOMI servono ai file e al log)."""
    return _GIORNI_ACCENTATI[dt.weekday()]


def descrivi_settimana(lunedi):
    """'da lunedì 12/10 a domenica 18/10/2026' per la settimana che inizia a ``lunedi``."""
    domenica = lunedi + timedelta(days=6)
    return (f"da lunedì {lunedi.strftime('%d/%m')} "
            f"a domenica {domenica.strftime('%d/%m/%Y')}")


def descrivi_quando(dt, adesso):
    """'oggi 14:32' / 'ieri 09:10' / '12/10/2026': quando e' stato modificato un file."""
    giorni = (adesso.date() - dt.date()).days
    if giorni == 0:
        return f"oggi {dt.strftime('%H:%M')}"
    if giorni == 1:
        return f"ieri {dt.strftime('%H:%M')}"
    return dt.strftime("%d/%m/%Y")


# ============================================================
# Concentrazione e soglie
# ============================================================
def _concentrazione_arrotondata(conta, fattore, giorni=1):
    """Come ROUND del template Excel: un solo arrotondamento, dopo la divisione."""
    valore = Decimal(conta) * Decimal(str(fattore)) / giorni
    return float(valore.quantize(Decimal("0.1"), rounding=ROUND_HALF_UP))


def concentrazione(conta, fattore):
    """Unico punto di calcolo conta -> concentrazione (p/m3). Ritorna float
    arrotondato a 1 decimale, o None se la conta e' 0."""
    if not conta:
        return None
    return _concentrazione_arrotondata(conta, fattore)


FATTORE_MAX = 100


def interpreta_fattore(testo):
    """Legge il fattore di conversione scritto dall'utente ('0,4' o '0.4').
    Ritorna un float > 0; solleva ValueError con un messaggio chiaro altrimenti."""
    pulito = str(testo).strip().replace(",", ".")
    try:
        valore = float(pulito)
    except ValueError:
        raise ValueError(f"'{str(testo).strip()}' non e' un numero. "
                         "Scrivi ad esempio 0,4.") from None
    if not math.isfinite(valore) or valore <= 0 or valore > FATTORE_MAX:
        raise ValueError(f"Il fattore deve essere un numero maggiore di 0 "
                         f"e non oltre {FATTORE_MAX}.")
    return valore


def parse_soglia_max(testo):
    """Estrae il valore massimo da un range come '0 - 0,5', '< 1', '> 50'.
    Ritorna un float."""
    if not testo:
        return 0.0
    testo = str(testo).strip().replace(",", ".")
    if testo.startswith(">"):
        return float("inf")
    m = re.match(r"<\s*([\d.]+)", testo)
    if m:
        return float(m.group(1)) - 0.1
    m = re.search(r"([\d.]+)\s*[-–]\s*([\d.]+)", testo)
    if m:
        return float(m.group(2))
    m = re.match(r"([\d.]+)", testo)
    if m:
        return float(m.group(1))
    return 0.0


def parse_soglie(righe):
    """righe: iterabile di (nome, testo_assente, testo_bassa, testo_media).
    Ritorna dict {nome: (max_assente, max_bassa, max_media)}."""
    soglie = {}
    for nome, t_assente, t_bassa, t_media in righe:
        if not nome or not isinstance(nome, str):
            continue
        nome = nome.strip()
        if not t_assente or not any(c.isdigit() for c in str(t_assente)):
            continue
        soglie[nome] = (
            parse_soglia_max(t_assente),
            parse_soglia_max(t_bassa),
            parse_soglia_max(t_media),
        )
    return soglie


def livello(valore, soglia_tuple):
    """Ritorna il livello ('assente','bassa','media','alta') per un valore p/m3."""
    max_ass, max_bas, max_med = soglia_tuple
    if valore is None or valore <= max_ass:
        return "assente"
    if valore <= max_bas:
        return "bassa"
    if valore <= max_med:
        return "media"
    return "alta"


def soglia_famiglia(soglie, famiglia):
    """(max_assente, max_bassa, max_media) di una famiglia: dal file soglie, poi dal
    ripiego, poi un default. Unico punto di scelta (GUI, Word ed Excel)."""
    return soglie.get(famiglia, SOGLIE_FALLBACK.get(famiglia, (0.9, 19.9, 39.9)))


LIVELLO_COLORE_WORD = {
    "assente": "92D050",
    "bassa": "FFFF00",
    "media": "FFC000",
    "alta": "C00000",
}
# Colori (bg, fg) per il livello nella GUI (stessa palette del template Excel)
LIVELLO_COLORE_GUI = {
    "assente": ("#00B050", "#FFFFFF"),
    "bassa":   ("#FFD966", "#000000"),
    "media":   ("#F4B084", "#000000"),
    "alta":    ("#FF0000", "#FFFFFF"),
}


@dataclass
class RigaBollettino:
    nome_ita: str
    nome_eng: str
    concentrazioni: list       # 7 valori (float)
    livelli_giorno: list       # 7 livelli, uno per concentrazione dello stesso giorno
    media: float
    livello_media: str


def righe_bollettino(conteggi, fattore, soglie):
    """Calcola le righe del bollettino a partire dai conteggi grezzi.

    conteggi: {codice: [v_lun..v_dom]} (conta grezza per giorno)
    soglie: {famiglia: (max_assente, max_bassa, max_media)}
    Ritorna la lista di RigaBollettino per le specie con almeno un dato > 0,
    nell'ordine di BOLLETTINO_RIGHE (identico a quello del bollettino Word).

    Ogni giorno e' colorato secondo la propria concentrazione (non secondo
    la media settimanale): e' l'unico punto di calcolo del colore, usato sia
    dall'anteprima GUI sia dal bollettino Word, cosi' i due non possono
    divergere.
    """
    righe = []
    for nome_ita, nome_eng, codici, famiglia in BOLLETTINO_RIGHE:
        totali_giorno = somma_codici(conteggi, codici)
        if not any(v > 0 for v in totali_giorno):
            continue
        conc = [concentrazione(v, fattore) or 0.0 for v in totali_giorno]
        media = _concentrazione_arrotondata(sum(totali_giorno), fattore, giorni=7)
        soglia_tuple = soglia_famiglia(soglie, famiglia)
        righe.append(RigaBollettino(
            nome_ita=nome_ita, nome_eng=nome_eng,
            concentrazioni=conc,
            livelli_giorno=[livello(c, soglia_tuple) for c in conc],
            media=media,
            livello_media=livello(media, soglia_tuple),
        ))
    return righe


# ============================================================
# Interpretazione dei comandi da tastiera
# ============================================================
@dataclass
class Inserisci:
    codice: str
    quantita: int


class Ripeti:
    """Comando '.': ripete l'ultimo codice inserito."""


@dataclass
class Azione:
    """Comando a singola lettera: h, r, w, l, b, c, n, f, s, u, d, q."""
    lettera: str


@dataclass
class ComandoNonValido:
    messaggio: str


_RE_QUANTITA = re.compile(r"^(\d{1,2})[xX*](\d+)$")
_LETTERE_AZIONE = set("hrwlbcnfsudq")


def interpreta_comando(testo):
    """Interpreta l'input utente durante una sessione giorno.
    Ritorna Inserisci, Ripeti, Azione o ComandoNonValido."""
    testo = testo.strip()
    if not testo:
        return ComandoNonValido("")

    cmd = testo.lower()
    if cmd == ".":
        return Ripeti()
    if cmd in _LETTERE_AZIONE:
        return Azione(cmd)

    quantita = 1
    codice = testo
    match = _RE_QUANTITA.match(testo)
    if match:
        codice = match.group(1)
        quantita = int(match.group(2))
        if quantita < 1 or quantita > 100:
            return ComandoNonValido("Quantita' non valida (1-100).")

    codice = normalizza_codice(codice)
    if not codice_valido(codice):
        return ComandoNonValido(f"Codice non riconosciuto: {testo}")

    return Inserisci(codice=codice, quantita=quantita)


# ============================================================
# Interpretazione dei comandi vocali
#
# La voce e' una seconda sorgente di comandi: produce gli stessi oggetti
# di interpreta_comando() (Inserisci, Ripeti, Azione, ComandoNonValido).
# Solo azioni reversibili sono raggiungibili a voce: salvare, chiudere la
# giornata o uscire restano da tastiera/pulsante, cosi' un falso
# riconoscimento non puo' chiudere o perdere nulla.
#
# Parola di attivazione (come "Count" in EcoCount, Allen & Sewell 2014): ogni
# frase deve iniziare con "conta" ("conta ventiquattro", "conta annulla").
# La grammatica chiusa da sola non basta: "due", "tre", "sei" sono parole
# comuni e una conversazione in laboratorio le registrerebbe come granuli.
# Disattivabile con la chiave "parola_attivazione" di pollencounter.cfg.
# ============================================================
PAROLA_ATTIVAZIONE_DEFAULT = "conta"
QUANTITA_VOCALE_MIN = 1          # "conta acero per uno" vale come "conta acero"
QUANTITA_VOCALE_MAX = 20

_UNITA = ["", "uno", "due", "tre", "quattro", "cinque", "sei", "sette",
          "otto", "nove", "dieci", "undici", "dodici", "tredici",
          "quattordici", "quindici", "sedici", "diciassette", "diciotto",
          "diciannove"]
_DECINE = {2: "venti", 3: "trenta", 4: "quaranta", 5: "cinquanta"}

# Forme parlate aggiuntive rispetto a codice (a numero) e nome in CODICI_SPECIE.
# Gia' normalizzate (minuscolo, senza accenti). Estendibili dall'utente con la
# chiave "sinonimi_vocali" di pollencounter.cfg (vedi sessione.leggi_sinonimi_vocali).
SINONIMI_VOCALI_DEFAULT = {
    "01": ["aceracee", "acero", "aceri"],
    "03": ["betulacee"],
    "04": ["ontano"],
    "05": ["betulla"],
    "06": ["cannabacee", "canapa", "luppolo"],
    "07": ["cheno amarantacee", "amaranto"],
    "08": ["composite", "asteracee"],
    "09": ["altre composite"],
    "12": ["corilacee"],
    "14": ["carpino bianco", "carpino"],
    "15": ["carpino nero"],
    "16": ["nocciolo"],
    "17": ["cupressacee taxacee", "cipresso", "cipressi", "cup"],
    "18": ["erica"],
    "20": ["fagacee"],
    "21": ["castagno"],
    "22": ["faggio"],
    "23": ["quercia"],
    "24": ["graminacee"],
    "25": ["ippocastano"],
    "26": ["noce"],
    "27": ["alloro", "lauro"],
    "28": ["mimosa"],
    "29": ["moracee", "gelso", "mora"],
    "30": ["mirto", "eucalipto"],
    "31": ["oleacee"],
    "32": ["altre oleacee", "altre olea", "altri olivi", "altri ulivi"],
    "33": ["frassino"],
    "34": ["ligustro"],
    "35": ["olivo", "ulivo", "olio"],
    "36": ["pinacee", "pino", "pini", "pinus"],
    "37": ["plantaginacee"],
    "38": ["platanacee", "platano", "platani"],
    "39": ["non identificati", "non identificato"],
    "40": ["poligonacee", "acetosa", "poligono", "poligoni"],
    "41": ["salicacee"],
    "42": ["pioppo", "pioppi"],
    "43": ["salice", "salici"],
    "44": ["tiliacee", "tiglio", "tigli"],
    "45": ["ulmacee", "olmo", "olmi"],
    "46": ["ombrellifere"],
    "47": ["urticacee", "ortica", "ortiche"],
}

# Nomi che il modello vocale piccolo non conosce (latini, di famiglia): non si
# possono aggiungere al suo dizionario, quindi si riconoscono come sequenze di
# parole che conosce e che, pronunciate, suonano uguale ("betulacee" ->
# "bet ula cee"). {nome leggibile: (codice, [trascrizioni])}. Le trascrizioni
# sono quelle che il riconoscitore ha davvero restituito ascoltando il nome
# (voce di sintesi, varie velocita' e altezze), poi potate misurando l'effetto
# sulle specie che gia' funzionavano: ogni frammento di parola in piu' nella
# grammatica rischia di "rubare" parole vere (es. "plata nus" faceva perdere
# "platani"). Per questo ce ne sono poche per nome e alcune specie (platanus,
# urticacee) non ne hanno: si dicono col numero o col nome comune.
# Vedi CHANGELOG. Il nome leggibile resta quello mostrato all'utente.
PRONUNCE_VOCALI = {
    "betulacee": ("03", ["bet ula cee"]),
    "alnus": ("04", ["al nus"]),
    "corilacee": ("12", ["cor ila cee", "cori lac ee"]),
    "carpinus ostria": ("13", ["car pinus ost ria", "carpi nus ost ria"]),
    "carpino ostria": ("13", ["carpi ost ria", "carpino ost ria"]),
    "ostria": ("15", ["ost ria"]),
    "corilus": ("16", ["cori lus", "cor il us"]),
    "euforbia": ("19", ["eu fo rb ia", "eu for bia"]),
    "fagacee": ("20", ["fa gac ee", "fag ac ee", "fa gac"]),
    "oleacee": ("31", ["olea cee"]),
    "salicacee": ("41", ["salica cee", "sal ica cee"]),
    "plantago": ("37", ["plan tago"]),
    "piantaggine": ("37", ["pian tag gine"]),
    "plantagine": ("37", ["planta gine", "plan tag ine"]),
    "poligonacee": ("40", ["poli gon ace"]),
    "ulmacee": ("45", ["ulma cee"]),
    "ombrellifere": ("46", ["ombrelli fere", "ombre lli fere"]),
    "ombrellifera": ("46", ["ombrelli fera", "ombre lli fera"]),
    "alternaria": ("48", ["alte rna ria", "alterna ria", "alt erna ria", "alte rn aria"]),
    "alternarie": ("48", ["alterna rie", "alte rna rie", "alt erna rie", "alte rn arie"]),
    "botrite": ("49", ["bot rite"]),
    "botriti": ("49", ["bot riti"]),
    "cladosporio": ("50", ["cla do spo rio", "cla dos po rio"]),
    "cladospori": ("50", ["cla dos pori"]),
    "curvularia": ("51", ["cur vu laria", "cur vu la ria"]),
    "epicocco": ("52", ["epico cco", "epi cocco", "epic oc co"]),
    "epicocchi": ("52", ["epic occhi", "epi cocchi", "epi coc chi"]),
    "epicoccum": ("52", ["epi coc cum"]),
    "elmintosporio": ("53", ["elmi nto spo rio", "elm into spo rio", "elm int osp orio"]),
    "elmintospori": ("53", ["elm int osp ori"]),
    "pitomices": ("54", ["pit omi ces"]),
    "pleospora": ("55", ["ple osp ora"]),
    "pleospore": ("55", ["ple osp ori", "ple osp ore"]),
    "politrincio": ("56", ["po lit rin cio", "poli trinci o"]),
    "politrincium": ("56", ["poli trinci um", "po lit rin ci um"]),
    "stemfilio": ("57", ["stem fi lio", "stem fil io"]),
    "tetraploa": ("58", ["tet rap loa"]),
    "torula": ("59", ["tor ula"]),
}
TRASCRIZIONI_VOCALI = {t: nome for nome, (_, ts) in PRONUNCE_VOCALI.items() for t in ts}
PAROLE_CON_PRONUNCIA = frozenset(p for nome in PRONUNCE_VOCALI for p in nome.split())


class Totale:
    """Comando vocale 'totale': il PC legge il totale del giorno (sola lettura)."""


COMANDI_VOCALI = {
    "annulla": Azione("u"),
    "ripeti": Ripeti(),
    "ancora": Ripeti(),
    "totale": Totale(),
}


def numero_in_parole(n):
    """Numero 1-59 in lettere italiane, senza accenti ('tre' -> 'ventitre')."""
    if not 1 <= n <= 59:
        raise ValueError(f"Numero fuori intervallo: {n}")
    if n < 20:
        return _UNITA[n]
    base = _DECINE[n // 10]
    unita = n % 10
    if unita == 0:
        return base
    if unita in (1, 8):               # elisione: ventuno, ventotto
        base = base[:-1]
    return base + _UNITA[unita]


def normalizza_parlato(testo):
    """Minuscolo, senza accenti ne' punteggiatura, spazi singoli."""
    testo = unicodedata.normalize("NFD", testo.lower())
    testo = "".join(c for c in testo if not unicodedata.combining(c))
    testo = re.sub(r"\([^)]*\)", " ", testo)      # '(somma c+o)' non si pronuncia
    testo = re.sub(r"[^a-z0-9]+", " ", testo)
    return testo.strip()


def costruisci_vocabolario_vocale(extra=None, attivazione=PAROLA_ATTIVAZIONE_DEFAULT):
    """Ritorna (vocabolario, avvisi): vocabolario = {frase parlata: codice}.

    Per ogni codice: il numero in lettere, il nome in CODICI_SPECIE e i
    sinonimi (default + 'extra' dell'utente). Una frase che porterebbe a due
    codici diversi viene scartata dalla seconda comparsa e segnalata in
    'avvisi' (testi in italiano, mostrabili all'utente)."""
    vocabolario = {}
    avvisi = []

    def aggiungi(frase, codice, origine):
        frase = normalizza_parlato(frase)
        if not frase:
            return
        if frase in COMANDI_VOCALI or frase == "per" or (attivazione and frase == attivazione):
            avvisi.append(f"'{frase}' ({origine}) e' una parola riservata della voce: ignorata.")
            return
        esistente = vocabolario.get(frase)
        if esistente is not None and esistente != codice:
            avvisi.append(f"'{frase}' indica sia {esistente} sia {codice}: "
                          f"tengo {esistente}, ignoro {codice}.")
            return
        vocabolario[frase] = codice

    for codice, nome in CODICI_SPECIE.items():
        aggiungi(numero_in_parole(int(codice)), codice, "numero")
        aggiungi(nome, codice, "nome")
    def aggiungi_sinonimi(sorgente, origine):
        for codice, forme in sorgente.items():
            codice = normalizza_codice(str(codice))
            if not codice_valido(codice):
                avvisi.append(f"Sinonimi per un codice inesistente: {codice}.")
                continue
            for forma in forme:
                aggiungi(forma, codice, origine)

    aggiungi_sinonimi(SINONIMI_VOCALI_DEFAULT, "sinonimo")
    for codice, trascrizioni in PRONUNCE_VOCALI.values():
        for trascrizione in trascrizioni:
            aggiungi(trascrizione, codice, "pronuncia")
    aggiungi_sinonimi(extra or {}, "sinonimo personale")
    return vocabolario, avvisi


def costruisci_grammatica(vocabolario, attivazione=PAROLA_ATTIVAZIONE_DEFAULT):
    """Elenco di tutte le frasi che il riconoscitore puo' restituire, ciascuna
    preceduta dalla parola di attivazione (se non vuota)."""
    frasi = set(COMANDI_VOCALI)
    for frase in vocabolario:
        frasi.add(frase)
        for q in range(QUANTITA_VOCALE_MIN, QUANTITA_VOCALE_MAX + 1):
            frasi.add(f"{frase} per {numero_in_parole(q)}")
    if attivazione:
        frasi = {f"{attivazione} {f}" for f in frasi}
    return sorted(frasi)


def _quantita_da_parole(testo):
    for q in range(QUANTITA_VOCALE_MIN, QUANTITA_VOCALE_MAX + 1):
        if numero_in_parole(q) == testo:
            return q
    return None


def interpreta_vocale(testo, vocabolario, attivazione=PAROLA_ATTIVAZIONE_DEFAULT):
    """Interpreta una frase riconosciuta dalla voce. Stessi tipi di
    interpreta_comando() piu' Totale. Il testo fuori vocabolario o senza la
    parola di attivazione ('[unk]', rumore di fondo) da' ComandoNonValido con
    messaggio vuoto: va scartato in silenzio."""
    if "[unk]" in testo.lower():
        return ComandoNonValido("")
    frase = normalizza_parlato(testo)
    if attivazione:
        prefisso = attivazione + " "
        if not frase.startswith(prefisso):
            return ComandoNonValido("")
        frase = frase[len(prefisso):].strip()
    if not frase:
        return ComandoNonValido("")
    if frase in COMANDI_VOCALI:
        return COMANDI_VOCALI[frase]

    quantita = 1
    if " per " in frase:
        frase, _, parole_q = frase.rpartition(" per ")
        quantita = _quantita_da_parole(parole_q)
        if quantita is None:
            return ComandoNonValido(f"Quantita' non capita: {testo}")

    codice = vocabolario.get(frase)
    if codice is None:
        return ComandoNonValido("")
    return Inserisci(codice=codice, quantita=quantita)


def dividi_comandi_vocali(testo, attivazione=PAROLA_ATTIVAZIONE_DEFAULT):
    """Spezza una frase del riconoscitore in comandi separati: ogni parola di
    attivazione apre un nuovo comando e chiude il precedente ("conta acero
    conta pioppo per tre" -> ["conta acero", "conta pioppo per tre"]). Con
    pause brevi il riconoscitore fonde piu' comandi in una sola frase.

    Ritorna segmenti normalizzati, ciascuno col proprio prefisso, pronti per
    ``interpreta_vocale``; '[unk]' e' conservato. Cio' che precede la prima
    parola di attivazione si scarta e le attivazioni a vuoto ("conta conta
    acero") si ignorano. Senza parola di attivazione la frase e' un solo
    comando."""
    parole = []
    for token in testo.split():
        if token.lower() == "[unk]":
            parole.append("[unk]")
        else:
            parole.extend(normalizza_parlato(token).split())
    if not attivazione:
        return [" ".join(parole)] if parole else []

    chiave = attivazione.split()
    n = len(chiave)
    segmenti, corrente, i = [], None, 0
    while i < len(parole):
        if parole[i:i + n] == chiave:
            if corrente:
                segmenti.append(corrente)
            corrente = []
            i += n
            continue
        if corrente is not None:
            corrente.append(parole[i])
        i += 1
    if corrente:
        segmenti.append(corrente)
    return [" ".join(chiave + s) for s in segmenti]


def interpreta_vocale_sequenza(testo, vocabolario, attivazione=PAROLA_ATTIVAZIONE_DEFAULT):
    """Come ``interpreta_vocale`` ma per una frase con piu' comandi di seguito.
    Ritorna [(segmento, comando)] nell'ordine in cui sono stati detti; un
    segmento non valido non impedisce agli altri di essere eseguiti."""
    return [(s, interpreta_vocale(s, vocabolario, attivazione))
            for s in dividi_comandi_vocali(testo, attivazione)]
