# Changelog — Conta Pollinica

Log delle modifiche apportate al progetto, compilato al termine di ogni task.

---

## 2026-12-31

### Integrità dei riepiloghi e recupero delle sessioni

- Il riepilogo aggiorna il foglio Dati dell'anno anche se Excel ha aperto
  il Calendario. Somma conserva le specie già registrate. La scelta sui
  duplicati vale per la singola data e il foglio Wnn usa i conteggi finali.
- Una rettifica a zero dell'intera giornata richiede conferma. Due settimane
  ISO W01 nello stesso anno civile hanno fogli distinti.
- Anteprima e bollettini Word seguono il calcolo e l'arrotondamento del
  template Excel. La CLI cerca le soglie nella radice dell'archivio.
- Ogni file Excel o Word viene sostituito dopo la scrittura su un file
  temporaneo. Una data J3 illeggibile interrompe l'importazione.
- Il recupero conserva una copia del journal se l'ultima scrittura è
  incompleta. La CLI protegge le sessioni già presenti.

---

## 2026-10-16

### Archivio: una cartella per anno e per settimana, un solo modulo che decide i percorsi

**Problema.** Tutti i file finivano nella stessa cartella piatta: i
`Conta_Pollinica_*.xlsx`, i `Bollettino_ITA/ENG_*.docx`, il
`Riepilogo_Annuale_*.xlsx`, i journal `~sessione_*.jsonl` e il
`Cheatsheet_Codici_Specie.docx`. Da qui, difetti concreti:

1. Riepilogo annuale **sdoppiato**: annuale e bollettini venivano scritti in
   `percorso.parent` (la cartella dell'ultimo `.xlsx` salvato), non nella
   cartella di lavoro. Salvando il settimanale altrove,
   `esporta_riepilogo_annuale` non trovava il file e ne creava un secondo da
   zero, senza avvisare.
2. Nomi liberi in produzione: il primo salvataggio passava da
   `asksaveasfilename`, quindi nella cartella buona convivevano
   `Conta_Pollinica_16-03-2026-prova.xlsx`, `...test.xlsx`,
   `rifatto_ContaPoll_160226.xlsx`.
3. Per riconoscere i propri file il programma doveva **aprirli tutti**:
   `cerca_file_ripresa` prendeva ogni `*.xlsx` e cercava il foglio
   `riepilogo_settimana` (~0,25 s per file, con una cache apposita in
   `conta_righe_log`).
4. Journal orfani: `recupera_sessioni` guardava solo la cartella corrente,
   quindi dopo un "Cambia cartella..." i lavori non salvati diventavano
   invisibili (il pulsante "Apri un file da un'altra cartella..." accetta solo
   `.xlsx`).
5. Un errore su un'esportazione lasciava il programma a metà: in
   `_menu_operazioni_aggiuntive` non c'era `try/except`, quindi con il
   riepilogo annuale aperto in Excel il callback moriva con un traceback muto,
   i bollettini non venivano generati e non si tornava alla schermata iniziale
   (col journal già cancellato alla riga precedente).
6. La cartella si salvava sempre sotto `datetime.now().year`, mentre l'annuale
   usa l'anno del lunedì: a gennaio, lavorando su una settimana di dicembre, le
   due cose divergevano.

**Causa.** Nessun punto del programma decideva dove va un file: il nome nasceva
in quattro posti (`sessione.py:63`, `esportatori.py:752`, `:1007`, `:1077`,
`sessione.py:252`) e la cartella in altri tre (dialogo utente,
`percorso.parent`, `self.output_dir`).

**Correzione.**

- **Nuovo `codice/archivio.py`**, unico punto che conosce struttura e nomi:
  `nome_cartella_settimana`, `percorso_settimanale`, `percorso_annuale`,
  `percorso_bollettino`, `percorso_journal`, `percorso_elenco_codici`,
  `prepara_anno`/`prepara_settimana`/`prepara_in_corso`, `elenca`,
  `piano_riordino`/`esegui_riordino`, `archivia_originale`. Nessun openpyxl:
  solo `mkdir`/`stat`/`glob`/`move`.
- **Struttura:** radice scelta una volta, dentro `<anno>/` con
  `Riepilogo_Annuale_<anno>.xlsx` e `S<nn>_<AAAA-MM-GG>/` per ogni settimana
  (dati + i due bollettini); journal non salvati in `in_corso/`, elenco codici
  nella radice. Anno civile del lunedì (come l'annuale) e numero di settimana
  ISO: lunedì 29-12-2025 è `2025/S01_2025-12-29`. I nomi dei file non cambiano.
- **`dominio.numero_settimana(lunedi)`**: il numero ISO ha una sola fonte, usata
  dai fogli `Wnn` dell'annuale (`esportatori.py:450`, `:468`) e dal nome della
  cartella. Anche `NOME_SOGLIE`/`NOME_TEMPLATE` stanno in `archivio` e
  `esportatori` li riusa (`TEMPLATE_FILE`, `SOGLIE_FILE_NOME`).
- **`sessione.py`**: `leggi_radice_archivio`/`salva_radice_archivio` (chiave
  `archivio` del cfg, con ripiego sulla chiave per anno più recente, quindi un
  `pollencounter.cfg` esistente continua a funzionare — difetto 6);
  `leggi/salva_riordino_rifiutato`; `recupera_sessioni` cerca in `in_corso/` e
  anche nella radice, dove i journal stavano prima (difetto 4);
  `nome_journal`/`nome_file_default` delegano i nomi ad `archivio`.
- **Salvataggio senza dialogo** (GUI e CLI): il `.xlsx` va sempre in
  `<radice>/<anno>/S<nn>_<data>/Conta_Pollinica_<data>.xlsx` (difetto 2). Per
  una copia fuori dall'archivio: GUI `File > "Salva una copia altrove..."`,
  CLI un percorso digitato invece di Invio.
- **Annuale nella cartella dell'anno, bollettini in quella della settimana**
  (difetto 1); `esporta_riepilogo_annuale` e `genera_bollettini_word` creano la
  cartella di arrivo se manca, come già faceva `esporta_xlsx`.
- **Elenco iniziale: una riga per settimana** (`archivio.elenca`), con il lavoro
  non salvato e il `.xlsx` della stessa settimana nella stessa voce invece di
  due righe scollegate. Si costruisce dai nomi delle cartelle, senza aprire
  nessun file (difetto 3); `cerca_file_ripresa` resta solo per i file della
  vecchia cartella piatta con un nome fuori schema.
- **Riordino dei file preesistenti**, proposto e non imposto: riquadro nella
  schermata iniziale, dialogo con l'anteprima `da -> a` file per file,
  `shutil.move` che **non sovrascrive mai** (una destinazione già occupata
  diventa un "non spostato" con il motivo), resoconto `_riordino_<data>.txt`
  nella radice. "Lascia come sono" non lo richiede più. I file il cui nome non
  dice la settimana vanno in `da_controllare/` invece di essere attribuiti a
  indovinare, e restano nell'elenco iniziale (quindi apribili). Soglie
  personalizzate, template ed elenco codici non vengono mai spostati.
- **Errori di esportazione non fatali** (difetto 5): `_esporta_protetto` in GUI
  e CLI, messaggio in italiano che dice cosa fare, e ritorno alla schermata
  iniziale in un `finally`.
- Guida F1, `ISTRUZIONI.txt`, le tre guide per sistema, `README.md`,
  `CLAUDE.md` e `pollencounter.cfg.esempio` aggiornati.

**Verifiche.** 243 test (`python3 -m unittest discover -s tests`), fra cui il
nuovo `tests/test_archivio.py` (25 test: nomi, caso limite della settimana ISO a
cavallo d'anno, elenco su struttura nuova/piatta/mista, nessuna apertura di
file, riordino che non sovrascrive, `archivia_originale`). Giro completo della
GUI sotto Xvfb su una copia dei dati reali: elenco iniziale, nuova settimana,
inserimenti, salvataggio senza dialogo, annuale e bollettini nelle cartelle
giuste, errore di esportazione gestito. CLI: journal interrotto in `in_corso/`
recuperato e rigiocato, salvataggio e esportazioni nelle cartelle giuste,
nessun file sciolto nella radice. Il riordino è stato provato anche sui 22 file
reali di `letture_settimanali/` (nessuna perdita: 23 file prima, 23 dopo).

**Eseguibile Windows.** `--hidden-import archivio` aggiunto a
`windows/build_exe.bat`, `mac/build_app.sh` e alla skill `build-windows-exe`,
altrimenti il modulo nuovo potrebbe non finire nel bundle.
`windows/Conta_Pollinica.exe` ricompilato (Wine + PyInstaller, con la lettura
vocale, 81 MB): il PYZ contiene `archivio` con tutte le funzioni nuove,
`dominio.numero_settimana` e `sessione.leggi_radice_archivio`, e l'exe si avvia
sotto Wine. Resta non provato su un Windows vero (microfono e SAPI5), come
sempre.

---

## 2026-10-15

### Bollettino dell'.xlsx esportato: colori per livello (assente/bassa/media/alta)

**Problema:** nelle due tabelle del bollettino del foglio `riepilogo_settimana`
(righe 73-110, colonne E-L e Q-X) le celle comparivano bianche, o colorate con
soglie diverse da quelle del programma.

**Causa:** le regole del template salvavano il colore solo come `fgColor`, mentre
Excel nei formati condizionali legge `bgColor`; le soglie erano numeri scritti a
mano in `applica_formattazione.py`, non quelli di `concentrazioni_polliniche.xlsx`
(unica fonte per GUI e Word).

**Correzione:**
- `dominio.py`: `soglia_famiglia(soglie, famiglia)` (file, poi ripiego, poi
  default), usata da `righe_bollettino` e dall'esportatore.
- `esportatori.py`: `colora_bollettino(ws, soglie)` rifa' a ogni esportazione le
  regole di E76:L110 e Q76:X110 (4 regole per riga, stessa semantica di
  `dominio.livello`, `stopIfTrue`), con riempimento fg+bg e colori di
  `LIVELLO_COLORE_WORD` (testo bianco sull'"alta"); `esporta_xlsx(..., soglie=None)`
  le carica da sola se non passate. La GUI passa `self.soglie`.
- Test: `TestColoraBollettino` (regole su ogni riga e su entrambe le tabelle,
  soglie dal file esterno, bgColor, corrispondenza righe template/`BOLLETTINO_RIGHE`),
  `TestSogliaFamiglia`. Verificato in LibreOffice (PDF).
- `ISTRUZIONI.txt` aggiornato.

### Aiuto (F1): finestra ordinata e ridimensionabile

**Problema:** su Linux F1 apriva un messagebox con font proporzionale e larghezza
fissa: le colonne allineate con spazi e gli a-capo manuali si sfasavano, la
finestra non si ridimensionava e non aveva una dimensione adatta al testo.

**Causa:** `_mostra_aiuto` mostrava `HELP_TEXT`/`HELP_AVVIO` (stringhe
preformattate) con `messagebox.showinfo`.

**Correzione:** `polline_counter_gui.py`: `HELP_TEXT`/`HELP_AVVIO` diventano liste
di blocchi (titolo / testo / voci chiave-descrizione); `_finestra_aiuto` li
mostra in un `Toplevel` non modale (la voce resta attiva), ridimensionabile, con
`Text` a capo automatico e rientro sospeso (la descrizione resta allineata alla
colonna delle chiavi), barra di scorrimento, dimensione iniziale in base al
contenuto e allo schermo, centrata; una sola istanza; Esc/F1 chiudono; pulsanti
"Guida completa..." e "Chiudi". `_posizione_centrata` condiviso con
`_prepara_dialogo`. Guide (Linux, Mac, Windows, `ISTRUZIONI.txt`) aggiornate.


### Rimozione dei lavori interrotti dalla schermata iniziale

**Problema:** un `~sessione_*.jsonl` che non serviva piu' (prove, settimane
abbandonate) non si poteva eliminare dal programma: restava per sempre e il
riquadro giallo di "lavoro non salvato" compariva a ogni avvio. Il riquadro
inoltre proponeva solo la sessione piu' recente.

**Causa:** la schermata iniziale sapeva solo riprendere i journal, non
rimuoverli.

**Correzione:**
- `sessione.py`: `rimuovi_sessioni(paths)` cancella i journal e ritorna quelli
  non rimovibili (un file gia' sparito non e' un errore).
- `polline_counter_gui.py`: il riquadro giallo ha "Riprendi" (il piu' recente) e
  "Scegli o rimuovi..." (`_dialog_sessioni_interrotte`: selezione multipla,
  Riprendi / Rimuovi selezionate / Rimuovi tutte); nuovo pulsante "Rimuovi non
  salvato" nell'elenco principale (solo righe "Non salvato", mai gli `.xlsx`).
  Un solo percorso, `_rimuovi_sessioni_interrotte`: conferma (default "No") con
  numero di operazioni che andranno perse, cancellazione definitiva, errore
  chiaro se un file non si rimuove. `_aggiorna_pulsanti_avvio` abilita i pulsanti.
- `tests/test_sessione.py`: `test_rimuovi_sessioni`.
- Guide (Linux, Mac, Windows, `ISTRUZIONI.txt`), guida F1 e `CLAUDE.md` aggiornati.
- Provato sotto Xvfb con e senza `sv_ttk` (3 journal finti: rimozione di due,
  poi di tutti, riquadro giallo che scompare, ripresa dal dialogo). 201 test ok.
  La CLI e' invariata. Exe Windows ricompilato con la voce (Wine, ~81 MB): contiene
  `rimuovi_sessioni` e il nuovo dialogo, si avvia sotto Wine (non provato su Windows vero).

### Inserimenti sempre piu' lenti al crescere delle specie contate

**Problema:** a ogni inserimento l'aggiornamento della GUI era un po' piu'
lento, dando un senso di "attivita' a singhiozzo" (molto piu' marcato su
Windows che su Linux).

**Causa:** `_refresh_tabs` ridisegnava tutto a ogni inserimento, anche le
schede non visibili: la griglia del Bollettino distruggeva e ricreava 9
`tk.Label` per ogni specie presente (con 59 specie, 324 widget: ~52 ms su ~65
ms totali su Linux/X11; su Windows ogni widget e' una finestra nativa e costa
di piu') e le due tabelle venivano svuotate e riempite da capo. Il costo
cresceva con le specie trovate. Il registro (anche a 3000 righe) e il journal
non c'entrano. Il difetto c'era gia' prima del restyling di oggi.

**Correzione** (`polline_counter_gui.py`):
- Bollettino: intestazione e celle create una volta sola alla prima comparsa
  della specie (riga di griglia = posizione in `BOLLETTINO_RIGHE`), poi
  `config()` solo sulle celle il cui testo/colore cambia; le specie tornate a
  zero si nascondono con `grid_remove()`. I livelli e i colori vengono sempre da
  `dominio.righe_bollettino` (unica fonte, invariata).
- Si ridisegna solo la scheda visibile; le altre risultano "sporche"
  (`_tab_sporche`) e si aggiornano all'apertura (`<<NotebookTabChanged>>`).
- Tabelle Settimanale/Giornaliero: righe con `iid` stabile (`_aggiorna_tabella`),
  aggiornate sul posto; ricostruzione completa solo quando una specie compare
  o sparisce (come effetto, lo scorrimento non salta piu').
- Misure (Xvfb, 59 specie): per inserimento ~70 ms -> ~16 ms sulla scheda
  Settimanale, ~75 ms -> ~5 ms sul Bollettino, ora quasi costante.

### Fattore di conversione modificabile dall'utente

**Problema:** la tab Bollettino mostrava "Fattore: 0.4" ma il valore non era
modificabile: chi lavora con un fattore diverso doveva correggere a mano le
celle nei file Excel.

**Causa:** `Settimana.fattore` esisteva (usato da anteprima GUI, `.xlsx` e Word)
ma non c'era alcun modo di cambiarlo, ne' di registrarne il cambio nel journal.

**Correzione:**
- `dominio.py`: `interpreta_fattore()` (accetta "0,4" e "0.4", rifiuta valori non
  numerici, <= 0 o > 100 con messaggio chiaro); la lettera `f` diventa un'`Azione`.
- `sessione.py`: `Settimana.imposta_fattore()` (notifica la GUI e scrive l'evento
  `"fattore"` nel journal); `ripristina_da_journal` lo rigioca dopo un crash.
- `polline_counter_gui.py`: pulsante "Cambia fattore..." nella tab Bollettino, voce
  Modifica > "Fattore di conversione...", comando `f`; tutti passano da
  `_esegui_azione("f")` -> `_dialog_fattore`. Il ridisegno arriva dal callback
  `on_change`. L'etichetta mostra `{fattore:g}`.
- `polline_counter.py`: comando `f` anche nella CLI (`cambia_fattore`).
- Il fattore vale per la settimana aperta (resta nella cella Q3 del `.xlsx` e viene
  riletto alla riapertura); il Riepilogo Annuale mantiene il proprio fattore unico e
  mostra l'avviso gia' esistente se e' diverso. Non e' comandabile a voce.
- Guide (`ISTRUZIONI.txt`, mac, windows) aggiornate; test aggiunti (200 ok).

### GUI: stile Windows 11, menu, schermata iniziale piu' ricca, pulsante Esci

**Problema:** per utenti non informatici la GUI sembrava "da tecnici": pulsanti `tk`
classici, font monospace ovunque, registro nero stile terminale, nessun menu e nessun
modo di uscire dalla schermata iniziale. Il tema `sv_ttk` (gia' nell'exe) agiva solo
sui pochi widget `ttk` e solo su Windows. In piu': "Nuova settimana" su una settimana
gia' iniziata **sovrascriveva in silenzio** il journal con il lavoro non salvato
(`Journal.avvia` apre in `"w"`); lo stesso riprendendo un `.xlsx` la cui settimana
aveva un journal interrotto.

**Causa:** widget `tk.*` ovunque, tema attivato solo in `main()` per `win32`,
schermata iniziale minima senza controlli sull'esistente.

**Correzione:**
- `codice/polline_counter_gui.py`: `_imposta_tema()` attiva `sv_ttk` su tutte le
  piattaforme (ripiego `clam` con gli stessi nomi di stile se manca); widget convertiti
  a `ttk`; font proporzionale (`_UI_FONT`), palette in `_COLORI`; registro chiaro con
  righe colorate (inserimenti verdi, annulli arancio, errori rossi, `[voce]` blu);
  Beep/Voce/Ripeti a voce diventano interruttori (pulsante e menu condividono la
  `BooleanVar`); suggerimenti al passaggio del mouse; casella "Codice:" con pulsante
  "Invia"; "Esci (q)" rinominato "Chiudi settimana (q)" (salva e torna all'inizio).
- Barra dei menu (File, Modifica, Visualizza, Strumenti, Aiuto) e scorciatoie
  Ctrl+S, Ctrl+Z, Ctrl+Q, Ctrl+1..4, F1; ogni voce usa la stessa funzione del pulsante.
- Barra di stato: file corrente e "Modifiche non salvate" / "Salvato alle HH:MM".
- Schermata iniziale: intestazione con data, riquadro giallo "C'e' un lavoro non
  salvato" con "Riprendi", nuova settimana con frecce e anteprima del periodo (data
  non valida: messaggio rosso e pulsante disattivato), elenco con "Ultima modifica",
  barra in basso con cartella ("Cambia...", "Apri"), elenco codici stampabile, guida
  e **"Esci"**. Se per la settimana scelta esiste gia' un journal o un file `.xlsx`
  il programma chiede se riprenderlo; riprendere un `.xlsx` con journal interrotto
  della stessa settimana chiede conferma prima di cancellarlo.
- Dialoghi Correggi / Operazioni aggiuntive / Duplicati: `ttk`, centrati e modali
  (`_prepara_dialogo`, `grab_set`: ora la voce li ignora davvero, come descritto).
- Finestra minima 760x560 (era 720x480: con i widget di sv_ttk l'elenco e il registro
  si riducevano a nulla e SAB/DOM e le schede uscivano dal pannello).
- `codice/dominio.py`: `nome_giorno_accentato`, `descrivi_settimana`, `descrivi_quando`
  (test in `tests/test_dominio.py`, `TestDescrizioniGui`).
- Lanciatori Linux/macOS: "Nota" con il comando per `sv-ttk`; lanciatore Windows lo
  installa in silenzio se manca; `requirements.txt`, `README.md`, `ISTRUZIONI.txt` e le
  tre guide aggiornate (menu, scorciatoie, schermata iniziale, interruttori).

**Verifica:** 192 test OK; giro completo della GUI sotto Xvfb con e senza `sv_ttk`
(avvio, data non valida, nuova settimana, inserimenti, Ctrl+Z/Ctrl+S, interruttori,
Correggi, chiusura settimana, nuova settimana su journal/file esistenti, ripresa,
F1, Esci) con screenshot, anche alla dimensione minima. Non provato su Windows/macOS
reali; exe da ricompilare.

---

## 2026-10-15

### GUI: annullo a voce senza dialogo, errori di salvataggio, cache dei log

**Problema:** (1) con la conferma degli annulli ora attiva, il sesto "conta
annulla" a voce apriva un dialogo modale dentro `_gestisci_frase_vocale`: il
controllo "dialogo aperto = voce ignorata" era gia' superato, le frasi dette
nel frattempo restavano in coda e venivano eseguite alla chiusura. (2) Il
salvataggio, che ora riscrive sempre l'`.xlsx`, non gestiva gli errori di
scrittura: su Windows, con il file aperto in Excel, l'eccezione non compariva
da nessuna parte e la sessione non si chiudeva senza spiegazioni. (3) La
schermata iniziale mostrava per sempre una riga vuota al posto di "(N righe
log)" se la prima lettura del file falliva (file bloccato o in scrittura).
(4) `CLAUDE.md` descriveva ancora il ridisegno delle tab come "sincrono".

**Causa:** (`codice/polline_counter_gui.py`) `_annulla` chiedeva sempre la
conferma, anche da voce; `_salva` non catturava `OSError`. (`codice/sessione.py`)
`_conta_righe_log` ingoiava l'eccezione restituendo `""`, e `lru_cache` ricordava
quel risultato finche' data e dimensione del file non cambiavano.

**Correzione:**
- `_annulla(giorno_num, conferma=True)`: `_esegui_comando` passa
  `conferma=not fonte`, quindi da voce l'annullo e' sempre immediato (scelta
  concordata: il flusso a mani libere non va bloccato); da tastiera e pulsante
  la conferma resta.
- `_salva`: `OSError` in scrittura -> riga `ERRORE` nel log e finestra in
  italiano ("chiudilo e riprova", i dati restano nella sessione); ritorna
  `None`, quindi "Esci" non chiude la sessione. Il messaggio "Salvataggio
  annullato." si e' spostato dentro `_salva` (solo quando l'utente annulla la
  scelta del file).
- `sessione._conta_righe_log` lascia salire le eccezioni (che `lru_cache` non
  ricorda); `conta_righe_log` le cattura fuori dalla cache e restituisce `""`:
  al rientro successivo si riprova. Il workbook si chiude sempre (`finally`).
- Test: `TestContaRigheLog` in `tests/test_sessione.py` (conteggio, errore
  transitorio non in cache, file inesistente). 187 test OK.
- `CLAUDE.md` (ridisegno con `after_idle`, annullo a voce senza conferma) e
  `ISTRUZIONI.txt` (conferma solo da tastiera).

**Non applicato:** ridisegno della sola scheda visibile (era il punto 5 della
revisione, tenuto in sospeso). La CLI non gestisce `OSError` in
`esporta_xlsx`: mostra l'errore del sistema nel terminale.

---

## 2026-10-15

### Pulizia di tutti i moduli (`/simplify`): helper condivisi, codice morto, cache

**Problema:** logica ripetuta fra CLI, GUI e moduli (riga di log in `Settimana`
copiata 4 volte, "[cod] specie xQ" in 6 punti, regola di conferma degli annulli
in due copie, fill/grassetto delle specie in 6 punti di `esportatori.py`, somma
dei codici su 7 giorni in due funzioni), piu' codice morto e commenti su
architetture rimosse. La schermata iniziale riapriva ogni `.xlsx` (~0,25 s a
file) per contare le righe di log a ogni rientro.

**Causa:** copie successive della stessa logica nei vari moduli, cresciute con
le rifiniture dopo la riscrittura.

**Correzione:** nessun cambiamento nell'output (`.xlsx`/`.docx` confrontati
cella per cella con quelli della versione precedente: identici). I cambiamenti
di comportamento della GUI nello stesso commit (salvataggio in uscita, conferma
degli annulli, ridisegno differito delle schede) sono nella voce successiva.
- `dominio.py`: `somma_codici`, `posizione_codice` (da cui `codice_to_row` e le
  colonne/righe di `esportatori.py`), `descrivi_inserimento`,
  `annullo_richiede_conferma`; vocabolario vocale senza il test `is` sulla
  costante; tolti un controllo ridondante e una f-string senza segnaposto.
- `sessione.py`: `Settimana._registra_log`, `Settimana.nome_file_default`,
  `_scrivi_config`; `_leggi_config` ridotta a un `try`; `conta_righe_log`
  ricordata per file+data di modifica (`lru_cache`); tolta `totale_settimana`
  (mai usata).
- `esportatori.py`: `_fill_specie` / `_evidenzia_specie`; usa
  `GIORNI_ABBREV` e `Settimana.data_giorno`.
- `polline_counter.py` / `polline_counter_gui.py`: usano gli helper di
  `dominio`/`sessione`; eliminato lo stato `nome_ripreso` (era sempre
  uguale a `settimana.nome_origine`), il flag `uscita_richiesta` (mai letto), il valore
  di ritorno inutilizzato di `menu_uscita_salvataggio`; elenco dei giorni
  stampato da un'unica funzione.
- `voce.py`: `crea_motore_sintesi` senza il ramo duplicato.
- `script_aiuto/applica_formattazione.py`: tolte 4 costanti inutilizzate, i
  blocchi lato sinistro/destro uniti in un ciclo (risultato identico su una
  copia del template).
- Commenti sulla storia dei "difetti" e sull'architettura precedente tolti dai
  sorgenti (restano in questo file).

**Non applicato (da valutare):** `Settimana` che possiede il journal, classe
`SessioneLavoro` per avvio/salvataggio/uscita, soglie dello script del template
derivate da `dominio` (cambierebbe Cladosporium 100 -> 99,9), import pigri di
vosk/sounddevice (~0,3 s di avvio), cache del modello Vosk, ridisegno del solo
Bollettino visibile, setup dei test condiviso.

---

## 2026-10-15

### GUI: salvataggio in uscita, conferma degli annulli, ridisegno delle schede

**Problema:** (1) se un file era gia' stato salvato una volta e poi si
modificava, "Esci -> Salva" o la chiusura della finestra scrivevano "File
salvato" ed eliminavano il journal senza riscrivere l'`.xlsx`: le modifiche
successive al primo salvataggio andavano perse. (2) La conferma dopo 5 annulli
di fila non compariva mai, e dopo ogni modifica il cursore tornava alla casella
di inserimento anche se si stava scrivendo nel dialogo Correggi. (3) Una frase
vocale con piu' comandi ridisegnava le schede una volta per comando. (4) Nel
Giornaliero la larghezza minima delle colonne (60 px) non veniva rispettata.

**Causa:** (`codice/polline_counter_gui.py`) `_esci_sessione` e `on_closing`
usavano `percorso_salvato or _salva_come()` ed esportavano solo se il percorso
era nuovo; `_on_settimana_change` richiamava `_imposta_giorno_ui`, che azzera
`_undo_consecutivi` e riprende il focus; `_colonne_tabella` usava
`max(100, minimo)`.

**Correzione:**
- Un solo `_salva()` (chiede il percorso solo la prima volta, poi esporta
  sempre) usato da pulsante Salva, Esci e chiusura finestra; eliminati
  `_salva_rapido` e `_salva_come`.
- `_on_settimana_change` aggiorna solo l'etichetta del giorno
  (`_aggiorna_etichetta_giorno`); il resto resta in `_imposta_giorno_ui`, chiamata
  alla scelta del giorno.
- Le schede si ridisegnano con `after_idle` una volta per raffica di modifiche;
  le colonne della griglia del Bollettino si configurano una volta sola.
- Pulizia: un solo ciclo sui codici per Settimanale e Giornaliero,
  `_crea_tabella` per i tre `Treeview`, `dominio.descrivi_inserimento` per il testo "[cod] specie xQ",
  vocabolario vocale costruito una volta (`_costruisci_vocabolario_vocale`),
  rimossa `_frase_con_attivazione` (sempre vera sui segmenti di
  `dividi_comandi_vocali`), import di `datetime` in testa.

---

## 2026-10-13

### Finestra che si adatta da sola (dimensioni, pulsanti, schede)

**Problema:** all'avvio la finestra non era proporzionata ai contenuti: con poca
altezza i pulsanti sparivano, con poca larghezza servivano ~1000 px per vedere la
barra azioni, e le schede di destra non seguivano la finestra (divisorio e colonne
da riaggiustare ogni volta).

**Causa:** (`codice/polline_counter_gui.py`) widget che si espandono impacchettati
*prima* delle barre di pulsanti (Tk taglia per primi gli ultimi impacchettati);
dieci pulsanti in una riga sola; pannello destro `stretch="never"` con larghezza
fissa; colonne dei `Treeview` e celle del Bollettino con larghezze fisse.

**Correzione:**
- Dimensione iniziale 90% x 85% dello schermo (max 1400x900), centrata; minimo
  720x480. Dimensione e proporzione dei pannelli si ricordano in
  `pollencounter.cfg` (chiave `finestra`; `sessione.leggi_layout_finestra` /
  `salva_layout_finestra`, valori malformati ignorati, nessuna posizione salvata).
- Barre in basso impacchettate prima dei contenuti (schermata iniziale, pannello
  sinistro, totali delle schede, info del Bollettino, bottone dei Codici); la
  lista dell'avvio ha la scrollbar.
- `_BarraFluida`: i pulsanti azione vanno a capo da soli (fino a 4 righe a 720 px).
  Barra dei giorni con pulsanti che si dividono la larghezza.
- Divisorio proporzionale (`_divisione`, 55% di default), riapplicato a ogni
  ridimensionamento e aggiornato quando lo si trascina; mai sotto 330/380 px.
- Colonne dei `Treeview` con `_colonne_tabella` (numeriche strette, "Specie"
  elastica). Bollettino: colonne con peso (specie 3, giorni uguali), barra
  orizzontale solo se non ci sta nemmeno al minimo.
- Provato su schermo virtuale (Xvfb) a 720x480, 1000x600 e 1400x900: nessun
  pulsante fuori dalla finestra in nessuna delle schede.

### Conta vocale: piu' comandi di seguito nella stessa frase

**Problema:** dicendo "conta alternaria", "conta populus", "conta alnus"... di
seguito non veniva registrato nulla: le pause brevi facevano fondere a Vosk i
comandi in un'unica frase, che `interpreta_vocale` (un solo comando per frase)
scartava per intero come "sentito ma non in elenco".

**Causa:** `dominio.interpreta_vocale` interpretava la frase come un comando solo.
In piu' `voce.frase_da_risultato` scartava l'intera frase se *una* parola era
sotto soglia di confidenza: con frasi fuse un'incertezza cancellava tutti i comandi.

**Correzione:**
- `dominio.dividi_comandi_vocali` / `interpreta_vocale_sequenza`: ogni parola di
  attivazione chiude il comando precedente e ne apre uno nuovo; cio' che precede il
  primo "conta" si scarta; "conta" a vuoto ignorati; `[unk]` conservato.
- GUI (`_gestisci_frase_vocale`): esegue i comandi nell'ordine detto
  ("conta acero conta annulla" funziona); un comando non valido non blocca gli altri;
  conferme parlate unite in un'unica frase. `frase_completa` (chiusura anticipata)
  aspetta che tutti i comandi del parziale siano validi.
- `voce.frase_da_risultato`: la parola incerta diventa `[unk]` (il solo comando che
  la contiene viene scartato); frase di soli `[unk]` -> vuota.
- Provato con Vosk reale su audio sintetico (espeak-ng): 6 sequenze x pause di 0,15 /
  0,3 / 0,5 s = 18/18 corrette. Limite noto, non nuovo: con la voce sintetica
  "ontano" detto dopo un'altra parola puo' diventare "tago" (frammento della
  trascrizione di "plantago"); da tarare sulla voce reale.
- Test: `test_dominio.py` (sequenze, annulla in ordine, `[unk]`, attivazione vuota o
  personalizzata), `test_voce.py` (confidenza per parola), `test_sessione.py` (layout).

### Conta vocale: "per uno" accettato

**Problema:** "conta [specie] per uno" non veniva registrato (errore visto nella
prova del 12/10): il log mostrava "Quantita' non capita".

**Causa:** `QUANTITA_VOCALE_MIN = 2`: "per uno" non era nella grammatica e
`_quantita_da_parole("uno")` dava `None`.

**Correzione:** `dominio.QUANTITA_VOCALE_MIN = 1`: "X per uno" vale come una
occorrenza. La grammatica passa da 5264 a 5527 frasi ma le *parole* sono identiche
(Vosk vincola le parole, non le frasi): il riconoscimento delle altre frasi non cambia.
Aggiornati HELP_TEXT, `ISTRUZIONI.txt`, guide Linux/macOS/Windows, `README.md`,
`CLAUDE.md` ("da 1 a 20").


### Riepilogo annuale: fattore di conversione e concentrazioni come formule

**Problema:** il riepilogo annuale conteneva le concentrazioni come numeri
fissi e non indicava il fattore di conversione usato: impossibile verificarle
o correggerle (ad es. cambiando il fattore) senza rifare l'esportazione.

**Causa:** `scrivi_riga_annuale` e `scrivi_colonna_calendario` scrivevano
`round(conta * fattore, 1)` calcolato in Python; i fogli `Wnn` idem.

**Correzione:** (`codice/esportatori.py`)
- Foglio "Dati": cella unica del fattore `DS1` (etichetta "Fatt.conv" in `DR1`,
  angolo superiore destro della tabella concentrazioni, come `$Q$3` del
  template settimanale); concentrazioni `=IF(B4="","",B4*$DS$1)` (denominatore
  sempre bloccato, la conta cambia con la riga/colonna).
- Foglio "Calendario": ogni cella rimanda alla riga del foglio Dati
  (`='Dati 2026'!BL4`); eliminata la lettura del valore esistente per la
  modalita' "somma" (basta sommare la conta, le formule seguono).
- Fogli `Wnn`: fattore della settimana accanto al titolo CONCENTRAZIONI
  (`K`/`L`), concentrazioni a formula, media `=SUM(..)/7`.
- Se il file annuale ha gia' un fattore diverso da quello della settimana, non
  viene sovrascritto e un nuovo callback `avvisa(messaggio)` lo segnala (GUI:
  finestra + log; CLI: testo ASCII).
- I file creati prima (senza cella del fattore) sono migrati alle formule al
  primo aggiornamento; il fattore si ricava dai dati gia' presenti.
- `fullCalcOnLoad`: Excel/LibreOffice ricalcolano all'apertura (openpyxl non
  salva i valori calcolati).
- `polline_counter_gui.py` / `polline_counter.py`: passano `avvisa`.
- Test: `TestFattoreEFormuleAnnuale` (10 test). Verificato anche ricalcolando
  con LibreOffice: valori uguali a `dominio.concentrazione`, cambiando `DS1`
  si aggiornano Dati, Calendario e totali; migrazione di un file prodotto dal
  codice precedente corretta.

### Lettura vocale piu' veloce (chiusura anticipata della frase)

**Problema:** nel primo test su Windows il riconoscimento era lento: dopo
"conta specie" c'era una latenza notevole, ma in una conta vera le specie si
susseguono anche a meno di un secondo l'una dall'altra.

**Causa:** (misurata con Vosk reale su audio sintetico) Vosk dichiara finita
una frase solo dopo ~1,0-1,2 s di silenzio; con pause piu' corte fonde piu'
specie in un'unica frase (con 0,4 s di pausa un'intera sequenza di 8 specie
usciva come una sola frase, quindi non veniva registrato nulla). La CPU non
c'entra (~12 ms per blocco). In piu', con la conferma parlata il microfono era
spento mentre il PC parlava (+0,4 s di coda): le specie dette in quel momento
andavano perse.

**Correzione:**
- `codice/voce.py`: `Ascoltatore(frase_completa, attesa)` legge il risultato
  parziale a ogni blocco e, quando e' un comando valido invariato da `attesa`
  secondi (conteggio in campioni audio), chiude la frase con `FinalResult()`
  (stesso filtro di confidenza/`[unk]`). Latenza ~0,4 s invece di ~1,1 s;
  con 8 specie a 0,4 s di pausa: 8/8 corrette. Blocchi del microfono da 250 a
  50 ms (`BLOCCO_MICROFONO`).
- `crea_voce(..., anti_eco)`: con la parola di attivazione il microfono resta
  aperto mentre il PC parla (la sua voce non inizia mai con "conta"; test in
  `test_dominio.py`). Senza parola di attivazione l'anti-eco resta.
- `Sintesi`: se le conferme si accumulano dice solo la piu' recente; `ferma()`
  non perde piu' l'ultima frase in coda.
- `codice/sessione.py`: `leggi_attesa_vocale`, chiave `voce_attesa_ms` di
  `pollencounter.cfg` (default 300, 0 = disattivata, max 2000);
  `pollencounter.cfg.esempio` aggiornato.
- `codice/polline_counter_gui.py`: passa il criterio `frase_completa`
  (`interpreta_vocale`) e l'attesa; polling della coda ogni 50 ms.
- Test: `TestChiusuraAnticipata`, nuovi test di `Sintesi`, `test_attesa_vocale`.
- **Da verificare sul PC Windows** (microfono e SAPI5 reali): con voce e
  rumore veri 0,3 s potrebbe non essere il valore migliore; si regola con
  `voce_attesa_ms` (0,2 s o meno tronca "betulacee" e "per tre" nelle prove).

### "Prova voce" diventa "Ripeti a voce"

**Problema:** "Prova voce" era ridondante (se il computer non sente, non
registra nulla) e non serviva durante la conta.

**Correzione:** (`codice/polline_counter_gui.py`) il pulsante ora si chiama
"Ripeti a voce": la voce registra sempre, il pulsante attiva/disattiva la
ripetizione parlata del nome registrato ("conta alternaria" -> "alternaria").
"conta totale" risponde sempre; "non capito" solo con la ripetizione attiva. Il
log scrive sempre le frasi sentite ma non in elenco. Rimossi `_voce_prova`,
`_toggle_prova_voce`, `_testo_parlato_comando`. Aggiornati aiuto in-app, le
quattro guide, README e CLAUDE.md.

---

## 2026-10-12

### Audio udibile su Linux: ripetizione vocale e beep

**Problema:** su Linux (openSUSE, PipeWire) il computer non ripeteva a voce
cio' che aveva capito e il beep di inserimento non emetteva alcun suono.

**Causa:** `pyttsx3` su Linux sintetizza con espeak-ng ma riproduce il WAV
chiamando `aplay` (pacchetto `alsa-utils`, non installato qui): l'errore
veniva inghiottito e la voce restava muta. Il beep usava `root.bell()` (GUI)
e `"\a"` (CLI), cioe' il campanello del desktop, di solito disattivato.

**Correzione:**
- `codice/voce.py`: nuove `trova_lettore_audio` (paplay > pw-play > aplay su
  Linux, afplay su macOS), `riproduci_wav`, `scrivi_wav_beep`, `beep()` (tono
  WAV di 150 ms a 800 Hz; su Windows resta `winsound.Beep`). `Sintesi` ora
  usa un "motore" sostituibile: `MotoreEspeak` (espeak-ng + lettore WAV) su
  Linux quando ci sono entrambi, altrimenti `MotorePyttsx3` come prima
  (Windows/SAPI5, macOS). Senza alcun lettore audio la GUI avvisa e dice cosa
  installare. L'ascoltatore viene silenziato anche a fine frase (coda di eco
  dall'audio realmente finito).
- `codice/polline_counter_gui.py`: il beep usa `voce.beep()`; se non puo'
  suonare lo scrive nel log.
- `codice/polline_counter.py`: `_beep()` usa `voce.beep()` (resta `"\a"` come
  ultimo ripiego, solo ASCII).
- `codice/tests/test_voce.py`: test su scelta del lettore, WAV del beep,
  `Sintesi` con motore finto, scelta del motore.

### Repository: tolti i file non necessari a chi scarica il programma

**Problema:** il repository pubblico conteneva appunti di sviluppo e dati storici
che non servono a chi vuole solo usare il programma.

**Correzione:** non piu' tracciati (restano nella copia di lavoro, sono in
`.gitignore`): `CLAUDE.md`, `.claude/` (skill di sviluppo), `docs/` (revisione
tecnica, prompt web app, opzioni di distribuzione) e `riferimenti/` (tabelle
storiche dei monitoraggi 2022-2023, elenco codici stampabile). `README.md`:
rimosse le due voci dall'albero. Restano `CHANGELOG.md`, `CITATION.cff`,
`LICENSE` e `esempio di bollettino.pdf`. La storia git gia' pubblicata non e'
stata riscritta: i file restano visibili nei commit precedenti.

### Le tre versioni (Linux, macOS, Windows) allo stesso livello

**Problema:** le tre versioni avevano gli stessi sorgenti ma non lo stesso
livello di servizio: l'exe Windows era stato compilato prima delle ultime
modifiche (audio, pronunce, totali di famiglia); Linux non aveva una guida
propria; solo Windows installava da solo python-docx; nessun lanciatore
avvisava delle librerie vocali mancanti; Windows non aveva il lanciatore da
terminale; le guide dicevano ancora che i nomi latini non erano capiti; su
macOS non era scritto che `pyttsx3` richiede `pyobjc`.

**Correzione:**
- `windows/Conta_Pollinica.exe` ricompilato sotto Wine con la voce (84 MB):
  verificato che contiene `PRONUNCE_VOCALI`, `totali_famiglia`, `voce.beep`,
  `MotoreEspeak`, il modello vocale e che si avvia. (L'exe resta locale, non in git.)
- Lanciatori: Linux e macOS segnalano con una "Nota" python-docx mancante e,
  se il modello e' in `codice/modelli`, le librerie vocali (Linux anche
  espeak-ng e un lettore audio); Windows installa da solo le librerie vocali
  se il modello c'e'. Nuovo `windows/AVVIA_CONTA_POLLINICA_CLI.bat` (la CLI
  aveva lanciatore solo su Linux e macOS).
- Nuova guida `script_aiuto/ISTRUZIONI_LINUX.txt` (installazione per
  openSUSE/Debian, voce, audio muto, icona Desktop).
- `ISTRUZIONI.txt`, `windows/ISTRUZIONI_WINDOWS.txt`, `mac/ISTRUZIONI_MAC.txt`,
  `README.md`: sezione sui nomi latini aggiornata (pronunce incorporate),
  totali di famiglia, installazione audio per sistema, `pyobjc` su macOS,
  rimandi incrociati; `requirements.txt` con note per sistema.
- `CLAUDE.md`: tabella di parita' e regole per mantenerla; skill
  `build-windows-exe` con il comando completo verificato.

**Non verificato:** i `.command` e il `.app` su un Mac, i `.bat` su un Windows
vero (solo l'exe sotto Wine); di Linux e' stata verificata la sintassi degli
script (`bash -n`).

### Nomi parlati per tutte le specie (con pronunce in parole note al modello)

**Problema:** 22 specie (nomi di famiglia e di generi/spore, es. betulacee,
alternaria, cladosporio) si potevano dire solo col numero.

**Causa:** il modello Vosk piccolo italiano non conosce quei nomi nel suo
dizionario e non si possono aggiungere (e' distribuito gia' compilato, senza
lessico). Le frasi che li contenevano venivano tolte dalla grammatica.

**Correzione:** ogni nome si riconosce come sequenza di parole che il modello
conosce e che, pronunciate, suonano uguale (es. "betulacee" -> "bet ula cee").
Le trascrizioni sono quelle che Vosk ha davvero restituito ascoltando il nome
sintetizzato (espeak-ng, 12 combinazioni di velocita'/altezza). Pronunce
fornite dall'utente. Ogni frammento di parola aggiunto alla grammatica compete
con le parole vere (Vosk usa le parole della grammatica a mucchio, non le frasi),
quindi le trascrizioni sono state **potate misurando** l'effetto sulle specie che
gia' funzionavano: da 1 a 4 per nome. Prima misura: "plata nus" faceva scendere
"platani" da 4/4 a 0/4 e "ur tica cee" faceva perdere "ortica" (4/4 -> 0/4);
"ole ace" scambiava corilacee per oleacee.
- Risultato su voce sintetica (4 varianti per frase, soglia di confidenza 0,5):
  nomi gia' presenti 370/384 -> 362/384 (96,4% -> 94,3%); nomi nuovi 7/160 ->
  130/160 (4% -> 81%). Peggiorati di una variante su quattro: nove, undici,
  artemisia, noce, pini; platani 4 -> 2.
- Specie ancora deboli o senza trascrizione: corilacee (0/4: confuso con "aceri"),
  platanus e urticacee (nessuna trascrizione: si dicono "platano"/"ortica" o col
  numero), epicoccum (1/4), elmintospori (1/4), alnus (3/4).
- `codice/dominio.py`: nuovi `PRONUNCE_VOCALI` ({nome leggibile: (codice,
  trascrizioni)}), `TRASCRIZIONI_VOCALI`, `PAROLE_CON_PRONUNCIA`;
  `costruisci_vocabolario_vocale` aggiunge le trascrizioni. Nuovi sinonimi con
  parole gia' note: carpino (14), cup (17), lauro (27), mora (29), altre olea /
  altri olivi / altri ulivi (32), olio (35), pinus (36), non identificato (39),
  poligono/poligoni (40), pioppi (42), salici (43), tigli (44), olmi (45),
  ortiche (47). Non inseriti i refusi dell'elenco (ippocastanao, venticinqu,
  sentisette, trentase) e "trentotto" riferito a 40 (e' il numero di 38).
- `codice/polline_counter_gui.py`: la colonna "A voce" della scheda Codici
  mostra il nome vero, non la trascrizione; il messaggio "Non capite" non
  elenca i nomi che hanno una pronuncia. In "Prova voce" le frasi che iniziano
  con la parola di attivazione ma non sono in elenco vengono scritte nel log
  (`[prova] Sentito ma non in elenco: ...`) per scoprire nuove varianti.
- `codice/tests/test_dominio.py`: ogni trascrizione porta al suo codice, nessuna
  collisione, nomi comuni aggiunti, refusi esclusi.

**Limite:** verificato su voce sintetica, non sulla voce dell'operatore.

### Totali di famiglia nelle tab Settimanale e Giornaliero

**Problema:** nelle tab della GUI il codice di una famiglia (es. 03
BETULACEAE) mostra solo i granuli "in dubbio" fra le specie; il totale di
famiglia (dubbi + Alnus + Betula) c'era solo nel bollettino.

**Correzione:** `dominio.FAMIGLIE_SOMMA` (derivata da `BOLLETTINO_RIGHE`: 03,
08, 12, 20, 31, 41) e `dominio.totali_famiglia`. In `_refresh_tabs` compare una
riga evidenziata "Σ NOME (totale)" prima del gruppo, quando c'e' almeno un
granulo di una specie della famiglia; la riga del codice diventa "NOME
(dubbi)". I totali Pollini/Spore/TOTALE restano sui conteggi grezzi (nessun
doppio conteggio). L'Excel non cambia.
- `codice/dominio.py`, `codice/polline_counter_gui.py`, `codice/tests/test_dominio.py`.

---

## 2026-10-09

### Lettura vocale dei granuli (pulsante "Voce" della GUI)

**Problema:** per registrare un granulo l'operatore deve staccare lo sguardo
dal microscopio per digitare il codice (e controllare sullo schermo che sia
quello giusto), e ogni errore di battitura passa inosservato.

**Causa:** l'unica sorgente di comandi era la tastiera. Il paper EcoCount
(Allen & Sewell, SAGE Open 4(2), 2014, doi:10.1177/2158244014537500) mostra
che la registrazione a voce, con conferma parlata di cio' che il computer ha
capito, permette di non perdere il contatto con il campo visivo.

**Correzione:** la voce e' una seconda sorgente di comandi sopra lo stesso
percorso della tastiera (stesso `Settimana.inserisci`, stesso journal, stesso
undo). Struttura di `Settimana`, `Journal` e template Excel invariate.
- `codice/dominio.py`: nuovi `numero_in_parole`, `normalizza_parlato`,
  `SINONIMI_VOCALI_DEFAULT`, `COMANDI_VOCALI`, `Totale`,
  `costruisci_vocabolario_vocale`, `costruisci_grammatica`,
  `interpreta_vocale`. Ogni frase deve iniziare con la parola di attivazione
  "conta" (come "Count" in EcoCount): senza, "due/tre/sei" detti in
  conversazione verrebbero registrati. A voce solo comandi reversibili
  (annulla, ripeti/ancora, totale); salva, chiudi giornata ed esci restano da
  tastiera. Quantita' a voce 2-20 (da tastiera resta 1-100).
- `codice/voce.py` (nuovo): `Ascoltatore` (microfono -> riconoscitore ->
  coda, con scarto delle frasi sotto soglia di confidenza e anti-eco durante
  la sintesi), `Sintesi` (il PC ripete il nome capito), `crea_voce`. Motore
  Vosk (offline) dietro un'interfaccia sostituibile; dipendenze opzionali.
- `codice/sessione.py`: `leggi_sinonimi_vocali`, `leggi_parola_attivazione`
  (chiavi `sinonimi_vocali` e `parola_attivazione` di `pollencounter.cfg`).
- `codice/polline_counter_gui.py`: `_invia` ora delega a `_esegui_comando`
  (condiviso con la voce); `_annulla` ritorna il testo da leggere; pulsanti
  "Voce" e "Prova voce" (dice cosa ha capito senza registrare); coda svuotata
  con `root.after` (tkinter non e' thread-safe); frasi scartate se e' aperto
  un dialogo; colonna "A voce" nella tab Codici; testo di aiuto aggiornato.
- `requirements.txt`, `ISTRUZIONI.txt`, `CLAUDE.md`, `.gitignore`
  (`codice/modelli/`), `pollencounter.cfg.esempio`, skill `build-windows-exe`
  (sezione opzionale: la build standard produce un exe senza voce).
- Test: 23 nuovi in `test_dominio.py`, 5 in `test_sessione.py`, nuovo
  `test_voce.py` (riconoscitore finto). Suite: 121 test OK.

**Provato con il motore reale** (Vosk 0.3.45 + `vosk-model-small-it-0.22`,
espeak-ng, audio sintetizzato: nessun microfono) e corretto di conseguenza:
- Il modello piccolo **non conosce circa 65 parole** (quasi tutti i nomi
  latini e molte famiglie in -acee/-aceae: urticaceae, stemphylium...) e
  Vosk le ignora con un solo avviso su stderr. Il primo controllo, basato su
  `graph/words.txt`, non vedeva nulla perche' quel file nel modello piccolo
  non esiste. Ora `voce.crea_voce` chiede al modello (`vosk_model_find_word`),
  toglie dalla grammatica le frasi con parole ignote (3584 -> 2184 frasi) e
  la GUI le elenca nel log; la colonna "A voce" mostra solo le forme capite.
- Per compensare, `SINONIMI_VOCALI_DEFAULT` include nomi comuni italiani
  noti al modello (pino, ortica, platano, olmo, tiglio, cipresso...). I
  numeri funzionano sempre.
- La voce di sintesi predefinita di pyttsx3 era inglese (`gmw/en`): nuovo
  `voce.scegli_voce_italiana` (espeak `roa/it`, SAPI per nome/lingua) con
  avviso nel log se manca una voce italiana o la sintesi non parte.
- Visto in prova: una frase di conversazione viene "agganciata" a parole
  della grammatica ("oggi fa proprio caldo qui" -> "otto per otto olmo") e una
  parola fuori grammatica alla frase piu' vicina ("urticaceae" -> "ortica").
  Senza "conta" davanti il dominio le scarta: conferma che il prefisso serve.

**Verificato dall'utente (2026-10-09, Linux, microfono reale):** "conta
acero", "conta ontano" e "conta acero per tre" vengono capiti e registrati.

**Exe Windows con la voce** (`windows/Conta_Pollinica.exe`, 81 MB, non in
git): ricompilato con Wine + PyInstaller includendo `vosk`, `sounddevice`,
`pyttsx3` e il modello (comando in `.claude/skills/build-windows-exe/`).
Verificato sotto Wine: build ok, DLL/modello/moduli presenti nell'archivio,
l'exe si avvia e mostra la GUI, `vosk` carica il modello nel Python Windows.
Lo script `build_exe.bat` e' stato poi allineato (vedi voce successiva).

**Non verificato:** rumore di laboratorio e altri accenti (soglia di
confidenza); su Windows vero: pulsante "Voce", microfono e sintesi SAPI5
(sotto Wine SAPI5 non funziona), voce italiana (richiede il pacchetto lingua). Il paper non misura il
guadagno di tempo (solo impressioni d'uso): va misurato con una prova sul
campo, una giornata a voce contro una da tastiera.

### Allineamento di Windows, macOS e Linux alla lettura vocale

**Problema:** dopo la lettura vocale solo la GUI sorgente e l'exe Windows la
conoscevano: gli script di build di Windows/macOS non la includevano, le
istruzioni di Windows e macOS non la spiegavano, le istruzioni di Windows
dicevano ancora che i file vengono salvati accanto all'eseguibile (non e' piu'
vero dalla riscrittura: la cartella viene scelta al primo avvio) e il README
parlava ancora di "autosave ogni 5 inserimenti" e non elencava i nuovi moduli.

**Causa:** la voce e' stata sviluppata e provata su Linux; gli altri
sistemi avevano solo il codice comune (`codice/`) senza script e guide proprie.

**Correzione:** solo aggiunte e correzioni di frasi superate, nessuna
descrizione rimossa.
- `windows/build_exe.bat`: se `codice\modelli\vosk-model*` esiste installa
  `vosk sounddevice pyttsx3` e passa a PyInstaller le opzioni vocali (le
  stesse della build verificata sotto Wine); altrimenti crea l'exe senza voce
  come prima. Aggiunto `--hidden-import voce`. Logica condizionale provata
  con `cmd` sotto Wine, nei due casi (con e senza modello).
- `mac/build_app.sh`: stessa logica; con il modello aggiunge la descrizione
  d'uso del microfono (`NSMicrophoneUsageDescription`) e ri-firma "ad hoc".
  **Non verificato su macOS** (nessun Mac disponibile): solo `bash -n`.
- `windows/ISTRUZIONI_WINDOWS.txt`, `mac/ISTRUZIONI_MAC.txt`: nuova sezione
  LETTURA VOCALE (requisiti, installazione, comandi, stato di verifica); in
  Windows corretta la frase sulla cartella di salvataggio.
- `ISTRUZIONI.txt`: comando `zypper` accanto ad `apt` per la voce su Linux.
- `script_aiuto/AVVIA_CONTA_POLLINICA_GUI.sh`: suggerimento `zypper` per tkinter.
- `README.md`: nel primo passaggio le modifiche erano state scartate
  nell'unione con il README riscritto sul remoto (2026-10-03); aggiunte poi
  su richiesta: funzione "Voice counting" (caratteristica, nuova sezione,
  FAQ, dipendenze opzionali, nota su macOS non verificato), moduli `voce.py` e
  `modelli/` nella struttura. Corretto il testo su Windows: l'exe NON e'
  scaricabile dalla pagina Releases, si compila con `windows/build_exe.bat`
  (che include la voce solo se il modello e' in `codice/modelli`). Provato
  `build_exe.bat` per davvero sotto Wine: exe con voce (DLL, modello e moduli
  presenti nell'archivio).
- `CITATION.cff` non toccato (versione 1.0.0 invariata: decisione del titolare).

---

## 2026-10-03

### Pulizia repository, documentazione e script di avvio

**Problema:** dalla revisione del repository del 03/10/2026 (punto 5,
modifiche minori): README non aggiornato dopo la riscrittura (parlava di
"autosave ogni 5 inserimenti", di parametri di calcolo nel `.cfg`, di un
`Conta_Pollinica.exe` presente in `windows/` ma escluso da git; la struttura
non elencava `dominio.py`/`sessione.py`/`esportatori.py`/`percorsi.py`/
`tests/`); documenti tecnici sparsi nella root; uno script rotto e codice
inutilizzato; script macOS `.sh` non apribili con doppio clic; il `.bat` di
Windows usava `pip` (spesso non nel PATH) e non installava `python-docx`, per
cui i bollettini Word non venivano generati; `CITATION.cff` indicava la
versione 1.0.0 mentre l'unica release e' la v0.2.

**Causa:** documentazione e file accessori non riallineati alla riscrittura
del 2026-09-22.

**Correzione:**
- `README.md`: struttura delle cartelle, flusso di lavoro, recupero sessione
  (journal) al posto dell'autosave, `.cfg` (solo cartella per anno), soglie
  in `concentrazioni_polliniche.xlsx`, download dell'exe dalla pagina
  Releases, comando per eseguire i test, launcher macOS `.command`.
- `docs/` (nuova): spostati `Revisione Conta Pollinica.html`,
  `PROMPT_WEBAPP_CLAUDE.md`, `DISTRIBUZIONE_OPZIONI.md`.
- Eliminato `script_aiuto/setup_bollettino_template.py` (importava
  `BOLL_START_ROW`, mai definito).
- Codice inutilizzato rimosso: `dominio.SOGLIE_MAPPING` (e relativo test in
  `tests/test_dominio.py`), `esportatori._leggi_valore`, import `winsound` e
  variabile `giorno_var` in `polline_counter_gui.py`. Nessun cambiamento di
  comportamento.
- `script_aiuto/applica_formattazione.py`: rimossa la copia del template in
  `windows/` (contraria alla regola "windows/ non autocontenuta").
- `mac/AVVIA_CONTA_POLLINICA*.sh` rinominati in `.command` (eseguibili, si
  aprono con doppio clic nel Terminale); aggiornato `mac/ISTRUZIONI_MAC.txt`.
- `windows/AVVIA_CONTA_POLLINICA.bat`: `python -m pip` al posto di `pip`;
  installazione di `python-docx` se mancante (non bloccante).
- `CITATION.cff`: versione allineata alla release v0.2 (2026-03-29).
- `CLAUDE.md`: note aggiornate (script eliminato, `docs/`, `.command`).
- Verificato con `python3 -m unittest discover -s tests` (67 test, tutti
  superati).

---

## 2026-09-22 (4)

### Tasto "Annulla" nel dialogo "Giorno gia' presente" (riepilogo annuale)

**Problema:** durante l'aggiornamento del riepilogo annuale, se il giorno
esportato e' gia' presente compare un dialogo con tre soli pulsanti
(Sovrascrivi / Nuova riga / Somma) e nessun modo per annullare. Chiudendo la
finestra per errore (es. tasto X), il programma applicava comunque
"Sovrascrivi" di default, sovrascrivendo dati gia' salvati senza che
l'operatore l'avesse davvero scelto.

**Causa:** `_scegli_duplicati_dialogo` (`codice/polline_counter_gui.py`) non
prevedeva un valore di uscita "nessuna scelta"; il valore iniziale di
`scelta["valore"]` era `"a"` (sovrascrivi) e la chiusura della finestra non
era intercettata, quindi valeva come conferma implicita di sovrascrittura.

**Correzione:**
- `codice/polline_counter_gui.py`: aggiunto un quarto pulsante "Annulla" in
  fondo alla riga di pulsanti del dialogo; il valore di default e la
  chiusura della finestra (`WM_DELETE_WINDOW`) ora restituiscono `"annulla"`
  invece di `"a"`.
- `codice/esportatori.py`: `esporta_riepilogo_annuale` riconosce il valore
  `"annulla"` restituito da `scegli_duplicati` e salta quel giorno (non
  scrive ne' la riga ne' la colonna calendario, non lo conta in
  `n_giorni_esportati`), lasciando invariato il dato gia' presente.
- Aggiunto `test_giorno_duplicato_annullato_non_modifica_il_dato_esistente`
  in `tests/test_esportatori.py`. Verificato con
  `python3 -m unittest discover -s tests` (68 test, tutti superati).

---

## 2026-09-22 (3)

### Cheatsheet codici specie: tab "Codici" nella GUI + foglio stampabile Word

**Problema:** gli operatori, mentre inseriscono i conteggi, devono ricordare
a memoria la corrispondenza fra i 59 codici numerici e le specie (es. `23` =
`Quercus`). Non esisteva un elenco di riferimento consultabile durante la
sessione, ne' un foglio stampabile da tenere vicino al microscopio.

**Causa:** l'unico riferimento ai codici era il testo di aiuto (`HELP_TEXT`,
comando `h`), che spiega la sintassi dei comandi ma non elenca le 59 coppie
codice/specie di `dominio.CODICI_SPECIE`.

**Correzione:**
- `codice/polline_counter_gui.py`: aggiunta una quarta tab "Codici" nel
  notebook di destra (`_build_tab_codici`, richiamata da `_build_lavoro`),
  sempre visibile durante la sessione, con l'elenco completo codice/specie
  (`_popola_tab_codici`) e una casella di ricerca che filtra in tempo reale
  per codice o nome (`_filtra_tab_codici`, bind su `<KeyRelease>`). Aggiunto
  un pulsante "Stampa elenco (Word)" (`_stampa_cheatsheet_codici`) che
  genera il foglio stampabile nella cartella di lavoro corrente
  (`self.output_dir`).
- `codice/esportatori.py`: nuova funzione `genera_cheatsheet_codici(cartella)`
  che produce `Cheatsheet_Codici_Specie.docx` (python-docx, stile analogo a
  `genera_bollettini_word`) con l'elenco `dominio.CODICI_SPECIE` su due
  colonne per stare su una sola pagina A4. Non dipende da una sessione
  attiva (dati statici); ritorna `None` se python-docx non e' installato,
  gestito in GUI con un avviso invece di un crash.
- Verificato con `python3 -m unittest discover -s tests` (67 test, tutti
  superati) e con un avvio headless della GUI su Xvfb (popolamento tab,
  filtro ricerca, generazione del `.docx` senza eccezioni).

## 2026-09-22 (2)

### Riscrittura del guscio: modello unico in memoria, GUI senza sottoprocesso

**Problema:** la revisione tecnica indipendente del 22/09/2026
(`Revisione Conta Pollinica.html`) individuava tre decisioni architetturali che
si rinforzavano a vicenda: (a) la GUI pilotava `polline_counter.py` come
sottoprocesso su pty/pipe, emulando un terminale (~40% delle 921 righe della
GUI); (b) un protocollo di quattro marker (`__GUI_ASKDIR__`,
`__GUI_ASKOPENFILE__`, `__GUI_ASKSAVEFILE__`, `__GUI_DELTA__`) viaggiava nello
stesso canale testuale mostrato all'operatore; (c) il foglio Excel era il
modello dati, letto sia dal sottoprocesso sia (periodicamente, in corsa con i
delta) dalla GUI. Da questo derivavano 10 difetti verificati, fra cui: crash
riprendendo `Riepilogo_Annuale_*.xlsx` dal menu (#2); l'anteprima Bollettino
della GUI non corrispondeva al bollettino Word pubblicato, righe diverse e
colore calcolato su base diversa — media settimanale contro singolo giorno
(#3); quattro fonti indipendenti e divergenti per le stesse soglie di
concentrazione (#4); il comando `u` non rimuoveva la voce dallo storico in
memoria (#7); zero test automatici anche su funzioni pure facilmente
testabili (#6).

**Causa:** GUI e CLI non condividevano un modello dati: la GUI otteneva lo
stato del processo figlio per due strade parallele (rilettura periodica del
file di autosave + marker `__GUI_DELTA__`), con conseguente rischio di dati
stantii e la necessità di logica ad hoc per scartare l'uno o l'altro. La
struttura a riga/colonna del foglio Excel era inoltre replicata con varianti
proprie in almeno cinque punti del codice (`codice_to_row`, `_ann_col_grezzo`,
`_ann_col_conc`, `_cal_row_for_codice`, righe hardcoded in `BOLL_WORD_RIGHE`).

**Correzione:** nuovo dominio condiviso in `codice/`, un solo processo:
- `dominio.py` (nuovo, senza I/O): codici specie, date, soglie,
  `concentrazione()` come unico punto di calcolo conta→p/m³,
  `righe_bollettino()` come unica fonte di colore per giorno (non più solo
  sulla media: risolve il difetto #3 per costruzione, usata sia dalla GUI sia
  da `genera_bollettini_word`), `interpreta_comando()` per il parsing dei
  comandi da tastiera. ~430 righe, coperte da `tests/test_dominio.py`
  (37 test).
- `sessione.py` (nuovo): modello `Settimana` in memoria (conteggi, log,
  storico, undo per il giorno attivo) e `Journal` — persistenza incrementale
  JSONL con `flush()`+`fsync()` a ogni operazione, sostituisce l'autosave
  periodico dell'intero workbook. `ripristina_da_journal()` rigioca gli eventi
  sullo stesso modello per il recupero da crash. `cerca_file_ripresa()` esclude
  `Riepilogo_Annuale_*.xlsx` e verifica la presenza del foglio
  `riepilogo_settimana` prima di proporre un file (fix difetto #2). Coperto da
  `tests/test_sessione.py` (21 test, incluso il replay del journal).
- `esportatori.py` (nuovo): `esporta_xlsx`, `esporta_riepilogo_annuale`,
  `genera_bollettini_word` — codice di generazione portato pressoché identico
  dalla versione precedente (verificato a parità di output, vedi sotto),
  adattato a leggere dal modello invece che dalle celle. `carica_soglie()` ora
  legge da un'unica fonte, `concentrazioni_polliniche.xlsx` (fix difetto #4;
  la soglia "assente" di Cladosporium era 99,9 nel foglio/file esterno e
  100,0 nel codice — ora 99,9 ovunque). Coperto da `tests/test_esportatori.py`
  (10 test).
- `percorsi.py` (nuovo): risoluzione `BUNDLE_DIR`/`SCRIPT_DIR`/`EXE_DIR`/
  `CONFIG_FILE`, condivisa da tutti i moduli (prima duplicata fra CLI e GUI).
- `polline_counter.py` (CLI, riscritto): stessi comandi e stesso prompt
  `LUN [n] >>` di prima, ora sopra `sessione`/`dominio`/`esportatori`. Nessun
  marker, nessuna modalità `--gui`, nessun autosave a thread separato, nessun
  gestore SIGTERM (il journal è già durevole su disco a ogni operazione). Il
  comando `u` ora rimuove anche la voce dallo storico (fix difetto #7:
  `sessione.Settimana.annulla` traccia gli indici di log esatti creati da
  ciascun inserimento, invece di contare a ritroso un cursore di riga).
- `polline_counter_gui.py` (GUI, riscritta): stesso processo dell'interfaccia,
  nessun sottoprocesso/pty/pipe. Schermata iniziale con sessioni recuperabili
  (journal) e file `.xlsx`, scelta cartella e settimana tramite dialoghi
  tkinter nativi (`filedialog`/`simpledialog`) — non serve più un protocollo
  di marker perché non c'è più un processo figlio a cui chiedere di aprirli.
  Pannello sinistro: barra pulsanti giorno LUN…DOM, log delle operazioni,
  casella di inserimento che accetta gli stessi comandi della CLI via
  `dominio.interpreta_comando`. Le tre tab (Settimanale/Giornaliero/
  Bollettino) si aggiornano in modo sincrono via `Settimana.on_change()` a
  ogni operazione: nessun polling, nessuna lettura periodica di file, nessuna
  corsa fra "ultimo delta" e "ultimo dato da file" (eliminava per costruzione
  la classe di bug che aveva richiesto il fix "flickering conteggio: race
  condition delta vs. refresh da file"). Tab Bollettino ridisegnata come
  griglia di celle colorate per giorno (prima: riga Treeview con un solo
  colore per l'intera riga, calcolato sulla media).
- `windows/build_exe.bat`, `mac/build_app.sh`,
  `.claude/skills/build-windows-exe/SKILL.md`: `--hidden-import` aggiornati
  per i nuovi moduli (`dominio`, `sessione`, `esportatori`, `percorsi`,
  `docx`); aggiunti i due template `.docx` dei bollettini all'`--add-data`
  dello script macOS e della skill (mancavano: la generazione dei bollettini
  avrebbe fallito silenziosamente nell'app/exe compilati). Percorsi della
  skill aggiornati alla macchina di sviluppo corrente.
- `windows/Conta_Pollinica.exe` rimosso dal tracking git (resta locale,
  ricompilabile con la skill): un binario da 17+ MB non va nella storia del
  repository (fix difetto #10).
- `ISTRUZIONI.txt`, `windows/ISTRUZIONI_WINDOWS.txt`, `mac/ISTRUZIONI_MAC.txt`,
  `CLAUDE.md`: aggiornati per la nuova architettura (journal al posto di
  autosave/incompleto, schermata iniziale della GUI, tab Bollettino colorata
  per giorno); corretto anche un riferimento preesistente a
  `dist\Conta_Pollinica.exe` nelle istruzioni Windows (il file finale è in
  `windows\Conta_Pollinica.exe`, non in `dist\`).

**Verifica di parità:** l'output di `esporta_xlsx`/`esporta_riepilogo_annuale`
e dei bollettini Word è stato confrontato cella per cella (rispettivamente
riga per riga e colore per colore) con quello prodotto dal codice precedente
sugli stessi dati di produzione (`letture_settimanali/Conta_Pollinica_16-03-2026.xlsx`):
nessuna differenza. Sessione CLI e sessione GUI end-to-end (nuovo file,
inserimenti, `NNxQ`, `.`, `u`, correzione, nota, chiusura giornata,
salvataggio, riepilogo annuale, bollettini) verificate su display virtuale;
interruzione a metà sessione con `kill -9` e ripresa dal journal verificata
su CLI e GUI: conteggi identici al pre-crash.

**Non cambia** (deliberatamente, per l'operatore la transizione è invisibile):
tasti e comandi (`.`, `NNxQ`, `u`, `l`, `n`, `c`, `b`, `h`, `s`, `d`, `q`),
template `.xlsx`/`.docx`, formato dei file prodotti, funzionamento offline,
struttura dei fogli `riepilogo_settimana`/`dati_grezzi`.

**Fuori ambito:** `script_aiuto/setup_bollettino_template.py` era già rotto
prima di questa modifica (importa `BOLL_START_ROW`, mai definito in nessuna
versione dello script) e non è stato toccato. Il launcher Desktop
`/home/Simone/Scrivania/ContaPollinica.desktop` non è raggiungibile da questo
ambiente di sviluppo: va verificato manualmente sulla macchina di produzione.

## 2026-09-22 (1)

### Rimossa chiave API Groq in chiaro da `pollencounter.cfg`

**Problema:** `codice/pollencounter.cfg` (file tracciato da git) conteneva una
sezione `groq_speech.key` con una chiave API Groq in chiaro, mescolando
configurazione utente (cartella di lavoro per anno) e segreto nello stesso
file versionato. La chiave era presente solo nel working tree (modifica non
ancora committata), ma restava comunque esposta su disco in un file tracciato.

**Causa:** retaggio della funzionalità di riconoscimento vocale (branch di
test, voce Groq — vedi changelog 2026-04-10), i cui file `voice_input.py` e
`polline_counter_gui_voice.py` non sono presenti su questo ramo di lavoro: la
sezione di configurazione era rimasta orfana, senza alcun codice che la
consumasse.

**Correzione:**
- `codice/pollencounter.cfg`: rimossa la sezione `groq_speech`; resta solo la
  configurazione cartella-per-anno.
- `.gitignore`: aggiunto `codice/pollencounter.cfg` (configurazione locale,
  macchina-specifica, potenzialmente con segreti — non va più versionata) e
  `windows/Conta_Pollinica.exe`.
- Nuovo `codice/pollencounter.cfg.esempio`: file di esempio senza dati
  sensibili, per chi clona il repository da zero.
- `git rm --cached codice/pollencounter.cfg windows/Conta_Pollinica.exe`: il
  file resta sul disco locale ma esce dal tracking.

**Azione richiesta all'utente:** revocare la chiave Groq esposta su
console.groq.com e generarne una nuova, da tenere solo in
`codice/pollencounter.cfg` locale (ora ignorato da git).

---

## 2026-04-10 (3)

### Migrazione backend vocale: Azure → Groq Whisper API

**Problema:** account universitario UniPR non abilitato alla creazione di risorse
Azure Cognitive Services.

**Correzione:**
- `codice/voice_input.py`: riscritto per usare Groq (`whisper-large-v3-turbo`).
  Registrazione audio locale via `sounddevice` + `wave` (stdlib), invio WAV a Groq.
  Rimosso import `azure-cognitiveservices-speech`. Mantenuti `ALIAS_VOCALI` e
  `match_specie()` invariati.
- `codice/polline_counter_gui_voice.py`: flusso registrazione cambiato da
  click-unico (Azure auto-stop) a toggle start/stop. Click 1 → avvia microfono
  ("Stop" rosso); click 2 o timeout 8s → ferma e invia a Groq ("Invio..." giallo).
  Aggiunto `_voice_registrando`, `_voice_autostop_id`. Rimosso `_voice_attivo`.
- `codice/pollencounter.cfg`: sezione rinominata da `azure_speech` a `groq_speech`,
  rimosso campo `region`.

**Dipendenze finali:**
```
pip3 install --break-system-packages groq sounddevice
```

## 2026-04-10 (2)

### Aggiunta versione GUI con riconoscimento vocale (branch di test)

**Problema:** nessuno — nuova funzionalità.

**Correzione:**
- Nuovo file `codice/voice_input.py`: modulo standalone per Azure Speech Services.
  Contiene `ALIAS_VOCALI` (pronuncia italiana → codice), `match_specie()` con fuzzy
  matching (difflib), `RiconoscitoreVocale` (wrapper SDK con phrase hints botanici),
  `carica_da_config()` (legge credenziali da `pollencounter.cfg`).
- Nuovo file `codice/polline_counter_gui_voice.py`: copia della GUI originale con
  pulsante MIC aggiunto nella barra di input. Shortcut F9. Riconoscimento in thread
  separato; al match mostra "05 — Betula" per 1.2s poi invia automaticamente;
  al non-match mostra il testo grezzo in rosso per correzione manuale.
- `codice/pollencounter.cfg`: aggiunto segnaposto sezione `azure_speech` (key + region).
- `codice/polline_counter_gui.py` e `codice/polline_counter.py`: **invariati**.

**Dipendenze da installare prima del primo avvio:**
```
sudo apt install libasound2
pip3 install azure-cognitiveservices-speech
```

## 2026-04-10

### Riduzione carico CPU: polling adattivo e refresh meno frequente

**Problema:** La GUI consumava circa il 45% della CPU (quasi un core intero) anche
quando l'applicazione era ferma in attesa di input dall'operatore.

**Causa:** Due loop di polling ad alta frequenza:
- `_poll_output` si rischedulava ogni 50 ms fissi (20 wakeup/secondo nel loop eventi
  Tcl/X11), anche quando il subprocess era bloccato su `input()` e non produceva output.
- `_refresh_summary` rileggeva l'intero file Excel ogni 3 s, anche durante l'inserimento
  attivo dove i `__GUI_DELTA__` già tengono le tabelle aggiornate senza I/O.

**Correzione** (`codice/polline_counter_gui.py`):
- Aggiunto `_poll_idle_count` e metodo `_next_poll_delay()`: i primi 3 cicli senza dati
  usano 50 ms (reattività immediata), poi si passa a 500 ms a riposo (da 20 a 2
  wakeup/secondo). Il contatore viene azzerato in `_send_input` affinché la risposta
  al prossimo tasto Invio sia sempre rapida.
- Costanti di classe `_POLL_ACTIVE_MS = 50`, `_POLL_IDLE_MS = 500`,
  `_POLL_BACKOFF_AFTER = 3` per facile manutenzione futura.
- `_schedula_prossimo_refresh`: intervallo portato da 3000 ms a 10000 ms.

---

## 2026-04-08 (8)

### Fix flickering conteggio: race condition delta vs. refresh da file

**Problema:** Inserendo pollini rapidamente, il conteggio nella tabella GUI veniva
aggiornato correttamente dal delta, poi retrocedeva al valore precedente, e tornava
corretto solo dopo il successivo autosave.

**Causa:** `_applica_dati()` riceveva dati dal thread di refresh periodico (che
leggeva il file non ancora autosalvato) e renderizzava i Treeview con valori stantii,
sovrascrivendo visivamente i delta già applicati in memoria. Non bastava proteggere
`_counts`: anche i campi `sett_righe`/`giorn_righe`/`boll_righe` del dict provenivano
dal file stantio e venivano usati direttamente per il rendering.

**Correzione:** In `_applica_dati()` (`polline_counter_gui.py`):
- Quando arrivano dati da file (`"raw_vals" in dati`) e `_has_live_deltas` è `True`,
  i dati dal file vengono scartati e `dati` viene ricostruito da `_costruisci_dati_da_counts()`
  (dati in memoria, aggiornati dai delta). In questo modo il rendering usa sempre lo
  stato più recente.
- Se `_has_live_deltas` è `False` (prima lettura, nessun delta ancora), `_counts`
  viene inizializzato dal file come prima.
- `_fattore` viene aggiornato dal file in ogni caso (non è influenzato dai delta).
- Aggiunto flag `_has_live_deltas` e helper `_imposta_file()` in `_detect_tracked_file()`
  che resetta il flag a `False` quando cambia il file tracciato (nuova sessione / ripresa).

---

## 2026-04-08 (7)

### Aggiornamento live tabelle GUI via marker delta stdout

**Problema:** le tabelle Settimanale/Giornaliero/Bollettino si aggiornano con
ritardo (fino a 5 inserimenti + 3s di polling), perché dipendono dalla lettura
periodica del file autosave.

**Soluzione:** `polline_counter.py` stampa su stdout un marker compatto dopo
ogni inserimento valido e dopo ogni undo:
`__GUI_DELTA__|codice|giorno_num|valore_aggiornato`
La GUI intercetta il marker in `_handle_gui_markers`, lo rimuove dal testo
visibile e chiama `_applica_delta`, che aggiorna `_counts` in memoria e
ridisegna i Treeview senza leggere il file.

**File modificati:**
- `polline_counter.py`: print delta dopo `esegui_inserimento` e dopo
  `esegui_undo` in `sessione_giorno()`.
- `polline_counter_gui.py`:
  - `__init__`: aggiunti `_counts` e `_fattore`
  - `_GUI_MARKERS`: aggiunto `__GUI_DELTA__`
  - `_handle_gui_markers`: branch per delta (nessun dialog, nessun stdin)
  - `_raccogli_dati`: raccoglie `raw_vals` per sincronizzare `_counts`
  - `_applica_dati`: sincronizza `_counts` e `_fattore` dai dati del file
  - Nuovi metodi `_applica_delta` e `_costruisci_dati_da_counts`

Il polling a 3s resta attivo come sincronizzazione di backup (es. ripresa file).

---

## 2026-04-08 (6)

### Revert GUI: rimossi pulsante Aggiorna, toolbar e binding tastiera

Annullate le modifiche alle sessioni (2)–(5) relative al refresh manuale.
Ripristinato il polling periodico ogni 3s (`_schedula_prossimo_refresh`).
Mantenuti:
- Fix autosave atomico in `polline_counter.py` (sessione 1)
- Fix avvio file nuovo: `_ricontrolla` a 800ms in `_detect_tracked_file`

---

## 2026-04-08 (5)

### Cambio tasto aggiornamento: 'u' → 'f' nell'Entry

**Motivo:** 'u' era già usato come comando undo nello script.
**Correzione:** `polline_counter_gui.py` — binding cambiato da `<KeyPress-u/U>`
a `<KeyPress-f/F>`.

---

## 2026-04-08 (4)

### Fix: cambio tab non aggiornava i dati (refresh pending)

**Problema:** cambiare tab non aggiornava i dati.

**Causa:** se un refresh era già in corso (avviato da autosave), `_forza_refresh`
trovava `_refresh_running = True` e usciva subito senza fare nulla.

**Correzione:** `polline_counter_gui.py`.
- Aggiunto flag `_refresh_pending` in `__init__`.
- `_forza_refresh`: se `_refresh_running` è True, imposta `_refresh_pending = True`
  invece di ignorare la richiesta.
- `_schedula_prossimo_refresh`: dopo aver resettato `_refresh_running`, controlla
  `_refresh_pending` ed esegue subito un nuovo refresh se necessario.

## 2026-04-08 (3)

### Raffinamento refresh GUI: tasto 'u' nell'Entry, rimozione F4/R, fix conte vuote

**Modifiche:** `polline_counter_gui.py`.
- Pulsante rinominato da "[R / F4] Aggiorna" a "Aggiorna".
- Rimossi binding globali F4 e R/r sulla root window.
- Aggiunto binding `u`/`U` sull'Entry: digita 'u' per aggiornare i tab senza
  inviare il carattere allo script (return "break").
- Fix "conte vuote all'avvio": se il messaggio `[auto-salvato]` arriva prima
  che il rename atomico `.tmp`→`.xlsx` sia completato, un retry dopo 800ms
  ricollega `_tracked_file` e avvia il primo refresh.

## 2026-04-08 (2)

### Refresh tab GUI: da polling periodico a event-driven + on-demand

**Problema:** i tab Settimanale/Giornaliero/Bollettino venivano aggiornati
tramite un timer fisso ogni 3 secondi, consumando CPU e disco anche a riposo.

**Causa:** `_schedula_prossimo_refresh` riprogrammava `after(3000, ...)` al
termine di ogni ciclo, indipendentemente dall'attività dell'utente.

**Correzione:** `polline_counter_gui.py`.
- `_schedula_prossimo_refresh`: rimuove il timer periodico; resetta solo
  `_refresh_running = False`. Il refresh è ora puramente event-driven.
- `_refresh_summary`: non riprogramma il retry se il file non esiste ancora;
  aspetta il prossimo evento.
- Nuovo `_forza_refresh()`: refresh manuale immediato usato da pulsante,
  cambio tab e tasti.
- Nuovo `_forza_refresh_da_tastiera()`: wrapper per tasto R/r che si ignora
  se l'Entry ha focus (evita di intercettare la digitazione).
- Toolbar aggiunta sopra il notebook con pulsante "Aggiorna [R / F4]".
- Binding `<<NotebookTabChanged>>` sul notebook: refresh automatico al
  cambio tab.
- Binding `<F4>` (sempre) e `r`/`R` (solo se Entry non ha focus) sulla
  root window.

## 2026-04-08

### Fix: autosave atomico — elimina errori "truncated header" / "file is not a zip file"

**Problema:** la GUI mostrava errori "truncated header" o "file is not a zip file"
quando cercava di leggere il file autosave per aggiornare i tab live.

**Causa:** `wb.save(path)` in `autosave()` scriveva direttamente sul file
autosave in modo non atomico. Se il thread di refresh della GUI (o il prossimo
avvio) leggeva il file mentre il thread background stava ancora scrivendo,
trovava un archivio ZIP incompleto. Il messaggio `[auto-salvato]` veniva inoltre
stampato subito dopo l'avvio del thread, prima che il salvataggio fosse
completato, portando la GUI a tentare la lettura in anticipo.

**Correzione:** `polline_counter.py`, funzione `_do_save()` (~riga 1781).
Il salvataggio ora usa il pattern write-then-rename: `wb.save(tmp)` su un file
`.tmp` temporaneo, poi `tmp.replace(path)` rinomina atomicamente. Il file
definitivo esiste solo quando è completo; la GUI legge sempre una versione
integra.

---

## 2026-03-23

### Miglioramento flusso salvataggio e selezione cartella

**Problema:** I dialog nativi della GUI (salva file, apri file, scegli cartella)
si aprivano sempre nella cartella dello script (`codice/`) invece che nella
cartella di lavoro configurata dall'utente. Il flusso di uscita richiedeva 3
domande separate (salva? annuale? bollettini?). Non esisteva un modo per salvare
durante la sessione senza uscire dal programma.

**Causa:** I marker GUI (`__GUI_ASKSAVEFILE__`, `__GUI_ASKDIR__`,
`__GUI_ASKOPENFILE__`) non trasportavano parametri — la GUI usava `SCRIPT_DIR`
come `initialdir` di default. Le domande post-salvataggio erano distribuite tra
`menu_uscita_salvataggio()` e `main()`.

**Correzione:**
- `codice/polline_counter.py`:
  - Marker parametrizzati: formato `__GUI_MARKER__|dir|filename` con `OUTPUT_DIR`
    come directory iniziale e nome file suggerito (righe ~487, ~571, ~2103).
  - `menu_uscita_salvataggio()` (riga ~502): nuova signature con `ctx` e `stato`;
    salvataggio rapido per file gia' salvati mid-session o file ripresi; menu
    operazioni aggiuntive unificato (annuale + bollettini) in un'unica scelta 1/2/3.
  - Rimosso codice duplicato in `main()` (domande separate annuale/bollettini).
  - Nuovo comando `s` in `sessione_giorno()` (riga ~2038): salva il file senza
    uscire, ricorda il percorso per salvataggi successivi.
  - `display_menu()`: aggiunta riga help per il comando `s`.
- `codice/polline_counter_gui.py`:
  - `_handle_gui_markers()` (riga ~429): parsing parametri dopo il marker base,
    delimitati da `|` e terminati da `\n`; fallback a `SCRIPT_DIR` se assenti.
  - `initialdir` e `initialfile` dinamici nei dialog `filedialog`.
  - Fix Enter vagante: flag `_dialog_active` previene che un evento `<Return>`
    propagato dalla chiusura del filedialog invii una stringa vuota allo stdin,
    saltando l'input successivo dello script.

### Template bollettino: rimozione "Dott.ssa Marta Pezzato" e larghezze legenda

**Problema:** I template Word del bollettino pollinico (ITA e ENG) riportavano
nell'intestazione il nome "Dott.ssa Marta Pezzato / Dr. Marta Pezzato" tra i
collaboratori. Inoltre le celle della tabella legenda erano troppo strette e il
testo andava a capo.

**Causa:** Il nome era presente direttamente nei file `.docx` template. Le
larghezze delle colonne della tabella legenda (totale ~6269 dxa ≈ 11 cm) erano
insufficienti per contenere il testo su una sola riga.

**Correzione:**
- `codice/ITA_Template_Bollettino_pubblicazione.docx`: rimosso
  "- Dott.ssa Marta Pezzato " dal run del paragrafo intestazione.
- `codice/ENG_Template_Bollettino_pubblicazione.docx`: rimossi i runs
  "– Dr. Marta Pezzato" dal paragrafo intestazione.
- Entrambi i template: larghezze colonne tabella legenda aggiornate da
  ~6269 dxa a 11800 dxa (~20.8 cm), con distribuzione
  [4200, 2200, 1900, 1900, 1600] dxa per le cinque celle.

### Revisione codice: fix critici, ridondanze e pulizia

**Fix 1-2 — Thread safety autosave e SIGTERM sincrono**
- `polline_counter.py`: sostituito flag booleano `_autosave_running` con
  `threading.Lock` (`_autosave_lock`) per serializzare `wb.save()` rispetto
  alle modifiche del main thread. Aggiunto parametro `sincrono=True` per
  salvataggi in contesti dove il thread non puo' completarsi (SIGTERM,
  KeyboardInterrupt).
- Il SIGTERM handler ora chiama `_attendi_autosave()` + `autosave(sincrono=True)`
  invece di lanciare un thread daemon che rischiava di non completarsi.

**Fix 3 — `conteggio_autosave` dopo undo**
- `sessione_giorno`: dopo un undo, `conteggio_autosave` viene decrementato
  coerentemente con `conteggio`, evitando desincronizzazione degli autosave.

**Fix 4 — Errori lettura Excel nella GUI**
- `polline_counter_gui.py`: `_leggi_dati_thread` ora mostra l'errore nella
  label info del tab Bollettino invece di ignorarlo silenziosamente.

**Fix 5 — Soglie unificate per bollettino Word**
- `BOLL_WORD_RIGHE`: aggiunto campo `soglie_famiglia` a ogni riga.
- `genera_bollettini_word`: ora carica le soglie da `carica_soglie()` (foglio
  integrato o file esterno) e usa i valori hardcoded solo come fallback.
  Eliminata la doppia fonte di verita'.

**Fix 6 — Helper `leggi_fattore(ws)`**
- Nuova funzione `leggi_fattore()` che centralizza la lettura del fattore
  di conversione da cella Q3. Sostituisce il pattern inline ripetuto in
  `genera_bollettini_word`, `esporta_riepilogo_annuale` e `_raccogli_dati` (GUI).

**Fix 7 — Costanti stili openpyxl a livello di modulo**
- Estratte 9 costanti di modulo: `THIN_BORDER`, `FILL_GIALLO`, `FILL_VERDE`,
  `FILL_VERDE_CHIARO`, `FILL_BLU`, `FONT_BOLD`, `FONT_BOLD_BIG`,
  `FONT_BIANCO_BOLD`, `ALIGN_CENTER`, `ALIGN_CENTER_WRAP`.
- Sostituite le variabili locali omonime in 5 funzioni:
  `crea_intestazione_annuale`, `scrivi_riga_annuale`,
  `crea_foglio_settimana_annuale`, `scrivi_colonna_calendario`,
  `crea_intestazione_calendario`.

**Fix 8 — Rimozione dead code**
- Rimossa costante `BOLL_START_ROW` (mai usata).
- Rimossa funzione `formatta_data_annuale` (wrapper di `strftime`, una riga,
  un solo punto di utilizzo — inlineato).
- Rimossa funzione `giorno_abbrev` (un solo punto di utilizzo — inlineato).

**Fix 10 — Riduzione parametri `sessione_giorno`**
- Da 12 parametri a 5: `ctx, giorno_num, data_str, log_row, stato`.
- Il dict `ctx` raggruppa i parametri invarianti della sessione
  (`ws_riepilogo`, `ws_log`, `wb`, `lunedi`, `lunedi_str`, `prima_data`,
  `nome_ripreso`, `file_ripreso`), creato una volta in `main()`.

---

## 2026-03-17

### GUI: compatibilità tkinter con macOS 26 (Tahoe / Tk 9.0)

**Problema:** la GUI (`polline_counter_gui.py`) presentava quattro problemi
di incompatibilità con macOS 26 (Tahoe) e Tk 9.0:
1. Font `"Monospace"` non valido su macOS (causava fallback su font sans-serif).
2. Con Tk 9.0 e il tema `aqua` nativo, `tag_configure(background=...)` sui
   widget `Treeview` veniva ignorato (tab Bollettino senza colori).
3. `focus_force()` su macOS causa conflitti con la gestione del focus nelle
   finestre di dialogo native.
4. Il tema `sv_ttk` (Sun Valley, stile Windows 11) veniva attivato anche su
   macOS se installato, alterando l'aspetto nativo.

**Causa:** il codice non distingueva macOS (`darwin`) dagli altri sistemi Unix,
trattandolo identicamente a Linux. macOS usa font diversi, il tema Tk `aqua`
con comportamento diverso in Tk 9.0, e politiche di focus più restrittive.

**Correzione** (`codice/polline_counter_gui.py`):
- `_MONO_FONT`: aggiunto caso `darwin` → `"Menlo"` (font monospace nativo macOS).
- `_build_ui()`: aggiunto `style.map("Treeview", background=[], foreground=[])`
  solo su `darwin`, per azzerare il mapping del tema `aqua` e permettere a
  `tag_configure` di avere effetto.
- `_handle_gui_markers()`: `focus_force()` saltato su `darwin`; si usa solo
  `lift()` che è sufficiente su macOS.
- `main()`: `sv_ttk.set_theme("light")` condizionato a `sys.platform == "win32"`.
- `_start_subprocess()`: aggiunto controllo `frozen` nel ramo Unix/macOS.
  In modalità frozen (PyInstaller `.app`) il file `polline_counter.py` non
  esiste nel bundle; il subprocess ora si rilancia con `--cli` come fa già
  il ramo Windows. Senza questa fix l'app `.app` si avviava ma il pannello
  terminale restava vuoto (processo non partiva).

---

## 2026-03-06

### Bollettino Word: ridistribuzione larghezze colonne tabella

**Problema:** le celle dei giorni della settimana avevano larghezze
disomogenee (1.47–1.96 cm) e insufficienti per contenere il testo su
una riga sola (es. "Mercoledì 17" in Arial Narrow 9pt bold).
La tabella usava solo 22.73 cm dei 27.16 cm disponibili (pagina landscape,
margini 1.27 cm).

**Causa:** le larghezze originali del template erano progettate per una
settimana specifica; colonne asimmetriche e spazio inutilizzato sulla destra.

**Correzione** (`codice/polline_counter.py`, `genera_bollettini_word`):
- Aggiunta costante `_COL_WIDTHS = [2000, 1300×7, 1800, 2498]` (dxa):
  tutte e 7 le colonne giorno uguali a 1300 dxa (2.29 cm).
- Aggiunta funzione interna `_set_table_widths(table)`: modifica
  `w:tblGrid/w:gridCol` e `w:tblPr/w:tblW` per applicare le nuove
  larghezze e portare la tabella a 15398 dxa (27.16 cm, area piena).
- Chiamata `_set_table_widths(table)` subito dopo `Document(template_path)`.
- Colonna specie: 2000 dxa (3.53 cm, invariata);
  colonna Media: 1800 dxa (3.17 cm, +282 dxa);
  colonna Tendenza: 2498 dxa (4.41 cm, invariata circa).

---

### Aggiornamento CLAUDE.md e ISTRUZIONI.txt

**CLAUDE.md:**
- Struttura file: aggiunti `ITA_Template_Bollettino_pubblicazione.docx` e
  `ENG_Template_Bollettino_pubblicazione.docx` nella cartella `codice/`.
- Tabella funzioni principali: aggiornata — rimossa `chiedi_cartella_salvataggio`
  (eliminata) e `genera_bollettino` (rimossa); aggiunte `chiedi_percorso_salvataggio`
  e `genera_bollettini_word`; aggiornata descrizione di `menu_uscita_salvataggio`.
- Marker GUI: aggiunto `__GUI_ASKSAVEFILE__` → `filedialog.asksaveasfilename()`.
- Tracking file: corretto — `[auto-salvato]` ora include il path completo nel
  messaggio (`[auto-salvato]: /path/...`), non usa più glob in `SCRIPT_DIR`.
- Dipendenze: aggiunto `python-docx` come opzionale.
- Build Windows: aggiunto `python-docx` nel comando pip install.
- `applica_formattazione.py`: corretto "tre copie (root, linux/, windows/)" in
  "due copie (codice/, windows/)"; `linux/` non esiste piu'.

**ISTRUZIONI.txt:**
- REQUISITI: aggiunta dipendenza opzionale `python3-docx`.
- SALVATAGGIO: corretto "ogni 10 inserimenti" in "ogni 5"; aggiornata
  descrizione del salvataggio definitivo.
- Aggiunta sezione "BOLLETTINI WORD (ITA/ENG)".

---

### Bollettino Word: allineamento completo alla formattazione del template

**Problema:**
1. Giorni ITA senza i accentate ("Lunedi" invece di "Lunedì", ecc.).
2. Colore blu `002060` del testo perduto in intestazione e colonna nomi:
   `_set_cell_text` eliminava i run originali senza ripristinare il colore.
3. Righe dati senza bordi neri (`add_row()` non eredita `tcBorders`).
4. Font size non impostato (template: 10pt per cella 0, 9pt per il resto).
5. Font bold non impostato per le celle intestazione.
6. Allineamento verticale (`center`) e paragrafo (`center`) assenti nelle
   righe dati.
7. Altezza righe dati non impostata (template: 360 twips = 18pt).
8. En-dash ("–") nel titolo sostituito da trattino semplice ("-").

**Causa:** confronto sistematico tra XML del template e del file generato.

**Correzione** (`codice/polline_counter.py`):
- `_GIORNI_ITA_LONG` aggiornata con i accentate (Lunedì, Martedì, ecc.).
- Import `Pt` aggiunto a `from docx.shared import RGBColor, Pt`.
- `_set_cell_text`: aggiunti parametri `color`, `bold`, `size_pt`.
- Nuova `_set_cell_paragraph_format(cell)`: imposta `w:vAlign=center` e
  `w:jc=center` sul paragrafo.
- Nuova `_set_row_height(row, twips)`: imposta `w:trHeight` con `hRule=exact`.
- Chiamate intestazione aggiornate: `color="002060"`, `bold=True`,
  `size_pt=10` (cella 0) e `size_pt=9` (celle giorni); en-dash nel titolo.
- Loop dati: `_set_cell_borders` + `_set_cell_paragraph_format` su ogni
  cella; `color="002060"`, `size_pt=9` sul nome specie;
  `_set_row_height(new_row, 360)` su ogni riga aggiunta.

---

## 2026-03-05

### Salvataggio: dialog nativa e semplificazione flusso

**Problema:** il menu di uscita aveva 3 opzioni numeriche confuse; la scelta
"sovrascrivere file esistente" era ridondante con la dialog nativa.

**Correzione:**
- `codice/polline_counter.py`: rimossa `chiedi_nome_file` e `chiedi_cartella_salvataggio`;
  aggiunta `chiedi_percorso_salvataggio(nome_default)` che stampa il marker
  `__GUI_ASKSAVEFILE__` (GUI: apre asksaveasfilename; CLI: prompt testuale con default).
  `menu_uscita_salvataggio` ridotto a ~20 righe: chiede "Salvare e uscire? (s/n)",
  poi apre la dialog. In CLI chiede conferma sovrascrittura se il file esiste già;
  in GUI la dialog nativa gestisce la conferma autonomamente.
- `codice/polline_counter_gui.py`: aggiunto `__GUI_ASKSAVEFILE__` a `_GUI_MARKERS`
  e a `_handle_gui_markers` (apre `filedialog.asksaveasfilename`).
- Riduzione netta: ~85 righe CLI, invariato GUI (aggiunta ~6 righe per la nuova dialog).


### Generazione bollettini Word (ITA/ENG) al termine della sessione

**Problema:** i bollettini Word venivano compilati manualmente ogni settimana.

**Correzione:**
- `codice/polline_counter.py`: aggiunta costante `BOLL_WORD_RIGHE` (35 righe, con
  nome ITA, nome ENG, righe riepilogo da sommare, soglie) e funzione
  `genera_bollettini_word(ws_riepilogo, lunedi, lunedi_str, cartella)`.
  Al termine della sessione (dopo salvataggio), viene proposto il prompt
  "Generare i bollettini Word (ITA/ENG)? (s/n)"; se confermato, vengono
  creati `Bollettino_ITA_{settimana}.docx` e `Bollettino_ENG_{settimana}.docx`
  nella stessa cartella del file Excel.
- Le specie/famiglie con tutti i valori a zero vengono escluse automaticamente.
- Le celle dei 7 giorni e della media sono colorate secondo la scala
  (verde/giallo/arancio/rosso) senza testo; la colonna Tendenza e' vuota.
- `codice/ITA_Template_Bollettino_pubblicazione.docx` e
  `codice/ENG_Template_Bollettino_pubblicazione.docx`: template copiati
  da `/home/Simone/Documenti/Spec_Igiene/bollettini pollinici/`.
- Import opzionale `python3-docx` con messaggio di errore chiaro se mancante.

### Bollettino: aggregazione famiglie e formattazione condizionale nel template

**Problema:**
Le righe famiglia nel bollettino (es. BETULACEAE) referenziavano solo la riga
della famiglia nel riepilogo, senza sommare le sottospecie (Alnus, Betula).
Il bollettino non aveva formattazione condizionale per i livelli di concentrazione.

**Correzione** (`script_aiuto/applica_formattazione.py`):
- Aggiunto import `CellIsRule` da `openpyxl.formatting.rule`.
- Aggiunti fill `CF_VERDE/GIALLO/ARANCIO/ROSSO` per la formattazione condizionale.
- Definita struttura `BOLL_FAMIGLIE`: mappatura di ogni riga famiglia del
  bollettino alle righe del riepilogo da sommare, con soglie assente/bassa/media.
- Aggiunta funzione `aggiorna_bollettino(ws)` che:
  - Azzera le CF pre-esistenti nel foglio (erano presenti CF generiche ereditate
    su tutte le righe, anche le sottospecie).
  - Per le 6 famiglie con sottospecie (BETULACEAE, COMPOSITAE, CORYLACEAE,
    FAGACEAE, OLEACEAE, SALICACEAE): riscrive le formule giornaliere e media
    come somma di famiglia + sottospecie, su entrambi i lati del bollettino
    (E-L sinistra, Q-X destra).
  - Per tutte le 17 famiglie/spore con soglie: applica 4 regole CF
    (verde/giallo/arancio/rosso) sulle celle E-L e Q-X di ciascuna riga famiglia.
    Le sottospecie non ricevono CF.
- Chiamata `aggiorna_bollettino(ws)` aggiunta in `applica_formattazione()`.
- Script eseguito: template `Polline_Template_Settimanale.xlsx` aggiornato.

**Famiglie nel bollettino con soglie (17):**
ACERACEAE, BETULACEAE, CHENO-AMAR, COMPOSITAE, CORYLACEAE, CUP-TAXACEAE,
FAGACEAE, GRAMINEAE, OLEACEAE, PINACEAE, PLANTAGINACEAE, PLATANACEAE,
SALICACEAE, ULMACEAE, URTICACEAE, Alternaria, Cladosporium.

---

## 2026-03-04

### GUI: nascosti comandi r e w dal menu (ridondanti con le tab live)

**Problema:** nella versione GUI i comandi `r` (riepilogo giornaliero) e `w`
(riepilogo settimanale) comparivano nel menu del terminale emulato, ma le stesse
informazioni sono già visibili in tempo reale nelle tab "Giornaliero" e
"Settimanale" del pannello destro.

**Correzione:**
- `codice/polline_counter_gui.py`, `_start_subprocess()`: aggiunto `"--gui"`
  alla riga di comando del subprocess (sia Linux/pty che Windows/pipe).
- `codice/polline_counter.py`: aggiunto flag `_GUI_MODE = "--gui" in sys.argv`;
  in `display_menu()` le righe `r` e `w` vengono stampate solo se
  `not _GUI_MODE`. I comandi restano funzionanti da CLI.

---

### Bollettino integrato nel template Excel

**Problema:** il bollettino pollinico veniva generato dinamicamente da Python
(`genera_bollettino`) ad ogni autosave e al comando `g`. Richiedeva codice
ridondante e non era sempre presente nel file se la sessione era breve.

**Correzione:**
- `codice/Polline_Template_Settimanale.xlsx`: pre-popolato con tutte e 35 le
  specie di `SOGLIE_MAPPING` nelle righe 76–110, con formule Excel che
  referenziano la tabella dati grezzi (`=IF(G6>0,ROUND(G6*$Q$3,1),0)` ecc.),
  intestazioni giornaliere dinamiche (`=IFERROR(PROPER(TEXT($J$3+n,"DDDD"))…`),
  e formattazione condizionale per i colori (140 regole CF, `stopIfTrue=True`).
  Il bollettino è ora sempre presente e si aggiorna automaticamente in Excel.
- `codice/polline_counter.py`:
  - Rimossa funzione `genera_bollettino()` (~190 righe).
  - Rimossa funzione `_colore_concentrazione()`.
  - Rimossi i costanti `FILL_ASSENTE/BASSA/MEDIA/ALTA`.
  - `compila_intestazione()`: J3 e K3 ora memorizzano la data come valore
    Excel (non stringa), con `number_format = "DD-MM-YYYY"`, per consentire
    alle formule del bollettino di calcolare i nomi dei giorni.
  - `autosave()`: rimossi parametri `ws_riepilogo` e `lunedi` (non più usati);
    aggiornate tutte le chiamate.
  - Rimosso il comando `g` (genera bollettino) dal loop di inserimento e dal menu.
- `script_aiuto/setup_bollettino_template.py`: nuovo script di manutenzione da
  eseguire manualmente se si aggiorna `SOGLIE_MAPPING` o le soglie di
  concentrazione, per rigenerare la sezione bollettino nel template.

---

### Soglia Alternaria: "Assente" estesa a 0–1,9

**Problema:** la soglia "Assente" per Alternaria era "0 – 1" (max 1,0 p/m³).

**Correzione:** `codice/concentrazioni_polliniche.xlsx`, riga 19, colonna B:
valore aggiornato da `0 – 1` a `0 – 1,9`.

---

### Gestione autosave fine sessione: domanda all'utente

**Problema:** alla fine della sessione il file autosave veniva gestito in modo
automatico senza coinvolgere l'utente: se si usciva senza salvare veniva sempre
rinominato in `incompleto_*`; se si salvava veniva sempre eliminato silenziosamente.
L'utente non poteva scegliere e restava sempre un file nella cartella.

**Correzione:** `codice/polline_counter.py`, funzione `pulisci_file_temporanei()`:
- Uscita **senza** salvare: se l'autosave esiste, chiede
  "Conservare il lavoro per riprenderlo alla prossima sessione? (s/n)".
  Risposta `s` → rinomina in `incompleto_*` come prima;
  risposta `n` → elimina l'autosave.
- Uscita **con** salvataggio: l'autosave viene eliminato automaticamente
  (il file definitivo è già stato salvato, nessuna domanda necessaria).
- Il file ripreso (`incompleto_` o `~autosave_`) viene comunque eliminato
  dopo un salvataggio riuscito (comportamento invariato).
- Se l'autosave non esiste (sessione breve, nessun dato inserito), nessuna
  domanda viene posta.

---

### Bollettino: celle con formule Excel invece di valori statici

**Problema:** le celle dei valori giornalieri e della media nelle due tabelle
del bollettino (righe 73+, colonne D–L e P–Y del foglio `riepilogo_settimana`)
contenevano dati numerici calcolati da Python e scritti come valori statici.
Modificando i dati grezzi dopo la generazione del bollettino, i valori del
bollettino rimanevano obsoleti.

**Causa:** `genera_bollettino()` calcolava `conc = vals * fattore` in Python
e scriveva `round(val, 1)` direttamente nella cella.

**Correzione:** `codice/polline_counter.py`, funzione `genera_bollettino()`:
- `righe_dati` ora include `row_riep` (riga del dato grezzo nel foglio).
- Celle giornaliere T1 e T2 (es. colonna E riga 76): formula
  `=IF(G{row_riep}>0,ROUND(G{row_riep}*$Q$3,1),0)` che referenzia la cella
  grezza corrispondente moltiplicata per il fattore di conversione in `$Q$3`.
- Celle media T1 e T2 (es. colonna L riga 76): formula
  `=ROUND(SUM(G{row_riep}:M{row_riep})*$Q$3/7,1)`.
- I colori nella tabella T2 continuano a essere calcolati in Python al momento
  della generazione (invariato).

---

## 2026-03-03

### Fix launcher Desktop e aggiornamento regole CLAUDE.md

**Problema:** il launcher GNOME sul Desktop (`~/Scrivania/ContaPollinica.desktop`)
puntava a `pollencounter/AVVIA_CONTA_POLLINICA_GUI.sh` (root del progetto), ma
dopo la riorganizzazione del 2026-03-03 lo script e' stato spostato in
`script_aiuto/`. Il launcher era quindi rotto.

**Causa:** la riorganizzazione delle cartelle non aveva incluso l'aggiornamento
del file `.desktop`. Il CLAUDE.md non conteneva la regola di aggiornarlo.

**Correzione:**
- `~/Scrivania/ContaPollinica.desktop`: campo `Exec` aggiornato da
  `.../pollencounter/AVVIA_CONTA_POLLINICA_GUI.sh` a
  `.../pollencounter/script_aiuto/AVVIA_CONTA_POLLINICA_GUI.sh`.
- `CLAUDE.md` (sezione "Note operative"): aggiunta regola che impone di
  aggiornare il launcher `.desktop` dopo ogni spostamento di script o cambio
  di percorsi, con il path completo e il valore attuale del campo `Exec`.

---

## 2026-03-03

### Aggiunta cartella mac/ con script di avvio e istruzioni per macOS

**Motivazione:** fornire supporto per utenti macOS, in parallelo con quanto
gia' disponibile per Windows e Linux.

**Correzione:** creazione della cartella `mac/` con i seguenti file:
- `AVVIA_CONTA_POLLINICA_GUI.sh` — avvio GUI da Terminale (macOS)
- `AVVIA_CONTA_POLLINICA.sh` — avvio CLI da Terminale (macOS)
- `build_app.sh` — script per creare `Conta_Pollinica.app` con PyInstaller
  (da eseguire su un Mac; usa separatore `:` in `--add-data` come richiesto
  da PyInstaller su sistemi POSIX, e `--windowed` senza `--onefile` per
  produrre un vero bundle `.app`)
- `ISTRUZIONI_MAC.txt` — istruzioni d'uso per utenti macOS

**Nota:** l'eseguibile `.app` non e' incluso perche' non compilabile da Linux;
il file `build_app.sh` va eseguito su un Mac quando disponibile.

---

### Riorganizzazione struttura cartelle del progetto

**Motivazione:** separare il codice sorgente, gli script di utilità, gli output
e i dati storici in cartelle dedicate per maggiore chiarezza.

**Nuova struttura:**
- `codice/` — script Python principali (`polline_counter.py`, `polline_counter_gui.py`),
  template Excel, soglie concentrazioni, `pollencounter.cfg`
- `script_aiuto/` — script di avvio Linux (`.sh`) e `applica_formattazione.py`
- `letture_settimanali/` — invariata (output sessioni)
- `riferimenti/` — file Excel storici di riferimento
- `windows/` — invariata (`.bat`, `.exe`)

**File modificati per aggiornare i percorsi:**
- `script_aiuto/applica_formattazione.py`: `BASE_DIR` aggiornato a `../codice/`
- `script_aiuto/AVVIA_CONTA_POLLINICA_GUI.sh`: percorso GUI → `../codice/`
- `script_aiuto/AVVIA_CONTA_POLLINICA.sh`: percorso script → `../codice/`
- `windows/AVVIA_CONTA_POLLINICA.bat`: percorso GUI → `..\codice\`
- `windows/build_exe.bat`: tutti i percorsi sorgente → `..\codice\`
- `CLAUDE.md`: struttura e comandi di build aggiornati
- `ISTRUZIONI.txt`: comandi di avvio aggiornati

**Note:** `polline_counter.py` e `polline_counter_gui.py` non richiedono modifiche
(usano `Path(__file__).parent` e si adattano automaticamente alla nuova posizione).

---

## 2026-03-03

### Ripristino cfg stabile: rimossa auto-aggiornamento cartella a fine sessione

**Problema:** la modifica precedente aggiornava automaticamente il cfg con la
cartella usata per l'ultimo salvataggio, sovrascrivendo la cartella di default
dell'anno ad ogni sessione.

**Correzione:** rimossa `_aggiorna_config()` e la relativa chiamata in `main()`.
Il cfg ora rimane stabile sulla cartella di default configurata dall'utente
(una volta per anno). Se lo script lavora con file da un'altra cartella
(tramite importa / chiedi_cartella_salvataggio), questo avviene senza toccare
il cfg. File: `polline_counter.py`.

---

## 2026-03-03

### Fix lag input e aggiornamento live tab GUI

**Problema 1 — Lag durante l'inserimento pollini:**
`autosave()` chiamava `wb.save()` nel thread principale del subprocess,
bloccando stdin per 0.5-2s ogni 5 inserimenti. L'utente vedeva il cursore
"congelato" e i codici digitati apparivano tutti insieme dopo il save.

**Causa:** serializzazione xlsx (XML + ZIP) sincrona nel main thread.

**Correzione:** `autosave()` ora lancia `wb.save()` in un thread daemon
(`_do_save`). Aggiunto flag `_autosave_running` per saltare se il save
precedente e' ancora in corso (evita accumulo). Aggiunto `_attendi_autosave()`
chiamato prima di ogni salvataggio definitivo in `menu_uscita_salvataggio()`
(`polline_counter.py`, funzione `autosave` e `menu_uscita_salvataggio`).

**Problema 2 — Tab GUI non aggiornati durante la sessione:**
- La GUI tracciava il file importato (non cambia in memoria) invece
  dell'autosave live. Il primo aggiornamento arrivava solo al 5° inserimento.
- `_refresh_running` veniva resettato a `False` all'inizio di `_refresh_summary`
  prima che il thread finisse: se arrivava un `[auto-salvato]` durante la
  lettura xlsx, veniva schedulato un secondo timer concorrente.

**Correzione:**
- `sessione_giorno()` ora fa un autosave immediato all'avvio (prima del loop),
  cosi' la GUI riceve `[auto-salvato]:` subito dopo `Giorno:` e inizia a
  leggere il file live da zero inserimenti (`polline_counter.py`).
- `_refresh_running` non viene piu' resettato all'inizio di `_refresh_summary`:
  rimane `True` per tutta la durata del timer + thread, viene azzerato solo
  in `_schedula_prossimo_refresh` quando la sessione termina
  (`polline_counter_gui.py`).
- `_applica_dati` usa `tree.delete(*children)` (singola chiamata Tcl) invece
  di un loop per ogni riga, riducendo il tempo nel main thread
  (`polline_counter_gui.py`).

---

## 2026-03-03

### cfg aggiornato a fine sessione con la cartella effettivamente usata

**Problema:** se l'utente salvava il file in una cartella diversa da quella
configurata nel cfg, alla sessione successiva `cerca_file_esistenti()` cercava
nell'old `OUTPUT_DIR` e non trovava i file appena creati.

**Causa:** `carica_o_crea_config()` scriveva il cfg solo alla prima configurazione
dell'anno; i salvataggi successivi in cartelle diverse non aggiornavano il cfg.

**Correzione:** aggiunto `_aggiorna_config(cartella)` (`polline_counter.py`,
prima di `carica_o_crea_config`). Chiamato in `main()` dopo ogni salvataggio
riuscito con `cartella_salvata`, in modo che il cfg rifletta sempre l'ultima
cartella usata e la prossima sessione parta da lì.

---

## 2026-03-03

### Fix refresh live GUI: autosave non trovato quando OUTPUT_DIR != SCRIPT_DIR

**Problema:** il pannello di riepilogo live nella GUI non si aggiornava durante
l'inserimento dati. Il refresh veniva schedulato solo quando la GUI riusciva a
individuare il file autosave, ma la ricerca usava `SCRIPT_DIR.glob("~autosave_*.xlsx")`
(sempre la cartella root dello script), mentre l'autosave veniva scritto in
`OUTPUT_DIR` (la cartella configurata da `pollencounter.cfg`). Se le due
cartelle erano diverse il file non veniva mai trovato e `_tracked_file` restava None.

**Causa:** introdotto con la feature `pollencounter.cfg` (2026-02-27): prima
`OUTPUT_DIR` coincideva sempre con `SCRIPT_DIR`, dopo poteva divergere.

**Correzione:**
- `polline_counter.py` (riga ~2081): cambiato `print("  [auto-salvato]")` in
  `print(f"  [auto-salvato]: {OUTPUT_DIR / f'~autosave_{lunedi_str}.xlsx'}")`.
  Il path completo del file e' ora incluso nel messaggio.
- `polline_counter_gui.py` (`_detect_tracked_file`): sostituita la ricerca glob
  in `SCRIPT_DIR` con parsing regex del path direttamente dal messaggio
  `[auto-salvato]: /percorso/file.xlsx`. Se il file esiste, viene impostato come
  `_tracked_file` e il refresh parte.
- `pollencounter.cfg`: aggiornato il path 2026 da `linux/letture_settimanali`
  (non piu' esistente) a `letture_settimanali` (root del progetto).

---

### Riorganizzazione struttura directory

**Motivazione:** ridurre la ridondanza delle copie di sorgenti e dati presenti
in piu' cartelle (`linux/`, `windows/`, root). I file `.py` e `.xlsx` avevano
tre copie che andavano sincronizzate manualmente dopo ogni modifica.

**Correzione:**

- **Sorgenti unici in root:** eliminati `windows/polline_counter.py`,
  `windows/polline_counter_gui.py`, `windows/concentrazioni_polliniche.xlsx`,
  `windows/Polline_Template_Settimanale.xlsx` (tutti identici al master in root).
  La cartella `windows/` ora contiene solo i `.bat`, l'exe e le istruzioni.

- **`build_exe.bat` e `AVVIA_CONTA_POLLINICA.bat`** aggiornati con path `..`
  per referenziare i sorgenti nella root padre.

- **Script shell spostati in root:** `AVVIA_CONTA_POLLINICA_GUI.sh` e
  `AVVIA_CONTA_POLLINICA.sh` spostati da `linux/` alla root e corretti
  (il CLI puntava erroneamente a `$SCRIPT_DIR/polline_counter.py`
  che non esisteva in `linux/`).

- **`linux/` svuotata:** rimossi `.sh`, `concentrazioni_polliniche.xlsx`,
  `Polline_Template_Settimanale.xlsx` (versione obsoleta, 15K, priva del
  foglio "soglie"). Restano solo file root-owned (`__pycache__`, `.claude/`)
  eliminabili con `sudo rm -rf linux/`.

- **`letture_settimanali/` creata in root:** spostati i file di output
  di sessioni reali (`Conta_Pollinica_16-02-2026.xlsx`,
  `Conta_Pollinica_23-02-2026.xlsx`) che erano dispersi in `linux/`.

- **Duplicati eliminati in root:** `concentrazioni_polliniche (1).xlsx`
  (duplicato accidentale) e `Polline_Template_Settimanale_BACKUP.xlsx`.

- **`ISTRUZIONI.txt`** spostato da `linux/` a root; corretto riferimento
  a `aggiorna_template.py` (eliminato) con `applica_formattazione.py`.

- **`CLAUDE.md`** aggiornato: struttura file, comando build Wine con path
  `../`, convenzioni, note operative.

---

## 2026-03-02

### Rebuild eseguibile Windows (Conta_Pollinica.exe)

**Motivazione:** l'exe precedente (build 26 feb ore 20:26) non includeva le
modifiche funzionali del 27 feb (riga "G. anno", foglio W##, config
`pollencounter.cfg`).

**Correzione:** ricompilato con Wine + Python Windows 3.11 + PyInstaller
`--onefile --windowed`. Nuovo exe: 12 MB, timestamp 2 mar.

---

### Uniformazione file Python e pulizia utility template

**Problema:**
1. `windows/polline_counter.py` era rimasto indietro di una modifica rispetto al
   master (3 righe di commento divergenti alle righe 157–160, nessuna differenza
   funzionale).
2. Coesistevano due script di manutenzione template (`linux/aggiorna_template.py`
   e `applica_formattazione.py`) con logiche parzialmente sovrapposte e
   incompatibili (colori diversi, il primo inseriva formule AVERAGE non necessarie,
   il secondo aggiornava tutte e tre le copie del template mentre il primo solo
   `linux/`).

**Causa:** la copia Windows non era stata aggiornata dopo l'ultima modifica del
27-02 ore 17:54. Lo script `linux/aggiorna_template.py` era uno script più
vecchio mai consolidato nel workflow ufficiale.

**Correzione:**
- `windows/polline_counter.py`: aggiornato copiando il master (ora identici
  byte-per-byte).
- `linux/aggiorna_template.py`: eliminato. La utility canonica di manutenzione
  template è `applica_formattazione.py` in root.
- `CLAUDE.md`: rimosso riferimento a `aggiorna_template.py` dalla struttura file;
  aggiunta sezione "Utility di manutenzione template" che documenta
  `applica_formattazione.py`.

---

## 2026-02-27

### Riga "giorno dell'anno" (G. anno) nei fogli annuali

**Problema:** le intestazioni a data nel Calendario e nei fogli W## mostravano
solo la data nel formato dd/mm, senza indicare a quale giorno dell'anno
(1-366) corrispondesse.

**Correzione:**
- `polline_counter.py`:
  - Costanti: aggiunto `_CAL_DOY_ROW = 4`; `_CAL_DATA_START_ROW` spostato
    da 4 a 5; `_CAL_SEP_ROW` aggiornato di conseguenza (52).
  - `crea_intestazione_calendario()`: aggiunta riga 4 con label "G. anno"
    in colonna A; `freeze_panes` aggiornato a "B5".
  - `scrivi_colonna_calendario()`: dopo l'intestazione data, scrive il
    numero di giorno dell'anno nella riga `_CAL_DOY_ROW` per ogni colonna.
  - `crea_foglio_settimana_annuale()`: aggiunta funzione interna
    `_scrivi_doy()` che scrive la riga "G. anno" (giorno 1-366) subito
    sotto l'intestazione in entrambe le sezioni (CONTA GREZZA e
    CONCENTRAZIONI), con colore coerente (giallo / blu).
- Copiato `windows/polline_counter.py`.

### Foglio settimanale nel riepilogo annuale (W##)

**Problema:** il riepilogo annuale non aveva una vista organizzata per settimana;
era possibile vedere i dati solo per giorno (foglio Dati) o per specie (Calendario).

**Correzione:**
- `polline_counter.py`: aggiunte funzioni `_nome_foglio_settimana()`,
  `_posizione_foglio_settimana()`, `crea_foglio_settimana_annuale()`.
  Il foglio e' denominato `W##` (numero ISO settimana, es. `W05`), creato o
  sovrascritto ad ogni esportazione. Layout: due sezioni verticali —
  "CONTA GREZZA" (Specie x 7 giorni + Totale settimana) e
  "CONCENTRAZIONI p/m3" (stessa struttura + Media settimana).
  Pollini e spore separati da una riga separatore. Colori e stili
  coerenti con il resto del file annuale (verde/verde chiaro per le
  specie monitorate, giallo per gli header grezzi, blu per le conc.).
  I fogli W## sono inseriti in ordine crescente dopo i fogli fissi
  ("Dati Anno", "Calendario").
- `esporta_riepilogo_annuale()`: chiama `crea_foglio_settimana_annuale()`
  dopo il loop dei giorni, prima del salvataggio.
- Copiato `windows/polline_counter.py`.

### Configurazione cartella di lavoro per anno (pollencounter.cfg)

**Problema:** `OUTPUT_DIR` era fisso alla cartella dello script. Se l'operatore
salvava i file settimanali in cartelle diverse, il riepilogo annuale si
frammentava in piu' posizioni e i file non venivano trovati al riavvio.

**Causa:** Assenza di memoria persistente della cartella di lavoro.

**Correzione:**
- `polline_counter.py` (righe 14-168, 1869-1928): aggiunto `import json`,
  costante `CONFIG_FILE` (`pollencounter.cfg` accanto allo script/exe),
  funzione `carica_o_crea_config()` che legge/crea il cfg per anno e
  all'avvio di `main()` riassegna `OUTPUT_DIR` (con `global`) prima di
  qualsiasi operazione su file.
- Il file cfg e' in JSON, una chiave per anno (es. `"2026": "/path/..."`)
  cosi' cambia automaticamente al cambio anno.
- Supporto marker GUI `__GUI_ASKDIR__` per la scelta della cartella.
- Copiato `windows/polline_counter.py`.

---

## 2026-02-26

### Riepilogo annuale: layout e foglio Calendario

**Feature:**
- Formato data nel riepilogo annuale cambiato da "gio 01/gen/2026" a "23/02/2026"
  (più compatto, applicato a tutte le iterazioni del codice).
- Foglio "Dati {anno}": larghezze colonne ottimizzate (Data=11, dati=4, sep=2,
  gap=3), altezza riga intestazioni=80pt (testo ruotato visibile), blocco
  intestazioni (`freeze_panes="B4"`), auto-filter sulla riga 3.
- Nuovo foglio "Calendario" nello stesso file: layout trasposto con specie in
  righe (pollini 01-47 + separatore + spore 48-59) e date in colonne.
  Mostra solo concentrazioni (p/m3). Larghezza colonna specie=26, colonne
  data=5, `freeze_panes="B4"`, altezza riga 3=60pt.
- `esporta_riepilogo_annuale()` aggiorna entrambi i fogli sincronizzando la
  stessa scelta duplicati (sovrascrivi/aggiungi/somma).

**Modifiche** (`polline_counter.py`, `windows/polline_counter.py`):
- Aggiunto import `get_column_letter` da `openpyxl.utils`.
- Rimosse costanti `GIORNI_ABBREV_ANN` e `MESI_ABBREV_ANN` (non più usate).
- Aggiunte costanti `_CAL_*` per il layout del foglio Calendario.
- `formatta_data_annuale()`: semplificato a `dt.strftime("%d/%m/%Y")`.
- `crea_intestazione_annuale()`: aggiunta formattazione larghezze/freeze/filter.
- Nuove funzioni: `_cal_row_for_codice()`, `crea_intestazione_calendario()`,
  `trova_colonna_per_data_calendario()`, `_prossima_colonna_calendario()`,
  `scrivi_colonna_calendario()`.
- Foglio rinominato da "Riepilogo {anno}" a "Dati {anno}".
- Nota: l'exe Windows va ricompilato su Windows con `build_exe.bat`.

---

### Riepilogo annuale Excel

**Feature:** dopo il salvataggio del file settimanale, l'utente puo' esportare
i dati in un file `Riepilogo_Annuale_{anno}.xlsx` nella stessa cartella. Il file
raccoglie i dati giornalieri di tutte le settimane: conta grezza e concentrazioni
(valore × fattore).

**Modifiche** (`polline_counter.py`, `windows/polline_counter.py`):
- Aggiunte costanti: `GIORNI_ABBREV_ANN`, `MESI_ABBREV_ANN`, `POLLINI_CODICI`,
  `SPORE_CODICI`, set di formattazione (`ANNUALE_VERDE_CODICI`, ecc.), layout
  colonne riepilogo annuale.
- Nuove funzioni: `formatta_data_annuale()`, `raccogli_dati_giornalieri()`,
  `crea_intestazione_annuale()`, `trova_riga_per_data()`, `scrivi_riga_annuale()`,
  `esporta_riepilogo_annuale()` e helper `_ann_col_grezzo()`, `_ann_col_conc()`,
  `_prossima_riga_annuale()`.
- `menu_uscita_salvataggio()`: ritorna `(bool, Path|None)` con la cartella di
  salvataggio invece del solo bool.
- `sessione_giorno()` e `main()`: aggiornati per gestire la tupla e proporre
  l'esportazione annuale dopo il salvataggio (`"Aggiornare il riepilogo annuale?"`).
- Gestione duplicati: se un giorno e' gia' presente nel file annuale, chiede
  all'utente se sovrascrivere, aggiungere riga o sommare (scelta valida per
  tutta la sessione).
- Formattazione: verde (FF92D050) per specie chiave, verde chiaro (FFC5E0B4) per
  Alternaria, intestazioni gialle (FFE699), bordi thin, formato "0.0" per
  concentrazioni, testo intestazioni ruotato 90 gradi.

---

### Ricompilazione exe con template formattato e soglie

**Problema:** l'exe Windows usava un template `Polline_Template_Settimanale.xlsx`
privo della formattazione visiva (colori intestazioni gialli, fill rosso, ecc.)
e del foglio "soglie" integrato. 99 celle avevano fill diverso rispetto al
template root.

**Correzione:**
- Copiato il template root (con formattazione completa e foglio "soglie") in
  `windows/Polline_Template_Settimanale.xlsx`.
- Ricompilato `Conta_Pollinica.exe` con il template aggiornato.

---

### Fix PermissionError su Windows alla pulizia file temporanei

**Problema:** su Windows (e Wine), alla chiusura della sessione
`pulisci_file_temporanei()` crashava con `PermissionError: [WinError 32]
Violazione di condivisione` tentando di eliminare o rinominare il file
`~autosave_*.xlsx` ancora aperto dalla GUI (thread di refresh).

**Causa:** la GUI legge periodicamente il file autosave con
`openpyxl.load_workbook()` per aggiornare le tabelle live. Su Windows il file
resta lockato brevemente durante la lettura, e se `unlink()` viene chiamato
in quel momento fallisce.

**Correzione** (`polline_counter.py`):
- Aggiunti helper `_safe_remove()` e `_safe_rename()` con retry (3 tentativi,
  pausa 0.5s). Se il file resta lockato, stampa un avviso senza crashare.
- `pulisci_file_temporanei()`: usa i nuovi helper al posto di `unlink()`
  e `rename()` diretti.
- Copiato `polline_counter.py` aggiornato in `windows/`.

---

### Soglie integrate nel template Excel

**Problema:** le soglie di concentrazione pollinica erano in un file separato
(`concentrazioni_polliniche.xlsx`). L'utente doveva assicurarsi di avere il
file nella cartella corretta, creando una dipendenza esterna fragile.

**Correzione:**
- Aggiunto foglio "soglie" a `Polline_Template_Settimanale.xlsx` (root e windows/)
  con tutti i dati copiati da `concentrazioni_polliniche.xlsx`.
- `carica_soglie()` (`polline_counter.py`): aggiunto parametro opzionale `wb=None`.
  Se il workbook contiene un foglio "soglie", legge da li'; altrimenti fallback
  al file esterno (che resta come riferimento).
- Estratta funzione `_parse_soglie_da_foglio()` per riuso del parsing.
- `genera_bollettino()`: passa `wb` a `carica_soglie(wb)`.
- `polline_counter_gui.py`: in `_leggi_dati_thread()`, ricarica le soglie dal
  workbook aperto con `carica_soglie(wb)` e aggiorna `self._soglie`. Cosi'
  funziona anche senza il file esterno.
- Il file `concentrazioni_polliniche.xlsx` non viene eliminato (fallback).
- Aggiunto `OUTPUT_DIR` ai candidati di ricerca del file soglie esterno: quando
  l'exe PyInstaller gira, `SCRIPT_DIR`/`BUNDLE_DIR` puntano alla cartella
  temporanea `_MEI*`, non alla cartella dell'exe. Ora cerca anche li'.
- Copiati `polline_counter.py` e `polline_counter_gui.py` aggiornati in `windows/`.

---

### Bollettino integrato nel foglio riepilogo_settimana

**Problema:** il bollettino pollinico veniva generato come foglio Excel
separato ("bollettino"), scomodo da consultare e non aggiornato
automaticamente durante l'inserimento dati.

**Correzione** (`polline_counter.py`):
- `genera_bollettino()` riscritta: scrive direttamente su `riepilogo_settimana`
  da riga 73 in poi (costante `BOLL_START_ROW = 73`), con pulizia preventiva
  dell'area (righe 72-115, colonne D-Y). Layout: separatore grigio (riga 72),
  titolo (riga 73), intestazioni gialle/blu (riga 75), dati (righe 76+),
  legenda colori in fondo. Non crea piu' il foglio separato.
- `autosave()`: aggiunti parametri opzionali `ws_riepilogo` e `lunedi`.
  Se forniti, chiama `genera_bollettino()` prima del salvataggio, cosi'
  il bollettino si aggiorna ad ogni autosave (ogni 5 inserimenti).
- Chiamate ad `autosave()` nel ciclo di inserimento e nel KeyboardInterrupt
  aggiornate per passare `ws_riepilogo` e `lunedi`.
- Comando "g": messaggio cambiato da "foglio 'bollettino'" a "nel riepilogo".
- `main()`: retrocompatibilita' — se nel workbook caricato esiste un foglio
  "bollettino", viene rimosso automaticamente.
- Copiato `polline_counter.py` aggiornato in `windows/`.

---

## 2025-09-03

### Riscrittura architettura rilevamento marker GUI

**Problema:** il popup di scelta cartella continuava a non apparire su
Windows. Il buffer anti-spezzamento nei poll function non era sufficiente:
il marker `__GUI_ASKDIR__` veniva comunque mostrato come testo nel
terminale integrato.

**Correzione** (`polline_counter_gui.py`):
- Riscritta `_handle_gui_markers()` con buffer di accumulo **interno
  persistente**: il testo viene accodato ad ogni poll e il buffer viene
  scansionato per marker completi. Il testo sicuro (prima del marker o
  senza marker parziali alla fine) viene ritornato per la visualizzazione.
- Rimossa tutta la logica di buffering da `_poll_output_win32()` e
  `_poll_output_unix()`: ora passano il testo crudo a `_handle_gui_markers`.
- Aggiunto parametro `flush` per svuotare il buffer alla chiusura del
  processo, e metodo `_flush_marker_buf()` come safety net.
- I dialoghi usano `parent=self.root`, `self.root.lift()` e
  `focus_force()` per apparire in primo piano.

### Applicata formattazione ai template Excel

**Problema:** i file `Polline_Template_Settimanale.xlsx` in tutte e tre
le cartelle (root, linux/, windows/) non avevano formattazione visiva:
nessun colore di sfondo, nessun bordo, nessun grassetto.

**Correzione:**
- Eseguito `applica_formattazione.py` che applica: sfondo verde sulle
  righe di specie rilevanti, bordi thin su tutte le celle dati,
  grassetto su intestazioni e specie principali, allineamento centrato.
- Formattazione applicata a tutti e tre i template (pollencounter/,
  linux/, windows/).

### Fix buffer marker spezzati (popup salvataggio non appariva)

**Problema:** nella GUI, il popup di scelta cartella (`askdirectory`) non
appariva. Il marker `__GUI_ASKDIR__` veniva mostrato come testo nel
terminale integrato anziche' essere intercettato.

**Causa:** il buffer anti-spezzamento controllava solo i primi 6 caratteri
del marker (`__GUI_`), ma la spezzatura tra due poll poteva avvenire a
qualsiasi punto dei 14-19 caratteri. Es. se un poll riceveva `__GUI_ASKD`
e il successivo `IR__`, nessuno dei due conteneva il marker completo.

**Correzione** (`polline_counter_gui.py`):
- Riscritto il buffer in `_poll_output_win32()`: ora controlla TUTTE le
  possibili lunghezze di coda (da 1 a 18 caratteri) contro i prefissi
  di entrambi i marker.
- Applicato lo stesso buffer anche a `_poll_output_unix()` (il pty puo'
  spezzare i dati allo stesso modo).
- Aggiunto `parent=self.root`, `self.root.lift()` e `focus_force()` ai
  dialoghi `askdirectory` e `askopenfilename` per assicurare che il
  popup appaia in primo piano.

### Fix nome file raddoppiato da autosave

**Problema:** riprendendo un file `Conta_Pollinica_~autosave_02-02-2026.xlsx`
e scegliendo "Salva su file nuovo", il nome suggerito diventava
`Conta_Pollinica_Conta_Pollinica_~autosave_02-02-2026.xlsx` (prefisso
raddoppiato).

**Causa:** `prima_data` veniva impostato a `file_ripreso.stem`, che per
un file gia' rinominato conteneva il prefisso `Conta_Pollinica_`. Poi
`chiedi_nome_file()` aggiungeva un secondo `Conta_Pollinica_`.

**Correzione** (`polline_counter.py`, `chiedi_nome_file()`):
- Aggiunto `re.sub()` che rimuove i prefissi noti (`Conta_Pollinica_`,
  `~autosave_`, `incompleto_`) da `data_str` prima di comporre il nome.

### Fix compatibilita' Windows (UnicodeEncodeError cp1252)

**Problema:** l'eseguibile Windows andava in crash con
`UnicodeEncodeError: 'charmap' codec can't encode character '\u2713'`
quando l'utente tentava di salvare il file alla chiusura.

**Causa:** il carattere Unicode `✓` (U+2713) non esiste nella codepage
cp1252 usata di default dalla console Windows.

**Correzione** (`polline_counter.py`, righe 417, 452, 461):
- Sostituito `✓` con `[OK]` (puro ASCII) in 3 messaggi di conferma
  dentro `menu_uscita_salvataggio()`.

### Fix finestra di salvataggio che non si apre su Windows

**Problema:** alla chiusura della GUI su Windows, la finestra nativa di
scelta cartella (`askdirectory`) non appariva. L'utente non poteva
scegliere dove salvare il file.

**Causa (1 — principale):** i `print()` dei marker `__GUI_ASKDIR__` e
`__GUI_ASKOPENFILE__` non facevano `flush`. Su Windows con pipe
bufferizzate il marker restava nel buffer di stdout e la GUI non lo
riceveva mai prima che `input()` bloccasse il processo.

**Causa (2 — secondaria):** su Windows il thread lettore legge 1 byte
alla volta e il poll ogni 50 ms assembla i byte disponibili. Il marker
(14+ caratteri) poteva arrivare spezzato su due poll consecutivi, non
venendo riconosciuto da `_handle_gui_markers()`.

**Correzione:**
- `polline_counter.py`: aggiunto `flush=True` ai `print` dei marker
  (righe 497 e 532).
- `polline_counter_gui.py`: aggiunto buffer di accumulo `_marker_buf`
  in `_poll_output_win32()` che trattiene i frammenti di marker
  incompleti e li ricompone al poll successivo.

### Cartella windows/ resa autocontenuta

**Problema:** la cartella `windows/` non conteneva i file `.py`, e i
file `.bat` puntavano alla cartella padre con `%~dp0..`.

**Correzione:**
- Copiati `polline_counter.py` e `polline_counter_gui.py` aggiornati
  dentro `windows/`.
- `build_exe.bat`: cambiato `cd /d "%~dp0.."` in `cd /d "%~dp0"`.
- `AVVIA_CONTA_POLLINICA.bat`: cambiato `"%~dp0..\polline_counter_gui.py"`
  in `"%~dp0polline_counter_gui.py"`.
- La cartella `windows/` ora contiene tutto il necessario per eseguire
  e compilare il programma autonomamente.
