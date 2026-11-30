# ENMA Market Monitor - Project Handoff

## Scopo

Questo progetto genera un report giornaliero HTML self-contained per Plenitude/ENMA dalla sorgente dati Excel e dai commenti editoriali.

Il generatore principale e questa documentazione sono stati preparati per il caso in cui **solo `market_report.py` venga spostato** nella nuova cartella:

- Nuova cartella: `C:\DevOps\ENMA_Market_Monitor`
- Cartella dati originale: `C:\Users\EID1040873\Eni\ENMA Global Portfolio-Market Analysis - Documenti\Market Analysis\Report ENMA Market Monitor`

Non spostare o rinominare gli input nella cartella originale.

## Posizione attuale degli input

La project root attuale contiene:

- `BBG_Connector_for_ENMA_Market_Monitor.xlsb` - workbook principale Bloomberg
- `Comments.xlsx` - commenti editoriali
- `images/logo_plenitude_RGB_Oriz_Color.svg` - logo inline
- `images/europe_map_boundaries.json` - confini geografici Europa
- `fonts/` - font Montserrat obbligatori: 400, 500/600, 700, 800
- `daily_reports/` - cartella output

Non sono piu necessari file di esempio in `junk/`. Il generatore non deve leggerli.

## Primo avvio dopo lo spostamento del .py

Copiare `market_report.py` in:

```text
C:\DevOps\ENMA_Market_Monitor\market_report.py
```

Dalla nuova cartella:

```powershell
python .\market_report.py --root "C:\Users\EID1040873\Eni\ENMA Global Portfolio-Market Analysis - Documenti\Market Analysis\Report ENMA Market Monitor" --date YYYY-MM-DD
```

Oppure dall'installazione originale:

```powershell
python "C:\DevOps\ENMA_Market_Monitor\market_report.py" --root "C:\Users\EID1040873\Eni\ENMA Global Portfolio-Market Analysis - Documenti\Market Analysis\Report ENMA Market Monitor" --date YYYY-MM-DD
```

Esempio reale:

```powershell
python "C:\DevOps\ENMA_Market_Monitor\market_report.py" --root "C:\Users\EID1040873\Eni\ENMA Global Portfolio-Market Analysis - Documenti\Market Analysis\Report ENMA Market Monitor" --date 2026-11-27
```

## Configurazione persistente della project root

Quando il generatore usa un `--root` esplicito, scrive nella cartella accanto al `.py` un file:

```text
.enma-project-root
```

Il file contiene il percorso assoluto della project root. Dopo la prima configurazione, il generatore puo essere avviato senza `--root`, purché il file di configurazione venga copiato/spostato insieme al `.py`.

Ordine di risoluzione della root:

1. Argomento `--root`
2. Variabile ambiente `ENMA_REPORT_ROOT`
3. File `.enma-project-root` accanto al `.py`
4. Directory corrente e relative parent
5. Ricerca nelle cartelle profilo per una cartella chiamata `Report ENMA Market Monitor`

Se esistono piu project root valide, il generatore chiede di usare `--root`.

La variabile ambiente alternative e:

```powershell
$env:ENMA_REPORT_ROOT="C:\Users\EID1040873\Eni\ENMA Global Portfolio-Market Analysis - Documenti\Market Analysis\Report ENMA Market Monitor"
python "C:\DevOps\ENMA_Market_Monitor\market_report.py"
```

## Dipendenze Python

Environment testato: Python 3.13 Anaconda.

Pacchetti Python usati:

- `openpyxl`
- `pyxlsb`

Il report richiede tali dipendenze, anche se il workbook principale e `.xlsb`.

## Nome degli output

Il report viene scritto nella directory:

```text
<project root>/daily_reports/
```

con nome:

```text
YYYYMMDD_ENMA_Market_Monitor.html
```

Output e HTML totalmente autonomo: CSS, SVG, logo e font sono incorporati nel file.

## File HTML rigenerato

Comando per il 27 novembre 2026:

```powershell
python "C:\DevOps\ENMA_Market_Monitor\market_report.py" --root "C:\Users\EID1040873\Eni\ENMA Global Portfolio-Market Analysis - Documenti\Market Analysis\Report ENMA Market Monitor" --date 2026-11-27
```

## Fogli Excel obbligatori

Il generatore richiede i seguenti fogli principali:

- `EURUSD`
- `Brent`
- `JKM_M2`
- `EUA`
- `PSV_M1`
- `PSV_Y1`
- `TTF_M1`
- `TTF_Y1`
- `IT_Q1`
- `IT_Q2`
- `IT_Y1`
- `PowerSpot_tab`
- `PowerSpot_hist`
- `PowerFWD_tab`
- `GasFWD_tab`
- `Weather`
- `Ec_Calendar_Filtered`
- `GIE_storage`

## Struttura storica degli indicatori

I KPI storici leggono i fogli con struttura:

- riga 1: titolo prodotto in B1
- riga 2: `Date`, `OPEN`, `HIGH`, `LOW`, `CLOSE`
- righe successive: storico giornaliero

Mappatura Power attuale:

- `PUN Day-Ahead`: da `PowerSpot_hist`, nome `PUN`
- `Italy baseload Q+1`: `IT_Q1`
- `Italy baseload Q+2`: `IT_Q2`
- `Italy baseload Y+1`: `IT_Y1`

Non usare piu `IT_M1` per gli indicatori Power.

## Calendario economico

In versione desktop:

- Il calendario e espanso di default.

In versione mobile:

- Il calendario e chiuso di default.
- Gli eventi sono schede compatte.
- Paese e bandiera sono in alto a destra.
- Nome evento, Fonte, Data e Ora sono distribuiti nelle righe superiori.
- Periodo, Precedente, Previsto e Dato effettivo sono sulla riga economica.
- Il contenitore interno usa scroll chaining verso la pagina al fondo.
- Il testo dell'intestazione alterna:
  - `clicca per espandere`
  - `clicca per comprimere`

Non riaggiungere conteggio eventi o intervallo date accanto all'intestazione, salvo esplicita richiesta.

## KPI e indicatori di mercato mobile

Le sottosezioni attuali sono:

1. `Petrolio, GNL, Emissioni e Cambio`
2. `GAS EUROPEO`
3. `Power`

Su mobile ogni sottosezione e una riga orizzontale scorrevole. Ogni `.kpi-grid` mostra l'invito:

```text
Scorri ->
```

Su desktop conserva una griglia normale a colonne.

## Curve forward

La sezione contiene controlli per mercato e tabella/grafico SVG per Gas e Power.

La didascalia tabella usa il formato:

```text
Gas (€/MWh): ultime quotazioni forward disponibili
Δ rispetto al D-1
* Quotazione precedente alla data del report.
```

Stessa didascalia su desktop e mobile.

Fallback dati forward implementato:

- Se tutte le quotazioni recenti di una sheet risultano zero ma esistono valori Previous, il generatore usa il valore precedente disponibile e conserva la sua data.
- Se la sheet contiene quotazioni mixate, non applica il fallback globale.

Questo fallback evita che valori 0 del workbook mostrino variazioni -100% errate.

## Prezzi Power Day-Ahead

Il foglio `PowerSpot_tab` alimenta la mappa geografica Europa.

Foglio storico correlato:

- `PowerSpot_hist`

Fallback anomalia bulk:

- Se tutti i valori Day-Ahead sono zero, usa l'ultima osservazione storica non zero per ciascun Paese.

La sezione mostra solo i dati validi disponibili; non inserisce valori sintetici.

## Stoccaggi gas europei

Nuova sezione posizionata subito prima di `Temperature · Italia`.

Il lettore legge `GIE_storage` dalla riga 4.

Intestazioni attese:

- `Ticker`
- `Area`
- `Riempimento (%)`
- `Data dato`
- `Delta 1a (p.p.)`
- `Media 5a (%)`
- `Delta 5a (p.p.)`
- `1 anno fa (%)`
- `2 anni fa (%)`
- `3 anni fa (%)`
- `4 anni fa (%)`
- `5 anni fa (%)`
- `Riempimento (TWh)`
- `Capacita totale (TWh)`

Aree attualmente incluse, nell'ordine:

1. Europa
2. Germania
3. Italia
4. Paesi Bassi
5. Francia
6. Austria

Visualizzazione desktop:

- Tre donut per riga
- Griglia centrata con larghezza massima circa 720px
- Donut desktop: 210px
- Fonte: `GIE`
- I TWh sono mostrati senza decimali

Visualizzazione mobile:

- Tutte le sei card sulla stessa riga orizzontale
- Scroll snap orizzontale
- Donut: 210px
- Stessa fonte e arrotondamento dei TWh

Il lettore filtra i ticker reali con prefisso `CGIE...FU` e ignora righe ausiliarie sotto la tabella.

## Grafico temperature Italia

Il grafico ha due varianti SVG:

- Desktop: viewBox `960 x 320`
- Mobile: viewBox `960 x 480`

La variante mobile viene mostrata solo sotto 760px CSS; la desktop resta invariata sopra tale breakpoint.

Il grafico deve conservare:

- Osservato
- Previsione ECMWF
- Range ensemble
- Normale decennale
- Etichetta `OGGI`
- Date sull'asse orizzontale
- Unita `°C`

## Leggibilita mobile

Regole generali gia applicate:

- Nessun testo operativo dovrebbe stare sotto 11px effettivi.
- Titoli sezione: circa 20px desktop, 13-20px mobile secondo gerarchia.
- Testo normale: almeno 14-15px dove possibile.
- Tabelle dense: 11-12px dove il layout permette.
- Assi SVG e legende sono compensati nella scala mobile.
- Nessun overflow orizzontale della pagina: lo scorrimento va confinato nei singoli contenitori previsti.

Da preservare:

- `.kpi-grid` scorrevole per KPI
- `.storage-grid` scorrevole per stoccaggi
- `.economic-calendar-scroll` con scroll chaining verso la pagina
- Tabelle forward con larghezza Mercato ridotta
- Header responsive e contatti

## Titoli e naming

Titolo HTML visibile e browser:

- Titolo interno: `Market Monitor`
- Titolo browser: `Plenitude Market Monitor · data`

Filename generato:

```text
YYYYMMDD_ENMA_Market_Monitor.html
```

## Comando CLI

Opzioni disponibili:

```text
--root PERCORSO
--date YYYY-MM-DD
--ma-window NUMERO
--bollinger-std NUMERO_POSITIVO
```

Esempio completo:

```powershell
python "C:\DevOps\ENMA_Market_Monitor\market_report.py" --root "C:\Users\EID1040873\Eni\ENMA Global Portfolio-Market Analysis - Documenti\Market Analysis\Report ENMA Market Monitor" --date 2026-11-27 --ma-window 20 --bollinger-std 2
```

## Dipendenze da asset

Il generatore legge:

- logo SVG da `images/logo_plenitude_RGB_Oriz_Color.svg`
- mappa Europa da `images/europe_map_boundaries.json`
- font dalla cartella `fonts/` o da `ENMA_MONTSERRAT_DIR`
- workbook dati da `BBG_Connector_for_ENMA_Market_Monitor.xlsb`
- commenti da `Comments.xlsx`

Non importa HTML di esempio, file in `junk/` o workbook alternativi conservati nella cartella.

## Codifica e HTML

Il generatore:

- Produces UTF-8 text and HTML
- Incorpora CSS e SVG
- Incorpora font Montserrat come data URI
- Usa HTML escaped per testi provenienti dal workbook
- Scrive prima un file `.tmp` e poi sostituisce il risultato finale

Non alterare il codice di escape degli input: i dati esterni devono restare sicuri nel report.

## Script di invio email presenti nella nuova cartella

Sono gia presenti:

- `SEND_EMAIL_ENMA_MARKET_MONITOR.bat` - rileva automaticamente un Python compatibile e avvia lo script mail
- `mail_creator_ENMA_market_report.py` - prepara una prova Outlook e poi, dopo conferma, invia la mail definitiva con allegato

Flusso dello script email:

1. Cerca il report odierno nella project root originale, nella cartella `daily_reports/`.
2. Cerca il logo mail in `Report Flash Dati Mercato/images/plenitude_logo.png`.
3. Invia una mail di prova.
4. Dopo conferma interattiva, invia la mail definitiva.
5. Usa Outlook COM su Windows e richiede `pywin32`/`pywintypes`.

Dipendenze rilevate:

- modulo Python `win32com.client`
- modulo Python `pywintypes`
- Outlook desktop installato e accessibile
- logo PNG all'indirizzo configurato nello script

Importante: `mail_creator_ENMA_market_report.py` contiene ancora il vecchio nome `*_Plenitude_Market_Report.html` nella ricerca del report. Deve essere aggiornato al nome attuale:

```text
YYYYMMDD_ENMA_Market_Monitor.html
```

Prima di usare lo script email deve essere verificato anche il percorso del logo. Il script può essere reso indipendente dalla root leggendo un `--root` esplicito o `.enma-project-root`.

## Stato attuale noto

- I report gia prodotti sono stati rinominati con il formato `ENMA_Market_Monitor`.
- Il generatore contiene configurazione portabile della project root tramite `--root`, variabile ambiente e `.enma-project-root`.
- Il generatore e stato testato copiandolo in directory esterne temporanee e eseguendolo con root esplicita.
- Il workbook `.xlsb` può essere bloccato da Excel aperto: in quel caso la generazione restituisce PermissionError. Verificare che il file sia chiuso prima di rigenerare.

## Istruzioni per una nuova chat

Nella nuova cartella, al primo avvio di Copilot, dire:

```text
Leggi PROJECT_CONTEXT.md. Il file market_report.py e stato spostato qui, mentre tutti gli input restano nella cartella originale indicata nel documento. Mantieni le modifiche applicate al layout mobile/desktop e usa sempre il generatore con --root finché non viene creato .enma-project-root.
```

Prima di modifiche future:

1. Leggere questo documento.
2. Identificare il foglio o la funzione responsabile.
3. Fare modifiche in un singolo blocco quando possibile.
4. Rigenerare il report con `--root` esplicito.
5. Verificare desktop e mobile con Playwright o browser equivalente.
6. Controllare che il nome del file resti `YYYYMMDD_ENMA_Market_Monitor.html`.
