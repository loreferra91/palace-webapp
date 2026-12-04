# Palace Webapp

Webapp gestionale in sviluppo per trasporre il file Excel Palace senza modificarne la logica contabile.

## Stato attuale

Checkpoint funzionante validato con smoke test backend/frontend.

Moduli disponibili nella UI e collegati alle API. Conta Cassa, VLT, Sport/VR/Ippica, Fastbet, Bar/POS/Sigarette, Esattore, Refill e Spese/Fiches hanno contratti contabili versionati; i report avanzati restano parziali dove manca una sorgente automatica convalidata:

- Dashboard
- Inserimento giornaliero
- Conta Cassa
- VLT
- Sport/VR/Ippica
- Fastbet
- Bar/POS/Sigarette
- Esattore
- Refill
- Spese/Fiches
- Report CSV
- Admin/utenti
- Settings/Master Log

La dashboard resta intenzionalmente `INCOMPLETE` quando manca una sorgente automatica approvata. Questo stato non equivale a una differenza pari a zero. VLT alimenta automaticamente `AJ12`; Bar/POS/Sigarette alimenta `M14` e `M15`; Fastbet alimenta `M16`; Refill alimenta `M23`; Sport/VR/Ippica pubblica il bilancio rilevato verso Esattore; Esattore usa le sorgenti convalidate per pubblicare `M13` e `M17` quando i rispettivi periodi sono completi.

## Avvio rapido per Lorenzo

Doppio click su:

```text
Avvia Palace.command
```

Il launcher:

1. entra nella cartella del progetto;
2. crea/usa `.venv`;
3. installa le dipendenze da `requirements.txt`;
4. avvia il backend API su `http://127.0.0.1:8000`;
5. avvia il frontend grafico su `http://127.0.0.1:5173`;
6. apre automaticamente la webapp nel browser.

La webapp grafica è:

```text
http://127.0.0.1:5173
```

Il backend/API è:

```text
http://127.0.0.1:8000
```

Se apri `http://127.0.0.1:8000`, è normale vedere una risposta API e non la grafica.

## Primo accesso

Al primo avvio il launcher chiede la password iniziale dell'amministratore. Non esistono credenziali demo integrate nel frontend.

## Verifiche eseguite

Sono stati verificati:

- sintassi frontend: `node --check frontend/app.js`;
- sintassi backend: `python3 -m py_compile backend/*.py`;
- launcher macOS: `zsh -n Avvia Palace.command`;
- script dev: `bash -n scripts/dev.sh`;
- test API e motori Conta Cassa, VLT, Sport, Fastbet, Bar/POS, Esattore e Refill su database temporaneo isolato;
- smoke test locale con backend `8000` e frontend `5173`;
- presenza dei form principali nella pagina HTML.

I comandi di verifica equivalenti sono:

```bash
python3 -m unittest discover -s tests -v
python3 -m pytest -q
```

Per installare anche gli strumenti di test: `python3 -m pip install -r requirements-dev.txt`.

## Struttura

```text
palace-webapp/
  backend/      API FastAPI, database SQLite locale, autenticazione, audit log
  frontend/     Interfaccia navigabile HTML/CSS/JS
  docs/         Mapping Excel -> webapp
  scripts/      Script locali di avvio/verifica
```

## Principi

- Ogni utente accede con login personale.
- Le formule Excel diventano calcoli applicativi, non campi liberi.
- Il Master Log registra le operazioni principali.
- Prima si crea un prototipo locale solido; poi si può collegare import Excel e database server.

## Note importanti

- Il modulo `Bar/POS/Sigarette` non contiene magazzino: gestisce incassi giornalieri secondo la logica del foglio Excel.
- Il mapping operativo è in `docs/excel-mapping.md`.
- Il contratto verificato della Conta Cassa è in `docs/conta-cassa-contract.md`.
- La provenienza puntuale delle celle automatiche è in `docs/conta-cassa-source-map.md`.
- I dati del prototipo vengono salvati nel database SQLite locale `backend/palace.sqlite3`, salvo override con `PALACE_DB_PATH` durante i test.
- L'area Admin include l'anteprima generale read-only dello storico Excel e la prima importazione applicabile per Spese/Fiches. Quest'ultima richiede quattro riconciliazioni al centesimo, checksum invariato e conferma Admin; è idempotente, atomica e completamente auditata.
- I record Spese/Fiches legacy possono essere messi in quarantena dall'Admin senza cancellare o modificare l'originale. Il registro delle disposizioni è append-only, richiede motivazione e conferma, supporta il ripristino e applica l'esclusione in modo uniforme a totali, UI e CSV.
- L'area Admin legge in sola lettura i nove valori amministrativi e i sette saldi automatici necessari alla Conta Cassa direttamente dal workbook, mostrando checksum e coordinate. `Importa sorgenti mancanti` inizializza soltanto i parametri non ancora configurati e registra i saldi automatici in un ledger immutabile e idempotente; ogni scrittura entra nel Master Log. Gli snapshot server dei moduli hanno sempre precedenza sulla baseline Excel. `M26`, vuota nel file ma sommata da `J22`, viene registrata esplicitamente come `0,00` con provenienza `BLANK_FORMULA_ZERO`, preservando la semantica numerica di Excel senza nascondere l'origine del valore. Il salvataggio manuale dei parametri resta atomico, protetto dal checksum e non aggirabile tramite l'endpoint generico.
- Dashboard, Report ed esportazione CSV canonica usano il riepilogo backend versionato `palace-operational-report-v1` (`GET /reports/summary` e `GET /reports/summary/csv`). I calcoli monetari sono eseguiti con `Decimal`: i moduli operativi sono trattati come snapshot (ultima versione per giornata), Spese/Fiches come registro di movimenti, i record senza data restano esclusi e soltanto lo stato esplicito `BALANCED` convalida una quadratura a zero. Ogni valore dichiara indicatore, formula e perimetro; il grafico trasversale mostra il numero di registrazioni, non un falso totale monetario comparabile. Questo riepilogo operativo è distinto dalla futura replica statistica completa dei fogli Excel `REPORT`/`APPOGGIO`.
- La prima sezione della replica statistica Excel è disponibile nel Report: `REPORT!B6:E13` espone NOVO, SPIELO, INSPIRED, WMG e ARES/NEXT con Bill In, Ticket, Bet, totali e totale netto. Il backend riproduce la selezione giornaliera di `APPOGGIO!B2` dal solo ultimo snapshot VLT versionato (`GET /reports/excel/vlt`).
- La seconda sezione replica `REPORT!B16:E20`: Sport, Ippica e Virtual espongono giocato, pagato e netto dal solo ultimo snapshot Sport/VR/Ippica versionato (`GET /reports/excel/sport`). Il contratto dichiara l'errore helper `REPORT!AH291 = #REF!` presente nel workbook e usa le sorgenti economiche verificate `I/K`, `U/W` e `O/Q` senza sostituire dati mancanti con zero.
- Nel flusso operativo Sport, `F=D-E precedente+E` è il giornaliero contabile inviato a `ESATTORE!J`; le colonne prodotto `I:W` e `AA` sono informative. Il form accetta soltanto oggi o ieri e non salta una giornata mancante per recuperare `E`.
- La terza sezione replica `REPORT!B23:D25`: Risto-Bar e Tabacchi espongono il venduto dalle colonne `C` e `Q` dell'ultimo snapshot Bar/POS/Sigarette versionato; il totale è la loro somma (`GET /reports/excel/bar-tabacchi`). In assenza di uno snapshot valido, il Report mostra `n.d.`.
- La quarta sezione replica gli andamenti `REPORT!G2:L25`: Bill In e Netwin VLT, Bet e Netwin Sport/VR/Ippica, ciascuno su tre mesi e tre settimane. `GET /reports/excel/trends` legge valori memorizzati e formule originali dall'ultimo archivio Excel immutabile; la UI mostra data della fotografia e checksum, mantenendo questi dati storici separati dall'operatività live.
- La dashboard espone una checklist dei prerequisiti della quadratura con valore, provenienza e causa puntuale dei dati mancanti, distinguendo `INCOMPLETE` da una reale quadratura diversa da zero.

## TB OPS nella webapp locale

La webapp apre ora **TB OPS · Nuova Conta Cassa** dopo il login. I moduli di [`Novità/`](Novità/README.md) funzionano localmente tramite `backend/tbops_runtime.cjs` e salvano i dati nella tabella `tbops_state` del database SQLite Palace. Le pagine VLT, Refill, Esattore, Bar/POS, Distributore Sigarette, Sport, Fastbet, Gratta&Vinci, Spese, Conta Cassa e Report comunicano con la stessa base dati e la Conta Cassa legge i loro saldi.

Il pulsante **Importa storico Novità** carica lo storico incluso nei file `ImportaDati*.gs` soltanto quando i nuovi moduli sono vuoti. L'importazione è riservata ad Admin e Manager. Il database precedente, i suoi record e le impostazioni restano disponibili nella **Versione precedente**; non vengono cancellati né sovrascritti. I dati della versione precedente non vengono uniti automaticamente allo storico TB OPS, perché le due strutture hanno campi e regole di revisione diversi.

Serve Node.js nel `PATH` per eseguire i moduli TB OPS locali. Il progetto Apps Script originale resta in `Novità/` come sorgente e come eventuale versione Google Fogli.
