# Palace Webapp

Webapp gestionale in sviluppo per trasporre il file Excel Palace senza modificarne la logica contabile.

## Stato attuale

Checkpoint funzionante validato con smoke test backend/frontend.

La navigazione principale usa i moduli convertiti da `Novità/`. Il Conta Cassa generale conserva la propria schermata e riceve i saldi dei nuovi moduli:

- Conta Cassa
- VLT
- Refill
- Esattore
- Bar/POS/Sigarette
- Distributore sigarette
- Sport/VR/Ippica
- Fastbet
- Gratta & Vinci
- Spese/Fiches
- Report
- Admin/utenti
- Settings/Master Log

Il Conta Cassa resta `INCOMPLETE` quando manca una sorgente necessaria. Le celle automatiche sono lette dai nuovi moduli; i parametri amministrativi mantengono le impostazioni già configurate.

## Avvio con doppio clic

Dalla cartella del progetto:

- **macOS:** doppio clic su `Avvia Palace.command`.
- **Windows:** doppio clic su `Avvia Palace Windows.cmd`.

Sono richiesti Python 3.10 o successivo e Node.js. Su Windows, installa Python anche con il comando `py` disponibile. Gli avviatori:

1. entra nella cartella del progetto;
2. crea/usa `.venv` su macOS o `.venv-win` su Windows;
3. installa le dipendenze versionate da `requirements.txt` e `constraints.txt` al primo avvio o quando uno dei file cambia;
4. avvia il backend API su `http://127.0.0.1:8000`;
5. avvia il frontend grafico su `http://127.0.0.1:5173`;
6. apre automaticamente la webapp nel browser.

Durante l'avvio viene effettuato un backup online del database, poi ripetuto ogni ora mentre Palace resta aperto. Le copie sono conservate in `~/.palace/backups` (o nella cartella `PALACE_BACKUP_DIR`, se impostata); vengono mantenute le 30 più recenti. Ogni copia passa il controllo d'integrità SQLite e una prova di ripristino in una cartella temporanea. La cartella di backup va a sua volta inclusa nel normale backup del computer.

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

Dopo cinque password errate per lo stesso account e client, l'accesso resta bloccato per cinque minuti. Cambiare password o disattivare un utente revoca le sue sessioni attive.

Il database SQLite, gli utenti e le impostazioni sono locali e non vengono pubblicati su GitHub. Una nuova copia del repository crea un database nuovo; per usare lo storico di questa installazione bisogna trasferire separatamente `backend/palace.sqlite3` a webapp chiusa.

## Verifiche eseguite

Sono stati verificati:

- sintassi frontend: `node --check frontend/app.js`;
- sintassi backend: `python3 -m py_compile backend/*.py`;
- launcher macOS: `zsh -n Avvia Palace.command`;
- script dev: `bash -n scripts/dev.sh`;
- test API e motori Conta Cassa, VLT, Sport, Fastbet, Bar/POS, Esattore e Refill su database temporaneo isolato;
- smoke test locale con backend `8000` e frontend `5173`;
- presenza dei form principali nella pagina HTML.

Il comando unico di verifica (Python e Node.js) è:

```bash
.venv/bin/python scripts/verify.py
```

Su Windows usa `.venv-win\Scripts\python.exe scripts\verify.py`. Prima installa gli strumenti di test con `.venv/bin/python -m pip install -r requirements-dev.txt` (su Windows usa il Python di `.venv-win`). La CI esegue lo stesso comando in un checkout pulito. I test che verificano i valori del workbook Palace originale vengono saltati esplicitamente quando il file privato non è presente; una fixture Excel sintetica versionata verifica comunque il percorso d'importazione.

## Backup e ripristino

Il launcher esegue `scripts/backup_sqlite.py --watch` sul database indicato da `PALACE_DB_PATH` o, per default, su `backend/palace.sqlite3`. Per creare una copia immediata:

```bash
.venv/bin/python scripts/backup_sqlite.py
```

Per provare il ripristino di una copia senza toccare il database operativo:

```bash
.venv/bin/python scripts/backup_sqlite.py --restore-check /percorso/backup.sqlite3
```

Per ripristinare realmente, chiudi Palace, esegui il controllo sopra, sposta il database operativo in una cartella di sicurezza e copia il backup verificato in `backend/palace.sqlite3` (o nel percorso `PALACE_DB_PATH`). Riavvia Palace e verifica login e registri. Conserva la vecchia copia finché il controllo non è concluso.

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

## Moduli Novità nella webapp locale

I moduli di [`Novità/`](Novità/README.md) sostituiscono le precedenti sezioni operative nella navigazione principale. Funzionano localmente tramite `backend/tbops_runtime.cjs` e salvano i dati nella tabella `tbops_state` del database SQLite Palace. Il Conta Cassa generale legge i loro saldi; non è presente una seconda pagina Conta Cassa.

La pagina **Registri / Master Log** legge le righe correnti dei nuovi moduli da `GET /tbops/operations` (filtri per reparto e giornata, pagine da 50) e gli eventi append-only da `GET /audit-log`. I salvataggi dei nuovi moduli espongono reparto e giornata anche per gli eventi già presenti; un operatore vede nel log solo i propri eventi. Il registro operazioni è una vista in sola lettura dello stato corrente, mentre il Master Log conserva la cronologia delle modifiche.

Ogni nuovo salvataggio dei moduli Novità conserva anche lo stato prima e dopo in una revisione immutabile. Admin e Manager possono esaminare le righe modificate con `GET /tbops/revisions/{version}`; le revisioni precedenti a questa funzione non sono ricostruite retroattivamente. La Conta Cassa principale usa le sorgenti Novità con cutoff alla giornata richiesta. La vecchia pagina Conta Cassa interna ai moduli Novità non è più accessibile perché calcolava totali globali; i suoi eventuali record restano consultabili nel registro.

Il pulsante **Importa storico Novità** nell'area Admin carica lo storico incluso nei file `ImportaDati*.gs` soltanto quando i nuovi moduli sono vuoti. L'importazione è riservata ad Admin e Manager. I record precedenti e le impostazioni restano nel database, senza essere cancellati né sovrascritti. I record dei vecchi moduli non sono uniti automaticamente ai nuovi: le strutture e le regole contabili differiscono. I vecchi endpoint restano disponibili per consultare lo storico, ma non alimentano più il Conta Cassa in uso.

Serve Node.js nel `PATH` per eseguire i moduli TB OPS locali. Il progetto Apps Script originale resta in `Novità/` come sorgente e come eventuale versione Google Fogli.
