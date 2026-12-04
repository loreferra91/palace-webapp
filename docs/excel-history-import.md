# Migrazione controllata dello storico Excel

Fonte: `Contabilità Palace 2026.xlsx`.

## Fase 1 — anteprima non distruttiva

L'endpoint `GET /admin/excel-import/preview`, disponibile ad Admin e Manager, apre il workbook in sola lettura e restituisce:

- nome, dimensione e SHA-256 del file;
- fogli e colonne data riconosciuti;
- prima e ultima data disponibile;
- righe datate, righe con attività e celle letterali valorizzate;
- date duplicate, date fuori ordine o fogli mancanti.

La risposta dichiara sempre `mode = DRY_RUN` e `database_writes = 0`. Questa fase non crea giornate operative, non converte record legacy e non modifica il workbook.

## Baseline rilevata

Sul file con SHA-256 `9bb9e978a6286eb9243cca296fb108fa43cabd108089f4ba735a0f18ea28be30` sono stati riconosciuti 8 fogli, 2.992 righe datate e 1.410 righe con attività. Il periodo rilevato va dal 23 dicembre 2025 al 31 dicembre 2026 e nessun foglio atteso risulta mancante. Il conteggio Spese/Fiches comprende anche le entrate letterali della colonna `D`.

## Criterio per la fase 2

La scrittura nel database resterà disabilitata finché ogni modulo non avrà:

1. una mappa esplicita cella → input canonico;
2. un confronto tra risultato backend e celle Excel al centesimo;
3. gestione di righe duplicate, vuote e parziali;
4. importazione idempotente con provenienza, checksum e audit;
5. anteprima delle sostituzioni dei record prototipali prima di qualsiasi applicazione.

## Fase 2 — Spese/Fiches

La prima mappatura applicabile riguarda `SPESE $ FICHES` e usa il contratto di import storico `spese-fiches-excel-import-2026-v1`. Questo identificatore è distinto da `expenses-fiches-excel-2026-v1`, che identifica invece il contratto di calcolo operativo del modulo: i due contratti hanno finalità diverse e vengono versionati indipendentemente.

- 19 uscite vengono ricostruite dalle coppie descrizione/importo `F:G`, `I:J`, `L:M`, `O:P`, `R:S`, `U:V` e `X:Y`;
- 5 entrate provengono dalle celle letterali della colonna `D`;
- `B2` e `C2` generano i due movimenti di baseline fiches;
- gli importi scritti come formule nelle celle verdi vengono importati dal valore calcolato conservando le coordinate sorgente;
- `C384`, `D384`, `M21` e `M22` devono coincidere al centesimo prima che il pulsante di applicazione sia abilitato.

L'applicazione è riservata all'Admin e richiede lo stesso SHA-256 mostrato nell'anteprima. La tabella `excel_import_records` rende l'operazione idempotente per coordinata sorgente e blocca qualsiasi valore diverso già associato alla stessa coordinata. Record contabili, registro di importazione, giornate storiche e Master Log sono scritti in una sola transazione: un errore intermedio produce il rollback completo.

Baseline verificata: 26 record, `C384 = 1.787,57`, `D384 = 1.771,12`, `M21 = 0,00` e `M22 = 16,45`. Il collaudo automatico usa esclusivamente database temporanei; l'eventuale applicazione sul database operativo avviene soltanto tramite conferma esplicita dell'Admin e resta verificabile nel registro `excel_import_records` e nel Master Log.

## Gestione dei record legacy estranei alla fonte

I record prototipali privi di `expenses_formula_version` continuano a produrre uno stato `INCOMPLETE` finché restano attivi. L'Admin può applicare una disposizione `QUARANTINE` motivata: il record originale non viene aggiornato né cancellato, ma viene escluso da riepiloghi, collegamenti Conta Cassa, viste ordinarie e CSV. `RESTORE` lo rende nuovamente attivo soltanto se l'hash del record coincide con quello acquisito al momento della quarantena.

Le disposizioni sono append-only, ordinate per ID, protette da trigger contro modifica e cancellazione, e salvate nella stessa transazione dell'evento di Master Log. Il client deve inviare lo stato atteso; uno stato concorrente o obsoleto produce `409` senza nuove disposizioni.
