# Palace — mapping Excel operativo

Origine: `Contabilità Palace 2026.xlsx`, letto in sola lettura.

## Regola di conversione

- Celle Excel inseribili/colorate → campi form.
- Formule Excel → campi calcolati da backend/frontend, poi da consolidare nel backend.
- Collegamenti tra fogli → relazioni/report tra moduli.

## BAR - POS - SIGARETTE

Escluso magazzino: il foglio riguarda incassi giornalieri.

Stato attuale: formule operative trasferite nel backend con versione `bar-pos-excel-2026-v1`. Il browser invia soltanto gli input; anteprima, totali, collegamenti a Conta Cassa ed Esattore sono calcolati dal server con `Decimal`. Gli snapshot sono immutabili e una correzione della giornata corrente crea un nuovo record. Dopo la registrazione di una giornata successiva, una riscrittura retroattiva viene bloccata per non rendere incoerenti i cumulativi: l'eventuale rettifica dovrà seguire un flusso contabile esplicito.

### BAR
Campi: `GG`, `VENDUTO`, `OMAGGIO`, `VERSAMENTO`, `POS BAR`.
Payload: `gg`, `bar_venduto`, `bar_omaggio`, `bar_versamento`, `bar_pos`.

### POS
Campi: `POS 2 PRIMA 00:00 (BIANCO)`, `POS 3 PRIMA 00:00 (BIANCO)`, `POS 4 PRIMA 00:00 (NERO)`, `POS 4 DOPO 00:00 (NERO)`, `TOT. PER TURNO`, `TOT. PER ESATTORE`.

Formule rilevate:
- `TOT. PER TURNO`: `(POS2 prima + POS4 dopo stesso giorno) + POS3 prima + POS4 prima`.
- `TOT. PER ESATTORE`: `POS2 prima + POS4 dopo giorno precedente + POS3 prima + POS4 prima`.

Il backend pubblica il valore giornaliero per la futura automazione Esattore e il cumulativo equivalente a `N384`. Se non esiste una giornata operativa precedente, il totale Esattore resta non disponibile; non viene sostituito con zero.

### SIGARETTE
Campi: `GG`, `VENDUTO`, `VERSAMENTO`.
Payload: `sigarette_venduto`, `sigarette_versamento`.

### DISTRIBUTORE SIGARETTE

Campi integrati nello stesso comparto: `VENDUTO`, `SCONTRINI RESTO`, `PRELIEVO`, `POS`.

- `DISTRIBUTORE SIGA!J3 = E4-D4`, cioè prelievi cumulativi meno scontrini resto cumulativi.
- `CONTA CASSA!M14 = Q384-R384+DISTRIBUTORE SIGA!J3`.
- `CONTA CASSA!M15 = C384-E384-F384`.

I valori del workbook verificati (`M14 = 1622,25` e `M15 = 1840,19`) sono coperti da test di regressione. L'importazione delle righe storiche resta separata dal motore: valori letterali/eccezioni del vecchio file devono entrare come snapshot storici, non essere ricalcolati con la formula giornaliera corrente.

## SPESE $ FICHES

Stato attuale: contratto di calcolo operativo strutturato implementato nel backend con versione `expenses-fiches-excel-2026-v1` e nel form web. L'importazione dello storico Excel usa separatamente `spese-fiches-excel-import-2026-v1`, così una modifica alla mappatura storica non cambia implicitamente le formule operative.

- Le spese e le entrate monetarie usano `EXPENSE_ENTRY` con `direction` (`OUTFLOW`/`INFLOW`), `category`, `amount`, `description` e `operator`.
- I movimenti fiches usano `CHIPS_MOVEMENT` con `movement_type` (`BALANCE`/`REIMBURSEMENT`), `amount` e `operator`.
- Il server calcola importi derivati, arrotondamento `ROUND_HALF_UP`, celle Excel (`C/D` giornaliere e `B2/C2`) e audit; il browser non invia `cash_cells` né valori server-managed.
- Le API canoniche sono `/expenses/entries` e `/chips/movements`; i record legacy non vengono convertiti automaticamente e restano sempre consultabili nella vista amministrativa di integrità.
- Un record legacy può essere escluso dai calcoli soltanto tramite la disposizione Admin append-only `QUARANTINE`; `RESTORE` è reversibile e verifica l'integrità dell'originale. Nessuna disposizione riscrive o cancella `expenses_records`.
- La riconciliazione verso `CONTA CASSA` usa `M21 = B2-C2` e `M22 = C384-D384`; le formule vincolanti del foglio non vengono riscritte.

## Stato di copertura dei comparti

Le sezioni già trasferite nel backend e collegate alla riconciliazione di `CONTA CASSA` sono: VLT, Sport/VR/Ippica, Fastbet, Bar/POS/Sigarette, Esattore, Refill e Spese/Fiches. Le formule vincolanti del foglio Excel restano in sola lettura: la webapp pubblica risultati derivati e non riscrive il workbook.

Le sezioni ancora da completare sono solo quelle per cui manca una sorgente automatica o una convalida sufficiente contro il workbook storico; non vanno interpretate come assenza del modulo UI o delle API.

La migrazione dello storico è iniziata con un audit non distruttivo documentato in `docs/excel-history-import.md`. Il file viene identificato tramite SHA-256 e analizzato senza creare record; l'importazione effettiva resta disabilitata fino alla convalida delle mappe riga per riga.

## VLT

Stato attuale: formule principali trasferite nel backend con versione `vlt-excel-2026-v1`.

- `AL = C+J+Q+X+AE`: Bill in / incasso den / banconote / note prima del cut-off.
- `AM = D+K+R+Y+AF`: ticket e pagamenti prima del cut-off.
- `AN = E+L+S+Z+AG`: bet prima del cut-off; per Spielo `BET = INCASSO DEN * 2,3`.
- `AO = F+M+T+AA+AH`: Bill in dopo il cut-off.
- `AP = G+N+U+AB+AI`: ticket e pagamenti dopo il cut-off.
- `AQ = H+O+V+AC+AJ`: bet dopo il cut-off.
- `AR = AL-AM`: totale destinato all'Esattore.
- `AS = AO-AP`: saldo Bill-Ticket dopo il cut-off.
- `AU = AR corrente-AS precedente+AS corrente`: Netwin.
- `AV = AR`: valore giornaliero pubblicato per la futura automazione Esattore.
- `BI = AS` per le righe operative 2026. L'eccezione storica `BI7:BI10 = AO7:AO10` (23-26 dicembre 2025) è conservata esplicitamente.

La Conta Cassa `AJ12` non legge `BI`: segue la formula originale `LOOKUP` sull'ultimo valore `AS`, quindi riceve sempre il saldo Bill-Ticket dopo il cut-off.

Il giorno precedente non è più digitabile nel browser. Il backend seleziona l'ultima giornata operativa precedente e l'ultimo snapshot VLT di quella giornata. Se non esiste, il Netwin resta non disponibile e lo snapshot è marcato `INCOMPLETE`; `AR`, `AS` e il collegamento a Conta Cassa restano comunque calcolabili.

Gli snapshot VLT sono immutabili: una correzione crea un nuovo snapshot e il Master Log conserva il precedente e il successivo.

## CONTA CASSA

Stato attuale: implementato come dashboard principale e collegato all'API `/cash`.

- La disposizione grafica riprende la maschera Excel: Monete, Banconote, Cassetti e Turno.
- Sono modificabili soltanto i campi gialli.
- Totali di riga, totale monete, totale banconote, totale cassaforte, totale da avere e quadratura sono calcolati.
- I valori non gialli dei comparti sono di sola lettura e vengono aggiornati dagli ultimi record disponibili negli altri moduli.
- Click e modifiche ai campi editabili vengono registrati nel Master Log con data/ora, utente, campo, valore precedente e valore successivo.

Nota importante dal workbook: il foglio `CONTA CASSA` non è una semplice tabella giornaliera. È una maschera di **conta fisica + riconciliazione** con VLT, ESATTORE, SPORT/BAR e valori di appoggio.

### Campi attualmente implementati nel prototipo

- `GG`
- monete: `€2`, `€1`, `€0,50`
- banconote: `€200`, `€100`, `€50`, `€20`, `€10`, `€5`
- `totale_atteso`
- `note`

Formule implementate ora:

- `totale_contato` = somma di `taglio * pezzi` per monete e banconote.
- `differenza` = `totale_contato - totale_atteso`.

Payload salvato ora in `/cash`:

- `gg`
- `coins[]` con `taglio`, `pezzi`, `totale`
- `banknotes[]` con `taglio`, `pezzi`, `totale`
- `totale_contato`
- `totale_atteso`
- `differenza`
- `notes`

### Mappa Excel da implementare nella prossima iterazione

Identificazione giornata/turno:

- `operational_day_id`
- `date`
- `shift` / `turno`; nel foglio appare `TURNO` in `O7`
- `operator_id`
- `notes`

Monete sigillate, righe `C10:C17`, quantità in `D`:

- `0.01`
- `0.02`
- `0.05`
- `0.10`
- `0.20`
- `2.00`
- `1.00`
- `0.50`

Monete sfuse, righe `C18:C25`, quantità in `D`:

- `2.00`
- `1.00`
- `0.50`
- `0.20`
- `0.10`
- `0.05`
- `0.02`
- `0.01`

Formula monete:

```text
totale_riga = pezzi * taglio
totale_monete_sigillate = SUM(E10:E17)
totale_monete_sfuse = SUM(E18:E25)
totale_monete = totale_monete_sigillate + totale_monete_sfuse
```

Banconote, righe `G10:G16`, quantità in `I`, totale in `J`:

- `500`
- `200`
- `100`
- `50`
- `20`
- `10`
- `5`

Formula banconote:

```text
J = I * G
totale_banconote = SUM(J10:J16)
```

Cassetti / fondi / contenitori rilevati in `L7:M19`:

- `NOVOCASH`
- `TICKET VLT/POS`
- `VERIF. SIGA.`
- `VLT`
- `SIGARETTE`
- `BAR`
- `FASTBET`
- `SPORT/VR/IPP.`
- `FONDO CASSA`

Alcuni sono input manuali, altri sono valori derivati da altri fogli. Esempio rilevato:

```text
L12 = +'BAR - POS - SIGARETTE'!Q384 - 'BAR - POS - SIGARETTE'!R384
```

Ticket, scassi, differenze, acconti rilevati in `O9:P18`:

- `SCHEDINE DA REF.`
- `TKT PAGATI`
- `SCASS. VLT/SELF`
- `DIFF VLT/`
- `ACCONTO BET1`
- `ACCONTO BET2`
- `ACCONTO BET3`
- `ACCONTO VLT`
- `ACCONTO BAR`

Gli acconti `P14:P18`, il fondo cassa `M19` e le rettifiche `M24:M26` sono celle letterali nel workbook: nella webapp sono parametri persistenti riservati all'Admin, mai default impliciti. Se non configurati restano `n.d.` e bloccano la quadratura. Con decisione del 24 ottobre 2026, `P13`, `P25` e `T16` sono state eliminate dalla formula applicativa perché appoggi interni irrilevanti; non sono sorgenti e non vengono assimilate a zeri contabili.

Formula significativa rilevata:

```text
S11 = J17 + E26 + P9 + P10 + M13 + P12
```

Interpretazione provvisoria:

```text
totale_cf = totale_banconote + totale_monete + schedine/refill + ticket_pagati + VLT + differenza_vlt
```

Va validata perché il foglio usa celle unite e sezioni miste.

### Payload `/cash` consigliato finale

```json
{
  "date": "2026-01-10",
  "shift": "giorno",
  "operator_id": 1,
  "sealed_coins": [{ "denomination": 0.01, "pieces": 0 }],
  "loose_coins": [{ "denomination": 2.00, "pieces": 0 }],
  "banknotes": [{ "denomination": 500, "pieces": 0 }],
  "drawers": {
    "novocash": 0,
    "ticket_vlt_pos": 0,
    "verifica_sigarette": 0,
    "vlt": 0,
    "sigarette": 0,
    "bar": 0,
    "fastbet": 0,
    "sport_vr_ippica": 0,
    "fondo_cassa": 0
  },
  "adjustments": {
    "schedine_da_refill": 0,
    "ticket_pagati": 0,
    "scasso_vlt_self": 0,
    "differenza_vlt": 0,
    "acconto_bet1": 0,
    "acconto_bet2": 0,
    "acconto_bet3": 0,
    "acconto_vlt": 0,
    "acconto_bar": 0
  },
  "computed": {
    "total_sealed_coins": 0,
    "total_loose_coins": 0,
    "total_coins": 0,
    "total_banknotes": 0,
    "total_drawers": 0,
    "total_adjustments": 0,
    "cash_counted_total": 0,
    "expected_total": 0,
    "difference": 0
  },
  "linked": {
    "vlt_tot_per_esattore": 0,
    "vlt_bill_ticket_after_cutoff": 0,
    "esattore_vlt_balance": 0,
    "esattore_sport_balance": 0,
    "sport_vr_ippica_balance": 0
  },
  "notes": ""
}
```

Per `amount`, scelta consigliata: `computed.cash_counted_total`. In alternativa, per dashboard di quadratura: `computed.difference`.

### Relazioni CONTA CASSA

Colonne laterali rilevate con riferimenti a:

- `VLT!AT...`
- `VLT!BI...`
- `ESATTORE!K...`
- `VLT!C...`
- `ESATTORE!O...`
- `ESATTORE!M...`
- `ESATTORE!P...`
- `SPORT-VR-IPPICA!I...`
- `ESATTORE!N...`

Questi valori non dovrebbero diventare duplicati manuali se derivabili: vanno letti come snapshot/calcoli collegati.

## VLT

Stato prototipo: implementato in UI + API generica `/vlt`.

Nota importante dal workbook: il foglio `VLT` è giornaliero, ma distingue provider/macchine e fasce **prima/dopo cut-off**. La formula `netwin` dipende anche dal giorno precedente.

### Campi attualmente implementati nel prototipo

- `GG`
- `provider`: Novomatic, Novo dopo 02:00, Spielo, Altro
- `periodo`: Giornaliero, Prima 02:00, Dopo 02:00
- `bill_in`
- `total_payout`
- `bet`
- `jackpot/ticket`
- `note`

Formula implementata ora:

- `incasso` = `bill_in - total_payout - jackpot`

Payload salvato ora in `/vlt`:

- `gg`
- `provider`
- `periodo`
- `bill_in`
- `total_payout`
- `bet`
- `jackpot`
- `incasso`
- `notes`

### Struttura reale Excel da implementare

Provider rilevati:

- `NOVOMATIC`
- `NOVO DOPO 02:00`
- `SPIELO`
- `SPIELO DOPO 02:00`
- `INSPIRED`
- `INSPIRED DOPO 00:00`
- `WMG`
- `WMG DOPO 02:00`
- `ARES`
- `ARES DOPO 00:00`

Ambiguità: nella sezione riepilogo compare anche `NEXT`; va confermato se sia alias/vecchio nome di `ARES` o provider diverso.

Colonne principali per provider:

- Novomatic: `BILL IN`, `TOTAL PAYOUT`, `BET`; più sezione dopo `02:00`.
- Spielo: `INCASSO DEN`, `PAGA`, `BET`; `BET = INCASSO_DEN * 2.3`; più sezione dopo `02:00`.
- Inspired: `BANCONOTE IN`, `BIGLIETTI RISCOSSI`, `BET`; più sezione dopo `00:00`.
- WMG: `NOTE IN`, `TOTAL PAID`, `TOTAL BET`; più sezione dopo `02:00`.
- Ares/Next: `BILL IN`, `REDEEMED TICKETS`, `TOTAL BET`; più sezione dopo `00:00`.

Formule totali prima cut-off:

```text
AL = C + J + Q + X + AE
AM = D + K + R + Y + AF
AN = E + L + S + Z + AG
```

Interpretazione:

```text
total_before.bill_in = somma bill/incasso/note prima cut-off
total_before.paid = somma payout/tickets/paid prima cut-off
total_before.bet = somma bet prima cut-off
```

Formule totali dopo cut-off:

```text
AO = F + M + T + AA + AH
AP = G + N + U + AB + AI
AQ = H + O + V + AC + AJ
```

Bill-ticket:

```text
AR = AL - AM
AS = AO - AP
```

Netwin con spostamento del dopo cut-off al giorno contabile corretto:

```text
AU_today = (AL_today - AO_yesterday) - (AM_today - AP_yesterday) + AS_today
```

Totale per esattore:

```text
AV = AR
```

Quindi `TOT. PER ESATTORE` non è il `netwin`: è il bill-ticket prima cut-off.

Totali statistici:

```text
AX = AL + AO
AY = AM + AP
AZ = AN + AQ
```

Bill-ticket dopo cut-off per Conta Cassa:

```text
BI = AS
```

### Payload `/vlt` consigliato finale

```json
{
  "date": "2026-01-10",
  "providers": {
    "novomatic": {
      "before": { "bill_in": 0, "total_payout": 0, "bet": 0 },
      "after": { "bill_in": 0, "total_payout": 0, "bet": 0, "cutoff": "02:00" }
    },
    "spielo": {
      "before": { "incasso_den": 0, "paga": 0, "bet": 0 },
      "after": { "incasso_den": 0, "paga": 0, "bet": 0, "cutoff": "02:00" },
      "bet_multiplier": 2.3
    },
    "inspired": {
      "before": { "banconote_in": 0, "biglietti_riscossi": 0, "bet": 0 },
      "after": { "banconote_in": 0, "biglietti_riscossi": 0, "bet": 0, "cutoff": "00:00" }
    },
    "wmg": {
      "before": { "note_in": 0, "total_paid": 0, "total_bet": 0 },
      "after": { "note_in": 0, "total_paid": 0, "total_bet": 0, "cutoff": "02:00" }
    },
    "ares": {
      "before": { "bill_in": 0, "redeemed_tickets": 0, "total_bet": 0 },
      "after": { "bill_in": 0, "redeemed_tickets": 0, "total_bet": 0, "cutoff": "00:00" }
    }
  },
  "computed": {
    "total_before": { "bill_in": 0, "paid": 0, "bet": 0 },
    "total_after": { "bill_in": 0, "paid": 0, "bet": 0 },
    "bill_ticket_before": 0,
    "bill_ticket_after": 0,
    "netwin": 0,
    "total_for_esattore": 0,
    "total_inserted": 0,
    "total_paid": 0,
    "total_bet": 0
  },
  "previous_day_after": { "bill_in": 0, "paid": 0 },
  "notes": ""
}
```

Per `amount`, scelta consigliata: `computed.total_for_esattore`, perché è il valore operativo che alimenta ESATTORE. Per dashboard VLT si può esporre anche `computed.netwin`.

### Rischi VLT

- Cut-off misto: alcuni provider usano `dopo 00:00`, altri `dopo 02:00`.
- `ARES` vs `NEXT` va confermato.
- `netwin` richiede il record del giorno precedente.
- `TOT. PER ESATTORE` è `AR`, non `AU`.

## Copertura residua

- `SPORT-VR-IPPICA`, `FASTBET-TICKET STAMPATI`, `ESATTORE`, `REFILL` e `SPESE $ FICHES` sono già coperti dai rispettivi motori e contratti descritti nelle sezioni precedenti.
- Restano da completare soltanto le sorgenti/report per cui il workbook non consente ancora una convalida automatica completa.
- I valori storici non devono essere ricalcolati: vanno importati come snapshot separati dal motore giornaliero. descrizione/importo, uscite, entrate, saldo.

## SPORT / VR / IPPICA

Stato attuale: motore backend versionato `sport-vr-ippica-operational-2026-v2`, anteprima `/sport/preview` e snapshot immutabili `/sport`.

Il client permette inserimenti soltanto per la giornata corrente o precedente. Invia i saldi operatori `D/E`, i valori informativi `net` e `paid` per Sport, Virtual e Ippica e i metadati. Gli annullati storici restano nel database ma non sono richiesti dal nuovo form. Il backend calcola:

- `F = D-E precedente+E` quando è disponibile una giornata precedente convalidata;
- `AA = I+O+U-K-Q-W`;
- `ESATTORE!J = F`, secondo la regola operativa approvata.

`F` è il giornaliero contabile. Il calcolo usa esclusivamente `E` della data immediatamente precedente, senza saltare giornate mancanti. Se quel dato non esiste, lo snapshot resta `INCOMPLETE` e non pubblica un valore per Esattore. Le colonne `I:W` e `AA` restano informative e alimentano il REPORT, non il versamento Sport. Gli eventuali valori storici `L` e `J/P/V` vengono conservati senza partecipare al nuovo flusso contabile.

Una correzione della giornata corrente crea un nuovo snapshot. Dopo la presenza di una giornata Sport successiva, la riscrittura retroattiva viene bloccata.

## FASTBET

Stato attuale: motore backend versionato `fastbet-excel-2026-v1`, anteprima `/fastbet/preview` e snapshot immutabili `/fastbet`.

Il browser invia soltanto `ricarica`, `prelievo`, `versamento`, `ticket_vlt_stampati` e metadati. Il backend riproduce:

- `E = C-D` per la differenza giornaliera ricarica-prelievo;
- `C384 = SUM(C6:C383)`;
- `D384 = SUM(D6:D383)`;
- `E384 = SUM(E6:E383)`;
- `F384 = -SUM(F6:F383)`;
- `H384 = E384+F384`;
- `J384 = SUM(J6:J383)`.

`CONTA CASSA!M16` legge `H384`. I ticket VLT stampati `J/J384` restano tracciati separatamente e non vengono sottratti dal saldo Fastbet. Una correzione della giornata corrente crea un nuovo snapshot; dopo la presenza di una giornata Fastbet successiva, la riscrittura retroattiva viene bloccata.

## ESATTORE

Stato attuale: motore backend versionato `esattore-excel-2026-v1`, anteprima `/esattore/preview` e snapshot immutabili `/esattore`.

Campi form attuali:
- `GG`
- `esattore`
- `ora`
- `importo_prelevato`
- `sigillo`
- `firma`
- `note`

Il client invia soltanto i movimenti primitivi: `versa_bar`, `refill_slot`, `versa_online`, `versato_vlt`, `versato_sport`, `varie`, due colonne di bonifico Sport, due colonne di bonifico VLT e i metadati del verbale. VLT, POS, saldi giornalieri, periodi, carry, cumulativi e collegamenti Conta Cassa sono calcolati dal server.

Formule implementate:
- `I = C-H`, con `C` da VLT e `H` da Bar/POS.
- `K` somma `I` e bonifici VLT del periodo, più `R` del giorno di regolazione; scadenze lunedì e giovedì.
- `L = IF(K precedente<0,K precedente+K corrente,K corrente)`.
- `M` somma `J` (ora alimentata dal giornaliero `SPORT-VR-IPPICA!F`) e i bonifici Sport dei sette giorni precedenti, più `R`; scadenza martedì e guardia iniziale `IF(J iniziale=0,0,...)`.
- `N = IF(M precedente<0,M precedente+M corrente,M corrente)`.
- `W384 = K384-O384` alimenta Conta Cassa `M13`.
- `V384 = M384-P384` alimenta Conta Cassa `M17` quando il periodo Sport è completo e convalidato.

Gli snapshot storici non versionati non vengono sommati silenziosamente. Una correzione nella giornata corrente crea un nuovo snapshot; una riscrittura retroattiva dopo giornate successive è bloccata.

## REFILL

Stato consolidato: motore backend `refill-excel-2026-v1`, snapshot immutabili e collegamento automatico `CONTA CASSA!M23`.

Il client invia esclusivamente una lista senza limite di movimenti primitivi: `type` (`ISSUED`/`RECEIVED`), `machine_code`, `operator`, `amount` e causale opzionale. Il codice macchina deve appartenere all'anagrafica AWP attiva.

Formule backend:
- `D` / FATTI = somma importi `ISSUED` del giorno.
- `E` / RICEVUTI = somma importi `RECEIVED` del giorno.
- `F = D-E`.
- `D384 = SUM(D6:D383)`, `E384 = SUM(E6:E383)`, `F384 = SUM(F6:F383)` nel medesimo anno contabile.
- `CONTA CASSA!M23 = REFILL!F384`.

Il backend usa `Decimal`, rifiuta campi calcolati inviati dal client, pubblica `cash_cells.M23` soltanto con storico convalidato e impedisce PATCH, DELETE e riscritture retroattive dopo giornate successive. I record del vecchio prototipo restano nello storico ma non vengono convertiti automaticamente. Se ne esiste anche uno nel periodo, il controllo è fail-closed: D/E/F giornalieri restano visibili, mentre D384/E384/F384, M23 e i totali di riconciliazione non vengono esposti come cumulativi parziali.

## SPESE / FICHES

Stato: implementato con contratto versionato `expenses-fiches-excel-2026-v1`, UI e API canoniche `/expenses/entries` e `/chips/movements`. Il vecchio endpoint `/spese-fiches` resta leggibile solo per compatibilità storica e non è il percorso di scrittura.

Campi del contratto attuale:
- `direction`: `OUTFLOW` oppure `INFLOW`
- `category`: `REAL_EXPENSE`, `ADVANCE`, `RETURN`, `INTERNAL_TRANSFER`, `ADJUSTMENT`
- `amount`, `description`, `operator`
- per fiches: `movement_type`: `BALANCE` oppure `REIMBURSEMENT`

Le righe create dal vecchio form `/spese-fiches` (`gg`, `tipo`, `quantita`, `valore`, `documento`, `operatore`) restano consultabili come storico legacy. Non vengono convertite né ricalcolate automaticamente con il contratto attuale; le nuove scritture devono usare esclusivamente le API canoniche sopra indicate.


## REPORT EXCEL / APPOGGIO

Il foglio `REPORT` non è un modulo di input: è una dashboard/statistica aggregata.

Dipende da:

- `VLT`
- `SPORT-VR-IPPICA`
- `BAR - POS - SIGARETTE`
- `APPOGGIO`

Il foglio `APPOGGIO` è importante perché alimenta aggregazioni del report; non va ignorato nella fase di replica numerica completa.

Esempi rilevati:

```text
REPORT!C7 = APPOGGIO!I384 + APPOGGIO!L384
REPORT!D7 = APPOGGIO!J384 + APPOGGIO!M384
REPORT!E7 = APPOGGIO!K384 + APPOGGIO!N384
REPORT!H7 = VLT!BO17
```

Per replicare il report Excel non serve un form: servono query aggregate giornaliere/settimanali/mensili e confronti numerici con giornate campione del workbook.

Prima sezione replicata: `REPORT!B6:E13`, contratto backend `report-vlt-excel-2026-v1` ed endpoint read-only `GET /reports/excel/vlt?day=YYYY-MM-DD`.

`APPOGGIO!B2` contiene il giorno selezionato e le righe `I:AP` trasferiscono soltanto la riga VLT con la stessa data. I totali della riga 384 alimentano il REPORT così:

- NOVO: Bill In `I384+L384`, Ticket `J384+M384`, Bet `K384+N384`;
- SPIELO: Bill In `P384+S384`, Ticket `Q384+T384`, Bet `R384+U384`;
- INSPIRED: Bill In `W384+Z384`, Ticket `X384+AA384`, Bet `Y384+AB384`;
- WMG: Bill In `AD384+AG384`, Ticket `AE384+AH384`, Bet `AF384+AI384`;
- ARES/NEXT: Bill In `AK384+AN384`, Ticket `AL384+AO384`, Bet `AM384+AP384`.

La webapp calcola gli stessi risultati sommando `before` e `after` nei cinque provider dello snapshot VLT. `TOT` somma i prodotti e `TOT. NETTO = Bill In - Ticket`. Se manca uno snapshot con `vlt-excel-2026-v1`, i risultati rimangono `n.d.`: lo storico legacy non viene reinterpretato.

Seconda sezione replicata: `REPORT!B16:E20`, contratto backend `report-sport-excel-2026-v1` ed endpoint read-only `GET /reports/excel/sport?day=YYYY-MM-DD`.

La mappa economica originale è:

- SPORT: giocato `SPORT-VR-IPPICA!I`, pagato `SPORT-VR-IPPICA!K`;
- IPPICA: giocato `SPORT-VR-IPPICA!U`, pagato `SPORT-VR-IPPICA!W`;
- VIRTUAL: giocato `SPORT-VR-IPPICA!O`, pagato `SPORT-VR-IPPICA!Q`;
- netto per prodotto: `giocato - pagato`;
- totale: somma dei tre prodotti.

Gli annullati `J/P/V` rimangono tracciati nel modulo operativo ma, coerentemente con le formule Excel, non entrano nella tabella REPORT.

Nel workbook originale `REPORT!AH291` contiene `='SPORT-VR-IPPICA'!#REF!`. Questa singola cella helper rende errati il valore memorizzato di `REPORT!C19`, `E19`, `C20` ed `E20`, anche se la sorgente economica Virtual è ancora chiaramente identificata dalle altre righe come colonna `O`. La webapp non copia l'errore e non lo converte in zero: per la giornata selezionata legge direttamente `O/Q` da uno snapshot compatibile (`sport-vr-ippica-excel-2026-v1` storico oppure `sport-vr-ippica-operational-2026-v2` corrente), pubblicando l'anomalia nel contratto JSON.

Terza sezione replicata: `REPORT!B23:D25`, contratto backend `report-bar-tabacchi-excel-2026-v1` ed endpoint read-only `GET /reports/excel/bar-tabacchi?day=YYYY-MM-DD`.

La mappa economica originale è:

- RISTO-BAR venduto: `BAR - POS - SIGARETTE!C`, esposto in `REPORT!C24`;
- TABACCHI venduto: `BAR - POS - SIGARETTE!Q`, esposto in `REPORT!C25`;
- totale netto: `REPORT!D24 = REPORT!C24 + REPORT!C25`.

La webapp legge esclusivamente l'ultimo snapshot giornaliero con contratto `bar-pos-excel-2026-v1`. Se lo snapshot manca o è legacy, i valori restano `n.d.` e non vengono trasformati in zero.

Quarta sezione replicata: `REPORT!G2:L25`, contratto backend `report-trends-excel-archive-2026-v1` ed endpoint read-only `GET /reports/excel/trends`.

La sezione espone quattro tabelle storiche:

- VLT mensile: Bill In `H5:H7`, Netwin `H11:H13`, etichette `G`;
- VLT settimanale: Bill In `L5:L7`, Netwin `L11:L13`, settimane `K`;
- Sport/VR/Ippica mensile: Bet `H17:H19`, Netwin `H23:H25`, etichette `G`;
- Sport/VR/Ippica settimanale: Bet `L17:L19`, Netwin `L23:L25`, settimane `K`.

Questi valori provengono dall'ultimo archivio Excel immutabile già importato. Il backend conserva per ogni punto la coordinata, la formula originale quando presente e l'origine `literal` oppure `cached_formula`. Non vengono presentati come dati operativi live: la risposta include data della fotografia `REPORT!B2`, checksum e identificativo dell'importazione.

## ESATTORE — note Excel aggiuntive

Il foglio `ESATTORE` riceve e confronta VLT, Sport, Bar/POS, Refill e versamenti.

Intestazioni rilevate:

- `GG`
- `VLT`
- `VERSA BAR`
- `REFILL SLOT`
- `VERSA ONLINE`
- `SALDO SPORT`
- `POS`
- `G. VLT`
- `G. SPORT`
- `VERSA VLT`
- `VERSA SPORT`
- `VERSATO VLT`
- `VERSATO SPORT`
- `VARIE`
- `BONIFICO SPORT`
- `BONIFICO VLT`

Formula rilevata:

```text
I = C - H
```

Interpretazione provvisoria:

```text
saldo_vlt_giornaliero = vlt - valore_colonna_h
```

Sono presenti aggregazioni periodiche in `K` e carry negativo in `L`, ad esempio:

```text
L13 = IF(K9 < 0, K9 + K13, K13)
```

Il backend legge `C` da `vlt.esattore_cells.VLT`, `H` da `bar-pos.esattore_cells.POS` e `J` da `sport.esattore_cells.SPORT`. Ogni sorgente è accettata soltanto con origine server e versione formula attesa.
