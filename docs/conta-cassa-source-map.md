# Mappa sorgenti Conta Cassa

Stato: mappa tecnica delle sorgenti e delle condizioni di disponibilità. Fonte: `Contabilità Palace 2026.xlsx`, foglio `CONTA CASSA`.

## Sorgenti operative Novità

Nella configurazione corrente, la Conta Cassa principale legge i saldi dei moduli Novità locali. Il calcolo riceve la giornata operativa richiesta e considera soltanto le righe datate fino a quel giorno; una registrazione successiva non modifica retroattivamente i saldi del giorno precedente. La provenienza include la data di cutoff (`tbops.<modulo>.<cella>@<giorno>`).

Una scheda esistente non rende da sola disponibile una sorgente: devono esserci dati operativi della giornata o precedenti. Gli avvisi dei moduli sono riportati tra le cause di `INCOMPLETE`. La pagina Conta Cassa interna ai vecchi moduli Novità e i suoi metodi di salvataggio/calcolo sono disabilitati; resta disponibile lo storico nel registro operazioni.

`FICHES` conserva un unico saldo modificabile, senza revisioni storiche datate nelle registrazioni precedenti. Quando l'ultima modifica è successiva alla giornata richiesta, `M21` resta `INCOMPLETE`: il saldo di quel giorno non può essere ricostruito senza un ledger datato. Le nuove revisioni dello stato TBOPS conservano prima e dopo di ogni modifica, ma non creano retroattivamente la cronologia mancante.

Questa mappa separa tre categorie che non devono essere confuse:

1. input gialli senza formula, modificabili dall'operatore;
2. formule della Conta Cassa, calcolate dal backend;
3. celle di sola lettura prodotte dagli altri comparti.

## Formule finali vincolanti

| Cella | Formula applicativa approvata | Stato webapp |
|---|---|---|
| `J19` | `=J17+E26+M10+P9+P10+P12+P14+P15+P16+P17+P18+P21+P22+P23+P20+M25+M11+P24` | Implementata e testata; `T16` ritirata |
| `M20` | `=M13+M15+M16+M17-M23-M22+AJ12+M14-M21-M24` | Implementata e testata |
| `J22` | `=M19+M20+P11+M26` | Implementata e testata; `P13` e `P25` ritirate |
| `J25` | `=J19-J22` | Implementata e testata |

La versione `conta-cassa-approved-2026-v2` recepisce la decisione del 24 ottobre 2026: `P13`, `P25` e `T16` erano celle di appoggio per esigenze interne, prive di rilevanza contabile applicativa. Sono state eliminate dal calcolo e dall'elenco delle sorgenti mancanti. Le versioni `v1` dei valori automatici dei moduli restano compatibili perché le rispettive celle sorgente non cambiano.

## Input manuali autorizzati

- Monete: `D10:D25`.
- Banconote: `I10:I16`.
- Importi manuali: `M10`, `M11`, `P9:P12`, `P20:P24`.
- `U17` resta di sola lettura: è gialla ma contiene una formula.

Totale celle gialle: 35. Totale input autorizzati: 34.

## Sorgenti automatiche identificate

| Destinazione | Significato | Formula o sorgente Excel | Modulo proprietario | Stato |
|---|---|---|---|---|
| `M13` | VLT | `=ESATTORE!W384` | Esattore | Convalidato: `K384-O384`, contratto server e test d'integrazione |
| `M14` | Sigarette | `Q384-R384` di BAR/POS/SIGARETTE, più `DISTRIBUTORE SIGA!J3` | Bar/POS e Distributore | Convalidato: cumulativi backend e test al centesimo |
| `M15` | Bar | `C384-E384-F384` di BAR/POS/SIGARETTE | Bar/POS | Convalidato: cumulativi backend e test al centesimo |
| `M16` | Fastbet | `=FASTBET-TICKET STAMPATI!H384` | Fastbet | Convalidato: `E=C-D`, `F384=-SUM(F)`, `H384=E384+F384`, contratto server e test al centesimo |
| `M17` | Sport/VR/Ippica | `=ESATTORE!V384` | Esattore | Convalidata; pubblicata quando il periodo Sport è completo |
| `M21` | Fiches | `=SPESE $ FICHES!B2-SPESE $ FICHES!C2` | Spese/Fiches | Convalidato: saldo rilevato meno rimborsi, contratto server e riepilogo annuale |
| `M22` | Conta spese | `=SPESE $ FICHES!C384-SPESE $ FICHES!D384` | Spese/Fiches | Convalidato: uscite meno entrate, contratto server e riepilogo annuale |
| `M23` | Conta refill | `=REFILL!F384` | Refill | Convalidato: `D=ΣISSUED`, `E=ΣRECEIVED`, `F=D-E`, cumulativo annuale e test d'integrazione |
| `AJ12` | Bill-ticket dopo le 2 | ultimo `VLT!AS9:AS383` con corrispondente `VLT!C` valorizzata | VLT | Convalidato: calcolo backend, payload firmato dal server e test d'integrazione |

Il backend legge questi valori soltanto dal campo server-managed `cash_cells.<coordinata>` del modulo proprietario, accompagnato dalla versione formula corrente. I client non possono inviare direttamente `cash_cells`. Alias generici come `saldo`, `netto` o `totale` non sono considerati equivalenti finché la formula del modulo non è stata validata contro l'Excel.

Per Bar/POS/Sigarette il backend riproduce anche `DISTRIBUTORE SIGA!J3 = E4-D4`, pubblica `M14` e `M15` e conserva `ESATTORE!H{giorno} = N{giorno}` come `esattore_cells.POS`. I cumulativi usano soltanto l'ultimo snapshot immutabile di ogni giornata; eventuali record prototipali senza versione formula rendono lo storico non convalidato invece di essere sommati silenziosamente.

Sport/VR/Ippica usa il contratto approvato `sport-vr-ippica-operational-2026-v2`: `F=D-E precedente+E` è il giornaliero contabile che alimenta `ESATTORE!J`. `AA=I+O+U-K-Q-W` e le colonne `I:W` restano informative. Gli snapshot storici conservano gli eventuali valori `L` e `J/P/V`, ma questi non partecipano al nuovo flusso contabile.

Fastbet usa il contratto `fastbet-excel-2026-v1`: `E=C-D`, i cumulativi `C384/D384/E384`, `F384=-SUM(F6:F383)` e `H384=E384+F384`. `H384` pubblica `cash_cells.M16`. I ticket VLT stampati confluiscono separatamente in `J384` e non partecipano al saldo Fastbet. Soltanto l'ultimo snapshot immutabile di ogni giornata entra nei cumulativi; storico non versionato rende la sorgente incompleta.

Refill usa il contratto `refill-excel-2026-v1`: gli importi `ISSUED` alimentano `D` (FATTI), i `RECEIVED` alimentano `E` (RICEVUTI), `F=D-E` e `F384=SUM(F6:F383)` pubblica `cash_cells.M23`. Le operazioni applicative non hanno il limite dei dieci blocchi del foglio. Il cumulativo è confinato all'anno contabile della giornata e usa soltanto l'ultimo snapshot immutabile di ogni giorno; record prototipali non versionati rendono la sorgente incompleta.

Spese/Fiches usa il contratto `expenses-fiches-excel-2026-v1`: ogni registrazione monetaria alimenta `C` (uscita) oppure `D` (entrata), mentre i movimenti fiches alimentano `B2` (ultimo saldo rilevato) oppure `C2` (rimborsi cumulativi). Il riepilogo annuale pubblica `M21=B2-C2` e `M22=C384-D384`. Le registrazioni sono immutabili, ogni correzione richiede un movimento compensativo e qualsiasi record legacy non convalidato blocca la pubblicazione dei cumulativi.

Esattore usa il contratto `esattore-excel-2026-v1`. `C` proviene dal VLT, `H` dal POS e `J` da Sport, quindi `I=C-H`; `K/L` seguono i periodi VLT di lunedì e giovedì, `M/N` il periodo Sport del martedì. `O/P` sono gli importi effettivamente versati. Il backend pubblica `M13` e `M17` soltanto quando il rispettivo ramo è completo. I due rami possono avanzare in modo indipendente senza trasformare una sorgente mancante in zero.

## Sorgenti amministrative esplicite

Queste celle sono valori letterali o vuoti nel workbook, non risultati di formule o moduli proprietari. La webapp le espone come parametri amministrativi persistenti: l'Admin può configurarli nell'area dedicata, mentre nella dashboard restano di sola lettura. Nessun valore Excel storico viene applicato come default: l'Admin deve confermarlo esplicitamente e ogni salvataggio viene tracciato.

| Cella | Etichetta Excel | Impostazione | Valore osservato nel file | Politica |
|---|---|---|---:|---|
| `M19` | Fondo cassa | `cash.fondo_cassa` | `40000.00` | configurazione obbligatoria |
| `P14` | Acconto BET1 | `cash.acconto_bet1` | `2000.00` | configurazione obbligatoria |
| `P15` | Acconto BET2 | `cash.acconto_bet2` | `240.00` | configurazione obbligatoria |
| `P16` | Acconto BET3 | `cash.acconto_bet3` | `2000.00` | configurazione obbligatoria |
| `P17` | Acconto VLT | `cash.acconto_vlt` | `3000.00` | configurazione obbligatoria |
| `P18` | Acconto Bar | `cash.acconto_bar` | `500.00` | configurazione obbligatoria |
| `M24` | Stefano | `cash.stefano` | `0.00` | configurazione obbligatoria |
| `M25` | Probl. tecnici | `cash.problemi_tecnici` | `0.00` | configurazione obbligatoria |
| `M26` | Sovvenzione da sede | `cash.sovvenzione_sede` | vuoto | configurazione obbligatoria |

Il backend usa `Decimal`, pubblica la provenienza `settings.<chiave>` e mantiene la quadratura `INCOMPLETE` se un parametro manca o non è numerico.

## Cella di sola lettura non bloccante

`U17` richiede ancora la mappatura della formula storica, ma non alimenta `J19`, `M20`, `J22` o `J25`: può quindi restare `n.d.` senza rendere incompleta la quadratura.

## Problemi già presenti nel workbook sorgente

La scansione ha rilevato errori preesistenti, tra cui `CONTA CASSA!T4` con `#VALUE!` e riferimenti `#REF!` in aree storiche di Conta Cassa e Report. Non vengono corretti automaticamente perché non appartengono alle quattro formule vincolanti e richiedono approvazione contabile.

## Prossimo criterio di avanzamento

Un collegamento passa da “da completare” a “convalidato” soltanto quando:

1. il modulo riproduce la formula Excel con `Decimal`;
2. esiste almeno un caso reale confrontato al centesimo;
3. il valore viene pubblicato in `cash_cells` con provenienza e versione formula;
4. un test di integrazione verifica il percorso modulo → Conta Cassa → quadratura.
