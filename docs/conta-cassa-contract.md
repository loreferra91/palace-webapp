# Contratto Conta Cassa

Fonte: `Contabilità Palace 2026.xlsx`, foglio `CONTA CASSA`.

Checksum SHA-256 della fonte verificata: `9bb9e978a6286eb9243cca296fb108fa43cabd108089f4ba735a0f18ea28be30`.

## Formule applicative approvate

```text
J19 = J17+E26+M10+P9+P10+P12+P14+P15+P16+P17+P18+P21+P22+P23+P20+M25+M11+P24
M20 = M13+M15+M16+M17-M23-M22+AJ12+M14-M21-M24
J22 = M19+M20+P11+M26
J25 = J19-J22
```

Versione applicativa: `conta-cassa-approved-2026-v2`.

Il 24 ottobre 2026 `P13`, `P25` e `T16` sono state approvate come appoggi interni irrilevanti: non fanno più parte delle formule applicative e non possono rendere incompleta la quadratura. La modifica è intenzionale e documentata rispetto alle formule originali del workbook.

I cassetti entrano nella quadratura attraverso `M20` e quindi `J22`. Non devono essere sommati direttamente a `J19`.

## Whitelist degli input

- Quantità monete: `D10:D25`.
- Quantità banconote: `I10:I16`.
- Importi: `M10`, `M11`, `P9:P12`, `P20:P24`.

Il file contiene 35 celle con riempimento giallo, ma `U17` contiene una formula. Per evitare di distruggere una dipendenza del foglio, il manifest la espone come gialla di sola lettura. La whitelist server-side comprende quindi 34 celle prive di formula. Qualsiasi altra coordinata riceve HTTP 422.

## Persistenza e audit

- Il browser invia valori decimali canonici come stringhe.
- Il backend calcola con `Decimal` e arrotonda al centesimo.
- Ogni salvataggio genera una nuova versione immutabile della Conta Cassa.
- `expected_version` impedisce sovrascritture concorrenti; una versione obsoleta riceve HTTP 409.
- Ogni cella modificata genera nello stesso commit un evento `cash_field_update` con valore precedente, nuovo e finale.
- Click e navigazione rimangono eventi di interazione separati.
- Una giornata chiusa non accetta nuove registrazioni.

## Fonti automatiche ancora da convalidare

La dashboard segnala `INCOMPLETE` quando manca una sorgente automatica. I mapping definitivi sono descritti in `docs/conta-cassa-source-map.md` e devono essere convalidati saldo per saldo prima del go-live. Il sistema accetta valori automatici soltanto dal contratto esplicito `cash_cells.<coordinata>` del modulo proprietario e non sostituisce le fonti mancanti con falsi zeri.
