"""Date-keyed entry schema and read-only projection of the immutable Excel archive."""
from datetime import date
from decimal import Decimal, InvalidOperation
import json


def field(key, label, column, group, sheet=None):
    return dict(key=key, label=label, column=column, group=group, sheet=sheet)


SCHEMAS = {
    "sport": dict(label="Sport / Virtual / Ippica", sheet="SPORT-VR-IPPICA", date_column="C", fields=[
        field("operator_previous", "Saldo giornata precedente", "D", "Saldo operatori · chiusura"),
        field("operator_current", "Saldo giornata in corso", "E", "Saldo operatori · notte, circa 03:00"),
        *[field(f"{p}_{k}", f"{label} · {title}", col, "Dati prodotto · mattina successiva")
          for p, label, cols in [("sport", "Sport", "IJK"), ("virtual", "Virtual", "OPQ"), ("ippica", "Ippica", "UVW")]
          for k, title, col in zip(("net", "voided", "paid"), ("Netto", "Annullato", "Pagato"), cols)],
    ]),
    "fastbet": dict(label="Fastbet / ticket stampati", sheet="FASTBET-TICKET STAMPATI", date_column="B", fields=[
        field(k, label, col, "Giornata precedente") for k, label, col in [
            ("ricarica", "Ricarica", "C"), ("prelievo", "Prelievo", "D"),
            ("versamento", "Versamento", "F"), ("ticket_vlt_stampati", "Ticket VLT stampati", "J")]
    ]),
    "bar-pos": dict(label="Bar / POS / Sigarette / Distributore", sheet="BAR - POS - SIGARETTE", date_column="B", fields=[
        field(k, label, col, group, sheet) for k, label, col, group, sheet in [
            ("bar_venduto", "Venduto", "C", "Bar", None), ("bar_omaggio", "Omaggio", "D", "Bar", None),
            ("bar_versamento", "Versamento", "E", "Bar", None), ("bar_pos", "POS bar", "F", "Bar", None),
            ("pos2_prima_00", "POS 2 prima 00:00", "I", "POS", None),
            ("pos3_prima_00", "POS 3 prima 00:00", "J", "POS", None),
            ("pos4_prima_00", "POS 4 prima 00:00", "K", "POS", None),
            ("pos4_dopo_00", "POS 4 dopo 00:00", "L", "POS", None),
            ("sigarette_venduto", "Venduto", "Q", "Sigarette", None),
            ("sigarette_versamento", "Versamento", "R", "Sigarette", None),
            ("distributore_venduto", "Venduto", "C", "Distributore", "DISTRIBUTORE SIGA"),
            ("distributore_scontrini_resto", "Scontrini resto", "D", "Distributore", "DISTRIBUTORE SIGA"),
            ("distributore_prelievo", "Prelievo", "E", "Distributore", "DISTRIBUTORE SIGA"),
            ("distributore_pos", "POS", "F", "Distributore", "DISTRIBUTORE SIGA"),
        ]
    ]),
    "esattore": dict(label="Esattore", sheet="ESATTORE", date_column="B", fields=[
        field(k, label, col, "Versamenti e bonifici") for k, label, col in [
            ("versa_bar", "Versa bar", "D"), ("refill_slot", "Refill slot", "E"),
            ("versa_online", "Versa online", "F"), ("versato_vlt", "Versato VLT", "O"),
            ("versato_sport", "Versato Sport", "P"), ("varie", "Varie", "R"),
            ("bonifico_sport_1", "Bonifico Sport 1", "V"), ("bonifico_sport_2", "Bonifico Sport 2", "W"),
            ("bonifico_vlt_1", "Bonifico VLT 1", "X"), ("bonifico_vlt_2", "Bonifico VLT 2", "Y")]
    ]),
}

SCHEMAS["vlt"] = dict(label="VLT", sheet="VLT", date_column="B", fields=[])
for provider, label, before, after, keys in [
    ("novomatic", "Novomatic", ("C", "D", "E"), ("F", "G", "H"), ("bill_in", "total_payout", "bet")),
    ("spielo", "Spielo", ("J", "K"), ("M", "N"), ("incasso_den", "paga")),
    ("inspired", "Inspired", ("Q", "R", "S"), ("T", "U", "V"), ("banconote_in", "biglietti_riscossi", "bet")),
    ("wmg", "WMG", ("X", "Y", "Z"), ("AA", "AB", "AC"), ("note_in", "total_paid", "total_bet")),
    ("ares", "Ares / Next", ("AE", "AF", "AG"), ("AH", "AI", "AJ"), ("bill_in", "redeemed_tickets", "total_bet")),
]:
    for period, columns in [("before", before), ("after", after)]:
        for key, col in zip(keys, columns):
            SCHEMAS["vlt"]["fields"].append(field(f"{provider}.{period}.{key}", key.replace("_", " "), col,
                                                   f"{label} · {'prima' if period == 'before' else 'dopo'} cut-off"))


DATE_COLUMNS = {s["sheet"]: s["date_column"] for s in SCHEMAS.values()} | {
    "DISTRIBUTORE SIGA": "B", "SPESE $ FICHES": "B", "REFILL": "C",
}


def archive_rows(conn, sheet, *, before=None, on=None):
    """Never use the last row or a footer total as a daily input."""
    col = DATE_COLUMNS.get(sheet)
    if not col:
        return []
    rows = conn.execute("""SELECT row_number, values_json, formulas_json FROM excel_history_rows
        WHERE import_id=(SELECT MAX(id) FROM excel_history_imports) AND sheet_name=? ORDER BY row_number""", (sheet,)).fetchall()
    result = []
    for row in rows:
        values = json.loads(row["values_json"])
        try:
            day = date.fromisoformat(str(values.get(col, ""))[:10]).isoformat()
        except ValueError:
            continue
        if (before and day >= before) or (on and day != on):
            continue
        result.append(dict(day=day, row=row["row_number"], values=values, formulas=json.loads(row["formulas_json"])))
    return result


def archive_inputs(conn, module, day, rows_by_sheet=None):
    schema = SCHEMAS[module]
    sheets = {f["sheet"] or schema["sheet"] for f in schema["fields"]}
    matches = {s: ([r for r in rows_by_sheet.get(s, []) if r["day"] == day] if rows_by_sheet is not None else archive_rows(conn, s, on=day)) for s in sheets}
    values, origins = {}, {}
    for f in schema["fields"]:
        sheet = f["sheet"] or schema["sheet"]
        rows = matches[sheet]
        if len(rows) != 1:
            continue  # Ambiguous dates cannot silently select a row.
        row = rows[0]
        value = row["values"].get(f["column"])
        if value is None or f["column"] in row["formulas"] or isinstance(value, bool):
            continue
        try:
            number = Decimal(str(value))
            if not number.is_finite():
                continue
        except InvalidOperation:
            continue
        values[f["key"]] = str(value)
        origins[f["key"]] = f"{sheet}!{f['column']}{row['row']}"
    return values, origins


def flatten_payload(module, payload):
    if module == "vlt":
        return {f"{p}.{period}.{key}": value for p, periods in payload.get("providers", {}).items()
                if isinstance(periods, dict) for period, fields in periods.items()
                if isinstance(fields, dict) for key, value in fields.items()}
    return payload.get("raw_inputs", {})


def entry_payload(module, values):
    if module != "vlt":
        return values
    providers = {}
    for path, value in values.items():
        if path == "notes":
            continue
        provider, period, key = path.split(".")
        providers.setdefault(provider, {}).setdefault(period, {})[key] = value
    return dict(providers=providers, notes=values.get("notes", ""))
