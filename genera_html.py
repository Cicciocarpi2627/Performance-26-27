"""
Aggiorna il file index.html (dashboard GPS) sostituendo l'array `const D=[...]`
con i dati provenienti dal file Excel "Dati Giornalieri per pBI".
Uso:
    python genera_html.py dati.xlsx index.html
"""
import sys
import re
import json
import datetime
import pandas as pd

COLS = [
    "DATA", "AM/PM", "WEEK", "NEXT MD", "SESSION TYPE", "PLAYER", "DIFF",
    "TQR", "sRPE", "MIN", "TL",
    "FC rip", "FCmed", "FCmax", "tFC>60", "tFC>70", "tFC>85", "tFC>92",
    "D/MIN", "D", "D>16", "D>20", "D>25", "D>30",
    "DA>2", "DA>3", "DD<-2", "DD<-3",
    "nD>16", "nD>20", "nD>25", "nD>30",
    "nDA>2", "nDA>3", "nDD<-2", "nDD<-3",
    "TLGPSL", "TLGPSM", "TLGPSH", "TLGPST",
    "Vmax", "Amax", "Dmax", "T<5w",
]
# Se una colonna viene rinominata nel file Excel di origine, basta aggiungere una riga qui
# (nome nuovo nel file : nome che la dashboard si aspetta) invece di modificare tutto il resto.
COLUMN_ALIASES = {
    "HOOPER": "TQR",  # la colonna TQR e' stata rinominata "Hooper" nel foglio Excel
}
INT_COLS = {
    "WEEK", "NEXT MD", "TQR", "sRPE",
    "nD>16", "nD>20", "nD>25", "nD>30",
    "nDA>2", "nDA>3", "nDD<-2", "nDD<-3",
}
EXCEL_ERRORS = {"#REF!", "#VALUE!", "#DIV/0!", "#N/A", "#NULL!", "#NUM!", "#NAME?"}
# DIFF ora contiene valori misti: 1 (differenziato), "S" (titolare), "N" (non titolare) —
# va trattato come testo/valore-cosi'-com'e', non forzato a intero come le altre colonne numeriche.
TEXT_COLS = {"PLAYER", "SESSION TYPE", "AM/PM", "DIFF"}
def time_to_minutes(col, val):
    """Se val e' un'ora/durata Excel ritorna i minuti, altrimenti None (la colonna DATA e' esclusa)."""
    if val is pd.NaT or (isinstance(val, float) and val != val):
        return None
    if isinstance(val, datetime.timedelta):
        return val.total_seconds() / 60
    if isinstance(val, datetime.time):
        return val.hour * 60 + val.minute + val.second / 60
    if isinstance(val, datetime.datetime) and col != "DATA":
        return (val - datetime.datetime(1899, 12, 31)).total_seconds() / 60
    return None
def round_value(col, val):
    if val is None or pd.isna(val):
        return None
    # Celle Excel in formato "ora"/"durata" (es. 1:30) al posto di un numero: pandas le legge come
    # datetime.time, timedelta o datetime del 1900. MIN -> minuti (1:30 = 90); colonne di testo -> "HH:MM";
    # altre colonne numeriche -> vuoto (e segnalato nel log).
    mins = time_to_minutes(col, val)
    if mins is not None:
        if col in TEXT_COLS:
            return "%02d:%02d" % (int(mins // 60), int(mins % 60))
        if col in ("MIN", "T<5w"):
            return round(mins, 1)
        return None
    if isinstance(val, str) and val.strip().upper() in EXCEL_ERRORS:
        return None
    if col == "DATA":
        return val.strftime("%Y-%m-%d") if hasattr(val, "strftime") else str(val)
    if col in TEXT_COLS:
        return val
    if col in INT_COLS:
        try:
            return int(val)
        except (ValueError, TypeError):
            return None
    if isinstance(val, float):
        return round(val, 1)
    if isinstance(val, str):
        try:
            return round(float(val), 1)
        except (ValueError, TypeError):
            return None
    if hasattr(val, "item"):       # tipi numpy (int64, bool_...)
        val = val.item()
    if isinstance(val, (int, float, str, bool)):
        return val
    return None                    # qualsiasi altro tipo non serializzabile in JSON
def build_records(xlsx_path):
    df = pd.read_excel(xlsx_path)
    df = df.dropna(axis=1, how="all")
    # Applica gli alias: se il file usa un nome nuovo per una colonna (es. "HOOPER"
    # al posto di "TQR"), la rinomina qui cosi' tutto il resto del codice funziona invariato.
    rename_map = {src: dst for src, dst in COLUMN_ALIASES.items() if src in df.columns and dst not in df.columns}
    if rename_map:
        df = df.rename(columns=rename_map)
        print("Colonne rinominate tramite alias:", rename_map)
    print("Colonne trovate:", list(df.columns))  # debug temporaneo

    # Segnala eventuali errori Excel (#REF!, #VALUE!, ecc.) trovati nel file,
    # cosi' si sa subito quale riga correggere alla fonte invece di scoprirlo da un crash.
    error_cells = []
    for col in COLS:
        if col not in df.columns:
            continue
        mask = df[col].apply(lambda v: isinstance(v, str) and v.strip().upper() in EXCEL_ERRORS)
        for idx in df[mask].index:
            player = df.at[idx, "PLAYER"] if "PLAYER" in df.columns else "?"
            date = df.at[idx, "DATA"] if "DATA" in df.columns else "?"
            error_cells.append(f"  - {date} | {player} | colonna '{col}' = {df.at[idx, col]!r}")
    if error_cells:
        print(f"ATTENZIONE: trovati {len(error_cells)} valori con errore Excel (verranno trattati come vuoti):")
        for line in error_cells:
            print(line)

    time_cells = []
    for col in COLS:
        if col not in df.columns:
            continue
        if col in ("MIN", "T<5w"):
            continue   # colonne in formato durata: attese, convertite in minuti senza segnalazione
        mask = df[col].apply(lambda v: time_to_minutes(col, v) is not None)
        for idx in df[mask].index:
            player = df.at[idx, "PLAYER"] if "PLAYER" in df.columns else "?"
            date = df.at[idx, "DATA"] if "DATA" in df.columns else "?"
            time_cells.append(f"  - {date} | {player} | colonna '{col}' = {df.at[idx, col]!r}")
    if time_cells:
        print(f"ATTENZIONE: {len(time_cells)} celle in formato ORA invece che numero (MIN convertito in minuti, le altre lasciate vuote) - correggi nel file Excel:")
        for line in time_cells:
            print(line)

    records = []
    for _, row in df.iterrows():
        rec = {}
        for col in COLS:
            v = round_value(col, row.get(col))
            if v is not None:
                rec[col] = v
        records.append(rec)
    return records
def update_html(html_path, records, output_path=None):
    with open(html_path, "r", encoding="utf-8") as f:
        html = f.read()
    new_array = "const D=" + json.dumps(records, ensure_ascii=False, separators=(",", ":")) + ";"
    pattern = re.compile(r"const D=\[.*?\];", re.DOTALL)
    if not pattern.search(html):
        raise RuntimeError("Non ho trovato 'const D=[...]' nel file HTML.")
    new_html = pattern.sub(new_array, html, count=1)
    out = output_path or html_path
    with open(out, "w", encoding="utf-8") as f:
        f.write(new_html)
    print(f"Aggiornati {len(records)} record. File scritto in: {out}")
if __name__ == "__main__":
    if len(sys.argv) < 3:
        print("Uso: python genera_html.py dati.xlsx index.html")
        sys.exit(1)
    xlsx_path = sys.argv[1]
    html_path = sys.argv[2]
    recs = build_records(xlsx_path)
    if "--team-only" in sys.argv:
        # pagina pubblica: solo la media squadra, nessun dato individuale
        recs = [r for r in recs if r.get("PLAYER") == "Team AVG"]
    update_html(html_path, recs)
