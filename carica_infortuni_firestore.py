"""
Sincronizza gli infortuni dal file Excel "Presenze e infortuni carpi 26-27" (foglio "infortuni")
nelle schede dei giocatori su Firestore (campo players/<id>.infortuni).

Uso (nel workflow):  python carica_infortuni_firestore.py infortuni.xlsx
Chiave: variabile d'ambiente FIREBASE_SERVICE_ACCOUNT (JSON, dai Secrets di GitHub). Non viene mai stampata.

Regole:
  - il file Excel e' la fonte: le righe importate da qui hanno src="xls" e vengono sostituite ad ogni esecuzione
    (se togli/modifichi una riga nel file, cambia anche nel profilo);
  - gli infortuni inseriti a mano nel database (senza src="xls") restano, tranne i doppioni
    di vecchie importazioni (stesso giocatore e stessa data di inizio di una riga del file);
  - se il foglio non si legge o non contiene righe, non viene toccato nulla.
"""
import sys, os, json, re, unicodedata, datetime

COLS = ["player", "dataInizio", "dataFine", "durata", "infortunio", "descrizione", "tipologia",
        "regione", "muscolo", "evento", "recidiva", "contatto", "amichevoliOut", "ufficialiOut"]
MONTHS = {"gen": 1, "feb": 2, "mar": 3, "apr": 4, "mag": 5, "giu": 6, "lug": 7, "ago": 8, "set": 9, "ott": 10,
          "nov": 11, "dic": 12, "jan": 1, "may": 5, "jun": 6, "jul": 7, "aug": 8, "sep": 9, "oct": 10, "dec": 12}

def norm(s):
    s = unicodedata.normalize("NFD", str(s or "").lower())
    return "".join(c for c in s if c.isalnum() and not unicodedata.combining(c))

def season_start(today=None):
    t = today or datetime.date.today()
    return t.year if t.month >= 7 else t.year - 1

def parse_date(v, ss):
    if v is None or v == "":
        return ""
    if isinstance(v, datetime.datetime):
        return v.date().isoformat()
    if isinstance(v, datetime.date):
        return v.isoformat()
    if isinstance(v, (int, float)) and 20000 < v < 80000:  # seriale Excel
        return (datetime.date(1899, 12, 30) + datetime.timedelta(days=int(v))).isoformat()
    s = str(v).strip()
    m = re.match(r"^(\d{4})-(\d{1,2})-(\d{1,2})", s)
    if m:
        return "%s-%02d-%02d" % (m.group(1), int(m.group(2)), int(m.group(3)))
    def fy(y, mo):
        if y:
            return 2000 + y if y < 100 else y
        return ss if mo >= 7 else ss + 1
    m = re.match(r"^(\d{1,2})[/.](\d{1,2})(?:[/.](\d{2,4}))?$", s)
    if m:
        mo = int(m.group(2)); y = fy(int(m.group(3)) if m.group(3) else 0, mo)
        return "%d-%02d-%02d" % (y, mo, int(m.group(1)))
    m = re.match(r"^(\d{1,2})[\s\-]([A-Za-zà-ù]{3})[A-Za-z.]*(?:[\s\-](\d{2,4}))?$", s)
    if m:
        mo = MONTHS.get(norm(m.group(2)))
        if mo:
            y = fy(int(m.group(3)) if m.group(3) else 0, mo)
            return "%d-%02d-%02d" % (y, mo, int(m.group(1)))
    return ""

def yn(v):
    return "si" if re.match(r"^(si|s|yes|y|true|1)$", norm(v)) else "no"

def num(v):
    try:
        return str(int(float(str(v).replace(",", "."))))
    except Exception:
        return "0"

def days(a, b):
    try:
        d = (datetime.date.fromisoformat(b) - datetime.date.fromisoformat(a)).days
        return str(d) if d >= 0 else ""
    except Exception:
        return ""

def parse_rows(xlsx, ss=None):
    """Legge il foglio 'infortuni' -> lista di dict (con 'player' = nome grezzo)."""
    import openpyxl
    ss = ss or season_start()
    wb = openpyxl.load_workbook(xlsx, data_only=True)
    ws = None
    for n in wb.sheetnames:
        if norm(n) in ("infortuni", "injuries", "injury"):
            ws = wb[n]; break
    if ws is None:
        for n in wb.sheetnames:
            if "infortun" in norm(n):
                ws = wb[n]; break
    if ws is None:
        raise SystemExit("ERRORE: foglio 'infortuni' non trovato. Fogli presenti: " + ", ".join(wb.sheetnames))
    out = []
    for row in ws.iter_rows(values_only=True):
        c = list(row) + [None] * (len(COLS) - len(row))
        name = str(c[0] or "").strip()
        if not name or norm(name) in ("player", "giocatore", "giocatori", "nome", "name"):
            continue
        r = {k: c[i] for i, k in enumerate(COLS)}
        di, df = parse_date(r["dataInizio"], ss), parse_date(r["dataFine"], ss)
        if not di and not str(r["infortunio"] or "").strip():
            continue  # riga vuota o di intestazione/totali
        out.append({
            "player": name, "dataInizio": di, "dataFine": df, "durata": days(di, df),
            "infortunio": str(r["infortunio"] or "").strip(), "descrizione": str(r["descrizione"] or "").strip(),
            "tipologia": str(r["tipologia"] or "").strip().lower(), "regione": str(r["regione"] or "").strip(),
            "muscolo": str(r["muscolo"] or "").strip(), "evento": str(r["evento"] or "").strip().lower(),
            "recidiva": yn(r["recidiva"]), "contatto": yn(r["contatto"]),
            "amichevoliOut": num(r["amichevoliOut"]), "ufficialiOut": num(r["ufficialiOut"]),
        })
    return out

def match_player(name, players):
    """players: lista di dict con id, cognome, nome. Ritorna id o None."""
    n = norm(name)
    if not n:
        return None
    c = [p for p in players if norm(p.get("cognome")) == n]
    if len(c) == 1:
        return c[0]["id"]
    if not c:
        c = [p for p in players if n in (norm(str(p.get("cognome", "")) + str(p.get("nome", ""))),
                                         norm(str(p.get("nome", "")) + str(p.get("cognome", ""))))
             or norm(p.get("cognome")).startswith(n) or n.startswith(norm(p.get("cognome")))]
    return c[0]["id"] if len(c) == 1 else None

def merge(existing, xls_rows):
    """existing = p['infortuni'] attuale; xls_rows = righe del file per questo giocatore."""
    starts = {r["dataInizio"] for r in xls_rows if r["dataInizio"]}
    keep = [i for i in (existing or []) if i.get("src") != "xls" and i.get("dataInizio") not in starts]
    new = [{k: v for k, v in r.items() if k != "player"} | {"src": "xls"} for r in xls_rows]
    return keep + new

def main(xlsx):
    import firebase_admin
    from firebase_admin import credentials, firestore
    key = os.environ.get("FIREBASE_SERVICE_ACCOUNT", "").strip()
    if not key:
        sys.exit("ERRORE: secret FIREBASE_SERVICE_ACCOUNT mancante.")
    rows = parse_rows(xlsx)
    if not rows:
        sys.exit("Nessuna riga letta dal foglio 'infortuni': non modifico nulla.")
    firebase_admin.initialize_app(credentials.Certificate(json.loads(key)))
    db = firestore.client()
    docs = {d.id: d.to_dict() or {} for d in db.collection("players").stream()}
    players = [{"id": k, "cognome": v.get("cognome"), "nome": v.get("nome")} for k, v in docs.items()]
    by_pid, unmatched = {}, set()
    for r in rows:
        pid = match_player(r["player"], players)
        if pid is None:
            unmatched.add(r["player"]); continue
        by_pid.setdefault(pid, []).append(r)
    changed = 0
    for pid, p in docs.items():
        has_xls = any(i.get("src") == "xls" for i in (p.get("infortuni") or []))
        if pid not in by_pid and not has_xls:
            continue
        new = merge(p.get("infortuni"), by_pid.get(pid, []))
        if new != (p.get("infortuni") or []):
            db.collection("players").document(pid).update({"infortuni": new}); changed += 1
    print(f"infortuni: {len(rows)} righe nel file, {sum(len(v) for v in by_pid.values())} collegate, "
          f"{changed} schede aggiornate")
    if unmatched:
        print("ATTENZIONE - nomi senza scheda (controlla il cognome in Personal DB):", ", ".join(sorted(unmatched)))

if __name__ == "__main__":
    main(sys.argv[1])
