"""
Sincronizza dal file Excel "Presenze e infortuni carpi 26-27" nelle schede dei giocatori su Firestore:
  - foglio "infortuni" -> players/<id>.infortuni
  - foglio "presenze"  -> players/<id>.presenze  (minuti giocati per partita, per la pagina Minutes)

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

def parse_presenze(xlsx):
    """Foglio 'presenze' -> lista di dict {player,d,c,o,m,s,x}. Colonne: GIOCATORE, DATA, COMPETIZIONE, SQUADRA,
    DURATA, IN CAMPO, SOSTITUZIONE. Corregge i refusi piu' comuni (ou->out, not/none->nothing)."""
    import openpyxl
    wb = openpyxl.load_workbook(xlsx, data_only=True)
    ws = next((wb[n] for n in wb.sheetnames if norm(n) in ("presenze", "presences", "minuti")), None)
    if ws is None:
        return []
    fix = {"ou": "out", "not": "nothing", "none": "nothing", "": "nothing"}
    out = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        c = list(row) + [None] * 7
        name = str(c[0] or "").strip()
        d = parse_date(c[1], season_start())
        if not name or not d:
            continue
        try:
            m = int(round(float(c[4]))) if c[4] not in (None, "") else 0
        except Exception:
            m = 0
        x = str(c[6] or "").strip().lower()
        out.append({"player": name, "d": d, "c": str(c[2] or "").strip().lower(), "o": str(c[3] or "").strip().lower(),
                    "m": max(m, 0), "s": str(c[5] or "").strip().lower(), "x": fix.get(x, x)})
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
    pres = parse_presenze(xlsx)
    if not rows and not pres:
        sys.exit("Nessuna riga letta dai fogli 'infortuni' e 'presenze': non modifico nulla.")
    firebase_admin.initialize_app(credentials.Certificate(json.loads(key)))
    db = firestore.client()
    docs = {d.id: d.to_dict() or {} for d in db.collection("players").stream()}
    players = [{"id": k, "cognome": v.get("cognome"), "nome": v.get("nome")} for k, v in docs.items()]
    cache, unmatched = {}, set()
    def pid_of(name):
        if name not in cache:
            cache[name] = match_player(name, players)
            if cache[name] is None:
                unmatched.add(name)
        return cache[name]
    by_pid, pres_by = {}, {}
    for r in rows:
        pid = pid_of(r["player"])
        if pid is not None:
            by_pid.setdefault(pid, []).append(r)
    for r in pres:
        pid = pid_of(r["player"])
        if pid is not None:
            pres_by.setdefault(pid, []).append({k: v for k, v in r.items() if k != "player"})
    for v in pres_by.values():
        v.sort(key=lambda r: (r["d"], r["c"], r["o"]))
    changed = 0
    for pid, p in docs.items():
        upd = {}
        if rows:
            has_xls = any(i.get("src") == "xls" for i in (p.get("infortuni") or []))
            if pid in by_pid or has_xls:
                new = merge(p.get("infortuni"), by_pid.get(pid, []))
                if new != (p.get("infortuni") or []):
                    upd["infortuni"] = new
        if pres and (pres_by.get(pid) or p.get("presenze")):
            if (pres_by.get(pid) or []) != (p.get("presenze") or []):
                upd["presenze"] = pres_by.get(pid, [])
        if upd:
            db.collection("players").document(pid).update(upd); changed += 1
    print(f"infortuni: {len(rows)} righe nel file, {sum(len(v) for v in by_pid.values())} collegate; "
          f"presenze: {len(pres)} righe nel file, {sum(len(v) for v in pres_by.values())} collegate; "
          f"{changed} schede aggiornate")
    if unmatched:
        print("ATTENZIONE - nomi senza scheda (controlla il cognome in Personal DB):", ", ".join(sorted(unmatched)))

if __name__ == "__main__":
    main(sys.argv[1])
