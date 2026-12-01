"""
Carica i dati GPS su Firestore per l'area giocatore.
  - gpsData/team          -> righe 'Team AVG'
  - gpsData/<playerId>    -> righe del singolo giocatore (collegato per cognome alla scheda in 'players')
Uso (nel workflow):  python carica_gps_firestore.py dati.xlsx
Chiave: variabile d'ambiente FIREBASE_SERVICE_ACCOUNT (JSON, dai Secrets di GitHub).
Scrive solo i documenti cambiati. Non stampa mai la chiave.
"""
import sys, os, json, hashlib, unicodedata, datetime, gzip, base64
import firebase_admin
from firebase_admin import credentials, firestore
from genera_html import build_records

def norm(s):
    s = unicodedata.normalize("NFD", str(s or "").lower())
    return "".join(c for c in s if c.isalnum() and not unicodedata.combining(c))

def real(r):
    return r.get("MIN") is not None or r.get("D") is not None or r.get("TL") is not None

def upload_full(db, coll, records):
    """Dati completi per le dashboard staff: JSON compresso (gzip+base64) in blocchi. Leggibile solo dagli admin."""
    js = json.dumps(records, ensure_ascii=False, separators=(",", ":"))
    b64 = base64.b64encode(gzip.compress(js.encode(), 9)).decode()
    h = hashlib.sha1(b64.encode()).hexdigest()
    meta = db.collection(coll).document("_meta")
    cur = meta.get()
    if cur.exists and (cur.to_dict() or {}).get("hash") == h:
        print(f"{coll}: invariato"); return
    size = 700_000
    parts = [b64[i:i+size] for i in range(0, len(b64), size)] or [""]
    ids = []
    for i, part in enumerate(parts):
        did = f"p{i:03d}"; ids.append(did)
        db.collection(coll).document(did).set({"b64": part})
    for d in db.collection(coll).stream():
        if d.id.startswith("p") and d.id not in ids:
            d.reference.delete()
    meta.set({"hash": h, "chunks": len(parts), "rows": len(records),
              "updated": datetime.datetime.now(datetime.timezone.utc).isoformat()})
    print(f"{coll}: scritti {len(parts)} blocchi, {len(records)} righe")

def init_db():
    key = os.environ.get("FIREBASE_SERVICE_ACCOUNT", "").strip()
    if not key:
        sys.exit("ERRORE: secret FIREBASE_SERVICE_ACCOUNT mancante.")
    firebase_admin.initialize_app(credentials.Certificate(json.loads(key)))
    return firestore.client()

def main(xlsx):
    db = init_db()

    all_rows = build_records(xlsx)
    upload_full(db, "gpsFull", all_rows)   # dashboard staff (solo admin)
    rows = [r for r in all_rows if real(r)]
    groups = {}
    for r in rows:
        groups.setdefault(r.get("PLAYER"), []).append(r)
    team = groups.pop("Team AVG", None)
    upload_player_docs(db, "gpsData", groups, team)

def upload_player_docs(db, coll, groups, team_rows):
    """<coll>/team = righe media squadra; <coll>/<playerId> = righe del giocatore (collegato per cognome)."""
    by_surname = {}
    for d in db.collection("players").stream():
        p = d.to_dict() or {}
        by_surname.setdefault(norm(p.get("cognome")), []).append(d.id)

    def put(doc_id, payload_rows, label):
        js = json.dumps(payload_rows, ensure_ascii=False, separators=(",", ":"))
        h = hashlib.sha1(js.encode()).hexdigest()
        ref = db.collection(coll).document(doc_id)
        cur = ref.get()
        if cur.exists and (cur.to_dict() or {}).get("hash") == h:
            return False
        ref.set({"json": js, "hash": h, "nome": label,
                 "updated": datetime.datetime.now(datetime.timezone.utc).isoformat()})
        return True

    n_w = 0
    if team_rows:
        n_w += put("team", team_rows, "Team AVG")
    missing, ambiguous = [], []
    for name, rs in groups.items():
        ids = by_surname.get(norm(name), [])
        if not ids:
            missing.append(name); continue
        if len(ids) > 1:
            ambiguous.append(name); continue
        n_w += put(ids[0], rs, name)
    print(f"{coll}: documenti scritti: {n_w}")
    if missing:
        print("ATTENZIONE - nomi senza scheda (controlla il cognome in Personal DB):", ", ".join(sorted(missing)))
    if ambiguous:
        print("ATTENZIONE - cognome presente su piu' schede:", ", ".join(sorted(ambiguous)))

if __name__ == "__main__":
    main(sys.argv[1])
