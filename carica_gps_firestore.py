"""
Carica i dati GPS su Firestore per l'area giocatore.
  - gpsData/team          -> righe 'Team AVG'
  - gpsData/<playerId>    -> righe del singolo giocatore (collegato per cognome alla scheda in 'players')
Uso (nel workflow):  python carica_gps_firestore.py dati.xlsx
Chiave: variabile d'ambiente FIREBASE_SERVICE_ACCOUNT (JSON, dai Secrets di GitHub).
Scrive solo i documenti cambiati. Non stampa mai la chiave.
"""
import sys, os, json, hashlib, unicodedata, datetime
import firebase_admin
from firebase_admin import credentials, firestore
from genera_html import build_records

def norm(s):
    s = unicodedata.normalize("NFD", str(s or "").lower())
    return "".join(c for c in s if c.isalnum() and not unicodedata.combining(c))

def real(r):
    return r.get("MIN") is not None or r.get("D") is not None or r.get("TL") is not None

def main(xlsx):
    key = os.environ.get("FIREBASE_SERVICE_ACCOUNT", "").strip()
    if not key:
        sys.exit("ERRORE: secret FIREBASE_SERVICE_ACCOUNT mancante.")
    firebase_admin.initialize_app(credentials.Certificate(json.loads(key)))
    db = firestore.client()

    # cognome -> id scheda
    by_surname = {}
    for d in db.collection("players").stream():
        p = d.to_dict() or {}
        by_surname.setdefault(norm(p.get("cognome")), []).append(d.id)

    rows = [r for r in build_records(xlsx) if real(r)]
    groups = {}
    for r in rows:
        groups.setdefault(r.get("PLAYER"), []).append(r)

    def put(doc_id, payload_rows, label):
        js = json.dumps(payload_rows, ensure_ascii=False, separators=(",", ":"))
        h = hashlib.sha1(js.encode()).hexdigest()
        ref = db.collection("gpsData").document(doc_id)
        cur = ref.get()
        if cur.exists and (cur.to_dict() or {}).get("hash") == h:
            return False
        ref.set({"json": js, "hash": h, "nome": label,
                 "updated": datetime.datetime.now(datetime.timezone.utc).isoformat()})
        return True

    n_w = 0
    if "Team AVG" in groups:
        n_w += put("team", groups.pop("Team AVG"), "Team AVG")
    missing, ambiguous = [], []
    for name, rs in groups.items():
        ids = by_surname.get(norm(name), [])
        if not ids:
            missing.append(name); continue
        if len(ids) > 1:
            ambiguous.append(name); continue
        n_w += put(ids[0], rs, name)
    print(f"Documenti scritti: {n_w}")
    if missing:
        print("ATTENZIONE - nomi GPS senza scheda (controlla il cognome in Personal DB):", ", ".join(sorted(missing)))
    if ambiguous:
        print("ATTENZIONE - cognome presente su piu' schede:", ", ".join(sorted(ambiguous)))

if __name__ == "__main__":
    main(sys.argv[1])
