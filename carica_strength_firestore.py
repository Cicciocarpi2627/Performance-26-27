"""Carica i dati Strength su Firestore:
  - strengthFull (solo admin): dati completi per la dashboard staff
  - strengthData/<playerId> e strengthData/team: area giocatore (media squadra calcolata qui)
Uso: python carica_strength_firestore.py dati_forza.xlsx"""
import sys
from carica_gps_firestore import init_db, upload_full, upload_player_docs
from genera_strength import build_records

EX = ["Adductor Machine","Back Squat","Bulgarian Squat","Calf Raises","Deadlift","Front Squat",
      "Front e Reverse Lunge","Hip Thrust","Lateral Lunge","Romanian Deadlift (RDL)","SL Hip Thrust",
      "Single Leg Deadlift (SLDL)","TrapBar Deadlift","totale"]

def has_data(r):
    return r.get("PLAYER") not in (None, "Team AVG") and r.get("totale") is not None

def main(xlsx):
    db = init_db()
    allrows = build_records(xlsx)
    upload_full(db, "strengthFull", allrows)
    groups, buckets = {}, {}
    for r in allrows:
        if has_data(r):
            groups.setdefault(r["PLAYER"], []).append(r)
            buckets.setdefault((r["DATA"], r.get("AM/PM", "")), []).append(r)
    team = []
    for (d, ap), rs in sorted(buckets.items()):
        row = {"PLAYER": "Team AVG", "DATA": d, "AM/PM": ap, "WEEK": rs[0].get("WEEK")}
        for k in set(EX) | {k for r in rs for k in r if k in EX}:
            vals = [r[k] for r in rs if r.get(k) is not None]
            if vals:
                row[k] = round(sum(vals) / len(vals), 1)
        team.append(row)
    upload_player_docs(db, "strengthData", groups, team)

if __name__ == "__main__":
    main(sys.argv[1])
