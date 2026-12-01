"""Carica i dati Strength completi su Firestore (collection strengthFull, solo admin).
Uso: python carica_strength_firestore.py dati_forza.xlsx"""
import sys
from carica_gps_firestore import init_db, upload_full
from genera_strength import build_records
if __name__ == "__main__":
    upload_full(init_db(), "strengthFull", build_records(sys.argv[1]))
