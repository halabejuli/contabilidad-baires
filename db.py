import sqlite3
import os

DB_PATH = os.path.join(os.path.dirname(__file__), 'contabilidad.db')

def get_db():
    db = sqlite3.connect(DB_PATH)
    db.row_factory = sqlite3.Row
    return db
