import sqlite3

DB_PATH = "gastos.db"

def conectar():
    return sqlite3.connect(DB_PATH)

def criar_tabela():
    with conectar() as conn:
        conn.execute("""
            CREATE TABLE IF NOT EXISTS lancamentos (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                aba TEXT NOT NULL,
                data TEXT NOT NULL,
                descricao TEXT NOT NULL,
                categoria TEXT NOT NULL,
                tipo TEXT NOT NULL,
                valor REAL NOT NULL,
                parcela TEXT DEFAULT '1/1'
            )
        """)
        conn.commit()
