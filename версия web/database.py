import os
from pathlib import Path
import psycopg2
from dotenv import load_dotenv
from psycopg2.extras import RealDictCursor

BASE_DIR = Path(__file__).resolve().parent
load_dotenv(BASE_DIR / ".env")

class Database:
    def __init__(self):
        required = ["DB_HOST", "DB_PORT", "DB_NAME", "DB_USER", "DB_PASSWORD"]
        missing = [key for key in required if not os.getenv(key)]
        if missing:
            raise RuntimeError("Не заполнены настройки .env: " + ", ".join(missing))
        self.connection = psycopg2.connect(
            host=os.getenv("DB_HOST"), port=os.getenv("DB_PORT"),
            dbname=os.getenv("DB_NAME"), user=os.getenv("DB_USER"),
            password=os.getenv("DB_PASSWORD"), connect_timeout=7
        )
    def __enter__(self): return self
    def __exit__(self, error_type, error_value, traceback):
        try:
            self.connection.commit() if error_type is None else self.connection.rollback()
        finally:
            self.connection.close()
    def execute(self, query, parameters=None):
        cursor = self.connection.cursor(cursor_factory=RealDictCursor)
        if parameters is None:
            cursor.execute(query)
        else:
            cursor.execute(query, parameters)
        return cursor

def get_connection(): return Database()
