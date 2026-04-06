"""
Capa de acceso a base de datos para el proyecto CargueObligaciones.
Provee un context manager seguro y funciones reutilizables de consulta.
"""
import sqlite3
from contextlib import contextmanager

import pandas as pd

from config import DB_PATH


@contextmanager
def get_connection():
    """Context manager que abre y cierra la conexion automaticamente."""
    conn = sqlite3.connect(str(DB_PATH), timeout=10)
    conn.execute("PRAGMA journal_mode=WAL")
    try:
        yield conn
    finally:
        conn.close()


def obtener_datos(query, params=None):
    """Ejecuta un SELECT y retorna un DataFrame de pandas."""
    with get_connection() as conn:
        return pd.read_sql_query(query, conn, params=params)


def ejecutar(query, params=None):
    """Ejecuta un INSERT/UPDATE/DELETE y hace commit. Retorna lastrowid."""
    with get_connection() as conn:
        cursor = conn.cursor()
        cursor.execute(query, params or ())
        conn.commit()
        return cursor.lastrowid


def ejecutar_muchos(query, params_list):
    """Ejecuta multiples INSERT/UPDATE con executemany."""
    with get_connection() as conn:
        cursor = conn.cursor()
        cursor.executemany(query, params_list)
        conn.commit()
