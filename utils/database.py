import os
import sqlite3

DB_DIR = os.path.join(os.path.dirname(os.path.dirname(__file__)), "data")
DB_PATH = os.path.join(DB_DIR, "access.db")


def _get_connection():
    os.makedirs(DB_DIR, exist_ok=True)
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    return conn


def init_db():
    """Створює таблицю доступу, якщо її ще немає"""
    conn = _get_connection()
    try:
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS has_access (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                user_id INTEGER,
                user_name TEXT,
                UNIQUE(user_id),
                UNIQUE(user_name)
            )
            """
        )
        conn.commit()
    finally:
        conn.close()


def add_access(user_id: int | None = None, user_name: str | None = None) -> str:
    """
    Додає доступ користувачу за user_id та/або username.
    Повертає статус: 'ok' | 'exists' | 'invalid'
    """
    if user_id is None and not user_name:
        return "invalid"

    username = user_name.lstrip("@").lower() if user_name else None
    conn = _get_connection()
    try:
        if user_id is not None:
            row = conn.execute(
                "SELECT 1 FROM has_access WHERE user_id = ? LIMIT 1",
                (user_id,),
            ).fetchone()
            if row:
                return "exists"

        if username:
            row = conn.execute(
                "SELECT 1 FROM has_access WHERE lower(user_name) = ? LIMIT 1",
                (username,),
            ).fetchone()
            if row:
                return "exists"

        conn.execute(
            "INSERT INTO has_access (user_id, user_name) VALUES (?, ?)",
            (user_id, username),
        )
        conn.commit()
        return "ok"
    finally:
        conn.close()


def remove_access(user_id: int | None = None, user_name: str | None = None) -> bool:
    """Видаляє доступ за user_id або username. Повертає True, якщо щось видалено."""
    if user_id is None and not user_name:
        return False

    username = user_name.lstrip("@").lower() if user_name else None
    conn = _get_connection()
    try:
        if user_id is not None:
            cursor = conn.execute("DELETE FROM has_access WHERE user_id = ?", (user_id,))
            if cursor.rowcount > 0:
                conn.commit()
                return True

        if username:
            cursor = conn.execute(
                "DELETE FROM has_access WHERE lower(user_name) = ?",
                (username,),
            )
            if cursor.rowcount > 0:
                conn.commit()
                return True

        return False
    finally:
        conn.close()


def has_access(user_id: int, user_name: str | None = None) -> bool:
    """Перевіряє, чи є у користувача доступ (за ID або username)"""
    conn = _get_connection()
    try:
        row = conn.execute(
            "SELECT 1 FROM has_access WHERE user_id = ? LIMIT 1",
            (user_id,),
        ).fetchone()
        if row:
            return True

        if user_name:
            username = user_name.lstrip("@").lower()
            row = conn.execute(
                "SELECT 1 FROM has_access WHERE lower(user_name) = ? LIMIT 1",
                (username,),
            ).fetchone()
            if row:
                # Прив'язуємо user_id до запису з username
                conn.execute(
                    "UPDATE has_access SET user_id = ? WHERE lower(user_name) = ? AND user_id IS NULL",
                    (user_id, username),
                )
                conn.commit()
                return True

        return False
    finally:
        conn.close()


def get_all_access_users() -> list[dict]:
    """Повертає список користувачів з доступом"""
    conn = _get_connection()
    try:
        rows = conn.execute(
            "SELECT user_id, user_name FROM has_access ORDER BY id"
        ).fetchall()
        return [
            {
                "user_id": row["user_id"],
                "user_name": row["user_name"],
            }
            for row in rows
        ]
    finally:
        conn.close()
