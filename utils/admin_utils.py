from config import administrators
from utils.database import has_access


def check_admin(user_id: int) -> bool:
    """Перевіряє, чи є користувач адміністратором (з config)"""
    return user_id in administrators


def check_access(user_id: int, user_name: str | None = None) -> bool:
    """
    Перевіряє доступ до функціоналу бота:
    адмін з config АБО користувач з виданим доступом
    """
    if check_admin(user_id):
        return True
    return has_access(user_id, user_name)
