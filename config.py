import os
from datetime import timedelta

from dotenv import load_dotenv

# Загружаем .env из корня проекта (если файла нет — просто пропускаем)
load_dotenv()


def _require(name: str) -> str:
    """Возвращает обязательную переменную окружения или падает с понятной ошибкой."""
    value = os.environ.get(name)
    if not value:
        raise RuntimeError(
            f'Переменная окружения {name} не задана. '
            f'Скопируйте .env.example в .env и заполните значения.'
        )
    return value


class Config:
    # === СЕКРЕТЫ (обязательные, без дефолтов) ===
    SECRET_KEY = _require('SECRET_KEY')
    ADMIN_PASSWORD = _require('ADMIN_PASSWORD')

    # === ОПЦИОНАЛЬНЫЕ НАСТРОЙКИ С БЕЗОПАСНЫМИ ДЕФОЛТАМИ ===
    SQLALCHEMY_DATABASE_URI = os.environ.get(
        'SQLALCHEMY_DATABASE_URI', 'sqlite:///tournament.db'
    )
    SQLALCHEMY_TRACK_MODIFICATIONS = False
    UPLOAD_FOLDER = os.environ.get('UPLOAD_FOLDER', 'uploads')
    MAX_CONTENT_LENGTH = 10 * 1024 * 1024
    PERMANENT_SESSION_LIFETIME = timedelta(hours=8)

    # Debug: строго из env, по умолчанию выключен
    DEBUG = os.environ.get('FLASK_DEBUG', '0') == '1'

    # Яндекс.Метрика (опционально)
    YANDEX_METRIKA_TOKEN = os.environ.get('YANDEX_METRIKA_TOKEN', '')
    YANDEX_METRIKA_COUNTER_ID = os.environ.get('YANDEX_METRIKA_COUNTER_ID', '')

    # Проверка пароля админа: минимум 8 символов, иначе — ошибка на старте
    @classmethod
    def validate(cls):
        if len(cls.ADMIN_PASSWORD) < 8:
            raise RuntimeError(
                'ADMIN_PASSWORD должен быть не короче 8 символов. '
                'Задайте надёжный пароль в .env'
            )
        if cls.ADMIN_PASSWORD in ('123456', 'password', 'admin', 'qwerty'):
            raise RuntimeError(
                'ADMIN_PASSWORD слишком простой. Задайте надёжный пароль в .env'
            )


Config.validate()