from sqlalchemy import create_engine, text
from sqlalchemy.orm import sessionmaker
from sqlalchemy.exc import OperationalError
from models import Base

# ===== Параметры подключения к PostgreSQL =====
DB_USER = "user_isp231_16"
DB_PASSWORD = "266423496d70"          # ← ваш пароль
DB_HOST = "10.115.0.125"
DB_PORT = "5433"
DB_NAME = "museum_passes"

# URL для подключения к служебной БД postgres (нужна для CREATE DATABASE)
ADMIN_URL = f"postgresql+psycopg://{DB_USER}:{DB_PASSWORD}@{DB_HOST}:{DB_PORT}/postgres"
# URL для подключения к рабочей БД
DB_URL = f"postgresql+psycopg://{DB_USER}:{DB_PASSWORD}@{DB_HOST}:{DB_PORT}/{DB_NAME}"


def ensure_database():
    """Создаёт БД museum_passes, если её ещё нет."""
    admin_engine = create_engine(ADMIN_URL, isolation_level="AUTOCOMMIT")
    try:
        with admin_engine.connect() as conn:
            exists = conn.execute(
                text("SELECT 1 FROM pg_database WHERE datname = :name"),
                {"name": DB_NAME},
            ).scalar()
            if not exists:
                conn.execute(text(f'CREATE DATABASE "{DB_NAME}"'))
                print(f"База данных '{DB_NAME}' создана.")
            else:
                print(f"База данных '{DB_NAME}' уже существует.")
    finally:
        admin_engine.dispose()


class DatabaseManager:
    def __init__(self, db_url: str = DB_URL):
        ensure_database()                       # 1) создаём БД при необходимости
        self.engine = create_engine(db_url, echo=False)
        Base.metadata.create_all(bind=self.engine)   # 2) создаём таблицы
        self.SessionLocal = sessionmaker(
            autocommit=False, autoflush=False, bind=self.engine
        )

    def get_session(self):
        db = self.SessionLocal()
        try:
            yield db
        finally:
            db.close()