"""PostgreSQL connection and table settings for the screenshot runner."""

import os


DB_CONFIG = {
    "host": os.getenv("SCREENSHOT_DB_HOST", "localhost"),
    "port": int(os.getenv("SCREENSHOT_DB_PORT", "5432")),
    "dbname": os.getenv("SCREENSHOT_DB_NAME", "postgres"),
    "user": os.getenv("SCREENSHOT_DB_USER", "postgres"),
    "password": os.getenv("SCREENSHOT_DB_PASSWORD", ""),
}

DB_SCHEMA = os.getenv("SCREENSHOT_DB_SCHEMA", "public")
DB_TABLE = os.getenv("SCREENSHOT_DB_TABLE", "screenshot_table_test")
