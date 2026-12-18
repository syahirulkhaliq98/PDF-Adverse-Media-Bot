"""Dispatch queued PostgreSQL articles to their publication screenshot scripts."""

import asyncio
import importlib
import sys
import tempfile
import uuid
from pathlib import Path
from typing import Any, Dict, Optional, Tuple

PROJECT_ROOT = Path(__file__).resolve().parent
SCREENSHOT_SCRIPTS_DIR = PROJECT_ROOT / "Screenshot scripts"
sys.path.insert(0, str(SCREENSHOT_SCRIPTS_DIR))

from db_config import DB_CONFIG, DB_SCHEMA, DB_TABLE
from Generate_Screenshot_Tracking import export_tracking_report


PUBLICATION_MODULES = {
    "antara indonesia": "Antara",
    "borneo post": "Borneo_Post",
    "the borneo post": "Borneo_Post",
    "borneo post online": "Borneo_Post",
    "bisnis": "Bisnis",
    "cnbc indonesia": "CNBC_Indonesia",
    "daily express": "Daily_Express",
    "fmt": "FMT",
    "free malaysia today": "FMT",
    "channel news asia": "Channel_News_Asia",
    "berita harian": "Berita_Harian",
    "bharian": "Berita_Harian",
    "berita harian singapore": "Berita_Harian_Singapore",
    "harian metro": "Harian_Metro",
    "idn times": "IDN_Times",
    "jakarta globe": "Jakarta Globe",
    "kumparan": "Kumparan",
    "liputan": "Liputan6",
    "liputan6": "Liputan6",
    "new straits times": "NST",
    "okezone": "Okezone",
    "republika": "Republika",
    "the straits times singapore": "The_Straits_Times",
    "the star": "The_Star",
    "the edge": "The Edge",
    "the edge malaysia": "The Edge",
    "the sun": "The_Sun",
    "kompas indonesia": "Kompas"
}

BROWSER_MANAGER_MODULES = {
    "Antara",
    "Bisnis",
    "CNBC_Indonesia",
    "IDN_Times",
    "The_Sun",
    "Kompas"
}


def qualified_table(sql: Any, schema: str, table: str) -> Any:
    return sql.Identifier(schema, table)


def load_pending_rows(connection: Any) -> list:
    from psycopg.rows import dict_row
    from psycopg import sql

    query = sql.SQL(
        'SELECT ctid::text AS _row_ctid, {publication}, {links}, {title}, {date}, {status} '
        'FROM {table} WHERE {status} IN (1, -1) '
        'ORDER BY {created}, ctid'
    ).format(
        publication=sql.Identifier("Publication"),
        links=sql.Identifier("Links"),
        title=sql.Identifier("Title"),
        date=sql.Identifier("Date"),
        status=sql.Identifier("Status"),
        table=qualified_table(sql, DB_SCHEMA, DB_TABLE),
        created=sql.Identifier("created_dt"),
    )
    with connection.cursor(row_factory=dict_row) as cursor:
        cursor.execute(query)
        return cursor.fetchall()


def update_status(
    connection: Any,
    row_ctid: str,
    status: int,
    screenshot_uuid: Optional[uuid.UUID] = None,
) -> None:
    from psycopg import sql

    if screenshot_uuid is None:
        query = sql.SQL(
            "UPDATE {table} SET {status} = %s "
            "WHERE ctid = %s::tid AND {status} IN (1, -1)"
        ).format(
            table=qualified_table(sql, DB_SCHEMA, DB_TABLE),
            status=sql.Identifier("Status"),
        )
        parameters = (status, row_ctid)
    else:
        query = sql.SQL(
            "UPDATE {table} SET {status} = %s, {pdf_uuid} = %s "
            "WHERE ctid = %s::tid AND {status} IN (1, -1)"
        ).format(
            table=qualified_table(sql, DB_SCHEMA, DB_TABLE),
            status=sql.Identifier("Status"),
            pdf_uuid=sql.Identifier("pdf_uuid"),
        )
        parameters = (status, screenshot_uuid, row_ctid)

    with connection.cursor() as cursor:
        cursor.execute(query, parameters)
        if cursor.rowcount != 1:
            raise RuntimeError(
                f"Expected to update one row for ctid={row_ctid}; "
                f"updated {cursor.rowcount}."
            )


def get_metadata(row: Dict[str, Any]) -> Dict[str, Any]:
    article_date = row["Date"]
    if article_date is not None and hasattr(article_date, "isoformat"):
        article_date = article_date.isoformat()

    return {
        "publication": row["Publication"],
        "url": row["Links"],
        "title": row["Title"],
        "date": article_date,
    }


def resolve_pdf_path(module: Any, path_value: Any) -> Path:
    pdf_path = Path(path_value)
    if not pdf_path.is_absolute():
        pdf_path = Path(module.__file__).resolve().parent / pdf_path
    return pdf_path


async def capture_article(
    module: Any,
    metadata: Dict[str, Any],
) -> Tuple[bool, str, Optional[uuid.UUID]]:
    output_root = Path(module.OUTPUT_ROOT)
    if not output_root.is_absolute():
        output_root = Path(module.__file__).resolve().parent / output_root
    output_root.mkdir(parents=True, exist_ok=True)
    module.OUTPUT_ROOT = output_root

    if module.__name__ == "Daily_Express":
        with tempfile.TemporaryDirectory(prefix="postgres_", dir=str(output_root)) as temp_dir:
            result = await module.capture_one_article(metadata, Path(temp_dir), 1, 1)
    elif module.__name__ in BROWSER_MANAGER_MODULES:
        browser_manager = module.BrowserManager()
        await browser_manager.start()
        try:
            result = await module.capture_one_article(metadata, browser_manager)
        finally:
            await browser_manager.close()
    else:
        result = await module.capture_one_article(metadata)

    if not isinstance(result, tuple) or len(result) < 2:
        raise RuntimeError(f"{module.__name__} returned an invalid capture result: {result!r}")

    succeeded, detail = result[0], result[1]
    if not succeeded:
        return False, str(detail), None
    if not isinstance(detail, (str, Path)):
        raise RuntimeError(f"{module.__name__} did not return a PDF path: {detail!r}")

    pdf_path = resolve_pdf_path(module, detail)
    if not pdf_path.is_file():
        raise FileNotFoundError(f"Capture reported success but PDF was not found: {pdf_path}")
    with pdf_path.open("rb") as pdf_file:
        if pdf_file.read(5) != b"%PDF-":
            raise RuntimeError(f"Capture output is not a valid PDF: {pdf_path}")

    try:
        screenshot_uuid = uuid.UUID(pdf_path.stem)
    except ValueError as error:
        raise RuntimeError(
            f"PDF filename must use a UUID as its name: {pdf_path.name}"
        ) from error

    return True, str(pdf_path), screenshot_uuid


async def process_rows(connection: Any, rows: list) -> None:
    total = len(rows)
    for index, row in enumerate(rows, start=1):
        metadata = get_metadata(row)
        row_ctid = row["_row_ctid"]
        publication = metadata["publication"]
        module_name = PUBLICATION_MODULES.get(str(publication or "").strip().casefold())
        print(f"[{index}/{total}] {publication}: {metadata['url']}")

        if module_name is None:
            reason = f"No screenshot script configured for publication {publication!r}"
            print(f"  FAILED: {reason}")
            update_status(connection, row_ctid, -1)
            continue

        try:
            module = importlib.import_module(module_name)
            success, result, screenshot_uuid = await capture_article(module, metadata)
        except Exception as error:
            print(f"  FAILED: {type(error).__name__}: {error}")
            update_status(connection, row_ctid, -1)
            continue

        if success:
            if screenshot_uuid is None:
                raise RuntimeError("Successful capture did not provide a screenshot UUID.")
            update_status(connection, row_ctid, 2, screenshot_uuid)
            print(f"  DONE: {result} (pdf_uuid={screenshot_uuid})")
        else:
            update_status(connection, row_ctid, -1)
            print(f"  FAILED: {result}")


async def main() -> None:
    try:
        import psycopg
    except ImportError as error:
        raise RuntimeError(
            "PostgreSQL driver is missing. Install dependencies with "
            "'python -m pip install -r requirements.txt'."
        ) from error

    with psycopg.connect(**DB_CONFIG) as connection:
        connection.autocommit = True
        rows = load_pending_rows(connection)
        if not rows:
            print("No rows with Status 1 or -1. Nothing to process.")
            export_tracking_report(connection)
            return

        print(f"Found {len(rows)} row(s) to process.")
        await process_rows(connection, rows)
        export_tracking_report(connection)


if __name__ == "__main__":
    asyncio.run(main())