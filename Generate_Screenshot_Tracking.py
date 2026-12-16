"""Export successfully captured article links and PDF UUIDs to Excel."""

from pathlib import Path
from typing import Any, Optional

from openpyxl import Workbook
from openpyxl.styles import Font

from db_config import DB_CONFIG, DB_SCHEMA, DB_TABLE


PROJECT_ROOT = Path(__file__).resolve().parent
REPORT_PATH = PROJECT_ROOT / "Screenshot_Tracking.xlsx"


def export_tracking_report(
    connection: Any,
    output_path: Optional[Path] = None,
) -> Path:
    """Write all successful screenshot records to the tracking workbook."""
    from psycopg import sql

    query = sql.SQL(
        'SELECT {links}, {pdf_uuid} FROM {table} '
        'WHERE {status} = 2 AND {pdf_uuid} IS NOT NULL '
        'ORDER BY {created}, ctid'
    ).format(
        links=sql.Identifier("Links"),
        pdf_uuid=sql.Identifier("pdf_uuid"),
        table=sql.Identifier(DB_SCHEMA, DB_TABLE),
        status=sql.Identifier("Status"),
        created=sql.Identifier("created_dt"),
    )
    with connection.cursor() as cursor:
        cursor.execute(query)
        rows = cursor.fetchall()

    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "Screenshot Tracking"
    worksheet.append(["Links", "pdf_uuid"])
    worksheet["A1"].font = Font(bold=True)
    worksheet["B1"].font = Font(bold=True)
    worksheet.freeze_panes = "A2"

    for link, pdf_uuid in rows:
        worksheet.append([link, str(pdf_uuid)])

    worksheet.auto_filter.ref = f"A1:B{len(rows) + 1}"
    worksheet.column_dimensions["A"].width = 90
    worksheet.column_dimensions["B"].width = 40

    path = Path(output_path) if output_path is not None else REPORT_PATH
    path.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(path)
    print(f"Tracking Excel saved: {path} ({len(rows)} successful row(s))")
    return path


def main() -> None:
    try:
        import psycopg
    except ImportError as error:
        raise RuntimeError(
            "PostgreSQL driver is missing. Install dependencies with "
            "'python -m pip install -r requirements.txt'."
        ) from error

    with psycopg.connect(**DB_CONFIG) as connection:
        export_tracking_report(connection)


if __name__ == "__main__":
    main()
