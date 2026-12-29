# PostgreSQL Article Screenshot Workflow

## 1. Purpose and scope

[`Sorter.py`](./Sorter.py) is the entry point for processing rows in the PostgreSQL
table configured in [`db_config.py`](./db_config.py). It processes rows in
`Status` phases `1`, `-1`, then `0`, dispatches each row to the screenshot code
for its publication, validates the resulting PDF, and records the final status.

The source-specific scripts are in [`Screenshot scripts/`](./Screenshot%20scripts).
The sorter calls their `capture_one_article` functions directly. It does not
call their standalone `main()` functions, so the Excel input and per-script
SQLite queue/report workflows are not used in this DB workflow. Those existing
standalone workflows have been left in place.

After processing, the sorter writes or refreshes
[`Screenshot_Tracking.xlsx`](./Screenshot_Tracking.xlsx) with the `Links` and
`pdf_uuid` for every successfully captured row (`Status = 2`). The export is
also available on its own through
[`Generate_Screenshot_Tracking.py`](./Generate_Screenshot_Tracking.py).

## 2. Database expectations

The default target is `public.screenshot_table_test`. The sorter expects the
following columns:

| Column | Expected value/use |
| --- | --- |
| `Publication` | Publication name used to select the screenshot script |
| `Links` | Article URL passed to the screenshot script |
| `Title` | Article title passed to the screenshot script |
| `Date` | Article date passed to the screenshot script |
| `pdf_uuid` | UUID taken from the successful PDF filename; links the article row to its PDF |
| `New Links` | `foto.bisnis.com` fallback URL attempted after an original Bisnis URL returns 404 |
| `Status` | Integer queue state: `1` first pass, `-1` retry pass, `0` last retry stage (also used when both Bisnis URLs return 404), `3` in progress, `2` complete |
| `created_dt` | Used to order rows; not otherwise processed |

`pdf_uuid` may be NULL before capture. It is an output identifier, not the
locator used to update the row. `Links` must uniquely identify each row because
the sorter uses it to claim and update work. Claims and final updates check that
exactly one row was affected; a duplicate link stops the claim transaction.

PostgreSQL identifiers are quoted by the sorter. This is significant for
mixed-case column names such as `"Publication"`, `"Links"`, `"Title"`, `"Date"`,
and `"Status"`. The configured schema and table name are composed as SQL
identifiers rather than interpolated as raw SQL.

The sorter runs three queue phases in order: status `1`, then `-1`, then `0`.
Each phase finishes before the next begins. During a phase, candidate selection
is equivalent to:

```sql
SELECT "Publication", "Links", "Title", "Date", "Status"
FROM public.screenshot_table_test
WHERE "Status" = %s
  AND NOT ("Links"::text = ANY(%s::text[]))
ORDER BY "created_dt", "Links"
LIMIT 1
FOR UPDATE SKIP LOCKED;
```

The first parameter is the phase status; the second is the set of links already
attempted in that phase. Each worker locks one available row, changes its status
to `3`, then commits that short transaction before starting capture.
`SKIP LOCKED` lets other workers or sorter instances claim different rows
rather than wait for the claimed row. Status updates match the unique `Links`
value and require the row to still be in status `3`. Each claim and final update
is its own transaction; no database lock is held during browser capture.

## 3. Publication dispatch

Publication matching strips surrounding whitespace and ignores letter case.
The configured mapping is:

| `Publication` value | Script |
| --- | --- |
| Antara Indonesia | [`Antara.py`](./Screenshot%20scripts/Antara.py) |
| Borneo Post | [`Borneo_Post.py`](./Screenshot%20scripts/Borneo_Post.py) |
| Bisnis | [`Bisnis.py`](./Screenshot%20scripts/Bisnis.py) |
| CNBC Indonesia | [`CNBC_Indonesia.py`](./Screenshot%20scripts/CNBC_Indonesia.py) |
| Daily Express | [`Daily_Express.py`](./Screenshot%20scripts/Daily_Express.py) |
| FMT / Free Malaysia Today | [`FMT.py`](./Screenshot%20scripts/FMT.py) |
| Channel NewsAsia | [`Channel_News_Asia.py`](./Screenshot%20scripts/Channel_News_Asia.py) |
| Berita Harian | [`Berita_Harian.py`](./Screenshot%20scripts/Berita_Harian.py) |
| Berita Harian Singapore | [`Berita_Harian_Singapore.py`](./Screenshot%20scripts/Berita_Harian_Singapore.py) |
| Harian Metro | [`Harian_Metro.py`](./Screenshot%20scripts/Harian_Metro.py) |
| IDN Times | [`IDN_Times.py`](./Screenshot%20scripts/IDN_Times.py) |
| Jakarta Globe | [`Jakarta Globe.py`](./Screenshot%20scripts/Jakarta%20Globe.py) |
| Kumparan | [`Kumparan.py`](./Screenshot%20scripts/Kumparan.py) |
| Liputan / Liputan6 | [`Liputan6.py`](./Screenshot%20scripts/Liputan6.py) |
| Okezone | [`Okezone.py`](./Screenshot%20scripts/Okezone.py) |
| Republika | [`Republika.py`](./Screenshot%20scripts/Republika.py) |
| News Straits Times | [`NST.py`](./Screenshot%20scripts/NST.py) |
| The Straits Times | [`The_Straits_Times.py`](./Screenshot%20scripts/The_Straits_Times.py) |
| The Star | [`The_Star.py`](./Screenshot%20scripts/The_Star.py) |
| The Edge / The Edge Malaysia | [`The Edge.py`](./Screenshot%20scripts/The%20Edge.py) |
| The Sun | [`The_Sun.py`](./Screenshot%20scripts/The_Sun.py) |

No fuzzy matching or aliasing is performed. If a publication value is not in
this list, the sorter logs the unsupported value, sets that row's status to
the next failure status for its current phase, and continues to the next row.

## 4. Per-row processing

For each selected row, the sorter:

1. In each queue phase (`1`, `-1`, then `0`), claims one matching row by
   changing its status to `3` in a short transaction. Concurrent workers skip
   rows already locked or claimed.
2. Converts the row to the metadata shape expected by the capture functions:
   `url` from `Links`, `publication` from `Publication`, `title` from `Title`,
   and `date` from `Date`. Date values with an `isoformat()` method are converted
   to ISO text.
3. Imports only the source script needed for that publication.
4. Ensures the script's output directory exists. Relative output directories
   are resolved relative to the source script file.
5. Calls that module's `capture_one_article` function with the database
   metadata. The sorter does not call `process_url`, since those functions also
   update the scripts' separate SQLite trackers.
6. Interprets the capture result. A reported success is accepted only if the
   returned path exists as a file and starts with the PDF signature `%PDF-`.
7. Updates the matching PostgreSQL row, only if its status remains `3`:
   - Valid PDF: parse the PDF filename stem as a UUID, then set `pdf_uuid` to
     that UUID and `Status` to `2`.
   - When a Bisnis fallback is attempted, store its `foto.bisnis.com` URL in
     `New Links`. On successful capture, the PDF header shows the original URL
     followed by `(Updated Link: <new URL>)`.
   - Both the original Bisnis URL and its `foto.bisnis.com` fallback return
     404: set `Status` to `0`.
   - Other failure in the status `1` phase sets `Status` to `-1`; failure in
     the `-1` phase sets it to `0`. A failed status `0` attempt remains `0`.

The sorter runs three workers concurrently within each phase. A row can be
attempted at most once per phase per sorter run, so a failed status `0` row
remains queued for a future run rather than being retried repeatedly in the
same run. Status `3` keeps an article from being selected by another worker
while its capture is in progress.

There is no automatic expiry for status `3`: if the sorter exits unexpectedly,
those rows remain claimed. After confirming that no sorter workers are still
running and checking whether any PDF was already produced, manually return
stale claims to the queue:

```sql
UPDATE public.screenshot_table_test
SET "Status" = 1
WHERE "Status" = 3;
```

Statuses `1`, `-1`, and `0` are eligible in their respective phases, so
resetting stale claims to `1` is sufficient.

The generated PDF name is a UUID plus the `.pdf` extension. On success, the
same UUID (without the extension) is saved in `pdf_uuid`, tying the database
row to the screenshot filename. The full PDF path is printed but is not stored
in PostgreSQL; the table has no PDF-path column in the configured workflow.
On a failed capture, the sorter advances the status according to the current
phase and leaves any existing `pdf_uuid` unchanged because no new successful
screenshot UUID is available.

## 5. Capture implementation differences

All mapped functions receive the database URL, title, publication, and date in
the metadata dictionary. Their capture implementations differ slightly:

- Antara, Bisnis, CNBC Indonesia, IDN Times, and The Sun use their
  `BrowserManager`. The sorter starts and closes that manager for each article.
- Daily Express receives a temporary working directory and the per-run values
  `1` and `1` for its index and total arguments. The temporary directory is
  removed when the capture call finishes.
- Berita Harian Singapore, FMT, Harian Metro, News Straits Times, and The Star
  launch/manage Playwright from their own capture functions.
- Channel NewsAsia waits for the article title and text, then captures the
  article container while excluding ads, games, and related-story modules.
- The Straits Times waits for its article headline and content, then captures
  the article while excluding inserted ad and related-story modules.
- The Edge Malaysia waits for the rendered headline and article paragraphs,
  falls back to the page's headline metadata if the title slot remains empty,
  and captures the article container containing both title and body.
- Jakarta Globe waits for its `#article-page` headline and `.body-content`
  paragraphs, then captures the article while removing inline ads and related
  story blocks.
- Kumparan captures the title cover and `#content-wrapper` article paragraphs
  from the page's initial position before slicing the image into PDF pages.
- Liputan6 captures `article.main` from the page's initial position, including
  the headline, article media, and paragraphs, before slicing it into PDF pages.
- Okezone captures `section.section.article`, including its headline and article
  paragraphs, while removing inline ads, related-story modules, and embedded
  video before slicing it into PDF pages.
- Republika captures `#detail .main-content__left` from the page's initial
  position, preserving the headline and article paragraphs while removing
  inline ads and related-content blocks before slicing it into PDF pages.
- Berita Harian Singapore confirms the visible headline and article body, scrolls
  to trigger lazy-loaded media, and waits for article images before capture.
- Berita Harian confirms the visible headline and article body, then captures
  the `.page-wrapper` container, including the headline, byline, and article
  media.
- Bisnis uses the browser's native user agent. If Cloudflare returns a managed
  challenge, the visible browser waits up to two minutes for an operator to
  complete verification; the script does not solve or bypass challenges.
- Borneo Post waits for the `article.post` headline and `.post-content`
  article text, then captures the article container. HTTP 403 responses stop
  retries and are reported as a possible site security/CAPTCHA challenge. To
  open a visible browser for a person to complete verification, set
  `BORNEO_POST_HEADLESS=0`; the script does not solve or bypass challenges.
- The standalone Borneo Post script reads
  `Screenshot scripts/Borneo_Post_Links.xlsx` and tracks its local queue in
  `Borneo_Post_screenshot_tracker.db`; the sorter does not use either file.
- The standalone The Edge Malaysia script reads
  `Screenshot scripts/The_Edge_Links.xlsx` and tracks its local queue in
  `The_Edge_screenshot_tracker.db`; the sorter does not use either file.
- The standalone Jakarta Globe script reads
  `Screenshot scripts/Jakarta_Globe_Links.xlsx` and tracks its local queue in
  `Jakarta_Globe_screenshot_tracker.db`; the sorter does not use either file.
- The standalone Kumparan script reads
  `Screenshot scripts/Kumparan_Links.xlsx` and tracks its local queue in
  `Kumparan_screenshot_tracker.db`; the sorter does not use either file.
- The standalone Liputan6 script reads
  `Screenshot scripts/Liputan6_Links.xlsx` and tracks its local queue in
  `Liputan6_screenshot_tracker.db`; the sorter does not use either file.
- The standalone Okezone script reads
  `Screenshot scripts/Okezone_Links.xlsx` and tracks its local queue in
  `Okezone_screenshot_tracker.db`; the sorter does not use either file.
- The standalone Republika script reads
  `Screenshot scripts/Republika_Links.xlsx` and tracks its local queue in
  `Republika_screenshot_tracker.db`; the sorter does not use either file.
- The standalone Berita Harian script reads
  `Screenshot scripts/Berita_Harian_Links.xlsx` and tracks its local queue in
  `Berita_Harian_screenshot_tracker.db`; the sorter does not use either file.
- The standalone Berita Harian Singapore script reads
  `Screenshot scripts/Berita_Harian_Singapore_Links.xlsx` and tracks its local
  queue in `Berita_Harian_Singapore_screenshot_tracker.db`; the sorter does not
  use either file.
- The standalone Channel NewsAsia script reads
  `Screenshot scripts/Channel_News_Asia_Links.xlsx` and tracks its local queue
  in `Channel_News_Asia_screenshot_tracker.db`; the sorter does not use either
  file.

The current configured output directories are:

| Publication | Output directory |
| --- | --- |
| Antara Indonesia | `Screenshot scripts/screenshots_Antara` |
| Borneo Post | `Screenshot scripts/screenshots_Borneo_Post` |
| Bisnis | `Screenshot scripts/screenshots_Bisnis` |
| CNBC Indonesia | `Screenshot scripts/screenshots_CNBC_Indonesia` |
| Daily Express | `Screenshot scripts/screenshots_daily_express` |
| FMT / Free Malaysia Today | `Screenshot scripts/screenshots_FMT` |
| Channel NewsAsia | `Screenshot scripts/screenshots_Channel_News_Asia` |
| Berita Harian | `Screenshot scripts/screenshots_Berita_Harian` |
| Berita Harian Singapore | `Screenshot scripts/screenshots_Berita_Harian_Singapore` |
| Harian Metro | `Screenshot scripts/screenshots_Harian_Metro` |
| IDN Times | `Screenshot scripts/screenshots_IDN_Times` |
| News Straits Times | `Screenshot scripts/screenshots_NST` |
| The Straits Times | `Screenshot scripts/screenshots_The_Straits_Times` |
| The Edge Malaysia | `Screenshot scripts/screenshots_The_Edge` |
| Jakarta Globe | `Screenshot scripts/screenshots_Jakarta_Globe` |
| Kumparan | `Screenshot scripts/screenshots_Kumparan` |
| Liputan6 | `Screenshot scripts/screenshots_Liputan6` |
| Okezone | `Screenshot scripts/screenshots_Okezone` |
| Republika | `Screenshot scripts/screenshots_Republika` |
| The Star | `Screenshot scripts/screenshots_star` |
| The Sun | `Screenshot scripts/screenshots_Sun` |

These are defined in the corresponding source scripts. The sorter makes them
absolute relative to the source script directory at runtime.

## 6. Configuration

Edit [`db_config.py`](./db_config.py) or provide these environment variables:

| Environment variable | Default |
| --- | --- |
| `SCREENSHOT_DB_HOST` | `localhost` |
| `SCREENSHOT_DB_PORT` | `5432` |
| `SCREENSHOT_DB_NAME` | `postgres` |
| `SCREENSHOT_DB_USER` | `postgres` |
| `SCREENSHOT_DB_PASSWORD` | empty string |
| `SCREENSHOT_DB_SCHEMA` | `public` |
| `SCREENSHOT_DB_TABLE` | `screenshot_table_test` |

For example, set the connection values in the PowerShell window used to run the
sorter:

```powershell
$env:SCREENSHOT_DB_HOST = "your-postgres-host"
$env:SCREENSHOT_DB_PORT = "5432"
$env:SCREENSHOT_DB_NAME = "your-database"
$env:SCREENSHOT_DB_USER = "your-user"
$env:SCREENSHOT_DB_PASSWORD = "your-password"
$env:SCREENSHOT_DB_SCHEMA = "public"
$env:SCREENSHOT_DB_TABLE = "screenshot_table_test"
```

Avoid committing real credentials. Environment variables set this way apply to
that PowerShell session; use your organization's approved secret/configuration
management if the job is scheduled or run persistently.

## 7. Installation and execution

Run these commands from the workspace root:

```powershell
.\.venv\Scripts\python.exe -m pip install -r .\requirements.txt
.\.venv\Scripts\python.exe -m playwright install chromium
.\.venv\Scripts\python.exe .\Sorter.py
```

[`requirements.txt`](./requirements.txt) includes the PostgreSQL driver and
the libraries used by the screenshot modules. Chromium is installed separately
for Playwright. The PostgreSQL account must be able to select from the target
table and update `Status`. To refresh the tracking workbook without running
screenshots, run:

```powershell
.\.venv\Scripts\python.exe .\Generate_Screenshot_Tracking.py
```

## 8. Logging and failure behavior

- No row claimed: each worker exits without importing screenshot modules. The
  queue may be empty or available rows may currently be locked by another
  sorter.
- PostgreSQL connection/query error: propagates and stops the run.
- Missing `psycopg`: raises an installation instruction.
- Import or capture error for an individual row: logs the exception and moves
  the row to the next status phase (`1` to `-1`, `-1` to `0`); failures in the
  status `0` phase remain at `0`.
- Capture returns failure or the PDF check fails: follows the same status
  transition, except when both Bisnis URL patterns return 404 (`Status = 0`).
- PostgreSQL status update affects other than exactly one row: raises an error.
  The run stops because the database update cannot be confirmed.

The database stores the status and successful screenshot UUID. Failure details
and full PDF paths are currently written to the console, not to additional
table columns or a log file. If an update itself fails, the sorter cannot
guarantee the row's final status.

## 9. Operational notes and review points

- Run [`Sorter.py`](./Sorter.py) for the PostgreSQL workflow. Running a source
  script directly invokes its legacy standalone workflow, which reads that
  script's Excel/CSV input and uses its local SQLite tracker.
- The sorter uses three workers and atomically claims each row before capture.
  Multiple sorter instances can share the queue safely when `Links` values are
  unique.
- If the process exits unexpectedly, status `3` rows require manual recovery
  after confirming no worker is still running; see the recovery SQL above.
- A capture can produce a PDF but still end with a failure status if the database
  update fails. Check the console and output directory before retrying.
- Failures move through statuses `1` to `-1` to `0`. Status `0` rows that still
  fail remain queued for a later sorter run.
- The metadata passed to capture functions is taken from the database, but
  whether each field appears in the final PDF depends on that source script's
  existing template.

### Repairing the reported Harian Metro run

The reported run successfully created
`3318b4f4c500463e8815167f076ebf80.pdf`, but its database update failed because
the selected row had `pdf_uuid = NULL`. To link that existing PDF instead of
capturing it again, first confirm the URL identifies exactly one queued row:

```sql
SELECT COUNT(*)
FROM public.screenshot_table_test
WHERE "Links" = 'https://www.hmetro.com.my/mutakhir/2025/09/1268007/penganggur-didakwa-simpan-beruk-tanpa-lesen'
  AND "Status" = 1
  AND pdf_uuid IS NULL;
```

Only if the count is exactly one and the PDF exists, set its UUID and status:

```sql
UPDATE public.screenshot_table_test
SET pdf_uuid = '3318b4f4-c500-463e-8815-167f076ebf80'::uuid,
    "Status" = 2
WHERE "Links" = 'https://www.hmetro.com.my/mutakhir/2025/09/1268007/penganggur-didakwa-simpan-beruk-tanpa-lesen'
  AND "Status" = 1
  AND pdf_uuid IS NULL
RETURNING "Links", pdf_uuid, "Status";
```

The `pdf_uuid` value above is the UUID parsed from that PDF's filename. Do not
run the update if the count is not exactly one.

## 10. Validation performed

The reported live Harian Metro run confirmed that Playwright launched, captured
the article, and wrote a valid-looking PDF; its subsequent database update
failed because `pdf_uuid` was NULL. The three-worker claim flow has not been run
against the live PostgreSQL table yet. Before relying on it, verify that
`Links` values are unique and test the sorter against the configured database.
