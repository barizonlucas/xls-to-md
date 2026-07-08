"""
xls_to_md_converter.py
======================
Converts XLS/XLSX, CSV files, and Google Sheets into Markdown tables,
optimised for Retrieval-Augmented Generation (RAG) pipelines powered by LLMs.

Supported sources:
    - .csv           (comma-separated values — local file)
    - .xls           (legacy Excel binary format — local file)
    - .xlsx          (Excel Open XML format — local file)
    - Google Sheets  (via OAuth 2.0 — requires credentials.json)

Typical usage::

    # Single file
    process_file_to_markdown(
        input_path="data/sales_report.xlsx",
        output_path="output/sales_report.md",
    )

    # Batch directory
    process_local_directory(
        input_dir=Path("data/"),
        output_dir=Path("output/"),
    )
"""

from __future__ import annotations

import argparse
import logging
import re
import sys
import urllib.parse
from pathlib import Path
from typing import TYPE_CHECKING, Final

import pandas as pd

# Google API client libraries (runtime imports) --------------------------------
# These are optional at import time: if the user never calls the Google Sheets
# functions, the libraries do not need to be installed.
try:
    from google.oauth2.credentials import Credentials  # type: ignore[import-untyped]
    from google_auth_oauthlib.flow import InstalledAppFlow  # type: ignore[import-untyped]
    from google.auth.transport.requests import Request  # type: ignore[import-untyped]
    from googleapiclient.discovery import build  # type: ignore[import-untyped]
    _GOOGLE_LIBS_AVAILABLE: bool = True
except ImportError:
    _GOOGLE_LIBS_AVAILABLE = False

# TYPE_CHECKING guard: import Resource only for type annotations so that the
# google-api-python-client package is not required for non-Google workflows.
if TYPE_CHECKING:
    from googleapiclient.discovery import Resource  # type: ignore[import-untyped]

# ---------------------------------------------------------------------------
# Logging
# ---------------------------------------------------------------------------

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(name)s — %(message)s",
    datefmt="%Y-%m-%dT%H:%M:%S",
)
logger: logging.Logger = logging.getLogger(__name__)

# ---------------------------------------------------------------------------
# Constants
# ---------------------------------------------------------------------------

SUPPORTED_EXTENSIONS: Final[frozenset[str]] = frozenset({".csv", ".xls", ".xlsx"})

# OAuth 2.0 scopes required to read (but not modify) any Google Spreadsheet.
SCOPES: Final[list[str]] = ["https://www.googleapis.com/auth/spreadsheets.readonly"]

# ---------------------------------------------------------------------------
# Custom exceptions
# ---------------------------------------------------------------------------


class DataIngestionError(Exception):
    """Raised when file ingestion fails due to an invalid path or format.

    Attributes:
        message: Human-readable explanation of the failure cause.
        file_path: The path that triggered the error, if available.
    """

    def __init__(self, message: str, file_path: Path | None = None) -> None:
        """Initialises DataIngestionError.

        Args:
            message: Description of the ingestion failure.
            file_path: Optional path that caused the error.
        """
        self.file_path: Path | None = file_path
        detail: str = f" [file: {file_path}]" if file_path else ""
        super().__init__(f"{message}{detail}")


# ---------------------------------------------------------------------------
# Core functions
# ---------------------------------------------------------------------------


def extract_data(file_path: Path) -> dict[str, pd.DataFrame]:
    """Reads a CSV or Excel file and returns its contents as DataFrames.

    Each dictionary key represents a sheet name. For CSV files, a single
    key ``"Sheet1"`` is used by convention so that downstream consumers can
    treat all formats uniformly.

    Args:
        file_path: Absolute or relative :class:`pathlib.Path` pointing to the
            source file.  Must have one of the extensions declared in
            :data:`SUPPORTED_EXTENSIONS`.

    Returns:
        A dictionary mapping sheet names (``str``) to their corresponding
        :class:`pandas.DataFrame`.  DataFrames preserve the original column
        order and dtypes inferred by pandas.

    Raises:
        DataIngestionError: If ``file_path`` does not exist on disk.
        DataIngestionError: If the file extension is not supported.
        DataIngestionError: If pandas fails to parse the file (e.g. the file
            is corrupted or password-protected).

    Example::

        sheets = extract_data(Path("reports/q1.xlsx"))
        for sheet_name, df in sheets.items():
            print(sheet_name, df.shape)
    """
    # --- Validate existence ---------------------------------------------------
    if not file_path.exists():
        raise DataIngestionError(
            "File not found. Check the path and try again.",
            file_path=file_path,
        )

    # --- Validate extension ---------------------------------------------------
    extension: str = file_path.suffix.lower()
    if extension not in SUPPORTED_EXTENSIONS:
        raise DataIngestionError(
            f"Unsupported file extension '{extension}'. "
            f"Accepted formats: {sorted(SUPPORTED_EXTENSIONS)}.",
            file_path=file_path,
        )

    # --- Parse file ----------------------------------------------------------
    sheets: dict[str, pd.DataFrame] = {}

    try:
        if extension == ".csv":
            logger.info("Reading CSV file: %s", file_path)
            sheets["Sheet1"] = pd.read_csv(file_path)
        else:
            logger.info("Reading Excel file: %s", file_path)
            excel_data: dict[str, pd.DataFrame] = pd.read_excel(
                file_path,
                sheet_name=None,  # read all sheets
                engine="openpyxl" if extension == ".xlsx" else "xlrd",
            )
            sheets.update(excel_data)
    except Exception as exc:
        raise DataIngestionError(
            f"Failed to parse file: {exc}",
            file_path=file_path,
        ) from exc

    logger.info(
        "Extracted %d sheet(s) from '%s': %s",
        len(sheets),
        file_path.name,
        list(sheets.keys()),
    )
    return sheets


def clean_dataframe(df: pd.DataFrame) -> pd.DataFrame:
    """Sanitises a DataFrame to prevent context pollution in LLM pipelines.

    Performs two sequential operations:

    1. **Null replacement** — every ``NaN``, ``NaT``, and ``None`` value is
       replaced with an empty string ``""`` so that LLM tokenisers never
       receive the literal token ``NaN``.
    2. **Newline stripping** — carriage returns (``\\r``) and line feeds
       (``\\n``) are removed from all columns with dtype ``object`` (i.e.
       string columns).  Embedded newlines break Markdown table rendering and
       introduce spurious whitespace into retrieved chunks.

    Args:
        df: The raw :class:`pandas.DataFrame` returned by :func:`extract_data`.

    Returns:
        A new :class:`pandas.DataFrame` with nulls replaced and newlines
        stripped.  The original DataFrame is **not** mutated.

    Example::

        raw_df = pd.DataFrame({"notes": ["line1\\nline2", None, "ok"]})
        clean = clean_dataframe(raw_df)
        # clean["notes"] -> ["", "ok"]  (newline removed, None -> "")
    """
    # Step 1 — replace all null variants with empty string
    cleaned: pd.DataFrame = df.fillna("")

    # Step 2 — strip embedded newlines from string columns only.
    # NOTE: pandas >= 2.0 infers string columns as ``StringDtype`` (dtype name
    # ``"str"``), not the legacy ``object`` dtype.  ``is_string_dtype`` covers
    # both representations across all supported pandas versions.
    string_columns: list[str] = [
        col
        for col in cleaned.columns
        if pd.api.types.is_string_dtype(cleaned[col])
    ]
    col: str
    for col in string_columns:
        cleaned[col] = (
            cleaned[col]
            .astype(str)
            .str.replace(r"[\r\n]+", " ", regex=True)
            .str.strip()
        )

    return cleaned


def generate_markdown_output(
    dataframes: dict[str, pd.DataFrame],
    output_dir: Path,
    original_filename: str,
) -> None:
    """Renders cleaned DataFrames into a structured Markdown document and writes it to disk.

    The output file is placed inside ``output_dir`` and named after
    ``original_filename`` with its extension replaced by ``.md``
    (e.g. ``"report.xlsx"`` → ``output_dir/report.md``).

    The document layout is optimised for AI agent scannability inside RAG
    pipelines.  Each section follows a strict, predictable schema so that
    chunking strategies (by heading, by delimiter, etc.) work reliably.

    Document structure::

        # <original_filename>  <!-- H1 —— document root anchor -->
        > N table(s) processed.

        ## <sheet_name>        <!-- H2 —— one section per sheet -->
        - Linhas: X
        - Colunas: Y

        | col1 | col2 | ...    <!-- GFM table rendered by tabulate -->
        |------|------|----|
        | ...  | ...  | ...|

        ---                    <!-- visual delimiter between sheets -->

    Args:
        dataframes: Mapping of sheet name → pre-cleaned
            :class:`pandas.DataFrame`.  All DataFrames must have already been
            processed by :func:`clean_dataframe` (nulls replaced, newlines
            stripped).
        output_dir: Directory where the ``.md`` file will be written.
            Created automatically (including parents) if it does not exist.
        original_filename: The bare filename of the source (e.g.
            ``"report.xlsx"`` or ``"My Sheet"`` for Google Sheets).  Used as
            the H1 heading, provenance metadata, and to derive the output
            file name (stem + ``.md``).

    Returns:
        None

    Raises:
        Does **not** raise.  Any :exc:`OSError` encountered while writing the
        file is caught, logged via ``logging.error``, and the function returns
        silently so the caller can continue without crashing the pipeline.

    Example::

        generate_markdown_output(
            dataframes=cleaned_sheets,
            output_dir=Path("output/"),
            original_filename="report.xlsx",
        )
    """
    total_tables: int = len(dataframes)

    # ── H1 header with file-level metadata ───────────────────────────────────
    lines: list[str] = [
        f"# {original_filename}",
        "",
        f"> **{total_tables} table(s) processed** — "
        f"source: `{original_filename}` | converted for RAG pipeline ingestion.",
        "",
    ]

    # ── One H2 section per sheet ──────────────────────────────────────────────
    sheet_name: str
    df: pd.DataFrame
    for sheet_name, df in dataframes.items():
        num_rows: int
        num_cols: int
        num_rows, num_cols = df.shape

        table_md: str = df.to_markdown(index=False)  # type: ignore[assignment]

        lines.extend(
            [
                f"## {sheet_name}",
                "",
                f"- **Linhas:** {num_rows}",
                f"- **Colunas:** {num_cols}",
                "",
                table_md,
                "",
                "---",
                "",
            ]
        )

        logger.info(
            "Rendered sheet '%s' → %d rows × %d cols.",
            sheet_name,
            num_rows,
            num_cols,
        )

    full_markdown: str = "\n".join(lines)

    # ── Derive output file path from directory + source filename ──────────────
    stem: str = Path(original_filename).stem
    # Sanitise stem: replace characters that are unsafe in filenames.
    safe_stem: str = re.sub(r'[\\/:*?"<>|]', "_", stem)
    output_path: Path = output_dir / f"{safe_stem}.md"

    # ── Write to disk ─────────────────────────────────────────────────────────
    try:
        output_dir.mkdir(parents=True, exist_ok=True)
        output_path.write_text(full_markdown, encoding="utf-8")
        logger.info(
            "Output written to '%s' (%d bytes).",
            output_path,
            output_path.stat().st_size,
        )
    except OSError as exc:
        logger.error(
            "Failed to write Markdown output to '%s': %s",
            output_path,
            exc,
        )


def authenticate_google() -> "Resource":
    """Handles the Google OAuth 2.0 flow and returns an authorised Sheets API service.

    Reads ``credentials.json`` (downloaded from Google Cloud Console) from the
    current working directory.  On the first run it opens a browser window for
    the user to authorise access.  Subsequent runs reuse the cached token
    stored in ``token.json`` (refreshed automatically when expired).

    Returns:
        An authorised :class:`googleapiclient.discovery.Resource` object
        bound to the Google Sheets API v4.  Pass this object to
        :func:`extract_google_sheets_data`.

    Raises:
        FileNotFoundError: If ``credentials.json`` is not found in the current
            working directory.
        google.auth.exceptions.TransportError: If the OAuth token cannot be
            refreshed due to a network failure.
        DataIngestionError: If the Google API libraries are not installed
            (``google-auth-oauthlib``, ``google-api-python-client``,
            ``google-auth-httplib2`` must be present).

    Example::

        service = authenticate_google()
        sheets  = extract_google_sheets_data(service, sheet_url="https://...")
    """
    if not _GOOGLE_LIBS_AVAILABLE:
        raise DataIngestionError(
            "Google API libraries are not installed. "
            "Run: pip install google-auth-oauthlib google-api-python-client google-auth-httplib2"
        )

    credentials_file: Path = Path("credentials.json")
    token_file: Path = Path("token.json")

    if not credentials_file.exists():
        raise FileNotFoundError(
            f"'{credentials_file}' not found in the current working directory. "
            "Download it from Google Cloud Console → APIs & Services → Credentials."
        )

    creds: Credentials | None = None

    # ── Reuse cached token when it exists ────────────────────────────────────
    if token_file.exists():
        try:
            creds = Credentials.from_authorized_user_file(str(token_file), SCOPES)
            logger.debug("Loaded cached token from '%s'.", token_file)
        except Exception as exc:  # noqa: BLE001  — malformed token.json
            logger.warning("Could not load token cache ('%s'): %s — re-authenticating.", token_file, exc)
            creds = None

    # ── Refresh expired token or run first-time browser flow ─────────────────
    if creds is None or not creds.valid:
        if creds is not None and creds.expired and creds.refresh_token:
            logger.info("Access token expired — refreshing automatically.")
            creds.refresh(Request())
        else:
            logger.info(
                "No valid credentials found. "
                "Opening browser for Google OAuth authorisation..."
            )
            flow: InstalledAppFlow = InstalledAppFlow.from_client_secrets_file(
                str(credentials_file), SCOPES
            )
            creds = flow.run_local_server(port=0)

        # Persist the (possibly refreshed) token for future runs.
        try:
            token_file.write_text(creds.to_json(), encoding="utf-8")
            logger.info("Token cached to '%s'.", token_file)
        except OSError as exc:
            logger.warning("Could not write token cache to '%s': %s", token_file, exc)

    service: Resource = build("sheets", "v4", credentials=creds)
    logger.info("Google Sheets API service initialised successfully.")
    return service


def extract_google_sheets_data(
    service: "Resource",
    sheet_url: str,
) -> dict[str, pd.DataFrame]:
    """Downloads all sheets from a Google Spreadsheet and returns them as DataFrames.

    Extracts the Spreadsheet ID from ``sheet_url``, calls the Sheets API v4 to
    retrieve sheet metadata, then fetches each sheet's data as a value range.
    The first row of every sheet is treated as the column header.

    Args:
        service: An authorised Google Sheets API
            :class:`~googleapiclient.discovery.Resource` returned by
            :func:`authenticate_google`.
        sheet_url: Full URL of the Google Spreadsheet, e.g.
            ``"https://docs.google.com/spreadsheets/d/<ID>/edit#gid=0"``.
            Only the spreadsheet ID is used; the ``gid`` fragment is ignored
            (all sheets are fetched).

    Returns:
        A dictionary mapping each sheet's title (``str``) to its
        :class:`pandas.DataFrame`.  Column names are taken from the first row;
        rows with fewer values than the header are right-padded with ``None``.

    Raises:
        DataIngestionError: If the spreadsheet ID cannot be parsed from the URL.
        DataIngestionError: If the Sheets API call fails (e.g. the sheet is
            private and the authenticated user lacks access).

    Example::

        service = authenticate_google()
        sheets  = extract_google_sheets_data(
            service,
            sheet_url="https://docs.google.com/spreadsheets/d/1BxiM.../edit",
        )
        for name, df in sheets.items():
            print(name, df.shape)
    """
    # ── 1. Extract spreadsheet ID from URL ───────────────────────────────────
    # Google Sheets URLs follow the pattern:
    #   https://docs.google.com/spreadsheets/d/<ID>/edit...
    _SHEETS_ID_RE: re.Pattern[str] = re.compile(
        r"spreadsheets/d/([a-zA-Z0-9\-_]+)"
    )
    match: re.Match[str] | None = _SHEETS_ID_RE.search(sheet_url)
    if match is None:
        raise DataIngestionError(
            f"Could not extract a Spreadsheet ID from the URL: '{sheet_url}'. "
            "Expected format: https://docs.google.com/spreadsheets/d/<ID>/..."
        )
    spreadsheet_id: str = match.group(1)
    logger.info("Resolved Spreadsheet ID: '%s'.", spreadsheet_id)

    # ── 2. Fetch spreadsheet metadata (sheet names) ───────────────────────────
    try:
        metadata: dict = (
            service.spreadsheets()  # type: ignore[attr-defined]
            .get(spreadsheetId=spreadsheet_id)
            .execute()
        )
    except Exception as exc:  # noqa: BLE001
        raise DataIngestionError(
            f"Google Sheets API error while fetching metadata: {exc}"
        ) from exc

    sheet_titles: list[str] = [
        sheet["properties"]["title"]
        for sheet in metadata.get("sheets", [])
    ]
    logger.info(
        "Found %d sheet(s) in spreadsheet '%s': %s",
        len(sheet_titles),
        spreadsheet_id,
        sheet_titles,
    )

    if not sheet_titles:
        raise DataIngestionError(
            f"Spreadsheet '{spreadsheet_id}' contains no sheets."
        )

    # ── 3. Batch-fetch all sheet data in a single API call ────────────────────
    # batchGet accepts multiple ranges — one per sheet title — and returns all
    # value ranges in a single round-trip, minimising API quota consumption.
    ranges: list[str] = [f"'{title}'" for title in sheet_titles]
    try:
        batch_response: dict = (
            service.spreadsheets()  # type: ignore[attr-defined]
            .values()
            .batchGet(spreadsheetId=spreadsheet_id, ranges=ranges)
            .execute()
        )
    except Exception as exc:  # noqa: BLE001
        raise DataIngestionError(
            f"Google Sheets API error during batchGet: {exc}"
        ) from exc

    value_ranges: list[dict] = batch_response.get("valueRanges", [])

    # ── 4. Convert each value range into a DataFrame ──────────────────────────
    result: dict[str, pd.DataFrame] = {}

    for title, value_range in zip(sheet_titles, value_ranges):
        rows: list[list[str]] = value_range.get("values", [])

        if not rows:
            logger.warning("Sheet '%s' is empty — skipping.", title)
            continue

        # First row becomes the column headers.
        headers: list[str] = [str(cell) for cell in rows[0]]
        data_rows: list[list[str]] = rows[1:]

        # Right-pad rows that have fewer values than the header to avoid
        # DataFrame construction errors on jagged data.
        padded_rows: list[list[str | None]] = [
            row + [None] * (len(headers) - len(row))
            for row in data_rows
        ]

        df: pd.DataFrame = pd.DataFrame(padded_rows, columns=headers)
        result[title] = df

        logger.info(
            "Converted sheet '%s' → %d rows × %d cols.",
            title,
            *df.shape,
        )

    return result


def process_local_directory(input_dir: Path, output_dir: Path) -> None:
    """Converts all supported spreadsheet files in a directory to Markdown in batch.

    Walks ``input_dir`` (non-recursively) and processes every file whose
    extension is listed in :data:`SUPPORTED_EXTENSIONS`.  Each source file
    produces one ``.md`` file in ``output_dir``.  Errors on individual files
    are logged and skipped so that one corrupt file does not abort the entire
    batch.

    Args:
        input_dir: :class:`pathlib.Path` to the directory containing source
            spreadsheet files.  Must exist and be a directory.
        output_dir: :class:`pathlib.Path` to the directory where ``.md`` files
            will be written.  Created automatically if it does not exist.

    Returns:
        None

    Raises:
        DataIngestionError: If ``input_dir`` does not exist or is not a
            directory.

    Example::

        process_local_directory(
            input_dir=Path("data/exports/"),
            output_dir=Path("output/markdown/"),
        )
    """
    # ── 1. Validate input directory ───────────────────────────────────────────
    if not input_dir.exists() or not input_dir.is_dir():
        raise DataIngestionError(
            f"Input directory does not exist or is not a directory: '{input_dir}'"
        )

    # ── 2. Ensure output directory exists ─────────────────────────────────────
    output_dir.mkdir(parents=True, exist_ok=True)
    logger.info("Output directory ready: '%s'.", output_dir.resolve())

    # ── 3. Discover all supported files (recursive) ───────────────────────────
    source_files: list[Path] = sorted(
        f
        for ext in SUPPORTED_EXTENSIONS
        for f in input_dir.rglob(f"*{ext}")
        if f.is_file()
    )

    total: int = len(source_files)
    if total == 0:
        logger.warning(
            "No supported files (%s) found in '%s'.",
            ", ".join(sorted(SUPPORTED_EXTENSIONS)),
            input_dir,
        )
        return

    logger.info(
        "Found %d file(s) to process in '%s'.",
        total,
        input_dir.resolve(),
    )

    # ── 4. Process each file: Extract → Clean → Generate ─────────────────────
    succeeded: int = 0
    failed: int = 0

    file_path: Path
    for index, file_path in enumerate(source_files, start=1):
        logger.info(
            "Processing file %d/%d: '%s'.",
            index,
            total,
            file_path.name,
        )

        # --- Extract ----------------------------------------------------------
        try:
            sheets: dict[str, pd.DataFrame] = extract_data(file_path)
        except DataIngestionError as exc:
            logger.error(
                "[%d/%d] Extraction failed for '%s': %s — skipping.",
                index, total, file_path.name, exc,
            )
            failed += 1
            continue

        # --- Clean (skip sheets that are entirely empty) ----------------------
        cleaned_sheets: dict[str, pd.DataFrame] = {}
        sheet_name: str
        df: pd.DataFrame
        for sheet_name, df in sheets.items():
            if df.empty:
                logger.warning(
                    "  Sheet '%s' in '%s' is empty — skipping sheet.",
                    sheet_name,
                    file_path.name,
                )
                continue
            cleaned_sheets[sheet_name] = clean_dataframe(df)

        if not cleaned_sheets:
            logger.warning(
                "[%d/%d] All sheets in '%s' are empty — no output written.",
                index, total, file_path.name,
            )
            failed += 1
            continue

        # --- Generate Markdown ------------------------------------------------
        try:
            generate_markdown_output(
                dataframes=cleaned_sheets,
                output_dir=output_dir,
                original_filename=file_path.name,
            )
            succeeded += 1
        except Exception as exc:  # noqa: BLE001
            logger.error(
                "[%d/%d] Failed to generate Markdown for '%s': %s — skipping.",
                index, total, file_path.name, exc,
            )
            failed += 1

    # ── 5. Summary log ────────────────────────────────────────────────────────
    logger.info(
        "Batch complete: %d/%d file(s) converted successfully%s.",
        succeeded,
        total,
        f", {failed} failed" if failed else "",
    )

def process_file_to_markdown(input_path: str, output_path: str) -> None:
    """Orchestrates the full conversion from a spreadsheet file to Markdown.

    This is the main entry point for the conversion pipeline.  It calls
    :func:`extract_data` to ingest all sheets and then writes each sheet as
    a separate Markdown table section to ``output_path``.  The output file is
    UTF-8-encoded and suitable for direct ingestion by RAG chunking pipelines.

    Args:
        input_path: File-system path (as ``str``) to the source CSV or Excel
            file.
        output_path: File-system path (as ``str``) where the resulting
            Markdown file will be written.  Parent directories are created
            automatically if they do not exist.

    Returns:
        None

    Raises:
        DataIngestionError: Propagated from :func:`extract_data` when the
            source file is missing or has an unsupported format.
        OSError: If the output file cannot be written (e.g. permission denied).

    Example::

        process_file_to_markdown(
            input_path="data/inventory.xlsx",
            output_path="output/inventory.md",
        )
    """
    source: Path = Path(input_path)
    destination: Path = Path(output_path)

    logger.info("Starting conversion: '%s' -> '%s'", source, destination)

    # --- Extract --------------------------------------------------------------
    sheets: dict[str, pd.DataFrame] = extract_data(source)

    # --- Clean ---------------------------------------------------------------
    cleaned_sheets: dict[str, pd.DataFrame] = {}
    for sheet_name, df in sheets.items():
        if df.empty:
            logger.warning(
                "Sheet '%s' is completely empty — skipping.",
                sheet_name,
            )
            continue
        cleaned_sheets[sheet_name] = clean_dataframe(df)
        logger.info(
            "Cleaned sheet '%s' (%d rows x %d cols).",
            sheet_name,
            *cleaned_sheets[sheet_name].shape,
        )

    if not cleaned_sheets:
        logger.warning(
            "No non-empty sheets found in '%s'. Output file will not be written.",
            source.name,
        )
        return

    # --- Transform + Load ----------------------------------------------------
    # Delegate rendering and file writing to the dedicated generator function.
    generate_markdown_output(
        dataframes=cleaned_sheets,
        output_dir=destination.parent,
        original_filename=source.name,
    )

    logger.info("Conversion pipeline complete for '%s'.", source.name)


# ---------------------------------------------------------------------------
# CLI
# ---------------------------------------------------------------------------


def main() -> None:
    """Entry point for the ``xls-to-md`` command-line interface.

    Supports three mutually exclusive conversion modes:

    * **Single file** (``--input``): converts one CSV/XLS/XLSX file.
    * **Batch directory** (``--input-dir``): converts all supported files
      found recursively inside a local directory.
    * **Google Sheets** (``--sheet-url``): authenticates via OAuth 2.0 and
      downloads a remote spreadsheet.

    In all modes the output Markdown files are written to ``--output-dir``.

    Arguments:
        -i / --input      Path to a single source file (.csv, .xls, .xlsx).
        -d / --input-dir  Path to a local directory of spreadsheet files.
        -s / --sheet-url  URL of a Google Sheets spreadsheet.
        -o / --output-dir (required) Destination directory for .md files.

    Exit codes:
        0  Completed successfully.
        1  Conversion or authentication error.
        2  Invalid command-line arguments.

    Examples::

        # Single file
        $ python xls_to_md_converter.py -i report.xlsx -o output/

        # Batch directory
        $ python xls_to_md_converter.py -d data/ -o output/

        # Google Sheets (requires credentials.json in the working directory)
        $ python xls_to_md_converter.py -s https://docs.google.com/spreadsheets/d/<ID>/edit -o output/
    """
    parser: argparse.ArgumentParser = argparse.ArgumentParser(
        prog="xls-to-md",
        description=(
            "Convert XLS / XLSX / CSV files and Google Sheets to structured "
            "Markdown optimised for RAG pipelines and LLM ingestion."
        ),
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog=(
            "Examples:\n"
            "  # Single file\n"
            "  python xls_to_md_converter.py -i report.xlsx -o output/\n\n"
            "  # Batch directory\n"
            "  python xls_to_md_converter.py -d data/ -o output/\n\n"
            "  # Google Sheets (requires credentials.json)\n"
            "  python xls_to_md_converter.py \\\n"
            "      -s https://docs.google.com/spreadsheets/d/<ID>/edit \\\n"
            "      -o output/"
        ),
    )

    # ── Mutually exclusive source group ───────────────────────────────────────
    source_group = parser.add_mutually_exclusive_group(required=True)
    source_group.add_argument(
        "-i", "--input",
        metavar="FILE",
        type=str,
        help="Single source file (.csv, .xls, or .xlsx).",
    )
    source_group.add_argument(
        "-d", "--input-dir",
        metavar="DIR",
        type=str,
        dest="input_dir",
        help="Directory of spreadsheet files (processed recursively).",
    )
    source_group.add_argument(
        "-s", "--sheet-url",
        metavar="URL",
        type=str,
        dest="sheet_url",
        help=(
            "Google Sheets URL. Requires credentials.json in the current "
            "working directory (see README for setup instructions)."
        ),
    )

    # ── Required output directory ─────────────────────────────────────────────
    parser.add_argument(
        "-o", "--output-dir",
        required=True,
        metavar="DIR",
        type=str,
        dest="output_dir",
        help="Destination directory where .md files will be written.",
    )

    args: argparse.Namespace = parser.parse_args()
    output_dir: Path = Path(args.output_dir)

    # ── Route to the correct pipeline ─────────────────────────────────────────
    try:
        # ── Mode A: single local file ─────────────────────────────────────────
        if args.input is not None:
            input_path: Path = Path(args.input)
            process_file_to_markdown(
                input_path=str(input_path),
                output_path=str(output_dir / input_path.with_suffix(".md").name),
            )
            out_file: Path = output_dir / input_path.with_suffix(".md").name
            print(f"✓ Done! Markdown saved to: {out_file.resolve()}")

        # ── Mode B: batch local directory ─────────────────────────────────────
        elif args.input_dir is not None:
            process_local_directory(
                input_dir=Path(args.input_dir),
                output_dir=output_dir,
            )
            print(f"✓ Done! Markdown files saved to: {output_dir.resolve()}")

        # ── Mode C: Google Sheets URL ─────────────────────────────────────────
        elif args.sheet_url is not None:
            service: Resource = authenticate_google()
            raw_sheets: dict[str, pd.DataFrame] = extract_google_sheets_data(
                service=service,
                sheet_url=args.sheet_url,
            )

            if not raw_sheets:
                print("[Warning] The spreadsheet contains no non-empty sheets. Nothing to write.")
                sys.exit(0)

            cleaned_sheets: dict[str, pd.DataFrame] = {
                name: clean_dataframe(df) for name, df in raw_sheets.items()
            }

            _id_match: re.Match[str] | None = re.search(
                r"spreadsheets/d/([a-zA-Z0-9\-_]+)", args.sheet_url
            )
            sheet_label: str = _id_match.group(1) if _id_match else "google_sheet"

            generate_markdown_output(
                dataframes=cleaned_sheets,
                output_dir=output_dir,
                original_filename=sheet_label,
            )
            out_file_gs: Path = output_dir / f"{sheet_label}.md"
            print(f"✓ Done! Markdown saved to: {out_file_gs.resolve()}")

    except DataIngestionError as exc:
        print(f"\n[Error] {exc}")
        if args.sheet_url:
            print(
                "Tip: ensure the spreadsheet is shared with your Google account\n"
                "     and that credentials.json is present in the current directory."
            )
        else:
            print(
                "Tip: check that the file/directory exists and uses a supported\n"
                "     extension (.csv, .xls, .xlsx)."
            )
        sys.exit(1)
    except FileNotFoundError as exc:
        print(f"\n[Error] {exc}")
        print(
            "Tip: download credentials.json from Google Cloud Console →\n"
            "     APIs & Services → Credentials → OAuth 2.0 Client IDs."
        )
        sys.exit(1)
    except Exception as exc:  # noqa: BLE001
        print(f"\n[Unexpected error] {exc}")
        logger.debug("Full traceback:", exc_info=True)
        sys.exit(1)


if __name__ == "__main__":
    main()

