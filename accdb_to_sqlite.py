#!/usr/bin/env python3
"""
accdb_to_sqlite.py
------------------
Converts a Microsoft Access .accdb file to a SQLite database using the
Jackcess Java library (via JPype). Jackcess is used because it provides
first-class .accdb support with high data fidelity.

Requirements:
    poetry install

    You also need the Jackcess JAR on your machine. The script will attempt
    to download it automatically, or you can supply --jar-path manually.

    Java must be installed: https://adoptium.net/

Usage:
    accdb2sqlite input.accdb output.db
    accdb2sqlite input.accdb output.db --jar-path /path/to/jackcess.jar
    accdb2sqlite input.accdb output.db --verbose
"""

import sqlite3
import sys
import urllib.request
from datetime import datetime
from decimal import Decimal
from pathlib import Path

import click

JACKCESS_JAR_URL = (
    "https://repo1.maven.org/maven2/com/healthmarketscience/jackcess/"
    "jackcess/4.0.5/jackcess-4.0.5.jar"
)
DEFAULT_JAR_PATH = Path.home() / ".cache" / "jackcess" / "jackcess-4.0.5.jar"

# Dependencies Jackcess needs (commons-lang3, commons-logging)
COMMONS_LANG_URL = (
    "https://repo1.maven.org/maven2/org/apache/commons/commons-lang3/"
    "3.14.0/commons-lang3-3.14.0.jar"
)
COMMONS_LOGGING_URL = (
    "https://repo1.maven.org/maven2/commons-logging/commons-logging/"
    "1.3.0/commons-logging-1.3.0.jar"
)
DEFAULT_COMMONS_LANG_PATH = (
    Path.home() / ".cache" / "jackcess" / "commons-lang3-3.14.0.jar"
)
DEFAULT_COMMONS_LOGGING_PATH = (
    Path.home() / ".cache" / "jackcess" / "commons-logging-1.3.0.jar"
)


def download_jar(url: str, dest: Path, label: str) -> None:
    if dest.exists():
        return
    dest.parent.mkdir(parents=True, exist_ok=True)
    print(f"  Downloading {label}...")
    try:
        urllib.request.urlretrieve(url, dest)
        print(f"  Saved to {dest}")
    except Exception as e:
        print(f"\nERROR: Could not download {label}: {e}")
        print(f"Please download it manually from:\n  {url}")
        print(f"And place it at:\n  {dest}")
        sys.exit(1)


def ensure_jars(jar_path: Path) -> list[str]:
    """Download all required JARs if not present. Returns list of JAR paths."""
    download_jar(JACKCESS_JAR_URL, jar_path, "jackcess-4.0.5.jar")
    download_jar(COMMONS_LANG_URL, DEFAULT_COMMONS_LANG_PATH, "commons-lang3.jar")
    download_jar(
        COMMONS_LOGGING_URL, DEFAULT_COMMONS_LOGGING_PATH, "commons-logging.jar"
    )
    return [
        str(jar_path),
        str(DEFAULT_COMMONS_LANG_PATH),
        str(DEFAULT_COMMONS_LOGGING_PATH),
    ]


def start_jvm(jar_paths: list[str]) -> None:
    try:
        import jpype
        import jpype.imports
    except ImportError:
        print("ERROR: jpype1 is not installed. Run: poetry install")
        sys.exit(1)

    if jpype.isJVMStarted():
        return

    classpath = ":".join(jar_paths)  # Use ; on Windows
    jpype.startJVM(classpath=[classpath], convertStrings=True)


def map_access_type_to_sqlite(data_type_name: str) -> str:
    """Map Jackcess DataType enum name to SQLite affinity."""
    mapping = {
        "BOOLEAN": "INTEGER",  # 0 or 1
        "BYTE": "INTEGER",
        "INT": "INTEGER",
        "LONG": "INTEGER",
        "FLOAT": "REAL",
        "DOUBLE": "REAL",
        "NUMERIC": "TEXT",  # Preserve precision as string
        "CURRENCY": "TEXT",  # Preserve exact decimal as string
        "TEXT": "TEXT",
        "MEMO": "TEXT",
        "GUID": "TEXT",
        "SHORT_DATE_TIME": "TEXT",  # ISO 8601
        "BINARY": "BLOB",
        "OLE": "BLOB",
        "COMPLEX_TYPE": "TEXT",  # Multi-value fields — serialized
        "UNKNOWN_0D": "TEXT",
        "UNKNOWN_11": "TEXT",
    }
    return mapping.get(data_type_name.upper(), "TEXT")


def coerce_value(value, data_type_name: str):
    """Convert a Jackcess Java value to a Python-native SQLite-safe value."""
    if value is None:
        return None

    dtype = data_type_name.upper()

    # Boolean
    if dtype == "BOOLEAN":
        return 1 if bool(value) else 0

    # Integer types
    if dtype in ("BYTE", "INT", "LONG"):
        try:
            return int(value)
        except Exception:
            return str(value)

    # Float types
    if dtype in ("FLOAT", "DOUBLE"):
        try:
            return float(value)
        except Exception:
            return str(value)

    # Exact numerics — store as string to avoid float imprecision
    if dtype in ("CURRENCY", "NUMERIC"):
        try:
            return str(Decimal(str(value)))
        except Exception:
            return str(value)

    # Dates — normalise to ISO 8601
    if dtype == "SHORT_DATE_TIME":
        try:
            # Jackcess returns java.util.Date; JPype exposes .toString()
            # We convert via the string representation
            s = str(value)
            # Try to parse common Access date string formats
            for fmt in ("%Y-%m-%d %H:%M:%S.%f", "%Y-%m-%d %H:%M:%S", "%Y-%m-%d"):
                try:
                    return datetime.strptime(s, fmt).isoformat()
                except ValueError:
                    continue
            return s  # Return raw string if all parses fail
        except Exception:
            return str(value)

    # Binary/OLE — return raw bytes
    if dtype in ("BINARY", "OLE"):
        try:
            return bytes(value)
        except Exception:
            return None

    # Everything else — stringify
    return str(value)


def convert(accdb_path: Path, sqlite_path: Path, jar_path: Path, verbose: bool) -> None:
    print(f"\n{'=' * 60}")
    print(f"  Source : {accdb_path}")
    print(f"  Target : {sqlite_path}")
    print(f"{'=' * 60}\n")

    # --- Step 1: Ensure JARs ---
    print("[1/4] Checking dependencies...")
    jar_paths = ensure_jars(jar_path)

    # --- Step 2: Start JVM ---
    print("[2/4] Starting JVM...")
    start_jvm(jar_paths)

    import jpype
    from java.io import File  # noqa: E402  (available after JVM start)

    DatabaseBuilder = jpype.JClass("com.healthmarketscience.jackcess.DatabaseBuilder")

    # --- Step 3: Open Access DB ---
    print("[3/4] Opening Access database...")
    try:
        db = DatabaseBuilder.open(File(str(accdb_path)))
    except Exception as e:
        print(f"\nERROR: Could not open .accdb file: {e}")
        print("Ensure the file is not corrupted and is a valid .accdb format.")
        sys.exit(1)

    table_names = list(db.getTableNames())
    print(f"      Found {len(table_names)} table(s): {', '.join(table_names)}\n")

    # --- Step 4: Write to SQLite ---
    print("[4/4] Converting tables to SQLite...")

    if sqlite_path.exists():
        sqlite_path.unlink()

    conn = sqlite3.connect(str(sqlite_path))
    conn.execute("PRAGMA journal_mode=WAL")
    conn.execute("PRAGMA foreign_keys=OFF")  # Re-enable after load if needed

    summary = []

    for table_name in table_names:
        print(f"  → {table_name}", end="", flush=True)

        try:
            table = db.getTable(table_name)
        except Exception as e:
            print(f"  [SKIPPED — could not open: {e}]")
            summary.append((table_name, 0, "SKIPPED"))
            continue

        columns = list(table.getColumns())
        col_names = [str(col.getName()) for col in columns]
        col_types = [str(col.getType().name()) for col in columns]

        # Build CREATE TABLE statement
        col_defs = ", ".join(
            f'"{name}" {map_access_type_to_sqlite(dtype)}'
            for name, dtype in zip(col_names, col_types)
        )
        create_sql = f'CREATE TABLE IF NOT EXISTS "{table_name}" ({col_defs})'

        if verbose:
            print(f"\n    SQL: {create_sql}")

        conn.execute(create_sql)

        # Build INSERT template
        placeholders = ", ".join("?" * len(col_names))
        quoted_cols = ", ".join(f'"{n}"' for n in col_names)
        insert_sql = (
            f'INSERT INTO "{table_name}" ({quoted_cols}) VALUES ({placeholders})'
        )

        # Stream rows
        row_count = 0
        batch = []
        BATCH_SIZE = 500

        for row in table:
            python_row = tuple(
                coerce_value(row.get(name), dtype)
                for name, dtype in zip(col_names, col_types)
            )
            batch.append(python_row)
            row_count += 1

            if len(batch) >= BATCH_SIZE:
                conn.executemany(insert_sql, batch)
                batch.clear()

        if batch:
            conn.executemany(insert_sql, batch)

        conn.commit()
        print(f"  [{row_count:,} rows]")
        summary.append((table_name, row_count, "OK"))

    db.close()
    conn.close()

    # --- Summary ---
    print(f"\n{'=' * 60}")
    print("  CONVERSION SUMMARY")
    print(f"{'=' * 60}")
    total_rows = 0
    for name, count, status in summary:
        status_label = "✓" if status == "OK" else "✗ SKIPPED"
        print(f"  {status_label}  {name:<40} {count:>8,} rows")
        total_rows += count
    print(f"{'=' * 60}")
    print(f"  Total rows written: {total_rows:,}")
    print(f"  Output file:        {sqlite_path}")
    print(f"  File size:          {sqlite_path.stat().st_size / 1024:.1f} KB")
    print(f"{'=' * 60}\n")
    print("Done. Run a spot-check to verify row counts and key values.")


@click.command()
@click.argument("input_path", type=click.Path(exists=True, path_type=Path))
@click.argument("output_path", type=click.Path(path_type=Path))
@click.option(
    "--jar-path",
    type=click.Path(path_type=Path),
    default=DEFAULT_JAR_PATH,
    show_default=True,
    help="Path to the Jackcess JAR file.",
)
@click.option(
    "--verbose", is_flag=True, help="Print CREATE TABLE statements and additional debug info."
)
def main(input_path: Path, output_path: Path, jar_path: Path, verbose: bool):
    """Convert a Microsoft Access .accdb file to SQLite using Jackcess."""
    if input_path.suffix.lower() != ".accdb":
        click.echo(f"WARNING: Input file does not have .accdb extension: {input_path}")

    convert(input_path, output_path, jar_path, verbose)


if __name__ == "__main__":
    main()
