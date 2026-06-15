# accdb2sqlite

Convert Microsoft Access `.accdb` files to SQLite databases.

Uses the [Jackcess](https://jackcess.sourceforge.io/) Java library (via [JPype](https://jpype.readthedocs.io/)) for high-fidelity `.accdb` reading — no ODBC drivers or Windows required.

## Prerequisites

- **Python 3.10+**
- **Java 8+** — install from [Adoptium](https://adoptium.net/) or your package manager
- **Poetry** — install from [python-poetry.org](https://python-poetry.org/docs/#installation)

### macOS note

If you see `JVM DLL not found`, the bundled Java applet plugin isn't a full JDK. Install a proper JDK:

```bash
brew install openjdk
```

Then either add it to your `PATH` or set `JAVA_HOME`:

```bash
export JAVA_HOME="$(brew --prefix openjdk)/libexec/openjdk.jdk/Contents/Home"
```

## Installation

```bash
poetry install
```

The required Jackcess JARs are downloaded automatically on first run to `~/.cache/jackcess/`.

## Usage

```bash
accdb2sqlite input.accdb output.db
```

### Options

| Flag | Description |
|---|---|
| `--jar-path PATH` | Custom path to the Jackcess JAR (default: `~/.cache/jackcess/jackcess-4.0.5.jar`) |
| `--verbose` | Print `CREATE TABLE` statements and additional debug info |
| `--help` | Show help and exit |

### Examples

```bash
# Basic conversion
accdb2sqlite mydata.accdb mydata.db

# Verbose output to see generated SQL
accdb2sqlite mydata.accdb mydata.db --verbose

# Use a specific Jackcess JAR
accdb2sqlite mydata.accdb mydata.db --jar-path /opt/jars/jackcess-4.0.5.jar
```

## Type mapping

| Access type | SQLite affinity | Notes |
|---|---|---|
| BOOLEAN | INTEGER | 0 or 1 |
| BYTE, INT, LONG | INTEGER | |
| FLOAT, DOUBLE | REAL | |
| NUMERIC, CURRENCY | TEXT | Preserves exact decimal precision |
| TEXT, MEMO, GUID | TEXT | |
| SHORT_DATE_TIME | TEXT | ISO 8601 format |
| BINARY, OLE | BLOB | |
