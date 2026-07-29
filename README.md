# xlsx-merger
merge multiple xlsx to one file.

```bash
Usage: merger.py [OPTIONS] FILES...

  Merge xlsx files to one.

Options:
  --help  Show this message and exit.
```

FILES accepts xlsx files and directories. A directory is expanded into the
xlsx files directly inside it. Every worksheet of every input is appended to
`merged.xlsx`. Unreadable inputs are reported and skipped, and the command
exits with status 1 when any input fails.

## Usage

```bash
uv run merger.py file1.xlsx file2.xlsx
uv run merger.py path/to/directory
```

`uv` installs Python and the dependencies on the first run. To prepare the
environment beforehand:

```bash
uv sync
```