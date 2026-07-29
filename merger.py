import sys
from pathlib import Path

import click
from openpyxl import Workbook, load_workbook
from openpyxl.worksheet.worksheet import Worksheet

OUTPUT_FILENAME = 'merged.xlsx'
XLSX_SUFFIX = '.xlsx'
LOCK_FILE_PREFIX = '~$'


def is_mergeable(path: Path) -> bool:
    """ Return True if the path looks like a readable xlsx file. """

    return (
        path.is_file()
        and path.suffix.lower() == XLSX_SUFFIX
        and not path.name.startswith(LOCK_FILE_PREFIX)
    )


def collect_files(paths: tuple[str, ...], exclude: Path) -> tuple[list[Path], int]:
    """ Expand directories into xlsx files.

    Returns the files to merge and the number of unusable arguments.
    """

    files: list[Path] = []
    errors = 0

    for raw in paths:
        path = Path(raw)
        if path.is_dir():
            found = sorted(child for child in path.iterdir() if is_mergeable(child))
            if not found:
                click.echo(f'no xlsx file in directory: {path}', err=True)
            files.extend(found)
        elif path.is_file():
            files.append(path)
        else:
            click.echo(f'no such file or directory: {path}', err=True)
            errors += 1

    # Drop duplicates and the output file itself, so that re-running does not
    # merge the previous result into the new one. Paths are compared resolved
    # but reported as given.
    unique: dict[Path, Path] = {}
    for path in files:
        resolved = path.resolve()
        if resolved != exclude:
            unique.setdefault(resolved, path)

    return list(unique.values()), errors


def copy_worksheet(source: Worksheet, target: Worksheet) -> None:
    """ Copy every non-empty cell value from source to target. """

    for row in source.iter_rows():
        for cell in row:
            if cell.value is not None:
                target[cell.coordinate].value = cell.value


def append_workbook(target: Workbook, path: Path) -> bool:
    """ Append every worksheet of the file to the target workbook.

    Returns False if the file cannot be read. Sheets added before a failure are
    rolled back, so a broken file never leaves half-copied data behind.
    """

    source = None
    added: list[Worksheet] = []

    try:
        # Only cell values are copied, so the VBA archive is never needed and
        # keeping it would only waste memory.
        source = load_workbook(path)
        for worksheet in source.worksheets:
            sheet = target.create_sheet()
            added.append(sheet)
            copy_worksheet(worksheet, sheet)
        return True
    except Exception as error:
        for sheet in added:
            target.remove(sheet)
        click.echo(f'  skipped: {type(error).__name__}: {error}', err=True)
        return False
    finally:
        if source is not None:
            source.close()


def save_workbook(workbook: Workbook, output: Path) -> None:
    """ Save the workbook, replacing the output file only on success.

    Writing to a temporary file first keeps a previous result intact when the
    output is locked, for example while it is open in Excel.
    """

    temp = output.with_name(f'.{output.name}.tmp')

    try:
        workbook.save(temp)
        temp.replace(output)
    except OSError as error:
        try:
            temp.unlink(missing_ok=True)
        except OSError:
            pass
        raise click.ClickException(f'cannot save {output.name}: {error}')


@click.command()
@click.argument('files', nargs=-1, required=True, type=click.Path())
def merge(files: tuple[str, ...]) -> None:
    """ Merge xlsx files to one. """

    output = Path(OUTPUT_FILENAME).resolve()
    targets, errors = collect_files(files, output)
    if not targets:
        raise click.ClickException('no xlsx file to merge.')

    wb = Workbook()
    wb.remove(wb.worksheets[0])

    for path in targets:
        click.echo(str(path))
        if not append_workbook(wb, path):
            errors += 1

    if not wb.worksheets:
        raise click.ClickException('no worksheet was merged.')

    save_workbook(wb, output)
    click.echo(f'{len(wb.worksheets)} sheet(s) merged into {output.name}')

    if errors:
        click.echo(f'{errors} input(s) failed.', err=True)
        sys.exit(1)


if __name__ == '__main__':
    merge()