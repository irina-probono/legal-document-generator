#!/usr/bin/env python3
"""Create a Word document for each row in an Excel workbook."""
import argparse
import re
from pathlib import Path

import pandas as pd
from docx import Document

FOLDER_COLUMN = "Название папки"
FILE_COLUMN = "Название файла"


def safe_name(value):
    """Return a portable, single path component or raise an error."""
    name = re.sub(r'[\\/:*?"<>|\x00-\x1f]', '_', str(value)).strip().rstrip('. ')
    if not name or name in {'.', '..'}:
        raise ValueError('Folder and file names must not be empty')
    if re.match(r'^(CON|PRN|AUX|NUL|COM[1-9]|LPT[1-9])(\..*)?$', name, re.I):
        name = '_' + name
    return name[:120].rstrip('. ')


def replace_in_paragraph(paragraph, values):
    # Work backwards so earlier character positions remain valid, including
    # when a placeholder crosses multiple Word runs.
    runs = paragraph.runs
    text = ''.join(run.text for run in runs)
    matches = list(re.finditer(r'\{([^{}]+)\}', text))
    for match in reversed(matches):
        key = match.group(1)
        if key not in values:
            continue
        start, end = match.span()
        offset = 0
        first = last = None
        for i, run in enumerate(runs):
            next_offset = offset + len(run.text)
            if first is None and offset <= start < next_offset:
                first, first_pos = i, start - offset
            if offset < end <= next_offset:
                last, last_pos = i, end - offset
                break
            offset = next_offset
        if first is None or last is None:
            continue
        replacement = values[key]
        if first == last:
            runs[first].text = runs[first].text[:first_pos] + replacement + runs[first].text[last_pos:]
        else:
            runs[first].text = runs[first].text[:first_pos] + replacement
            for i in range(first + 1, last):
                runs[i].text = ''
            runs[last].text = runs[last].text[last_pos:]


def replace_in_container(container, values):
    for paragraph in container.paragraphs:
        replace_in_paragraph(paragraph, values)
    for table in container.tables:
        for row in table.rows:
            for cell in row.cells:
                replace_in_container(cell, values)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--excel', default='Данные.xlsx', help='Input .xlsx file')
    parser.add_argument('--template', default='Шаблон_с_ключами.docx', help='Word template')
    parser.add_argument('--output', default='Результаты', help='Output directory')
    args = parser.parse_args()

    df = pd.read_excel(args.excel, dtype=str, keep_default_na=False)
    if not df.columns.is_unique:
        raise ValueError('Excel column names must be unique')
    missing = {FOLDER_COLUMN, FILE_COLUMN} - set(df.columns)
    if missing:
        raise ValueError('Missing required columns: ' + ', '.join(sorted(missing)))

    # Validate all destinations before writing anything. Existing files are
    # never overwritten; duplicate destinations require corrected input.
    output = Path(args.output)
    jobs = []
    destinations = set()
    for row_number, row in enumerate(df.to_dict(orient='records'), start=2):
        folder = safe_name(row[FOLDER_COLUMN])
        filename = safe_name(row[FILE_COLUMN])
        if filename.lower().endswith('.docx'):
            filename = filename[:-5].rstrip('. ')
            if not filename:
                raise ValueError(f'Row {row_number}: empty file name')
        destination = output / folder / (filename + '.docx')
        key = str(destination).casefold()
        if key in destinations or destination.exists():
            raise FileExistsError(f'Row {row_number}: output already exists or is duplicated: {destination}')
        destinations.add(key)
        jobs.append((row, destination))

    for data, destination in jobs:
        doc = Document(args.template)
        replace_in_container(doc, data)
        destination.parent.mkdir(parents=True, exist_ok=True)
        # Exclusive creation also guards against overwriting between the check
        # above and the write.
        with destination.open('xb') as stream:
            doc.save(stream)
        print(f'Saved: {destination}')
    print(f'Created {len(jobs)} document(s).')


if __name__ == '__main__':
    main()
