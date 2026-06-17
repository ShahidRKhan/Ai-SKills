#!/usr/bin/env python3
"""Convert a StatusPage-style incident/outage JSON export into a formatted Excel list.

Usage:
    python outage_to_excel.py <input.json> [output.xlsx]

If output is omitted, it defaults to "<input>_list.xlsx" next to the input file.

Expected input: a JSON array of incident objects (StatusPage incidents export),
each optionally containing: id, name, impact, created_at, resolved_at, components[].name
The script is defensive about missing fields and falls back gracefully.
"""
import json
import sys
import os
from datetime import datetime
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment

HEADERS = ['DateTime', 'Month', 'Year', 'Incident ID', 'Outage summary',
           'componentName', 'Outage type', 'Outage duration']
WIDTHS = [22, 12, 8, 16, 55, 60, 14, 16]


def parse_dt(s):
    if not s:
        return None
    try:
        return datetime.fromisoformat(s.replace('Z', '+00:00'))
    except ValueError:
        return None


def duration(start, end):
    a, b = parse_dt(start), parse_dt(end)
    if not a or not b:
        return ''
    secs = int((b - a).total_seconds())
    if secs <= 0:
        return '0m'
    days, rem = divmod(secs, 86400)
    hours, rem = divmod(rem, 3600)
    mins = rem // 60
    parts = []
    if days:
        parts.append(f'{days}d')
    if hours:
        parts.append(f'{hours}h')
    if mins or not parts:
        parts.append(f'{mins}m')
    return ' '.join(parts)


def build_rows(data):
    rows = []
    for inc in data:
        if not isinstance(inc, dict):
            continue
        created = inc.get('created_at', '') or ''
        dt = parse_dt(created)
        comps = inc.get('components') or []
        comp_names = '; '.join(c.get('name', '') for c in comps if isinstance(c, dict))
        rows.append((
            created,
            dt.strftime('%B') if dt else '',
            dt.year if dt else '',
            inc.get('id', '') or '',
            inc.get('name', '') or '',
            comp_names,
            inc.get('impact') or 'none',
            duration(created, inc.get('resolved_at')),
        ))
    rows.sort(key=lambda r: r[0])
    return rows


def write_excel(rows, out_path):
    wb = Workbook()
    ws = wb.active
    ws.title = 'Outages'
    ws.append(HEADERS)
    for c in ws[1]:
        c.font = Font(bold=True, color='FFFFFF', name='Arial')
        c.fill = PatternFill('solid', start_color='1F4E78')
        c.alignment = Alignment(horizontal='left', vertical='center')
    for r in rows:
        ws.append(list(r))
    for row in ws.iter_rows(min_row=2):
        for c in row:
            c.font = Font(name='Arial')
            c.alignment = Alignment(vertical='top', wrap_text=True)
    for col_letter, w in zip('ABCDEFGH', WIDTHS):
        ws.column_dimensions[col_letter].width = w
    ws.freeze_panes = 'A2'
    ws.auto_filter.ref = f'A1:H{ws.max_row}'
    wb.save(out_path)


def main():
    if len(sys.argv) < 2:
        print('Usage: python outage_to_excel.py <input.json> [output.xlsx]')
        sys.exit(1)
    in_path = sys.argv[1]
    if len(sys.argv) >= 3:
        out_path = sys.argv[2]
    else:
        base = os.path.splitext(in_path)[0]
        out_path = f'{base}_list.xlsx'
    with open(in_path, encoding='utf-8') as f:
        data = json.load(f)
    if isinstance(data, dict):
        data = data.get('incidents') or data.get('data') or [data]
    rows = build_rows(data)
    write_excel(rows, out_path)
    print(f'Wrote {len(rows)} incidents to {out_path}')


if __name__ == '__main__':
    main()
