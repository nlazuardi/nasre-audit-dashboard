from datetime import date, datetime
from io import BytesIO
from numbers import Real
import math
import re

import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.utils import get_column_letter
from openpyxl.utils.datetime import from_excel

NO = 'No'
DOC = 'Dokumen / data'
REQUEST = 'Tgl Permintaan dokumen'
FULFILLED = 'Tgl Pemenuhan dokumen'
PIC = 'PIC Divisi'
STATUS = 'Status Pemenuhan'
PCT = 'Prosentase Pemenuhan Dokumen'
DUE = 'SLA · Tenggat'
AGE = 'SLA · Durasi (hari)'
LEFT = 'SLA · Sisa (hari)'
SLA = 'SLA · Status'
UNSET = 'Perlu verifikasi'
PICS_MISSING = 'Belum ditetapkan'
STATES = ['Selesai', 'Sebagian', 'Belum', UNSET]
BASE = [NO, DOC, REQUEST, FULFILLED, PIC, STATUS, PCT]
MONTH_MAP = {name: i for i, names in enumerate([
    'jan januari january', 'feb februari february', 'mar maret march', 'apr april', 'mei may',
    'jun juni june', 'jul juli july', 'agu ags agt agustus aug august', 'sep sept september',
    'okt oktober oct october', 'nov november', 'des desember dec december',
], 1) for name in names.split()}


class DataError(ValueError):
    pass


def normalized(value):
    return ' '.join(str(value or '').casefold().split())


def find_header(tab, canonical):
    required = {NO, DOC, REQUEST, FULFILLED, STATUS, PCT}
    rows = tab.iter_rows(max_row=80, max_col=13, values_only=True)
    try:
        for index, row in enumerate(rows, 1):
            if required <= {canonical.get(normalized(value)) for value in row}:
                return index, row
    finally:
        rows.close()
    return None


def read_tracker(payload, sheet=None):
    try:
        wb = load_workbook(BytesIO(payload), data_only=True, read_only=True)
    except Exception as exc:
        raise DataError('File bukan XLSX yang dapat dibaca. Periksa unduhan atau password file.') from exc
    try:
        canonical = {normalized(col): col for col in BASE}
        canonical[normalized('Persentase Pemenuhan Dokumen')] = PCT
        sheet = (sheet or '').strip()
        worksheets = [tab for tab in wb.worksheets if not sheet or tab.title == sheet]
        if sheet and not worksheets:
            raise DataError(f'Tab {sheet!r} tidak ditemukan. Hapus [excel].sheet agar dashboard mencari tab otomatis.')
        matches = [(tab, match) for tab in worksheets if (match := find_header(tab, canonical))]
        if not matches:
            raise DataError('Tidak ada tab daftar permintaan audit. Periksa apakah file Excel memuat nomor, dokumen, tanggal permintaan dan pemenuhan, status, serta persentase pemenuhan.')
        if len(matches) > 1:
            candidates = ', '.join(tab.title for tab, _ in matches)
            raise DataError(f'Beberapa tab berisi daftar permintaan: {candidates}. Isi [excel].sheet dengan nama tab yang ingin dipakai.')
        tab, (header_row, header) = matches[0]
        iterator = tab.iter_rows(min_row=header_row + 1, max_col=13, values_only=True)
        originals, names, used = [], [], set()
        for i, value in enumerate(header, 1):
            original = ' '.join(str(value or '').split())
            name = canonical.get(normalized(original), original or f'Kolom {get_column_letter(i)} (tanpa judul)')
            base, suffix = name, 2
            while name in used or name in (DUE, AGE, LEFT, SLA):
                name = f'{base} ({suffix})'
                suffix += 1
            used.add(name)
            names.append(name)
            originals.append((name, original or name))
        rows = []
        for row in iterator:
            item = dict(zip(names, row))
            raw_no = str(item.get(NO) or '').strip()
            if re.fullmatch(r'[0-9]+(?:\.0+)?', raw_no) and normalized(item.get(DOC)):
                rows.append(item)
        df = pd.DataFrame(rows, columns=names, dtype=object)
        if PIC not in df:
            df[PIC] = None
            originals.append((PIC, PIC))
        return df, originals, wb.epoch
    finally:
        wb.close()


def parse_date(value, epoch):
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    if isinstance(value, Real) and not isinstance(value, bool):
        try:
            parsed = from_excel(value, epoch)
            return parsed.date() if isinstance(parsed, datetime) else None
        except (ValueError, OverflowError):
            return None
    if not isinstance(value, str):
        return None
    text = value.strip().lower()
    match = re.fullmatch(r'(\d{1,2})\s+([a-z]+)\.?\s+(\d{4})', text)
    try:
        if match and match[2] in MONTH_MAP:
            return date(int(match[3]), MONTH_MAP[match[2]], int(match[1]))
        if re.match(r'^\d{4}-\d{2}-\d{2}', text):
            return datetime.fromisoformat(text.upper()).date()
        for fmt in ('%d/%m/%Y', '%d-%m-%Y', '%d.%m.%Y'):
            try:
                return datetime.strptime(text, fmt).date()
            except ValueError:
                pass
    except ValueError:
        pass
    return None


def progress(value):
    if value is None or isinstance(value, bool):
        return None
    text = str(value).strip().replace(',', '.')
    is_percent = text.endswith('%')
    try:
        number = float(text.rstrip('%').strip())
    except ValueError:
        return None
    if is_percent or number > 1:
        number /= 100
    return number if math.isfinite(number) and 0 <= number <= 1 else None


def annotate(raw, epoch, today, days, workdays, holidays):
    start = raw[REQUEST].map(lambda value: parse_date(value, epoch))
    finish = raw[FULFILLED].map(lambda value: parse_date(value, epoch))
    states = raw[STATUS].map(lambda value: {s.casefold(): s for s in STATES}.get(normalized(value), UNSET))
    fractions = raw[PCT].map(progress).astype(float)
    pics = raw[PIC].map(lambda value: str(value).strip() if normalized(value) else PICS_MISSING)
    offset = pd.offsets.CustomBusinessDay(n=days, holidays=holidays)
    dues, ages, lefts, sla_states = [], [], [], []
    for opened, closed, state in zip(start, finish, states):
        due, age, left = None, None, None
        label = 'Tanggal permintaan belum valid'
        if opened is not None:
            due = (opened + offset).date() if workdays else opened + pd.Timedelta(days=days)
            end = closed if state == 'Selesai' else today
            if opened > today:
                label = 'Tanggal permintaan di masa depan'
            elif end is None or end < opened or end > today:
                label = 'Tanggal pemenuhan belum valid'
            else:
                age = (end - opened).days
                left = (due - end).days
                if workdays:
                    count = lambda a, b: len(pd.bdate_range(a, b, freq=pd.offsets.CustomBusinessDay(holidays=holidays), inclusive='right')) if a < b else 0
                    age = count(opened, end)
                    left = count(end, due) if end <= due else -count(due, end)
                if state == 'Selesai':
                    label = 'Selesai terlambat' if end > due else 'Tepat waktu'
                elif end > due:
                    label = 'Lewat SLA'
                elif end == due:
                    label = 'Jatuh tempo hari ini'
                else:
                    label = 'Dalam SLA'
        dues.append(due)
        ages.append(age)
        lefts.append(left)
        sla_states.append(label)
    view = raw.assign(**{DUE: dues, AGE: pd.array(ages, dtype='Int64'), LEFT: pd.array(lefts, dtype='Int64'), SLA: sla_states})
    return view, states, fractions, pics


def export_xlsx(frame, originals):
    wb = Workbook()
    ws = wb.active
    ws.title = 'Pending'
    headers = dict(originals)
    ws.append([headers.get(col, col) for col in frame.columns])
    for row in frame.itertuples(index=False, name=None):
        values = [None if pd.isna(value) else value for value in row]
        ws.append(values)
        for cell, value in zip(ws[ws.max_row], values):
            if isinstance(value, str):
                cell.data_type = 's'
    for cell in ws[1]:
        cell.data_type = 's'
    ws.freeze_panes = 'C2'
    ws.auto_filter.ref = ws.dimensions
    output = BytesIO()
    wb.save(output)
    return output.getvalue()
