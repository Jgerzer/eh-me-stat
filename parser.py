"""
parser.py  –  Liest den Turno Digitale und berechnet Ambulatoriums-Statistiken
"""
import re
from collections import defaultdict
from datetime import date
import openpyxl

CAT_COLORS = {
    'Ambulanz':            '#f97316',
    'Triage 1':            '#ef4444',
    'Triage 2':            '#f43f5e',
    'Bassa Intensità / 4': '#3b82f6',
    'Bassa Intensità / 6': '#60a5fa',
    'OBI':                 '#8b5cf6',
    'Orthopädie':          '#10b981',
    'Amb. 1':              '#06b6d4',
    'Amb. 2':              '#0ea5e9',
    'Amb. 3':              '#14b8a6',
    'Amb. 5':              '#84cc16',
    'Amb. 8':              '#a3e635',
    'Stazione OSS':        '#6366f1',
}

ALL_CATS = [
    'Ambulanz','Triage 1','Triage 2',
    'Bassa Intensità / 4','Bassa Intensità / 6',
    'OBI','Orthopädie',
    'Amb. 1','Amb. 2','Amb. 3','Amb. 5','Amb. 8',
    'Stazione OSS',
]

MONTH_NAMES = {
    'gennaio':1,'febbraio':2,'marzo':3,'aprile':4,
    'maggio':5,'giugno':6,'luglio':7,'agosto':8,
    'settembre':9,'ottobre':10,'novembre':11,'dicembre':12,
}

DAYS_IN_MONTH = {1:31,2:28,3:31,4:30,5:31,6:30,7:31,8:31,9:30,10:31,11:30,12:31}


def days_limit_for_sheet(sheet_name, cutoff_date):
    sn_lower = sheet_name.lower()
    year = month_num = None
    for mn, mi in MONTH_NAMES.items():
        if mn in sn_lower:
            month_num = mi
            break
    for y in range(2020, 2035):
        if str(y) in sheet_name:
            year = y
            break
    if year is None or month_num is None:
        return 31
    if date(year, month_num, 1) > cutoff_date:
        return 0
    if year == cutoff_date.year and month_num == cutoff_date.month:
        return cutoff_date.day
    total = DAYS_IN_MONTH.get(month_num, 30)
    if month_num == 2 and year % 4 == 0:
        total = 29
    return total


def detect_blocks(ws):
    oss_row = medici_row = None
    for i in range(4, ws.max_row):
        name   = ws.cell(row=i, column=2).value
        id_val = ws.cell(row=i, column=1).value
        if name and str(name).strip().upper() == 'ASSISTENTE DI SALA':
            oss_row = i
        if oss_row and id_val is None and name and str(name).strip() not in ('', '\xa0'):
            medici_row = i
            break
    return oss_row, medici_row


def norm_turnus(s):
    if not s: return None
    s = str(s).strip().upper().replace('©','').replace('\xa0','').replace(' ','')
    if not s or s == 'NONE': return None
    s = re.sub(r'^\(R\)','',s); s = re.sub(r'^\(M\)','',s); s = re.sub(r'^\*','',s)
    return s.strip() or None


def parse_ambul(raw):
    if not raw: return []
    s = str(raw).strip().upper().replace('©','').replace('\xa0','').replace(' ','')
    if not s or s == 'NONE': return []
    parts = [p.strip() for p in s.split('/') if p.strip()]
    n = len(parts)
    result = []
    for p in parts:
        w = 1.0 / n
        if p == 'OBI':                                    result.append(('OBI', w))
        elif p.startswith('OBI-') or p.startswith('OBI/'): result.append(('OBI', w))
        elif p == 'O':                                    result.append(('Orthopädie', w))
        elif p == 'G':                                    pass
        elif p in ('T1','TRIAGE','T1REP','T1(REP)'):      result.append(('Triage 1', w))
        elif p == 'T2':                                   result.append(('Triage 2', w))
        elif p == '4':                                    result.append(('Bassa Intensità / 4', w))
        elif p in ('6','OBI-6','6-REP'):                  result.append(('Bassa Intensità / 6', w))
        elif p == '1':                                    result.append(('Amb. 1', w))
        elif p == '2':                                    result.append(('Amb. 2', w))
        elif p == '3':                                    result.append(('Amb. 3', w))
        elif p == '5':                                    result.append(('Amb. 5', w))
        elif p == '8':                                    result.append(('Amb. 8', w))
        elif re.match(r'^777\d', p):                      result.append(('Stazione OSS', w))
    return result


def parse_sheet(ws_data, ws_color, sheet_name, days_limit):
    if days_limit == 0:
        return []
    day_cols = {}
    for col in range(3, 50):
        val = ws_data.cell(row=2, column=col).value
        if val is not None:
            try:
                d = int(str(val).strip())
                if 1 <= d <= 31:
                    day_cols[d] = col
            except (ValueError, TypeError):
                pass

    oss_row, medici_row = detect_blocks(ws_data)
    employees = []
    row = 4

    while row < ws_data.max_row - 1:
        name1 = ws_data.cell(row=row,   column=2).value
        name2 = ws_data.cell(row=row+1, column=2).value
        if name1 is None and name2 is None: row += 1; continue
        if name1 is None:                   row += 1; continue
        n1 = str(name1).strip()
        if not n1 or n1 in ('\xa0','') or n1.upper() in ('NOMINATIVI','ASSISTENTE DI SALA'):
            row += 2; continue

        if oss_row and row >= oss_row and (medici_row is None or row < medici_row):
            block = 'OSS'
        elif medici_row and row >= medici_row:
            block = 'Medici'
        else:
            block = 'Infermieri'

        ambul_data = {}
        turnus_data = {}
        for day_num, col in day_cols.items():
            if day_num > days_limit: continue
            ambul_val  = ws_data.cell(row=row,   column=col).value
            turnus_val = ws_data.cell(row=row+1, column=col).value
            fill = ws_color.cell(row=row, column=col).fill
            is_yellow = False
            if fill and fill.fill_type == 'solid':
                try:
                    if fill.fgColor.rgb == 'FFFFFF00': is_yellow = True
                except Exception: pass
            aval = str(ambul_val).strip() if ambul_val is not None else ''
            if aval in ('','None','\xa0'): aval = ''
            if aval or is_yellow:
                ambul_data[day_num] = (aval, is_yellow)
            tval = str(turnus_val).strip() if turnus_val is not None else ''
            if tval not in ('','None','\xa0'):
                turnus_data[day_num] = tval

        employees.append({
            'firstname': n1,
            'surname':   str(name2).strip() if name2 else '',
            'block':     block,
            'ambul':     ambul_data,
            'turnus':    turnus_data,
            'sheet':     sheet_name,
        })
        row += 2
    return employees


def compute_stats(all_raw):
    consolidated = defaultdict(lambda: {
        'ambul':{}, 'turnus':{}, 'firstname':'', 'surname':'', 'block':''
    })
    for emp in all_raw:
        kfn = emp['firstname'].upper().strip()
        ksn = emp['surname'].upper().strip()
        if not kfn or not ksn: continue
        key = (kfn, ksn)
        consolidated[key]['firstname'] = emp['firstname']
        consolidated[key]['surname']   = emp['surname']
        consolidated[key]['block']     = emp['block']
        for d, v in emp['ambul'].items():
            consolidated[key]['ambul'][f"{emp['sheet']}_{d}"] = v
        for d, v in emp['turnus'].items():
            consolidated[key]['turnus'][f"{emp['sheet']}_{d}"] = v

    bad = {'1C 2C','5 6'}
    stats_list = []
    for key, data in sorted(consolidated.items(), key=lambda x: x[1]['surname']):
        fn = data['firstname']; sn = data['surname']
        if f"{fn} {sn}" in bad or fn in ('1C','5') or sn in ('2C','6'): continue
        block = data['block']
        ambul_counts = defaultdict(float)
        facilitatore = 0

        for tv in data['turnus'].values():
            tc = norm_turnus(tv)
            if tc in ('NI','TI','TIS','TS','ANI'):
                ambul_counts['Ambulanz'] += 1

        for (av, is_yellow) in data['ambul'].values():
            if is_yellow: facilitatore += 1
            for cat, w in parse_ambul(av):
                ambul_counts[cat] += w

        total = sum(ambul_counts.values())
        if total == 0 and facilitatore == 0: continue
        stats_list.append({
            'firstname':   fn,
            'surname':     sn,
            'block':       block,
            'ambul':       {k: round(v,2) for k,v in ambul_counts.items()},
            'facilitatore': facilitatore,
            'total':       round(total, 1),
        })
    return stats_list


def parse_year(excel_bytes, year, cutoff_date=None):
    """
    Liest alle Monate eines Jahres aus den Excel-Bytes.
    Gibt (stats_list, info_string) zurück.
    """
    if cutoff_date is None:
        cutoff_date = date.today()

    import io
    wb_data  = openpyxl.load_workbook(io.BytesIO(excel_bytes), data_only=True)
    wb_color = openpyxl.load_workbook(io.BytesIO(excel_bytes))

    target_sheets = []
    for sn in wb_data.sheetnames:
        if str(year) not in sn: continue
        for mn in MONTH_NAMES:
            if mn in sn.lower():
                target_sheets.append(sn)
                break

    all_raw = []
    sheet_info = []
    for sn in target_sheets:
        dl = days_limit_for_sheet(sn, cutoff_date)
        if dl == 0: continue
        emps = parse_sheet(wb_data[sn], wb_color[sn], sn, dl)
        all_raw.extend(emps)
        sheet_info.append(f"{sn} (Tag 1–{dl})")

    stats = compute_stats(all_raw)
    info = f"{year}: {len(stats)} Mitarbeiter aus {len(sheet_info)} Monaten"
    return stats, info
