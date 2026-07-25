#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
build_ppm_data.py — สร้างไฟล์ข้อมูลจริงสำหรับ PPM-Dashboard.html

แปลง (1) ไฟล์ความก้าวหน้า CSV (ส่งออก/กรอกจาก NRIIS หรือรายงานงวด) และ
(2) ไฟล์งบประมาณ Excel (.xlsx) ให้เป็น  ppm-data.js  ที่แดชบอร์ดโหลดอัตโนมัติ
ผ่าน  window.PPM_DATA  (ลำดับความสำคัญ: การแก้ในหน้า > ppm-data.js > ค่าตั้งต้น)

ใช้เฉพาะไลบรารีมาตรฐานของ Python (zipfile + xml) — ไม่ต้องติดตั้ง openpyxl/pandas
ให้สอดคล้องกับ Web/CISS/build_data.py ในเวิร์กสเปซนี้

การใช้งาน
    python3 build_ppm_data.py ppm-progress.csv
    python3 build_ppm_data.py ppm-progress.csv --budget "งบประมาณ HAPS (1).xlsx"
    python3 build_ppm_data.py --budget "งบประมาณ HAPS (1).xlsx"        # เฉพาะงบ
    python3 build_ppm_data.py ppm-progress.csv -o ppm-data.js

รูปแบบไฟล์ CSV (เหมือนปุ่ม “ดาวน์โหลดเทมเพลต CSV” ในแดชบอร์ด)
    section,key,value,value2
    deliverable,D1,done,100            # สถานะ + %
    meta,current_month,6               # เดือนรายงาน 1–12
    budget,spent,3600000               # งบใช้จ่ายจริงสะสม (บาท)
    installment,1,released             # สถานะงวดเบิกจ่าย
    techkpi,altitude,0.85              # ค่าที่วัดได้หลังทดสอบ D6/D7
"""
import sys, os, csv, json, re, zipfile, argparse, datetime
import xml.etree.ElementTree as ET

NS = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
IDS = ['D1', 'D2', 'D3', 'D4', 'D5', 'D6', 'D7']
TECH_KEYS = ['altitude', 'range', 'endurance', 'datarate']

STATUS_SYN = {
    'planned': 'planned', 'notstarted': 'planned', 'ยังไม่เริ่ม': 'planned',
    'progress': 'progress', 'inprogress': 'progress', 'ดำเนินการ': 'progress',
    'กำลังดำเนินการ': 'progress', 'ongoing': 'progress',
    'risk': 'risk', 'atrisk': 'risk', 'เสี่ยง': 'risk',
    'delayed': 'delayed', 'delay': 'delayed', 'ล่าช้า': 'delayed',
    'done': 'done', 'complete': 'done', 'completed': 'done',
    'เสร็จ': 'done', 'เสร็จสิ้น': 'done',
}


def norm_status(s):
    if s is None:
        return None
    return STATUS_SYN.get(re.sub(r'\s+', '', str(s)).lower())


def parse_pct(x):
    x = str(x or '').strip()
    if x == '':
        return None
    try:
        n = float(x.rstrip('%'))
    except ValueError:
        return None
    if not x.endswith('%') and 0 < n <= 1:
        n *= 100
    return max(0.0, min(100.0, n))


def parse_num(x):
    x = re.sub(r'[,\s฿]', '', str(x or ''))
    try:
        return float(x)
    except ValueError:
        return 0.0


# ---------- progress CSV ----------
def read_progress(path):
    tr = {'del': {}, 'released': [], 'techkpi': {}}
    with open(path, encoding='utf-8-sig', newline='') as f:
        for row in csv.reader(f):
            if not row or not row[0].strip() or row[0].strip().startswith('#'):
                continue
            sec = row[0].strip().lower()
            key = row[1].strip() if len(row) > 1 else ''
            v = row[2].strip() if len(row) > 2 else ''
            v2 = row[3].strip() if len(row) > 3 else ''
            if sec == 'section':
                continue
            if sec == 'deliverable':
                did = key.upper()
                if did not in IDS:
                    continue
                d = tr['del'].setdefault(did, {})
                st = norm_status(v)
                if st:
                    d['status'] = st
                p = parse_pct(v2 if v2 != '' else ('' if st else v))
                if p is not None:
                    d['pct'] = round(p)
                if d.get('pct', 0) >= 100:
                    d['status'] = 'done'
            elif sec == 'meta':
                if 'month' in key:
                    tr['curMonth'] = max(0, min(12, int(parse_num(v))))
                elif 'kickoff' in key or 'start' in key:
                    if v:
                        tr['kickoff'] = v
            elif sec == 'budget':
                if 'spen' in key:
                    tr['spent'] = parse_num(v)
            elif sec == 'installment':
                n = int(parse_num(key))
                rel = bool(re.search(r'released|เบิก|จ่าย|yes|true|^1$', v.lower()))
                if rel and n not in tr['released']:
                    tr['released'].append(n)
            elif sec == 'techkpi':
                if v != '' and key.lower() in TECH_KEYS:
                    try:
                        tr['techkpi'][key.lower()] = float(v)
                    except ValueError:
                        pass
    return tr


# ---------- budget xlsx ----------
def _shared_strings(z):
    out = []
    if 'xl/sharedStrings.xml' in z.namelist():
        root = ET.fromstring(z.read('xl/sharedStrings.xml'))
        for si in root.findall(NS + 'si'):
            out.append(''.join(t.text or '' for t in si.iter(NS + 't')))
    return out


def _rows(z, sst):
    name = next(n for n in z.namelist()
                if re.match(r'xl/worksheets/sheet\d+\.xml', n))
    ws = ET.fromstring(z.read(name))
    for row in ws.iter(NS + 'row'):
        cells = []
        for c in row.findall(NS + 'c'):
            vnode = c.find(NS + 'v')
            val = ''
            if vnode is not None:
                val = sst[int(vnode.text)] if c.get('t') == 's' else vnode.text
            cells.append(val)
        yield cells


def read_budget(path):
    """คืน (funding_list, total) — best effort จากบล็อกสรุป ‘9. สรุปงบประมาณ’."""
    z = zipfile.ZipFile(path)
    sst = _shared_strings(z)
    agency = priv_cash = priv_kind = None
    for cells in _rows(z, sst):
        label = next((c for c in cells if isinstance(c, str) and c.strip()), '')
        # leftmost data column holds the summary value; ignore helper columns to its right
        big = [n for n in (parse_num(c) for c in cells
                           if c not in (None, '') and re.match(r'^[\d,]+\.?\d*$', str(c).replace(' ', '')))
               if n > 1000]
        if not big:
            continue
        first = big[0]
        if ('บพข' in label and 'in cash' in label) or '8.1' in label:
            agency = first
        elif 'in cash' in label and ('รวม' in label or '-' in label):
            priv_cash = first
        elif 'in kind' in label and ('รวม' in label or '-' in label):
            priv_kind = first
    if not (agency and priv_cash and priv_kind):
        print('  ⚠ ไม่พบยอดงบครบ (บพข./in cash/in kind) — ข้ามการอัปเดตงบ', file=sys.stderr)
        return None, None
    funding = [
        {'th': 'บพข. (in cash)', 'en': 'PMUC (in cash)', 'val': agency, 'color': 'var(--c1)'},
        {'th': 'Innova — in cash', 'en': 'Innova — in cash', 'val': priv_cash, 'color': 'var(--c3)'},
        {'th': 'Innova — in kind', 'en': 'Innova — in kind', 'val': priv_kind, 'color': 'var(--c5)'},
    ]
    return funding, agency + priv_cash + priv_kind


def main():
    ap = argparse.ArgumentParser(description='Build ppm-data.js for PPM-Dashboard.html')
    ap.add_argument('progress', nargs='?', help='ไฟล์ความก้าวหน้า CSV')
    ap.add_argument('--budget', help='ไฟล์งบประมาณ .xlsx (ไม่บังคับ)')
    ap.add_argument('-o', '--out', default='ppm-data.js', help='ไฟล์ผลลัพธ์ (ค่าเริ่มต้น ppm-data.js)')
    a = ap.parse_args()
    if not a.progress and not a.budget:
        ap.error('ต้องระบุไฟล์ CSV ความก้าวหน้า และ/หรือ --budget อย่างน้อยหนึ่งอย่าง')

    payload = {'generated': datetime.datetime.now().strftime('%Y-%m-%d %H:%M')}

    if a.progress:
        print('อ่านความก้าวหน้า:', a.progress)
        payload['tracking'] = read_progress(a.progress)
        done = sum(1 for d in payload['tracking']['del'].values() if d.get('pct', 0) >= 100)
        print(f'  สิ่งส่งมอบที่อัปเดต {len(payload["tracking"]["del"])} รายการ · เสร็จ {done} · '
              f'เดือน {payload["tracking"].get("curMonth", "-")} · ใช้จ่าย {payload["tracking"].get("spent", 0):,.0f} ฿')

    if a.budget:
        print('อ่านงบประมาณ:', a.budget)
        funding, total = read_budget(a.budget)
        if funding:
            payload['funding'] = funding
            for f in funding:
                print(f'  {f["en"]:20s} {f["val"]:>12,.0f} ฿')
            print(f'  {"TOTAL":20s} {total:>12,.0f} ฿')

    js = ('// generated by build_ppm_data.py — DO NOT edit by hand\n'
          '// regenerate:  python3 build_ppm_data.py ppm-progress.csv --budget "…​.xlsx"\n'
          'window.PPM_DATA = Object.assign(window.PPM_DATA || {}, ' + json.dumps(payload, ensure_ascii=False, indent=2) + ');\n')
    with open(a.out, 'w', encoding='utf-8') as f:
        f.write(js)
    print('เขียนไฟล์:', os.path.abspath(a.out), '→ วางข้าง PPM-Dashboard.html แล้วเปิดใหม่')


if __name__ == '__main__':
    main()
