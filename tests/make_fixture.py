#!/usr/bin/env python3
"""Generate SYNTHETIC test exports (fake serials, no customer data).

  python3 tests/make_fixture.py OUT_DIR
writes  fixture_full_products_1_5_2026.xlsx  and  fixture_serialonly_products_1_5_2026.xlsx
"""
import os, sys
import openpyxl

out = sys.argv[1] if len(sys.argv) > 1 else '.'
os.makedirs(out, exist_ok=True)
FULL = ['Serial Number', 'Product Model', 'Description', 'Unit Expiration Date', 'Registration Date',
        'Support Type', 'Support Level', 'Activation Date', 'Expiration Date']

wb = openpyxl.Workbook(); ws = wb.active; ws.title = 'products'; ws.append(FULL)
types = ['Firmware & General Updates', 'Enhanced Support', 'Telephone Support', 'Advanced Malware Protection']
# Clean serial
for t in types:
    ws.append(['FGTEST0000000001', 'FortiGate-60F', 'test', '2027-03-01', '2024-03-01', t, '24x7', '2024-03-01', '2027-03-01'])
# Mismatch serial: one odd license, one Return to Factory row (must be ignored), one Excel-serial date
for t in types:
    ws.append(['FGTEST0000000002', 'FortiGate-60F', 'test', '2028-06-30', '2025-06-30', t, '24x7', '2025-06-30', '2028-06-30'])
ws.append(['FGTEST0000000002', 'FortiGate-60F', 'test', '2026-01-15', '2025-06-30', 'FortiSandbox Cloud', 'Web/Online', '2025-06-30', 46037])
ws.append(['FGTEST0000000002', 'FortiGate-60F', 'test', '2026-06-30', '2025-06-30', 'Hardware', 'Return To Factory', '2025-06-30', '2026-06-30'])
# No-coverage serial
ws.append(['FAPTEST000000003', 'FortiAP-231F', 'test', 'No coverage', '2023-01-01', 'Hardware', 'Return To Factory', '2023-01-01', '2024-01-01'])
wb.save(os.path.join(out, 'fixture_full_products_1_5_2026.xlsx'))

wb = openpyxl.Workbook(); ws = wb.active; ws.title = 'products'; ws.append(FULL[:5])
ws.append(['FGTEST0000000001', 'FortiGate-60F', 'test', '2027-03-01', '2024-03-01'])
ws.append(['FAPTEST000000003', 'FortiAP-231F', 'test', 'No coverage', '2023-01-01'])
wb.save(os.path.join(out, 'fixture_serialonly_products_1_5_2026.xlsx'))
print('ok')
