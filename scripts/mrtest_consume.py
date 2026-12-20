"""Consume CrossReportRunner query output for runMindReportTest.bat.

Default (zero-disk): read gzip payload from stdin (runner --output-mode=pipe-gzip).
Debug (MR_DUMP_JSON=1): read the plain-JSON file passed as argv[2]
(runner --output-mode=file --export-json=...).
"""
import sys
import gzip
import json

step = sys.argv[1]
if len(sys.argv) > 2:
    with open(sys.argv[2], encoding='utf-8') as fh:
        d = json.load(fh)
else:
    d = json.loads(gzip.decompress(sys.stdin.buffer.read()))

t = d['Tables']
if step == 'tables':
    print('TABLES:', [r[0] for r in t['tbl_probe']['Rows']])
elif step == 'probe2':
    print('HDR:', t['hdr']['Rows'])
    print('PV_STATS:', t['pv_stats']['Rows'])
elif step == 'real':
    for k, v in t.items():
        print(' ', k, 'rows', len(v['Rows']))
    print('TOTAL_ROWS:', sum(len(v['Rows']) for v in t.values()))