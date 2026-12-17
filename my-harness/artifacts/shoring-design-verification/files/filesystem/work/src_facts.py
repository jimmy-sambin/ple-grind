"""Targeted extraction of the few remaining source facts, writing to JSON (no bulk printing)."""
import json, pymupdf, re

facts = {}
# Groundwater monitoring table from Boring Logs Appendix A (last rounds) - find lines with 'El. 73' and dates
d = pymupdf.open('/filesystem/Birchwood/PackageA/01_Geotech/Boring_Logs_and_GW_Monitoring_B01-B09.pdf')
hits = []
for i, p in enumerate(d):
    t = p.get_text()
    for ln in t.splitlines():
        if re.search(r'(deep|standpipe|piezometer|B-04|B-08)', ln) and re.search(r'73[6-9]\.\d', ln):
            hits.append((i+1, ln.strip()))
facts['gw_table_lines'] = hits[:40]
json.dump(facts, open('src_facts.json','w'), indent=1)
print('pages', len(d), 'gw hits', len(hits))
for h in hits[:25]: print(h)
