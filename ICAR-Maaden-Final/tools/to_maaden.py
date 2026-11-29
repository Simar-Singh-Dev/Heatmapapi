"""Turn the native ENG export of the ICAR tabs into the Maaden import file.

python to_maaden.py <eng export .json> <out .json> [--ds-id 1] [--ds-name AssetIntellect-Portal] [--eng-ds 137] [--keep-prefix]
 - drops the ICAR settings tab (and links / buttons that point at it)
 - data source 137 (ENG 'simar sql') -> 1 ('AssetIntellect-Portal')
 - tab names 'ICAR Review - X' -> 'ICAR - X' (slide-out buttons and chart drills follow by name)
 - discussion wiki set -> Maaden roles, no ENG element path
 - ENG user names / dates / URL removed
"""
import json, re, sys, argparse
from copy import deepcopy

ap = argparse.ArgumentParser()
ap.add_argument('src'); ap.add_argument('out')
ap.add_argument('--ds-id', type=int, default=1); ap.add_argument('--ds-name', default='AssetIntellect-Portal')
ap.add_argument('--eng-ds', type=int, default=137)
ap.add_argument('--ds-conn', default='provider=SQLOLEDB;data source=DC3-DBAS-LOBA;initial catalog=AIPortal;Integrated Security=SSPI')
ap.add_argument('--prefix-from', default='ICAR Review - '); ap.add_argument('--prefix-to', default='ICAR - ')
ap.add_argument('--maaden-roles', action='store_true', default=True)
ap.add_argument('--eng-test', action='store_true', help='keep the ENG data source (test import on eng)')
a = ap.parse_args()

d = json.load(open(a.src, encoding='utf-8-sig'))
tabs = d['model']
drop_tabs = [t for t in tabs if re.search(r'settings$', t['name'], re.I)]
drop_tab_ids = {t['id'] for t in drop_tabs}
drop_sec_ids = {s['id'] for t in drop_tabs for s in t['sections']}
tabs = [t for t in tabs if t['id'] not in drop_tab_ids]
drop_names = {t['name'] for t in drop_tabs}

report = {'dropped_tabs': sorted(drop_names), 'ds_mapped': 0, 'links_dropped': 0, 'buttons_dropped': 0}

# dead links left on ENG (deletes are off there): old chart -> 'Matching ICARs' links and the KPI-tile link (tiles can't be clicked)
DEAD_LINK_NAMES = ('ICAR 16040 to 98136', 'ICAR 16041 to 98136', 'ICAR 16042 to 98136', 'ICAR 16043 to 98136', 'ICAR 16044 to 98136',
                   'ICAR drill 16065 to KPI details',
                   # the old 'X details' button rows (now KPI tiles / a hint line)
                   'ICAR 98131 to 98142', 'ICAR 98132 to 98142', 'ICAR 98133 to 98142', 'ICAR 98134 to 98142', 'ICAR 98135 to 98142')
dead_ids = set()
for t in tabs:
    ic = t.get('interconnections') or []
    dead_ids |= {x['id'] for x in ic if x.get('name') in DEAD_LINK_NAMES}
    t['interconnections'] = [x for x in ic if x.get('name') not in DEAD_LINK_NAMES]
    for s in t['sections']:
        st = s.get('setting') or {}
        for key in ('Subscription', 'subscription'):
            if isinstance(st.get(key), list):
                st[key] = [x for x in st[key] if int(x.get('Id', x.get('id', 0)) or 0) not in dead_ids]
        if s.get('aI_PortalPageContentTypeId') == 14 and str((st.get('MainTypeId') or st.get('mainTypeId'))) == '10':
            for key in ('DrillDownOptions', 'drillDownOptions'):
                if key in st: st[key] = []
report['dead_links_dropped'] = len(dead_ids)

# links that touch the dropped tab
for t in tabs:
    ic = t.get('interconnections') or []
    keep = [x for x in ic if x.get('publisherSectionId') not in drop_sec_ids and x.get('subscriberSectionId') not in drop_sec_ids
            and x.get('publisherTabId') not in drop_tab_ids and x.get('subscriberTabId') not in drop_tab_ids]
    report['links_dropped'] += len(ic) - len(keep)
    t['interconnections'] = keep
    for s in t['sections']:
        st = s.get('setting') or {}
        for key in ('Buttons', 'buttons'):
            if isinstance(st.get(key), list):
                b0 = st[key]
                st[key] = [b for b in b0 if (b.get('SlideOutTargetName') or b.get('slideOutTargetName')) not in drop_names]
                report['buttons_dropped'] += len(b0) - len(st[key])

ds_id = a.eng_ds if a.eng_test else a.ds_id
def walk(n):
    if isinstance(n, dict):
        if 'connectionString' in n and str(n.get('id')) == str(a.eng_ds) and not a.eng_test:
            n.update(id=a.ds_id, name=a.ds_name, connectionString=a.ds_conn, username='', password='')
            report['ds_defs'] = report.get('ds_defs', 0) + 1
        for k, v in list(n.items()):
            kl = k.lower()
            if kl.endswith('datasourceid') and kl not in ('asdatasourceid',) and str(v) == str(a.eng_ds):
                n[k] = ds_id if isinstance(v, int) else str(ds_id); report['ds_mapped'] += 1
            elif kl in ('createdby', 'updatedby', 'modifiedby') and isinstance(v, str) and '\\' in v:
                n[k] = None
            elif kl == 'sectionelementpath':
                n[k] = None
            else:
                walk(v)
    elif isinstance(n, list):
        for x in n: walk(x)
walk(tabs)

MAADEN_ROLES = [  # id, name, edit
    (1, 'Super Admin', True), (2, 'Admin', True), (95, 'DS-Support', True), (99, 'Manager', True),
    (4, 'Supervisor', True), (5, 'General User', True), (100, 'Operator', True), (3, 'Read Only', False)]
for t in tabs:
    for s in t['sections']:
        dsrc = s.get('datasource') or {}
        for c in dsrc.get('content') or []:
            for ws in c.get('wikiSet') or []:
                ws['name'] = ws['name'].replace('ICAR ENG - ', 'ICAR - ').replace('ICAR Review - ', 'ICAR - ')
                if not a.eng_test:
                    ws['createdBy'] = None
                    c['wikiSetPermissions'] = [{'id': 0, 'aI_PermissionRoleId': rid, 'aI_WikiSetId': ws['id'], 'readOnly': not ed,
                                                'canEdit': ed, 'isPrivateEnabled': False, 'permissionRole': None} for rid, nm, ed in MAADEN_ROLES]
        if 'permissions' in dsrc and not a.eng_test and dsrc['permissions']:
            dsrc['permissions'] = [{'id': rid, 'name': nm, 'enable': True, 'description': None, 'isDefaultWhenAdding': True} for rid, nm, ed in MAADEN_ROLES]

d['model'] = tabs
s = json.dumps(d, ensure_ascii=False)
if a.prefix_from:
    s = s.replace(a.prefix_from, a.prefix_to)
s = s.replace('ICAR ENG - ', a.prefix_to)
d = json.loads(s)
if not a.eng_test:
    d['exportedURL'] = ''
for t in d['model']:
    t['roles'] = None
json.dump(d, open(a.out, 'w', encoding='utf-8'), ensure_ascii=False, indent=1)
left = re.findall(r'"[A-Za-z]*[Dd]ata[Ss]ource[Ii]d"\s*:\s*"?%d\b' % a.eng_ds, s) if not a.eng_test else []
report.update(tabs=[t['name'] for t in d['model']], sections=sum(len(t['sections']) for t in d['model']),
              eng_ds_left=len(left), dimensionsoft_left=s.count('DIMENSIONSOFT'))
print(json.dumps(report, indent=1, ensure_ascii=False))
