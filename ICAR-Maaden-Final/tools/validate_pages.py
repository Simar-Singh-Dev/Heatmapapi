import json,sys,re
d=json.load(open(sys.argv[1]))
tabs=d['model']; names={t['name'] for t in tabs}; secs={s['id']:t['id'] for t in tabs for s in t['sections']}
problems=[]
for t in tabs:
    for s in t['sections']:
        st=s['setting']
        for b in st.get('Buttons') or st.get('buttons') or []:
            n=b.get('SlideOutTargetName') or b.get('slideOutTargetName')
            a=b.get('Action', b.get('action'))
            if str(a)=='5' and n and n not in names: problems.append(f'button {s["id"]} -> missing tab {n}')
        for o in st.get('DrillDownOptions') or []:
            if o.get('TabEquals') not in names: problems.append(f'drill {s["id"]} -> {o.get("TabEquals")}')
        if s['aI_PortalPageContentTypeId']==25:
            cid=str(st.get('CategoryId'))
            eds=[c for c in (s.get('datasource') or {}).get('content') or [] if str(c.get('id'))==cid]
            if not eds: problems.append(f'editor section {s["id"]} has no embedded editor {cid}')
            else:
                e=eds[0]; print('editor', s['id'], e['name'], e['sqlEditorSetting']['dataSourceId'], e['sqlEditorSetting']['dataSourceTable'])
    ids={x['id'] for x in t['interconnections']}
    for x in t['interconnections']:
        for k in ('publisherSectionId','subscriberSectionId'):
            if x[k] not in secs: problems.append(f'link {x["id"]} {k} {x[k]} not in package')
    for s in t['sections']:
        for sub in s['setting'].get('Subscription') or []:
            i=int(sub.get('Id') or sub.get('id'))
            if not any(i==x['id'] for tt in tabs for x in tt['interconnections']): problems.append(f'section {s["id"]} enables unknown link {i}')
s=json.dumps(d)
other=set(re.findall(r'"(?:[A-Za-z]*[Dd]ata[Ss]ource[Ii]d)": ?"?(\d+)',s))-{'0','1'}
if other: problems.append(f'other data source ids: {other}')
for w in ['AKL-','simar','Dimension_Simar','Jude Test','DIMENSIONSOFT','ICAR Review','ICAR ENG']:
    if w in s: problems.append(f'leftover text {w}: {s.count(w)}')
print('tabs',len(tabs),'sections',len(secs),'links',sum(len(t['interconnections']) for t in tabs))
print('PROBLEMS' if problems else 'ALL CHECKS PASSED', *problems, sep='\n')
