"""Conservative deterministic plans for explicit age-ranking question patterns.

All addresses and candidate bounds are discovered from workbook headers/data.
No file names, question IDs, reference answers or fixed row addresses are used.
"""
import json
import re

from .workbook import coordinates


ORDINALS = {'first': 1, 'second': 2, 'third': 3, 'fourth': 4, 'fifth': 5}
COUNTS = {'five': 5, 'ten': 10, 'twenty': 20}


def semantic_plan(book,query):
    """Plans for published totals and rankings over explicitly requested labels."""
    text=' '.join(query['query'].split())
    lower=text.lower()
    total_unpaid=all(term in lower for term in ('total','unpaid family workers','all age groups','agricultural sector'))
    ranking=re.search(r'rank the following (?:sectors|industries).*?in [\'"]([^\'"]+)[\'"]:\s*(.+?)(?:\.\s|$)',text,re.I)
    if not total_unpaid and not ranking: return None
    if re.search(r'\b(women|men|female|male|white|black|asian|hispanic)\b',lower): return None
    plans=[]
    for sheet,cells in book.sheets.items():
        info=book.preprocessed['sheets'][sheet]
        if total_unpaid:
            columns=[]
            for col,layers in info['column_headers'].items():
                headers=[layer['text'].lower() for layer in layers]
                if 'unpaid family workers' in headers and any(h.startswith('agriculture') for h in headers): columns.append(int(col))
            if len(columns)!=1: continue
            totals=[a for a,v in cells.items() if coordinates(a)[1]==1 and isinstance(v,str) and v.lower().startswith('total,')]
            if len(totals)!=1: continue
            row=coordinates(totals[0])[0]
            matches=[a for a,v in cells.items() if coordinates(a)==(row,columns[0]) and isinstance(v,(int,float))]
            if len(matches)!=1: continue
            plans.append({'id':query['id'],'sheet':sheet,'expression':f'V({json.dumps(matches[0])})','format':'integer'})
            continue
        requested=[re.sub(r'^and\s+','',part.strip(),flags=re.I) for part in re.split(r',|\s+and\s+',ranking[2]) if part.strip()]
        if len(requested)<2 or len(set(x.lower() for x in requested))!=len(requested): continue
        def words(value): return set(re.findall(r'[a-z]+',value.lower()))-{'and','occupations','occupation'}
        target=words(ranking[1])
        headers=[(len(words(v)-target),a) for a,v in cells.items() if isinstance(v,str) and target<=words(v)]
        if not headers: continue
        best=min(score for score,_ in headers)
        headers=[a for score,a in headers if score==best]
        if len(headers)!=1: continue
        header=headers[0]; column=coordinates(header)[1]
        starts=[coordinates(a)[0] for a,v in cells.items() if coordinates(a)[1]==1 and isinstance(v,str) and v.lower()=='total']
        if len(starts)!=1: continue
        start=starts[0]
        boundaries=[section['row'] for section in info['section_candidates'] if section['row']>start]
        end=min(boundaries) if boundaries else max(coordinates(a)[0] for a in cells)+1
        selected=[]
        for name in requested:
            rows=[coordinates(a)[0] for a,v in cells.items() if coordinates(a)[1]==1 and start<coordinates(a)[0]<end and isinstance(v,str) and (v.lower()==name.lower() or v.lower()==name.lower()+' and related')]
            if len(rows)!=1: break
            matches=[a for a,v in cells.items() if coordinates(a)==(rows[0],column) and isinstance(v,(int,float))]
            if len(matches)!=1: break
            selected.append(matches[0])
        if len(selected)!=len(requested): continue
        descending='ascending' not in lower
        expression='RANK('+json.dumps(requested)+',['+','.join('V('+json.dumps(a)+')' for a in selected)+'],'+str(descending)+')'
        plans.append({'id':query['id'],'sheet':sheet,'expression':expression,'format':'text'})
    return plans[0] if len(plans)==1 else None


def table_plan(book, query):
    """Recognize explicit row-aggregate questions using discovered labels/headers."""
    text = ' '.join(query['query'].lower().split())
    if re.search(r'\b(women|men|female|male|white|black|asian|hispanic|excluding|except|within|among)\b',text): return None
    difference = re.search(r'how many more employed people were aged (\d+ to \d+) than aged (\d+ to \d+) across all industries', text)
    industry_max = re.search(r'industry with the highest number of employed persons aged (\d+ to \d+)', text)
    hour_max = 'hour category' in text and 'highest percentage' in text and 'agricultural workers' in text
    if not (difference or industry_max or hour_max): return None
    plans = []
    for sheet, cells in book.sheets.items():
        def clean(v): return ' '.join(str(v).lower().split())
        def ref(a): return f'V({json.dumps(a)})'
        def refs(addresses): return '['+','.join(map(ref,addresses))+']'
        if hour_max:
            percent_headers = [(coordinates(a),a) for a,v in cells.items() if clean(v)=='percent distribution']
            if len(percent_headers)!=1: continue
            (header_row,start_col),_ = percent_headers[0]
            agri = [a for a,v in cells.items() if 'agriculture and related' in clean(v) and coordinates(a)[1]>=start_col and header_row<coordinates(a)[0]<=header_row+3]
            if len(agri)!=1: continue
            col = re.match('[A-Z]+',agri[0])[0]
            header_end = coordinates(agri[0])[0]
            pairs = [(a,f'{col}{coordinates(a)[0]}') for a,v in cells.items()
                     if coordinates(a)[1]==1 and coordinates(a)[0]>header_end and 'hours' in clean(v)
                     and 'average' not in clean(v) and isinstance(cells.get(f'{col}{coordinates(a)[0]}'),(int,float))]
            if not pairs: continue
            expression = f'ARGMAX({refs([p[0] for p in pairs])},{refs([p[1] for p in pairs])})'
            plans.append({'id':query['id'],'sheet':sheet,'expression':expression,'format':'text'})
            continue
        # Require the table to explicitly identify industry columns and a TOTAL section.
        if not any('industries by age' in clean(v) for v in cells.values()): continue
        totals = [coordinates(a)[0] for a,v in cells.items() if coordinates(a)[1]==1 and clean(v)=='total']
        if len(totals)!=1: continue
        start = totals[0]
        boundaries = [coordinates(a)[0] for a,v in cells.items() if coordinates(a)[1]==1 and coordinates(a)[0]>start and clean(v).startswith(('men,','women,','white','black','asian','hispanic'))]
        end = min(boundaries) if boundaries else max(coordinates(a)[0] for a in cells)+1
        def age_row(label):
            matches = [coordinates(a)[0] for a,v in cells.items() if coordinates(a)[1]==1 and start<coordinates(a)[0]<end and clean(v)==label+' years']
            return matches[0] if len(matches)==1 else None
        if difference:
            rows = [age_row(difference[i]) for i in (1,2)]
            if None in rows: continue
            row_cells = [[a for a,v in cells.items() if coordinates(a)[0]==row and coordinates(a)[1]>1 and isinstance(v,(int,float))] for row in rows]
            if not row_cells[0] or {coordinates(a)[1] for a in row_cells[0]}!={coordinates(a)[1] for a in row_cells[1]}: continue
            expression = f'SUM({refs(row_cells[0])})-SUM({refs(row_cells[1])})'
            plans.append({'id':query['id'],'sheet':sheet,'expression':expression,'format':'integer'})
        else:
            row = age_row(industry_max[1])
            if row is None: continue
            values = sorted([a for a,v in cells.items() if coordinates(a)[0]==row and coordinates(a)[1]>1 and isinstance(v,(int,float))],key=lambda a:coordinates(a)[1])
            header_rows = []
            for h in range(1,start):
                labels = [next((a for a,v in cells.items() if coordinates(a)==(h,coordinates(vcell)[1]) and isinstance(v,str)),None) for vcell in values]
                if values and all(labels): header_rows.append(labels)
            if len(header_rows)!=1: continue
            plans.append({'id':query['id'],'sheet':sheet,'expression':f'ARGMAX({refs(header_rows[0])},{refs(values)})','format':'text'})
    return plans[0] if len(plans)==1 else None


def age_plan(book, query):
    text = query['query'].lower()
    ordinal = re.search(r'\b(first|second|third|fourth|fifth)[ -](youngest|oldest)\b', text)
    subset = re.search(r'\bamong the (\d+|five|ten|twenty) youngest\b', text)
    if not ordinal and not (subset and 'highest score' in text): return None
    if ordinal and not ('last name' in text or 'score' in text): return None
    candidates = []
    for sheet, cells in book.sheets.items():
        headers = {}
        for address, value in cells.items():
            if not isinstance(value, str): continue
            normalized = ' '.join(value.lower().split())
            key = {'birth':'birth', 'date of birth':'birth', 'admission':'admission',
                   'date of admission':'admission', 'score':'score', 'last':'last', 'last name':'last'}.get(normalized)
            if key: headers.setdefault(key, []).append(address)
        if any(len(headers.get(key, [])) != 1 for key in ('birth', 'admission', 'score', 'last')): continue
        columns = {key: re.match('[A-Z]+', addresses[0])[0] for key,addresses in headers.items()}
        if len(set(columns.values())) != 4: continue
        first_row = max(coordinates(addresses[0])[0] for addresses in headers.values()) + 1
        rows = []
        for row in sorted({coordinates(a)[0] for a in cells if coordinates(a)[0] >= first_row}):
            values = {key: cells.get(f'{column}{row}') for key,column in columns.items()}
            if isinstance(values['last'],str) and any(isinstance(values[k],(int,float)) for k in ('birth','admission','score')) and not all(isinstance(values[k],(int,float)) and not isinstance(values[k],bool) for k in ('birth','admission','score')):
                return None
            if all(isinstance(values[k], (int,float)) and not isinstance(values[k], bool) for k in ('birth','admission','score')) and isinstance(values['last'], str):
                if values['admission'] < values['birth']: return None
                rows.append(row)
        if not rows: continue
        def refs(key):
            addresses = [f'{columns[key]}{row}' for row in rows]
            if rows == list(range(rows[0],rows[-1]+1)):
                return f'R({json.dumps(addresses[0]+":"+addresses[-1])})'
            return '['+','.join(f'V({json.dumps(a)})' for a in addresses)+']'
        label = 'last' if ordinal and 'last name' in text else 'score'
        descending = bool(ordinal and ordinal[2] == 'oldest')
        ranked = f'AGE_RANK({refs(label)},{refs("birth")},{refs("admission")},{descending})'
        if ordinal:
            position = ORDINALS[ordinal[1]]
            if position > len(rows): return None
            ages=sorted((cells[f'{columns["admission"]}{row}']-cells[f'{columns["birth"]}{row}'] for row in rows),reverse=descending)
            if ages.count(ages[position-1])>1: return None
            expression = f'ITEM({ranked},{position-1})'
        else:
            count = int(subset[1]) if subset[1].isdigit() else COUNTS[subset[1]]
            if count > len(rows): return None
            ages=sorted(cells[f'{columns["admission"]}{row}']-cells[f'{columns["birth"]}{row}'] for row in rows)
            if count<len(ages) and ages[count-1]==ages[count]: return None
            expression = f'MAX(TAKE({ranked},{count}))'
        candidates.append({'id': query['id'], 'sheet':sheet, 'expression':expression, 'format':'text' if label=='last' else 'integer'})
    return candidates[0] if len(candidates)==1 else None
