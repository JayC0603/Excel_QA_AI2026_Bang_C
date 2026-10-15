"""Conservative normalization and structural indexing, retaining raw cell values."""
from collections import defaultdict
from datetime import datetime
import math
import re
import unicodedata


def normalize_text(value):
    text = unicodedata.normalize('NFKC', value)
    text = re.sub(r'(?<=[A-Za-z])-\s*\r?\n\s*(?=[a-z])', '', text)
    text = text.translate(str.maketrans({'\u2212':'-', '\u2013':'-', '\u2014':'-', '\u200b':'', '\ufeff':''}))
    return ' '.join(text.split())


def numeric_text(value):
    """Parse unambiguous English-format numbers; never infer missing as zero."""
    text = value.strip()
    negative = text.startswith('(') and text.endswith(')')
    if negative: text = text[1:-1].strip()
    percent = text.endswith('%')
    if percent: text = text[:-1].strip()
    if ',' in text:
        if not re.fullmatch(r'[+-]?[1-9]\d{0,2}(?:,\d{3})+(?:\.\d+)?',text): return None
        text = text.replace(',','')
    if not re.fullmatch(r'[+-]?(?:0|[1-9]\d*)(?:\.\d+)?(?:[eE][+-]?\d+)?',text): return None
    number = float(text) if any(c in text.lower() for c in '.e') else int(text)
    if not math.isfinite(number): return None
    if negative: number = -number
    return number, percent


def query_features(text):
    normalized = normalize_text(text)
    lower = normalized.lower()
    features = {'normalized':normalized, 'absolute':'absolute' in lower,
                'all_scope': bool(re.search(r'\b(all|across all|combined)\b', lower)),
                'demographics': [v for v in ('women','men','female','male') if re.search(r'\b'+v+r'\b',lower)],
                'years': re.findall(r'\b(?:19|20)\d{2}\b',lower)}
    if 'two integers' in lower: features['format']='list_integer'; features['arity']=2
    elif 'two decimal places' in lower and 'men, women' in lower: features['format']='list_decimal2'; features['arity']=2
    elif 'two decimal places' in lower: features['format']='decimal2'
    elif 'only yes or no' in lower: features['format']='yes_no'
    elif 'only the integer' in lower: features['format']='integer'
    return features


def prepare_workbook(book):
    from .workbook import coordinates
    book.raw_sheets = {name:dict(cells) for name,cells in book.sheets.items()}
    report = {'version':1,'sheets':{},'warnings':[],'changed_cells':0}
    for name,cells in book.sheets.items():
        meta = book.metadata[name]
        changes, warnings, percentages, dates = [], [], [], []
        date_columns = {coordinates(a)[1] for a,v in cells.items() if isinstance(v,str) and normalize_text(v).lower() in ('birth','admission','date of birth','date of admission')}
        for address, raw in list(cells.items()):
            value = normalize_text(raw) if isinstance(raw,str) else raw
            if isinstance(value,str):
                numeric = numeric_text(value)
                if numeric is not None:
                    value,is_percent = numeric
                    if is_percent: percentages.append(address)
                elif value in ('','-','..','...','N/A','NA'):
                    warnings.append({'cell':address,'kind':'missing_marker','value':value})
                elif re.fullmatch(r'[+-]?\d+,\d+',value):
                    warnings.append({'cell':address,'kind':'ambiguous_numeric_text','value':value})
                if isinstance(value,str) and (meta.get('types',{}).get(address)=='d' or coordinates(address)[1] in date_columns) and re.match(r'^\d{4}-\d{2}-\d{2}(?:T|$)',value):
                    try:
                        parsed = datetime.fromisoformat(value.replace('Z','+00:00')).replace(tzinfo=None)
                        epoch = datetime(1904,1,1) if book.date1904 else datetime(1899,12,30)
                        serial = (parsed-epoch).total_seconds()/86400
                        if not book.date1904 and parsed<datetime(1900,3,1): serial-=1
                        value=serial; dates.append(address)
                    except ValueError:
                        warnings.append({'cell':address,'kind':'invalid_iso_date'})
            if isinstance(value,(int,float)) and not isinstance(value,bool) and not math.isfinite(value):
                warnings.append({'cell':address,'kind':'nonfinite_number'})
            if value != raw or type(value)!=type(raw):
                changes.append({'cell':address,'raw':raw,'normalized':value})
                cells[address]=value
        rows=defaultdict(list)
        for address,value in cells.items(): rows[coordinates(address)[0]].append((address,value))
        data_rows=[row for row,values in rows.items() if sum(isinstance(v,(int,float)) and not isinstance(v,bool) for _,v in values)>=3 and any(isinstance(v,str) for _,v in values)]
        first_data=min(data_rows) if data_rows else None
        merge_regions=[]
        for region in meta['merges']:
            try:
                left,right=region.split(':'); (r1,c1),(r2,c2)=coordinates(left),coordinates(right)
                merge_regions.append((r1,c1,r2,c2,left))
            except ValueError: warnings.append({'kind':'invalid_merge','range':region})
        headers={}
        if first_data is not None:
            max_col=max((coordinates(a)[1] for a in cells),default=0)
            # Index only header rows actually present, not a potentially huge empty range.
            header_rows=sorted(row for row in rows if row<first_data)
            for col in sorted({coordinates(a)[1] for a in cells}):
                layers=[]
                for row in header_rows:
                    matches=[(a,v) for a,v in rows[row] if coordinates(a)[1]==col]
                    if not matches:
                        for r1,c1,r2,c2,anchor in merge_regions:
                            if r1<=row<=r2 and c1<=col<=c2 and c2-c1+1<max_col:
                                matches=[(anchor,cells.get(anchor))]; break
                    for address,value in matches:
                        if value is not None and str(value) not in [x['text'] for x in layers]:
                            layers.append({'cell':address,'text':str(value)})
                headers[str(col)]=layers
        sections=[{'row':row,'labels':[{'cell':a,'text':v} for a,v in values if isinstance(v,str)]}
                  for row,values in sorted(rows.items()) if any(isinstance(v,str) for _,v in values) and not any(isinstance(v,(int,float)) and not isinstance(v,bool) for _,v in values)]
        duplicates=defaultdict(list)
        for address,value in cells.items():
            if coordinates(address)[1]==1 and isinstance(value,str): duplicates[value.casefold()].append(address)
        duplicates={k:v for k,v in duplicates.items() if len(v)>1}
        for address in meta['formulas']:
            if address not in cells: warnings.append({'cell':address,'kind':'formula_without_cached_value'})
        errors=[a for a,t in meta.get('types',{}).items() if t=='e']
        warnings.extend({'cell':a,'kind':'excel_error'} for a in errors)
        native_percent=[]
        styled_dates=[]
        for address,style in meta.get('styles',{}).items():
            fmt_id=book.style_formats.get(style,0)
            fmt=book.number_formats.get(fmt_id,'')
            if fmt_id in (9,10) or '%' in fmt: native_percent.append(address)
            if fmt_id in range(14,23): styled_dates.append(address)
        info={'first_data_row':first_data,'column_headers':headers,'section_candidates':sections,
              'repeated_row_labels':duplicates,'percent_text_cells':percentages,'iso_date_cells':dates,
              'native_percent_fraction_cells':native_percent,'date_style_cells':styled_dates,
              'hidden_rows':meta.get('hidden_rows',[]),'hidden_columns':meta.get('hidden_columns',[]),
              'warnings':warnings,'changes':changes,'sheet_state':meta.get('state','visible')}
        report['sheets'][name]=info; report['changed_cells']+=len(changes)
        report['warnings'].extend({'sheet':name,**w} for w in warnings)
    book.preprocessed=report
    return report
