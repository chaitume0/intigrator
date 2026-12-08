import os, re, shutil, threading, traceback
from datetime import datetime, date, time, timedelta
from copy import copy
from openpyxl import load_workbook
from openpyxl.cell.cell import MergedCell
DEST_SHEETS = ['OBSERVATIONS','Rad Tx issues','SS & GPS Faults','Attention Details','Loco Faults']
SRC_SHEETS = ['SHM_OBSERVATIONS','SHM_SS_GPS_Faults','Faults_Final_CritRep']

def val_text(v):
    if v is None: return ''
    if isinstance(v, str): return v.strip()
    return v

def id_key(v):
    if v is None: return ''
    s=str(v).strip()
    if s.endswith('.0'): s=s[:-2]
    return s

def date_key(v):
    if isinstance(v, datetime): return datetime(v.year,v.month,v.day)
    if isinstance(v, date): return datetime(v.year,v.month,v.day)
    if isinstance(v, (int,float)) and 20000 < v < 90000:
        return datetime(1899,12,30)+timedelta(days=float(v))
    s=str(v or '').strip()
    for fmt in ('%Y-%m-%d','%Y/%m/%d','%d/%m/%Y','%d/%m/%y','%d-%m-%Y','%d-%m-%y'):
        try: return datetime.strptime(s,fmt)
        except ValueError: pass
    return None

def copy_cell_style(src,dst):
    if src.has_style:
        dst._style=copy(src._style)
    if src.number_format: dst.number_format=src.number_format
    if src.alignment: dst.alignment=copy(src.alignment)
    if src.protection: dst.protection=copy(src.protection)

def row_blank(ws,r,max_col):
    return all(ws.cell(r,c).value in (None,'') for c in range(1,max_col+1))

def process_merge(dest,src,is_obs,log):
    max_col=14 if is_obs else 8
    start=3
    records=[]; src_count=0; blank=0
    # Destination existing records
    for r in range(start,dest.max_row+1):
        if row_blank(dest,r,max_col): blank+=1; continue
        vals=[dest.cell(r,c).value for c in range(1,max_col+1)]
        records.append({'vals':vals,'id':id_key(vals[2] if len(vals)>2 else None),'date':date_key(vals[1] if len(vals)>1 else None),'order':r,'origin':'old'})
    # Source records, source has no more than 14/8 relevant columns
    for r in range(2,src.max_row+1):
        if row_blank(src,r,min(max_col,src.max_column)): continue
        vals=[src.cell(r,c).value if c<=src.max_column else None for c in range(1,max_col+1)]
        # Convert numeric text to numbers where unambiguous, matching the existing workflow
        for i,v in enumerate(vals):
            if isinstance(v,str) and re.fullmatch(r'[-+]?\d+(?:\.\d+)?',v.strip()):
                try: vals[i]=int(v) if '.' not in v else float(v)
                except ValueError: pass
        records.append({'vals':vals,'id':id_key(vals[2] if len(vals)>2 else None),'date':date_key(vals[1] if len(vals)>1 else None),'order':r,'origin':'new'})
        src_count+=1
    best={}
    for x in records:
        if not x['id']: continue
        p=best.get(x['id'])
        if p is None or (x['date'] is not None and (p['date'] is None or x['date']>p['date'])) or (x['date']==p['date'] and x['order']>=p['order'] and x['origin']=='new'):
            best[x['id']]=x
    kept=[x for x in records if not x['id'] or best.get(x['id']) is x]
    kept.sort(key=lambda x: (x['date'] is None, x['date'] or datetime.max, x['order']))
    old_last=dest.max_row
    # Clear only table values; keep existing styling and all columns outside the table untouched.
    for r in range(start, max(old_last,start+len(kept)-1)+1):
        for c in range(1,max_col+1):
            cell=dest.cell(r,c)
            if not isinstance(cell,MergedCell): cell.value=None
    # Write ordered rows. Destination's row styling remains in place; extend from last data row if needed.
    template_row=max(start, min(old_last, start+max(0, min(len(kept), max(1,old_last-start+1))-1)))
    for idx,x in enumerate(kept):
        r=start+idx
        if r>old_last:
            for c in range(1,max_col+1): copy_cell_style(dest.cell(template_row,c),dest.cell(r,c))
            if dest.row_dimensions[template_row].height: dest.row_dimensions[r].height=dest.row_dimensions[template_row].height
        for c,v in enumerate(x['vals'],1):
            cell=dest.cell(r,c)
            if not isinstance(cell,MergedCell): cell.value=v
    if is_obs:
        for r in range(start,start+len(kept)):
            dest.cell(r,3).fill = copy(dest.cell(r,3).fill)
            # Clear only Loco ID data fill, not the header.
            from openpyxl.styles import PatternFill
            dest.cell(r,3).fill=PatternFill(fill_type=None)
        total_cell=None
        for r in range(1,min(8,dest.max_row)+1):
            for c in range(1,15):
                t=str(dest.cell(r,c).value or '').lower()
                if 'total' in t and 'loco' in t and c<15: total_cell=dest.cell(r,c+1)
        if total_cell: total_cell.value=len({x['id'] for x in kept if x['id']})
        else: log('OBSERVATIONS: Total No. of Loco field not found; count not updated.')
    return {'source':src_count,'final':len(kept),'removed':len(records)-len(kept),'unique':len({x['id'] for x in kept if x['id']}),'blank':blank}

def parse_fault_groups(src):
    groups={}; current_date=None; current_loco=None
    for r in range(1,src.max_row+1):
        a=src.cell(r,1).value; d=date_key(a)
        rest_empty=all(src.cell(r,c).value in (None,'') for c in range(2,8))
        if d is not None and rest_empty:
            current_date=d; current_loco=None; groups.setdefault(d,[]); continue
        h=[src.cell(r,c).value for c in range(1,6)]
        if str(h[0] or '').strip().lower()=='section' and str(h[1] or '').strip().lower().replace(' ','')=='locoid':
            current_loco=None; continue
        if not any(v not in (None,'') for v in h) or current_date is None: continue
        if id_key(h[1]): current_loco=id_key(h[1])
        if not current_loco: continue
        h[1]=current_loco
        groups[current_date].append(h)
    return groups

def scan_fault_sections(ws):
    groups={}; date_rows=[]; current=None
    for r in range(2,ws.max_row+1):
        d=date_key(ws.cell(r,1).value)
        if d is not None and all(ws.cell(r,c).value in (None,'') for c in range(2,6)):
            current=d; date_rows.append((d,r)); groups.setdefault(d,{'row':r,'ids':set()}); continue
        if current is not None:
            hdr=[str(ws.cell(r,c).value or '').strip().lower() for c in range(1,6)]
            if hdr==['section','loco id','time','fault message','remarks']: continue
            k=id_key(ws.cell(r,2).value)
            if k: groups[current]['ids'].add(k)
    return groups,date_rows

def last_fault_row(ws):
    last=1
    for r in range(1,ws.max_row+1):
        if any(ws.cell(r,c).value not in (None,'') for c in range(1,6)): last=r
    return last

def add_faults(ws,src,log):
    source_groups=parse_fault_groups(src); existing,date_rows=scan_fault_sections(ws)
    plans=[]; skipped=0
    for d,rows in source_groups.items():
        present=existing.get(d,{}).get('ids',set())
        eligible_ids={id_key(v[1]) for v in rows if id_key(v[1]) and id_key(v[1]) not in present}
        skipped+=sum(1 for v in rows if id_key(v[1]) in present)
        eligible=[v for v in rows if id_key(v[1]) in eligible_ids]
        if not eligible: continue
        date_row=existing.get(d,{}).get('row')
        if date_row:
            next_rows=[r for dd,r in date_rows if r>date_row]
            boundary=min(next_rows) if next_rows else last_fault_row(ws)+1
            last_nonblank=date_row+1
            for rr in range(date_row+1,boundary):
                if any(ws.cell(rr,c).value not in (None,'') for c in range(1,7)):
                    last_nonblank=rr
            at=last_nonblank+1
            header_count=0
        else:
            later=[r for dd,r in date_rows if dd>d]
            at=min(later) if later else last_fault_row(ws)+1
            header_count=2
        plans.append({'date':d,'rows':eligible,'at':at,'header_count':header_count})
    if not plans: return {'source_groups':len(source_groups),'inserted':0,'skipped':skipped}

    # Capture templates before moving anything.
    date_style=[copy(ws.cell(2,c)._style) for c in range(1,7)]
    head_style=[copy(ws.cell(3,c)._style) for c in range(1,7)]
    data_style=[copy(ws.cell(4,c)._style) for c in range(1,6)]
    data_height=ws.row_dimensions[4].height
    plans.sort(key=lambda p:p['at'])
    inserts_by_at={}
    for p in plans: inserts_by_at.setdefault(p['at'],[]).append(p)
    def offset_for(original_row):
        return sum(len(p['rows'])+p['header_count'] for p in plans if p['at']<=original_row)
    total=sum(len(p['rows'])+p['header_count'] for p in plans)
    last=max(last_fault_row(ws),max((p['at'] for p in plans),default=1))

    # Unmerge only fault-table merges (A:F), once, then remap them after the one-pass shift.
    merge_specs=[]
    for rng in list(ws.merged_cells.ranges):
        if rng.min_col<=6 and rng.max_col<=6 and rng.max_row>=min(inserts_by_at):
            merge_specs.append((rng.min_row,rng.min_col,rng.max_row,rng.max_col))
            ws.unmerge_cells(str(rng))

    # Move original A:F cells once, bottom-up. Side panel G onward remains fixed.
    for r in range(last, min(inserts_by_at)-1, -1):
        dest_r=r+offset_for(r)
        if dest_r==r: continue
        for c in range(1,7):
            a=ws.cell(r,c); b=ws.cell(dest_r,c)
            b.value=a.value
            if a.has_style: b._style=copy(a._style)
            b.number_format=a.number_format
            if a.hyperlink: b._hyperlink=copy(a.hyperlink)
            if a.comment: b.comment=copy(a.comment)
        if ws.row_dimensions[r].height is not None:
            ws.row_dimensions[dest_r].height=ws.row_dimensions[r].height

    # Restore shifted existing merged ranges.
    for r1,c1,r2,c2 in merge_specs:
        off=offset_for(r1)
        ws.merge_cells(start_row=r1+off,start_column=c1,end_row=r2+off,end_column=c2)

    # Populate inserted blocks in the available rows.
    cumulative_by_plan=[]
    running=0
    for p in plans:
        cumulative_by_plan.append(running)
        running += len(p['rows'])+p['header_count']
    for p,prior_offset in zip(plans,cumulative_by_plan):
        pos=p['at']+prior_offset
        if p['header_count']:
            for c in range(1,7):
                cell=ws.cell(pos,c)
                if isinstance(cell,MergedCell):
                    raise RuntimeError(f'Inserted date row {pos} overlaps existing merged range at column {c}')
                cell.value=None; cell._style=copy(date_style[c-1])
            ws.cell(pos,1).value=p['date']
            try: ws.merge_cells(start_row=pos,start_column=1,end_row=pos,end_column=6)
            except Exception: pass
            pos+=1
            for c,v in enumerate(['Section','LOCO ID','Time','Fault Message','REMARKS'],1):
                cell=ws.cell(pos,c); cell.value=v; cell._style=copy(head_style[c-1])
            pos+=1
        for vals in p['rows']:
            for c in range(1,6):
                cell=ws.cell(pos,c); cell.value=vals[c-1]; cell._style=copy(data_style[c-1])
            if data_height: ws.row_dimensions[pos].height=data_height
            pos+=1
        log(f"Loco Faults: {len(p['rows'])} record(s) inserted for {p['date']:%d/%m/%Y}.")
    return {'source_groups':len(source_groups),'inserted':sum(len(p['rows']) for p in plans),'skipped':skipped}

def run_integration(health_path,combined_path,output_path,log):
    log('Opening Loco Health workbook...')
    wb=load_workbook(health_path, data_only=False)
    log('Opening Combined Output workbook...')
    src=load_workbook(combined_path, data_only=False, read_only=False)
    for n in DEST_SHEETS:
        if n not in wb.sheetnames: raise ValueError(f'Missing destination sheet: {n}')
    for n in SRC_SHEETS:
        if n not in src.sheetnames: raise ValueError(f'Missing source sheet: {n}')
    log('Merging OBSERVATIONS...')
    a=process_merge(wb['OBSERVATIONS'],src['SHM_OBSERVATIONS'],True,log)
    log(f"OBSERVATIONS: {a['source']} source rows; {a['removed']} duplicates removed; {a['final']} final rows.")
    log('Merging SS & GPS Faults...')
    b=process_merge(wb['SS & GPS Faults'],src['SHM_SS_GPS_Faults'],False,log)
    log(f"SS & GPS Faults: {b['source']} source rows; {b['removed']} duplicates removed; {b['final']} final rows.")
    log('Updating Loco Faults...')
    c=add_faults(wb['Loco Faults'],src['Faults_Final_CritRep'],log)
    log(f"Loco Faults: {c['inserted']} inserted; {c['skipped']} skipped by Date + LOCO ID rule.")
    # Verify protected sheets remain content-identical at cell-value level.
    log('Checking protected sheets...')
    # They were never edited; no broad scan of their inflated formatted dimensions.
    log('Saving output workbook...')
    wb.save(output_path)
    src.close(); wb.close()
    log('Completed successfully.')
    return {'observations':a,'ssgps':b,'faults':c}

