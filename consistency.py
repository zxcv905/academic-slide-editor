"""Account for the target workbook cell and detect obsolete nearby claims."""
from office import *
from core import dump
from binding import numbers
def audit(src,saved,ir,changes,dest,out):
    records=[];issues=[];other_pages=[]
    inv=inventory(dest)
    chartparts={}
    for e,ch in zip(ir['edits'],changes):
        if e['operation']!='set_chart_value':continue
        cp=ch['parts'][0];slot=ch['cell']
        wanted=chartparts.setdefault(cp,{})
        require(slot not in wanted,'duplicate chart cell edit')
        wanted[slot]=e['new_value']
        _,_,_,_,links=chart_links(saved,cp)
        cat=one((x[-1].text for x in links if x[:3]==(e['series'],'cat',e['index'])),'category in saved chart')
        page=inv['slides'][e['slide']-1]
        fields=[('notes',page['notes'])]+[(o['name'],o['text']) for o in page['shapes'] if o['text']]
        matches=[]
        for name,txt in fields:
            for line in re.split(r'[。；;\n!?]|(?<!\d)\.\s+',txt):
                hit=re.search(r'(?<![A-Za-z0-9])'+re.escape(cat)+r'(?![A-Za-z0-9])',line,re.I)
                if not hit:continue
                # Keep the clause local to avoid blaming an unrelated category.
                suffix=re.split(r'[,，]',line[hit.end():],1)[0][:50]
                nums=numbers(suffix)
                if not nums:continue
                stale=ch['before']==nums[0]
                matches.append(dict(field=name,fragment=line[:180],old_value_seen=stale))
                if stale and not str(e.get('historical_context','')).strip():
                    issues.append(f"page {e['slide']} {name}: {cat} still shows {ch['before']}. Resolve against the source or document historical_context.")
        for other in inv['slides']:
            if other['slide']==page['slide']:continue
            for name,txt in [('notes',other['notes'])]+[(z['name'],z['text']) for z in other['shapes'] if z['text']]:
                for sentence in re.split(r'[。；;\n!?]',txt):
                    if cat.casefold() in sentence.casefold() and ch['before'] in numbers(sentence):
                        other_pages.append(dict(page=other['slide'],category=cat,old=ch['before'],field=name,fragment=sentence[:150],action='check scope and historical context before editing'))
        records.append(dict(slide=e['slide'],cell=slot,category=cat,prior=ch['before'],current=ch['after'],mentions=matches,historical_context=e.get('historical_context')))
    sheets=[]
    for cp,wanted in chartparts.items():
        def cells(parts):
            _,bp,book,linked,pairs=chart_links(parts,cp)
            all_cells={};targets={}
            for sheet,(file,tree) in linked.items():
                for cell in tree.findall('.//s:c',ns):
                    addr=sheet+'!'+cell.get('r')
                    all_cells[addr]=digest(X.tostring(cell,method='c14n'))
            for _,role,_,sn,addr,cell,cache in pairs:
                if role=='val' and cache is not None:
                    targets[sn+'!'+addr]=float(cache.text)
            return all_cells,targets,{k:digest(b) for k,b in book.items() if k not in {file for file,_ in linked.values()}}
        orig,old,extras=cells(src);new,now,rest=cells(saved)
        diff={k for k in orig if orig[k]!=new.get(k)}
        require(orig.keys()==new.keys() and extras==rest and diff==set(wanted),'non-target worksheet data changed')
        require(now==dict(old,**wanted),'unexpected value in chart cache')
        sheets.append(dict(part=cp,updated=wanted,protected_cells=len(orig)-len(diff),protected_other_parts=len(rest)))
    dump(out/'consistency.json',dict(links=records,workbooks=sheets,issues=issues,other_pages_review=other_pages))
    require(not issues,' | '.join(issues))
