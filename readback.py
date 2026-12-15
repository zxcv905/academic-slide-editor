"""Inspect saved OOXML using a fresh presentation instance."""
from office import require,open_deck,one
from core import dump,read
import hashlib,math
def norm(t):return ' '.join(t.split())
def values(a,b):
    return len(a)==len(b) and all((x is y) if None in (x,y) else math.isclose(x,y,rel_tol=1e-12) for x,y in zip(a,b))
def audit(path,ir,out):
    if ir['mode']=='edit':return
    deck=open_deck(path)
    rows=[];issues=[];media=[]
    require(len(deck.slides)==len(ir['slides']),'saved slide count mismatch')
    for i,(s,sl) in enumerate(zip(ir['slides'],deck.slides),1):
        def named(name):return one((obj for obj in sl.shapes if obj.name==name),'readback '+name)
        def same(label,a,b):
            if a!=b:issues.append(f'page {i} differs in {label}')
        body=([s['key_message']] if s.get('key_message') else [])+[str(x['text'] if isinstance(x,dict) else x) for x in s.get('bullets',[])]
        if body:same('body',norm(named('EvidenceBody-'+s['id']).text),norm(' '.join(body)))
        same('title',any(norm(o.text)==norm(s['title']) for o in sl.shapes if o.has_text_frame),True)
        notes=sl.notes_slide.notes_text_frame.text
        refs=list(dict.fromkeys(s.get('evidence_ids',[])+[k for x in s.get('bullets',[]) if isinstance(x,dict) for k in x.get('evidence_ids',[])]+[k for v in s.get('visuals',[]) for k in v['evidence_ids']]))
        prefix=norm(' '.join((s['notes'],s.get('transition',''),s.get('cue',''))))
        same('script and cue',norm(notes).startswith(prefix),True)
        if refs:same('notes references',notes.splitlines()[-1].split(),refs)
        if s.get('citation'):same('citation',norm(named('EvidenceMap-'+s['id']).text),norm(s['citation']))
        page=dict(page=i,refs=refs,script=prefix,objects=[]);rows.append(page)
        for j,v in enumerate(s.get('visuals',[])):
            obj=named(v.get('name','Visual-'+s['id']+'-'+str(j+1)))
            row=dict(name=obj.name,shape_id=obj.shape_id,kind=v['kind'],refs=v['evidence_ids'])
            page['objects'].append(row)
            if v.get('caption'):same('caption',norm(named('Caption-'+str(j+1)).text),norm(v['caption']))
            if v['kind']=='chart':
                c=obj.chart
                row.update(categories=[x.label for x in c.plots[0].categories],series=[dict(name=t.name,values=list(t.values)) for t in c.series])
                same('category order',row['categories'],list(map(str,v['categories'])))
                same('series count',len(c.series),len(v['series']))
                for t,r in zip(c.series,v['series']):
                    same('series name',t.name,r['name']);same('chart values',values(t.values,r['values']),True)
                if v.get('type')!='pie':same('axis unit',c.value_axis.axis_title.text_frame.text,v['unit'])
            elif v['kind']=='table':
                same('table',[[c.text for c in r.cells] for r in obj.table.rows],[[str(x) for x in r] for r in v['rows']])
            elif v['kind'] in ('pdf','image'):
                stub='asset-%02d-%02d'%(i,j)
                asset=one(out.glob(stub+'.*'),'embedded reference image')
                raw=hashlib.sha256(asset.read_bytes()).hexdigest();embedded=hashlib.sha256(obj.image.blob).hexdigest()
                same('embedded image',raw,embedded)
                info=out/(stub+'-trim.json')
                media.append(dict(slide=i,object_id=obj.shape_id,asset=asset.name,source=v['source_id'],page=v.get('page'),crop=v.get('crop'),evidence=v['evidence_ids'],source_asset_sha256=raw,embedded_sha256=embedded,trim=read(info) if info.exists() else None))
    if media:dump(out/'visual_proof.json',media)
    dump(out/'readback.json',dict(pages=rows,issues=issues))
    require(not issues,' | '.join(issues))
