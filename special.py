"""Surgical OOXML editing by actual slide relationships, including embedded numeric data."""
from office import *
from core import dump
import shutil
from binding import numbers
def plan(ir,paths,out):
    ev={e['id']:e for e in ir['evidence']}
    problems=[]
    for e in ir.get('edits',[]):
        if e['operation']=='set_chart_value':
            raw=[ev[k]['quote'] for k in e['evidence_ids']]
            nums=[z for q in raw for z in numbers(q)]
            if e['new_value'] not in nums:problems.append('new chart value absent from cited sources')
            if 'source_value_id' in e:
                source=ev[e['source_value_id']]
                require(source['id'] in e['evidence_ids'] and numbers(source['quote'])==[e['new_value']],'wrong source cell value')
                if e.get('source_category_id'):
                    label=ev[e['source_category_id']]
                    require(label['id'] in e['evidence_ids'] and label['quote']==e['category'],'source category does not match chart')
                    a,b=source['locator'],label['locator']
                    if 'cell' in a:
                        axis=e.get('source_axis','row')
                        key=r'\d+' if axis=='row' else '[A-Z]+'
                        require(axis in ('row','column') and label['source_id']==source['source_id'] and a['sheet']==b['sheet'] and re.findall(key,a['cell'])==re.findall(key,b['cell']),'source value and category not aligned')
    return problems
def replace_run(node,e):
    expected=e['expected_text'];new=e['new_text']
    paragraphs=node.findall('.//a:p',ns)
    series=node.findall('.//a:t',ns);before=''.join(t.text or '' for t in series)
    require(expected!=new,'no-op text patch')
    if len(paragraphs)>1:
        joined='\n'.join(''.join(t.text or '' for t in p.findall('.//a:t',ns)) for p in paragraphs)
        require(joined==expected or e.get('substring') and joined.count(expected)==1,'ambiguous multi-paragraph text')
        old=expected.split('\n');updated=new.split('\n')
        require(len(old)==len(updated),'preserve paragraph count during surgical edit')
        offset=joined[:joined.index(expected)].count('\n')
        for j,(a,b) in enumerate(zip(old,updated)):
            if a!=b:replace_run(paragraphs[offset+j],dict(expected_text=a,new_text=b,substring=True))
        after='\n'.join(''.join(t.text or '' for t in p.findall('.//a:t',ns)) for p in paragraphs)
        require(after==joined.replace(expected,new,1),'paragraph patch mismatch')
        return joined,after
    require(expected and (before==expected or e.get('substring') and before.count(expected)==1),'text precondition mismatch or ambiguous')
    start=before.index(expected);end=start+len(expected)
    # Preserve all matching prefix/suffix styles and common runs.
    left=0
    while left<min(len(expected),len(new)) and expected[left]==new[left]:left+=1
    right=0
    while right<min(len(expected),len(new))-left and expected[-1-right]==new[-1-right]:right+=1
    start+=left;end-=right;replacement=new[left:len(new)-right]
    pos=0;written=False
    for t in series:
        old=t.text or '';stop=pos+len(old)
        if (pos<end and stop>start) or (start==end and pos<=start<=stop and not written):
            t.text=old[:max(0,start-pos)]+('' if written else replacement)+old[max(0,end-pos):]
            written=True
        pos=stop
    require(written and ''.join(t.text or '' for t in series)==before.replace(expected,new,1),'run patch failed')
    return before,before.replace(expected,new,1)
def no_shared(data,target):
    refs=[]
    for rel in data:
        if rel.endswith('.rels') and '/_rels/' in rel:
            src=rel.replace('/_rels/','/')[:-5]
            refs.extend(x for x in rels(data,src).values() if x==target)
    require(len(refs)==1,'shared part; isolate before editing '+target)
def change_value(parts,slide,node,e):
    cp=linked(parts,slide,one(node.findall('.//c:chart',ns),'chart'))
    tree,bp,book,sheets,pair=chart_links(parts,cp)
    no_shared(parts,cp);no_shared(parts,bp)
    si,role,idx,sn,addr,cell,cached=one((a for a in pair if a[:3]==(e['series'],'val',e['index'])),'numeric point')
    for field,r,index in [('category','cat',idx),('expected_series','tx',0)]:
        if field in e:
            label=one((a[-1] for a in pair if a[:3]==(si,r,index)),'chart '+field)
            require(label is not None and label.text==str(e[field]),'chart '+field+' precondition mismatch')
    require(cell is not None and cached is not None and cell.find('s:f',ns) is None,'missing or formula-backed cell')
    require(cell.get('t','n')=='n' and cell.find('s:v',ns) is not None,'requires numeric cell')
    old=float(cached.text);new=e['new_value']
    require(old==e['expected_value'] and type(new) in (int,float) and math.isfinite(new) and old!=new,'old/new numeric precondition')
    require(sum(a[3:5]==(sn,addr) for a in pair)==1,'shared chart cell')
    require(e.get('cell',sn+'!'+addr)==sn+'!'+addr,'unexpected worksheet address')
    cell.find('s:v',ns).text=cached.text=str(new)
    file,sh=sheets[sn];book[file]=serialize(sh);parts[bp]=zipped(book);parts[cp]=serialize(tree)
    chart_links(parts,cp)
    return old,new,[cp,bp],sn+'!'+addr
def insert_notes(parts,sp,e):
    """Let python-pptx build the notes graph, then transplant only new parts and links."""
    text=e['new_text']
    require(e.get('expected_text')=='' and text.strip(),'new note needs an explicit empty precondition')
    prs=Presentation(io.BytesIO(zipped(parts)))
    slide=one((p.slide for p in prs.part.package.iter_parts() if str(p.partname)=='/'+sp),'source page part')
    require(not slide.has_notes_slide,'use set_notes for an existing note')
    frame=slide.notes_slide.notes_text_frame
    require(frame is not None,'notes master lacks a text placeholder')
    frame.text=text
    tmp=io.BytesIO();prs.save(tmp);added=package(tmp.getvalue())
    rel='ppt/slides/_rels/'+posixpath.basename(sp)+'.rels'
    edited=[]
    for k in added.keys()-parts.keys():
        require(k.startswith(('ppt/notesSlides/','ppt/notesMasters/','ppt/theme/')) or k==rel,'unexpected part while adding note '+k)
        parts[k]=added[k];edited.append(k)
    for k in ('[Content_Types].xml','ppt/_rels/presentation.xml.rels',rel):
        if k in edited:continue
        target=xml(parts[k]);staged=xml(added[k])
        def key(n):return n.get('Id') or n.get('PartName') or n.get('Extension')
        prior={key(n) for n in target}
        for n in list(staged):
            if key(n) in prior:continue
            if k=='[Content_Types].xml':
                if n.get('PartName','').lstrip('/') not in edited:continue
            else:require(n.get('Type','').endswith(('/notesSlide','/notesMaster')),'unexpected relationship')
            target.append(n)
        if len(target)>len(prior):parts[k]=serialize(target);edited.append(k)
    require(any(x.startswith('ppt/notesSlides/notesSlide') for x in rels(parts,sp).values()),'note not attached')
    return '',text,edited

def edit(ir,paths,out):
    src=paths[ir['edit_source_id']];original=package(src);parts=dict(original);pages=slide_parts(parts)
    changes=[];allowed=set()
    shutil.copyfile(src,out/'original.pptx')
    for e in ir['edits']:
        target_id=None
        i=e['slide'];require(1<=i<=len(pages),'invalid slide number')
        sp=pages[i-1];root=xml(parts[sp]);operation=e['operation'];key=None
        if operation=='add_notes':
            old,new,edited=insert_notes(parts,sp,e)
        elif operation=='set_notes':
            part=one((x for x in rels(parts,sp).values() if x.startswith('ppt/notesSlides/notesSlide')),'notes part')
            tree=xml(parts[part])
            sh=one(tree.xpath('.//p:sp[p:nvSpPr/p:nvPr/p:ph[@type="body"]]',namespaces=ns),'notes body')
            if e.get('expected_text')=='' and not any(t.text for t in sh.findall('.//a:t',ns)):
                old,new='',e['new_text'];require(new.strip(),'missing replacement note')
                tx=sh.find('p:txBody',ns)
                require(tx is not None,'missing notes text container')
                for p in tx.findall('a:p',ns):tx.remove(p)
                for line in new.split('\n'):
                    para=X.SubElement(tx,'{'+ns['a']+'}p')
                    run=X.SubElement(para,'{'+ns['a']+'}r')
                    X.SubElement(run,'{'+ns['a']+'}t').text=line
            else:old,new=replace_run(sh,e)
            parts[part]=serialize(tree);edited=[part]
        else:
            require('shape_id' in e or 'shape_name' in e,'supply shape ID/name')
            matches=[]
            for meta in root.xpath('.//p:sp/p:nvSpPr/p:cNvPr|.//p:graphicFrame/p:nvGraphicFramePr/p:cNvPr|.//p:pic/p:nvPicPr/p:cNvPr',namespaces=ns):
                if 'shape_id' in e and str(e['shape_id'])!=meta.get('id'):continue
                if 'shape_name' in e and e['shape_name']!=meta.get('name'):continue
                matches.append(meta.getparent().getparent())
            obj=one(matches,'ambiguous shape')
            target_id=int(obj.find('.//p:cNvPr',ns).get('id'))
            if operation=='set_chart_value':old,new,edited,key=change_value(parts,sp,obj,e)
            else:
                edited=[sp]
                if operation in ('set_text','set_cell'):
                    if operation=='set_cell':
                        require(e['row']>=0 and e['column']>=0,'invalid table address')
                        obj=obj.findall('.//a:tr',ns)[e['row']].findall('a:tc',ns)[e['column']]
                    else:require(obj.tag=='{'+ns['p']+'}sp','set_text targets a text shape')
                    old,new=replace_run(obj,e)
                elif operation in ('move_shape','resize_shape'):
                    tr=one(obj.xpath('./p:spPr/a:xfrm|./p:xfrm',namespaces=ns),'explicit transform')
                    old={};new={}
                    for k in (('x','y') if operation=='move_shape' else ('cx','cy')):
                        if k not in e:continue
                        n=tr.find('a:off' if k in ('x','y') else 'a:ext',ns)
                        require(type(e[k]) is int and e[k]>=(1 if k.startswith('c') else 0),'invalid EMU')
                        old[k]=n.get(k);n.set(k,str(e[k]));new[k]=e[k]
                    require(new and any(str(new[k])!=old[k] for k in new),'empty transform')
                else:raise ValueError('unsupported edit '+operation)
                parts[sp]=serialize(root)
        allowed.update(edited)
        changes.append(dict(slide=i,operation=operation,target=e.get('shape_name',e.get('shape_id','notes')),before=old,after=new,cell=key,parts=edited,refs=e['evidence_ids'],reason=e.get('reason')))
        changes[-1].update(shape_id=target_id,category=e.get('category'),undo_value=old)
    changed={k for k in parts if parts[k]!=original.get(k)}
    require(changed==allowed and changed,'empty or out-of-scope edit')
    dest=out/(ir['output_stem']+'.pptx');dest.write_bytes(zipped(parts))
    saved=package(dest)
    require(set(saved)==set(original)|allowed and all(original[k]==saved[k] for k in original if k not in allowed),'unexpected package change')
    require(slide_parts(saved)==pages,'slide order changed')
    for e in ir['edits']:
        if e['operation']=='add_notes':
            require(inventory(dest)['slides'][e['slide']-1]['notes']==e['new_text'],'new notes not readable')
    dump(out/'edit_audit.json',dict(changes=changes,added_parts=sorted(set(saved)-set(original)),changed_parts=sorted(changed),non_target_count=len(set(original)-changed),non_target_preserved=True,sha256_by_part={k:[digest(original[k]) if k in original else None,digest(saved[k])] for k in sorted(changed)}))
    import consistency
    consistency.audit(original,saved,ir,changes,dest,out)
    return dest,changes

def after_render(out,ir,paths,path,art):
    if ir['mode']!='edit':return
    from PIL import Image,ImageChops,ImageDraw
    from core import read,sha
    before=package(out/'original.pptx');after=package(path)
    log=read(out/'edit_audit.json')
    pages=[];failures=[]
    def shape_view(data,part):
        page=xml(data[part]);objects={}
        for child in page.xpath('.//p:sp|.//p:pic|.//p:graphicFrame|.//p:cxnSp',namespaces=ns):
            sid=int(child.find('.//p:cNvPr',ns).get('id'))
            require(sid not in objects,'duplicate shape id')
            objects[sid]=digest(X.tostring(child,method='c14n'))
        return objects
    for i,sp in enumerate(slide_parts(before),1):
        edits=[c for c in log['changes'] if c['slide']==i]
        old,new=shape_view(before,sp),shape_view(after,sp)
        patch=[k for k in old.keys()|new.keys() if old.get(k)!=new.get(k)]
        if set(patch)-{e['shape_id'] for e in edits}:failures.append([i,'nontarget shape changed'])
        prev=art['before']['previews'][i-1];now=art['previews'][i-1]
        with Image.open(out/prev) as x,Image.open(out/now) as y:
            a=x.convert('RGB');b=y.convert('RGB')
            require(a.size==b.size,'preview dimensions changed')
            rgb=ImageChops.difference(a,b).split()
            delta=ImageChops.lighter(ImageChops.lighter(rgb[0],rgb[1]),rgb[2])
            mask=delta.point(lambda u:255 if u>8 else 0)
            area=mask.getbbox();count=mask.histogram()[255]
            note_only=all(e['operation'] in ('set_notes','add_notes') for e in edits)
            if count and note_only:failures.append([i,'unexpected visible change on protected page'])
            proof=None
            if count:
                proof='difference-%03d.png'%i
                marked=Image.blend(b,Image.new('RGB',b.size,'white'),.74)
                marked.paste('#c93539',(0,0,*b.size),mask)
                ImageDraw.Draw(marked).rectangle(area,outline='#253749',width=2)
                marked.save(out/proof)
            pages.append(dict(page=i,part=sp,before=prev,after=now,edits=edits,changed_shape_xml=sorted(patch),
                unchanged_shape_xml_count=len(old)-len(patch),changed_pixels=count,bbox=area,difference=proof,
                needs_review=bool(edits and not note_only and not count)))
    dump(out/'page_diff.json',dict(pages=pages,issues=failures,max_channel_threshold=8,rollback='original.pptx',original_sha256=sha(out/'original.pptx'),new_sha256=sha(path)))
    require(not failures,str(failures))
