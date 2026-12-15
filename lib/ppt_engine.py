"""PPTX generation, template use, local OOXML edits and actual offline rendering."""
import hashlib, json, math, os, re, shutil, subprocess, tempfile, zipfile
from pathlib import Path
from .core import check, dump, sha, inside

def pptx_module():
    try:
        import pptx
        return pptx
    except ImportError as exc:
        raise RuntimeError('python-pptx is a declared host prerequisite; runtime installation is forbidden') from exc

def inventory(path):
    p=pptx_module(); prs=p.Presentation(str(path))
    layouts=[{'index':i,'name':x.name} for i,x in enumerate(prs.slide_layouts)]
    slides=[]
    for i,slide in enumerate(prs.slides,1):
        shapes=[]
        for sh in slide.shapes:
            shapes.append({'id':sh.shape_id,'name':sh.name,'text':sh.text if getattr(sh,'has_text_frame',False) else '',
                           'left':int(sh.left),'top':int(sh.top),'width':int(sh.width),'height':int(sh.height)})
        notes=''
        try: notes=slide.notes_slide.notes_text_frame.text
        except Exception: pass
        slides.append({'slide':i,'layout':slide.slide_layout.name,'shapes':shapes,'notes':notes})
    return {'slides':slides,'layouts':layouts,'master_count':len(prs.slide_masters),'slide_width':int(prs.slide_width),'slide_height':int(prs.slide_height)}

def remove_template_slides(prs):
    for slide_id in list(prs.slides._sldIdLst):
        rel_id=slide_id.rId
        prs.part.drop_rel(rel_id)
        prs.slides._sldIdLst.remove(slide_id)

def source_path(ir,root,source_id):
    matches=[s for s in ir.get('sources',[]) if s['id']==source_id]
    if len(matches)!=1: raise ValueError('Unknown source ID: '+str(source_id))
    return inside(root,matches[0]['path'])

def set_text_size(shape,title=False,body_pt=20):
    if not getattr(shape,'has_text_frame',False): return
    from pptx.util import Pt
    for p in shape.text_frame.paragraphs:
        for run in p.runs: run.font.size=Pt(title and 28 or body_pt)

def generate(ir,root,out):
    p=pptx_module(); from pptx.util import Inches,Pt
    template=ir.get('template'); template_report={'mode':'host_default_development_template'}
    if template:
        path=source_path(ir,root,template['source_id']); prs=p.Presentation(str(path))
        template_report={'mode':'provided_template','source_id':template['source_id'],'master_count':len(prs.slide_masters),'layout_names':[x.name for x in prs.slide_layouts],'slide_width':int(prs.slide_width),'slide_height':int(prs.slide_height)}
        remove_template_slides(prs)
    else:
        if not ir.get('allow_default_template',False): raise ValueError('An actual template is required unless allow_default_template is explicitly true for a synthetic/default-design case')
        prs=p.Presentation(); prs.slide_width=Inches(13.333333); prs.slide_height=Inches(7.5)
        template_report.update(master_count=len(prs.slide_masters),layout_names=[x.name for x in prs.slide_layouts],slide_width=int(prs.slide_width),slide_height=int(prs.slide_height))
    available={x.name:x for x in prs.slide_layouts}; body_pt=ir.get('style',{}).get('body_font_pt',20); enforce=ir.get('style',{}).get('enforce_font_sizes',not bool(template))
    for index,spec in enumerate(ir.get('slides',[]),1):
        layout_name=spec.get('layout') or ('Title Slide' if spec.get('role')=='title' and 'Title Slide' in available else 'Title and Content')
        if layout_name not in available: raise ValueError(f'Layout {layout_name!r} absent; available: {sorted(available)}')
        slide=prs.slides.add_slide(available[layout_name]); title=slide.shapes.title
        if title is None: raise ValueError(f'Layout {layout_name!r} has no title placeholder')
        title.text=spec.get('title','')
        if enforce:set_text_size(title,True)
        body=None
        for sh in slide.placeholders:
            if sh==title: continue
            try:
                if int(sh.placeholder_format.type) in {2,3,4,7}: body=sh; break
            except Exception: pass
        if body is None: body=slide.shapes.add_textbox(Inches(.7),Inches(1.5),Inches(11.9),Inches(4.9))
        body.name='EvidenceBody-'+spec['id']; tf=body.text_frame; tf.clear(); tf.word_wrap=True
        entries=[]
        if spec.get('key_message'): entries.append(('Key message: '+spec['key_message'],True))
        entries += [(b['text'] if isinstance(b,dict) else str(b),False) for b in spec.get('bullets',[])]
        if not entries: entries=[('',False)]
        for j,(text,key) in enumerate(entries):
            para=tf.paragraphs[0] if j==0 else tf.add_paragraph(); para.text=text; para.level=0
            if key:
                for run in para.runs: run.font.bold=True
        if enforce:set_text_size(body,False,body_pt)
        # Keep a source strip below the content box without altering template masters.
        footer_h=Inches(.34); max_h=prs.slide_height-body.top-Inches(.5)
        if max_h>Inches(.5) and body.height>max_h: body.height=max_h
        footer=slide.shapes.add_textbox(Inches(.45),prs.slide_height-Inches(.39),prs.slide_width-Inches(.9),Inches(.25))
        footer.name='EvidenceMap-'+spec['id']; refs=list(dict.fromkeys(spec.get('evidence_ids',[])+[eid for b in spec.get('bullets',[]) if isinstance(b,dict) for eid in b.get('evidence_ids',[])]))
        footer.text_frame.text='Evidence: '+(', '.join(refs) if refs else 'task/layout only; no external scientific claim')
        for para in footer.text_frame.paragraphs:
            for run in para.runs: run.font.size=Pt(9)
        notes=slide.notes_slide.notes_text_frame
        notes.text=spec.get('notes','')+'\n\nTiming: '+str(spec.get('duration_seconds','not specified'))+' seconds\nEvidence IDs: '+', '.join(refs)
        for sh in slide.shapes:
            if sh.name.startswith('TextBox'): sh.name='Content-'+spec['id']
    stem=re.sub(r'[^A-Za-z0-9_.-]+','-',ir.get('output_stem','deck')).strip('.') or 'deck'; path=Path(out)/(stem+'.pptx'); prs.save(str(path))
    dump(Path(out)/'template_report.json',template_report)
    return {'checks':[check('editable PPTX generated',path.is_file() and path.stat().st_size>0),check('actual template/layout used',True,template_report),check('speaker notes written',all('Evidence IDs:' in s.notes_slide.notes_text_frame.text for s in prs.slides))],
            'changes':[{'change':'Generated deck from evidence-linked slide IR using actual master/layout objects','human_confirmation':'not_obtained'}], 'deck':path}

def apply_edits(ir,root,out):
    from lxml import etree
    source=source_path(ir,root,ir['edit_source_id']); stem=re.sub(r'[^A-Za-z0-9_.-]+','-',ir.get('output_stem','deck')).strip('.') or 'deck'; target=Path(out)/(stem+'.pptx')
    with zipfile.ZipFile(source) as zin:
        original={n:zin.read(n) for n in zin.namelist()}; infos={n:zin.getinfo(n) for n in zin.namelist()}
    modified=dict(original); changes=[]; ns={'p':'http://schemas.openxmlformats.org/presentationml/2006/main','a':'http://schemas.openxmlformats.org/drawingml/2006/main'}
    for edit in ir.get('edits',[]):
        number=edit['slide']; part=f'ppt/slides/slide{number}.xml'
        if part not in modified: raise ValueError('Target slide part absent: '+part)
        parser=etree.XMLParser(resolve_entities=False,no_network=True,remove_blank_text=False); tree=etree.fromstring(modified[part],parser)
        candidates=[]
        for node in tree.xpath('.//p:sp',namespaces=ns):
            meta=node.find('./p:nvSpPr/p:cNvPr',ns)
            if meta is not None and (str(meta.get('id'))==str(edit.get('shape_id')) or meta.get('name')==edit.get('shape_name')): candidates.append(node)
        if len(candidates)!=1: raise ValueError(f'Edit target must resolve exactly once: slide {number}, {edit.get("shape_name",edit.get("shape_id"))}; got {len(candidates)}')
        node=candidates[0]; texts=node.xpath('.//a:t',namespaces=ns); before=''.join(x.text or '' for x in texts)
        if edit['operation']=='set_text':
            if before!=edit.get('expected_text'): raise ValueError(f'Edit precondition failed: expected {edit.get("expected_text")!r}, got {before!r}')
            if not texts: raise ValueError('Target shape has no editable text run')
            texts[0].text=edit['new_text']
            for extra in texts[1:]: extra.text=''
            after=edit['new_text']
        elif edit['operation'] in {'move_shape','resize_shape'}:
            xfrm=node.find('./p:spPr/a:xfrm',ns)
            if xfrm is None: raise ValueError('Target shape lacks editable transform')
            off=xfrm.find('./a:off',ns); ext=xfrm.find('./a:ext',ns)
            before=str({'x':off.get('x'),'y':off.get('y'),'cx':ext.get('cx'),'cy':ext.get('cy')})
            if edit['operation']=='move_shape':
                if 'x' in edit:off.set('x',str(edit['x']))
                if 'y' in edit:off.set('y',str(edit['y']))
            else:
                if 'cx' in edit:ext.set('cx',str(edit['cx']))
                if 'cy' in edit:ext.set('cy',str(edit['cy']))
            after=str({'x':off.get('x'),'y':off.get('y'),'cx':ext.get('cx'),'cy':ext.get('cy')})
        else: raise ValueError('Unsupported bounded edit '+edit['operation'])
        modified[part]=etree.tostring(tree,xml_declaration=True,encoding='UTF-8',standalone=True)
        changes.append({'target':{'slide':number,'shape_name':edit.get('shape_name'),'shape_id':edit.get('shape_id')},'operation':edit['operation'],'before':before,'after':after,'reason':edit.get('reason'),'evidence_ids':edit.get('evidence_ids',[])})
    with zipfile.ZipFile(target,'w') as zout:
        for name,data in modified.items(): zout.writestr(infos[name],data)
    changed=sorted(n for n in original if original[n]!=modified[n]); non=[n for n in original if n not in changed and original[n]==modified[n]]
    shutil.copyfile(source,Path(out)/'original.pptx')
    audit={'input_sha256':sha(source),'output_sha256':sha(target),'changed_parts':changed,'non_target_preserved':set(changed)=={f'ppt/slides/slide{e["slide"]}.xml' for e in ir.get('edits',[])},'non_target_count':len(non),'edits':changes,'preservation_method':'Raw ZIP members copied; only targeted slide XML parsed and serialized.'}
    dump(Path(out)/'edit_audit.json',audit)
    return {'checks':[check('local OOXML edit completed',target.is_file()),check('non-target ZIP members preserved',audit['non_target_preserved'],{'changed_parts':changed,'non_target_count':len(non)})], 'changes':changes,'deck':target}

def render(deck,out,work,stem='deck'):
    out=Path(out); work=Path(work); exe=shutil.which('libreoffice') or shutil.which('soffice')
    if not exe: raise RuntimeError('LibreOffice/soffice is required for real PDF rendering')
    profile=Path(tempfile.mkdtemp(prefix='lo-profile-',dir=str(work))); cmd=[exe,'-env:UserInstallation='+profile.resolve().as_uri(),'--headless','--convert-to','pdf','--outdir',str(out),str(deck)]
    proc=subprocess.run(cmd,capture_output=True,text=True,timeout=180); pdf=out/(deck.stem+'.pdf')
    if proc.returncode or not pdf.is_file() or not pdf.read_bytes().startswith(b'%PDF-'): raise RuntimeError('LibreOffice PDF export failed: '+(proc.stdout+proc.stderr)[-2000:])
    preview_dir=out/('previews' if stem=='deck' else stem+'-previews'); preview_dir.mkdir(exist_ok=True)
    exe2=shutil.which('pdftoppm')
    if not exe2: raise RuntimeError('pdftoppm is required for per-slide PNG rendering')
    proc=subprocess.run([exe2,'-png','-r','110',str(pdf),str(preview_dir/'slide')],capture_output=True,text=True,timeout=180)
    if proc.returncode: raise RuntimeError('pdftoppm failed: '+proc.stderr)
    images=sorted(preview_dir.glob('slide-*.png'))
    if not images: raise RuntimeError('No rendered slide images')
    from PIL import Image,ImageOps,ImageDraw
    thumbs=[]
    for i,path in enumerate(images,1):
        im=Image.open(path).convert('RGB'); im.thumbnail((640,360)); tile=Image.new('RGB',(660,400),'white'); tile.paste(im,((660-im.width)//2,25)); ImageDraw.Draw(tile).text((10,5),f'Slide {i}',fill='black'); thumbs.append(tile)
    cols=2; rows=math.ceil(len(thumbs)/cols); sheet=Image.new('RGB',(cols*660,rows*400),'#d9dee5')
    for i,tile in enumerate(thumbs):sheet.paste(tile,((i%cols)*660,(i//cols)*400))
    sheet_name='contact_sheet.png' if stem=='deck' else stem+'_contact_sheet.png'; sheet.save(out/sheet_name)
    return {'pdf':pdf,'previews':[str(x.relative_to(out)) for x in images],'contact_sheet':sheet_name,'renderer':'LibreOffice + Poppler','stdout':proc.stdout}

def deck_checks(ir,out):
    path=Path(out)/(re.sub(r'[^A-Za-z0-9_.-]+','-',ir.get('output_stem','deck')).strip('.')+'.pptx'); inv=inventory(path); checks=[]
    checks.append(check('PPTX package opens',True,{'slides':len(inv['slides'])})); checks.append(check('slide count matches IR',len(inv['slides'])==len(ir.get('slides',[])) if ir['mode']!='edit' else len(inv['slides'])>0,len(inv['slides'])))
    if ir['mode']!='edit':
        for i,(actual,spec) in enumerate(zip(inv['slides'],ir['slides']),1):
            alltext='\n'.join(s['text'] for s in actual['shapes']); checks.append(check(f'slide {i} title preserved',spec.get('title','') in alltext))
            checks.append(check(f'slide {i} speaker notes',bool(actual['notes'].strip()) and 'Evidence IDs:' in actual['notes']))
            checks.append(check(f'slide {i} layout preserved',actual['layout']==spec.get('layout',actual['layout']),{'actual':actual['layout'],'requested':spec.get('layout')}))
    if ir['mode']=='edit':
        audit_path=Path(out)/'edit_audit.json'
        if audit_path.is_file():
            audit=json.loads(audit_path.read_text()); checks.append(check('edit non-target preservation',audit.get('non_target_preserved') is True,audit.get('changed_parts')))
    with zipfile.ZipFile(path) as z: checks.append(check('PPTX ZIP integrity',z.testzip() is None))
    return checks,inv

def layout_checks(inv,ir):
    """Conservative text-box estimate; native rendered-page review remains mandatory."""
    from PIL import ImageFont
    from matplotlib import font_manager
    try: font_path=font_manager.findfont(font_manager.FontProperties(family='DejaVu Sans'),fallback_to_default=True); font=ImageFont.truetype(font_path,100)
    except Exception: font=ImageFont.load_default()
    details=[]; overflow=[]; minimum=ir.get('style',{}).get('minimum_body_font_pt',18)
    for slide in inv['slides']:
        for shape in slide['shapes']:
            text=shape.get('text','').strip()
            if not text: continue
            name=shape.get('name',''); size=9 if name.startswith('EvidenceMap') else 28 if 'Title' in name else ir.get('style',{}).get('body_font_pt',20)
            width=max(10,shape['width']/12700-14); height=max(5,shape['height']/12700-8); lines=0
            for paragraph in text.splitlines() or ['']:
                words=paragraph.split(' ') if ' ' in paragraph else list(paragraph); current=''; count=1
                for word in words:
                    trial=(current+' '+word).strip(); measured=font.getlength(trial)/100*size
                    if current and measured>width: count+=1; current=word
                    else: current=trial
                lines+=max(1,count)
            required=lines*size*1.18; ok=required<=height*1.08
            item={'slide':slide['slide'],'shape':name,'estimated_font_pt':size,'estimated_lines':lines,'required_height_pt':round(required,1),'available_height_pt':round(height,1),'pass':ok}; details.append(item)
            if not ok:overflow.append(item)
    checks=[check('estimated slide text bounds',not overflow,overflow),check('declared body font meets minimum',ir.get('style',{}).get('body_font_pt',20)>=minimum,{'declared':ir.get('style',{}).get('body_font_pt',20),'minimum':minimum,'inherited_template_sizes':'native review required'})]
    return checks,{'method':'Conservative PIL text-box estimate; not a substitute for rendered-page review','shapes':details}

def pdf_checks(out,stem='deck'):
    out=Path(out); pdf=out/(stem+'.pdf'); checks=[check('real PDF export',pdf.is_file() and pdf.read_bytes().startswith(b'%PDF-'))]
    if shutil.which('pdfinfo'):
        p=subprocess.run(['pdfinfo',str(pdf)],capture_output=True,text=True,timeout=30); m=re.search(r'Pages:\s+(\d+)',p.stdout); checks.append(check('PDF page inventory',p.returncode==0 and bool(m),p.stdout[:1000] or p.stderr)); pages=int(m.group(1)) if m else 0
    else: pages=0; checks.append(check('PDF page inventory',None,'pdfinfo unavailable'))
    preview_dir=out/('previews' if stem=='deck' else stem+'-previews'); images=sorted(preview_dir.glob('slide-*.png')) if preview_dir.is_dir() else []
    checks.append(check('one rendered PNG per page',not pages or len(images)==pages,{'pages':pages,'pngs':len(images)}))
    return checks
