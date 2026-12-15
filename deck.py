"""Editable content with layout inheritance, named slots and visual source links."""
from office import *
from render import crop_pdf
from pptx.util import Pt
from pptx.enum.text import MSO_ANCHOR,PP_ALIGN
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE,XL_LEGEND_POSITION
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from PIL import Image
from copy import deepcopy
from core import dump
TYPES={'column':XL_CHART_TYPE.COLUMN_CLUSTERED,'bar':XL_CHART_TYPE.BAR_CLUSTERED,'line':XL_CHART_TYPE.LINE_MARKERS,'pie':XL_CHART_TYPE.PIE}
def text(s):return str(s.get('text','')) if isinstance(s,dict) else str(s)
def rgb(h):return RGBColor.from_string(h)
def put(shape,box):
    if all(getattr(shape,k)==int(v) for k,v in zip(('left','top','width','height'),box)):return
    shape.left,shape.top,shape.width,shape.height=map(int,box)
def link_slot(slide,obj,idx):
    if idx is None:return
    slot=slide.placeholders[idx]
    source=slot._element.find('.//p:nvPr/p:ph',ns)
    require(source is not None,'placeholder metadata missing')
    target=obj._element.find('.//p:nvPr',ns)
    require(target is not None and target.find('p:ph',ns) is None,'invalid visual placeholder')
    target.insert(0,deepcopy(source))
    old=slot._element
    old.getparent().replace(old,obj._element)
def rect(slide,b,color):
    sh=slide.shapes.add_shape(MSO_SHAPE.RECTANGLE,*map(int,b))
    sh.fill.solid();sh.fill.fore_color.rgb=rgb(color);sh.line.fill.background()
    sh.shadow.inherit=False
def textbox(slide,box,txt,size,color=None,bold=False,name='Text'):
    sh=slide.shapes.add_textbox(*map(int,box));sh.name=name
    write(sh,[txt],size,color,bold)
    return sh
def write(sh,lines,size=None,color=None,bold=False):
    tf=sh.text_frame;tf.clear();tf.word_wrap=True
    if size:
        tf.auto_size=None;tf.margin_top=tf.margin_bottom=0;tf.margin_left=tf.margin_right=0;tf.vertical_anchor=MSO_ANCHOR.MIDDLE
    for i,l in enumerate(lines):
        par=tf.paragraphs[0] if i==0 else tf.add_paragraph()
        par.text=str(l)
        if size:
            par.font.size=Pt(size);par.space_after=Pt(9 if len(lines)>1 else 0)
            pp=par._p.get_or_add_pPr()
            pp.set('marL','0');pp.set('indent','0')
            for node in list(pp):
                if X.QName(node).localname.startswith('bu'):pp.remove(node)
            pp.insert(0,X.Element('{'+ns['a']+'}buNone'))
        if bold:par.font.bold=True
        if color:par.font.color.rgb=rgb(color)
def image(slide,b,blob):
    with Image.open(io.BytesIO(blob)) as im:
        w,h=im.size;require(w*h<80000000,'image too large')
    x,y,W,H=b;scale=min(W/w,H/h)
    iw,ih=int(w*scale),int(h*scale)
    return slide.shapes.add_picture(io.BytesIO(blob),int(x+(W-iw)/2),int(y+(H-ih)/2),iw,ih)
def chart(slide,b,v):
    data=CategoryChartData();cats=v['categories'];data.categories=[str(c) for c in cats]
    require(cats and v['series'] and v.get('unit'),'chart categories, series and unit required')
    for ser in v['series']:
        vals=ser['values']
        require(len(vals)==len(cats) and all(x is None or type(x) in (int,float) and math.isfinite(x) for x in vals),'chart values must match categories')
        data.add_series(ser['name'],vals,number_format=v.get('number_format','General'))
    kind=v.get('type','column')
    require(kind!='pie' or len(v['series'])==1,'pie requires a single series')
    sh=slide.shapes.add_chart(TYPES[kind],*map(int,b),data)
    c=sh.chart;c.has_legend=len(v['series'])>1 or kind=='pie'
    if c.has_legend:c.legend.position=XL_LEGEND_POSITION.BOTTOM;c.legend.include_in_layout=False
    c.font.size=Pt(13)
    header=v.get('chart_title',v['series'][0]['name'] if len(v['series'])==1 else '')
    c.has_title=bool(header)
    if header:c.chart_title.text_frame.text=header
    if kind!='pie':
        ax=c.value_axis;ax.has_title=True;ax.axis_title.text_frame.text=v['unit']
        ax.has_major_gridlines=True
        ax.major_gridlines.format.line.color.rgb=rgb('DFE7EB')
        ax.major_gridlines.format.line.width=Pt(.7)
        if kind in ('column','bar'):
            c.plots[0].has_data_labels=True;c.plots[0].data_labels.font.size=Pt(14)
            if not v.get('theme_colors'):
                for idx,ser in enumerate(c.series):
                    ser.format.fill.solid();ser.format.fill.fore_color.rgb=rgb(['08796E','315779','A5552D','7D5597'][idx%4])
            if v.get('point_colors'):
                require(len(c.series)==1 and len(v['point_colors'])==len(cats),'point colors length')
                for pt,col in zip(c.series[0].points,v['point_colors']):
                    pt.format.fill.solid();pt.format.fill.fore_color.rgb=rgb(col)
    return sh
def table(slide,b,v):
    rows=v['rows'];require(rows and rows[0] and all(len(r)==len(rows[0]) for r in rows),'rectangular table required')
    x,y,w,h=b
    desired=min(h,len(rows)*Pt(v.get('row_pt',50)))
    sh=slide.shapes.add_table(len(rows),len(rows[0]),*map(int,[x,y+(h-desired)/2,w,desired]))
    for i,r in enumerate(rows):
        for j,x in enumerate(r):
            c=sh.table.cell(i,j);c.text=str(x);c.vertical_anchor=MSO_ANCHOR.MIDDLE
            for p in c.text_frame.paragraphs:p.font.size=Pt(v.get('font_pt',18))
    return sh
def boxes(slide,spec,w,h,brand):
    title=slide.shapes.title
    slots={p.placeholder_format.idx:p for p in slide.placeholders if p!=title and all(z is not None and z>0 for z in (p.width,p.height)) and int(p.placeholder_format.type) not in (13,15,16)}
    def lookup(ix):
        require(ix in slots,'missing requested placeholder '+str(ix))
        return slots.pop(ix)
    def box(p):return [p.left,p.top,p.width,p.height]
    visual=spec.get('visuals',[])
    body=None
    if 'body_idx' in spec:body=lookup(spec['body_idx'])
    bb=[.062*w,.27*h,.875*w,.55*h]
    vb=[.44*w,.25*h,.50*w,.57*h]
    manual={i:box(lookup(v['idx'])) for i,v in enumerate(visual) if 'idx' in v}
    if body is None and (spec.get('key_message') or spec.get('bullets')):
        opts=[s for s in slots.values() if int(s.placeholder_format.type) in (2,4,7)]
        if opts:body=lookup(sorted(opts,key=lambda p:p.left)[0].placeholder_format.idx)
    if brand and body is not None:
        bb=box(body);bb[3]=min(bb[3],.864*h-bb[1])
    if visual and len(manual)<len(visual):
        if brand and slots:
            for i,v in enumerate(visual):
                if i not in manual and slots and 'box' not in v:
                    v['idx']=max(slots,key=lambda j:slots[j].width*slots[j].height)
                    manual[i]=box(lookup(v['idx']))
        if len(manual)<len(visual):
            x,y,W,H=bb
            if spec.get('key_message') or spec.get('bullets'):
                bb=[x,y,.38*W,H];vb=[x+.423*W,y,.577*W,H]
            else:vb=bb
    n=max(1,len(visual)-len(manual));i0=0;vbs=[]
    for i,v in enumerate(visual):
        if i in manual:vbs.append(manual[i])
        else:
            x,y,W,H=vb;vbs.append([x+i0*W/n,y,W/n-.01*w,H]);i0+=1
    if not brand and len(visual) in (3,4) and not manual and not any(o.get('box') for o in visual):
        x,y,W,H=vb;gap=.018*w
        vbs=[[x+(i%2)*(W+gap)/2,y+(i//2)*(H+.026*h)/2,(W-gap)/2,(H-.026*h)/2] for i in range(len(visual))]
    def custom(v):
        x,y,W,H=v;return [x*w,y*h,W*w,H*h]
    if spec.get('body_box'):bb=custom(spec['body_box'])
    for i,v in enumerate(visual):
        if 'box' in v:vbs[i]=custom(v['box'])
    for b in [bb]+vbs:
        require(b[0]>=0 and b[1]>=0 and b[2]>0 and b[3]>0 and b[0]+b[2]<=w+10 and b[1]+b[3]<=h+10,'slot outside canvas')
    return title,body,bb,vbs
def generate(ir,paths,out,work,special):
    template=ir.get('template',{}).get('source_id')
    prs=open_deck(paths[template]) if template else Presentation()
    if not template:prs.slide_width=12192000;prs.slide_height=6858000
    w,h=prs.slide_width,prs.slide_height
    for el in list(prs.slides._sldIdLst):
        prs.part.drop_rel(el.rId);prs.slides._sldIdLst.remove(el)
    report=dict(template=template,master_count=len(prs.slide_masters),size=[w,h],pages=[])
    ev={e['id']:e for e in ir['evidence']}
    for i,s in enumerate(ir['slides'],1):
        m=prs.slide_masters[s.get('master',0)]
        candidates=[l for l in m.slide_layouts if l.name==s['layout']]
        layout=one(candidates,'unique layout '+s['layout']) if 'layout_index' not in s else m.slide_layouts[s['layout_index']]
        require(layout.name==s['layout'],'layout name/index mismatch')
        sl=prs.slides.add_slide(layout);title,body,bb,vbs=boxes(sl,s,w,h,bool(template))
        def frac(a,b,c,d):return [a*w,b*h,c*w,d*h]
        cover=s['role']=='title'
        if not template:
            rect(sl,frac(.062,.061,.064,.009),'00776D')
            textbox(sl,frac(.14,.043,.65,.045),s.get('section',ir.get('section','')),12,'00776D',True,'Section')
        if title is None:title=sl.shapes.add_textbox(*map(int,frac(.06,.095,.88,.12)));title.name='Title-fallback'
        if not template or not title.height or not title.width:put(title,frac(.06,.25 if cover and not template else .096,.88,.24 if cover and not template else .136))
        write(title,[s['title']],s.get('title_pt',None if template else (36 if cover else 28)),None if template else '153145',not template)
        if not template:
            title.text_frame.paragraphs[0].alignment=PP_ALIGN.LEFT
            if cover:
                rect(sl,frac(.06,.494,.15,.006),'00776D')
        lines=([s['key_message']] if s.get('key_message') else [])+[text(b) for b in s.get('bullets',[])]
        if not template and cover and not vbs:bb=frac(.06,.525,.85,.225)
        if lines:
            if body is None:body=sl.shapes.add_textbox(*map(int,bb))
            put(body,bb);body.name='EvidenceBody-'+s['id']
            write(body,lines,s.get('body_pt',None if template else (21 if len(lines)<4 else 18)),None if template else '243D53')
            if s.get('key_message'):body.text_frame.paragraphs[0].font.bold=True
            if not template:
                for par in body.text_frame.paragraphs:par.alignment=PP_ALIGN.LEFT
                if s.get('key_message'):
                    first=body.text_frame.paragraphs[0];first.font.color.rgb=rgb('006E65')
                    first.font.size=Pt(s.get('key_pt',24 if vbs else 27))
        vinfo=[]
        for j,(v,b) in enumerate(zip(s.get('visuals',[]),vbs)):
            cap=v.get('caption','');x,y,bw,bh=b
            bh=min(bh,h*.877-y)
            size=[x,y,bw,bh-(h*.07 if cap else 0)]
            require(size[-1]>h*.09,'undersized visual slot')
            k=v['kind']
            if k=='chart':obj=chart(sl,size,dict(v,theme_colors=bool(template)))
            elif k=='table':obj=table(sl,size,v)
            elif k in ('image','pdf'):
                path=paths[v['source_id']]
                blob=path.read_bytes() if k=='image' else crop_pdf(path,v['page'],v['crop'],work)
                obj=image(sl,size,blob)
                (out/('asset-%02d-%02d'% (i,j)+('.png' if k=='pdf' else path.suffix.lower()))).write_bytes(blob)
            else:obj=special.place(sl,size,v,paths)
            obj.name=v.get('name','Visual-'+s['id']+'-'+str(j+1))
            link_slot(sl,obj,v.get('idx'))
            if cap:textbox(sl,[x,y+bh-h*.066,bw,.064*h],cap,12,None if template else '354F62',False,'Caption-'+str(j+1))
            vinfo.append(dict(kind=k,name=obj.name,box=[obj.left,obj.top,obj.width,obj.height],idx=v.get('idx'),evidence_ids=v['evidence_ids'],caption=cap))
            vinfo[-1].update(slot_box=list(map(int,b)),target_id=obj.shape_id)
        eids=list(dict.fromkeys(s.get('evidence_ids',[])+[r for b in s.get('bullets',[]) if isinstance(b,dict) for r in b.get('evidence_ids',[])]+[r for v in s.get('visuals',[]) for r in v['evidence_ids']]))
        labels=[]
        for eid in eids:
            e=ev[eid];loc=e['locator']
            label=str(loc.get('page',''))
            labels.append(e.get('label') or (e['source_id']+' p.'+label if label else eid))
        foot=s.get('citation',' · '.join(dict.fromkeys(labels)))
        if foot:
            fb=frac(*s.get('footer_box',[.06,.903,.85,.054]))
            textbox(sl,fb,foot,11,None if template else '456578',False,'EvidenceMap-'+s['id'])
        if not template:textbox(sl,frac(.922,.903,.06,.054),str(i).zfill(2),11,'00776D',True,'Page')
        notes=sl.notes_slide.notes_text_frame
        require(notes is not None,'layout lacks notes body')
        notes.text=s.get('notes','')+'\n'+s.get('transition','')+'\n'+s.get('cue','')+'\n'+foot+'\n'+' '.join(eids)
        from story import fit
        report['pages'].append(dict(text_fit=fit(sl,s,template),page=i,layout=layout.name,master=str(m.part.partname),layout_part=str(layout.part.partname),body_slot=body.placeholder_format.idx if body is not None and body.is_placeholder else None,objects=vinfo,refs=eids,title=s['title']))
    path=out/(ir['output_stem']+'.pptx');prs.save(str(path))
    dump(out/'template_report.json',report)
    return path,report['pages']
