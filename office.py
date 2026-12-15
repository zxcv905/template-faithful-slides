"""Bounded reads of Office relationships, chart caches and embedded workbook cells."""
import io, posixpath, re, zipfile, math, hashlib
from pathlib import Path
from lxml import etree as X
from pptx import Presentation

ns=dict(p='http://schemas.openxmlformats.org/presentationml/2006/main',a='http://schemas.openxmlformats.org/drawingml/2006/main',r='http://schemas.openxmlformats.org/officeDocument/2006/relationships',c='http://schemas.openxmlformats.org/drawingml/2006/chart',s='http://schemas.openxmlformats.org/spreadsheetml/2006/main')
def require(ok,why):
    if not ok: raise ValueError(why)
def xml(b):
    require(b'<!DOCTYPE' not in b and b'<!ENTITY' not in b,'unsafe XML declaration')
    return X.fromstring(b,X.XMLParser(resolve_entities=False,no_network=True,load_dtd=False))
def serialize(t):return X.tostring(t,encoding='UTF-8',xml_declaration=True,standalone=True)
def digest(b):return hashlib.sha256(b).hexdigest()
def package(obj):
    with zipfile.ZipFile(io.BytesIO(obj) if isinstance(obj,bytes) else obj) as z:
        names=z.namelist()
        require(len(names)==len(set(names)) and len(names)<5000 and sum(i.file_size for i in z.infolist())<300*1024*1024,'oversized or duplicate package parts')
        require(all(not (n.startswith('/') or '..' in n.split('/') or '\\' in n or ':' in n or 'vbaproject' in n.lower()) for n in names),'unsafe package name or macro')
        data={n:z.read(n) for n in names}
    for k,b in data.items():
        if k.endswith('.rels'):
            for rel in xml(b):
                if rel.get('TargetMode')=='External':
                    require(rel.get('Type','').endswith('/hyperlink'),'external media/data relationship')
        if k.endswith('.xml'):require(b'<!DOCTYPE' not in b and b'<!ENTITY' not in b,'unsafe XML')
    return data
def zipped(parts):
    buf=io.BytesIO()
    with zipfile.ZipFile(buf,'w',zipfile.ZIP_DEFLATED) as z:
        for name,b in parts.items():z.writestr(name,b)
    return buf.getvalue()
def rels(parts,part):
    d,n=posixpath.split(part)
    path=posixpath.join(d,'_rels',n+'.rels')
    if path not in parts:return {}
    return {r.get('Id'):posixpath.normpath(posixpath.join(d,r.get('Target'))).lstrip('/') for r in xml(parts[path]) if r.get('TargetMode')!='External'}
def linked(parts,part,node):
    t=rels(parts,part)[node.get('{'+ns['r']+'}id')]
    require(t in parts,'missing related part '+t)
    return t
def slide_parts(parts):
    p='ppt/presentation.xml'
    return [linked(parts,p,n) for n in xml(parts[p]).findall('p:sldIdLst/p:sldId',ns)]
def one(items,msg):
    items=list(items);require(len(items)==1,msg+'; found '+str(len(items)))
    return items[0]
def src_sheet(parts,sheet):
    book='xl/workbook.xml'
    sh=one((s for s in xml(parts[book]).findall('s:sheets/s:sheet',ns) if s.get('name')==sheet),'worksheet '+sheet)
    path=linked(parts,book,sh)
    return path,xml(parts[path])
def cell_value(book,node):
    value=node.findtext('s:v',None,ns)
    if node.get('t')=='s':
        texts=xml(book['xl/sharedStrings.xml']).findall('s:si',ns)
        return ''.join(texts[int(value)].xpath('.//s:t/text()',namespaces=ns))
    if node.get('t')=='inlineStr':return ''.join(node.xpath('.//s:t/text()',namespaces=ns))
    return value
def cell_node(sheet,addr):
    require(re.fullmatch('[A-Z]{1,3}[1-9][0-9]{0,6}',addr),'invalid cell address')
    return one(sheet.xpath('.//s:c[@r=$r]',r=addr,namespaces=ns),'worksheet cell '+addr)
def read_cell(book,sheet,addr):
    return cell_value(book,cell_node(src_sheet(book,sheet)[1],addr))
def addresses(formula):
    sheet,ref=formula.rsplit('!',1)
    sheet=sheet.strip("'").replace("''","'")
    m=re.fullmatch(r'([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?',ref.replace('$',''))
    require(m is not None,'requires a simple cell range: '+ref)
    if m[3] and m[3]!=m[1]:
        require(m[2]==m[4],'two-dimensional chart range')
        def col(s):
            n=0
            for c in s:n=n*26+ord(c)-64
            return n
        def label(n):
            t=''
            while n:
                n,c=divmod(n-1,26)
                t=chr(65+c)+t
            return t
        a,b=col(m[1]),col(m[3])
        require(1<=a<=b<=16384 and b-a<5000,'horizontal range outside workbook')
        return sheet,[label(n)+m[2] for n in range(a,b+1)]
    size=int(m[4] or m[2])-int(m[2])+1
    require(0<size<=5000,'unsupported chart range')
    return sheet,[m[1]+str(i) for i in range(int(m[2]),int(m[2])+size)]
def chart_links(parts,part):
    tree=xml(parts[part])
    ext=one(tree.findall('.//c:externalData',ns),'embedded workbook required')
    bookpath=linked(parts,part,ext)
    book=package(parts[bookpath]); pairs=[]; sheets={}
    for si,serie in enumerate(tree.findall('.//c:ser',ns)):
        for role in ('cat','val','xVal','yVal','tx'):
            for ref in serie.xpath('./c:'+role+'/c:numRef|./c:'+role+'/c:strRef',namespaces=ns):
                sn,addrs=addresses(ref.findtext('c:f','',ns))
                if sn not in sheets:sheets[sn]=src_sheet(book,sn)
                cells={x.get('r'):x for x in sheets[sn][1].findall('.//s:c',ns)}
                pts={int(p.get('idx')):p.find('c:v',ns) for p in ref.findall('.//c:pt',ns)}
                require(set(pts).issubset(range(len(addrs))),'cache index outside referenced range')
                for j,addr in enumerate(addrs):
                    cell=cells.get(addr)
                    value=cell_value(book,cell) if cell is not None else None
                    v=pts.get(j);cache=v.text if v is not None else None
                    same=value==cache
                    if ref.tag.endswith('numRef') and value is not None and cache is not None:
                        same=math.isclose(float(value),float(cache),rel_tol=1e-10,abs_tol=1e-12)
                    require(same,f'cache/workbook mismatch {part} {sn}!{addr}: {cache} vs {value}')
                    pairs.append((si,role,j,sn,addr,cell,v))
    require(any(r[1] in ('val','yVal') for r in pairs),'unverifiable chart values')
    return tree,bookpath,book,sheets,pairs
def chart_audit(path):
    data=package(path);records=[]
    for page,part in enumerate(slide_parts(data),1):
        for node in xml(data[part]).findall('.//c:chart',ns):
            cp=linked(data,part,node)
            try:
                tree,bp,book,sheets,pairs=chart_links(data,cp)
                records.append(dict(slide=page,part=cp,book=bp,checked=len(pairs),cells=[dict(series=i,role=r,index=j,cell=sn+'!'+addr,value=v.text if v is not None else None) for i,r,j,sn,addr,cell,v in pairs]))
            except Exception as e:records.append(dict(slide=page,part=cp,error=str(e)))
    return records
def open_deck(path):
    package(path)
    return Presentation(str(path))
def layout_info(layout):
    return dict(name=layout.name,part=str(layout.part.partname),slots=[dict(idx=s.placeholder_format.idx,name=s.name,type=str(s.placeholder_format.type),box=[s.left,s.top,s.width,s.height]) for s in layout.placeholders])
def inventory(path):
    actual_parts=slide_parts(package(path))
    prs=open_deck(path); pages=[]
    for i,slide in enumerate(prs.slides,1):
        shapes=[]
        for s in slide.shapes:
            t=s.text if s.has_text_frame else ''
            if s.has_table:t='\n'.join(' | '.join(c.text for c in row.cells) for row in s.table.rows)
            kind='PICTURE' if s._element.tag.endswith('}pic') else 'CHART' if s.has_chart else 'TABLE' if s.has_table else str(s.shape_type)
            shapes.append(dict(id=s.shape_id,name=s.name,text=t,kind=kind,box=[s.left,s.top,s.width,s.height],idx=s.placeholder_format.idx if s.is_placeholder else None))
        frame=slide.notes_slide.notes_text_frame if slide.has_notes_slide else None
        pages.append(dict(slide=i,part=actual_parts[i-1],layout=slide.slide_layout.name,master=str(slide.slide_layout.slide_master.part.partname),shapes=shapes,notes=frame.text if frame is not None else ''))
    return dict(slides=pages,masters=[[layout_info(l) for l in m.slide_layouts] for m in prs.slide_masters],slide_width=prs.slide_width,slide_height=prs.slide_height,charts=chart_audit(path))
