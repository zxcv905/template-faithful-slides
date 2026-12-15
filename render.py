"""Actual Office rendering. Use a new output directory for every revision."""
import shutil,subprocess,tempfile,os,math,re
from pathlib import Path
from PIL import Image,ImageDraw
from office import require
def run(cmd,timeout=70):
    p=subprocess.run(cmd,capture_output=True,timeout=timeout)
    if p.returncode: raise RuntimeError(str(cmd[0])+' failed '+p.stderr.decode(errors='replace')[-400:])
    return p.stdout
def crop_pdf(path,page,box,work):
    require(type(page)==int and page>0,'physical page must be positive')
    with tempfile.TemporaryDirectory(dir=work) as tmp:
        pre=Path(tmp)/'page'
        run(['pdftoppm','-f',str(page),'-l',str(page),'-singlefile','-scale-to','2400','-png',str(path),str(pre)])
        with Image.open(pre.with_suffix('.png')) as im:
            x,y,u,v=box
            require(0<=x<u<=1 and 0<=y<v<=1,'use [left,top,right,bottom] fractions')
            cut=im.crop((int(x*im.width),int(y*im.height),math.ceil(u*im.width),math.ceil(v*im.height)))
            require(min(cut.size)>15 and len(set(cut.convert('L').getextrema()))>1,'empty crop')
            import io
            b=io.BytesIO();cut.save(b,'PNG')
            return b.getvalue()
def render(deck,work,expected):
    out=deck.parent; pdf=deck.with_suffix('.pdf')
    exe=shutil.which('libreoffice') or shutil.which('soffice')
    if exe:
        profile=Path(tempfile.mkdtemp(prefix='lo-',dir=work))
        run([exe,'-env:UserInstallation='+profile.resolve().as_uri(),'--headless','--convert-to','pdf','--outdir',str(out),str(deck)],165)
        tool='LibreOffice'
        try:version=run([exe,'--version'],12).decode(errors='replace').strip()
        except Exception:version=None
    elif os.name=='nt' and os.environ.get('P2_POWERPOINT')=='1':
        import win32com.client
        app=win32com.client.Dispatch('PowerPoint.Application')
        version=str(app.Version)
        doc=app.Presentations.Open(str(deck),True,False,False)
        try:doc.SaveAs(str(pdf),32)
        finally:doc.Close()
        tool='PowerPoint'
    else:raise RuntimeError('Missing LibreOffice; editable file preserved, preview unverified')
    require(pdf.is_file() and pdf.read_bytes().startswith(b'%PDF-'),'missing PDF')
    preview=out/(deck.stem+'-pages');preview.mkdir(exist_ok=True)
    run(['pdftoppm','-scale-to','1260','-png',str(pdf),str(preview/'p')],115)
    imgs=sorted(preview.glob('p-*.png'),key=lambda p:int(p.stem.split('-')[-1]))
    require(len(imgs)==expected and expected>0,'slide count vs PDF preview mismatch')
    sheet=Image.new('RGB',(1250,375*math.ceil(len(imgs)/2)),'#e5e8eb')
    for i,img in enumerate(imgs):
        with Image.open(img) as im:
            im.thumbnail((610,345));x=i%2*625+7;y=i//2*375+6
            sheet.paste(im,(x,y));ImageDraw.Draw(sheet).text((x,y+346),str(i+1),fill='#172738')
    contact=out/(deck.stem+'-contact.png');sheet.save(contact)
    fonts={'status':'unavailable'}
    if shutil.which('pdffonts'):
        try:
            listing=run(['pdffonts',str(pdf)],15).decode('utf8','replace').splitlines()
            fonts=dict(status='extracted',pdffonts=listing)
        except Exception as e:fonts=dict(status='failed',reason=str(e))
    return dict(pdf=pdf.name,previews=[i.relative_to(out).as_posix() for i in imgs],contact_sheet=contact.name,renderer=tool,renderer_version=version,fonts=fonts)
def pdf_check(pdf,inv):
    """Text preservation heuristic; do not infer semantic correctness."""
    if not shutil.which('pdftotext'):return {'status':'not_checked'}
    variants=[run(['pdftotext',mode,'-enc','UTF-8',str(pdf),'-']).decode('utf8',errors='replace').split('\f') for mode in ('-layout','-raw')]
    norm=lambda s:re.sub(r'[\W_]','',s).lower()
    flags=[]
    for i,page in enumerate(inv['slides']):
        targets=[sh['text'] for sh in page['shapes'] if sh.get('text')]
        seq=[norm(raw[i]) for raw in variants if i<len(raw)]
        for t in targets:
            for line in t.splitlines():
                x=norm(line)
                if len(x)>6 and not any(x in s for s in seq):flags.append([i+1,line[:96]])
    return dict(status='inspect' if flags else 'no_missing_text_detected',possible_line_break_or_clipping=flags)
