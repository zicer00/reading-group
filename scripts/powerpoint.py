"""Run in an interactive Windows desktop with Microsoft PowerPoint. No WPS fallback."""
import argparse, base64, ctypes, hashlib, itertools, json, math, re, time
from pathlib import Path
from contextlib import contextmanager
from xml.etree import ElementTree as ET
import win32com.client as wc
import win32gui as wg
import win32ui
from PIL import Image

DEFAULT = Path(__file__).resolve().parents[1] / 'assets/default.pptx'

def require(ok, message):
    if not ok:
        raise ValueError(message)

def norm(t):
    return re.sub(r'\s+', '', t)

def read(f):
    return json.loads(f.read_text(encoding='utf-8-sig'))

def save(f,data):
    f.write_text(json.dumps(data,ensure_ascii=False,indent=2),encoding='utf8')

def svg_check(path,W,H):
    data=path.read_bytes()
    root=ET.fromstring(data)
    x,y,w,h=map(float,re.split(r'[\s,]+',root.attrib['viewBox'].strip()))
    require(x==y==0 and w>0 and h>0 and math.isclose(W/H,w/h,rel_tol=.0003),
            f'{path.name}: viewBox needs origin 0,0 and template aspect ratio')
    texts=[]; images=[]
    for el in root.iter():
        tag=el.tag.split('}')[-1]
        require(tag not in ('foreignObject','script','style','textPath','use','font','filter'),tag)
        for k,v in el.attrib.items():
            if k.endswith('href'):
                require(tag=='image' and v.startswith(('data:image/png;base64,','data:image/jpeg;base64,')), 'External or unsupported image')
            require('url(' not in v or re.fullmatch(r'url\(#[^()]+\)',v), 'External resource')
        if tag in ('text','tspan'):
            for attr in ('x','y','dx','dy'):
                if attr in el.attrib:
                    require(math.isfinite(float(el.get(attr))),f'Bad coordinate {attr}')
        if tag=='text':
            require(all(el.get(k) for k in ('x','y','font-family','font-size','font-weight','fill')), 'Incomplete text style')
            require(not el.get('transform'), 'Use page coordinates for text')
            text=''.join(el.itertext())
            require(norm(text), 'Blank text node')
            texts.append(text)
        if tag=='image':
            src=next(v for k,v in el.attrib.items() if k.endswith('href'))
            blob=base64.b64decode(src.split(',',1)[1],validate=True)
            images.append(hashlib.sha256(blob).hexdigest())
    require(texts, f'{path.name}: no editable text')
    return dict(file=path.name,sha256=hashlib.sha256(data).hexdigest(),viewBox=[x,y,w,h],
                rect_pt=[0,0,W,H],pt_per_unit=[W/w,H/h],texts=texts,image_hashes=images)

@contextmanager
def opened(app,path,copy):
    require(path.is_file() and path.suffix.lower()=='.pptx',str(path))
    p=app.Presentations.Open(str(path.resolve()),-1,-1 if copy else 0,-1)
    try:
        if copy: require(not p.Path,'Untitled copy required')
        v=p.Windows(1)
        v.Activate()
        v.ViewType=9
        v.WindowState=3
        v.View.ZoomToFit=True
        yield p,v
    finally:
        if copy:p.Saved=True
        p.Close()

def capture(v,W,H,path):
    wins=[]
    title=v.Presentation.Name.removesuffix('.pptx')
    def find(hwnd,_):
        if wg.GetClassName(hwnd)=='PPTFrameClass' and title in wg.GetWindowText(hwnd):
            wins.append(hwnd)
    wg.EnumWindows(find,None)
    require(wins,'No matching PowerPoint canvas')
    h=wins[0]
    require(wg.GetClassName(h)=='PPTFrameClass','PowerPoint window unavailable')
    l,t,r,b=wg.GetWindowRect(h)
    box=(v.PointsToScreenPixelsX(0)-l,v.PointsToScreenPixelsY(0)-t,
         v.PointsToScreenPixelsX(W)-l,v.PointsToScreenPixelsY(H)-t)
    dc=wg.GetWindowDC(h)
    src=win32ui.CreateDCFromHandle(dc)
    dst=src.CreateCompatibleDC()
    bmp=win32ui.CreateBitmap()
    bmp.CreateCompatibleBitmap(src,r-l,b-t)
    dst.SelectObject(bmp)
    try:
        require(ctypes.windll.user32.PrintWindow(h,dst.GetSafeHdc(),2),'PrintWindow failed')
        im=Image.frombuffer('RGB',(r-l,b-t),bmp.GetBitmapBits(True),'raw','BGRX',0,1).crop(box)
        require(im.width>120 and im.convert('L').getextrema()[1]-im.convert('L').getextrema()[0]>25,'Blank canvas')
        im.save(path)
    finally:
        dst.DeleteDC();src.DeleteDC();wg.ReleaseDC(h,dc);wg.DeleteObject(bmp.GetHandle())

def preview(s,v,path,W,H):
    v.View.GotoSlide(s.SlideIndex)
    v.Selection.Unselect()
    time.sleep(.18)
    require(v.Selection.Type==0 and v.View.Slide.SlideIndex==s.SlideIndex,'Canvas selection or page mismatch')
    s.Export(str(path.with_suffix('.png')),'PNG',3200,round(3200*H/W))
    capture(v,W,H,path.with_name(path.name+'-canvas.png'))

def rect(o):
    return [round(a,3) for a in (o.Left,o.Top,o.Width,o.Height)]

def native(s,W,H):
    objects=[]; problems=[]; pads=[]
    def walk(seq):
        for ob in seq:
            if ob.Type==6:yield from walk(ob.GroupItems)
            else:yield ob
    for o in walk(s.Shapes):
        d=dict(kind='other',type=o.Type,name=o.Name,box=rect(o))
        if o.Type in (11,28,29):problems.append(['unconverted_or_linked',o.Name])
        if o.HasTextFrame and o.TextFrame.HasText:
            r=o.TextFrame.TextRange
            d.update(kind='text',text=r.Text,size=r.Font.Size,font=r.Font.Name,lines=r.Lines().Count,
                     bounds=[round(a,3) for a in (r.BoundLeft,r.BoundTop,r.BoundWidth,r.BoundHeight)])
        elif o.Type==13:d['kind']='image'
        objects.append(d)
    content=[d for d in objects if d['kind']!='other']
    for d in content:
        x,y,w,h=d.get('bounds',d['box'])
        if min(x,y,W-x-w,H-y-h)<-.1:problems.append(['off_slide',d['name']])
        x,y,w,h=d['box']
        if min(x,y,W-x-w,H-y-h)<-.1:pads.append(['frame_off_slide',d['name']])
    for d,e in itertools.combinations(content,2):
        for key,out in [('bounds',problems),('box',pads)]:
            x,y,w,h=d.get(key,d['box']);u,v,a,b=e.get(key,e['box'])
            if min(min(x+w,u+a)-max(x,u),min(y+h,v+b)-max(y,v))>.1:
                out.append([key,d['name'],e['name']])
    counts=[sum(d['kind']==k for d in objects) for k in ('text','image','other')]
    return dict(counts=counts,items=objects,issues=problems,frame_warnings=pads)

def verify_content(meta,d):
    lines=[norm(t['text']) for t in d['items'] if t['kind']=='text']
    require(lines==list(map(norm,meta['texts'])),'Text changed, split, merged or reordered. Inspect the conversion.')
    require(d['counts'][1]==len(meta['image_hashes']),'Image count changed')
    require(all(t['lines']==1 for t in d['items'] if t['kind']=='text'),'Unexpected wrapping')

def pairs(app,p,v,W,H,files,work,report,notes,build):
    # Remove template slides only in PowerPoint's new untitled copy.
    require(not p.Path,'Refusing to edit a saved source')
    n=p.Slides.Count
    p.Slides.Add(n+1,12)
    if n:p.Slides.Range(tuple(range(1,n+1))).Delete()
    require(p.Slides.Count==1,'New blank slide missing')
    for j,f in enumerate(files,1):
        meta=svg_check(f,W,H)
        new=work/f'{j:03}.svg'
        new.write_bytes(f.read_bytes())
        s=p.Slides(1) if j==1 else p.Slides.Add(p.Slides.Count+1,12)
        s.DisplayMasterShapes=0
        v.View.GotoSlide(s.SlideIndex)
        ins=s.Shapes.AddPicture(str(new),0,-1,0,0,W,H)
        require(ins.Type==28 and rect(ins)==[0,0,round(W,3),round(H,3)],'SVG insertion mismatch')
        b=s.Duplicate().Item(1)
        preview(s,v,work/f'{j:03}-I',W,H)
        v.View.GotoSlide(b.SlideIndex)
        require(rect(b.Shapes(1))==rect(ins),'Changed rectangle on duplicate slide')
        b.Shapes(1).Select()
        require(app.ActivePresentation.Name==p.Name and app.CommandBars.GetEnabledMso('SVGEdit'),'SVGEdit unavailable')
        app.CommandBars.ExecuteMso('SVGEdit')
        for _ in range(80):
            time.sleep(.075)
            if b.Shapes.Count>1 or b.Shapes(1).Type!=28:break
        preview(b,v,work/f'{j:03}-T',W,H)
        d=native(b,W,H)
        report['pages'].append(dict(source=meta,**d))
        save(work/'report.json',report)
        print(j,f.name,'text/image/other',d['counts'],'review',len(d['issues']),flush=True)
        verify_content(meta,d)
        if build:
            if notes is not None:b.NotesPage.Shapes.Placeholders(2).TextFrame.TextRange.Text=notes[j-1].replace('\r\n','\n').replace('\n','\r')
            s.Delete()
        else:
            # In SVG-only mode the entire test deck is discarded without saving.
            pass

def run(args):
    work=args.work.resolve()
    work.mkdir(parents=True,exist_ok=False)
    if args.mode=='build':
        require(args.output and args.output.suffix.lower()=='.pptx' and not args.output.exists(),'Pass a new --output .pptx')
    else:require(not args.output,'--output is for build only')
    app=wc.Dispatch('PowerPoint.Application')
    verify=args.mode=='verify'
    path=args.deck if verify else args.template
    require(path,'--deck required for verify')
    if verify:
        for o in app.Presentations:
            require(Path(o.FullName).resolve()!=path.resolve(),'Verify a closed file or copy, not an open user presentation')
    with opened(app,path,not verify) as (p,v):
        W,H=p.PageSetup.SlideWidth,p.PageSetup.SlideHeight
        report=dict(mode=args.mode,source=str(path.resolve()),app=app.Name,version=app.Version,build=app.Build,
                    size_pt=[W,H],source_pages=p.Slides.Count,pages=[])
        print(report,flush=True)
        save(work/'report.json',report)
        if args.mode=='inspect':
            pages=args.pages or range(1,p.Slides.Count+1)
            for j in pages:
                p.Slides(j).Export(str(work/f'{j:03}-template.png'),'PNG',1280,round(1280*H/W))
            return
        if verify:
            for j in range(1,p.Slides.Count+1):
                s=p.Slides(j)
                preview(s,v,work/f'{j:03}-final',W,H)
                d=native(s,W,H)
                d['notes']=s.NotesPage.Shapes.Placeholders(2).TextFrame.TextRange.Text
                report['pages'].append(d)
                save(work/'report.json',report)
                print(j,d['counts'],'review',len(d['issues']),flush=True)
            return
        require(args.svg and args.svg.is_dir(),'--svg folder required')
        files=sorted(args.svg.glob('*.svg'),key=lambda f:int(f.stem))
        require(files and len({int(f.stem) for f in files})==len(files),'Use distinct numeric file names')
        notes=read(args.notes) if args.notes else None
        require(notes is None or (isinstance(notes,list) and len(notes)==len(files) and all(isinstance(s,str) for s in notes)), 'Provide one string per page')
        pairs(app,p,v,W,H,files,work,report,notes,args.mode=='build')
        if args.mode=='build':
            require(p.Slides.Count==len(files),'Stray template or insertion pages')
            v.View.GotoSlide(1)
            args.output.parent.mkdir(parents=True,exist_ok=True)
            require(not args.output.exists(),'Output already exists')
            p.SaveAs(str(args.output.resolve()),24)

if __name__=='__main__':
    cli=argparse.ArgumentParser(description=__doc__)
    cli.add_argument('mode',choices=['inspect','test','build','verify'])
    cli.add_argument('--template',type=Path,default=DEFAULT)
    cli.add_argument('--pages',type=int,nargs='+',help='Allowed template pages for inspect')
    for k in ['svg','notes','output','deck','work']:
        cli.add_argument('--'+k,type=Path,required=k=='work')
    run(cli.parse_args())
