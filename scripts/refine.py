"""Merge and reflow native text boxes after accepting the unaltered SVG conversion."""
import argparse,copy,re,sys
from pathlib import Path
from zipfile import ZipFile,ZIP_DEFLATED
from lxml import etree as ET
sys.dont_write_bytecode=True
from powerpoint import wc,opened,read,require,norm,rect

A='{http://schemas.openxmlformats.org/drawingml/2006/main}'
def text(s):return ''.join(t.text or '' for t in s.findall('.//{*}t'))

def reflow(group,lines):
    runs=[r for s in group for r in s.findall('.//{*}r')]
    chars=[(c,r) for r in runs for c in text(r) if not c.isspace()]
    require(norm(''.join(lines))==''.join(c for c,_ in chars) and all(norm(l) for l in lines),'Reflow must preserve all non-space characters')
    p=group[0].find('.//{*}p')
    for el in list(p):
        if el.tag!=A+'pPr':p.remove(el)
    k=0
    for i,line in enumerate(lines):
        if i:ET.SubElement(p,A+'br')
        previous=None
        for c in line:
            r=chars[min(k,len(chars)-1)][1]
            if not c.isspace():k+=1
            if r is not previous:
                run=copy.deepcopy(r)
                p.append(run)
                val=run.find(A+'t');val.text=''
                previous=r
            val.text+=c
    for s in group[1:]:s.getparent().remove(s)

def patch(source,intermediate,report,edits):
    plan={}
    with ZipFile(source) as z, ZipFile(intermediate,'x',ZIP_DEFLATED) as out:
        for key in z.namelist():
            data=z.read(key)
            match=re.fullmatch(r'ppt/slides/slide(\d+).xml',key)
            if match:
                j=int(match[1])
                page=report['pages'][j-1]
                records=[t for t in page['items'] if t['kind']=='text']
                root=ET.fromstring(data)
                shapes=[s for s in root.findall('.//{*}sp') if text(s)]
                require(not root.findall('.//{*}grpSp'),'Ungroup or handle grouped transformations separately')
                require([norm(t['text']) for t in records]==[norm(text(t)) for t in shapes],f'Page {j} mismatch')
                start=0
                while start<len(records):
                    code=f'{j}.{start+1}'
                    rule=edits.pop(code,{})
                    require(not set(rule)-{'count','lines','size','x','cy','align','spacing'},code)
                    count=rule.get('count',1)
                    require(count>=1 and start+count<=len(records),code)
                    g=shapes[start:start+count]
                    s=g[0]
                    top=records[start];last=records[start+count-1]
                    x,y,w,h=top['bounds']
                    cy=(y+last['bounds'][1]+last['bounds'][3])/2
                    if count>1 or 'lines' in rule:reflow(g,rule['lines'])
                    if 'spacing' in rule:
                        pp=s.find('.//{*}pPr')
                        if pp is None:
                            pp=ET.Element(A+'pPr')
                            s.find('.//{*}p').insert(0,pp)
                        for old in pp.findall(A+'lnSpc'):pp.remove(old)
                        space=ET.Element(A+'lnSpc');pp.insert(0,space)
                        ET.SubElement(space,A+'spcPct',val=str(round(rule['spacing']*100000)))
                    body=s.find('.//{*}bodyPr')
                    body.clear()
                    body.attrib.update(dict(lIns='0',rIns='0',tIns='0',bIns='0',wrap='none',anchor='t'))
                    ET.SubElement(body,A+'spAutoFit')
                    name='RG-'+code+' '+text(s)[:18]
                    s.find('.//{*}cNvPr').set('name',name)
                    require(rule.get('align','left')=='left' or 'x' in rule,'Supply anchor x in pt for center/right')
                    plan[name]=(rule.get('x',x),rule.get('cy',cy),rule.get('align','left'),rule.get('size'))
                    start+=count
                data=ET.tostring(root,encoding='UTF-8',xml_declaration=True,standalone=True)
            out.writestr(key,data)
    require(not edits,f'Unused rules {list(edits)}')
    return plan

def main(args):
    report=read(args.report)
    require(report['mode']=='build','Use the build report for this exact native deck')
    out=args.output.resolve()
    require(out.suffix.lower()=='.pptx' and not out.exists(),'New output required')
    out.parent.mkdir(exist_ok=True,parents=True)
    tmp=out.with_suffix('.intermediate.pptx')
    plan=patch(args.draft,tmp,report,read(args.rules))
    with opened(wc.Dispatch('PowerPoint.Application'),tmp,True) as (p,v):
        require(p.Slides.Count==len(report['pages']),'Page count mismatch')
        for s in p.Slides:
            v.View.GotoSlide(s.SlideIndex)
            for ob in s.Shapes:
                if ob.Name not in plan:continue
                x,cy,align,size=plan.pop(ob.Name)
                tf=ob.TextFrame
                if size is not None:tf.TextRange.Font.Size=size
                tf.AutoSize=1
                ob.Left=x-{'left':0,'center':.5,'right':1}[align]*ob.Width
                ob.Top=cy-ob.Height*.5
        require(not plan,'Unmatched edited shapes')
        v.View.GotoSlide(1)
        p.SaveAs(str(out),24)

if __name__=='__main__':
    parser=argparse.ArgumentParser(description=__doc__)
    for name in ('draft','report','rules','output'):parser.add_argument(name,type=Path)
    main(parser.parse_args())
