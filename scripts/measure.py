"""Screen two PowerPoint renderings for type drift. Confirm suspect crops visually."""
from pathlib import Path
import json,sys
import xml.etree.ElementTree as ET
import numpy as np
from PIL import Image

def mask(a,light):
    ink=a>166 if light else a<145
    ink[ink.mean(axis=1)>.93]=False
    return ink

def edges(m):
    y,x=m.nonzero()
    if len(y)<4:return None
    return [int(x.min()),int(y.min()),int(np.ptp(x)+1),int(np.ptp(y)+1)]

def measure(d,idx,page,wh,suffix):
    W,H=wh
    pair=[np.asarray(Image.open(d/f'{idx:03}-{k}{suffix}.png').convert('L')) for k in 'IT']
    if pair[0].shape!=pair[1].shape:raise ValueError('Different preview sizes')
    h,w=pair[0].shape
    nodes=ET.parse(d/f'{idx:03}.svg').findall('.//{*}text')
    lines=[o for o in page['items'] if o['kind']=='text']
    if len(nodes)!=len(lines):raise ValueError('Count mismatch')
    out=[]
    for i,(node,t) in enumerate(zip(nodes,lines),1):
        rec=dict(line=i,text=t['text'],review=[])
        x,y,b,a=t['bounds']
        z=max(t['size'],a/1.25)
        l=max(0,round((x-z*.27)*w/W));r=min(w,round((x+b+z*.22)*w/W))
        u=max(0,round((y-z*.08)*h/H));v=min(h,round((y+a+z*.13)*h/H))
        rec['crop_px']=[l,u,r,v]
        out.append(rec)
        if u>=v or l>=r:
            rec['review'].append('off_slide');continue
        col=node.get('fill','').lower()
        light=col in ('white','#fff','#ffffff')
        if len(col)==7 and col.startswith('#'):
            light=sum(int(col[k:k+2],16) for k in (1,3,5))>510
        crops=[mask(a0[u:v,l:r],light) for a0 in pair]
        boxes=[edges(m) for m in crops]
        if any(bb is None for bb in boxes):
            rec['review'].append('no_ink');continue
        for bb in boxes:
            if min(bb[0],bb[1],r-l-bb[0]-bb[2],v-u-bb[1]-bb[3])<=0:
                rec['review'].append('crop_touch');break
        first,second=boxes
        dx=second[0]-first[0]
        p,q=[m.sum(axis=1).astype(float) for m in crops]
        dy=int(np.argmax(np.correlate(q,p,'full'))-len(p)+1)
        delta=[round((second[k]/first[k]-1)*100,2) for k in [2,3]]
        rec.update(ink_xywh_relative_px=boxes,wh_delta_pct=delta,x_shift_pt=round(dx*W/w,3),
                   row_profile_shift_pt=round(dy*H/h,3))
        if abs(dx)>.01*w or abs(dy)>.01*h:rec['review'].append('position')
        if max(map(abs,delta))>5:rec['review'].append('size')
    return out

def run(d):
    r=json.loads((d/'report.json').read_text(encoding='utf8'))
    if r['mode'] not in ('build','test') or not r['pages']:raise ValueError('Use paired PowerPoint results.')
    data=[]
    for idx,page in enumerate(r['pages'],1):
        result={k:measure(d,idx,page,r['size_pt'],s) for k,s in [('export',''),('canvas','-canvas')]}
        data.append(result)
        print(page['source']['file'],len(result['export']),'lines; review (export, canvas)',
              [sum(bool(t['review']) for t in result[k]) for k in result])
    (d/'metrics.json').write_text(json.dumps(data,ensure_ascii=False,indent=2),encoding='utf8')

if __name__=='__main__':run(Path(sys.argv[1]))
