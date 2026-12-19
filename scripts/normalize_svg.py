"""Make SVG user units match the actual slide's 96 dpi pixel dimensions. Re-test afterwards."""
from pathlib import Path
import argparse,json,math,re
import xml.etree.ElementTree as ET

ET.register_namespace('','http://www.w3.org/2000/svg')
ET.register_namespace('xlink','http://www.w3.org/1999/xlink')
num=r'[-+]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?'
def convert(src,target,W,H):
    root=ET.parse(src).getroot()
    x,y,w,h=map(float,re.split(r'[\s,]+',root.get('viewBox').strip()))
    if (x,y)!=(0,0) or not math.isclose(w/h,W/H,rel_tol=.0003):
        raise ValueError('Re-layout to match the actual template aspect ratio.')
    factor=(W/0.75)/w
    def n(s):return f'{float(s)*factor:.6f}'.rstrip('0').rstrip('.') or '0'
    for el in root.iter():
        tag=el.tag.split('}')[-1]
        if tag not in 'svg defs rect text tspan image path line polygon polyline circle ellipse g linearGradient stop title desc'.split():
            raise ValueError(f'Unsupported {tag}')
        if any(key in el.attrib for key in ['transform','style','gradientTransform','textLength','stroke-dasharray']):
            raise ValueError('Flatten CSS, paths, dashes and transforms first')
        if tag=='path':
            raise ValueError('Scale paths in the source generator')
        if tag=='linearGradient' and el.get('gradientUnits')!='userSpaceOnUse':continue
        for attr in 'x y dx dy x1 x2 y1 y2 width height rx ry r cx cy stroke-width font-size letter-spacing'.split():
            if attr not in el.attrib or el.attrib[attr].endswith('%'):continue
            value=el.attrib[attr].removesuffix('px')
            if not re.fullmatch(num,value):raise ValueError(f'Use numeric user units for {attr}')
            el.set(attr,n(value))
        if 'points' in el.attrib:
            el.set('points',re.sub(num,lambda m:n(m[0]),el.get('points')))
    root.set('width',n(w));root.set('height',n(h))
    root.set('viewBox',f'0 0 {n(w)} {n(h)}')
    ET.ElementTree(root).write(target,encoding='utf-8',xml_declaration=True)
    print(src.name,'coordinate multiplier',factor,'new viewBox',root.get('viewBox'))

if __name__=='__main__':
    cli=argparse.ArgumentParser(description=__doc__)
    for name in ['report','source','dest']:cli.add_argument(name,type=Path)
    args=cli.parse_args()
    W,H=json.loads(args.report.read_text(encoding='utf8'))['size_pt']
    files=list(args.source.glob('*.svg'))
    if not files:raise ValueError('No SVG input')
    args.dest.mkdir(parents=True,exist_ok=False)
    for f in files:convert(f,args.dest/f.name,W,H)
