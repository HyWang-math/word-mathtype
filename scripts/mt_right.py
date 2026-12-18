"""MathType 7 add-in numbering. Only DOCX copies; never coerce an existing number to plain text."""
from pathlib import Path
import hashlib
import json
import re
import shutil
import subprocess
import sys
import tempfile
import zipfile
from lxml import etree as ET

W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
O = '{urn:schemas-microsoft-com:office:office}'
M = '{http://schemas.openxmlformats.org/officeDocument/2006/math}'
R = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'
EQ = O + 'OLEObject'
DSMT = 'Equation.DSMT4'

def xml(z, name):
    return ET.fromstring(z.read(name), ET.XMLParser(no_network=True, resolve_entities=False))

def fieldcodes(p):
    return ' '.join(''.join(n.itertext()) if n.tag == W+'instrText' else n.get(W+'instr','')
                    for n in p.iter() if n.tag in (W+'instrText', W+'fldSimple'))

def native(p):
    s = fieldcodes(p)
    return bool(re.search(r'\bMTPlaceRef\b',s,re.I) and re.search(r'\bSEQ\s+MTEqn\b',s,re.I))

def fingerprint(p):
    return ''.join(n.text or '' for n in p.iter(W+'t'))

def inventory(path):
    with zipfile.ZipFile(path) as z:
        if any(k.lower().endswith('vbaproject.bin') or k.lower().startswith('_xmlsignatures/') for k in z.namelist()):
            raise ValueError('signed or macro-enabled input is not supported')
        root=xml(z,'word/document.xml')
        body=root.find(W+'body')
        if body is None:
            raise ValueError('unsupported Word XML')
        rels={n.get('Id'):n.get('Target') for n in xml(z,'word/_rels/document.xml.rels')}
        order=[e for e in body.iter(EQ) if e.get('ProgID')==DSMT]
        indices={obj:i for i,obj in enumerate(order)}
        hashes=[]
        for obj in order:
            target=rels.get(obj.get(R+'id')) or ''
            name=target.lstrip('/') if target.startswith('/') else 'word/'+target
            if name not in z.namelist():
                raise ValueError('missing MathType embedding')
            hashes.append(hashlib.sha256(z.read(name)).hexdigest())
        rows=[]
        for i,p in enumerate(body.findall(W+'p'),1):
            objects=list(p.iter(EQ))
            if not any(o in indices for o in objects):
                continue
            txt=fingerprint(p).strip()
            if txt and not re.fullmatch(r'[（(]\s*[\dA-Za-z]+(?:[-.－–]\d+)*\s*[)）]',txt):
                continue
            status='ready'
            code=fieldcodes(p)
            direct=p.findall(W+'r/'+W+'object/'+EQ)
            if native(p):
                status='numbered'
            elif txt:
                status='text_number'
            elif (len(objects)!=1 or len(direct)!=1 or direct[0] not in indices or
                  re.search(r'\b(SEQ|REF|PAGEREF|NOTEREF|MTPlaceRef|MACROBUTTON)\b',code,re.I)
                  or any(ET.QName(n).localname in ('hyperlink','sdt','txbxContent','drawing','pict','ins','del','oMath',
                            'moveFrom','moveTo','sectPr','bookmarkStart','bookmarkEnd','commentRangeStart',
                            'commentRangeEnd','br','fldSimple') for n in p.iter() if isinstance(n.tag,str))):
                status='protected'
            elif p.find(W+'pPr/'+W+'pStyle') is None or p.find(W+'pPr/'+W+'pStyle').get(W+'val')!='MTDisplayEquation':
                status='unconfirmed_display'
            else:
                # Inspect run tabs only. Paragraph tab stops are layout properties.
                nodes=[n.tag for r in p.findall(W+'r') for n in r if n.tag in (W+'tab',W+'object')]
                if nodes.count(W+'object')!=1 or nodes[:nodes.index(W+'object')].count(W+'tab')>1 or nodes[nodes.index(W+'object')+1:].count(W+'tab')>1:
                    status='protected'
            rows.append(dict(id=len(rows)+1,paragraph=i,index=indices.get(objects[0],-1),status=status))
        return dict(rows=rows,hashes=hashes,paragraphs=[fingerprint(p) for p in body.iter(W+'p')],
                    math=[''.join(n.text or '' for n in e.iter(M+'t'))for e in body.iter(M+'oMath')],
                    bookmarks=[s.get(W+'name') for s in body.iter(W+'bookmarkStart') if s.get(W+'name')!='_GoBack'])

def ids(spec,n):
    if spec is None or spec.strip().lower()=='all':
        return set(range(1,n+1))
    out=set()
    for part in spec.split(','):
        m=re.fullmatch(r'(\d+)(?:-(\d+))?',part.strip())
        if not m:raise ValueError('use display IDs such as 1,3-5')
        a=int(m[1]); b=int(m[2] or m[1])
        if not 1<=a<=b<=n:raise ValueError('display ID outside 1..%d'%n)
        out.update(range(a,b+1))
    return out

def number(src,dst,logs,spec=None,expected=None):
    src,dst=Path(src),Path(dst)
    if dst.exists():raise ValueError('output exists')
    before=inventory(src)
    selection=ids(spec,len(before['rows']))
    rows=[r for r in before['rows'] if r['id'] in selection]
    if not rows:raise ValueError('no MathType display equations found')
    jobs=[r for r in rows if r['status']=='ready']
    blocked=[r for r in rows if r['status'] not in ('ready','numbered')]
    if blocked:
        logs.append('[right] protected targets '+json.dumps(blocked[:20]))
        raise ValueError('protected displays: '+','.join(str(v['id'])+'='+v['status'] for v in blocked[:6])+'; use --display-ids for ready items')
    if expected is not None and len(jobs)!=expected:
        raise ValueError('new display count mismatch; scan converted copy before numbering')
    if jobs:
        exe=shutil.which('pwsh.exe') or shutil.which('powershell.exe')
        if sys.platform!='win32' or not exe:raise RuntimeError('Windows, Word and MathType 7 required')
        with tempfile.TemporaryDirectory(dir=dst.parent,prefix='right-')as td:
            td=Path(td)
            copy=td/'working.docx'
            shutil.copyfile(src,copy)
            plan=td/'plan.json'
            plan.write_text(json.dumps(dict(jobs=jobs,count=len(before['hashes']),
                              sha=hashlib.sha256(copy.read_bytes()).hexdigest())),encoding='utf8')
            proc=subprocess.run([exe,'-NoProfile','-NonInteractive','-File',str(Path(__file__).with_suffix('.ps1')),
                                 '-CopyPath',str(copy),'-Plan',str(plan)],capture_output=True,timeout=600)
            logs.append('[right] '+(proc.stdout+proc.stderr).decode('utf8','replace')[-1500:])
            if proc.returncode or b'MTRIGHT_OK' not in proc.stdout:
                raise RuntimeError('MathType native command failed; review Word or the log; no plain-text fallback')
            after=inventory(copy)
            for k in ('hashes','paragraphs','math','bookmarks'):
                if before[k]!=after[k]:
                    raise RuntimeError('right-number preservation check failed: '+k)
            wanted={r['index']for r in jobs}
            want=[(r['index'],r['paragraph'],'numbered' if r['index'] in wanted else r['status']) for r in before['rows']]
            actual=[(r['index'],r['paragraph'],r['status'])for r in after['rows']]
            if want!=actual:
                raise RuntimeError('native field or selected-position verification failed')
            shutil.copyfile(copy,dst)
    else:
        shutil.copyfile(src,dst)
    logs.append('[right] inserted=%d existing=%d'%(len(jobs),len(rows)-len(jobs)))
    return dict(scheme='right',display_equations=len(jobs),already_numbered=len(rows)-len(jobs),
                references_replaced=0,references_skipped=True,engine='MathType7')
