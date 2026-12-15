"""Publicar solo el cuerpo editorial del documento, desde el primer Título 1."""
import html, io, json, re, sys, zipfile
from pathlib import Path
from urllib.request import urlopen
import xml.etree.ElementTree as ET

URL = 'https://docs.google.com/document/d/1JQgMqIjYedRCANIQo-duYjfhnwas9-NqSW0P18x7I7c/export?format=docx'
W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
R = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'
def val(node, path, default=''):
    e = node.find('/'.join(W+x for x in path.split('/')))
    return default if e is None else e.get(W+'val', default)

def convert(data):
    z = zipfile.ZipFile(io.BytesIO(data))
    if sum(i.file_size for i in z.infolist()) > 100_000_000:
        raise ValueError('Documento demasiado grande')
    def xml(name):
        return ET.fromstring(z.read('word/'+name))
    links = {x.get('Id'):x.get('Target','') for x in xml('_rels/document.xml.rels')}
    styles = {x.get(W+'styleId'):val(x,'name') for x in xml('styles.xml')}
    lists = {}
    if 'word/numbering.xml' in z.namelist():
        numbering = xml('numbering.xml')
        levels = {(a.get(W+'abstractNumId'), l.get(W+'ilvl')):l
                  for a in numbering.findall(W+'abstractNum') for l in a.findall(W+'lvl')}
        for n in numbering.findall(W+'num'):
            for k in range(9):
                l = levels.get((val(n,'abstractNumId'),str(k)))
                if l is not None:
                    lists[n.get(W+'numId'),str(k)] = ('bullet' if val(l,'numFmt')=='bullet' else 'decimal', val(l,'start','1'))
    def inline(x):
        tag=x.tag.split('}')[-1]
        if tag=='t': return html.escape(x.text or '')
        if tag in ('br','cr'): return '<br>'
        if tag=='tab': return '    '
        if tag not in ('p','r','hyperlink','ins','smartTag','sdt','sdtContent'): return ''
        s=''.join(inline(c) for c in x)
        if tag=='r' and s:
            for prop,t in [('b','strong'),('i','em'),('u','u'),('vertAlign','sup')]:
                propnode=x.find(W+'rPr/'+W+prop)
                if propnode is None: continue
                v=propnode.get(W+'val','1')
                if v in ('false','none','0','off','baseline'): continue
                if v=='subscript': t='sub'
                s=f'<{t}>{s}</{t}>'
        if tag=='hyperlink':
            url=links.get(x.get(R+'id'),'')
            if re.match('https?://',url,re.I):
                s=f'<a href="{html.escape(url)}">{s}</a>'
        return s
    chapters=[]
    for p in xml('document.xml').find(W+'body'):
        if p.tag==W+'tbl' and chapters:
            table=''.join('<tr>'+''.join('<td>'+'<br>'.join(inline(q) for q in cell.iter(W+'p'))+'</td>' for cell in row.findall(W+'tc'))+'</tr>' for row in p.findall(W+'tr'))
            chapters[-1]['html']+='<table>'+table+'</table>\n'
        if p.tag!=W+'p': continue
        style=val(p,'pPr/pStyle')
        match=re.fullmatch(r'(?:heading|t[ií]tulo)\s*([1-6])',styles.get(style,style),re.I)
        level=match[1] if match else ''
        title=''.join(t.text or '' for t in p.iter(W+'t')).strip()
        if level=='1' and title:
            chapters.append({'title':title,'html':''})
            continue
        if not chapters: continue
        tag='h'+level if level and title else 'p'
        attrs='' if title else ' class="blank"'
        num=val(p,'pPr/numPr/numId')
        k=val(p,'pPr/numPr/ilvl','0')
        if num.isdigit() and num!='0' and k.isdigit():
            fmt,start=lists.get((num,k),('bullet','1'))
            attrs=f' class="listitem" data-list="{num}" data-level="{k}" data-fmt="{fmt}" data-start="{int(start)}"'
        chapters[-1]['html']+=f'<{tag}{attrs}>{inline(p) or "<br>"}</{tag}>\n'
    if not chapters or not any(re.sub('<[^>]+>','',c['html']).strip() for c in chapters):
        raise ValueError('Sin capítulos válidos. Se conserva la edición anterior.')
    print(len(chapters),'capítulos')
    return {'chapters':chapters}

if __name__=='__main__':
    if len(sys.argv)>1:
        data=Path(sys.argv[1]).read_bytes()
    else:
        with urlopen(URL, timeout=45) as response:
            data=response.read(25_000_000)
    Path('contenido.json').write_text(json.dumps(convert(data),ensure_ascii=False,indent=2)+'\n', encoding='utf-8')
