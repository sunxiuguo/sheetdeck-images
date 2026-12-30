"""Offline workbook-to-Anki decks with explicit picture association. Preview v0.1."""
from __future__ import annotations
import argparse, hashlib, html, io, json, os, posixpath, re, tempfile, zipfile
from dataclasses import dataclass
from pathlib import Path
from xml.etree import ElementTree as ET
from PIL import Image

S='http://schemas.openxmlformats.org/spreadsheetml/2006/main'
R='http://schemas.openxmlformats.org/officeDocument/2006/relationships'
XDR='http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing'
A='http://schemas.openxmlformats.org/drawingml/2006/main'
def q(ns,tag): return '{'+ns+'}'+tag
def lname(tag): return tag.rsplit('}',1)[-1]
def child(elem,name):
    return next((x for x in elem if lname(x.tag)==name),None)
def children(elem,name):return [x for x in elem if lname(x.tag)==name]
def number(v):
    if not isinstance(v,str) or not re.fullmatch(r'[0-9]+',v):raise ValueError('Invalid numeric index')
    return int(v)
def cell_col(ref):
    m=re.fullmatch(r'([A-Z]{1,3})([1-9][0-9]*)',ref)
    if not m: raise ValueError('Unsupported cell reference')
    c=0
    for letter in m[1]:c=c*26+ord(letter)-64
    row=int(m[2]);
    if c>16384 or row>1048576:raise ValueError('Cell outside Excel limits')
    return row,c
def col_num(s):return cell_col(s.upper()+'1')[1]

class Xlsx:
    def __init__(self,p):
        if not p.is_file() or p.is_symlink() or p.suffix.lower()!='.xlsx' or p.stat().st_size>32*1024*1024:raise ValueError('Choose a regular .xlsx file no larger than 32 MiB')
        self.z=zipfile.ZipFile(p);self.entries={};self._xml={};self._relations={};total=0
        try:
            for i in self.z.infolist():
                name=i.filename.removeprefix('/')
                if i.is_dir():continue
                if not name or name.startswith('/') or '\\' in name or any(seg in ('','.','..') for seg in name.split('/')) or name in self.entries or i.flag_bits&1:raise ValueError('Unsafe or duplicate workbook member')
                total+=i.file_size
                if len(self.entries)>=10000 or total>128*1024*1024 or i.file_size>32*1024*1024:raise ValueError('Workbook archive exceeds extraction limits')
                self.entries[name]=i
            if any('vbaproject' in name.lower() or name.lower().startswith('xl/embeddings/') for name in self.entries):raise ValueError('Macros and embedded objects are unsupported')
        except Exception:self.z.close();raise
    def __enter__(self):return self
    def __exit__(self,*args):self.z.close()
    def read(self,p):
        if p not in self.entries:raise ValueError('Missing workbook part: '+p)
        return self.z.read(self.entries[p])
    def xml(self,p):
        if p in self._xml:return self._xml[p]
        b=self.read(p)
        if b'<!DOCTYPE' in b.upper() or b'<!ENTITY' in b.upper() or b'\x00' in b:raise ValueError('Unsupported XML encoding or declaration')
        try:self._xml[p]=ET.fromstring(b)
        except ET.ParseError as e:raise ValueError('Malformed workbook XML') from e
        return self._xml[p]
    def rels(self,source):
        if source in self._relations:return self._relations[source]
        relname=posixpath.join(posixpath.dirname(source),'_rels',posixpath.basename(source)+'.rels')
        if relname not in self.entries:return {}
        result={}
        for r in self.xml(relname):
            if lname(r.tag)!='Relationship':continue
            key=r.get('Id'); target=r.get('Target'); mode=r.get('TargetMode','Internal'); typ=r.get('Type','').rsplit('/',1)[-1]
            if not key or not target or key in result:raise ValueError('Invalid workbook relationship')
            if mode!='Internal':result[key]=(typ,None);continue
            if '\\' in target or ':' in target or '%' in target or '?' in target or '#' in target:raise ValueError('Unsupported relationship target')
            path=posixpath.normpath(target.lstrip('/') if target.startswith('/') else posixpath.join(posixpath.dirname(source),target))
            if path.startswith('../') or path in ('.','..') or path not in self.entries:raise ValueError('Invalid relationship target')
            result[key]=(typ,path)
        self._relations[source]=result
        return result
    def target(self,rels,key,typ):
        item=rels.get(key)
        if not item or item[0]!=typ or not item[1]:raise ValueError('Missing or external '+typ+' relationship')
        return item[1]
    def sheet(self,name):
        workbook='xl/workbook.xml'; w=self.xml(workbook); rels=self.rels(workbook)
        matches=[x for x in w.findall('.//'+q(S,'sheet')) if x.get('name')==name]
        if len(matches)!=1 or matches[0].get('state','visible')!='visible':raise ValueError('Choose one visible worksheet by exact name')
        return self.target(rels,matches[0].get(q(R,'id')),'worksheet')
    def rich_image(self,vm):
        meta=self.xml('xl/metadata.xml'); mt=child(meta,'metadataTypes'); values=child(meta,'valueMetadata')
        if mt is None or values is None:raise ValueError('Unsupported rich cell metadata')
        idx=number(vm)-1
        if idx<0:raise ValueError('Invalid rich cell index')
        record=children(values,'bk')[idx]; rc=children(record,'rc')
        if len(rc)!=1:raise ValueError('Ambiguous rich value metadata')
        type_index=number(rc[0].get('t'))-1
        if type_index<0 or children(mt,'metadataType')[type_index].get('name')!='XLRICHVALUE':raise ValueError('Unsupported rich cell type')
        fm=[x for x in children(meta,'futureMetadata') if x.get('name')=='XLRICHVALUE']
        if len(fm)!=1:raise ValueError('Unrecognized rich metadata')
        bk=children(fm[0],'bk')[number(rc[0].get('v'))]; rvb=[x for x in bk.iter() if lname(x.tag)=='rvb']
        if len(rvb)!=1:raise ValueError('Ambiguous rich value block')
        value=children(self.xml('xl/richData/rdrichvalue.xml'),'rv')[number(rvb[0].get('i'))]
        struct=children(self.xml('xl/richData/rdrichvaluestructure.xml'),'s')[number(value.get('s'))]
        if struct.get('t')!='_localImage':raise ValueError('Only local embedded rich images are supported')
        keys=[k.get('n') for k in children(struct,'k')]; vals=children(value,'v')
        if len(keys)!=len(vals) or keys.count('_rvRel:LocalImageIdentifier')!=1:raise ValueError('Unsupported local image structure')
        rel_index=number(vals[keys.index('_rvRel:LocalImageIdentifier')].text)
        rp='xl/richData/richValueRel.xml'; rel_entry=children(self.xml(rp),'rel')[rel_index]
        return self.target(self.rels(rp),rel_entry.get(q(R,'id')),'image')
    def floating(self,sp,ws,start):
        rels=self.rels(sp); out={}
        if len(ws.findall('.//'+q(S,'drawing')))!=len(ws.findall(q(S,'drawing'))) or ws.findall('.//'+q(S,'legacyDrawing')):raise ValueError('Unsupported alternate or legacy worksheet drawings')
        sf=ws.find(q(S,'sheetFormatPr')); default_height=float(sf.get('defaultRowHeight','15')) if sf is not None else 15.0
        heights={number(row.get('r')):float(row.get('ht',str(default_height))) if row.get('hidden','0') not in ('1','true') else 0 for row in ws.findall('.//'+q(S,'sheetData')+'/'+q(S,'row'))}
        for drawing in ws.findall(q(S,'drawing')):
            dp=self.target(rels,drawing.get(q(R,'id')),'drawing'); dr=self.xml(dp); drels=self.rels(dp)
            for anchor in dr:
                pics=anchor.findall(q(XDR,'pic')); allpics=anchor.findall('.//'+q(XDR,'pic')); allblips=anchor.findall('.//'+q(A,'blip'))
                if not allpics and not allblips:continue
                if len(pics)!=1 or len(allpics)!=1 or len(allblips)!=1 or lname(anchor.tag) not in ('oneCellAnchor','twoCellAnchor'):raise ValueError('Unsupported grouped, alternate or ambiguous picture anchor')
                origin=anchor.find(q(XDR,'from'))
                if origin is None:raise ValueError('Missing picture origin')
                row=number(origin.findtext(q(XDR,'row')))+1; col=number(origin.findtext(q(XDR,'col')))+1; off=number(origin.findtext(q(XDR,'rowOff')))
                if lname(anchor.tag)=='twoCellAnchor':
                    end=anchor.find(q(XDR,'to'))
                    if end is None:raise ValueError('Missing picture boundary')
                    endrow=number(end.findtext(q(XDR,'row')))+1; endoff=number(end.findtext(q(XDR,'rowOff')))
                    if row<start and endrow<start:continue
                    if row<start or endrow>row+1 or (endrow==row+1 and endoff>0) or endrow<row:raise ValueError(f'Row {row}: floating picture spans multiple rows')
                else:
                    ext=anchor.find(q(XDR,'ext')); h=heights.get(row,default_height)
                    if ext is None or not 0<h<=409.5 or off+number(ext.get('cy'))>round(h*12700):raise ValueError(f'Row {row}: floating picture exceeds its row')
                    if row<start:continue
                blip=allblips[0]
                if blip.get(q(R,'link')):raise ValueError('External floating image')
                image=self.target(drels,blip.get(q(R,'embed')),'image'); out.setdefault((row,col),[]).append(image)
        return out
    def string(self,item):
        if item is None:return ''
        direct=item.find(q(S,'t'))
        if direct is not None:return direct.text or ''
        return ''.join((r.findtext(q(S,'t')) or '') for r in item.findall(q(S,'r')))
    def text(self,cell,id_field=False):
        if cell is None:return ''
        if cell.find(q(S,'f')) is not None:raise ValueError('Formula cells are not evaluated; replace with values')
        if cell.get('vm') is not None:return ''
        typ=cell.get('t','n'); val=cell.findtext(q(S,'v')) or ''
        if typ=='inlineStr':return self.string(cell.find(q(S,'is')))
        if typ=='s':
            ss=self.xml('xl/sharedStrings.xml'); item=children(ss,'si')[number(val)]; return self.string(item)
        if typ=='str':return val
        if typ=='b':
            if id_field:raise ValueError('Card IDs must be stored as text, not booleans')
            return {'1':'TRUE','0':'FALSE'}[val]
        if typ=='n':
            if not val:return ''
            if id_field:raise ValueError('Card IDs must be stored as text to preserve leading zeros')
            if cell.get('s') is not None:
                styles=self.xml('xl/styles.xml'); xfs=child(styles,'cellXfs')
                if xfs is None or children(xfs,'xf')[number(cell.get('s'))].get('numFmtId','0')!='0':raise ValueError('Formatted numbers/dates must be converted to text to preserve the displayed value')
            return val
        if typ=='e':raise ValueError('Excel error cell cannot be converted')
        raise ValueError('Unsupported text value type')

@dataclass
class Card:
    ident:str; front:str; back:str; row:int

def safe_image(book,path):
    data=book.read(path)
    if len(data)>12*1024*1024:raise ValueError('Embedded picture exceeds 12 MiB')
    with Image.open(io.BytesIO(data)) as image:
        if image.format not in ('PNG','JPEG') or getattr(image,'n_frames',1)!=1 or image.width*image.height>16_000_000:raise ValueError('Only single-frame PNG/JPEG images up to 16 megapixels are supported')
        from PIL import ImageOps
        image=ImageOps.exif_transpose(image).convert('RGBA' if 'A' in image.getbands() or 'transparency' in image.info else 'RGB')
        image.thumbnail((1600,1600),Image.Resampling.LANCZOS); buf=io.BytesIO(); image.save(buf,'PNG'); raw=buf.getvalue()
    name='sheetdeck-'+hashlib.sha256(raw).hexdigest()+'.png';return name,raw

def parse(p,sheet,start,idcol,frontcol,backcol,picturecol,picture_side,require_image=False):
    if not 1<=start<=1048576 or len({idcol,frontcol,backcol,picturecol})!=4:raise ValueError('Choose four distinct columns and a positive first row')
    if picture_side not in ('front','back'):raise ValueError('Invalid image side')
    cards=[]; media={}; ids=set(); image_cache={}; media_size=0
    with Xlsx(p) as book:
        if any('cellimages.xml' in n.lower() for n in book.entries):raise ValueError('This workbook uses an unsupported cell-image format')
        sp=book.sheet(sheet); ws=book.xml(sp); cells={}; pictures=book.floating(sp,ws,start)
        selected_columns={idcol,frontcol,backcol,picturecol}
        for col in ws.findall(q(S,'cols')+'/'+q(S,'col')):
            if col.get('hidden','0') in ('1','true') and any(number(col.get('min'))<=c<=number(col.get('max')) for c in selected_columns):raise ValueError('Mapped column is hidden; unhide it or choose a visible column')
        hidden_rows={number(row.get('r')) for row in ws.findall('.//'+q(S,'sheetData')+'/'+q(S,'row')) if row.get('hidden','0') in ('1','true')}
        if ws.findall(q(S,'autoFilter')+'/'+q(S,'filterColumn')):raise ValueError('Clear active worksheet filters before converting')
        for cell in ws.findall('.//'+q(S,'sheetData')+'/'+q(S,'row')+'/'+q(S,'c')):
            rc=cell_col(cell.get('r',''))
            if rc in cells:raise ValueError('Duplicate cell reference')
            cells[rc]=cell
            if rc[0]>=start and cell.get('vm') is not None:pictures.setdefault(rc,[]).append(book.rich_image(cell.get('vm')))
        relevant={r for (r,c) in cells.keys() if r>=start and c in (idcol,frontcol,backcol,picturecol)}|{r for r,c in pictures}
        if len(relevant)>2000:raise ValueError('Use at most 2,000 card rows per export')
        for row in sorted(relevant):
            try:
                if row in hidden_rows:raise ValueError('Relevant data row is hidden; unhide it or remove it from a copy')
                if any(r==row and c!=picturecol for r,c in pictures):raise ValueError('Picture is outside the mapped picture column')
                paths=pictures.get((row,picturecol),[])
                if len(paths)>1:raise ValueError('Multiple pictures in mapped cell; separate them into rows')
                ident=book.text(cells.get((row,idcol)),id_field=True);front,back=[book.text(cells.get((row,c))) for c in (frontcol,backcol)]
                ptext=book.text(cells.get((row,picturecol)))
                if ptext:raise ValueError('Picture column contains text or an unsupported image expression')
                if not any((ident,front,back,paths)):continue
                if require_image and not paths:raise ValueError('Required picture missing')
                ident=ident.strip()
                if not ident or ident in ids:raise ValueError('Card ID missing or repeated')
                if len(ident)>200 or any(ord(c)<32 for c in ident) or any(len(s)>20000 for s in (front,back)):raise ValueError('Card content exceeds size limit')
                ids.add(ident); front,back=[html.escape(v).replace('\n','<br>') for v in (front,back)]
                if paths:
                    if paths[0] not in image_cache:image_cache[paths[0]]=safe_image(book,paths[0])
                    name,raw=image_cache[paths[0]]
                    if name not in media:media[name]=raw; media_size+=len(raw)
                    if media_size>64*1024*1024:raise ValueError('Converted media exceeds 64 MiB')
                    tag=f'<br><img src="{name}">' if (front if picture_side=='front' else back) else f'<img src="{name}">'
                    if picture_side=='front':front+=tag
                    else:back+=tag
                if not front.strip() or not back.strip():raise ValueError('Both card sides must have text or a mapped image')
                cards.append(Card(ident,front,back,row))
            except (IndexError,KeyError,ValueError,OSError) as e:raise ValueError(f'Row {row}: {e}') from e
    if not cards:raise ValueError('No cards found')
    return cards,media

def package(cards,media,namespace,deckname,output):
    import genanki
    if not namespace.strip() or len(namespace)>100 or not deckname.strip() or len(deckname)>100:
        raise ValueError('Use a nonempty namespace and deck name (up to 100 characters)')
    if not output.parent.is_dir() or output.exists() or output.suffix.lower()!='.apkg':raise ValueError('Choose a new .apkg file in an existing directory')
    def stable_id(kind):return (1<<48)+int(hashlib.sha256((kind+'\x00'+namespace).encode()).hexdigest()[:12],16)
    digest=hashlib.sha256(namespace.encode()).hexdigest()[:14]
    model=genanki.Model(stable_id('model'), 'SheetDeck Images '+digest,
        fields=[{'name':f} for f in ('Source ID','Front','Back')],
        templates=[{'name':'Study','qfmt':'{{Front}}','afmt':'{{FrontSide}}<hr id=answer>{{Back}}'}],
        css='.card {font-family: sans-serif; font-size: 22px; text-align: center; line-height: 1.5;} img {max-width: 100%; max-height: 65vh;}',sort_field_index=1)
    deck=genanki.Deck(stable_id('deck'),deckname)
    for card in cards:
        guid=hashlib.sha256((namespace+'\x00'+card.ident).encode()).hexdigest()[:20]
        deck.add_note(genanki.Note(model=model,fields=[html.escape(card.ident),card.front,card.back],guid=guid))
    with tempfile.TemporaryDirectory(prefix='sheetdeck-') as temp, tempfile.TemporaryDirectory(prefix='.sheetdeck-',dir=output.parent) as stage:
        media_files=[]
        for name,raw in sorted(media.items()):
            path=Path(temp)/name; path.write_bytes(raw);media_files.append(str(path))
        staged=Path(stage)/'deck.apkg'; packaged=genanki.Package(deck,media_files=media_files)
        # genanki 0.13.1 leaves an intermediate DB in its default temp directory.
        # CLI runs single-threaded; confine that database to our disposable directory.
        old_tempdir=tempfile.tempdir; tempfile.tempdir=temp
        try:packaged.write_to_file(str(staged))
        finally:tempfile.tempdir=old_tempdir
        if not staged.is_file():raise ValueError('Package export failed')
        os.link(staged,output)

def main(argv=None):
    parser=argparse.ArgumentParser(description=__doc__);parser.add_argument('workbook',type=Path);parser.add_argument('--sheet',required=True);parser.add_argument('--start-row',type=int,default=2);parser.add_argument('--id-col',default='A');parser.add_argument('--front-col',default='B');parser.add_argument('--back-col',default='C');parser.add_argument('--picture-col',default='D');parser.add_argument('--picture-side',choices=['front','back'],default='front');parser.add_argument('--namespace',required=True);parser.add_argument('--deck-name',required=True);parser.add_argument('--output',type=Path,required=True);parser.add_argument('--check-only',action='store_true');parser.add_argument('--require-image',action='store_true');args=parser.parse_args(argv)
    try:
        if '\x00' in args.namespace or '\x00' in args.deck_name:raise ValueError('Invalid namespace or name')
        cards,media=parse(args.workbook,args.sheet,args.start_row,*map(col_num,(args.id_col,args.front_col,args.back_col,args.picture_col)),args.picture_side,args.require_image)
        if not args.check_only:package(cards,media,args.namespace,args.deck_name,args.output)
        print(json.dumps({'status':'preview' if args.check_only else 'exported','cards':len(cards),'unique_media':len(media),'image_cards':sum('<img src=' in c.front or '<img src=' in c.back for c in cards)}));return 0
    except (ValueError,IndexError,KeyError,OSError,zipfile.BadZipFile,RuntimeError) as e:
        print('Unable to convert: '+str(e),file=__import__('sys').stderr);return 2
if __name__=='__main__':raise SystemExit(main())
