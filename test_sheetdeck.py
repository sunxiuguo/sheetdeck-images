"""Generated XLSX fixtures and actual Anki 26.11 import acceptance; no user data."""
import hashlib, io, json, os, re, subprocess, sys, tempfile, time, unittest, zipfile
from pathlib import Path
from xml.etree import ElementTree as ET
import xlsxwriter
from PIL import Image
from sheetdeck import parse, S, XDR, q
from anki.collection import Collection, ImportAnkiPackageRequest
from anki import import_export_pb2 as ie

HERE=Path(__file__).resolve().parent
COLORS=[(230,20,30),(30,200,70),(30,60,220),(239,180,15),(151,30,171)]
def picture(index):
    b=io.BytesIO(); Image.new('RGB',(42,30),COLORS[index%5]).save(b,'PNG'); b.seek(0);return b

def fixture(path,n=300,updated=False,**flags):
    w=xlsxwriter.Workbook(str(path));s=w.add_worksheet('Cards');s.write_row(0,0,['ID','Front','Back','Picture']); rows=range(n-1,-1,-1) if updated else range(n)
    for i,k in enumerate(rows,1):
        ident=f'{k+1:04}'; color=k%5; front='识别色彩 <b>literal</b>\nChoose the color'; back=f'Answer {k+1}'
        if updated and k==0:color=2;back='Changed answer'
        if flags.get('duplicate') and i==2:ident='0001'
        if flags.get('numeric_id') and i==1:s.write_number(i,0,1,w.add_format({'num_format':'0000'}))
        else:s.write_string(i,0,ident)
        s.write_string(i,1,front)
        if flags.get('formula') and i==1:s.write_formula(i,2,'=1+1',None,2)
        elif flags.get('formatted_number') and i==1:s.write_number(i,2,1,w.add_format({'num_format':'0000'}))
        else:s.write_string(i,2,back)
        s.set_row(i,50 if not flags.get('span') else 10, None, {'hidden':True} if flags.get('hidden_row') and i==1 else None)
        if flags.get('hidden_col'):s.set_column(3,3,None,None,{'hidden':True})
        if flags.get('missing') and i==1:continue
        if k%2==0:s.insert_image(i,3,'same.png',{'image_data':picture(color),'object_position':1})
        else:s.embed_image(i,3,'same.png',{'image_data':picture(color)})
    other=w.add_worksheet('Other');other.write_row(0,0,['ID','Front','Back','Picture']);other.write_row(1,0,['foreign','do not import','do not import']);other.embed_image(1,3,'other.png',{'image_data':picture(4)})
    w.close()

def digest(p):return hashlib.sha256(p.read_bytes()).hexdigest()
def rewrite(src,dst,match,fn):
    with zipfile.ZipFile(src) as zin,zipfile.ZipFile(dst,'w',zipfile.ZIP_DEFLATED) as out:
        for item in zin.infolist():
            data=zin.read(item)
            if match(item.filename):data=fn(data)
            out.writestr(item.filename,data)

def execute(workbook,out,extra=()):
    return subprocess.run([sys.executable,str(HERE/'sheetdeck.py'),str(workbook),'--sheet','Cards','--namespace','fixture-collection-20261230','--deck-name','SheetDeck Acceptance','--output',str(out),'--require-image',*extra],capture_output=True,text=True,timeout=40)

class ParserTests(unittest.TestCase):
    def setUp(self):self.temp=tempfile.TemporaryDirectory();self.root=Path(self.temp.name)
    def tearDown(self):self.temp.cleanup()
    def negative(self,**flag):
        p=self.root/'source.xlsx';fixture(p,2,**flag);h=digest(p);out=self.root/'output.apkg';r=execute(p,out);self.assertEqual(r.returncode,2,r.stdout+r.stderr);self.assertFalse(out.exists());self.assertEqual(digest(p),h);return r.stderr
    def test_duplicate_id(self): self.assertIn('repeated',self.negative(duplicate=True))
    def test_formatted_numeric_id(self):self.assertIn('stored as text',self.negative(numeric_id=True))
    def test_formula_refused(self):self.assertIn('Formula cells',self.negative(formula=True))
    def test_formatted_value_refused(self):self.assertIn('Formatted numbers',self.negative(formatted_number=True))
    def test_missing_picture_refused(self):self.assertIn('Required picture',self.negative(missing=True))
    def test_hidden_row_refused(self):self.assertIn('hidden',self.negative(hidden_row=True))
    def test_hidden_column_refused(self):self.assertIn('hidden',self.negative(hidden_col=True))
    def test_multirow_picture_refused(self):self.assertIn('spans multiple rows',self.negative(span=True))
    def test_grouped_picture_refused(self):
        p=self.root/'original.xlsx';fixture(p,2);bad=self.root/'grouped.xlsx'
        def mutate(data):
            drawing=ET.fromstring(data);anchor=drawing.find(q(XDR,'twoCellAnchor'));pic=anchor.find(q(XDR,'pic'));anchor.remove(pic);group=ET.SubElement(anchor,q(XDR,'grpSp'));group.append(pic);return ET.tostring(drawing)
        rewrite(p,bad,lambda name:name=='xl/drawings/drawing1.xml',mutate);r=execute(bad,self.root/'output.apkg');self.assertEqual(r.returncode,2);self.assertIn('grouped',r.stderr);self.assertFalse((self.root/'output.apkg').exists())
    def test_alternate_content_refused(self):
        p=self.root/'original.xlsx';fixture(p,2);bad=self.root/'alt.xlsx'
        def mutate(data):
            ws=ET.fromstring(data);draw=ws.find(q(S,'drawing'));ws.remove(draw);ac=ET.SubElement(ws,'{http://schemas.openxmlformats.org/markup-compatibility/2006}AlternateContent');ch=ET.SubElement(ac,'{http://schemas.openxmlformats.org/markup-compatibility/2006}Choice');ch.append(draw);return ET.tostring(ws)
        rewrite(p,bad,lambda name:name=='xl/worksheets/sheet1.xml',mutate);r=execute(bad,self.root/'output.apkg');self.assertEqual(r.returncode,2);self.assertIn('alternate',r.stderr)
    def test_traversal_refused(self):
        p=self.root/'source.xlsx';fixture(p,2)
        with zipfile.ZipFile(p,'a') as z:z.writestr('../escape','blocked')
        r=execute(p,self.root/'out.apkg');self.assertEqual(r.returncode,2);self.assertIn('Unsafe',r.stderr)
    def test_external_drawing_refused(self):
        p=self.root/'original.xlsx';fixture(p,2);bad=self.root/'external.xlsx'
        def mutate(data):
            root=ET.fromstring(data);i=next(iter(root));i.set('TargetMode','External');i.set('Target','https://invalid.example/picture.png');return ET.tostring(root)
        rewrite(p,bad,lambda n:n=='xl/drawings/_rels/drawing1.xml.rels',mutate);r=execute(bad,self.root/'out.apkg');self.assertEqual(r.returncode,2);self.assertIn('external image',r.stderr)
    def test_check_only_no_artifact_and_no_overwrite(self):
        p=self.root/'source.xlsx';fixture(p,2);o=self.root/'existing.apkg';o.write_bytes(b'keep');r=execute(p,o,('--check-only',));self.assertEqual(r.returncode,0,r.stderr);self.assertEqual(o.read_bytes(),b'keep');r=execute(p,o);self.assertEqual(r.returncode,2);self.assertEqual(o.read_bytes(),b'keep')
    def test_side_back(self):
        p=self.root/'source.xlsx';fixture(p,2);cards,media=parse(p,'Cards',2,1,2,3,4,'back',True);self.assertEqual(len(media),2);self.assertTrue(all('<img' not in c.front and '<img' in c.back for c in cards))

class NativeAcceptance(unittest.TestCase):
    def test_300_real_workbook_native_import_and_update(self):
        with tempfile.TemporaryDirectory() as d:
            root=Path(d);source=root/'cards.xlsx';fixture(source);original_sha=digest(source);deck=root/'cards.apkg'
            begin=time.monotonic();r=execute(source,deck);export_s=time.monotonic()-begin;self.assertEqual(r.returncode,0,r.stderr);self.assertEqual(json.loads(r.stdout),{'status':'exported','cards':300,'unique_media':5,'image_cards':300});self.assertEqual(digest(source),original_sha)
            c=Collection(str(root/'consumer.anki2'))
            try:
                options=ie.ImportAnkiPackageOptions(with_scheduling=False,with_deck_configs=False,merge_notetypes=False,update_notes=0,update_notetypes=0)
                def accept(p):return c.import_anki_package(ImportAnkiPackageRequest(package_path=str(p),options=options))
                start=time.monotonic();a=accept(deck);import_s=time.monotonic()-start; self.assertEqual(len(a.log.new),300); self.assertEqual(c.note_count(),300);self.assertEqual(c.card_count(),300)
                def snapshot():return {n['Source ID']:(n.id,n.cards()[0].id,n.guid) for n in (c.get_note(i) for i in c.find_notes(''))}
                before=snapshot();media_path=Path(c.media.dir());self.assertEqual(len(list(media_path.glob('sheetdeck-*.png'))),5)
                for ident,(nid,cid,guid) in before.items():
                    n=c.get_note(nid);self.assertIn('&lt;b&gt;literal&lt;/b&gt;',n['Front']);self.assertIn('<br>',n['Front']);self.assertEqual(n['Back'],f'Answer {int(ident)}');filename=re.search(r'<img src="([^"]+)">',n['Front'])[1]; self.assertIn(filename,c.get_card(cid).question());img=Image.open(media_path/filename); self.assertEqual(img.getpixel((0,0)),COLORS[(int(ident)-1)%5])
                self.assertEqual(len(c.media.check().missing),0);self.assertEqual(len(c.media.check().unused),0)
                repeat=accept(deck);self.assertEqual(len(repeat.log.duplicate),300);self.assertEqual(before,snapshot());self.assertEqual(c.card_count(),300)
                # Actual native scheduling action, rather than manually editing a scheduling field.
                did=c.decks.id('SheetDeck Acceptance',create=False);c.decks.select(did);card=c.sched.getCard();self.assertIsNotNone(card);card.start_timer();c.sched.answerCard(card,3)
                reviewed=c.get_card(card.id);schedule=(reviewed.due,reviewed.ivl,reviewed.reps,reviewed.type,reviewed.queue);history=c.db.scalar('select count() from revlog where cid=?',card.id); self.assertEqual(history,1)
                time.sleep(1.1); edited=root/'updated.xlsx';fixture(edited,updated=True);edited_sha=digest(edited);second=root/'updated.apkg';r=execute(edited,second);self.assertEqual(r.returncode,0,r.stderr);self.assertEqual(digest(edited),edited_sha)
                changed=accept(second);self.assertEqual(len(changed.log.updated),300);self.assertEqual(before,snapshot());self.assertEqual(c.card_count(),300);n=c.get_note(before['0001'][0]);self.assertEqual(n['Back'],'Changed answer');imgname=re.search(r'<img src="([^"]+)">',n['Front'])[1];self.assertEqual(Image.open(media_path/imgname).getpixel((0,0)),COLORS[2]);after=c.get_card(card.id);self.assertEqual((after.due,after.ivl,after.reps,after.type,after.queue),schedule);self.assertEqual(c.db.scalar('select count() from revlog where cid=?',card.id),history);self.assertEqual(len(c.media.check().missing),0)
                print(f'NATIVE_ACCEPT cards=300 images=300 unique_media=5 duplicate=300 updated={len(changed.log.updated)} native_note_card_ids_preserved={len(before)} reviewed_history_preserved={history} export_s={export_s:.3f} import_s={import_s:.3f}')
            finally:c.close()
if __name__=='__main__':unittest.main(verbosity=2)
