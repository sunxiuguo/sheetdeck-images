"""Generate an entirely synthetic study workbook; no third-party or learner data."""
from io import BytesIO
from pathlib import Path
from PIL import Image, ImageDraw
import xlsxwriter

def icon(color,kind):
    im=Image.new('RGB',(128,84),'white');d=ImageDraw.Draw(im)
    if kind=='circle':d.ellipse((29,7,99,77),fill=color)
    elif kind=='square':d.rectangle((32,10,96,74),fill=color)
    else:d.polygon([(64,8),(102,76),(26,76)],fill=color)
    b=BytesIO();im.save(b,'PNG');b.seek(0);return b

def main():
    import argparse
    p=argparse.ArgumentParser(description=__doc__);p.add_argument('output',type=Path);a=p.parse_args()
    if a.output.exists():raise SystemExit('Choose a new workbook path')
    with xlsxwriter.Workbook(str(a.output)) as w:
        sh=w.add_worksheet('Cards');sh.write_row(0,0,['ID','Front','Back','Picture']);sh.set_column('A:A',12);sh.set_column('B:C',32);sh.set_column('D:D',23)
        spec=[('001','Which shape is shown?','Blue circle','#2563eb','circle'),('002','Which shape is shown?','Red square','#e11d48','square'),('003','What color?','Green','#16a34a','triangle'),('004','What shape?','Circle','#2563eb','circle')]
        for i,(ident,front,back,color,kind) in enumerate(spec,1):
            sh.write_row(i,0,[ident,front,back]);sh.set_row(i,72)
            method=sh.insert_image if i%2 else sh.embed_image
            options={'image_data':icon(color,kind)}
            if i%2:options['object_position']=1
            method(i,3,'synthetic.png',options)
if __name__=='__main__':main()
