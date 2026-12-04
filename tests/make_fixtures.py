from pathlib import Path
from reportlab.pdfgen import canvas
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.cidfonts import UnicodeCIDFont
from reportlab.lib.pdfencrypt import StandardEncryption
import shutil

out = Path(__file__).parent / 'fixtures'
out.mkdir(parents=True, exist_ok=True)
pdfmetrics.registerFont(UnicodeCIDFont('HeiseiKakuGo-W5'))

def write_normal(path, encryption=None):
    c = canvas.Canvas(str(path), pagesize=(595,842), encrypt=encryption, invariant=1)
    c.setTitle('Power Query Reader verification fixture')
    c.setFont('HeiseiKakuGo-W5',14)
    c.drawString(40,790,'PDF Reader PQ 1.00 検証用サンプル')
    c.setFont('Helvetica',12)
    c.drawString(40,755,'Item Code 00123')
    c.drawString(40,730,'Literal =1+1 / +001 / -0002 / @sample')
    c.setFont('HeiseiKakuGo-W5',11)
    data=[['商品','数量','価格'],['りんご','2','120'],['みかん','03','90']]
    for r,row in enumerate(data):
        y=675-r*28
        for j,text in enumerate(row):
            x=40+j*150
            c.rect(x,y-7,150,28)
            c.drawString(x+6,y+3,text)
    c.showPage()
    c.setFont('HeiseiKakuGo-W5',14)
    c.drawString(40,790,'2ページ目 / 文字の保持確認')
    c.setFont('Helvetica',12)
    c.drawString(40,750,'Second page marker: PQ-END-002')
    c.drawString(40,720,'Leading zero: 000007')
    c.save()

write_normal(out/'normal.pdf')
shutil.copyfile(out/'normal.pdf',out/'日本語#(literal).pdf')
write_normal(out/'encrypted.pdf',StandardEncryption('fixture-only',ownerPassword='fixture-owner'))
c=canvas.Canvas(str(out/'blank.pdf'),pagesize=(595,842),invariant=1)
c.showPage();c.save()
(out/'corrupt.pdf').write_bytes(b'%PDF-1.7\nThis is a deliberately invalid test fixture.\n')
(out/'wrong.txt').write_text('Not a PDF',encoding='utf-8')
print('fixtures:', ', '.join(p.name for p in out.iterdir()))
