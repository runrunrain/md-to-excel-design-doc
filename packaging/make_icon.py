"""Build the portable app's document-to-grid pictogram at Windows icon sizes."""
from pathlib import Path
from PIL import Image, ImageDraw
base=Path(__file__).resolve().parents[1]
im=Image.new("RGBA",(256,256),(0,0,0,0))
d=ImageDraw.Draw(im);ink="#234c3c";paper="#f6f4ee"
d.rounded_rectangle((12,8,178,207),radius=12,fill=paper,outline=ink,width=12)
for y in (45,70,95):d.line((36,y,142,y),fill=ink,width=10)
d.rounded_rectangle((76,109,245,241),radius=8,fill=ink)
d.rectangle((87,120,233,229),fill=paper)
d.rectangle((87,120,132,150),fill="#af572c")
for y in (157,193):d.line((82,y,235,y),fill=ink,width=7)
for x in (137,186):d.line((x,113,x,232),fill=ink,width=7)
im.save(base/"assets"/"folio.ico",sizes=[(n,n) for n in (16,24,32,48,64,128,256)])
