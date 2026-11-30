"""Regenerate original line icons. Development utility; Pillow is not an add-in dependency."""
from pathlib import Path
from PIL import Image, ImageDraw
ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT/'native/customUI/images'
OUT.mkdir(exist_ok=True)
INK = '#305b85'
for name in ['card','build','check','save','template','modules','field','number','refresh','folder','sync','settings','key','help','info']:
    image = Image.new('RGBA', (128,128)); d = ImageDraw.Draw(image)
    def line(points, color=INK, width=8): d.line([(int(x*4),int(y*4)) for x,y in points], fill=color, width=width, joint='curve')
    def box(rect): d.rounded_rectangle(tuple(int(x*4) for x in rect),radius=7,outline=INK,width=7)
    if name in ['card','template','build']:
        line([(7,3),(21,3),(26,8),(26,29),(7,29),(7,3)])
        line([(20,3),(20,9),(26,9)])
        for y in [13,18,23]:line([(11,y),(21,y)],width=6)
        if name=='build':line([(20,23),(25,28),(31,19)],color='#27916b',width=10)
        if name=='template':line([(10,7),(15,7)],width=6)
    elif name=='check':line([(5,16),(13,25),(28,7)],color='#27916b',width=13)
    elif name=='save':
        box((4,3,28,29));box((9,3,23,12));box((9,19,23,29))
    elif name=='folder':line([(3,27),(3,8),(13,8),(16,11),(29,11),(26,27),(3,27)])
    elif name=='modules':
        for rect in [(3,3,14,14),(18,3,29,14),(3,18,14,29),(18,18,29,29)]:box(rect)
    elif name=='field':
        line([(10,4),(6,4),(6,13),(3,16),(6,19),(6,28),(10,28)])
        line([(22,4),(26,4),(26,13),(29,16),(26,19),(26,28),(22,28)])
        line([(13,16),(19,16)],width=7)
    elif name=='number':
        for y in [7,16,25]:box((3,y-2,7,y+2));line([(12,y),(29,y)])
    elif name in ['refresh','sync']:
        d.arc((16,16,112,112),35,320,fill=INK,width=9)
        line([(21,2),(26,7),(20,11)])
        if name=='sync':line([(11,30),(6,25),(12,21)],color='#27916b')
    elif name=='settings':
        d.ellipse((28,28,100,100),outline=INK,width=9);d.ellipse((50,50,78,78),outline=INK,width=7)
        for a,b in [((16,1),(16,6)),((16,26),(16,31)),((1,16),(6,16)),((26,16),(31,16)),((4,4),(8,8)),((24,24),(28,28)),((4,28),(8,24)),((24,8),(28,4))]:line([a,b],width=10)
    elif name=='key':
        d.ellipse((12,12,68,68),outline=INK,width=9);line([(15,15),(28,28),(31,25)]);line([(23,23),(27,19)])
    else:
        d.ellipse((8,8,120,120),outline=INK,width=8)
        if name=='info':
            d.ellipse((59,26,69,36),fill=INK);line([(16,13),(16,25)],width=10)
        else:
            d.arc((44,28,88,72),180,450,fill=INK,width=8);line([(16,16),(16,20)],width=8);d.ellipse((59,94,69,104),fill=INK)
    image.resize((32,32), Image.Resampling.LANCZOS).save(OUT/(name+'.png'))
