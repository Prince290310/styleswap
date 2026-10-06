# Measure text width (inches) in Carlito (metric-compatible with Calibri).
import sys, json
from PIL import ImageFont
R = '/usr/share/fonts/truetype/crosextra/Carlito-Regular.ttf'
B = '/usr/share/fonts/truetype/crosextra/Carlito-Bold.ttf'
D = '/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf'
def width(text, pt, bold=False):
    f = ImageFont.truetype(B if bold else R, 400)
    fb = ImageFont.truetype(D, 400)
    w = 0
    for ch in text:
        g = f if f.getmask(ch).getbbox() is not None or ch == ' ' else fb
        w += g.getlength(ch)
    return w / 400 * pt / 72
for line in sys.stdin:
    line = line.rstrip('\n')
    if not line: continue
    pt, bold, text = line.split('|', 2)
    print('%.2f in  %s pt %s  %s' % (width(text, float(pt), bold == 'b'), pt, 'B' if bold == 'b' else ' ', text))
