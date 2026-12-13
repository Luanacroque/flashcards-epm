# Uso: python3 img1313.py <pasta Midias>
import sys, os
from PIL import Image, ImageDraw, ImageFont
M=sys.argv[1]
B='/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf'
if not os.path.exists(B): B='/System/Library/Fonts/Supplemental/Arial Bold.ttf'
def F(s): return ImageFont.truetype(B,s)
def q(d,b,s=18,fill=(225,225,225)):
    d.rectangle(b,fill=fill,outline=(140,140,140)); d.text(((b[0]+b[2])/2,(b[1]+b[3])/2),'?',font=F(s),fill=(80,80,80),anchor='mm')
# 0505: letras D e E nas linhas sem letra
im=Image.open(M+'/0412_1283.png').convert('RGB'); d=ImageDraw.Draw(im)
d.text((640,480),'D',font=F(30),fill='black')
d.text((620,655),'E',font=F(30),fill='black')
im.save(M+'/P_0505_letras.jpg',quality=92)
# 0554: só as TCs
Image.open(M+'/0517_0756.png').convert('RGB').crop((0,296,1152,648)).save(M+'/P_0554_TC.jpg',quality=92)
# 0729: sem números e em outra ordem, letras A-E
src=Image.open(M+'/P_0729_gustilo_frente.jpg').convert('RGB')
cuts=[0,204,368,548,728,920]; pan=[src.crop((cuts[i],0,cuts[i+1],495)) for i in range(5)]
order=[3,0,4,1,2]  # A=IIIB, B=I, C=IIIC, D=II, E=IIIA
W=sum(pan[i].width for i in order); out=Image.new('RGB',(W,555),'white'); x=0; d=ImageDraw.Draw(out)
for k,i in enumerate(order):
    out.paste(pan[i],(x,0)); cx=x+pan[i].width//2
    d.ellipse((cx-24,502,cx+24,550),fill=(20,80,160)); d.text((cx,526),'ABCDE'[k],font=F(28),fill='white',anchor='mm'); x+=pan[i].width
out.save(M+'/P_0729_gustilo_embaralhado.jpg',quality=92)
# 0017: esconde título e níveis de prevenção
im=Image.open(M+'/0058_0927.jpg').convert('RGB'); d=ImageDraw.Draw(im)
for b in [(62,234,205,253),(288,234,432,253),(452,234,580,253)]: q(d,b,14)
d.rectangle((500,338,700,365),fill='white')
im.save(M+'/P_0017_oculto.jpg',quality=92)
# 0001: esconde porcentagens
im=Image.open(M+'/0649_0208.png').convert('RGB'); d=ImageDraw.Draw(im)
for b in [(78,36,142,54),(350,36,418,54),(622,36,686,54),(352,95,412,113),(352,153,412,171),(352,263,412,281)]: q(d,b,14)
im.save(M+'/P_0001_oculto.jpg',quality=92)
print('ok')
