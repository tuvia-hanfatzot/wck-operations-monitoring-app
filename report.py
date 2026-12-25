from datetime import datetime,date,timedelta
from io import BytesIO
from pathlib import Path
from math import ceil,log10,floor,isfinite
from openpyxl import load_workbook
from reportlab.pdfgen.canvas import Canvas
from reportlab.pdfbase import pdfmetrics as fm
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.lib.colors import HexColor
from reportlab.lib.utils import ImageReader
from bidi.algorithm import get_display
import pymupdf as fitz

ROOT=Path(__file__).parent

def day(v):
    if isinstance(v,datetime):return v.date()
    if isinstance(v,date):return v
    for fmt in ['%A, %B %d, %Y','%d/%m/%Y','%Y-%m-%d','%d.%m.%Y']:
        try:return datetime.strptime(str(v).strip(),fmt).date()
        except ValueError:pass
    raise ValueError(f'Unrecognised date {v!r}')

def number(c):
    v=c.value
    if isinstance(v,str) and v.replace(',','').isdigit():v=int(v.replace(',',''))
    if type(v) not in (int,float) or not isfinite(v) or v<0 or int(v)!=v:
        raise ValueError(f'{c.parent.title} {c.coordinate}: expected a non-negative whole number. Recalculate and save formulas in Excel.')
    return int(v)

def read(data):
    wb=load_workbook(BytesIO(data),data_only=True)
    sheets={s.title.strip().lower():s for s in wb}
    h,b,w=[sheets[n] for n in ['hot meals','bread loafs','water']]
    dates=[day(h.cell(i,1).value) for i in range(6,13)]
    if dates!=[dates[0]+timedelta(days=i) for i in range(7)]:raise ValueError('Expected seven consecutive days in Hot Meals.')
    if dates!=[day(b.cell(i,1).value) for i in range(6,13)] or dates!=[day(w.cell(2,i).value) for i in range(1,8)]:
        raise ValueError('Dates differ between sheets. Check the three weekly ranges.')
    def columns(s,names):
        keys={' '.join(str(c.value).lower().split()):c.column for c in s[5]}
        return [[number(s.cell(i,keys[n])) for n in names] for i in range(6,13)]
    meals=columns(h,['community kitchen','zaytoun','salam','damian'])
    bread=columns(b,['jordanian truck '+str(i) for i in range(1,4)])
    water=[number(w.cell(3,i)) for i in range(1,8)]
    return dict(start=dates[0].isoformat(),hot=list(map(sum,zip(*meals))),bread=list(map(sum,zip(*bread))),daily=[list(map(sum,meals)),list(map(sum,bread)),water])

def totals(r):return [sum(v) for v in r['daily']]
import json,re
fm.registerFont(TTFont('Suez',str(ROOT/'fonts/SuezOne-Regular.ttf')))
curves=json.loads((ROOT/'curve.json').read_text())

def labels(r,w,s):
    m=re.fullmatch(r'(?:שבוע\s*)?([0-9]{1,2})',w.strip())
    if not m or not 1<=int(m[1])<=53:raise ValueError('Use שבוע 46 or a number from 1 to 53.')
    s=re.sub(r'\s+','',s).replace('–','-')
    v=re.fullmatch(r'(\d{1,2})(?:/(\d{1,2}))?-(\d{1,2})/(\d{1,2})',s)
    if not v:raise ValueError('Use 08-14/11 or 29/11-05/12.')
    year=day(r['start']).year
    last=int(v[4]);first=int(v[2] or last)
    a=date(year,first,int(v[1]));b=date(year+int(last<first),last,int(v[3]))
    if (b-a).days!=6:raise ValueError('Enter exactly seven consecutive dates, including both endpoints.')
    return int(m[1]),s,a

def render(r,history,w,s,notes='',baseline=True):
    week,dates,a=labels(r,w,s)
    out=BytesIO();H=841.92;c=Canvas(out,pagesize=(595.5,H))
    colors=['#be2122','#ffbd59','#3e669d']
    def text(x,y,t,size,color='#000000',limit=540,align='center'):
        t=get_display(str(t));size=min(size,limit/max(.01,fm.stringWidth(t,'Suez',1)))
        c.setFillColor(HexColor(color));c.setFont('Suez',size)
        {'center':c.drawCentredString,'right':c.drawRightString}[align](x,H-y,t)
    text(66,36.24,dates,10,'#ffffff',82)
    text(492,36.24,f'שבוע {week}',10,'#ffffff',59)
    def table(title,values,y):
        text(297.75,y,title+' | סה”כ שבועי: '+f'{sum(values):,}',18,'#ffffff',526)
        for i,n in enumerate(values):text(27.75+540*(i+.5)/len(values),y+68.25,f'{n:,}',12)
    table('פילוח שבועי של מנות חמות על פי מטבחים',r['hot'],612.75)
    c.showPage()
    table('פילוח שבועי של פיתות על פי מאפיות',r['bread'],54.75)
    def line(x,y,X,Y,col='#cccccc',width=.8):
        c.setStrokeColor(HexColor(col));c.setLineWidth(width);c.line(x,H-y,X,H-Y)
    tick=max(50000,ceil(max(map(max,r['daily']))/300000)*50000)
    for i in range(7):
        x=63+83*i
        line(x,385,x,617)
        text(x,634,str(i*tick//1000)+'K' if i else '0',13)
    for j in range(7):
        top=385+34*j
        text(53,top+19,(a+timedelta(days=j)).strftime('%d/%m'),13,align='right')
        for k,series in enumerate(r['daily']):
            val=series[j];width=83*val/tick;y=top+10*k
            c.setFillColor(HexColor(colors[k]));c.roundRect(63,H-y-9,width,9,min(1,width/2),fill=1,stroke=0)
            inside=width>35
            text(61+width if inside else 81+width,y+6.8,f'{val:,}',6.4,'#ffffff' if inside and k!=1 else '#000000',35,'right' if inside else 'center')
    c.showPage()
    yr=(a+timedelta(days=3)).year
    data={}
    if baseline and yr==2026:
        data={i:list(vals) for i,vals in enumerate(zip(*curves),11) if i<week}
    for item in history:
        delta=(day(r['start'])-day(item['start'])).days
        idx=week-delta//7
        if delta>=0 and delta%7==0 and idx>0:data[idx]=[n/1e6 for n in totals(item)]
    data[week]=[n/1e6 for n in totals(r)]
    first=max(min(data),week-35);count=week-first+1
    scale=max(1,ceil(max(max(v) for v in data.values())/6))
    for i in range(7):
        y=307.55-38.75*i
        line(52,y,578,y,'#888888' if not i else '#cccccc')
        text(42,y+4,str(i*scale)+'M' if i else '0',13,align='right')
    step=526/count
    for i in range(count):
        x=52+(i+.5)*step
        if count<=18 or i%2==0:
            c.saveState();c.translate(x,H-319);c.rotate(48)
            text(0,H,f'שבוע {first+i}',12,align='right');c.restoreState()
    for k,color in enumerate(colors):
        prev=None
        for idx in range(first,week+1):
            if idx not in data:prev=None;continue
            x=52+(idx-first+.5)*step;y=307.55-38.75*data[idx][k]/scale
            if prev:
                u,v=prev;c.setStrokeColor(HexColor(color));c.setLineWidth(3.2)
                c.bezier(u,H-v,u+step*.36,H-v,x-step*.36,H-y,x,H-y)
            c.setFillColor(HexColor(color));c.circle(x,H-y,3.55,fill=1,stroke=0)
            prev=x,y
    lines=[]
    for para in notes.strip().splitlines():
        row=''
        for word in para.split():
            if row and fm.stringWidth(row+' '+word,'Suez',15)>454:lines.append(row);row=''
            row=(row+' '+word).strip()
        lines.append(row)
    if len(lines)>3:raise ValueError('Please shorten the insights to three lines.')
    for i,t in enumerate(lines):text(501,475+(i-(len(lines)-1)/2)*16,t,18 if len(lines)==1 else 14,'#1254dc',457,'right')
    c.save()
    with fitz.open(ROOT/'layout.pdf') as doc,fitz.open(stream=out.getvalue(),filetype='pdf') as fields:
        for p in doc:p.show_pdf_page(p.rect,fields,p.number)
        return doc.tobytes(garbage=4,deflate=True)
