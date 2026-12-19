# 주문서작성(R001)과 별도로 만든 Python 구현으로 같은 결과를 계산해 exe 결과와 셀 단위로 비교합니다. 사용: python check_r001.py 원본.xlsx 원본_변환결과.xlsx
import sys, openpyxl
PT=["WIRE","TERMINAL","HOUSING","COVER","TUBE","GUIDE","TAPE","TIE","LABEL","CORE","FOAM-PE","SENSOR","BAND","기타자재","SPONGE"]
COLS=["란","행","종류+규격","모델","소요량","단위","단가 화폐","단가","금액 화폐","금액","소요량 합계","금액 합계"]
src, out = sys.argv[1], sys.argv[2]
ws=openpyxl.load_workbook(src,data_only=True).worksheets[0]
def s(v): return '' if v is None else (str(v) if not isinstance(v,float) or not v.is_integer() else str(int(v)))
ea=None
for r in range(1,ws.max_row+1):
    for c in range(1,ws.max_column+1):
        if s(ws.cell(r,c).value)=='EA': ea=(r,c); break
    if ea: break
sr,sc=ea[0]-1,ea[1]-2
raw=[]; model=None
for r in range(sr,ws.max_row+1):
    v=[ws.cell(r,sc+i).value for i in range(7)]
    if s(v[0]).startswith('TOTAL'): break
    if s(v[6]).strip()=='' : model='/'+s(v[0]); continue
    raw.append(dict(zip(COLS,[None]*12))|{'종류+규격':s(v[0]),'모델':model,'소요량':float(v[1]),'단위':s(v[2]),'단가 화폐':s(v[3]),'단가':None if v[4] is None else float(v[4]),'금액 화폐':s(v[5]),'금액':float(v[6])})
models=list(dict.fromkeys(s(x['모델']) for x in raw))
pairs={}
for pt in PT:
    if pt=='TAPE': pairs['TAPE']=[]
    rows=[dict(x) for x in raw if (not any(x['종류+규격'].startswith(p) for p in PT) if pt=='기타자재' else x['종류+규격'].startswith(pt))]
    if not rows: continue
    if pt in('GUIDE','TIE'):
        k='TUBE' if pt=='GUIDE' else 'TAPE'; pairs.setdefault(k,[]); pairs[k]+=rows; pairs[k].sort(key=lambda x: models.index(s(x['모델']))); continue
    pairs[pt]=rows
res=[]; b=0; l=0
for k,rows in pairs.items():
    etc=k=='기타자재'
    if not etc: b+=1; l=0
    for row in rows:
        if etc:
            b+=1; l=1; row['란']='%02d'%b; row['행']='%02d'%l; res.append(row); res.append(dict.fromkeys(COLS)|{'소요량 합계':row['소요량'],'금액 합계':row['금액']})
        else:
            l+=1
            if l==100: b+=1; l=1
            row['란']='%02d'%b; row['행']='%02d'%l
    if not etc:
        res+=rows; t=dict.fromkeys(COLS); qs=0.0; am=0.0
        for x in rows: qs+=x['소요량']; am+=x['금액']
        t['소요량 합계']=qs; t['금액 합계']=am; res.append(t)
g=dict.fromkeys(COLS); g['종류+규격']='총합계'; q=0.0;a=0.0
for x in res: q+=x['소요량 합계'] or 0; a+=x['금액 합계'] or 0
g['소요량 합계']=q; g['금액 합계']=a; res.append(g)
# compare with the C# output
o=openpyxl.load_workbook(out).worksheets[0]
bad=0
for c,h in enumerate(COLS,1):
    if o.cell(1,c).value!=h: print('header',c,o.cell(1,c).value); bad+=1
for i,row in enumerate(res):
    for c,h in enumerate(COLS,1):
        exp=row[h]; got=o.cell(i+2,c).value
        if exp in ('',None): exp=None
        if got=='': got=None
        if isinstance(exp,float): exp=float('%.15g'%exp)   # Excel keeps 15 significant digits
        if exp!=got: bad+=1; print('diff',i+2,h,repr(exp),repr(got)) if bad<10 else None
    fill=o.cell(i+2,1).fill.fgColor.rgb if o.cell(i+2,1).fill.fill_type else None
    want='FFFFFF00' if row['행']=='99' else None
    if (fill=='FFFFFF00')!=(want=='FFFFFF00'): bad+=1; print('fill',i+2,fill)
if o.max_row!=len(res)+1: print('rows',o.max_row,len(res)+1); bad+=1
print('rows',len(res),'mismatches',bad)
print('header style kept:', o['A1'].font.b, o['A1'].fill.fgColor.rgb, 'yellow rows:', [i+2 for i,r in enumerate(res) if r['행']=='99'])
sys.exit(1 if bad else 0)
