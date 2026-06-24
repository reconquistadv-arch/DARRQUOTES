from http.server import BaseHTTPRequestHandler
import json, io, os

import openpyxl
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.drawing.image import Image as XLImage

GOLD='FFFFCC00'; TC_GOLD='FFDEAF3A'; BLK='FF1A1A1A'; WHT='FFFFFFFF'
LGRAY='FFF2F2F2'; MGRAY='FFD0D0D0'; DGRAY='FF3A3A3A'; YEL='FFFFFF00'; PY='FFFFF2CC'

def mf(rgb): return PatternFill(fill_type='solid',fgColor=rgb)
def fn(b=False,sz=10,clr=BLK): return Font(name='Arial',bold=b,size=sz,color=clr)
def fa(h='center',v='center',wrap=False): return Alignment(horizontal=h,vertical=v,wrap_text=wrap)
def S(sty,clr='FF000000'): return Side(border_style=sty,color=clr)
T=S('thin'); M=S('medium'); N=Side(border_style=None)
def bx(top=None,bot=None,lft=None,rgt=None): return Border(top=top or N,bottom=bot or N,left=lft or N,right=rgt or N)

def sc(ws,r,c,val,bold=False,sz=10,clr=BLK,fill=None,num=None,bdr=None,h='center',v='center',wrap=False):
    ce=ws.cell(row=r,column=c); ce.value=val; ce.font=fn(bold,sz,clr); ce.alignment=fa(h,v,wrap)
    if fill is not None: ce.fill=mf(fill)
    if num: ce.number_format=num
    if bdr is not None: ce.border=bdr
    return ce

def mg(ws,r,c1,c2): ws.merge_cells(start_row=r,start_column=c1,end_row=r,end_column=c2)

def shdr(ws,r,label,fill=GOLD,clr=BLK):
    ws.row_dimensions[r].height=18; mg(ws,r,1,6)
    ce=ws.cell(r,1); ce.value=label; ce.font=fn(True,11,clr)
    ce.fill=mf(fill); ce.alignment=fa('center','center'); ce.border=bx(M,M,M,M)

def gen(data):
    wb=Workbook(); ws=wb.active; ws.title='Quote'
    for col,w in [('A',24),('B',28),('C',16),('D',16),('E',17),('F',16)]:
        ws.column_dimensions[col].width=w
    try:
        import base64, tempfile
        logo_b64 = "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"
        logo_bytes = base64.b64decode(logo_b64)
        tmp = tempfile.NamedTemporaryFile(suffix='.png', delete=False)
        tmp.write(logo_bytes); tmp.close()
        logo=XLImage(tmp.name); logo.width=95; logo.height=95; ws.add_image(logo,'F1')
    except: pass
    for r in [1,2,3]: ws.row_dimensions[r].height=18
    for i,(lbl,val) in enumerate([('Date:',data.get('date','')),('Sales Rep:',data.get('rep','')),('Store Location:',data.get('store',''))],1):
        sc(ws,i,4,lbl,bold=True,h='right'); sc(ws,i,5,val,h='left')
    ws.row_dimensions[4].height=26.1; mg(ws,4,1,6)
    ce=ws.cell(4,1); ce.value=f"RENTAL QUOTE  —  {data.get('term','Standard')}"; ce.font=fn(True,16,BLK); ce.fill=mf(WHT); ce.alignment=fa('center','center')
    shdr(ws,5,'CUSTOMER INFORMATION')
    def crow(r,l1,v1,l2='',v2=''):
        ws.row_dimensions[r].height=15.95; sc(ws,r,1,l1,bold=True,h='right'); mg(ws,r,2,3); sc(ws,r,2,v1,h='left')
        if l2: sc(ws,r,4,l2,bold=True,h='right'); mg(ws,r,5,6); sc(ws,r,5,v2,h='left')
    crow(6,'Company:',data.get('company',''),'Account #:',data.get('account',''))
    crow(7,'Phone:',data.get('phone',''),'Delivery Date:',data.get('delivery_date',''))
    crow(8,'Jobsite:',data.get('jobsite',''))
    crow(9,'Street:',data.get('street',''))
    crow(10,'City:',data.get('city',''),'State / Zip:',f"{data.get('state','')}  {data.get('zip','')}")
    crow(11,'Contact:',data.get('contact_name',''),'Contact Phone:',data.get('contact_phone',''))
    crow(12,'Email:',data.get('email',''))
    ws.row_dimensions[13].height=18; mg(ws,13,1,6)
    ce=ws.cell(13,1); ce.value='EQUIPMENT'; ce.font=fn(True,11,BLK); ce.fill=mf(GOLD); ce.alignment=fa('center','center')
    ws.row_dimensions[14].height=21.95
    for ci,h in enumerate(['QTY','DESCRIPTION','MODEL','DAILY','WEEKLY','MONTHLY'],1):
        ce=ws.cell(14,ci); ce.value=h; ce.font=fn(True,10,WHT); ce.fill=mf(DGRAY); ce.alignment=fa('center','center'); ce.border=bx(T,T,T,T)
    equip=data.get('equipment',[]); es=15; rsD=rsW=rsM=0
    for i,eq in enumerate(equip):
        r=es+i; ws.row_dimensions[r].height=17.1
        qty=eq.get('qty',1); dv=eq.get('D',0); wv=eq.get('W',0); mv=eq.get('M',0)
        rsD+=dv*qty; rsW+=wv*qty; rsM+=mv*qty
        fill=LGRAY if i%2==1 else None
        sc(ws,r,1,qty,sz=10,fill=fill,bdr=bx(T,T,T,T))
        sc(ws,r,2,eq.get('desc',''),True,9,fill=fill,bdr=bx(T,T,T,T),h='left')
        sc(ws,r,3,eq.get('model',''),sz=9,fill=fill,bdr=bx(T,T,T,T),h='left')
        sc(ws,r,4,dv or None,sz=10,num='"$"#,##0',fill=fill,bdr=bx(T,T,T,T))
        sc(ws,r,5,wv or None,sz=10,num='"$"#,##0',fill=fill,bdr=bx(T,T,T,T))
        sc(ws,r,6,mv or None,sz=10,num='"$"#,##0',fill=fill,bdr=bx(T,T,T,T))
    rsr=es+len(equip); ws.row_dimensions[rsr].height=17.1; mg(ws,rsr,1,3)
    ce=ws.cell(rsr,1); ce.value='RENTAL SUBTOTAL'; ce.font=fn(True,10,BLK); ce.fill=mf(MGRAY); ce.alignment=fa('left','center')
    for ci,v in enumerate([rsD,rsW,rsM],4): sc(ws,rsr,ci,v,True,10,BLK,MGRAY,'"$"#,##0',bx(M,None,M,M))
    shdr(ws,rsr+1,'TRANSPORTATION')
    del_tv=data.get('delivery_trans',{}); pu_tv=data.get('pickup_trans',{})
    dr=rsr+2; ws.row_dimensions[dr].height=17.1; mg(ws,dr,1,3); sc(ws,dr,1,'DELIVERY',True,h='left')
    for ci,k in enumerate(['D','W','M'],4): sc(ws,dr,ci,int(del_tv.get(k,0) or 0) or None,sz=10,num='"$"#,##0',bdr=bx(None,T,T,T))
    pr=dr+1; ws.row_dimensions[pr].height=17.1; mg(ws,pr,1,3); sc(ws,pr,1,'PICK UP',True,h='left')
    for ci,k in enumerate(['D','W','M'],4): sc(ws,pr,ci,int(pu_tv.get(k,0) or 0) or None,sz=10,num='"$"#,##0',bdr=bx(T,T,T,T))
    tsr=pr+1; ws.row_dimensions[tsr].height=17.1
    tsD=int(del_tv.get('D',0) or 0)+int(pu_tv.get('D',0) or 0)
    tsW=int(del_tv.get('W',0) or 0)+int(pu_tv.get('W',0) or 0)
    tsM=int(del_tv.get('M',0) or 0)+int(pu_tv.get('M',0) or 0)
    mg(ws,tsr,1,3); ce=ws.cell(tsr,1); ce.value='TRANSPORTATION SUBTOTAL'; ce.font=fn(True,10,BLK); ce.fill=mf(MGRAY); ce.alignment=fa('left','center')
    for ci,v in enumerate([tsD,tsW,tsM],4): sc(ws,tsr,ci,v,True,10,BLK,MGRAY,'"$"#,##0',bx(M,None,M,M))
    shdr(ws,tsr+1,'ADDITIONAL CHARGES')
    lpgF=int(data.get('lpg_fee',0) or 0); cAmt=int(data.get('clean_fee',0) or 0)
    cLbl=data.get('clean_label','Min. Cleaning Fee:'); oAmt=int(data.get('other_amt',0) or 0); oDsc=data.get('other_desc','Other Charges:')
    lr=tsr+2; ws.row_dimensions[lr].height=15.95; mg(ws,lr,1,3); sc(ws,lr,1,'LP Fuel Replacement Fee:',True,h='left')
    for ci in [4,5,6]: sc(ws,lr,ci,lpgF if lpgF else None,sz=10,num='"$"#,##0',bdr=bx(None,T,T,T))
    cr=lr+1; ws.row_dimensions[cr].height=15.95; mg(ws,cr,1,3); sc(ws,cr,1,cLbl,True,h='left')
    for ci in [4,5,6]: sc(ws,cr,ci,cAmt if cAmt else None,sz=10,num='"$"#,##0',bdr=bx(T,T,T,T))
    orr=cr+1; ws.row_dimensions[orr].height=15.95; mg(ws,orr,1,3); sc(ws,orr,1,oDsc,True,h='left')
    for ci in [4,5,6]: sc(ws,orr,ci,oAmt if oAmt else None,sz=10,num='"$"#,##0',bdr=bx(T,None,T,T))
    shdr(ws,orr+1,'TAXES')
    hasDi=data.get('has_diesel',False); hasHET=data.get('has_het',True)
    terpD=round(rsD*.015) if hasDi else 0; terpW=round(rsW*.015) if hasDi else 0; terpM=round(rsM*.015) if hasDi else 0
    hetD=round(rsD*.001944,2) if hasHET else 0; hetW=round(rsW*.001944,2) if hasHET else 0; hetM=round(rsM*.001944,2) if hasHET else 0
    stD=round((rsD+tsD+lpgF+cAmt+oAmt)*.0825); stW=round((rsW+tsW+lpgF+cAmt+oAmt)*.0825); stM=round((rsM+tsM+lpgF+cAmt+oAmt)*.0825)
    tlr=orr+2; ws.row_dimensions[tlr].height=15.95
    sc(ws,tlr,1,'Tax Rate (%):',True,h='left'); sc(ws,tlr,2,8.25,h='left'); sc(ws,tlr,3,'%',h='left')
    ws.row_dimensions[tlr+1].height=15.95; mg(ws,tlr+1,1,3); sc(ws,tlr+1,1,'TERP Tax (1.5%  —  Diesel 50+ HP):',True,h='left')
    for ci,v in enumerate([terpD,terpW,terpM],4): sc(ws,tlr+1,ci,v,sz=10,num='"$"#,##0',bdr=bx(T,T,T,T))
    ws.row_dimensions[tlr+2].height=15.95; mg(ws,tlr+2,1,3); sc(ws,tlr+2,1,'HET Tax (0.1944%  —  >1,500 lbs):',True,h='left')
    for ci,v in enumerate([hetD,hetW,hetM],4): sc(ws,tlr+2,ci,v,sz=10,num='"$"#,##0.00',bdr=bx(T,T,T,T))
    ws.row_dimensions[tlr+3].height=15.95; mg(ws,tlr+3,1,3); sc(ws,tlr+3,1,'Sales Tax (8.25%):',True,h='left')
    for ci,v in enumerate([stD,stW,stM],4): sc(ws,tlr+3,ci,v,sz=10,num='"$"#,##0',bdr=bx(T,None,T,T))
    qth=tlr+4; shdr(ws,qth,'QUOTE TOTAL WITH TAXES')
    totalD=rsD+tsD+lpgF+cAmt+oAmt+terpD+hetD+stD
    totalW=rsW+tsW+lpgF+cAmt+oAmt+terpW+hetW+stW
    totalM=rsM+tsM+lpgF+cAmt+oAmt+terpM+hetM+stM
    tcr=qth+1; ws.row_dimensions[tcr].height=21.95; mg(ws,tcr,1,3)
    ce=ws.cell(tcr,1); ce.value='TOTAL COST'; ce.font=fn(True,13,BLK); ce.fill=mf(YEL); ce.alignment=fa('left','center'); ce.border=bx(M,M,M,M)
    ws.cell(tcr,2).border=bx(M,M,None,None); ws.cell(tcr,3).border=bx(M,M,None,M)
    sc(ws,tcr,4,round(totalD),True,13,BLK,YEL,'"$"#,##0',bx(None,None,None,M))
    sc(ws,tcr,5,round(totalW),True,13,BLK,YEL,'"$"#,##0',bx(None,None,M,M))
    sc(ws,tcr,6,round(totalM),True,13,BLK,YEL,'"$"#,##0',bx(None,None,M,M))
    dwOn=data.get('damage_waiver',False)
    dwD=round(rsD*.14) if dwOn else 0; dwW=round(rsW*.14) if dwOn else 0; dwM=round(rsM*.14) if dwOn else 0
    dwr=tcr+1; ws.row_dimensions[dwr].height=17.1; mg(ws,dwr,1,3)
    ce=ws.cell(dwr,1); ce.value='DAMAGE WAIVER FEE (14% of Rental Subtotal):'; ce.font=fn(True,9,BLK); ce.alignment=fa('left','center')
    sc(ws,dwr,4,dwD,True,11,BLK,PY,'"$"#,##0',bx(M,M,M,M))
    sc(ws,dwr,5,dwW,True,11,BLK,PY,'"$"#,##0',bx(M,M,M,M))
    sc(ws,dwr,6,dwM,True,11,BLK,PY,'"$"#,##0',bx(M,M,M,M))
    tir=dwr+1; ws.row_dimensions[tir].height=21.95; mg(ws,tir,1,3)
    ce=ws.cell(tir,1); ce.value='TOTAL COST WITH INSURANCE:'; ce.font=fn(True,13,BLK); ce.fill=mf(YEL); ce.alignment=fa('left','center'); ce.border=bx(M,M,M,M)
    ws.cell(tir,2).border=bx(M,M,None,None); ws.cell(tir,3).border=bx(M,M,None,M)
    sc(ws,tir,4,round(totalD+dwD),True,13,BLK,YEL,'"$"#,##0',bx(None,M,None,M))
    sc(ws,tir,5,round(totalW+dwW),True,13,BLK,YEL,'"$"#,##0',bx(None,M,M,M))
    sc(ws,tir,6,round(totalM+dwM),True,13,BLK,YEL,'"$"#,##0',bx(None,M,M,M))
    nr=tir+1; ws.row_dimensions[nr].height=27.95; mg(ws,nr,1,6)
    ce=ws.cell(nr,1); ce.value='* PENDING CERTIFICATE OF INSURANCE  |  3% CREDIT CARD FEE ON ALL CC TRANSACTIONS  |  C.O.D. CUSTOMERS SUBJECT TO 50% SAFETY DEPOSIT PER UNIT'
    ce.font=fn(True,8,'FFC00000'); ce.alignment=fa('center','center',True)
    shdr(ws,nr+1,'OTHER INFORMATION')
    oi=nr+2; first_m=equip[0].get('M',0) if equip else 0; ot=round(first_m/170,2) if first_m else 0
    def irow(r,lbl,val,note=''):
        ws.row_dimensions[r].height=15.95; sc(ws,r,1,lbl,True,10,BLK,h='left'); sc(ws,r,2,val,sz=10,h='left')
        if note: mg(ws,r,3,6); sc(ws,r,3,note,sz=9,clr='FF777777',h='left')
    irow(oi,'Overtime Rate:',f'${ot}/hr','Per hr over limits — Monthly Rate ÷ 170 hours')
    irow(oi+1,'Hour Limits:','8 / 40 / 160 hrs','Per Day  /  Per Week  /  Per Month')
    irow(oi+2,'Refuel:','$75 LP  |  $9.50/gal Diesel','Units sent full — must be returned full')
    irow(oi+3,'Clean Fee:','$50  /  $150  /  $450','Standard  /  Heavy  /  Extremely Dirty')
    tch=oi+4; shdr(ws,tch,'TERMS & CONDITIONS',fill=TC_GOLD,clr=WHT); cur=tch+1
    for txt,bold in [
        ('• All units sent out full of fuel — must be returned full  •  Customer responsible for flats and damages',False),
        ('• Open account required & subject to credit approval  •  Subject to all applicable taxes and fees',False),
        ('• All rates are F.O.B. our location  •  Quote valid for 30 days  •  Overtime = Monthly Rate ÷ 170 hrs',False),
        ('• Rental term begins at delivery  •  Returns must be called or emailed in — cannot be pre-set',True),
        ('• Rental term concludes when unit is Called Off-Rent  •  Self-Return: term ends on delivery to Branch',True),
        ('• 6 and 12 Month Rates revert to Published Rates if term commitment is not realized',False),
        ('• Misuse and abuse billed to customer  •  Min. Clean Fee: $50  •  Extremely Dirty: up to $450',False),
    ]:
        ws.row_dimensions[cur].height=15; mg(ws,cur,1,6)
        ce=ws.cell(cur,1); ce.value=txt; ce.font=fn(bold,9); ce.fill=mf(LGRAY); ce.alignment=fa('left','top',True); cur+=1
    cur+=1; ws.row_dimensions[cur].height=21.95
    sc(ws,cur,1,'Authorized Signature:',True,h='left')
    mg(ws,cur,2,4); sc(ws,cur,2,'_________________________________________',h='left')
    mg(ws,cur,5,6); sc(ws,cur,5,'Date: ____________________',True,h='left')
    cur+=1; ws.row_dimensions[cur].height=20.1
    shdr(ws,cur,'DARR EQUIPMENT CO.  |  darrequipment.com  |  Houston: 713-675-1552')
    ws.print_area=f'A1:F{cur}'; ws.page_setup.fitToPage=True; ws.page_setup.fitToWidth=1; ws.page_setup.fitToHeight=0
    ws.page_margins.left=.5; ws.page_margins.right=.5; ws.page_margins.top=.5; ws.page_margins.bottom=.5
    buf=io.BytesIO(); wb.save(buf); return buf.getvalue()


class handler(BaseHTTPRequestHandler):
    def do_GET(self):
        self.send_response(200)
        self.send_header('Content-Type','application/json')
        self.send_header('Access-Control-Allow-Origin','*')
        self.end_headers()
        self.wfile.write(b'{"status":"ok","message":"Darr Quote API ready. POST JSON to generate."}')

    def do_OPTIONS(self):
        self.send_response(200)
        self.send_header('Access-Control-Allow-Origin','*')
        self.send_header('Access-Control-Allow-Methods','POST, OPTIONS')
        self.send_header('Access-Control-Allow-Headers','Content-Type')
        self.end_headers()

    def do_POST(self):
        try:
            length=int(self.headers.get('Content-Length',0))
            body=self.rfile.read(length)
            data=json.loads(body)
            xlsx_bytes=gen(data)
            company=data.get('company','Quote').replace(' ','_')
            date=data.get('date','Draft')
            filename=f'Darr_Quote_{company}_{date}.xlsx'
            self.send_response(200)
            self.send_header('Content-Type','application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
            self.send_header('Content-Disposition',f'attachment; filename="{filename}"')
            self.send_header('Content-Length',str(len(xlsx_bytes)))
            self.send_header('Access-Control-Allow-Origin','*')
            self.end_headers()
            self.wfile.write(xlsx_bytes)
        except Exception as e:
            self.send_response(500)
            self.send_header('Content-Type','application/json')
            self.send_header('Access-Control-Allow-Origin','*')
            self.end_headers()
            self.wfile.write(json.dumps({'error':str(e)}).encode())
