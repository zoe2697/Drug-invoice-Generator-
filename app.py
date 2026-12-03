from io import BytesIO
from pathlib import Path
from collections import defaultdict
from decimal import Decimal, ROUND_HALF_UP
from datetime import datetime, date
import re, zipfile
import openpyxl
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Image, Spacer, PageBreak
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib import colors
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.cidfonts import UnicodeCIDFont
from xml.sax.saxutils import escape

SHEETS=['백제약품_주문입력','지오영_주문입력','동원약품_주문입력','도원약품_주문입력','온누리_주문입력','한신약품_주문입력','Others']
def txt(v): return str(v).strip() if v is not None else ''
def code(v): return txt(v).removesuffix('.0')
def integer(v):
    n=Decimal(txt(v).replace(',','') or '0')
    if not n.is_finite() or n<0 or n!=n.to_integral_value(): raise ValueError('수량/입수/단가는 0 이상의 정수여야 합니다')
    return int(n)
def day(v):
    if isinstance(v,(date,datetime)): return v.strftime('%Y-%m-%d')
    s=code(v)
    return datetime.strptime(s,'%Y%m%d' if len(s)==8 else '%Y-%m-%d').strftime('%Y-%m-%d')
def read_orders(data):
    w=openpyxl.load_workbook(BytesIO(data),data_only=True); f=openpyxl.load_workbook(BytesIO(data),data_only=False)
    customers={code(r[0]):r for r in w['customer'].iter_rows(min_row=2,values_only=True) if r[0]}
    master={(code(r[2]),code(r[5])):r for r in w['거래처코드'].iter_rows(min_row=2,values_only=True) if r[2] and r[5]}
    groups=defaultdict(list); errors=[]; warnings=[]
    for name in SHEETS:
        if name not in w: errors.append(f'{name}: 시트 누락'); continue
        s=w[name]; headers={txt(c.value):c.column for c in s[1]}
        def get(i,*keys):
            for k in keys:
                if k in headers: return s.cell(i,headers[k]).value
        for i in range(2,s.max_row+1):
            if txt(s.cell(i,1).value)=='합계': continue
            who=txt(get(i,'거래처명(선택)')); center=txt(get(i,'센터명')); bill=code(get(i,'BILL TO')); ship=code(get(i,'SHIP TO'))
            if any(k in who for k in ('ZPK','쥴릭','뉴메디칼')) or bill=='86020000' or (name.startswith('지오영') and '전주' in center): continue
            try:
                for h in ('매출수량','행사수량'):
                    if h not in headers: raise ValueError('수량 열 누락')
                    if f[name].cell(i,headers[h]).data_type=='f' and get(i,h) is None: raise ValueError('수량 수식 결과 없음: Excel에서 재계산 후 저장')
                sales=integer(get(i,'매출수량')); bonus=integer(get(i,'행사수량'))
                if not sales and not bonus: continue
                if (bill,ship) not in master or bill not in customers or ship not in customers: raise ValueError('발주처/배송처 매핑 확인 필요')
                if name.startswith('지오영') and '전주' in txt(master[bill,ship][4]): continue
                sku=code(get(i,'상품코드','상품코드(선택)')); product=txt(get(i,'상품명')); pack=integer(get(i,'입수')); price=integer(get(i,'단가','단가(자동/수정)'))
                if not sku or not product or not pack or (sales and not price): raise ValueError('상품코드/상품명/입수/단가 누락')
                order=day(get(i,'수주일자')); delivery=day(get(i,'납품일자'))
                if delivery<order: raise ValueError('배송일자가 주문일자보다 빠름')
                dest=txt(get(i,'배송지명 변경요청')) or txt(customers[ship][1]); buyer=customers[bill]
                if ship=='81033018': warnings.append('성은약품: ERP/물류 배송지 변경 여부 확인 필요')
                for qty,p,free in [(sales,price,False),(bonus,0,True)]:
                    if qty: groups[bill,ship,order,delivery].append(dict(sku=sku,product=product+(' (할증)' if free else ''),pack=pack,qty=qty,price=p,amount=qty*p,dest=dest,buyer=buyer,free=free))
            except Exception as e: errors.append(f'{name} {i}행: {e}')
    for key, rows in groups.items():
        names={r['dest'] for r in rows}
        if len(names)>1:
            # 변경요청은 센터 전체에 적용; 서로 다른 변경명은 차단
            official=txt(customers[key[1]][1]); changes=names-{official}
            if len(changes)==1:
                for r in rows:r['dest']=next(iter(changes))
            else: errors.append(f'{key[1]}: 배송지명 불일치')
    return groups,errors,list(dict.fromkeys(warnings))

pdfmetrics.registerFont(UnicodeCIDFont('HYSMyeongJo-Medium'))
FONT='HYSMyeongJo-Medium'
def make_pdf(key,rows):
    bill,ship,order,delivery=key; buyer=rows[0]['buyer']; dest=rows[0]['dest']; out=BytesIO()
    doc=SimpleDocTemplate(out,pagesize=(595.2,841.68),leftMargin=25,rightMargin=25,topMargin=25,bottomMargin=25)
    style=ParagraphStyle('cell',fontName=FONT,fontSize=8,leading=10,wordWrap='CJK'); title=ParagraphStyle('title',parent=style,fontSize=19,leading=24,alignment=1)
    def p(v):return Paragraph(escape(txt(v)),style)
    def table(data,widths,heights=None,extra=()):
        t=Table(data,colWidths=widths,rowHeights=heights); t.setStyle(TableStyle([('FONTNAME',(0,0),(-1,-1),FONT),('FONTSIZE',(0,0),(-1,-1),8),('GRID',(0,0),(-1,-1),0.7,colors.black),('VALIGN',(0,0),(-1,-1),'MIDDLE'),('LEFTPADDING',(0,0),(-1,-1),4),('RIGHTPADDING',(0,0),(-1,-1),4)]+list(extra)));return t
    story=[]; total=sum(r['amount'] for r in rows); vat=int((Decimal(total)*Decimal('.1')).quantize(Decimal('1'),rounding=ROUND_HALF_UP)); fmt=lambda n:f'{n:,}'
    chunks=[rows[i:i+18] for i in range(0,len(rows),18)]
    for page,chunk in enumerate(chunks):
        logo=Path(__file__).with_name('logo22.png'); brand=Image(str(logo),width=125,height=26) if logo.exists() else p('Mentholatum')
        story.append(table([[brand,Paragraph('거 래 명 세 서',title),p('(공급받는자 보관용)')]], [150,230,165],[65], [('GRID',(0,0),(-1,-1),0,colors.white)]))
        story.append(table([[p('주문일자 '+order),p('배송일자 '+delivery),p('거래처코드 '+bill)]],[180,180,185],[25]))
        supplier=['102-84-02171','맨소래덤아시아퍼시픽㈜','임현정','서울시 강남구 역삼동 772 동영문화센터빌딩 7층','도매 / 양약외']; vals=[buyer[6],buyer[1],buyer[7],buyer[2], ' / '.join(txt(x) for x in buyer[8:10] if x and not re.search(r'\d{2,4}[- ]\d{3,4}[- ]\d{4}',txt(x)))]
        info=[[p('공급자'),'',p('공급받는자'),'']]+[[p(k),p(a),p(k),p(b)] for k,a,b in zip(['등록번호','상호','대표자','주소','업태 / 종목'],supplier,vals)]
        story.append(table(info,[58,214,58,215],[20,23,23,23,38,23],[('SPAN',(0,0),(1,0)),('SPAN',(2,0),(3,0))]))
        data=[[p(x) for x in ['제품코드','제품명','입수','Box 수','낱개수','낱개가격','공급가액']]]
        for r in chunk:
            box=Decimal(r['qty'])/r['pack']; boxstr=str(box.quantize(Decimal('.001'),rounding=ROUND_HALF_UP)).rstrip('0').rstrip('.') if box%1 else str(int(box))
            data.append([p(r['sku']),p(r['product']),fmt(r['pack']),boxstr,fmt(r['qty']),fmt(r['price']),fmt(r['amount'])])
        data += [['']*7 for _ in range(18-len(chunk))]
        story.append(table(data,[83,191,33,43,53,65,77],[24]+[23]*18,[('ALIGN',(2,1),(-1,-1),'RIGHT')]))
        footer=[[p('배송특기사항 / 납품처: '+dest),p('공급가합계'),fmt(total) if page==len(chunks)-1 else ''],[p('배송코드: '+ship),p('부가세'),fmt(vat) if page==len(chunks)-1 else ''],[p(f'{page+1} / {len(chunks)} 페이지'),p('공급가총액'),fmt(total+vat) if page==len(chunks)-1 else '']]
        story.append(table(footer,[320,105,120],[27,24,24],[('ALIGN',(2,0),(2,-1),'RIGHT')]))
        if page<len(chunks)-1:story.append(PageBreak())
    doc.build(story);return out.getvalue()
def filename(key,rows):return re.sub(r'[\\/:*?"<>|]','_',f'거래명세서_{rows[0]["dest"]}_{key[1]}_{key[3]}_{key[2]}.pdf')
def main():
    import streamlit as st
    st.set_page_config(page_title='Drug 거래명세서',layout='wide');st.title('Drug 거래명세서 자동 생성')
    upload=st.file_uploader('주문 서식파일 (.xlsx)',type=['xlsx']);st.caption('Excel에서 수식을 재계산하고 저장한 파일을 업로드하세요. 쥴릭·전주 지오영·뉴메디칼 제외.')
    if not upload:return
    try:groups,errors,warnings=read_orders(upload.getvalue())
    except Exception as e:st.error(str(e));return
    for msg in warnings:st.warning(msg)
    if errors:
        st.error('오류 수정 후 다시 업로드하세요.');st.write(errors);return
    if not groups:st.info('주문수량이 입력된 품목이 없습니다.');return
    st.metric('거래명세서 생성 건수',len(groups));st.dataframe([{'발주처코드':k[0],'배송코드':k[1],'납품처':r[0]['dest'],'배송일자':k[3],'매출수량':sum(x['qty'] for x in r if not x['free']),'행사수량':sum(x['qty'] for x in r if x['free']),'공급가액':sum(x['amount'] for x in r)} for k,r in groups.items()],hide_index=True)
    if not st.checkbox('주문수량, 단가, 날짜 및 납품처를 확인했습니다.'):return
    z=BytesIO()
    with zipfile.ZipFile(z,'w',zipfile.ZIP_DEFLATED) as archive:
        for k,r in groups.items():
            pdf=make_pdf(k,r);fn=filename(k,r);archive.writestr(fn,pdf);st.download_button(fn,pdf,fn,'application/pdf',key=str(k))
    st.download_button('전체 거래명세서 ZIP 다운로드',z.getvalue(),'Drug_거래명세서.zip','application/zip')
if __name__=='__main__':main()
