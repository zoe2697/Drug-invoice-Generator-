from io import BytesIO
from pathlib import Path
from collections import defaultdict
from decimal import Decimal, ROUND_HALF_UP
from datetime import datetime, date
import re, zipfile
import openpyxl
import subprocess, tempfile, shutil
from pypdf import PdfReader, PdfWriter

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

TEMPLATE = Path(__file__).with_name('거래명세서_format.xlsx')

def make_pdf(key, rows):
    bill, ship, order, delivery = key
    buyer, dest = rows[0]['buyer'], rows[0]['dest']
    if not TEMPLATE.is_file():
        raise FileNotFoundError('거래명세서_format.xlsx 파일을 app.py 옆에 올려주세요.')
    executable = shutil.which('libreoffice') or shutil.which('soffice')
    if not executable:
        raise RuntimeError('LibreOffice가 설치되어 있지 않습니다. packages.txt를 확인하세요.')
    writer = PdfWriter()
    total = sum(r['amount'] for r in rows)
    vat = int((Decimal(total)*Decimal('.1')).quantize(Decimal('1'), rounding=ROUND_HALF_UP))
    with tempfile.TemporaryDirectory() as temp:
        root = Path(temp)
        for start in range(0, len(rows), 18):
            # 매 페이지 원본을 다시 열어 로고 및 이미지까지 유지
            wb = openpyxl.load_workbook(TEMPLATE)
            ws = wb.active
            ws['K5'] = None
            ws['C8'] = datetime.strptime(order, '%Y-%m-%d')
            ws['G8'] = datetime.strptime(delivery, '%Y-%m-%d')
            ws['C8'].number_format = 'yyyy-mm-dd'
            ws['G8'].number_format = 'yyyy-mm-dd'
            ws['M8'] = int(bill) if bill.isdigit() else bill
            ws['I10'] = txt(buyer[1])
            # 첨부 양식의 공급받는자 기타 공란은 그대로 유지
            ws['A34'] = '*배송처: ' + dest
            ws['A35'] = '배송코드: ' + ship
            for r in range(15, 33):
                for col in (1,2,3,9,10,11,12,13):
                    ws.cell(r,col).value = None
            chunk = rows[start:start+18]
            for offset, item in enumerate(chunk):
                r = 15 + offset
                ws.cell(r,1).value = start + offset + 1
                ws.cell(r,3).value = item['product']
                ws.cell(r,9).value = item['pack']
                ws.cell(r,10).value = item['qty']/item['pack']
                ws.cell(r,10).number_format = '#,##0.###'
                ws.cell(r,11).value = item['qty']
                ws.cell(r,12).value = item['price']
                ws.cell(r,13).value = item['amount']
            # 기존 플랫폼처럼 전체 합계는 마지막 페이지에만 표시
            last = start + 18 >= len(rows)
            ws['L33'] = total if last else None
            ws['L34'] = vat if last else None
            ws['L35'] = total + vat if last else None
            ws.print_area = 'A1:M35'
            ws.sheet_properties.pageSetUpPr.fitToPage = True
            ws.page_setup.fitToWidth = 1
            ws.page_setup.fitToHeight = 1
            ws.page_setup.orientation = 'portrait'
            ws.page_setup.paperSize = ws.PAPERSIZE_A4
            path = root / f'page_{start}.xlsx'
            wb.save(path)
            result = subprocess.run([executable, '-env:UserInstallation='+ (root/'profile').as_uri(), '--headless', '--convert-to', 'pdf', '--outdir', str(root), str(path)], capture_output=True, text=True, timeout=90)
            pdf = path.with_suffix('.pdf')
            if result.returncode or not pdf.exists():
                raise RuntimeError('PDF 변환 실패: '+result.stderr+' '+result.stdout)
            reader = PdfReader(BytesIO(pdf.read_bytes()))
            if len(reader.pages) != 1:
                raise RuntimeError('거래명세서 페이지 배치 오류')
            writer.append(reader)
        out = BytesIO()
        writer.write(out)
        return out.getvalue()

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
    import hashlib
    signature = hashlib.sha256(upload.getvalue()).hexdigest()
    try:
        if st.session_state.get('statement_signature') != signature:
            with st.spinner('거래명세서 PDF 생성 중...'):
                files = [(filename(k,r), make_pdf(k,r)) for k,r in groups.items()]
                st.session_state['statement_files'] = files
                st.session_state['statement_signature'] = signature
        files = st.session_state['statement_files']
    except Exception as e:
        st.error(f'PDF 생성 실패: {e}'); return
    z = BytesIO()
    with zipfile.ZipFile(z,'w',zipfile.ZIP_DEFLATED) as archive:
        for i,(fn,pdf) in enumerate(files):
            archive.writestr(fn,pdf)
            st.download_button(fn,pdf,fn,'application/pdf',key=f'pdf_{i}')
    st.download_button('전체 거래명세서 ZIP 다운로드',z.getvalue(),'Drug_거래명세서.zip','application/zip')
if __name__=='__main__':main()