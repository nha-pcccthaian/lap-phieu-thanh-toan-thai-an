from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from email.parser import BytesParser
from email.policy import default
from urllib.parse import urlparse, quote
from datetime import datetime
from zipfile import ZipFile, ZIP_DEFLATED
import io, json, re, os, sys, tempfile, subprocess, shutil, unicodedata
from threading import Thread

from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from openpyxl.utils import get_column_letter
from pypdf import PdfReader
from docx import Document

ROOT = Path(__file__).resolve().parent
STATIC = ROOT / 'static'
PORT = int(os.environ.get('LAPPHIEU_PORT', '8765'))
PRICE_DB = ROOT / 'bang_gia.json'

def clean_name(text):
    text = re.sub(r'[\\/:*?"<>|]+', ' ', str(text or ''))
    return re.sub(r'\s+', ' ', text).strip(' .')

def norm(text):
    text = unicodedata.normalize('NFD', str(text or '').lower())
    text = text.replace('đ','d')
    return ''.join(c for c in text if unicodedata.category(c) != 'Mn')

def parse_num(value):
    if value is None: return None
    if isinstance(value, (int, float)): return float(value)
    s = str(value).strip().replace(' ', '')
    if not s: return None
    # Vietnamese document values normally use comma or dot as thousands separator.
    if re.fullmatch(r'-?\d{1,3}(?:[.,]\d{3})+', s): s = s.replace(',', '').replace('.', '')
    else: s = s.replace(',', '.')
    try: return float(s)
    except ValueError: return None

def detect_date(text):
    s = str(text or '')
    m = re.search(r'(?:ngày\s*)?(\d{1,2})[./-](\d{1,2})[./-](20\d{2})', s, re.I)
    if m:
        d, mo, y = map(int, m.groups())
        try: return datetime(y, mo, d).strftime('%Y-%m-%d')
        except ValueError: pass
    m = re.search(r'ngày\s*(\d{1,2})\s+tháng\s*(\d{1,2})\s+năm\s*(20\d{2})', s, re.I)
    if m:
        d, mo, y = map(int, m.groups())
        try: return datetime(y, mo, d).strftime('%Y-%m-%d')
        except ValueError: pass
    return ''

def guess_vendor(text, filename):
    lines = [re.sub(r'\s+', ' ', x).strip(' .') for x in str(text).splitlines() if x.strip()]
    for line in lines[:100]:
        if re.match(r'^CÔNG TY\b', line, re.I) and line == line.upper() and len(line) < 120:
            return line
    for line in lines[:70]:
        if re.match(r'^\s*(CÔNG TY|CONG TY|COMPANY|TRADING COMPANY)\b', line, re.I) and not re.search(r'\b(xin|trân trọng|cảm ơn)\b',line,re.I) and len(line) < 160:
            return line
    stem = Path(filename).stem
    m = re.search(r'[-_ ]([^-_]+)$', stem)
    return (m.group(1).strip() if m else '')

def guess_project(text, filename):
    # The attached Hoàng Nguyễn quote places project in the second identifying line.
    lines = [re.sub(r'\s+', ' ', x).strip(' :') for x in str(text).splitlines() if x.strip()]
    for i, line in enumerate(lines):
        n = norm(line)
        if ('cong trinh' in n or 'dia chi cong ty' in n or 'dia diem' in n) and i+1 < len(lines):
            cand = lines[i+1].strip(' :')
            if cand and len(cand) < 100: return cand
    # In the supplier quote sample, project is in the filename (GC-Hoàng Cầu).
    stem = Path(filename).stem
    m = re.search(r'[-_]([^-_]+)$', stem)
    if m: return re.sub(r'[-_]+', ' ', m.group(1)).strip()
    return ''

def vat_default(text):
    m = re.search(r'(?:VAT|GTGT|THUẾ)\s*(?:VAT|GTGT)?\s*(\d{1,2})\s*%', str(text), re.I)
    return (int(m.group(1))/100) if m else 0.1

def norm_header(s):
    return norm(s).replace('-', ' ').replace('_',' ').strip()

def col_for(headers, terms):
    for i, h in enumerate(headers):
        h = norm_header(h)
        if any(t in h for t in terms): return i
    return None

def parse_xlsx(data, filename):
    wb = load_workbook(io.BytesIO(data), data_only=True, read_only=True)
    all_text=[]; items=[]; project=''; date=''; vendor=''; tax=0.1
    for ws in wb.worksheets:
        rows=list(ws.iter_rows(values_only=True))
        for row in rows:
            all_text.extend(str(x) for x in row if x is not None)
        for ri,row in enumerate(rows):
            headers=[str(x or '') for x in row]
            nheaders=[norm_header(x) for x in headers]
            name_i=col_for(headers,['ten vat tu','ten hang','dien giai','mo ta','hang hoa','san pham'])
            if name_i is None or not any(k in ' '.join(nheaders) for k in ['don gia','so luong','sl','dvt','xuat xu']): continue
            origins=col_for(headers,['xuat xu','xuatxu','origin'])
            unit=col_for(headers,['dvt','don vi tinh','unit'])
            qty=col_for(headers,['so luong','s.luong','sl','qty'])
            price=col_for(headers,['don gia','unit price'])
            amount=col_for(headers,['thanh tien','amount'])
            vat=next((i for i,h in enumerate(headers) if norm_header(h).strip(' %') in ('vat','vat gtgt','thue','thue gtgt','thue suat vat','thue suat')),None)
            for rr in rows[ri+1:]:
                nm=rr[name_i] if name_i<len(rr) else None
                if not nm or norm(str(nm)) in ('cong','tong cong','vat','tong'): break
                q=parse_num(rr[qty]) if qty is not None and qty<len(rr) else None
                p=parse_num(rr[price]) if price is not None and price<len(rr) else None
                a=parse_num(rr[amount]) if amount is not None and amount<len(rr) else None
                rate=parse_num(rr[vat]) if vat is not None and vat<len(rr) else None
                if rate is not None and rate>1: rate/=100
                items.append({'name':str(nm).strip(),'origin':str(rr[origins]).strip() if origins is not None and origins<len(rr) and rr[origins] is not None else '',
                              'unit':str(rr[unit]).strip() if unit is not None and unit<len(rr) and rr[unit] is not None else '',
                              'qty':q or 0,'price':p or 0,'amount':a,'vat':rate if rate is not None else None})
    txt='\n'.join(all_text)
    vendor=guess_vendor(txt,filename); project=guess_project(txt,filename); date=detect_date(txt); tax=vat_default(txt)
    # Prefer the supplier header's quote date when stored as a cell value.
    if not date:
        for x in all_text:
            d=detect_date(x)
            if d: date=d; break
    return {'project':project,'vendor':vendor,'date':date,'items':items,'defaultVat':tax,'sourceType':'Excel'}

def parse_unstructured(text, filename, source_type):
    items=[]; lines=[re.sub(r'\s+',' ',x).strip() for x in text.splitlines() if x.strip()]
    default=vat_default(text)
    # Group wrapped item descriptions until the next numbered line or totals.
    groups=[]; cur=None
    for line in lines:
        if re.fullmatch(r'\d{1,3}',line):
            if cur: groups.append(cur)
            cur=line
        elif re.match(r'^\d{1,3}\s+',line):
            if cur: groups.append(cur)
            cur=line
        elif cur and (re.fullmatch(r'[\d., ]+',line) or re.search(r'^(cộng|thuế|tổng|hà nội|hiệu lực|địa điểm|thời gian|hình thức|phương thức|đơn vị thụ|rất mong)',line,re.I)):
            groups.append(cur); cur=None
        elif cur:
            cur += ' '+line
    if cur: groups.append(cur)
    money=r'-?\d[\d.,]*'
    unitpat=r'(?:cái|cay|bo|bộ|chiec|chiếc|cai|m|kg|Kg|tấn|thung|thùng|cuộn|cuon|chuyến|chuyen|viên|vien|hộp|hop|m2|m²|m3|m³|lít|lit|set|bộ|ống|ong)'
    for g in groups:
        m=re.match(r'^\d+\s+(.*)$',g)
        if not m: continue
        body=m.group(1)
        qmatch=re.search(r'\b'+unitpat+r'\s+(\d+(?:[.,]\d+)?)\s+('+money+r')\s+('+money+r')\s*$',body,re.I)
        name=body; origin=''; unit=''; qty=1; price=0; amount=None
        if qmatch:
            start=qmatch.start(); desc=body[:start].strip()
            unit=re.search(unitpat,body[start:],re.I).group(0)
            qty=parse_num(qmatch.group(1)) or 0; price=parse_num(qmatch.group(2)) or 0; amount=parse_num(qmatch.group(3))
            # Last descriptor token is often the origin/manufacturer in the vendor's layout.
            parts=desc.split()
            if desc.lower().endswith('việt nam'):
                origin='Việt Nam'; name=desc[:-len('việt nam')].strip()
            elif len(parts)>1: origin=parts[-1]; name=' '.join(parts[:-1])
            else: name=desc
        else:
            # A delivery/transport line can contain only a total amount.
            mm=re.search(r'('+money+r')\s*$',body)
            if mm and any(k in norm(body) for k in ['van chuyen','phi van chuyen','giao hang']):
                amount=parse_num(mm.group(1)); price=amount or 0; name=body[:mm.start()].strip()
        if name.strip(): items.append({'name':name.strip(),'origin':origin,'unit':unit,'qty':qty,'price':price,'amount':amount,'vat':default})
    d=detect_date(text)
    # PDF table often lists the VAT line separate; apply its rate to each row.
    return {'project':guess_project(text,filename),'vendor':guess_vendor(text,filename),'date':d,'items':items,'defaultVat':default,'sourceType':source_type}

def ocr_bytes(data, suffix):
    exe=shutil.which('tesseract')
    with tempfile.TemporaryDirectory(prefix='ocr_') as td:
        src=Path(td)/('source'+suffix); src.write_bytes(data)
        if exe:
            for langs in ('vie+eng','eng'):
                p=subprocess.run([exe,str(src),'stdout','-l',langs],capture_output=True,text=True,timeout=90)
                if p.returncode==0 and p.stdout.strip(): return p.stdout
        # Windows OCR is available locally and keeps the uploaded image on this PC.
        script=ROOT/'ocr_image.ps1'
        powershell=shutil.which('powershell.exe')
        if script.exists() and powershell:
            p=subprocess.run([powershell,'-NoProfile','-ExecutionPolicy','Bypass','-File',str(script),'-ImagePath',str(src)],capture_output=True,text=True,timeout=90)
            if p.returncode==0 and p.stdout.strip(): return p.stdout
    return ''

def parse_pdf(data, filename):
    reader=PdfReader(io.BytesIO(data)); text='\n'.join(p.extract_text() or '' for p in reader.pages)
    if not text.strip():
        # Scanned PDF support uses local pdftoppm + Tesseract when installed.
        ppm=shutil.which('pdftoppm')
        if ppm:
            with tempfile.TemporaryDirectory(prefix='pdf_ocr_') as td:
                pdf=Path(td)/'scan.pdf'; pdf.write_bytes(data)
                subprocess.run([ppm,'-png','-r','250',str(pdf),str(Path(td)/'page')],capture_output=True,timeout=90)
                parts=[]
                for img in sorted(Path(td).glob('page-*.png')):
                    t=ocr_bytes(img.read_bytes(),'.png')
                    if t: parts.append(t)
                text='\n'.join(parts)
    return parse_unstructured(text,filename,'PDF')

def parse_docx(data, filename):
    doc=Document(io.BytesIO(data)); text='\n'.join(p.text for p in doc.paragraphs)
    for table in doc.tables:
        text+='\n'+'\n'.join(' | '.join(c.text for c in row.cells) for row in table.rows)
    items=[]
    for table in doc.tables:
        rows=[[c.text.strip() for c in r.cells] for r in table.rows]
        for i,row in enumerate(rows):
            h=' '.join(norm(x) for x in row)
            if any(k in h for k in ['ten vat tu','ten hang','dien giai','hang hoa']):
                ni=col_for(row,['ten vat tu','ten hang','dien giai','hang hoa']); oi=col_for(row,['xuat xu']); ui=col_for(row,['dvt','don vi tinh']); qi=col_for(row,['so luong','sl']); pi=col_for(row,['don gia']); ai=col_for(row,['thanh tien']); vi=col_for(row,['vat','thue'])
                for r in rows[i+1:]:
                    if ni is None or ni>=len(r) or not r[ni] or norm(r[ni]) in ['cong','tong cong']: break
                    items.append({'name':r[ni],'origin':r[oi] if oi is not None and oi<len(r) else '', 'unit':r[ui] if ui is not None and ui<len(r) else '', 'qty':parse_num(r[qi]) if qi is not None and qi<len(r) else 0,'price':parse_num(r[pi]) if pi is not None and pi<len(r) else 0,'amount':parse_num(r[ai]) if ai is not None and ai<len(r) else None,'vat':parse_num(r[vi]) if vi is not None and vi<len(r) else None})
                break
    return {'project':guess_project(text,filename),'vendor':guess_vendor(text,filename),'date':detect_date(text),'items':items,'defaultVat':vat_default(text),'sourceType':'Word'}

def read_prices():
    try: return json.loads(PRICE_DB.read_text('utf-8'))
    except Exception: return {}

def parse_upload(filename, data):
    ext=Path(filename).suffix.lower()
    if ext in ('.xlsx','.xlsm'): result=parse_xlsx(data,filename)
    elif ext=='.pdf': result=parse_pdf(data,filename)
    elif ext=='.docx': result=parse_docx(data,filename)
    elif ext in ('.png','.jpg','.jpeg','.tif','.tiff','.bmp','.webp'):
        text=ocr_bytes(data,ext)
        if text:
            result=parse_unstructured(text,filename,'Ảnh (OCR)')
            result['notice']='Đã nhận dạng ảnh bằng OCR cục bộ. Rà soát kỹ tên hàng, đơn vị, số lượng, giá và VAT.'
        else:
            result={'project':guess_project('',filename),'vendor':'','date':'','items':[],'defaultVat':0.1,'sourceType':'Ảnh','needsOcr':True,'notice':'Chưa trích được chữ từ ảnh. Cài Tesseract OCR và gói ngôn ngữ tiếng Việt để bật OCR; hiện có thể xem ảnh và nhập bảng thủ công.'}
    elif ext=='.doc':
        with tempfile.TemporaryDirectory(prefix='docx_') as td:
            source=Path(td)/Path(filename).name; source.write_bytes(data)
            target=Path(td)/(source.stem+'.docx')
            script=ROOT/'convert_doc.ps1'
            if script.exists():
                exe=shutil.which('powershell.exe') or 'powershell.exe'
                p=subprocess.run([exe,'-NoProfile','-ExecutionPolicy','Bypass','-File',str(script),'-InputPath',str(source),'-OutputPath',str(target)],capture_output=True,text=True,timeout=90)
                if p.returncode==0 and target.exists(): result=parse_docx(target.read_bytes(),filename)
                else: raise ValueError('Chưa thể đọc .doc. Cần Microsoft Word trên máy hoặc lưu tài liệu dưới dạng .docx.')
            else: raise ValueError('Không tìm thấy bộ chuyển .doc. Hãy lưu thành .docx.')
    elif ext=='.xls':
        with tempfile.TemporaryDirectory(prefix='xlsx_') as td:
            src=Path(td)/Path(filename).name; src.write_bytes(data); target=Path(td)/(src.stem+'.xlsx')
            script=ROOT/'convert_input.ps1'
            if script.exists():
                exe=shutil.which('powershell.exe') or 'powershell.exe'
                p=subprocess.run([exe,'-NoProfile','-ExecutionPolicy','Bypass','-File',str(script),'-InputPath',str(src),'-OutputPath',str(target)],capture_output=True,text=True,timeout=90)
                if p.returncode==0 and target.exists(): result=parse_xlsx(target.read_bytes(),filename)
                else: raise ValueError('Chưa thể đọc .xls. Cần Microsoft Excel trên máy hoặc lưu thành .xlsx.')
            else: raise ValueError('Không tìm thấy bộ chuyển .xls. Hãy lưu thành .xlsx.')
    else: raise ValueError('Định dạng chưa hỗ trợ.')
    result['sourceFile']=Path(filename).name
    result['prices']=read_prices()
    for it in result.get('items',[]):
        if not it.get('price'):
            key=price_key(result.get('project',''),it.get('name',''))
            old=result['prices'].get(key)
            if old is not None: it['price']=old; it['priceSource']='Đã lưu theo công trình + vật tư'
    return result

def price_key(project, item): return norm(project).strip()+'|'+norm(item).strip()

def create_output(data, path):
    wb=Workbook(); ws=wb.active; ws.title='Đề nghị thanh toán'
    navy='17324D'; blue='245B8F'; pale='EAF2F8'; line='B8C7D6'; gray='536273'
    thin=Side(style='thin',color=line)
    ws.sheet_view.showGridLines=False
    ws.merge_cells('A1:L1'); ws['A1']='CÔNG TY CỔ PHẦN XÂY DỰNG THIẾT BỊ THÁI AN'; ws['A1'].font=Font(name='Arial',size=13,bold=True,color=navy); ws['A1'].alignment=Alignment(horizontal='center')
    ws.merge_cells('A2:L2'); ws['A2']='ĐỀ NGHỊ THANH TOÁN'; ws['A2'].font=Font(name='Arial',size=16,bold=True,color='FFFFFF'); ws['A2'].fill=PatternFill('solid',fgColor=blue); ws['A2'].alignment=Alignment(horizontal='center')
    project=data.get('project',''); vendor=data.get('vendor',''); workdate=data.get('workDate','')
    labels=[('A4','Công trình'),('F4','Ngày làm'),('A5','Nhà cung cấp'),('F5','Ngày giao hàng'),('A6','Người đề nghị'),('F6','Bộ phận'),('A7','Lý do thanh toán'),('F7','Phương thức')]
    for cell,label in labels: ws[cell]=label; ws[cell].font=Font(bold=True,color=navy)
    def dmy(s):
        try: return datetime.strptime(s,'%Y-%m-%d').strftime('%d/%m/%Y')
        except Exception: return s
    ws.merge_cells('B4:E4'); ws['B4']=project; ws.merge_cells('G4:K4'); ws['G4']=dmy(workdate)
    ws.merge_cells('B5:E5'); ws['B5']=vendor; ws.merge_cells('G5:K5'); ws['G5']=dmy(data.get('deliveryDate',''))
    ws.merge_cells('B6:E6'); ws['B6']=data.get('requester',''); ws.merge_cells('G6:K6'); ws['G6']=data.get('department','')
    ws.merge_cells('B7:E7'); ws['B7']=data.get('reason','Thanh toán vật tư theo chứng từ đính kèm'); ws.merge_cells('G7:K7'); ws['G7']=data.get('paymentMethod','Chuyển khoản')
    headers=['STT','Tên hàng / Quy cách','Xuất xứ','Đơn vị tính','Số lượng','Đơn giá','Thành tiền','Thuế VAT','Tiền VAT','Tổng sau thuế','Giấy tờ kèm theo','Người nhận vật tư, thiết bị']
    for c,h in enumerate(headers,1):
        x=ws.cell(9,c,h); x.font=Font(bold=True,color='FFFFFF'); x.fill=PatternFill('solid',fgColor=navy); x.alignment=Alignment(horizontal='center',vertical='center',wrap_text=True); x.border=Border(top=thin,bottom=thin,left=thin,right=thin)
    items=data.get('items',[])
    for i,it in enumerate(items,1):
        r=9+i
        vals=[i,it.get('name',''),it.get('origin',''),it.get('unit',''),float(it.get('qty') or 0),float(it.get('price') or 0),f'=E{r}*F{r}',float(it.get('vat') if it.get('vat') is not None else 0.1),f'=G{r}*H{r}',f'=G{r}+I{r}',it.get('attachments',''),it.get('receiver','')]
        for c,v in enumerate(vals,1):
            x=ws.cell(r,c,v); x.border=Border(top=thin,bottom=thin,left=thin,right=thin); x.alignment=Alignment(vertical='center',wrap_text=(c in (2,3,11)))
        ws.cell(r,8).number_format='0%'
        for c in (6,7,9,10): ws.cell(r,c).number_format='#,##0'
    end=9+len(items); totalrow=end+2
    for row,label,formula in [(totalrow,'Cộng trước thuế',f'=SUM(G10:G{end})'),(totalrow+1,'Tổng tiền VAT',f'=SUM(I10:I{end})'),(totalrow+2,'Tổng cộng sau thuế',f'=SUM(J10:J{end})')]:
        ws.merge_cells(start_row=row,start_column=1,end_row=row,end_column=6); ws.cell(row,1,label).font=Font(bold=True,color=navy); ws.merge_cells(start_row=row,start_column=7,end_row=row,end_column=12); ws.cell(row,7,formula).number_format='#,##0'; ws.cell(row,7).font=Font(bold=True)
    bankrow=totalrow+4
    ws.cell(bankrow,1,'Người thụ hưởng').font=Font(bold=True,color=navy); ws.merge_cells(start_row=bankrow,start_column=2,end_row=bankrow,end_column=7); ws.cell(bankrow,2,data.get('beneficiary',vendor))
    ws.cell(bankrow+1,1,'Số tài khoản').font=Font(bold=True,color=navy); ws.merge_cells(start_row=bankrow+1,start_column=2,end_row=bankrow+1,end_column=7); ws.cell(bankrow+1,2,data.get('account',''))
    ws.cell(bankrow+2,1,'Ngân hàng').font=Font(bold=True,color=navy); ws.merge_cells(start_row=bankrow+2,start_column=2,end_row=bankrow+2,end_column=7); ws.cell(bankrow+2,2,data.get('bank',''))
    sig=bankrow+5
    for start,endc,txt in [(1,3,'Người đề nghị'),(4,6,'Bộ phận kỹ thuật'),(7,9,'Kế toán trưởng'),(10,12,'Giám đốc')]:
        ws.merge_cells(start_row=sig,start_column=start,end_row=sig,end_column=endc); ws.cell(sig,start,txt).font=Font(bold=True,color=navy); ws.cell(sig,start).alignment=Alignment(horizontal='center')
        ws.merge_cells(start_row=sig+4,start_column=start,end_row=sig+4,end_column=endc); ws.cell(sig+4,start,data.get('requester','') if start==1 else '').alignment=Alignment(horizontal='center')
    widths=[7,25,14,12,18,16,16,15,15,16,15,15]
    for i,w in enumerate(widths,1): ws.column_dimensions[get_column_letter(i)].width=w
    ws.row_dimensions[2].height=30; ws.row_dimensions[9].height=32
    for r in range(10,end+1): ws.row_dimensions[r].height=27
    for row in ws.iter_rows(min_row=1,max_row=sig+4,min_col=1,max_col=12):
        for c in row:
            if c.value is not None and c.font.name is None: c.font=Font(name='Arial',size=10,color=gray)
    ws.freeze_panes='A10'; ws.sheet_properties.pageSetUpPr.fitToPage=True; ws.page_setup.orientation=data.get('orientation','landscape'); ws.page_setup.paperSize=ws.PAPERSIZE_A4; ws.page_setup.fitToWidth=1; ws.page_setup.fitToHeight=0
    ws.print_area=f'A1:L{sig+4}'
    wb.calculation.fullCalcOnLoad=True; wb.calculation.forceFullCalc=True; wb.calculation.calcMode='auto'
    wb.save(path)

def convert_xls(xlsx, xls):
    ps=ROOT/'convert_xls.ps1'
    if not ps.exists(): raise RuntimeError('Không có bộ chuyển định dạng .xls.')
    exe=shutil.which('powershell.exe') or shutil.which('pwsh') or 'powershell.exe'
    p=subprocess.run([exe,'-NoProfile','-ExecutionPolicy','Bypass','-File',str(ps),'-InputPath',str(xlsx),'-OutputPath',str(xls)],capture_output=True,text=True,timeout=90)
    if p.returncode or not Path(xls).exists(): raise RuntimeError((p.stderr or p.stdout or 'Cần cài Microsoft Excel trên máy để tạo bản .xls.').strip())

def get_form_data(raw):
    msg=BytesParser(policy=default).parsebytes(b'Content-Type: '+raw[0]+b'\r\nMIME-Version: 1.0\r\n\r\n'+raw[1])
    fields={}; upload=None
    for part in msg.iter_parts():
        name=part.get_param('name',header='content-disposition')
        if not name: continue
        payload=part.get_payload(decode=True) or b''
        fn=part.get_filename()
        if fn: upload=(fn,payload)
        else: fields[name]=payload.decode('utf-8','replace')
    return fields,upload

class Handler(BaseHTTPRequestHandler):
    def log_message(self, fmt, *args): print('%s - %s' % (self.address_string(), fmt%args))
    def send_json(self, obj, status=200):
        b=json.dumps(obj,ensure_ascii=False).encode('utf-8'); self.send_response(status); self.send_header('Content-Type','application/json; charset=utf-8'); self.send_header('Content-Length',str(len(b))); self.end_headers(); self.wfile.write(b)
    def do_GET(self):
        if urlparse(self.path).path in ('/','/index.html'):
            b=(STATIC/'index.html').read_bytes(); self.send_response(200); self.send_header('Content-Type','text/html; charset=utf-8'); self.send_header('Content-Length',str(len(b))); self.end_headers(); self.wfile.write(b); return
        self.send_error(404)
    def do_POST(self):
        path=urlparse(self.path).path; body=self.rfile.read(int(self.headers.get('Content-Length','0')))
        try:
            if path=='/api/stop':
                self.send_json({'ok':True,'message':'Đã dừng app.'})
                Thread(target=self.server.shutdown,daemon=True).start(); return
            if path=='/api/parse':
                fields,up=get_form_data((self.headers.get('Content-Type','').encode(),body))
                if not up: raise ValueError('Chưa chọn file.')
                obj=parse_upload(up[0],up[1]); self.send_json(obj); return
            if path=='/api/prices':
                data=json.loads(body.decode('utf-8')); PRICES=read_prices(); project=data.get('project','')
                for it in data.get('items',[]):
                    if it.get('name') and it.get('price') is not None: PRICES[price_key(project,it['name'])]=float(it['price'])
                PRICE_DB.write_text(json.dumps(PRICES,ensure_ascii=False,indent=2),'utf-8'); self.send_json({'ok':True}); return
            if path=='/api/export':
                data=json.loads(body.decode('utf-8')); date=data.get('workDate') or datetime.now().strftime('%Y-%m-%d')
                try: dt=datetime.strptime(date,'%Y-%m-%d')
                except ValueError: dt=datetime.now()
                base=clean_name(dt.strftime('%Y.%m.%d')+' '+data.get('project','Chua ro cong trinh')+' '+data.get('vendor','Chua ro nha cung cap'))
                with tempfile.TemporaryDirectory(prefix='lap_phieu_') as td:
                    td=Path(td); xp=td/(base+'.xlsx'); lp=td/(base+'.xls'); zp=td/(base+'.zip')
                    create_output(data,xp); convert_xls(xp,lp)
                    with ZipFile(zp,'w',ZIP_DEFLATED) as z: z.write(xp,xp.name); z.write(lp,lp.name)
                    blob=zp.read_bytes()
                ascii_name=re.sub(r'[^A-Za-z0-9._-]+','_',base)+'.zip'
                utf8_name=quote(base+'.zip')
                self.send_response(200); self.send_header('Content-Type','application/zip'); self.send_header('Content-Disposition',f'attachment; filename="{ascii_name}"; filename*=UTF-8\'\'{utf8_name}'); self.send_header('Content-Length',str(len(blob))); self.end_headers(); self.wfile.write(blob); return
            self.send_error(404)
        except Exception as e:
            self.send_json({'error':str(e)},400)

if __name__=='__main__':
    print(f'Webapp đã sẵn sàng: http://127.0.0.1:{PORT}')
    print('Dữ liệu và bảng giá được lưu trên máy này.')
    ThreadingHTTPServer(('127.0.0.1',PORT),Handler).serve_forever()
