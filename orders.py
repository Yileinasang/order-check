"""OrderCheck • Local order review for one-row-per-order exports."""
import csv
import re
import sys
from collections import defaultdict
from datetime import date, datetime
from decimal import Decimal
from pathlib import Path
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

FIELDS = ['Order ID', 'Date', 'Customer', 'Amount']
BASE = Path(__file__).resolve().parent

def demo():
    path = BASE / 'sample.csv'
    with path.open('x', encoding='utf-8-sig', newline='') as f:
        out = csv.writer(f)
        out.writerow(FIELDS)
        for i in range(1, 501):
            row = [f' ord-{i:04} ', f'2026/11/{1+i%28:02}', 
                   ['Maple   Books','Harbor   Press','North   Studio'][i%3],
                   f'USD {i*13.5:,.2f}']
            if i%50 == 0:
                row[3] = 'TBD'
            if i%100 == 1:
                row[1] = '2026/11/31'
            out.writerow(row)
            if i%20 == 2:
                out.writerow(row)
            if i%100 == 3:
                out.writerow(row[:3]+['$99.00'])
    return path

def read_rows(path):
    if path.suffix.lower()=='.csv':
        with path.open(encoding='utf-8-sig',newline='') as f:
            yield from csv.reader(f, strict=True)
    elif path.suffix.lower()=='.xlsx':
        book=load_workbook(path,read_only=True)
        try:
            for row in book.worksheets[0].rows:
                if any(c.data_type=='f' for c in row):
                    raise ValueError('Paste formulas as values before importing.')
                yield [c.value for c in row]
        finally:
            book.close()
    else:
        raise ValueError('Choose a CSV or XLSX file.')

def normalize(row):
    key, day, name, amount = row
    problems=[]
    key=key.strip().upper()
    if not key:
        problems.append('Missing ID')
    name=' '.join(name.split())
    if not name:
        problems.append('Missing customer')
    try:
        day=datetime.strptime(day.replace('/','-'),'%Y-%m-%d').date()
    except ValueError:
        problems.append('Invalid date')
    match=re.fullmatch(r'(?:USD *|\$)?([0-9]{1,12}|[0-9]{1,3}(?:,[0-9]{3}){1,3})(?:\.([0-9]{1,2}))?',amount.strip(),re.I)
    if match:
        amount=Decimal(match[1].replace(',','')+'.'+(match[2] or '00'))
    else:
        problems.append('Invalid amount')
    return (key, day, name, amount), problems

def classify(rows):
    header=[str(x).strip() for x in next(rows,[])]
    if sorted(header)!=sorted(FIELDS):
        raise ValueError('Expected exactly these headers: '+', '.join(FIELDS))
    groups=defaultdict(list)
    for n, cells in enumerate(rows,2):
        if all(c is None or not str(c).strip() for c in cells):
            continue
        if len(cells)!=4:
            raise ValueError(f'Check field count at record {n}')
        def display(x):
            if isinstance(x,datetime) and x.time()==datetime.min.time():
                return x.date().isoformat()
            return '' if x is None else str(x)
        raw=[display(cells[header.index(h)]) for h in FIELDS]
        clean,issues=normalize(raw)
        groups[clean[0]].append((n,raw,clean,issues))
    accepted,review=[],[]
    for key,group in groups.items():
        conflict=bool(key) and len({item[2] for item in group})>1
        for i,(n,raw,clean,issues) in enumerate(group):
            if conflict:
                issues.append('Conflicting ID')
            if not issues and i:
                issues.append(f'Duplicate of row {group[0][0]}')
            if issues:
                review.append([n,*raw,' / '.join(issues)])
            else:
                accepted.append([n,*clean])
    if not accepted and not review:
        raise ValueError('No data rows found.')
    return accepted,sorted(review)

def run(path):
    good,bad=classify(read_rows(path))
    book=Workbook()
    book.remove(book.active)
    def sheet(title,headers,rows,widths,color):
        ws=book.create_sheet(title)
        ws.sheet_view.showGridLines=False
        ws.sheet_properties.tabColor=color
        ws.freeze_panes='B2'
        for i,width in enumerate(widths,1):
            ws.column_dimensions[get_column_letter(i)].width=width
        for i,row in enumerate([headers]+rows,1):
            ws.row_dimensions[i].height=24 if i==1 else 19
            for j,val in enumerate(row,1):
                cell=ws.cell(i,j,val)
                if isinstance(val,str):
                    cell.data_type='s'
                cell.font=Font(name='Calibri',size=11,bold=i==1,color='FFFFFF' if i==1 else '173345')
                cell.fill=PatternFill('solid',fgColor=color if i==1 else ('EFF5F7' if i%2==0 else 'FFFFFF'))
                if isinstance(val,Decimal):
                    cell.number_format='"$"#,##0.00'
                if isinstance(val,date):
                    cell.number_format='yyyy-mm-dd'
        ws.auto_filter.ref=ws.dimensions
    sheet('Accepted',['Source row',*FIELDS],good,[16,22,20,32,22],'09695C')
    sheet('Review',['Source row',*FIELDS,'Reason'],bad,[16,22,23,32,22,55],'994322')
    target=path.with_name(path.stem+'_checked_'+datetime.now().strftime('%Y%m%d_%H%M%S_%f')+'.xlsx')
    with target.open('xb') as f:
        book.save(f)
    return target, f'{len(good)} accepted  |  {len(bad)} for review'

if __name__=='__main__':
    if len(sys.argv)>1:
        print(*run(demo() if sys.argv[1]=='--demo' and not (BASE/'sample.csv').exists() else
                   BASE/'sample.csv' if sys.argv[1]=='--demo' else Path(sys.argv[1])))
    else:
        from tkinter import Tk, Button, Label, filedialog, messagebox
        root=Tk()
        root.title('OrderCheck')
        def process(sample=False):
            try:
                if sample:
                    file=BASE/'sample.csv'
                    if not file.exists():
                        demo()
                else:
                    file=filedialog.askopenfilename(filetypes=[('Order files','*.xlsx *.csv')])
                    if not file:
                        return
                dest,info=run(Path(file))
                messagebox.showinfo('OrderCheck',info+'\n\nSaved to '+str(dest))
            except Exception as error:
                messagebox.showerror('Check the input file',str(error))
        Label(root,text='OrderCheck',font=('Segoe UI',21,'bold'),fg='#09695C').pack(pady=16)
        Label(root,text='Order ID   /   Date   /   Customer   /   Amount').pack(padx=40)
        Button(root,text='Choose Excel or CSV',command=process,width=25).pack(pady=12)
        Button(root,text='Run sample',command=lambda:process(True),width=25).pack(pady=(0,24))
        root.mainloop()
