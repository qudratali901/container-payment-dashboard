import openpyxl
import re
import datetime
import pandas as pd

file_path = "/Users/lapteck/Desktop/Container/Container Payment List  (8).xlsx"

def clean_vendor_name(name):
    if not name:
        return ""
    name_str = str(name).strip().replace('\xa0', ' ')
    name_str = re.sub(r'\s+', ' ', name_str)
    name_lower = name_str.lower()
    if 'skyline' in name_lower:
        return 'Shenzhen Skyline Packaging Co., Ltd'
    elif 'simply' in name_lower:
        return 'Simply Packaging Sdn. Bhd.'
    elif 'boyeezon' in name_lower:
        return 'Zhuhai Boyeezon Technology Co., Ltd'
    elif 'sanling' in name_lower:
        if 'zhejiang' in name_lower:
            return 'Zhejiang Sanling New Material Co., Ltd'
        else:
            return 'Pujiang Sanling Plastics Co., Ltd'
    elif 'chengfeng' in name_lower:
        return "Ji'an Qingyuan District Chengfeng Packaging Products Co., Ltd"
    elif 'fangda' in name_lower:
        return 'Fangda Packaging Co., Ltd'
    elif 'zhiteng' in name_lower:
        return 'Dongguan Zhiteng Plastic Product Co., Ltd'
    elif 'guanhong' in name_lower:
        return 'Dongguan Guanhong Packing Industry Co., Ltd'
    elif 'rudder' in name_lower:
        return 'Rudder (Xiamen) Industrial Co., Ltd'
    elif 'dencky' in name_lower:
        return 'Dencky International Co., Limited'
    elif 'maya' in name_lower:
        return 'Maya Plastick'
    return name_str

def parse_date(val):
    if val is None:
        return None
    if isinstance(val, datetime.datetime):
        return val.date()
    if isinstance(val, (int, float)):
        try:
            return (datetime.datetime(1899, 12, 30) + datetime.timedelta(days=val)).date()
        except:
            return None
    val_str = str(val).strip()
    if 'drive.google.com' in val_str or not val_str or val_str.upper() in ['N/A', 'TBD', 'PENDING']:
        return None
    for fmt in ('%Y-%m-%d %H:%M:%S', '%Y-%m-%d', '%m/%d/%Y', '%m/%d/%y'):
        try:
            return datetime.datetime.strptime(val_str, fmt).date()
        except ValueError:
            continue
    return None

def clean_numeric(val):
    if val is None:
        return 0.0
    if isinstance(val, (int, float)):
        return float(val)
    if isinstance(val, str):
        if val.startswith('='):
            # Evaluate simple formula values or extract numbers
            val_clean = re.sub(r'[^0-9.*/+-]', '', val)
            # Evaluate basic math safely
            try:
                # We can strip non-math and eval if simple
                return float(eval(val_clean.lstrip('=')))
            except:
                # regex extract numeric
                nums = re.findall(r'[-+]?\d*\.\d+|\d+', val)
                if nums:
                    return float(nums[-1])
        else:
            val_clean = re.sub(r'[^0-9.-]', '', val)
            try:
                return float(val_clean)
            except:
                return 0.0
    return 0.0

def export_clean_sheet():
    wb = openpyxl.load_workbook(file_path, data_only=True)
    wb_formulas = openpyxl.load_workbook(file_path, data_only=False)
    
    # Read pricing lookup
    price_lookup = {}
    
    def scan_pricing(sheet_name):
        if sheet_name not in wb.sheetnames:
            return
        ws = wb[sheet_name]
        headers = [str(ws.cell(row=1, column=c).value).strip().lower() for c in range(1, ws.max_column + 1)]
        
        c_idx = None
        val_idx = None
        a_idx = None
        
        for idx, h in enumerate(headers, 1):
            if 'container' in h:
                c_idx = idx
            if 'total dollar' in h or 'value' in h or 'dollar value' in h:
                val_idx = idx
            if 'a invoice' in h:
                a_idx = idx
                
        if c_idx is None:
            return
            
        for r in range(2, ws.max_row + 1):
            c_val = ws.cell(row=r, column=c_idx).value
            if not c_val:
                continue
            container = str(c_val).strip()
            
            total_val = clean_numeric(ws.cell(row=r, column=val_idx).value) if val_idx else 0.0
            a_val = clean_numeric(ws.cell(row=r, column=a_idx).value) if a_idx else 0.0
            
            if total_val > 0:
                price_lookup[container] = {'total_val': total_val, 'a_val': a_val}

    scan_pricing('Payments')
    scan_pricing('Paid')
    scan_pricing('Skyline Terms')
    scan_pricing('Skyline Paid')

    consolidated_records = []
    
    # 1. Status Sheet
    ws_status = wb['Status']
    for r in range(2, ws_status.max_row + 1):
        container = ws_status.cell(row=r, column=3).value
        if not container:
            continue
        container = str(container).strip()
        vendor = clean_vendor_name(ws_status.cell(row=r, column=6).value)
        eta = parse_date(ws_status.cell(row=r, column=8).value)
        pricing = price_lookup.get(container, {'total_val': 0.0, 'a_val': 0.0})
        
        consolidated_records.append({
            'Container Number': container,
            'Flex / FARQX ID': str(ws_status.cell(row=r, column=4).value or '').strip(),
            'Invoice Number': str(ws_status.cell(row=r, column=5).value or '').strip(),
            'Vendor': vendor,
            'ETA': eta,
            'LFD': parse_date(ws_status.cell(row=r, column=7).value),
            'Empty Return': None,
            'Total Dollar Value': pricing['total_val'],
            'A Invoice': pricing['a_val'],
            'Paid With (A)': '',
            'Date Paid (A)': None,
            'B Invoice (B-1)': 0.0,
            'Paid With (B-1)': '',
            'Date Paid (B-1)': None,
            'Terms Invoice (B-2)': 0.0,
            'Terms Due Date': None,
            'Paid With (B-2)': '',
            'Date Paid (B-2)': None,
            'Total Overdue Days': 0,
            'Pipeline Stage': 'Arriving'
        })

    # 2. Payments Sheet
    ws_payments = wb['Payments']
    for r in range(2, ws_payments.max_row + 1):
        container = ws_payments.cell(row=r, column=1).value
        if not container:
            continue
        container = str(container).strip()
        vendor = clean_vendor_name(ws_payments.cell(row=r, column=5).value)
        
        # Check if already added
        rec = next((c for c in consolidated_records if c['Container Number'] == container), None)
        if not rec:
            rec = {'Container Number': container}
            consolidated_records.append(rec)
            
        rec['Flex / FARQX ID'] = str(ws_payments.cell(row=r, column=3).value or rec.get('Flex / FARQX ID') or '').strip()
        rec['Invoice Number'] = str(ws_payments.cell(row=r, column=4).value or rec.get('Invoice Number') or '').strip()
        rec['Vendor'] = vendor
        rec['ETA'] = parse_date(ws_payments.cell(row=r, column=7).value) or rec.get('ETA')
        rec['LFD'] = parse_date(ws_payments.cell(row=r, column=8).value) or rec.get('LFD')
        rec['Empty Return'] = parse_date(ws_payments.cell(row=r, column=9).value)
        rec['Total Dollar Value'] = clean_numeric(ws_payments.cell(row=r, column=13).value)
        rec['A Invoice'] = clean_numeric(ws_payments.cell(row=r, column=14).value)
        
        # splits
        rem = rec['Total Dollar Value'] - rec['A Invoice']
        if vendor == 'Shenzhen Skyline Packaging Co., Ltd':
            rec['B Invoice (B-1)'] = rem * (4/7)
            rec['Terms Invoice (B-2)'] = rem * (3/7)
        else:
            rec['B Invoice (B-1)'] = clean_numeric(ws_payments.cell(row=r, column=16).value)
            rec['Terms Invoice (B-2)'] = clean_numeric(ws_payments.cell(row=r, column=17).value)
            
        rec['Pipeline Stage'] = 'Pending Payment'

    # 3. Paid Sheet (with Column Realignment)
    ws_paid = wb['Paid']
    ws_paid_f = wb_formulas['Paid']
    for r in range(2, ws_paid.max_row + 1):
        container = ws_paid.cell(row=r, column=1).value
        if not container:
            continue
        container = str(container).strip()
        vendor = clean_vendor_name(ws_paid.cell(row=r, column=4).value)
        
        # Check shifting
        col_o_val = ws_paid.cell(row=r, column=15).value
        col_o_formula = ws_paid_f.cell(row=r, column=15).value
        col_q_val = ws_paid.cell(row=r, column=17).value
        
        is_shifted = False
        if vendor == 'Shenzhen Skyline Packaging Co., Ltd':
            if (isinstance(col_o_formula, str) and '4/7' in col_o_formula) or (isinstance(col_o_val, (int, float)) and col_o_val > 1000 and isinstance(col_q_val, datetime.datetime)):
                is_shifted = True
                
        rec = next((c for c in consolidated_records if c['Container Number'] == container), None)
        if not rec:
            rec = {'Container Number': container}
            consolidated_records.append(rec)
            
        rec['Flex / FARQX ID'] = str(ws_paid.cell(row=r, column=2).value or rec.get('Flex / FARQX ID') or '').strip()
        rec['Invoice Number'] = str(ws_paid.cell(row=r, column=3).value or rec.get('Invoice Number') or '').strip()
        rec['Vendor'] = vendor
        rec['ETA'] = parse_date(ws_paid.cell(row=r, column=6).value) or rec.get('ETA')
        rec['LFD'] = parse_date(ws_paid.cell(row=r, column=7).value) or rec.get('LFD')
        rec['Empty Return'] = parse_date(ws_paid.cell(row=r, column=8).value) or rec.get('Empty Return')
        rec['Total Dollar Value'] = clean_numeric(ws_paid.cell(row=r, column=12).value)
        rec['A Invoice'] = clean_numeric(ws_paid.cell(row=r, column=13).value)
        rec['Paid With (A)'] = str(ws_paid.cell(row=r, column=14).value or '').strip()
        
        if is_shifted:
            rec['Date Paid (A)'] = None
            rec['B Invoice (B-1)'] = clean_numeric(col_o_val)
            rec['Paid With (B-1)'] = str(ws_paid.cell(row=r, column=16).value or '').strip()
            rec['Date Paid (B-1)'] = parse_date(ws_paid.cell(row=r, column=17).value)
            rec['Terms Invoice (B-2)'] = clean_numeric(ws_paid.cell(row=r, column=18).value)
            rec['Terms Due Date'] = parse_date(ws_paid.cell(row=r, column=19).value)
            rec['Paid With (B-2)'] = str(ws_paid.cell(row=r, column=20).value or '').strip()
            rec['Date Paid (B-2)'] = parse_date(ws_paid.cell(row=r, column=21).value)
        else:
            rec['Date Paid (A)'] = parse_date(ws_paid.cell(row=r, column=15).value)
            rec['B Invoice (B-1)'] = clean_numeric(ws_paid.cell(row=r, column=16).value)
            rec['Paid With (B-1)'] = str(ws_paid.cell(row=r, column=17).value or '').strip()
            rec['Date Paid (B-1)'] = parse_date(ws_paid.cell(row=r, column=18).value)
            rec['Terms Invoice (B-2)'] = clean_numeric(ws_paid.cell(row=r, column=19).value)
            rec['Terms Due Date'] = parse_date(ws_paid.cell(row=r, column=22).value)
            rec['Paid With (B-2)'] = str(ws_paid.cell(row=r, column=21).value or '').strip()
            rec['Date Paid (B-2)'] = parse_date(ws_paid.cell(row=r, column=22).value)

        # Recalculate overdue days
        if rec['LFD'] and rec['Empty Return']:
            rec['Total Overdue Days'] = max(0, (rec['Empty Return'] - rec['LFD']).days)
        else:
            rec['Total Overdue Days'] = 0
            
        rec['Pipeline Stage'] = 'Paid'

    # Export using pandas
    df = pd.DataFrame(consolidated_records)
    
    # Reorder columns
    columns_order = [
        'Pipeline Stage', 'Container Number', 'Flex / FARQX ID', 'Invoice Number', 'Vendor',
        'ETA', 'LFD', 'Empty Return', 'Total Dollar Value', 'A Invoice', 'Paid With (A)',
        'Date Paid (A)', 'B Invoice (B-1)', 'Paid With (B-1)', 'Date Paid (B-1)',
        'Terms Invoice (B-2)', 'Terms Due Date', 'Paid With (B-2)', 'Date Paid (B-2)',
        'Total Overdue Days'
    ]
    df = df[columns_order]
    
    output_path = "/Users/lapteck/Desktop/Container/Cleaned_Container_Ledger.xlsx"
    df.to_excel(output_path, index=False)
    print(f"Cleaned spreadsheet successfully exported to: {output_path}")

if __name__ == '__main__':
    export_clean_sheet()
