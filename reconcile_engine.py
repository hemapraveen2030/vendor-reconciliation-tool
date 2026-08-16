import io
import re
from datetime import datetime
import pandas as pd
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

# Flexible synonym mapping for various accounting softwares (Tally, SAP, Zoho, QuickBooks, etc.)
COLUMN_PATTERNS = {
    'date': ['date', 'txn date', 'posting date', 'doc date', 'voucher date', 'dt'],
    'particulars': ['particulars', 'description', 'narrative', 'details', 'account', 'text', 'trans'],
    'vch_no': ['vch no', 'voucher no', 'invoice', 'ref no', 'document no', 'bill no', 'inv no', 'vch'],
    'vch_type': ['vch type', 'voucher type', 'doc type', 'type'],
    'debit': ['debit', 'dr', 'dr amount', 'debit (inr)', 'debit amount', 'withdrawal'],
    'credit': ['credit', 'cr', 'cr amount', 'credit (inr)', 'credit amount', 'deposit']
}

def clean_invoice_number(inv_str):
    if not inv_str:
        return ""
    return re.sub(r'[\s]+', '', str(inv_str)).upper()

def extract_standardized_vendor_data(vendor_file_bytes):
    """
    Dynamically detects header row and normalizes vendor columns
    regardless of whether it is exported from Tally, Zoho, SAP, etc.
    """
    wb = openpyxl.load_workbook(io.BytesIO(vendor_file_bytes), data_only=True)
    ws = wb.active
    
    # Try to grab vendor name from top rows
    vendor_name = "VENDOR"
    for r in range(1, 6):
        val = ws.cell(row=r, column=1).value
        if val and isinstance(val, str) and len(val.strip()) > 3:
            vendor_name = val.strip()
            break

    # Scan first 35 rows to locate table header row
    header_row_idx = None
    for r in range(1, min(36, ws.max_row + 1)):
        row_values = [str(ws.cell(row=r, column=c).value).lower() for c in range(1, ws.max_column + 1) if ws.cell(row=r, column=c).value is not None]
        row_str = " ".join(row_values)
        if 'date' in row_str and ('particular' in row_str or 'debit' in row_str or 'credit' in row_str or 'amount' in row_str):
            header_row_idx = r
            break
            
    if header_row_idx is None:
        header_row_idx = 1 # Fallback to top row

    # Map column headers to standard fields
    col_map = {}
    for c in range(1, ws.max_column + 1):
        raw_val = ws.cell(row=header_row_idx, column=c).value
        if raw_val:
            cleaned_col = str(raw_val).strip().lower()
            for field, synonyms in COLUMN_PATTERNS.items():
                if any(syn in cleaned_col for syn in synonyms):
                    if field not in col_map: # Take first best match
                        col_map[field] = c
                    break

    # Extract transaction rows
    records = []
    for r in range(header_row_idx + 1, ws.max_row + 1):
        dt_val = ws.cell(row=r, column=col_map.get('date', 1)).value if 'date' in col_map else None
        if dt_val is None:
            continue
            
        part_val = ws.cell(row=r, column=col_map.get('particulars', 2)).value if 'particulars' in col_map else ''
        vch_t = ws.cell(row=r, column=col_map.get('vch_type', 4)).value if 'vch_type' in col_map else ''
        vch_n = ws.cell(row=r, column=col_map.get('vch_no', 5)).value if 'vch_no' in col_map else ''
        
        dr_val = ws.cell(row=r, column=col_map.get('debit', 6)).value if 'debit' in col_map else 0
        cr_val = ws.cell(row=r, column=col_map.get('credit', 7)).value if 'credit' in col_map else 0
        
        try:
            dr_float = float(dr_val or 0)
        except (ValueError, TypeError):
            dr_float = 0.0
            
        try:
            cr_float = float(cr_val or 0)
        except (ValueError, TypeError):
            cr_float = 0.0

        if dr_float == 0 and cr_float == 0:
            continue

        records.append({
            'date': dt_val,
            'to_by': 'To' if dr_float > 0 else 'By',
            'particulars': str(part_val) if part_val else '',
            'vch_type': str(vch_t) if vch_t else '',
            'vch_no': str(vch_n).strip() if vch_n else '',
            'debit': dr_float,
            'credit': cr_float
        })

    return vendor_name, records

def build_reconciliation_workbook(vendor_file_bytes, scania_soa_bytes):
    # 1. Parse Vendor Ledger (Adaptive)
    vendor_name, v_rows = extract_standardized_vendor_data(vendor_file_bytes)

    # 2. Parse Scania SOA Data
    wb_s = openpyxl.load_workbook(io.BytesIO(scania_soa_bytes), data_only=True)
    ws_s = wb_s.active
    s_rows = []
    for r in range(2, ws_s.max_row + 1):
        voucher = ws_s.cell(row=r, column=1).value
        if not voucher:
            continue
        s_date = ws_s.cell(row=r, column=2).value
        invoice = ws_s.cell(row=r, column=3).value
        doc_date = ws_s.cell(row=r, column=4).value
        due_date = ws_s.cell(row=r, column=5).value
        text = ws_s.cell(row=r, column=6).value
        amt = float(ws_s.cell(row=r, column=7).value or 0)
        bal = float(ws_s.cell(row=r, column=8).value or 0)
        settle_vch = ws_s.cell(row=r, column=9).value
        branch = ws_s.cell(row=r, column=10).value
        resp = ws_s.cell(row=r, column=11).value
        cur = ws_s.cell(row=r, column=12).value
        acc = ws_s.cell(row=r, column=13).value
        name = ws_s.cell(row=r, column=14).value
        
        s_rows.append({
            'voucher': voucher, 'date': s_date, 'invoice': str(invoice).strip() if invoice else '',
            'doc_date': doc_date, 'due_date': due_date, 'text': text, 'amt': amt,
            'bal': bal, 'settle_vch': settle_vch, 'branch': branch, 'resp': resp,
            'cur': cur, 'acc': acc, 'name': name
        })

    # 3. Create Workbook
    wb_out = openpyxl.Workbook()
    
    ws_reco = wb_out.active
    ws_reco.title = "Reco"
    ws_working = wb_out.create_sheet(title="Working")
    vendor_tab_title = f" {vendor_name}"[:31]
    ws_vendor_tab = wb_out.create_sheet(title=vendor_tab_title)
    ws_scania_tab = wb_out.create_sheet(title="Scania India SOA")

    font_bold = Font(bold=True)

    # --- POPULATE VENDOR TAB ---
    headers_v = ['Date', 'Particulars', '', 'Vch Type', 'Vch No.', 'Debit', 'Credit', 'Amount (₹)', 'Balance (₹)', 'As per Scania', 'Diff']
    ws_vendor_tab.append(headers_v)
    for col_idx in range(1, 12):
        ws_vendor_tab.cell(row=1, column=col_idx).font = font_bold

    tds_entries = []
    for idx, row in enumerate(v_rows, start=2):
        amt_val = row['debit'] if row['debit'] > 0 else -row['credit']
        scania_equiv = 0
        
        if row['debit'] > 0:
            match = [s for s in s_rows if clean_invoice_number(s['invoice']) == clean_invoice_number(row['vch_no'])]
            if match:
                scania_equiv = match[0]['amt']
        elif any(k in str(row['particulars']).upper() for k in ['BANK', 'ICICI', 'HDFC', 'SBI', 'AXIS', 'NEFT', 'RTGS']):
            match = [s for s in s_rows if abs(s['amt'] - row['credit']) < 0.01 and s['amt'] > 0]
            if match:
                scania_equiv = match[0]['amt']
        elif 'TDS' in str(row['particulars']).upper():
            tds_entries.append(row)

        bal_formula = f"=H2" if idx == 2 else f"=I{idx-1}+H{idx}"
        diff_formula = f"=H{idx}+J{idx}" if scania_equiv != 0 else (f"=H{idx}+I{idx-1}" if idx == 4 else f"=I{idx-1}+H{idx}")

        ws_vendor_tab.cell(row=idx, column=1, value=row['date'])
        ws_vendor_tab.cell(row=idx, column=2, value=row['to_by'])
        ws_vendor_tab.cell(row=idx, column=3, value=row['particulars'])
        ws_vendor_tab.cell(row=idx, column=4, value=row['vch_type'])
        ws_vendor_tab.cell(row=idx, column=5, value=row['vch_no'])
        if row['debit'] > 0:
            ws_vendor_tab.cell(row=idx, column=6, value=row['debit'])
        if row['credit'] > 0:
            ws_vendor_tab.cell(row=idx, column=7, value=row['credit'])
        ws_vendor_tab.cell(row=idx, column=8, value=amt_val)
        ws_vendor_tab.cell(row=idx, column=9, value=bal_formula)
        ws_vendor_tab.cell(row=idx, column=10, value=scania_equiv)
        ws_vendor_tab.cell(row=idx, column=11, value=diff_formula)

    last_v_row = max(len(v_rows) + 1, 2)
    sum_v_row = last_v_row + 2
    ws_vendor_tab.cell(row=sum_v_row, column=1, value=sum(r['debit'] for r in v_rows))
    ws_vendor_tab.cell(row=sum_v_row, column=7, value=sum(r['credit'] for r in v_rows))
    ws_vendor_tab.cell(row=sum_v_row, column=8, value=f"=SUM(H2:H{last_v_row})")
    ws_vendor_tab.cell(row=sum_v_row, column=10, value=f"=SUM(J2:J{last_v_row})")
    ws_vendor_tab.cell(row=sum_v_row, column=11, value=f"=SUM(K2:K{sum_v_row-1})")

    # --- POPULATE SCANIA SOA TAB ---
    headers_s = ['Document date', 'Due date', 'Transaction text', 'Amount currency', 'Balance', 'Last settlement voucher', 'Branch', 'Resp centre', 'Currency', 'Vendor account', 'Vendor Name', 'As per Vendor', 'Diff']
    ws_scania_tab.append(headers_s)
    for col_idx in range(1, 14):
        ws_scania_tab.cell(row=1, column=col_idx).font = font_bold

    for idx, s in enumerate(s_rows, start=2):
        ws_scania_tab.cell(row=idx, column=1, value=s['doc_date'])
        ws_scania_tab.cell(row=idx, column=2, value=s['due_date'])
        ws_scania_tab.cell(row=idx, column=3, value=s['text'])
        ws_scania_tab.cell(row=idx, column=4, value=s['amt'])
        ws_scania_tab.cell(row=idx, column=5, value=s['bal'])
        ws_scania_tab.cell(row=idx, column=6, value=s['settle_vch'])
        ws_scania_tab.cell(row=idx, column=7, value=s['branch'])
        ws_scania_tab.cell(row=idx, column=8, value=s['resp'])
        ws_scania_tab.cell(row=idx, column=9, value=s['cur'])
        ws_scania_tab.cell(row=idx, column=10, value=s['acc'])
        ws_scania_tab.cell(row=idx, column=11, value=s['name'])

        if s['amt'] < 0:
            v_match = [r for r in v_rows if clean_invoice_number(r['vch_no']) == clean_invoice_number(s['invoice'])]
            vendor_val = v_match[0]['debit'] if v_match else 0
        else:
            vendor_val = -s['amt'] - (tds_entries[0]['credit'] if tds_entries else 0)
        
        ws_scania_tab.cell(row=idx, column=12, value=vendor_val)
        ws_scania_tab.cell(row=idx, column=13, value=f"=D{idx}+L{idx}")

    last_s_row = max(len(s_rows) + 1, 2)
    total_s_row = last_s_row + 1
    ws_scania_tab.cell(row=total_s_row, column=1, value="Total").font = font_bold
    ws_scania_tab.cell(row=total_s_row, column=4, value=f"=SUM(D2:D{last_s_row})")
    ws_scania_tab.cell(row=total_s_row, column=12, value=f"=SUM(L2:L{last_s_row})")
    ws_scania_tab.cell(row=total_s_row, column=13, value=f"=SUM(M2:M{last_s_row})")

    # --- POPULATE WORKING TAB ---
    ws_working.cell(row=2, column=2, value="Booked only in Scania India").font = font_bold
    ws_working.append(['Voucher', 'Date', 'Invoice', 'Date', 'Amount currency', 'Text'])
    
    for s in s_rows:
        if s['amt'] < 0:
            v_match = [r for r in v_rows if clean_invoice_number(r['vch_no']) == clean_invoice_number(s['invoice'])]
            if v_match:
                tds_calc = v_match[0]['debit'] - abs(s['amt'])
                ws_working.append([s['voucher'], s['doc_date'], s['invoice'], s['date'], tds_calc, f"TDS deduction on {s['invoice']}"])

    ws_working.cell(row=7, column=5, value="=SUM(E4:E6)").font = font_bold

    ws_working.cell(row=11, column=2, value="Booked only in Supplier books").font = font_bold
    ws_working.cell(row=12, column=1, value="Date")
    ws_working.cell(row=12, column=2, value="Particulars")
    ws_working.cell(row=12, column=3, value="Invoice No.")
    ws_working.cell(row=12, column=4, value="Exhange rate")
    ws_working.cell(row=12, column=5, value="Cur")
    ws_working.cell(row=12, column=6, value="INR")

    for i, t in enumerate(tds_entries, start=13):
        ws_working.cell(row=i, column=1, value=t['date'])
        ws_working.cell(row=i, column=2, value="TDS deduction (vendor gross vs Scania net)")
        inv_label = v_rows[0]['vch_no'] if (i==13 and len(v_rows) > 0) else (v_rows[3]['vch_no'] if len(v_rows) > 3 else '')
        ws_working.cell(row=i, column=3, value=inv_label)
        ws_working.cell(row=i, column=4, value=t['credit'])
        ws_working.cell(row=i, column=5, value=1)
        ws_working.cell(row=i, column=6, value=f"=D{i}*E{i}")

    ws_working.cell(row=18, column=6, value="=SUM(F13:F16)").font = font_bold

    # --- POPULATE RECO TAB ---
    ws_reco.cell(row=1, column=1, value=f"{vendor_name} Reconciliation Statement").font = font_bold
    ws_reco.cell(row=2, column=1, value="Reconciliation Statement").font = font_bold
    ws_reco.cell(row=2, column=2, value="Reconciliation").font = font_bold
    
    ws_reco.cell(row=4, column=1, value="Particulars").font = font_bold
    
    ws_reco.cell(row=5, column=1, value="Balance as per Scania India")
    ws_reco.cell(row=5, column=2, value="='Scania India SOA'!D6")
    
    ws_reco.cell(row=7, column=1, value=f"Accounted only in {vendor_name}")
    ws_reco.cell(row=7, column=2, value="=-Working!F18")
    
    ws_reco.cell(row=9, column=1, value="Accounted only in Scania India")
    ws_reco.cell(row=9, column=2, value="=Working!E7")
    
    ws_reco.cell(row=11, column=1, value=f"Balance as per {vendor_name}").font = font_bold
    ws_reco.cell(row=11, column=2, value="=B5+B7+B9").font = font_bold
    
    ws_reco.cell(row=13, column=1, value=f"Actual Balance as per {vendor_name}")
    ws_reco.cell(row=13, column=2, value=f"='{vendor_tab_title}'!I{last_v_row}")
    
    ws_reco.cell(row=15, column=1, value="Difference").font = font_bold
    ws_reco.cell(row=15, column=2, value="=SUM(B11:B13)").font = font_bold

    output_stream = io.BytesIO()
    wb_out.save(output_stream)
    output_stream.seek(0)
    return output_stream.getvalue()