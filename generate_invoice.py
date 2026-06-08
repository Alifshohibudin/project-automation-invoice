import pandas as pd
import numpy as np
import re
import sys
import os
from docxtpl import DocxTemplate
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
import datetime

if getattr(sys, 'frozen', False):
    BASE_DIR = os.path.dirname(sys.executable)
else:
    BASE_DIR = os.path.dirname(os.path.abspath(__file__))

# Folder output
output_dir = os.path.join(BASE_DIR, "output")
os.makedirs(output_dir, exist_ok=True)

# Folder templates
template_dir = os.path.join(BASE_DIR, "templates")

template_map = {
    "SJ": "template_SJ.docx",
    "SPH": "template_SPH.docx",
    "KWT": "template_KWT.docx",
    "TTF": "template_TTF.docx",
    "Invoice": "template_Invoice.docx"
}

# Fungsi helper
def safe_filename(text):
    return re.sub(r'[\/:*?"<>|]', '-', str(text))

def parse_rupiah(x):
    if x is None:
        return 0.0
    if isinstance(x, (int, float)):
        return float(x)
    x = str(x).replace("Rp", "").replace(" ", "").replace(".", "").replace(",", ".")
    try:
        return float(x)
    except:
        return 0.0

def idr(n):
    try:
        n = float(n)
    except:
        n = 0.0
    s = "{:,.2f}".format(n)
    s = s.replace(",", "X").replace(".", ",").replace("X", ".")
    return f"Rp{s}"

def terbilang(n):
    angka = ["", "Satu", "Dua", "Tiga", "Empat", "Lima",
             "Enam", "Tujuh", "Delapan", "Sembilan", "Sepuluh", "Sebelas"]
    def _tb(x):
        if x < 12:
            return angka[x]
        elif x < 20:
            return _tb(x - 10) + " Belas"
        elif x < 100:
            return _tb(x // 10) + " Puluh" + (" " + _tb(x % 10) if x % 10 else "")
        elif x < 200:
            return "Seratus " + _tb(x - 100)
        elif x < 1000:
            return _tb(x // 100) + " Ratus" + (" " + _tb(x % 100) if x % 100 else "")
        elif x < 2000:
            return "Seribu " + _tb(x - 1000)
        elif x < 1000000:
            return _tb(x // 1000) + " Ribu" + (" " + _tb(x % 1000) if x % 1000 else "")
        elif x < 1000000000:
            return _tb(x // 1000000) + " Juta" + (" " + _tb(x % 1000000) if x % 1000000 else "")
        else:
            return str(x)
    return _tb(int(n)).strip()

def remove_cell_borders(cell):
    """Hapus semua border sel untuk Word"""
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    tcBorders = tcPr.find(qn('w:tcBorders'))
    if tcBorders is None:
        tcBorders = OxmlElement('w:tcBorders')
        tcPr.append(tcBorders)
    
    for border_name in ['top','left','bottom','right']:
        border = tcBorders.find(qn(f'w:{border_name}'))
        if border is None:
            border = OxmlElement(f'w:{border_name}')
            tcBorders.append(border)
        border.set(qn('w:val'), 'nil')
    

def generate_invoice(excel_path, template_type="Invoice"):
    # Baca data Excel
    headers = pd.read_excel(excel_path, sheet_name="Header").to_dict(orient="records")
    items_all = pd.read_excel(excel_path, sheet_name="Items").to_dict(orient="records")

    template_path = os.path.join(template_dir, template_map.get(template_type, "template_SJ.docx"))

    for header in headers:
        no_invoice = header["no_invoice"]
        items = [i for i in items_all if i["no_invoice"] == no_invoice]

        for idx, item in enumerate(items, start=1):
            item["no"] = idx

        for item in items:
            harga_num = parse_rupiah(item.get("harga", 0))
            try:
                jumlah = int(float(item.get("jml", 0)))
            except:
                jumlah = 0
            item["jml"] = jumlah    
            item["value_num"] = harga_num * jumlah
            item["harga"] = idr(harga_num)
            item["value"] = idr(item["value_num"])

            item["serial_number"] = item.get("serial_number","")
            ed = item.get("expired_date", "")
            if pd.notna(ed):
                if isinstance(ed, (pd.Timestamp, datetime.datetime)):
                    item["expired_date"] = ed.strftime("%d/%m/%Y")
                else:
                    item["expired_date"] = str(ed)
            else:
                        item["expired_date"] = ""
    
        subtotal = sum(i["value_num"] for i in items)
        ppn_persen = header.get("ppn_persen", 11)
        ppn = subtotal * ppn_persen / 100
        total = round(subtotal + ppn)

        tgl = header.get("tgl_invoice")
        if isinstance(tgl, (pd.Timestamp, datetime.datetime)):
            tgl_invoice_str = tgl.strftime("%d/%m/%Y")
        else:
            tgl_invoice_str = str(tgl) 
        
        tgl = header.get("tgl_SPH")
        if isinstance(tgl, (pd.Timestamp, datetime.datetime)):
            tgl_SPH_str = tgl.strftime("%d/%m/%Y")
        else:
            tgl_SPH_str = str(tgl) 

        tgl = header.get("tgl_PO")
        if isinstance(tgl, (pd.Timestamp, datetime.datetime)):
            tgl_PO_str = tgl.strftime("%d/%m/%Y")
        else:
            tgl_PO_str = str(tgl)      
        
        tgl = header.get("tgl_jatuhtempo")
        if isinstance(tgl, (pd.Timestamp, datetime.datetime)):
            tgl_jatuhtempo_str = tgl.strftime("%d/%m/%Y")
        else:
            tgl_jatuhtempo_str = str(tgl)

        # Context untuk template
        context = {
            "no_invoice": header.get("no_invoice", ""),
            "tgl_invoice": tgl_invoice_str,
            "tgl_SPH": tgl_SPH_str,
            "tgl_jatuhtempo": tgl_jatuhtempo_str,
            "tgl_PO" : tgl_PO_str,
            "kepada": header.get("kepada", ""),
            "alamat": header.get("alamat", ""),
            "items": items,
            "subtotal": idr(subtotal),
            "ppn": idr(ppn),
            "ppn_persen": ppn_persen,
            "total": idr(total),
            "terbilang": terbilang(total) + " Rupiah",
            "judul_perusahaan": header.get("judul_perusahaan", ""),
            "ttd_nama": header.get("ttd_nama", ""),
            "ttd_jabatan": header.get("ttd_jabatan", ""),
            "no_PO": header.get("no_PO", ""),
            "no_SJ": header.get("no_SJ", ""),
            "no_SPH": header.get("no_SPH", ""),
            "no_KWT": header.get("no_KWT", ""),
            "no_TTF": header.get("no_TTF", ""),
            "no_faktur_pajak": header.get("no_faktur_pajak", ""),
        }

        # Render template
        doc = DocxTemplate(template_path)
        doc.render(context)


        # Buat folder per nomor invoice
        invoice_folder = os.path.join(output_dir, safe_filename(no_invoice))
        os.makedirs(invoice_folder, exist_ok=True)

        safe_no_invoice = safe_filename(no_invoice)
        output_path = os.path.join(invoice_folder, f"{template_type}_{safe_no_invoice}.docx")
        doc.save(output_path)
        print(f"✅ {template_type} berhasil dibuat: {output_path}")

if __name__ == "__main__":
    excel_path = os.path.join(
        BASE_DIR,
        "input_invoice.xlsx"
    )

    for t in ["SJ", "SPH", "KWT", "TTF", "Invoice"]:
        generate_invoice(
            excel_path,
            template_type=t
        )
