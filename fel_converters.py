"""Conversores de ventas que nunca modifican los archivos de origen."""
import csv
import os
import tempfile
import uuid
from pathlib import Path
from tkinter import filedialog, messagebox, ttk, Toplevel
import pandas as pd
from fel_core import output_dir, parse_purchase_xml, safe_name
from fel_results import open_result

SALES_HEADERS = 'serie,numero,ano,mes,dia,nit,nombre,servaf,servnaf,bienaf,biennaf,otros,inguat,status,tipodoc,concepto,descrip,nretenisr,vretenisr,tduafauca,nduafauca,tconstan,nconstan,vconstan,centro,seriefel,numerofel'.split(',')

def convert_excel(source, goods=False):
    frame = pd.read_excel(source, dtype=object)
    frame.columns = [str(c).strip() for c in frame.columns]
    rows = []
    for _, data in frame.iterrows():
        date = pd.to_datetime(data['Fecha de emisión'])
        amount_key = 'Monto (Gran Total)' if 'Monto (Gran Total)' in frame.columns else 'Gran Total (Moneda Original)'
        amount = round(float(data[amount_key]), 2)
        if pd.isna(date) or pd.isna(amount):
            raise ValueError('Fecha o monto ausente')
        nit = str(data['ID del receptor']).strip()
        if nit.upper() in ('CF', 'C/F'): nit = 'C/F'
        elif '-' not in nit: nit = nit[:-1] + '-' + nit[-1:]
        state = str(data['Marca de anulado']).strip().casefold()
        if state not in ('si', 'sí', 'no'): raise ValueError('Marca de anulado inválida')
        row = dict.fromkeys(SALES_HEADERS, '')
        row.update(serie='FEL', numero=0, ano=date.year, mes=date.month, dia=date.day, nit=nit,
                   nombre=' '.join(str(data['Nombre completo del receptor']).replace(',', ' ').split()), servaf=0 if goods else amount,
                   servnaf=0, bienaf=amount if goods else 0, biennaf=0, otros=0, inguat=0,
                   status=0 if state=='no' else 1, tipodoc=2, concepto=1, descrip='Ventas varias',
                   seriefel=data['Serie'], numerofel=data['Número del DTE'])
        rows.append(row)
    destination = output_dir().parent / f'{safe_name(Path(source).stem)}_{uuid.uuid4().hex[:8]}.csv'
    temporary = None
    try:
        with tempfile.NamedTemporaryFile(mode='w', encoding='utf-8-sig', newline='', dir=destination.parent, delete=False) as handle:
            temporary = Path(handle.name)
            writer = csv.DictWriter(handle, fieldnames=SALES_HEADERS)
            writer.writeheader(); writer.writerows(rows)
            handle.flush(); os.fsync(handle.fileno())
        os.replace(temporary, destination)
        return destination
    finally:
        if temporary: temporary.unlink(missing_ok=True)

def convert_sales(sources):
    rows = []
    errors = []
    for source in sources:
        try:
            snap = parse_purchase_xml(source)
            suspect = [item['description'] for item in snap['items'] if '?' in item['description'] or '\ufffd' in item['description']]
            if suspect:
                errors.append(f'{Path(source).name}: el XML original contiene caracteres ? o de reemplazo en descripciones; se conserva el texto original.')
            for item in snap['items']:
                rows.append(dict(Fecha=snap['date'], Serie=snap['series'], Factura=snap['number'],
                                 NIT=snap['receiver_id'], Nombre=snap['receiver_name'], Unidad=item['quantity'],
                                 Descripcion=item['description'], Total=item['total']))
        except Exception as exc:
            errors.append(f'{Path(source).name}: {exc}')
    if not rows: raise ValueError('\n'.join(errors) or 'Sin datos')
    directory = output_dir().parent / 'VENTAS'
    directory.mkdir(exist_ok=True)
    destination = directory / f'VENTAS_{uuid.uuid4().hex[:12]}.xlsx'
    fd, name = tempfile.mkstemp(suffix='.xlsx', dir=directory); os.close(fd)
    temporary = Path(name)
    try:
        with pd.ExcelWriter(temporary, engine='xlsxwriter') as writer:
            pd.DataFrame(rows).sort_values('Fecha').to_excel(writer, sheet_name='REPORTE INVENTARIO POR FACTURA', index=False)
            sheet = writer.sheets['REPORTE INVENTARIO POR FACTURA']
            sheet.freeze_panes(1, 0); sheet.set_column(0, 3, 18); sheet.set_column(4, 4, 45)
            sheet.set_column(6, 6, 65); sheet.set_column(7, 7, 18, writer.book.add_format({'num_format':'Q #,##0.00'}))
        os.replace(temporary, destination)
    finally:
        temporary.unlink(missing_ok=True)
    return destination, errors

def excel_dialog(root):
    window = Toplevel(root); window.title('Excel a SICOFI')
    ttk.Label(window, text='Clasificación de las ventas', padding=12).pack()
    selection = ttk.Combobox(window, values=('Servicios afectos', 'Bienes afectos'), state='readonly')
    selection.current(0); selection.pack(padx=20)
    def run():
        names = filedialog.askopenfilenames(parent=window, filetypes=[('Excel','*.xls *.xlsx')])
        if not names: return
        results, errors = [], []
        for name in names:
            try: results.append(str(convert_excel(name, selection.current()==1)))
            except Exception as exc: errors.append(f'{Path(name).name}: {exc}')
        messagebox.showinfo('Resultado', '\n'.join(results + errors), parent=window)
        for result in results:
            open_result(result, window)
    ttk.Button(window, text='Seleccionar Excel', command=run).pack(pady=14)

def sales_dialog(root):
    folder = filedialog.askdirectory(parent=root, title='Ventas XML: seleccionar carpeta')
    if not folder: return
    names = sorted(path for path in Path(folder).rglob('*') if path.is_file() and path.suffix.lower()=='.xml')
    if not names:
        messagebox.showinfo('Sin XML','No se encontraron archivos XML en la carpeta ni sus subcarpetas.',parent=root)
        return
    try:
        path, errors = convert_sales(names)
        open_result(path, root)
        messagebox.showinfo('Resultado', str(path) + '\n' + '\n'.join(errors), parent=root)
    except Exception as exc:
        messagebox.showerror('Error de conversión', str(exc), parent=root)
