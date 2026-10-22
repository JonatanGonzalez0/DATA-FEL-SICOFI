"""Carga cancelable: el trabajador solo comunica datos mediante una cola."""
import os
import queue
import threading
import json
import subprocess
from datetime import datetime
from pathlib import Path
from tkinter import ttk, messagebox
from fel_core import parse_purchase_xml, document_identity


def scan(folder, known, events, cancel):
    files, issues, snapshots = [], [], []
    def error(exc):
        issues.append(dict(path=str(exc.filename), category='Error', cause=str(exc)))
    for directory, _, names in os.walk(folder, onerror=error):
        if cancel.is_set():
            events.put(('cancelled', None)); return
        files.extend(Path(directory) / n for n in names if n.lower().endswith('.xml'))
    seen = dict(known)
    for index, path in enumerate(files):
        if cancel.is_set():
            events.put(('cancelled', None)); return
        try:
            snapshot = parse_purchase_xml(path)
            identity = document_identity(snapshot)
            if identity in seen:
                issues.append(dict(path=str(path), category='Duplicado', cause=f'Ya registrado: {seen[identity]}', snapshot=snapshot))
            else:
                snapshots.append(snapshot)
                seen[identity] = str(path)
        except Exception as exc:
            issues.append(dict(path=str(path), category='Error', cause=str(exc)))
        events.put(('progress', (index + 1, len(files), len(snapshots), len(issues))))
    events.put(('done', (snapshots, issues)))


class ImportView:
    def __init__(self, app, folder):
        self.app = app
        self.events = queue.Queue()
        self.cancel = threading.Event()
        self.snapshots, self.issues = [], []
        app._clear()
        self.frame = ttk.Frame(app.root, padding=24)
        self.frame.grid(sticky='nsew')
        self.label = ttk.Label(self.frame, text='Buscando XML…')
        self.label.pack(fill='x')
        self.bar = ttk.Progressbar(self.frame, mode='indeterminate')
        self.bar.pack(fill='x'); self.bar.start()
        ttk.Button(self.frame, text='Cancelar', command=self.cancel.set).pack()
        known = {r[0]: f"Proceso {r[1]}" + (' (historial ya no disponible)' if r[2] is None else '') for r in app.repo.db.execute('SELECT r.identity,r.process_id,p.id FROM registry r LEFT JOIN processes p ON p.id=r.process_id')}
        threading.Thread(target=scan, args=(folder, known, self.events, self.cancel), daemon=True).start()
        app.root.after(100, self.poll)

    def poll(self):
        if not self.frame.winfo_exists():
            self.cancel.set(); return
        try:
            for _ in range(100):
                kind, data = self.events.get_nowait()
                if self.cancel.is_set():
                    self.app._dashboard(); return
                if kind == 'cancelled':
                    self.app._dashboard(); return
                if kind == 'progress':
                    count, total, valid, issues = data
                    self.bar.stop(); self.bar.configure(mode='determinate', maximum=total, value=count)
                    self.label.configure(text=f'{count}/{total} revisados · {valid} válidos · {issues} incidencias')
                if kind == 'done':
                    self.snapshots, self.issues = data
                    with self.app.repo.db:
                        self.app.repo.db.execute('INSERT INTO imports(created_at,issues) VALUES(?,?)', (datetime.now().isoformat(), json.dumps(self.issues)))
                    if self.snapshots and not self.issues:
                        self.commit(); return
                    self.show_results(); return
            self.app.root.after(20, self.poll)
        except queue.Empty:
            self.app.root.after(100, self.poll)

    def show_results(self):
        self.bar.stop()
        self.label.configure(text=f'{len(self.snapshots)} válidos · {len(self.issues)} incidencias')
        tree = ttk.Treeview(self.frame, columns=('file','category','cause'), show='headings')
        for key in ('file','category','cause'):
            tree.heading(key, text=key)
        tree.pack(fill='both', expand=True)
        for i, issue in enumerate(self.issues):
            tree.insert('', 'end', iid=str(i), values=(issue['path'],issue['category'],issue['cause']))
        filter_box = ttk.Combobox(self.frame, values=('Todos','Error','Duplicado'),state='readonly')
        filter_box.set('Todos'); filter_box.pack()
        def filter_rows(_event=None):
            tree.delete(*tree.get_children())
            for i, issue in enumerate(self.issues):
                if filter_box.get() in ('Todos',issue['category']):
                    tree.insert('', 'end', iid=str(i), values=(issue['path'],issue['category'],issue['cause']))
        filter_box.bind('<<ComboboxSelected>>', filter_rows)
        def selected():
            return self.issues[int(tree.selection()[0])] if tree.selection() else None
        def include():
            issue = selected()
            if issue and issue.get('snapshot'):
                self.snapshots.append(issue.pop('snapshot'))
                self.label.configure(text=f'{len(self.snapshots)} documentos para importar')
        def location():
            issue = selected()
            if issue:
                subprocess.Popen(['explorer.exe', '/select,', issue['path']])
        def copy():
            issue = selected()
            if issue:
                self.app.root.clipboard_clear(); self.app.root.clipboard_append(f"{issue['path']}\n{issue['cause']}")
        ttk.Button(self.frame,text='Incluir para reprocesar',command=include).pack(side='left')
        ttk.Button(self.frame,text='Abrir ubicación',command=location).pack(side='left')
        ttk.Button(self.frame,text='Copiar detalles',command=copy).pack(side='left')
        ttk.Button(self.frame,text='Crear procesos',command=self.commit).pack(side='left')
        ttk.Button(self.frame,text='Volver',command=self.app._dashboard).pack(side='left')

    def commit(self):
        if self.cancel.is_set():
            self.app._dashboard(); return
        if self.snapshots:
            import re
            import unicodedata
            from fel_core import normalize_nit
            names={}
            for snapshot in self.snapshots:
                value=normalize_nit(snapshot['receiver_id'])
                text=''.join(c for c in unicodedata.normalize('NFD',snapshot['receiver_name'].upper()) if not unicodedata.combining(c))
                tokens=frozenset(w for w in re.findall('[A-Z]+',text) if w not in ('DE','DEL','LA','LAS','LOS'))
                if len(tokens)>=4: names.setdefault(value,set()).add(tokens)
            for cui,variants in names.items():
                if len(cui)!=13 or not cui.isdigit() or self.app.repo.receiver_identity(cui)!=cui: continue
                candidates=[nit for nit,other in names.items() if len(nit)!=13 and variants.intersection(other)]
                if len(candidates)==1:
                    nit=candidates[0]
                    if messagebox.askyesno('Vincular NIT y CUI',f'Coinciden los nombres del CUI {cui} y NIT {nit}.\n¿Confirmas que son la misma persona?\nSe recordará la relación y se creará un solo proceso, conservando los XML originales.'):
                        self.app.repo.link_receiver(cui,nit)
            ids=self.app.repo.create_processes(self.snapshots)
            messagebox.showinfo('Importación completada',f'{len(self.snapshots)} XML importados. {len(ids)} proceso(s) creados.')
            if ids:
                from fel_ui import ReviewView
                ReviewView(self.app,ids[0]); return
        self.app._dashboard()


def show_history(app):
    app._clear()
    frame = ttk.Frame(app.root, padding=20); frame.grid(sticky='nsew')
    ttk.Label(frame,text='Incidencias de los últimos 30 días').pack()
    tree = ttk.Treeview(frame,columns=('date','file','category','cause'),show='headings')
    for key in ('date','file','category','cause'): tree.heading(key,text=key)
    tree.pack(fill='both',expand=True)
    entries = []
    for row in app.repo.db.execute('SELECT created_at,issues FROM imports ORDER BY id DESC'):
        for issue in json.loads(row['issues']): entries.append((row['created_at'],issue))
    selector = ttk.Combobox(frame,values=('Todos','Error','Duplicado'),state='readonly'); selector.set('Todos'); selector.pack()
    def refresh(_event=None):
        tree.delete(*tree.get_children())
        for i,(date,issue) in enumerate(entries):
            if selector.get() in ('Todos',issue['category']):
                tree.insert('','end',iid=str(i),values=(date,issue['path'],issue['category'],issue['cause']))
    selector.bind('<<ComboboxSelected>>',refresh); refresh()
    def selected():
        return entries[int(tree.selection()[0])][1] if tree.selection() else None
    def location():
        issue=selected()
        if issue: subprocess.Popen(['explorer.exe','/select,',issue['path']])
    def copy():
        issue=selected()
        if issue:
            app.root.clipboard_clear(); app.root.clipboard_append(issue['path']+'\n'+issue['cause'])
    ttk.Button(frame,text='Abrir ubicación',command=location).pack(side='left')
    ttk.Button(frame,text='Copiar detalles',command=copy).pack(side='left')
    ttk.Button(frame,text='Volver',command=app._dashboard).pack(side='left')
