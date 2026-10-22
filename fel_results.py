"""Historial de archivos generado a partir de las carpetas locales de salida."""
import os
import subprocess
from datetime import datetime
from pathlib import Path
from tkinter import ttk, messagebox
from fel_core import output_dir

def open_result(path, parent=None, folder=True):
    path = Path(path)
    try:
        os.startfile(path)
        if folder:
            os.startfile(str(path.resolve().parent))
    except OSError as exc:
        messagebox.showwarning('Archivo generado', f'El archivo está guardado, pero Windows no pudo abrirlo:\n{path}\n{exc}', parent=parent)

def show_results(app):
    app._clear()
    frame = ttk.Frame(app.root, padding=24); frame.grid(sticky='nsew')
    frame.columnconfigure(0,weight=1); frame.rowconfigure(1,weight=1)
    ttk.Label(frame,text='Resultados de compras y ventas',style='Title.TLabel').grid(sticky='w')
    notebook = ttk.Notebook(frame); notebook.grid(row=1,sticky='nsew',pady=16)
    base = output_dir().parent
    for label, directories in [('Compras',[base/'COMPRAS']),('Ventas',[base/'VENTAS',base])]:
        page=ttk.Frame(notebook,padding=12); notebook.add(page,text=label)
        page.rowconfigure(0,weight=1); page.columnconfigure(0,weight=1)
        tree=ttk.Treeview(page,columns=('name','date','type'),show='headings')
        for key,title in [('name','Archivo'),('date','Última modificación'),('type','Formato')]: tree.heading(key,text=title)
        tree.column('name',width=620); tree.grid(sticky='nsew')
        scroll=ttk.Scrollbar(page,command=tree.yview); scroll.grid(row=0,column=1,sticky='ns'); tree.configure(yscrollcommand=scroll.set)
        files=[p for directory in directories if directory.exists() for p in directory.iterdir() if p.is_file() and p.suffix.lower() in ('.csv','.xlsx')]
        paths={}
        for i,path in enumerate(sorted(files,key=lambda p:p.stat().st_mtime,reverse=True)):
            paths[str(i)]=path
            tree.insert('','end',iid=str(i),values=(path.name,datetime.fromtimestamp(path.stat().st_mtime).strftime('%d/%m/%Y %H:%M'),path.suffix))
        def open_selected(event=None, tree=tree, paths=paths, folder=False):
            if not tree.selection(): return
            path=paths[tree.selection()[0]]
            if folder:
                if not path.parent.is_dir():
                    messagebox.showerror('Carpeta no disponible',str(path.parent)); return
                os.startfile(str(path.resolve().parent))
            else: open_result(path,app.root,False)
        tree.bind('<Double-1>',open_selected)
        buttons=ttk.Frame(page); buttons.grid(row=1,sticky='w',pady=8)
        ttk.Button(buttons,text='Abrir archivo',command=open_selected).pack(side='left')
        ttk.Button(buttons,text='Abrir carpeta',command=lambda fn=open_selected:fn(folder=True)).pack(side='left',padx=8)
    ttk.Button(frame,text='Volver',command=app._dashboard).grid(row=2,sticky='w')
