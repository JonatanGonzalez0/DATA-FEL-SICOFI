"""Interfaz moderna para el flujo persistente de FEL a SICOFI."""
from __future__ import annotations

import logging
import os
import time
import textwrap
import tkinter as tk
from datetime import datetime
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

from fel_core import Repository, configure_logging, export_process, output_dir, parse_purchase_xml


COLORS = {
    "canvas": "#EDF3F7", "surface": "#FCFDFE", "surface2": "#DFEAF3",
    "ink": "#15383B", "muted": "#5F706F", "accent": "#167A63",
    "accent_hover": "#106650", "warning": "#B66A20", "danger": "#A63F3F",
    "line": "#CBD3CF", "focus": "#D8EEE7",
}
CONCEPTS = (
    "Varios", "Medicamentos Genericos", "Vehiculos", "Bebidas", "Importaciones",
    "Consumo Combustible", "Compra Activos Fijos", "Importacion Activos Fijos",
    "Importaciones de C.A.", "Compras no Afectas (29-89)", "Combustible para Venta",
)


def _date(value: str) -> str:
    return datetime.fromisoformat(value).strftime("%d/%m/%Y %H:%M")


class ModernApplication:
    def __init__(self, root: tk.Tk, accounts, excel_callback, sales_callback):
        configure_logging()
        self.root = root
        self.accounts = tuple(accounts)
        self.excel_callback = excel_callback
        self.sales_callback = sales_callback
        self.repo = Repository()
        self.repo.purge_old()
        self._style()
        self._dashboard()
        self.root.protocol("WM_DELETE_WINDOW", self._close)

    def _style(self):
        self.root.title("FEL a SICOFI 7.0")
        self.root.geometry("1120x760")
        self.root.minsize(1024, 700)
        self.root.configure(bg=COLORS["canvas"])
        style = ttk.Style(self.root)
        style.theme_use("clam")
        style.configure(".", font=("Segoe UI", 10), foreground=COLORS["ink"])
        style.configure("TFrame", background=COLORS["canvas"])
        style.configure("Surface.TFrame", background=COLORS["surface"])
        style.configure("TLabel", background=COLORS["canvas"], foreground=COLORS["ink"])
        style.configure("Surface.TLabel", background=COLORS["surface"], foreground=COLORS["ink"])
        style.configure("Title.TLabel", font=("Segoe UI Semibold", 24), background=COLORS["canvas"])
        style.configure("Heading.TLabel", font=("Segoe UI Semibold", 14), background=COLORS["surface"])
        style.configure("Supplier.TLabel", font=("Segoe UI Semibold", 17), background=COLORS["surface"], foreground=COLORS["accent"])
        style.configure("Muted.TLabel", foreground=COLORS["muted"], background=COLORS["surface"])
        style.configure("Accent.TButton", background=COLORS["accent"], foreground="#F8FBF9", padding=(16, 10), font=("Segoe UI Semibold", 10))
        style.map("Accent.TButton", background=[("active", COLORS["accent_hover"]), ("disabled", COLORS["line"])])
        style.configure("TButton", padding=(13, 9), background=COLORS["surface2"])
        style.configure("Danger.TButton", foreground=COLORS["danger"])
        style.configure("Treeview", rowheight=32, background=COLORS["surface"], fieldbackground=COLORS["surface"], borderwidth=0)
        style.configure("Treeview.Heading", font=("Segoe UI Semibold", 10), background=COLORS["surface2"], padding=8)
        style.map("Treeview", background=[("selected", COLORS["focus"])], foreground=[("selected", COLORS["ink"])])
        style.configure("TEntry", fieldbackground=COLORS["surface"], padding=8)
        style.configure("TCombobox", fieldbackground=COLORS["surface"], padding=7)
        style.configure("TCheckbutton", background=COLORS["surface"])
        # Shared interaction states apply to every screen, including dialogs.
        for name, normal, hover, pressed, foreground in (
            ('TButton','#E0ECF7','#C9DFF2','#ABCBE7','#204763'),
            ('Accent.TButton','#087F6D','#096B5D','#075347','#F5FFFC'),
            ('Blue.TButton','#245CB0','#1C4D97','#163D79','#F6FAFF'),
            ('Purple.TButton','#6944A4','#58388E','#452B72','#FCF8FF'),
            ('Warning.TButton','#F8E5BD','#F0D39B','#E5C17D','#68420B'),
            ('Danger.TButton','#F9E2E3','#F2C8CB','#E8AEB3','#912D3B'),
        ):
            style.configure(name,background=normal,foreground=foreground,
                            padding=(14,10),font=('Segoe UI Semibold',10),
                            borderwidth=1,relief='flat',bordercolor=normal,
                            focuscolor=foreground,focusthickness=2)
            style.map(name,
                background=[('disabled','#E3E8ED'),('pressed',pressed),('active',hover)],
                foreground=[('disabled','#71818D')],
                bordercolor=[('focus',foreground),('active',hover)],
                relief=[('pressed','sunken')])
        style.configure('Title.TLabel',foreground='#1D507A')
        style.configure('Treeview.Heading',background='#244C68',foreground='#F4FAFF',relief='flat')
        style.map('Treeview.Heading',background=[('active','#326789')])
        style.map('Treeview',background=[('selected','#CEEDE4')],foreground=[('selected','#123F37')])
        for control in ('TEntry','TCombobox'):
            style.configure(control,bordercolor='#B8CAD8',lightcolor='#B8CAD8',darkcolor='#B8CAD8')
            style.map(control,bordercolor=[('focus','#087F6D')],lightcolor=[('focus','#087F6D')],darkcolor=[('focus','#087F6D')])
        style.configure('TNotebook',background=COLORS['canvas'],borderwidth=0)
        style.configure('TNotebook.Tab',background='#DFEAF3',foreground='#204763',padding=(24,12),font=('Segoe UI Semibold',11))
        style.map('TNotebook.Tab',background=[('selected','#245CB0'),('active','#C9DFF2')],foreground=[('selected','#F6FAFF')])
        style.configure('Horizontal.TProgressbar',background='#087F6D',troughcolor='#DCE8EE',borderwidth=0)
        style.map('TCheckbutton',foreground=[('selected','#087F6D'),('active','#245CB0')],indicatorbackground=[('selected','#087F6D')])

    def _clear(self):
        for child in self.root.winfo_children():
            child.destroy()

    def _dashboard(self):
        self._clear()
        shell = ttk.Frame(self.root, padding=(34, 26))
        shell.grid(sticky="nsew")
        self.root.rowconfigure(0, weight=1); self.root.columnconfigure(0, weight=1)
        shell.columnconfigure(0, weight=1); shell.rowconfigure(3, weight=1)
        ttk.Label(shell, text="FEL a SICOFI", style="Title.TLabel").grid(row=0, column=0, sticky="w")
        ttk.Label(shell, text="Revision contable, clara y recuperable", foreground=COLORS["muted"]).grid(row=1, column=0, sticky="w", pady=(2, 22))

        actions = ttk.Frame(shell, style="Surface.TFrame", padding=18)
        actions.grid(row=2, column=0, sticky="ew", pady=(0, 20)); actions.columnconfigure(4, weight=1)
        ttk.Button(actions, text="Compras XML", style="Accent.TButton", command=self._new_purchase_folder).grid(row=0, column=0, padx=(0, 8))
        ttk.Button(actions, text="Ventas XML", style='Blue.TButton', command=self.sales_callback).grid(row=0, column=1, padx=4)
        ttk.Button(actions, text="Excel a SICOFI", style='Purple.TButton', command=self.excel_callback).grid(row=0, column=2, padx=4)
        from fel_results import show_results
        ttk.Button(actions, text="Resultados", command=lambda: show_results(self)).grid(row=0, column=3, padx=4)
        ttk.Button(actions, text='Incidencias', style='Warning.TButton', command=self._history).grid(row=0,column=4,padx=4)

        panel = ttk.Frame(shell, style="Surface.TFrame", padding=18)
        panel.grid(row=3, column=0, sticky="nsew"); panel.rowconfigure(2, weight=1); panel.columnconfigure(0, weight=1)
        ttk.Label(panel, text="Procesos recientes", style="Heading.TLabel").grid(row=0, column=0, sticky="w")
        rows = self.repo.list_processes()
        pending = next((r for r in rows if r["status"] == "pending"), None)
        notice = f"Pendiente mas reciente: {pending['receiver_name']} ({pending['reviewed']}/{pending['total']})" if pending else "No hay procesos pendientes"
        ttk.Label(panel, text=notice, style="Muted.TLabel").grid(row=1, column=0, sticky="w", pady=(2, 12))
        columns = ("name", "updated", "progress", "status")
        self.process_tree = ttk.Treeview(panel, columns=columns, show="headings", selectmode="browse")
        for key, label, width in (("name", "Cliente", 440), ("updated", "Ultima actividad", 170), ("progress", "Avance", 100), ("status", "Estado", 120)):
            self.process_tree.heading(key, text=label); self.process_tree.column(key, width=width, anchor="w")
        self.process_tree.grid(row=2, column=0, sticky="nsew")
        for row in rows:
            label = f"{row['receiver_name']} · {_date(row['created_at'])[:10]}"
            status = "Completado" if row["status"] == "completed" else "Pendiente"
            self.process_tree.insert("", "end", iid=str(row["id"]), values=(label, _date(row["updated_at"]), f"{row['reviewed']}/{row['total']}", status))
        self.process_tree.bind("<Double-1>", lambda _e: self._open_selected())
        footer = ttk.Frame(panel, style="Surface.TFrame"); footer.grid(row=3, column=0, sticky="ew", pady=(14, 0))
        ttk.Button(footer, text="Continuar / consultar", command=self._open_selected).pack(side="left")
        ttk.Button(footer, text="Descartar", style="Danger.TButton", command=self._discard).pack(side="left", padx=8)
        ttk.Button(footer, text='Liberar duplicados sin proceso', command=self._release_duplicates).pack(side='left',padx=8)
        ttk.Button(footer, text='Reintentar exportación', command=self._retry_export).pack(side='left',padx=8)
        pending_exports = self.repo.db.execute("SELECT count(*) FROM exports WHERE status='pending'").fetchone()[0]
        if pending_exports:
            ttk.Label(footer, text=f'{pending_exports} exportaciones pendientes').pack(side='left')

    def _retry_export(self):
        import json
        process_id = self._selected_id()
        if not process_id: return
        row = self.repo.db.execute("SELECT paths FROM exports WHERE process_id=? AND status='pending' ORDER BY rowid DESC LIMIT 1", (process_id,)).fetchone()
        if not row:
            messagebox.showinfo('Exportación', 'Este proceso no tiene exportaciones interrumpidas.'); return
        try:
            export_process(self.repo, process_id, partial=len(json.loads(row['paths']))==1)
            self._dashboard()
        except Exception as exc:
            messagebox.showerror('No se pudo exportar', str(exc))

    def _release_duplicates(self):
        count=self.repo.release_orphan_duplicates()
        messagebox.showinfo('Duplicados liberados',f'{count} referencias sin proceso eliminadas. Ya puedes volver a importar la carpeta. Las incidencias antiguas son solo informativas.')
        self._dashboard()

    def _selected_id(self):
        selected = self.process_tree.selection()
        if not selected:
            messagebox.showinfo("Selecciona un proceso", "Selecciona una fila para continuar.")
            return None
        return int(selected[0])

    def _open_selected(self):
        process_id = self._selected_id()
        if process_id:
            ReviewView(self, process_id)

    def _discard(self):
        process_id = self._selected_id()
        if process_id and messagebox.askyesno("Descartar proceso", "Se eliminara el historial local de este proceso. Los CSV existentes no se borraran."):
            self.repo.delete_process(process_id); self._dashboard()

    def _new_purchase_folder(self):
        folder = filedialog.askdirectory(title="Selecciona una carpeta con facturas FEL")
        if not folder:
            return
        from fel_import import ImportView
        ImportView(self, folder)

    def _import_purchases(self, names):
        snapshots, errors = [], []
        for name in names:
            try:
                snapshots.append(parse_purchase_xml(name))
            except Exception as exc:
                logging.exception("No se pudo leer %s", name)
                errors.append(f"{Path(name).name}: {exc}")
        if not snapshots:
            messagebox.showerror("Sin documentos validos", "\n".join(errors[:8])); return
        ids = self.repo.create_processes(snapshots)
        if errors:
            messagebox.showwarning("Algunos documentos no se cargaron", "\n".join(errors[:8]))
        if len(ids) > 1:
            messagebox.showinfo("Procesos separados", f"Se crearon {len(ids)} procesos, uno por receptor.")
            self._dashboard()
        else:
            ReviewView(self, ids[0])

    def _close(self):
        self.repo.close(); self.root.destroy()

    def _history(self):
        from fel_import import show_history
        show_history(self)


class ReviewView:
    def __init__(self, app: ModernApplication, process_id: int):
        self.app, self.root, self.repo = app, app.root, app.repo
        self.process_id = process_id
        self.process = self.repo.get_process(process_id)
        self.docs = self.repo.documents(process_id)
        self.readonly = self.process["status"] == "completed"
        self.index = next((i for i, d in enumerate(self.docs) if d["decision"] == "pending"), max(0, len(self.docs)-1))
        self.timer = None
        self.auto_deadline = None
        self.left_application = False
        self.focus_in_binding = None
        self.focus_out_binding = None
        self.matches = []
        self.search_var = tk.StringVar()
        self.account_var = tk.StringVar()
        self.concept_var = tk.StringVar(value=CONCEPTS[0])
        self.auto_var = tk.BooleanVar(value=bool(self.process["auto_enabled"]))
        self.delay_var = tk.StringVar(value=f"{self.process['auto_delay']:g} s")
        self.status_var = tk.StringVar()
        self._build(); self._show()

    def _build(self):
        self.app._clear()
        root = ttk.Frame(self.root, padding=(28, 22)); root.grid(sticky="nsew")
        self.root.rowconfigure(0, weight=1); self.root.columnconfigure(0, weight=1)
        root.columnconfigure(0, weight=1); root.rowconfigure(2, weight=1)
        top = ttk.Frame(root); top.grid(row=0, sticky="ew"); top.columnconfigure(1, weight=1)
        ttk.Button(top, text="‹ Panel", command=self.pause).grid(row=0, column=0, padx=(0, 16))
        self.title = ttk.Label(top, style="Title.TLabel"); self.title.grid(row=0, column=1, sticky="w")
        self.progress = ttk.Label(top, foreground=COLORS["muted"]); self.progress.grid(row=0, column=2)
        self.summary = ttk.Frame(root, style="Surface.TFrame", padding=18); self.summary.grid(row=1, sticky="ew", pady=(18, 14)); self.summary.columnconfigure(0, weight=1)
        ttk.Label(self.summary, text="PROVEEDOR", style="Muted.TLabel", font=("Segoe UI Semibold", 9)).grid(row=0, column=0, sticky="w")
        self.supplier = ttk.Label(self.summary, style="Supplier.TLabel")
        self.supplier.grid(row=1, column=0, sticky="w", pady=(2, 7))
        self.meta = ttk.Label(self.summary, style="Surface.TLabel", font=("Segoe UI", 10)); self.meta.grid(row=2, column=0, sticky="w")
        self.total = ttk.Label(self.summary, style="Surface.TLabel", font=("Segoe UI Semibold", 18)); self.total.grid(row=0, column=1, rowspan=3, sticky="e", padx=(24, 0))
        cols = ("kind", "qty", "description", "price", "total", "tax")
        ttk.Style(self.root).configure("Review.Treeview", rowheight=32)
        self.items = ttk.Treeview(root, columns=cols, show="headings", style="Review.Treeview")
        for key, label, width, anchor in (("kind","Tipo",80,"center"),("qty","Cant.",70,"center"),("description","Descripcion",420,"w"),("price","Precio",110,"e"),("total","Total",110,"e"),("tax","IVA",100,"e")):
            self.items.heading(key,text=label); self.items.column(key,width=width,anchor=anchor)
        self.items.grid(row=2, column=0, sticky="nsew")
        items_scroll = ttk.Scrollbar(root, orient="vertical", command=self.items.yview)
        items_scroll.grid(row=2, column=1, sticky="ns")
        self.items.configure(yscrollcommand=items_scroll.set)
        form = ttk.Frame(root, style="Surface.TFrame", padding=18); form.grid(row=3, sticky="ew", pady=(14, 0)); form.columnconfigure(1, weight=1)
        ttk.Label(form, text="Buscar cuenta", style="Surface.TLabel").grid(row=0,column=0,sticky="w",padx=(0,12))
        self.search = ttk.Entry(form, textvariable=self.search_var); self.search.grid(row=0,column=1,sticky="ew")
        self.search.bind("<KeyRelease>", self._search_changed); self.search.bind("<Return>", self._enter)
        self.search.bind("<Down>", lambda e: self._move_match(1)); self.search.bind("<Up>", lambda e: self._move_match(-1))
        self.search.bind("<FocusOut>", lambda _e: self._cancel_auto())
        self.account = ttk.Combobox(form, textvariable=self.account_var, values=self.app.accounts, state="readonly")
        self.account.grid(row=1,column=1,sticky="ew",pady=8); self.account.bind("<<ComboboxSelected>>", lambda _e:self._cancel_auto())
        self.account.bind('<Return>', self._enter)
        self.account.bind('<KP_Enter>', self._enter)
        ttk.Button(form, text='Olvidar sugerencia', command=self._forget).grid(row=1,column=2,padx=8)
        ttk.Label(form,text="Cuenta seleccionada",style="Surface.TLabel").grid(row=1,column=0,sticky="w")
        ttk.Label(form,text="Concepto",style="Surface.TLabel").grid(row=2,column=0,sticky="w")
        self.concept = ttk.Combobox(form,textvariable=self.concept_var,values=CONCEPTS,state="readonly"); self.concept.grid(row=2,column=1,sticky="ew")
        self.concept.bind('<Return>', self._enter)
        self.concept.bind('<KP_Enter>', self._enter)
        for combo in (self.account, self.concept):
            popup = self.root.tk.call('ttk::combobox::PopdownWindow', combo)
            listbox = str(popup) + '.f.l'
            def accept_dropdown(combo=combo, listbox=listbox):
                selected = self.root.tk.call(listbox, 'curselection')
                if selected:
                    combo.current(int(selected[0]))
                self.root.tk.call('ttk::combobox::Unpost', combo)
                self._enter()
            command = combo.register(accept_dropdown)
            for key in ('<Return>', '<KP_Enter>'):
                self.root.tk.call('bind', listbox, key, command + '; break')
        auto = ttk.Frame(form,style="Surface.TFrame"); auto.grid(row=3,column=1,sticky="w",pady=(10,0))
        ttk.Checkbutton(auto,text="Modo automatico",variable=self.auto_var,command=self._settings).pack(side="left")
        ttk.Label(auto,text="Espera",style="Surface.TLabel").pack(side="left",padx=(18,6))
        delay=ttk.Combobox(auto,textvariable=self.delay_var,values=("0.7 s","1.2 s","2.0 s"),width=9); delay.pack(side="left")
        delay.bind('<<ComboboxSelected>>',lambda _e:self._settings())
        delay.bind('<FocusOut>',lambda _e:self._settings())
        delay.bind('<Return>',lambda _e:(self._settings(), 'break')[-1])
        delay.bind('<KeyPress>',lambda _e:self._cancel_auto())
        ttk.Label(form,textvariable=self.status_var,style="Muted.TLabel").grid(row=4,column=1,sticky="w",pady=(8,0))
        buttons=ttk.Frame(root); buttons.grid(row=4,sticky="ew",pady=(14,0)); buttons.columnconfigure(2,weight=1)
        self.prev=ttk.Button(buttons,text="Anterior  Ctrl+←",command=self.previous); self.prev.grid(row=0,column=0)
        self.reject=ttk.Button(buttons,text="No procesar",style="Danger.TButton",command=self.reject_doc); self.reject.grid(row=0,column=1,padx=8)
        self.process_btn=ttk.Button(buttons,text="Procesar",style="Accent.TButton",command=self.process_doc); self.process_btn.grid(row=0,column=3)
        ttk.Button(buttons,text="Guardar y salir  Esc",command=self.pause).grid(row=0,column=4,padx=(8,0))
        self.root.bind("<Escape>", lambda _e:self.pause()); self.root.bind("<Control-Left>",lambda _e:self.previous())
        self.focus_out_binding = self.root.bind("<FocusOut>", self._on_focus_out, add="+")
        self.focus_in_binding = self.root.bind("<FocusIn>", self._on_focus_in, add="+")

    def _show(self):
        self._cancel_auto(); doc=self.docs[self.index]; snap=doc["snapshot"]
        self.title.config(text=f"{self.process['receiver_name']} · {_date(self.process['created_at'])[:10]}")
        reviewed=sum(d["decision"]!="pending" for d in self.docs)
        self.progress.config(text=f"Documento {self.index+1} de {len(self.docs)}  ·  {reviewed} revisados")
        issuer_docs = [d for d in self.docs if d["snapshot"]["issuer_nit"] == snap["issuer_nit"]]
        issuer_position = issuer_docs.index(doc) + 1
        self.supplier.config(text=snap["issuer_name"])
        self.meta.config(text=f"NIT {snap['issuer_nit']}  ·  {snap['document_type_label']}  ·  {snap['date']}\nFactura {issuer_position} de {len(issuer_docs)} del proveedor  ·  Serie {snap['series']}  ·  DTE {snap['authorization']}")
        self.total.config(text=f"Q {snap['grand_total']:,.2f}")
        self.items.delete(*self.items.get_children())
        wrapped_items = []
        maximum_lines = 1
        for item in snap["items"]:
            description_lines = textwrap.wrap(
                item["description"], width=54,
                break_long_words=False, break_on_hyphens=False,
            ) or [""]
            maximum_lines = max(maximum_lines, len(description_lines))
            wrapped_items.append((item, "\n".join(description_lines)))
        ttk.Style(self.root).configure("Review.Treeview", rowheight=max(32, maximum_lines * 19 + 10))
        for item, wrapped_description in wrapped_items:
            self.items.insert("","end",values=("Bien" if item["kind"]=="B" else "Servicio",f"{item['quantity']:g}",wrapped_description,f"Q {item['unit_price']:,.2f}",f"Q {item['total']:,.2f}",f"Q {item['tax']:,.2f}"))
        remembered = self._remembered_selection(snap["issuer_nit"], doc["id"])
        selected_account = doc.get("account") or (remembered[0] if remembered else self.app.accounts[0])
        concept = doc.get("concept") or (remembered[1] if remembered else 1)
        self.account.configure(values=self.app.accounts)
        self.account_var.set(selected_account); self.search_var.set("")
        self.concept_var.set(CONCEPTS[max(0,min(len(CONCEPTS)-1,concept-1))])
        state="disabled" if self.readonly else "normal"
        for button in (self.reject,self.process_btn): button.config(state=state)
        self.prev.config(state="normal" if self.index>0 else "disabled")
        if self.readonly:
            hint = "Modo consulta: proceso completado"
        elif remembered and not doc.get("account"):
            hint = "Cuenta reutilizada para este NIT. Enter confirma o escribe para cambiarla."
        else:
            hint = "Enter confirma la cuenta actual. Escribe para buscar una cuenta nueva."
        self.status_var.set(hint)
        self.root.after_idle(self._focus_search)

    def _remembered_selection(self, issuer_nit, current_document_id):
        """Devuelve la decision mas reciente del proveedor dentro del proceso."""
        preference = self.repo.preference(self.process['receiver_id'], issuer_nit)
        if preference and preference['account'] in self.app.accounts:
            return preference['account'], preference['concept']
        return None

    def _forget(self):
        self.repo.forget_preference(self.process['receiver_id'], self.docs[self.index]['snapshot']['issuer_nit'])
        self._show()

    def _focus_search(self):
        if not self.readonly:
            self.root.focus_force(); self.search.focus_set(); self.search.icursor("end")

    def _on_focus_out(self, _event=None):
        # FocusOut tambien ocurre al cambiar entre controles internos. Esperar
        # permite distinguirlo de una salida real hacia otra aplicacion.
        self.root.after(80, self._detect_external_focus)

    def _detect_external_focus(self):
        try:
            self.left_application = self.root.focus_displayof() is None
        except tk.TclError:
            self.left_application = False

    def _on_focus_in(self, _event=None):
        if self.left_application and not self.readonly:
            self.left_application = False
            self.root.after_idle(self._restore_search_after_return)

    def _restore_search_after_return(self):
        self.search.focus_set()
        self.search.selection_range(0, "end")
        self.search.icursor("end")
        self.status_var.set("Escribe para reemplazar la busqueda o presiona Enter para confirmar la cuenta actual.")

    def _unbind_review_events(self):
        self.root.unbind("<Escape>")
        self.root.unbind("<Control-Left>")
        if self.focus_out_binding:
            self.root.unbind("<FocusOut>", self.focus_out_binding)
        if self.focus_in_binding:
            self.root.unbind("<FocusIn>", self.focus_in_binding)

    def _search_changed(self, event=None):
        if event and event.keysym in ("Return","Up","Down"): return
        self._cancel_auto(); term=self.search_var.get().strip().casefold()
        self.matches=[a for a in self.app.accounts if term and term in a.casefold()]
        if self.matches:
            self.account.configure(values=self.matches); self.account_var.set(self.matches[0])
        else:
            self.account.configure(values=self.app.accounts)
        if len(self.matches)==1 and self.auto_var.get() and not self.readonly:
            delay=self._delay(); self.status_var.set(f"Coincidencia unica. Se procesara en {delay:.1f} s…")
            self.auto_deadline = time.monotonic() + delay
            self._tick_auto()
        elif len(self.matches)>1:
            self.status_var.set(f"{len(self.matches)} coincidencias. Sigue escribiendo o usa ↑/↓.")
        else:
            self.status_var.set("Sin coincidencia unica. No se procesara automaticamente.")

    def _move_match(self, step):
        if not self.matches: return "break"
        try: index=self.matches.index(self.account_var.get())
        except ValueError: index=0
        self.account_var.set(self.matches[(index+step)%len(self.matches)]); self._cancel_auto(); return "break"

    def _enter(self, _event=None):
        self._cancel_auto(); self.process_doc(); return "break"

    def _delay(self):
        import math
        try:
            value=float(self.delay_var.get().strip().lower().removesuffix('s').strip().replace(',','.'))
            if not math.isfinite(value) or not 0.1 <= value <= 3600: raise ValueError()
            self.valid_delay=value
        except ValueError:
            value=getattr(self,'valid_delay',float(self.process['auto_delay']))
            self.delay_var.set(f'{value:g} s')
            self.status_var.set('Escribe segundos entre 0.1 y 3600. Se conserva la velocidad anterior.')
        return value
    def _settings(self):
        self._cancel_auto(); self.repo.save_settings(self.process_id,self.auto_var.get(),self._delay())
    def _tick_auto(self):
        remaining = max(0.0, (self.auto_deadline or 0) - time.monotonic())
        if remaining <= 0:
            self.timer = None; self.auto_deadline = None; self.process_doc(); return
        self.status_var.set(f"Coincidencia unica. Se procesara en {remaining:.1f} s…")
        self.timer = self.root.after(100, self._tick_auto)
    def _cancel_auto(self):
        if self.timer:
            self.root.after_cancel(self.timer); self.timer=None
        self.auto_deadline = None

    def process_doc(self):
        self._cancel_auto()
        if self.readonly: return
        snap = self.docs[self.index]["snapshot"]
        if snap["document_type"] in (4, 5, 6):
            messagebox.showwarning(
                "Documento no procesable",
                f"{snap['document_type_label']} se enviara al archivo de no procesadas.",
            )
            self.repo.decide(self.docs[self.index]["id"], "rejected", "", 1)
            self._after_decision()
            return
        account=self.account_var.get()
        if account not in self.app.accounts:
            messagebox.showwarning("Cuenta requerida","Selecciona una cuenta valida antes de procesar."); self._focus_search(); return
        concept=CONCEPTS.index(self.concept_var.get())+1
        self.repo.decide(self.docs[self.index]["id"],"processed",account,concept)
        self._after_decision()

    def reject_doc(self):
        self._cancel_auto()
        if self.readonly:return
        self.repo.decide(self.docs[self.index]["id"],"rejected",self.account_var.get(),CONCEPTS.index(self.concept_var.get())+1)
        self._after_decision()

    def _after_decision(self):
        self.docs=self.repo.documents(self.process_id)
        pending=next((i for i,d in enumerate(self.docs) if d["decision"]=="pending"),None)
        if pending is None: self.finish()
        else: self.index=pending; self._show()

    def previous(self):
        if self.index>0: self.index-=1; self._show()

    def pause(self):
        self._cancel_auto()
        if not self.readonly and any(d["decision"]!="pending" for d in self.repo.documents(self.process_id)):
            try:
                path,_=export_process(self.repo,self.process_id,partial=True)
                messagebox.showinfo("Proceso guardado",f"Puedes continuarlo desde el panel.\n\nCSV parcial:\n{path}")
            except Exception as exc:
                logging.exception("Error exportando parcial"); messagebox.showerror("No se pudo exportar",str(exc))
        self._unbind_review_events(); self.app._dashboard()

    def finish(self):
        docs=self.repo.documents(self.process_id); accepted=sum(d["decision"]=="processed" for d in docs); rejected=sum(d["decision"]=="rejected" for d in docs)
        if not messagebox.askyesno("Finalizar proceso",f"Procesadas: {accepted}\nNo procesadas: {rejected}\nPendientes: 0\n\n¿Generar archivos definitivos?"):
            return
        try:
            main,rejected_path=export_process(self.repo,self.process_id,partial=False)
            from fel_results import open_result
            open_result(main, self.root)
            messagebox.showinfo("Proceso completado",f"Archivos generados:\n{main}\n{rejected_path}")
            self._unbind_review_events(); self.app._dashboard()
        except Exception as exc:
            logging.exception("Error exportando proceso"); messagebox.showerror("No se pudo exportar",str(exc))


def launch(root, accounts, excel_callback, sales_callback):
    ModernApplication(root, accounts, excel_callback, sales_callback)
    root.mainloop()
