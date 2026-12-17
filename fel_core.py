"""Dominio, persistencia y exportacion del flujo manual de compras FEL."""
from __future__ import annotations

import csv
import json
import logging
import os
import re
import sqlite3
import tempfile
import uuid
import xml.etree.ElementTree as ET
from dataclasses import dataclass
from datetime import datetime, timedelta
from pathlib import Path
from typing import Iterable


APP_NAME = "FEL-A-SICOFI"
NS = {"DTE": "http://www.sat.gob.gt/dte/fel/0.2.0"}
# Activar tras verificar el campo "Otros" en el importador de compras de SICOFI.
EXPORT_PURCHASE_IDP = False
HEADERS = [
    "nit", "razon", "peqcont", "retenerisr", "serie", "numero", "fecha",
    "periodo", "serv_af", "serv_naf", "serv_afe", "serv_nafe", "comp_af",
    "comp_naf", "comp_afe", "comp_nafe", "otros", "concepto", "descrip",
    "tipodoc", "centro", "ctagasto", "sucursal", "isrreten", "fchaisr",
    "visrreten", "isrtipo", "isrconcep", "isrbase",
]


def app_data_dir() -> Path:
    base = Path(os.environ.get("LOCALAPPDATA", Path.home() / "AppData" / "Local"))
    path = base / APP_NAME / "data"
    path.mkdir(parents=True, exist_ok=True)
    return path


def output_dir() -> Path:
    path = Path.home() / "Documents" / APP_NAME / "COMPRAS"
    path.mkdir(parents=True, exist_ok=True)
    return path


def configure_logging() -> None:
    logging.basicConfig(
        filename=app_data_dir() / "fel_sicofi.log",
        level=logging.INFO,
        format="%(asctime)s %(levelname)s %(message)s",
        encoding="utf-8",
    )


def safe_name(value: str) -> str:
    value = re.sub(r'[<>:"/\\|?*]', "_", value or "SIN_NOMBRE")
    return re.sub(r"\s+", " ", value).strip().rstrip(".")[:100]


def _required(parent: ET.Element | None, path: str, label: str) -> ET.Element:
    node = parent.find(path, NS) if parent is not None else None
    if node is None:
        raise ValueError(f"Falta {label}")
    return node


def parse_purchase_xml(path: str | Path) -> dict:
    """Lee un XML sin modificarlo y devuelve un snapshot JSON serializable."""
    source = Path(path)
    if source.stat().st_size <= 4:
        raise ValueError("El archivo esta vacio o contiene null")
    root = ET.parse(source).getroot()
    sat = _required(root, "DTE:SAT", "SAT")
    dte = _required(sat, "DTE:DTE", "DTE")
    emission = _required(dte, "DTE:DatosEmision", "DatosEmision")
    cert = _required(dte, "DTE:Certificacion", "Certificacion")
    issuer = _required(emission, "DTE:Emisor", "Emisor")
    receiver = _required(emission, "DTE:Receptor", "Receptor")
    general = _required(emission, "DTE:DatosGenerales", "DatosGenerales")
    authorization = _required(cert, "DTE:NumeroAutorizacion", "NumeroAutorizacion")
    issued_at = datetime.fromisoformat(general.get("FechaHoraEmision", "").replace("Z", "+00:00"))
    doc_type_code = general.get("Tipo", "FACT")
    doc_type = {"FESP": 4, "NDEB": 5, "NCRE": 6}.get(doc_type_code, 3)
    items_node = _required(emission, "DTE:Items", "Items")
    items = []
    for position, item in enumerate(items_node, 1):
        amounts = {"IVA": 0.0, "PETROLEO": 0.0}
        for tax in item.findall("DTE:Impuestos/DTE:Impuesto", NS):
            name = tax.findtext("DTE:NombreCorto", "", NS).strip().upper()
            if name in amounts:
                amounts[name] += float(tax.findtext("DTE:MontoImpuesto", "0", NS) or 0)
        items.append({
            "position": position,
            "kind": item.get("BienOServicio", ""),
            "quantity": float(item.findtext("DTE:Cantidad", "0", NS) or 0),
            "description": " ".join((item.findtext("DTE:Descripcion", "", NS) or "").split()),
            "unit_price": round(float(item.findtext("DTE:PrecioUnitario", "0", NS) or 0), 2),
            "total": round(float(item.findtext("DTE:Total", "0", NS) or 0), 2),
            "tax": amounts["IVA"],
            "idp": round(amounts["PETROLEO"], 2),
        })
    if not items:
        raise ValueError("El documento no contiene items")
    nit = issuer.get("NITEmisor", "")
    if nit and "-" not in nit and len(nit) > 1:
        nit = f"{nit[:-1]}-{nit[-1]}"
    return {
        "source_name": source.name,
        "receiver_name": receiver.get("NombreReceptor", "SIN NOMBRE").replace(',', ' '),
        "receiver_id": receiver.get("IDReceptor", ""),
        "issuer_name": issuer.get("NombreEmisor", "SIN NOMBRE").replace(",", ""),
        "issuer_nit": nit,
        "small_taxpayer": "S" if issuer.get("AfiliacionIVA") == "PEQ" else "",
        "branch": issuer.get("CodigoEstablecimiento", ""),
        "date": issued_at.date().isoformat(),
        "period": issued_at.strftime("%Y%m"),
        "authorization": (authorization.text or "").strip(),
        "number": authorization.get("Numero", ""),
        "series": authorization.get("Serie", ""),
        "document_type": doc_type,
        "document_type_label": {3: "Factura electronica", 4: "Factura especial", 5: "Nota de debito", 6: "Nota de credito"}[doc_type],
        "items": items,
        "grand_total": round(sum(x["total"] for x in items), 2),
    }


class Repository:
    def __init__(self, db_path: str | Path | None = None):
        self.path = Path(db_path or app_data_dir() / "fel_sicofi.db")
        self.path.parent.mkdir(parents=True, exist_ok=True)
        self.db = sqlite3.connect(self.path)
        self.db.row_factory = sqlite3.Row
        self.db.execute("PRAGMA foreign_keys=ON")
        self.db.execute("PRAGMA journal_mode=WAL")
        self._create_schema()
        self._migrate()
        with self.db:
            self.db.execute("UPDATE processes SET receiver_name=replace(receiver_name, ',', ' ') WHERE receiver_name LIKE '%,%'")
            for row in self.db.execute('SELECT id,snapshot FROM documents').fetchall():
                snapshot=json.loads(row['snapshot'])
                changed=False
                for field in ('receiver_name','issuer_name'):
                    if ',' in snapshot.get(field,''):
                        snapshot[field]=' '.join(snapshot[field].replace(',', ' ').split())
                        changed=True
                if changed:
                    self.db.execute('UPDATE documents SET snapshot=? WHERE id=?',(json.dumps(snapshot,ensure_ascii=False),row['id']))
        self.db.execute('CREATE TABLE IF NOT EXISTS receiver_aliases(alias TEXT PRIMARY KEY, canonical TEXT NOT NULL)')
        self.db.commit()
        if self.db.execute('PRAGMA user_version').fetchone()[0] < 8:
            # Versiones anteriores no distinguian descarte y caducidad.
            with self.db:
                self.db.execute('DELETE FROM registry WHERE process_id NOT IN (SELECT id FROM processes)')
                self.db.execute('PRAGMA user_version=8')

    def _migrate(self):
        if self.db.execute('PRAGMA user_version').fetchone()[0] < 7:
            backup = sqlite3.connect(str(self.path) + '.pre-v7.bak')
            self.db.backup(backup)
            backup.close()
            self.db.executescript('''
            CREATE TABLE IF NOT EXISTS preferences(receiver TEXT, issuer TEXT, catalog TEXT, account TEXT, concept INTEGER, PRIMARY KEY(receiver,issuer,catalog));
            CREATE TABLE IF NOT EXISTS registry(identity TEXT PRIMARY KEY, process_id INTEGER, created_at TEXT);
            CREATE TABLE IF NOT EXISTS imports(id INTEGER PRIMARY KEY, created_at TEXT, issues TEXT);
            CREATE TABLE IF NOT EXISTS exports(id TEXT PRIMARY KEY, process_id INTEGER, status TEXT, paths TEXT);
            PRAGMA user_version=7;
            ''')
            for row in self.db.execute('SELECT process_id,snapshot FROM documents').fetchall():
                snap = json.loads(row['snapshot'])
                self.db.execute('INSERT OR IGNORE INTO registry VALUES(?,?,?)', (document_identity(snap), row['process_id'], datetime.now().isoformat()))
            self.db.commit()

    def preference(self, receiver, issuer, catalog='sicofi-default'):
        return self.db.execute('SELECT account,concept FROM preferences WHERE receiver=? AND issuer=? AND catalog=?', (normalize_nit(receiver), normalize_nit(issuer), catalog)).fetchone()

    def receiver_identity(self, value):
        identity=normalize_nit(value)
        row=self.db.execute('SELECT canonical FROM receiver_aliases WHERE alias=?',(identity,)).fetchone()
        return row[0] if row else identity

    def link_receiver(self, cui, nit):
        cui,nit=normalize_nit(cui),self.receiver_identity(nit)
        if not cui or not nit or cui==nit:
            raise ValueError('Identificadores inválidos para vincular')
        with self.db:
            self.db.execute('INSERT OR REPLACE INTO receiver_aliases VALUES(?,?)',(cui,nit))

    def forget_preference(self, receiver, issuer):
        with self.db:
            self.db.execute('DELETE FROM preferences WHERE receiver=? AND issuer=?', (normalize_nit(receiver), normalize_nit(issuer)))

    def _create_schema(self):
        self.db.executescript("""
        CREATE TABLE IF NOT EXISTS processes (
          id INTEGER PRIMARY KEY, receiver_name TEXT NOT NULL, receiver_id TEXT,
          created_at TEXT NOT NULL, updated_at TEXT NOT NULL, status TEXT NOT NULL DEFAULT 'pending',
          auto_enabled INTEGER NOT NULL DEFAULT 0, auto_delay REAL NOT NULL DEFAULT 1.2,
          partial_path TEXT, final_path TEXT
        );
        CREATE TABLE IF NOT EXISTS documents (
          id INTEGER PRIMARY KEY, process_id INTEGER NOT NULL REFERENCES processes(id) ON DELETE CASCADE,
          position INTEGER NOT NULL, authorization TEXT NOT NULL, series TEXT, snapshot TEXT NOT NULL,
          decision TEXT NOT NULL DEFAULT 'pending', account TEXT, concept INTEGER, error TEXT,
          updated_at TEXT NOT NULL, UNIQUE(process_id, authorization, series)
        );
        CREATE INDEX IF NOT EXISTS ix_process_updated ON processes(updated_at);
        CREATE INDEX IF NOT EXISTS ix_document_process ON documents(process_id, position);
        """)
        self.db.commit()

    def purge_old(self, days: int = 30):
        cutoff = (datetime.now() - timedelta(days=days)).isoformat(timespec="seconds")
        with self.db:
            self.db.execute("DELETE FROM processes WHERE updated_at < ?", (cutoff,))
            self.db.execute('DELETE FROM imports WHERE created_at < ?', (cutoff,))

    def create_processes(self, snapshots: Iterable[dict]) -> list[int]:
        groups: dict[tuple[str, str], list[dict]] = {}
        for snapshot in snapshots:
            # El NIT/ID es estable aunque SAT entregue variantes de mayusculas o codificacion del nombre.
            identity = self.receiver_identity(snapshot['receiver_id']) or safe_name(snapshot['receiver_name']).casefold()
            key = (identity, identity)
            groups.setdefault(key, []).append(snapshot)
        ids = []
        now = datetime.now().isoformat(timespec="seconds")
        with self.db:
            for (_identity, receiver_id), docs in groups.items():
                name = docs[0]["receiver_name"]
                # Mantiene juntas las facturas del mismo proveedor para reutilizar
                # la cuenta contable y reducir cambios de contexto durante la revision.
                docs.sort(key=lambda item: (
                    item.get("issuer_nit", ""), item.get("date", ""),
                    item.get("series", ""), item.get("authorization", ""),
                ))
                next_id = self.db.execute('SELECT MAX(value)+1 FROM (SELECT COALESCE(MAX(id),0) value FROM processes UNION ALL SELECT COALESCE(MAX(process_id),0) value FROM registry)').fetchone()[0]
                cur = self.db.execute(
                    "INSERT INTO processes(id,receiver_name,receiver_id,created_at,updated_at) VALUES(?,?,?,?,?)",
                    (next_id, name, receiver_id, now, now),
                )
                process_id = cur.lastrowid
                seen = set()
                for position, snapshot in enumerate(docs):
                    key = (document_identity(snapshot), snapshot["series"])
                    if key in seen:
                        continue
                    seen.add(key)
                    self.db.execute(
                        "INSERT INTO documents(process_id,position,authorization,series,snapshot,updated_at) VALUES(?,?,?,?,?,?)",
                        (process_id, position, *key, json.dumps(snapshot, ensure_ascii=False), now),
                    )
                ids.append(process_id)
                for snapshot in docs:
                    self.db.execute('INSERT OR IGNORE INTO registry VALUES(?,?,?)', (document_identity(snapshot), process_id, now))
        return ids

    def list_processes(self):
        return self.db.execute("""
          SELECT p.*, COUNT(d.id) total,
          SUM(CASE WHEN d.decision != 'pending' THEN 1 ELSE 0 END) reviewed
          FROM processes p LEFT JOIN documents d ON d.process_id=p.id
          GROUP BY p.id ORDER BY p.updated_at DESC
        """).fetchall()

    def get_process(self, process_id: int):
        return self.db.execute("SELECT * FROM processes WHERE id=?", (process_id,)).fetchone()

    def documents(self, process_id: int):
        rows = self.db.execute("SELECT * FROM documents WHERE process_id=? ORDER BY position", (process_id,)).fetchall()
        return [{**dict(row), "snapshot": json.loads(row["snapshot"])} for row in rows]

    def save_settings(self, process_id: int, enabled: bool, delay: float):
        with self.db:
            self.db.execute("UPDATE processes SET auto_enabled=?,auto_delay=?,updated_at=? WHERE id=?",
                            (int(enabled), delay, datetime.now().isoformat(timespec="seconds"), process_id))

    def decide(self, document_id: int, decision: str, account: str = "", concept: int = 1):
        now = datetime.now().isoformat(timespec="seconds")
        with self.db:
            row = self.db.execute("SELECT process_id FROM documents WHERE id=?", (document_id,)).fetchone()
            self.db.execute("UPDATE documents SET decision=?,account=?,concept=?,updated_at=? WHERE id=?",
                            (decision, account, concept, now, document_id))
            self.db.execute("UPDATE processes SET updated_at=?,status='pending' WHERE id=?", (now, row[0]))
            if decision == 'processed':
                snap = json.loads(self.db.execute('SELECT snapshot FROM documents WHERE id=?', (document_id,)).fetchone()[0])
                self.db.execute('INSERT OR REPLACE INTO preferences VALUES(?,?,?,?,?)', (self.receiver_identity(snap['receiver_id']), normalize_nit(snap['issuer_nit']), 'sicofi-default', account, concept))

    def set_export(self, process_id: int, status: str, path: Path):
        column = "final_path" if status == "completed" else "partial_path"
        with self.db:
            self.db.execute(f"UPDATE processes SET status=?,{column}=?,updated_at=? WHERE id=?",
                            (status, str(path), datetime.now().isoformat(timespec="seconds"), process_id))

    def delete_process(self, process_id: int):
        with self.db:
            self.db.execute("DELETE FROM processes WHERE id=?", (process_id,))
            self.db.execute('DELETE FROM exports WHERE process_id=?', (process_id,))
            identities = self.db.execute('SELECT identity FROM registry WHERE process_id=?', (process_id,)).fetchall()
            remaining = {}
            for row in self.db.execute('SELECT process_id,snapshot,updated_at FROM documents ORDER BY updated_at'):
                remaining[document_identity(json.loads(row['snapshot']))] = (row['process_id'], row['updated_at'])
            for row in identities:
                identity = row['identity']
                if identity in remaining:
                    owner, date = remaining[identity]
                    self.db.execute('UPDATE registry SET process_id=?,created_at=? WHERE identity=?', (owner,date,identity))
                else:
                    self.db.execute('DELETE FROM registry WHERE identity=?', (identity,))

    def release_orphan_duplicates(self):
        with self.db:
            cursor = self.db.execute('DELETE FROM registry WHERE process_id NOT IN (SELECT id FROM processes)')
            return cursor.rowcount

    def close(self):
        self.db.close()


def _purchase_row(document: dict) -> dict:
    snap = document["snapshot"]
    if not snap.get('number'):
        raise ValueError('Falta el numero DTE. Vuelva a importar el XML original para recuperar este documento antiguo.')
    serv_af = serv_naf = comp_af = comp_naf = others = 0.0
    for item in snap["items"]:
        affected = item["tax"] > 0
        if item["kind"] == "B":
            idp = max(0.0, item.get("idp", 0.0)) if EXPORT_PURCHASE_IDP else 0.0
            goods_amount = item["total"] - idp
            others += idp
            comp_af += goods_amount if affected else 0
            comp_naf += 0 if affected else goods_amount
        elif item["kind"] == "S":
            serv_af += item["total"] if affected else 0
            serv_naf += 0 if affected else item["total"]
    values = {
        "nit": snap["issuer_nit"], "razon": snap["issuer_name"], "peqcont": snap["small_taxpayer"],
        "retenerisr": "", "serie": snap["series"], "numero": snap["number"],
        "fecha": snap["date"], "periodo": snap["period"], "serv_af": round(serv_af, 2),
        "serv_naf": round(serv_naf, 2), "serv_afe": 0, "serv_nafe": 0,
        "comp_af": round(comp_af, 2), "comp_naf": round(comp_naf, 2), "comp_afe": 0,
        "comp_nafe": 0, "otros": round(others, 2), "concepto": document.get("concept") or 1,
        "descrip": " | ".join(x["description"] for x in snap["items"]),
        "tipodoc": snap["document_type"], "centro": "",
        "ctagasto": (document.get("account") or "").split("-", 1)[0], "sucursal": snap["branch"],
        "isrreten": "", "fchaisr": "", "visrreten": "", "isrtipo": "", "isrconcep": "", "isrbase": "",
    }
    return values


def export_process(repo: Repository, process_id: int, partial: bool = False) -> tuple[Path, Path | None]:
    process = repo.get_process(process_id)
    documents = repo.documents(process_id)
    stamp = datetime.now().strftime("%Y%m%d_%H%M")
    base = safe_name(process["receiver_name"])
    period = next((d["snapshot"]["period"] for d in documents), stamp[:6])
    processed = [d for d in documents if d["decision"] == "processed"]
    rejected = [d for d in documents if d["decision"] == "rejected"]
    retry = repo.db.execute("SELECT * FROM exports WHERE process_id=? AND status='pending' ORDER BY rowid DESC LIMIT 1", (process_id,)).fetchone()
    export_id = retry['id'] if retry else uuid.uuid4().hex[:12]
    suffix = (f"_PARCIAL_{stamp}" if partial else f"_{period}") + f'_P{process_id}_{export_id}'
    main_path = output_dir() / f"{base}_COMPRAS{suffix}.csv"
    outputs = [(main_path, processed)]
    rejected_path = None
    if not partial:
        rejected_path = output_dir() / f"{base}_COMPRAS_NO_PROCESADAS{suffix}.csv"
        outputs.append((rejected_path, rejected))
    if retry:
        paths = json.loads(retry['paths'])
        if len(paths) != len(outputs):
            raise ValueError('Existe una exportación pendiente. Reintente el mismo tipo de exportación antes de continuar.')
        outputs = [(Path(path), docs) for path, (_, docs) in zip(paths, outputs)]
        main_path = outputs[0][0]
        rejected_path = outputs[1][0] if len(outputs)>1 else None
    staged = []
    with repo.db:
        repo.db.execute('INSERT OR IGNORE INTO exports VALUES(?,?,?,?)', (export_id, process_id, 'pending', json.dumps([str(p) for p, _ in outputs])))
    try:
        for path, docs in outputs:
            with tempfile.NamedTemporaryFile(mode='w', newline='', encoding='utf-8-sig', dir=path.parent, delete=False) as handle:
                staged.append((Path(handle.name), path))
                writer = csv.DictWriter(handle, fieldnames=HEADERS)
                writer.writeheader()
                writer.writerows(_purchase_row(doc) for doc in docs)
                handle.flush()
                os.fsync(handle.fileno())
        for temporary, path in staged:
            os.replace(temporary, path)
        with repo.db:
            repo.db.execute("UPDATE exports SET status='completed' WHERE id=?", (export_id,))
            column = 'partial_path' if partial else 'final_path'
            repo.db.execute(f'UPDATE processes SET status=?,{column}=?,updated_at=? WHERE id=?', ('pending' if partial else 'completed', str(main_path), datetime.now().isoformat(), process_id))
    finally:
        for temporary, _ in staged:
            temporary.unlink(missing_ok=True)
    return main_path, rejected_path


def normalize_nit(value):
    return re.sub(r'[^A-Z0-9]', '', (value or '').upper())


def document_identity(snapshot):
    authorization = snapshot.get('authorization', '').strip().upper()
    if authorization:
        return 'UUID:' + authorization
    parts = [normalize_nit(snapshot.get('receiver_id')), normalize_nit(snapshot.get('issuer_nit')), snapshot.get('series'), snapshot.get('number')]
    if not all(parts):
        raise ValueError('Documento sin identificadores suficientes')
    return 'DTE:' + '|'.join(parts)

