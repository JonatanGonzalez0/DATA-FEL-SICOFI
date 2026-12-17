import csv
import os
import tempfile
import unittest
from datetime import datetime, timedelta
from pathlib import Path
from unittest.mock import patch

from fel_core import HEADERS, Repository, _purchase_row, export_process, parse_purchase_xml


SAMPLE = """<?xml version="1.0" encoding="utf-8"?>
<GTDocumento xmlns="http://www.sat.gob.gt/dte/fel/0.2.0"><SAT><DTE><DatosEmision>
<DatosGenerales FechaHoraEmision="2026-10-20T10:00:00" Tipo="FACT"/>
<Emisor NITEmisor="1234567" NombreEmisor="PROVEEDOR, S.A." AfiliacionIVA="GEN" CodigoEstablecimiento="1"/>
<Receptor IDReceptor="120435330" NombreReceptor="KARLIS SOCIEDAD ANONIMA"/>
<Items><Item BienOServicio="B"><Cantidad>2</Cantidad><Descripcion>Papel</Descripcion><PrecioUnitario>10</PrecioUnitario><Total>22.40</Total><Impuestos><Impuesto><NombreCorto>IVA</NombreCorto><MontoImpuesto>2.40</MontoImpuesto></Impuesto></Impuestos></Item></Items>
</DatosEmision><Certificacion><NumeroAutorizacion Serie="ABC" Numero="99">UUID-1</NumeroAutorizacion></Certificacion></DTE></SAT></GTDocumento>"""


class FelCoreTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.base = Path(self.temp.name)

    def tearDown(self):
        self.temp.cleanup()

    def snapshot(self, contents=SAMPLE):
        xml = self.base / "factura.xml"
        xml.write_text(contents, encoding="utf-8")
        return parse_purchase_xml(xml)

    def test_parser_does_not_modify_source(self):
        xml = self.base / "factura.xml"
        xml.write_text(SAMPLE, encoding="utf-8")
        before = xml.read_bytes()
        data = parse_purchase_xml(xml)
        self.assertEqual(before, xml.read_bytes())
        self.assertEqual(data["receiver_name"], "KARLIS SOCIEDAD ANONIMA")
        self.assertEqual(data["authorization"], "UUID-1")
        self.assertEqual(data["grand_total"], 22.4)

    def test_persistence_and_resume(self):
        db = self.base / "state.db"
        repo = Repository(db)
        process_id = repo.create_processes([self.snapshot()])[0]
        doc = repo.documents(process_id)[0]
        repo.decide(doc["id"], "processed", "52000000-GASTOS", 1)
        repo.close()
        reopened = Repository(db)
        saved = reopened.documents(process_id)[0]
        self.assertEqual(saved["decision"], "processed")
        self.assertEqual(saved["account"], "52000000-GASTOS")
        reopened.close()

    def test_export_keeps_sicofi_schema(self):
        repo = Repository(self.base / "state.db")
        process_id = repo.create_processes([self.snapshot()])[0]
        doc = repo.documents(process_id)[0]
        repo.decide(doc["id"], "processed", "52000000-GASTOS", 2)
        with patch("fel_core.output_dir", return_value=self.base):
            path, rejected = export_process(repo, process_id, partial=False)
        with path.open(encoding="utf-8-sig", newline="") as handle:
            rows = list(csv.DictReader(handle))
        self.assertEqual(list(rows[0]), HEADERS)
        self.assertEqual(rows[0]["ctagasto"], "52000000")
        self.assertEqual(rows[0]["concepto"], "2")
        self.assertEqual(float(rows[0]["comp_af"]), 22.4)
        self.assertTrue(rejected.exists())
        repo.close()

    def test_purchase_idp_distribution(self):
        idp = "<Impuesto><NombreCorto>PETROLEO</NombreCorto><MontoImpuesto>4.60</MontoImpuesto></Impuesto>"
        fuel = SAMPLE.replace("<Impuestos>", f"<Impuestos>{idp}").replace("Papel", "REGULAR")
        for iva, petroleum, expected in (
            ("2.40", "4.60", (40.2, 0, 4.6)),
            ("0", "4.60", (22.4, 17.8, 4.6)),
            ("2.40", "0", (44.8, 0, 0)),
            ("0", "0", (22.4, 22.4, 0)),
        ):
            with self.subTest(iva=iva, idp=petroleum):
                fuel_item = fuel.split("<Items>")[1].split("</Items>")[0]
                fuel_item = fuel_item.replace(">2.40<", f">{iva}<").replace(">4.60<", f">{petroleum}<")
                mixed = SAMPLE.replace("Papel", "PAPA SUPER").replace("</Items>", f"{fuel_item}</Items>")
                snapshot = self.snapshot(mixed)
                self.assertEqual(snapshot["items"][1]["idp"], float(petroleum))
                self.assertEqual(snapshot["items"][1]["tax"], float(iva))
                with patch("fel_core.EXPORT_PURCHASE_IDP", True):
                    row = _purchase_row({"snapshot": snapshot})
                amounts = (row["comp_af"], row["comp_naf"], row["otros"])
                self.assertEqual(amounts, expected)
                self.assertAlmostEqual(sum(amounts), snapshot["grand_total"])

    def test_idp_export_waits_for_validation_and_supports_legacy_snapshots(self):
        snapshot = self.snapshot()
        snapshot["items"][0]["idp"] = 4.6
        row = _purchase_row({"snapshot": snapshot})
        self.assertEqual((row["comp_af"], row["otros"]), (22.4, 0))
        del snapshot["items"][0]["idp"]
        with patch("fel_core.EXPORT_PURCHASE_IDP", True):
            row = _purchase_row({"snapshot": snapshot})
        self.assertEqual((row["comp_af"], row["otros"]), (22.4, 0))

    def test_groups_same_receiver_id_despite_name_variants(self):
        first = self.snapshot()
        second = dict(first, receiver_name="KARLIS, S.A.", authorization="UUID-2")
        repo = Repository(self.base / "state.db")
        ids = repo.create_processes([first, second])
        self.assertEqual(len(ids), 1)
        self.assertEqual(len(repo.documents(ids[0])), 2)
        repo.close()

    def test_documents_are_grouped_by_issuer_nit(self):
        first = self.snapshot()
        second = dict(first, issuer_nit="999999-9", authorization="UUID-2")
        third = dict(first, issuer_nit=first["issuer_nit"], authorization="UUID-3")
        repo = Repository(self.base / "state.db")
        process_id = repo.create_processes([first, second, third])[0]
        nits = [doc["snapshot"]["issuer_nit"] for doc in repo.documents(process_id)]
        self.assertEqual(nits, sorted(nits))
        self.assertEqual(nits.count(first["issuer_nit"]), 2)
        repo.close()

    def test_purge_removes_only_expired_history(self):
        repo = Repository(self.base / "state.db")
        old_id = repo.create_processes([self.snapshot()])[0]
        recent = dict(self.snapshot(), authorization="UUID-RECENT")
        recent_id = repo.create_processes([recent])[0]
        expired = (datetime.now() - timedelta(days=31)).isoformat(timespec="seconds")
        repo.db.execute("UPDATE processes SET updated_at=? WHERE id=?", (expired, old_id))
        repo.db.commit()
        repo.purge_old(30)
        self.assertIsNone(repo.get_process(old_id))
        self.assertIsNotNone(repo.get_process(recent_id))
        repo.close()


if __name__ == "__main__":
    unittest.main()
