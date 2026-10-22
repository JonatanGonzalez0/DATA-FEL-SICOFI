import queue
import threading
import unittest
from unittest.mock import patch, Mock
import test_fel_core as fixtures
from test_fel_core import SAMPLE
from fel_core import Repository, export_process, document_identity
from fel_import import scan
from fel_ui import ReviewView

class Version7Tests(unittest.TestCase):
    setUp = fixtures.FelCoreTests.setUp
    tearDown = fixtures.FelCoreTests.tearDown
    snapshot = fixtures.FelCoreTests.snapshot

    def test_confirmed_cui_nit_link(self):
        repo=Repository(self.base/'aliases.db')
        first=self.snapshot()
        second=dict(first,receiver_id='1619592530101',authorization='SECOND')
        repo.link_receiver(second['receiver_id'],first['receiver_id'])
        ids=repo.create_processes([first,second])
        self.assertEqual(len(ids),1)
        self.assertIn('1619592530101',[d['snapshot']['receiver_id'] for d in repo.documents(ids[0])])
        repo.close()

    def test_nit_group_uses_first_name(self):
        first=self.snapshot()
        second=dict(first,receiver_id='12043533-0',receiver_name='OTRO ORDEN',authorization='SECOND')
        repo=Repository(self.base/'groups.db')
        ids=repo.create_processes([first,second])
        self.assertEqual(len(ids),1)
        self.assertEqual(repo.get_process(ids[0])['receiver_name'],first['receiver_name'])
        self.assertEqual(len(repo.documents(ids[0])),2)
        repo.close()

    def test_manual_seconds_validation(self):
        from types import SimpleNamespace
        view=SimpleNamespace(delay_var=Mock(),status_var=Mock(),process={'auto_delay':1.2})
        view.delay_var.get.return_value='0,25'
        self.assertEqual(ReviewView._delay(view),0.25)
        view.delay_var.get.return_value='nan'
        self.assertEqual(ReviewView._delay(view),0.25)

    def test_open_folder_uses_actual_parent(self):
        from fel_results import open_result
        path=self.base/'report.csv'; path.touch()
        with patch('fel_results.os.startfile') as start:
            open_result(path)
        self.assertEqual(start.call_args_list[-1].args,(str(path.resolve().parent),))
    def test_scan_duplicates_errors_and_case(self):
        (self.base/'a.XML').write_text(SAMPLE,encoding='utf-8')
        (self.base/'bad.xml').write_text('broken',encoding='utf-8')
        events=queue.Queue()
        scan(self.base,{document_identity(self.snapshot()):'anterior'},events,threading.Event())
        result=None
        while not events.empty():
            kind,data=events.get()
            if kind=='done': result=data
        self.assertEqual(len(result[0]),0)
        self.assertIn('Error',[x['category'] for x in result[1]])
        self.assertIn('Duplicado',[x['category'] for x in result[1]])

    def test_cancel(self):
        self.snapshot(); event=threading.Event(); event.set(); events=queue.Queue()
        scan(self.base,{},events,event)
        self.assertEqual(events.get()[0],'cancelled')

    def test_preferences_isolated_and_persistent(self):
        repo=Repository(self.base/'state.db'); snap=self.snapshot()
        pid=repo.create_processes([snap])[0]
        repo.decide(repo.documents(pid)[0]['id'],'processed','52000000-GASTOS',2)
        self.assertEqual(repo.preference(snap['receiver_id'],snap['issuer_nit'])[0],'52000000-GASTOS')
        self.assertIsNone(repo.preference('OTHER',snap['issuer_nit']))
        repo.delete_process(pid)
        self.assertIsNotNone(repo.preference(snap['receiver_id'],snap['issuer_nit']))
        self.assertEqual(repo.db.execute('SELECT count(*) FROM registry').fetchone()[0],0)
        repo.close()

    def test_atomic_failure_retry_and_dte(self):
        repo=Repository(self.base/'state.db'); pid=repo.create_processes([self.snapshot()])[0]
        repo.decide(repo.documents(pid)[0]['id'],'processed','52000000-GASTOS')
        with patch('fel_core.output_dir',return_value=self.base):
            with patch('fel_core.os.replace',side_effect=PermissionError('locked')):
                with self.assertRaises(PermissionError): export_process(repo,pid)
            self.assertEqual(repo.get_process(pid)['status'],'pending')
            path,_=export_process(repo,pid)
        self.assertIn(',99,',path.read_text(encoding='utf-8-sig'))
        self.assertEqual(repo.db.execute('SELECT count(*) FROM exports').fetchone()[0],1)
        repo.close()

    def test_enter_cancels_before_processing(self):
        view=Mock()
        self.assertEqual(ReviewView._enter(view),'break')
        self.assertEqual([c[0] for c in view.method_calls],['_cancel_auto','process_doc'])

    def test_previous_loads_prior_document(self):
        view=Mock(); view.index=2
        ReviewView.previous(view)
        self.assertEqual(view.index,1); view._show.assert_called_once()

    def test_return_focus_selects_query(self):
        view=Mock()
        ReviewView._restore_search_after_return(view)
        view.search.focus_set.assert_called_once()
        view.search.selection_range.assert_called_once_with(0,'end')

    def test_auto_only_unique_nonempty_query(self):
        view=Mock(); view.app.accounts=('100-A','101-B'); view.auto_var.get.return_value=True
        view.readonly=False; view.search_var.get.return_value='10'
        ReviewView._search_changed(view)
        view._tick_auto.assert_not_called()
        view.search_var.get.return_value='100'; view._delay.return_value=1.2
        ReviewView._search_changed(view)
        view._tick_auto.assert_called_once()

    def test_migration_of_existing_database(self):
        repo=Repository(self.base/'migration.db')
        pid=repo.create_processes([self.snapshot()])[0]
        repo.db.execute('PRAGMA user_version=0'); repo.db.commit(); repo.close()
        reopened=Repository(self.base/'migration.db')
        self.assertEqual(len(reopened.documents(pid)),1)
        self.assertTrue((self.base/'migration.db.pre-v7.bak').exists())
        self.assertEqual(reopened.db.execute('PRAGMA integrity_check').fetchone()[0],'ok')
        reopened.close()

    def test_sales_preserves_original(self):
        from fel_converters import convert_sales
        source=self.base/'sales.xml'; source.write_text(SAMPLE,encoding='utf-8')
        before=source.read_bytes()
        with patch('fel_converters.output_dir',return_value=self.base/'COMPRAS'):
            path,errors=convert_sales([source])
        self.assertTrue(path.exists()); self.assertEqual(errors,[])
        self.assertEqual(source.read_bytes(),before)

    def test_sales_unicode_roundtrip(self):
        import pandas as pd
        from fel_converters import convert_sales
        source=self.base/'unicode.xml'
        description='BAÑO DE ACRÍLICO · micropigmentación · cort?'
        source.write_text(SAMPLE.replace('Papel',description),encoding='utf-8')
        with patch('fel_converters.output_dir',return_value=self.base/'COMPRAS'):
            path,warnings=convert_sales([source])
        report=pd.read_excel(path)
        self.assertEqual(report.iloc[0]['Descripcion'],description)
        self.assertTrue(warnings)
