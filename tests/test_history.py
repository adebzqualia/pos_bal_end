"""History writes and same-quarter merge boundaries, using temporary stores."""
import copy
from pathlib import Path
import tempfile
import unittest
from unittest.mock import patch

from pipeline.history import history_lock, load_history, merge_snapshot, read_json, save_history, write_json


def snapshot(period='2026Q2', countries=None, raw=None):
    dates={'2026Q1':'2026-03-31','2026Q2':'2026-06-30','2026Q3':'2026-09-30'}
    return {'period':period,'date':dates[period], 'fx':{'EUR':1},
            'countries':countries if countries is not None else {'FR':{'id':'FR','value':10}},
            'raw_reports':raw if raw is not None else [{'entity':'France','value':10}], 'issues':[]}


class HistoryTests(unittest.TestCase):
    def test_import_replaces_whole_country_not_individual_fields(self):
        old={'schema_version':2,'snapshots':{'2026Q2':snapshot(countries={'FR':{'id':'FR','value':1,'stale':99}})}}
        fresh=snapshot(countries={'FR':{'id':'FR','value':2}})
        result=merge_snapshot(old,fresh)
        self.assertEqual(result['snapshots']['2026Q2']['countries']['FR'],{'id':'FR','value':2})
        self.assertEqual(old['snapshots']['2026Q2']['countries']['FR']['stale'],99)

    def test_missing_current_country_never_filled_from_prior_quarter(self):
        old={'schema_version':2,'snapshots':{'2026Q1':snapshot('2026Q1',{'FR':{'id':'FR'},'BE':{'id':'BE'}})}}
        before=copy.deepcopy(old)
        result=merge_snapshot(old,snapshot())
        self.assertEqual(set(result['snapshots']['2026Q2']['countries']),{'FR'})
        self.assertEqual(result['snapshots']['2026Q1'],before['snapshots']['2026Q1'])

    def test_same_quarter_missing_country_and_raw_evidence_survive_reimports(self):
        old={'schema_version':2,'snapshots':{'2026Q2':snapshot(countries={'FR':{'id':'FR','value':1},'BE':{'id':'BE','value':2}},
             raw=[{'entity':'France','value':1},{'entity':'Belgium','value':2}])}}
        imported=snapshot(countries={'FR':{'id':'FR','value':3}},raw=[{'entity':'France','value':3}])
        first=merge_snapshot(old,imported)
        second=merge_snapshot(first,imported)
        self.assertEqual(second['snapshots']['2026Q2']['countries']['BE']['value'],2)
        self.assertIn({'entity':'Belgium','value':2},second['snapshots']['2026Q2']['retained_source_reports'])
        self.assertEqual(first,second,'Reimporting identical partial input must not create another history revision')

    def test_invalid_quarter_empty_import_and_wrong_date_rejected(self):
        h={'schema_version':2,'snapshots':{}}
        for bad in [dict(snapshot(),period='2026Q9'),dict(snapshot(),date='2026-07-01'),dict(snapshot(),countries={})]:
            with self.assertRaises(ValueError): merge_snapshot(h,bad)

    def test_atomic_save_and_backup_preserve_previous_bytes(self):
        with tempfile.TemporaryDirectory() as tmp:
            path=Path(tmp)/'history.json'
            first={'schema_version':2,'snapshots':{'2026Q1':snapshot('2026Q1')}}
            self.assertTrue(save_history(path,first)['changed'])
            original=path.read_bytes()
            self.assertEqual(save_history(path,first),{'changed':False,'backup':None})
            changed=merge_snapshot(first,snapshot())
            result=save_history(path,changed)
            self.assertEqual(Path(result['backup']).read_bytes(),original)
            self.assertEqual(load_history(path),changed)
            self.assertEqual(len(list((Path(tmp)/'versions').glob('*.json'))),1)

    def test_failed_replace_and_invalid_json_leave_old_store_intact(self):
        with tempfile.TemporaryDirectory() as tmp:
            path=Path(tmp)/'history.json';write_json(path,{'valid':True});original=path.read_bytes()
            with patch('pipeline.history.os.replace',side_effect=OSError('simulated unavailable destination')):
                with self.assertRaises(OSError):write_json(path,{'valid':False})
            self.assertEqual(path.read_bytes(),original)
            self.assertEqual(list(Path(tmp).glob('*.tmp')),[])
            with self.assertRaises(ValueError):write_json(path,{'value':float('nan')})
            self.assertEqual(path.read_bytes(),original)

    def test_exclusive_lock_released_after_exception(self):
        with tempfile.TemporaryDirectory() as tmp:
            path=Path(tmp)/'history.json'
            with self.assertRaises(RuntimeError):
                with history_lock(path):
                    with self.assertRaises(ValueError):
                        with history_lock(path):pass
                    raise RuntimeError('simulated calculation error')
            self.assertFalse(path.with_suffix('.json.lock').exists())
            with history_lock(path):pass

    def test_load_rejects_old_schema_but_absent_store_is_empty(self):
        with tempfile.TemporaryDirectory() as tmp:
            path=Path(tmp)/'history.json'
            self.assertEqual(load_history(path),{'schema_version':2,'snapshots':{}})
            write_json(path,{'schema_version':1,'snapshots':{}})
            with self.assertRaises(ValueError):load_history(path)


if __name__=='__main__':unittest.main()
