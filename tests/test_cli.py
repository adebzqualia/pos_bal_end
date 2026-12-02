"""CLI boundaries must protect source workbooks and existing history."""
import io
import json
from contextlib import redirect_stderr, redirect_stdout
from pathlib import Path
import tempfile
import unittest
from unittest.mock import patch

import run_reporting


class CliTests(unittest.TestCase):
    def invoke(self, args):
        with redirect_stdout(io.StringIO()), redirect_stderr(io.StringIO()):
            return run_reporting.main(args)

    def test_output_inside_input_tree_rejected_before_extraction(self):
        with tempfile.TemporaryDirectory() as root:
            root=Path(root);source=root/'Q3_2026';source.mkdir()
            country=source/'FRANCE.xlsx';country.write_bytes(b'original workbook')
            history=root/'history.json'
            with patch('pipeline.extract.extract_quarter') as extract:
                result=self.invoke(['--input',str(source),'--history',str(history),'--work',str(root/'work'),
                                    '--output',str(country),'--overwrite'])
            self.assertEqual(result,2);extract.assert_not_called()
            self.assertEqual(country.read_bytes(),b'original workbook')
            self.assertFalse(history.exists())

    def test_conflicting_period_rejected(self):
        with tempfile.TemporaryDirectory() as root:
            with patch('pipeline.extract.extract_quarter') as extract:
                result=self.invoke(['--input',str(Path(root)/'Q2_2026'),'--period','2026Q3'])
            self.assertEqual(result,2);extract.assert_not_called()

    def test_file_errors_leave_history_untouched(self):
        with tempfile.TemporaryDirectory() as root:
            root=Path(root);source=root/'Q3_2026';source.mkdir();(source/'FRANCE.xlsx').touch()
            history=root/'history.json';history.write_text(json.dumps({'schema_version':2,'snapshots':{}}))
            original=history.read_bytes()
            batch={'errors':[{'code':'FX_ERROR','message':'wrong date'}],'reports':[]}
            with patch('pipeline.extract.extract_quarter',return_value=batch):
                result=self.invoke(['--input',str(source),'--history',str(history),'--work',str(root/'work')])
            self.assertEqual(result,2);self.assertEqual(history.read_bytes(),original)
            self.assertFalse(history.with_suffix('.json.lock').exists())

    def test_marked_sample_cannot_replace_production_history(self):
        with tempfile.TemporaryDirectory() as root:
            root=Path(root);source=root/'Q3_2026';source.mkdir();(source/'FRANCE.xlsx').touch()
            history=root/'history.json'
            batch={'sample_data':True,'reports':[],'errors':[]}
            with patch('pipeline.extract.extract_quarter',return_value=batch):
                result=self.invoke(['--input',str(source),'--history',str(history),'--work',str(root/'work')])
            self.assertEqual(result,2);self.assertFalse(history.exists())


if __name__=='__main__': unittest.main()
