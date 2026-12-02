"""Run only step 2: fill the editable Excel report from stored history."""
import sys
from run_reporting import main

if __name__=='__main__': raise SystemExit(main(['--step','report',*sys.argv[1:]]))
