"""Run only step 1: extract workbooks and update the versioned history."""
import sys
from run_reporting import main

if __name__=='__main__': raise SystemExit(main(['--step','extract',*sys.argv[1:]]))
