"""One-time import of the previous history JSON; never deletes the original."""
import argparse
from pathlib import Path
from pipeline.history import read_json, write_json
from pipeline.legacy import migrate_history


def main():
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument('source',type=Path)
    parser.add_argument('--output',type=Path,default=Path(__file__).resolve().parent/'data/history.json')
    args=parser.parse_args()
    if args.output.exists(): parser.error('Output already exists; choose a fresh path.')
    converted=migrate_history(read_json(args.source))
    write_json(args.output,converted)
    print(f'Imported {len(converted["snapshots"])} quarters into {args.output}')


if __name__=='__main__': main()
