"""Run all six notebooks in order, like Kernel → Restart & Run All, and save their outputs.

Usage (from the project folder):  python src/run_notebooks.py
"""
import asyncio
import sys
from pathlib import Path

import nbformat
from nbclient import NotebookClient

if sys.platform == 'win32':   # avoids a known Jupyter kernel problem on Windows
    asyncio.set_event_loop_policy(asyncio.WindowsSelectorEventLoopPolicy())

ROOT = Path(__file__).resolve().parents[1]
NOTEBOOKS = ['01_ingest_profile', '02_clean', '03_transform_eda', '04_inference_tests', '05_models', '06_presentation']

for name in NOTEBOOKS:
    path = ROOT / 'notebooks' / f'{name}.ipynb'
    print('running', path.name, '...')
    nb = nbformat.read(path, as_version=4)
    # a fresh kernel for every notebook, started in the notebooks/ folder
    NotebookClient(nb, timeout=900, kernel_name='python3',
                   resources={'metadata': {'path': str(path.parent)}}).execute()
    nbformat.write(nb, path)

print('done: all notebooks ran without errors; see reports/summary.md')
