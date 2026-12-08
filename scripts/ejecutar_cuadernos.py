"""Ejecuta los seis cuadernos y guarda sus resultados reales."""
import json
import os
import sys
from pathlib import Path

import nbformat
from nbclient import NotebookClient

raiz = Path(__file__).resolve().parent.parent
kernel = raiz / '.qa/kernels/li22'
kernel.mkdir(parents=True, exist_ok=True)
(kernel / 'kernel.json').write_text(json.dumps({
    'argv': [sys.executable, '-m', 'ipykernel_launcher', '-f', '{connection_file}'],
    'display_name': 'LI22 Python', 'language': 'python'}), encoding='utf8')
os.environ['JUPYTER_PATH'] = str(raiz / '.qa')
for ruta in sorted((raiz / 'notebooks').glob('*.ipynb')):
    if len(sys.argv) > 1 and not any(ruta.name.startswith(x) for x in sys.argv[1:]):
        continue
    print('Ejecutando', ruta.name, flush=True)
    nb = nbformat.read(ruta, as_version=4)
    cliente = NotebookClient(nb, timeout=600, kernel_name='li22',
                             resources={'metadata': {'path': str(raiz)}})
    cliente.execute()
    nbformat.write(nb, ruta)
    ejecutadas = sum(c.cell_type == 'code' and c.execution_count is not None for c in nb.cells)
    print('Correcto:', ruta.name, ejecutadas, 'celdas', flush=True)
