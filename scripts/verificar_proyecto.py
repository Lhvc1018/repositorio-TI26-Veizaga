"""Comprueba integridad, cuadernos ejecutados y reglas del entorno."""
from pathlib import Path
import json
import pandas as pd
import numpy as np

raiz=Path(__file__).resolve().parent.parent
raw=pd.read_csv(raiz/'data/raw/bank-additional-full.csv',sep=';')
train=pd.read_csv(raiz/'data/processed/entrenamiento.csv')
test=pd.read_csv(raiz/'data/processed/prueba.csv')
assert raw.shape==(41188,21)
assert raw.select_dtypes(include='number').shape[1]==10
assert len(train)+len(test)==len(raw.drop_duplicates())
assert 'duration' not in train and 'duration' not in test
indices_train=pd.read_csv(raiz/'data/processed/indices_entrenamiento.csv').fila_original
indices_test=pd.read_csv(raiz/'data/processed/indices_prueba.csv').fila_original
assert set(indices_train).isdisjoint(set(indices_test))
assert set(indices_train).union(set(indices_test))==set(raw.drop_duplicates().index)
executed=0
for p in (raiz/'notebooks').glob('*.ipynb'):
    nb=json.loads(p.read_text(encoding='utf8'))
    for cell in nb['cells']:
        if cell['cell_type']=='code':
            assert cell['execution_count'] is not None,p.name
            assert not any(out['output_type']=='error' for out in cell['outputs']),p.name
            executed+=1
assert np.load(raiz/'data/processed/visitas_monte_carlo.npy').min()>0
pca=pd.read_csv(raiz/'data/processed/varianza_pca.csv')
assert pca.acumulada.iloc[-1]>=.95
# Ejecutar la definición real del entorno con tasas controladas.
nb=json.loads((raiz/'notebooks/05_reinforcement_learning.ipynb').read_text(encoding='utf8'))
envcode=next(''.join(c['source']) for c in nb['cells'] if c['cell_type']=='code' and ''.join(c['source']).startswith('class Campania:'))
envcode=envcode.split('entorno = Campania')[0]
scope={'np':np,'pesos_segmentos':np.array([1.,0.]),'tasas':np.array([0.,0.]),
       'MAX_INTENTOS':3,'MULTIPLICADORES':[0.,1.,1.6],'FATIGA':.65,
       'INGRESO_CONVERSION':100.,'COSTOS':[0.,10.,18.]}
exec(envcode,scope)
env=scope['Campania'](42)
env.reset()
assert env.step(0)==(None,0.,True,False)
env.reset()
for i in range(3):
    state,reward,done,converted=env.step(1)
    assert reward==-10 and not converted and done==(i==2)
try:
    env.step(1)
    raise AssertionError('Debió rechazar pasos después de terminar')
except ValueError:
    pass
print('Correcto: datos, separación por índices sin registros compartidos,',executed,'celdas ejecutadas y reglas de Monte Carlo')
