# Campañas de marketing bancario

Hiber Leandro Veizaga Crespo

Proyecto LI22 del escenario 4. Naive Bayes clasifica respuestas, PCA resume variables y Monte Carlo aprende acciones en una campaña simulada.

## Datos

[Dataset elegido en Kaggle](https://www.kaggle.com/datasets/volodymyrgavrysh/bank-marketing-campaigns-dataset).
El original tiene 41.188 registros, 21 columnas, diez entradas numéricas y diez categóricas. La respuesta `y` indica contratación.
El diccionario original está en `data/raw/bank-additional-names.txt` y su versión sencilla en `docs/diccionario_datos.txt`.

## Ejecutar en CMD

Requiere Python 3.11 o posterior. Probado con Python 3.12.14.

```cmd
python -m venv .venv
.venv\Scripts\activate
python -m pip install -r requirements.txt
python scripts\ejecutar_cuadernos.py
```

Los cuadernos también se abren y ejecutan por separado en Google Colab. Si el CSV no está disponible lo descargan desde Kaggle.
Si Kaggle rechaza una descarga, coloca el CSV en `data/raw/bank-additional-full.csv`.

## Cuadernos

- [01_EDA.ipynb](notebooks/01_EDA.ipynb) — [Abrir en Colab](https://colab.research.google.com/github/Lhvc1018/repositorio-TI26-Veizaga/blob/main/notebooks/01_EDA.ipynb)
- [02_preprocessing.ipynb](notebooks/02_preprocessing.ipynb) — [Abrir en Colab](https://colab.research.google.com/github/Lhvc1018/repositorio-TI26-Veizaga/blob/main/notebooks/02_preprocessing.ipynb)
- [03_supervised_model.ipynb](notebooks/03_supervised_model.ipynb) — [Abrir en Colab](https://colab.research.google.com/github/Lhvc1018/repositorio-TI26-Veizaga/blob/main/notebooks/03_supervised_model.ipynb)
- [04_unsupervised_model.ipynb](notebooks/04_unsupervised_model.ipynb) — [Abrir en Colab](https://colab.research.google.com/github/Lhvc1018/repositorio-TI26-Veizaga/blob/main/notebooks/04_unsupervised_model.ipynb)
- [05_reinforcement_learning.ipynb](notebooks/05_reinforcement_learning.ipynb) — [Abrir en Colab](https://colab.research.google.com/github/Lhvc1018/repositorio-TI26-Veizaga/blob/main/notebooks/05_reinforcement_learning.ipynb)
- [06_model_comparison.ipynb](notebooks/06_model_comparison.ipynb) — [Abrir en Colab](https://colab.research.google.com/github/Lhvc1018/repositorio-TI26-Veizaga/blob/main/notebooks/06_model_comparison.ipynb)

## Entregables

- `docs/informe_final.pdf` e informe editable en Word.
- `docs/presentacion.pdf` para exponer.
- `docs/guia_defensa.pdf` y Word con explicación paso a paso y cambios para clase.
- `evidencias/` contiene gráficos de ejecuciones reales y capturas de los resultados guardados.
- `data/raw/` guarda los datos originales y `data/processed/` los preparados y resultados.

## Decisiones importantes

Se retira `duration` porque se conoce después de llamar. Se ajustan escalado y categorías solo con entrenamiento.
Se conserva `unknown` como dato no reportado y se distingue `pdays=999` mediante una bandera.
PCA usa entradas numéricas sin la etiqueta. Los costos y efectos de promoción de Monte Carlo son supuestos simulados.
Los cuadernos incluyen resultados ejecutados. Para demostrar en Visual Studio Code abre un cuaderno, selecciona el Python de `.venv` y pulsa `Run All`. Los pasos están en `docs/ejecutar_en_vscode.txt`.

## Resultados

Naive Bayes: F1 0,4263 y recall 0,5830. PCA: siete componentes conservan 98,13 % de varianza.
Monte Carlo: recompensa media 2,649 unidades simuladas en 10.000 episodios de evaluación.
La accuracy de siempre no es alta por el desbalance y no detecta positivos.

## Pendientes administrativos

Confirmar la reserva del dataset con el docente. El documento solicita compartir el repositorio con `efrainf.luna@gmail.com`.
Ese correo no identifica por sí solo una cuenta GitHub verificable. Compartirle la URL pública permite lectura.
