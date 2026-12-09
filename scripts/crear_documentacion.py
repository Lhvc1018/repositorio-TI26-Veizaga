"""Genera informe y guía desde resultados ya ejecutados. No entrena modelos."""
from pathlib import Path
import json
import hashlib
import platform
import importlib.metadata
import pandas as pd
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Image, PageBreak
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.colors import HexColor
from reportlab.lib.enums import TA_LEFT
from reportlab.lib.utils import ImageReader
from xml.sax.saxutils import escape

ROOT=Path(__file__).resolve().parent.parent
DOCS=ROOT/'docs'
DOCS.mkdir(exist_ok=True)
raw=pd.read_csv(ROOT/'data/raw/bank-additional-full.csv',sep=';')
nb=pd.read_csv(ROOT/'data/processed/metricas_supervisado.csv',index_col=0)
pc=pd.read_csv(ROOT/'data/processed/varianza_pca.csv')
rl=pd.read_csv(ROOT/'data/processed/evaluacion_monte_carlo.csv')
pol=pd.read_csv(ROOT/'data/processed/politica_monte_carlo.csv')
comp=pd.read_csv(ROOT/'data/processed/comparacion_pca_nb.csv')
sens=pd.read_csv(ROOT/'data/processed/sensibilidad_costos.csv')
m=nb.loc['Naive Bayes']

def num(x,n=2): return f'{x:,.{n}f}'.replace(',','X').replace('.',',').replace('X','.')
def pct(x): return num(100*x)+' %'

numericas=[
('age','Edad del cliente en años'),
('duration','Duración de la llamada en segundos. Se excluye de los modelos porque se conoce después de llamar'),
('campaign','Número de contactos de la campaña actual, incluido el registrado. El modelo supone conocido el número del intento planificado'),
('pdays','Días desde el contacto de una campaña anterior. El valor 999 significa que no hubo contacto previo'),
('previous','Número de contactos anteriores a la campaña actual'),
('emp.var.rate','Tasa de variación del empleo. Indicador trimestral del contexto económico'),
('cons.price.idx','Índice de precios al consumidor. Indicador mensual'),
('cons.conf.idx','Índice de confianza del consumidor. Indicador mensual'),
('euribor3m','Tasa Euribor a tres meses. Indicador diario del contexto financiero'),
('nr.employed','Indicador trimestral del número de empleados. Se conserva la escala de la fuente')]
categoricas=[
('job','Tipo de trabajo, por ejemplo admin. o technician'),
('marital','Estado civil. divorced también incluye viudez según la descripción de la fuente'),
('education','Nivel de estudios'),('default','Si registra incumplimiento de crédito'),
('housing','Si tiene préstamo de vivienda'),('loan','Si tiene préstamo personal'),
('contact','Canal de contacto: cellular o telephone'),('month','Mes del contacto'),
('day_of_week','Día de la semana'),('poutcome','Resultado de la campaña anterior: failure, nonexistent o success'),
('y','Respuesta objetivo: yes significa que contrató el depósito a plazo y no que no lo contrató')]

refs=[
'Bishop, C. M. (2006). Pattern recognition and machine learning. Springer. https://www.microsoft.com/en-us/research/publication/pattern-recognition-machine-learning/',
'Hastie, T., Tibshirani, R., & Friedman, J. (2009). The elements of statistical learning: Data mining, inference, and prediction (2nd ed.). Springer. https://doi.org/10.1007/978-0-387-84858-7',
'Sutton, R. S., & Barto, A. G. (2018). Reinforcement learning: An introduction (2nd ed.). MIT Press. https://mitpress.mit.edu/9780262039246/reinforcement-learning/',
'Moro, S., Cortez, P., & Rita, P. (2014). A data-driven approach to predict the success of bank telemarketing. Decision Support Systems, 62, 22–31. https://doi.org/10.1016/j.dss.2014.03.001',
'Gavrysh, V. (s. f.). Bank marketing campaigns dataset: Opening deposit [Conjunto de datos]. Kaggle. https://www.kaggle.com/datasets/volodymyrgavrysh/bank-marketing-campaigns-dataset',
'UCI Machine Learning Repository. (s. f.). Bank Marketing. https://archive.ics.uci.edu/dataset/222/bank+marketing',
'Scikit-learn. (s. f.). Naive Bayes y PCA. https://scikit-learn.org/stable/modules/naive_bayes.html y https://scikit-learn.org/stable/modules/decomposition.html#pca']

# Cada sección corresponde a una página de lectura o a una evidencia.
sections=[
('Proyecto de campañas de marketing bancario',[
'Universidad del Valle', 'Tecnologías Emergentes I',
'Hiber Leandro Veizaga Crespo', 'Docente: Ing. Efrain Luna Mamani',
'LI22. Escenario 4: Efectividad de campañas de marketing',
'Modelos: Naive Bayes, PCA y Monte Carlo',
'Dataset: Bank marketing campaigns dataset | Opening Deposit',
'Fecha de elaboración: 8 de diciembre de 2026',
'Repositorio: https://github.com/Lhvc1018/repositorio-TI26-Veizaga',
'El trabajo estudia la respuesta a campañas bancarias. Clasifica clientes, resume variables y aprende decisiones en una simulación.'],None),
('1 Problema y objetivos',[
'El banco ofrece un depósito a plazo mediante llamadas. Contactar a todos consume recursos y muchas personas no contratan.',
'La pregunta supervisada es si un cliente responderá positivamente. La respuesta y ya está registrada en el histórico.',
'Objetivo general: aplicar los tres enfoques asignados para estudiar la efectividad de las campañas.',
'Objetivos específicos: comprobar los datos, clasificar respuestas con Naive Bayes, resumir las entradas con PCA y evaluar acciones simuladas con Monte Carlo.',
'El archivo no tiene un identificador único de cliente. Una fila representa un registro de campaña, no necesariamente una persona diferente.',
'Los datos corresponden a un banco portugués y están ordenados por fecha entre mayo de 2008 y noviembre de 2010. No describen automáticamente el mercado actual (Moro et al., 2014).',
'El alcance es académico. La simulación no estima efectos causales de promociones y sus recompensas no representan ganancias reales.'],None),
('2 Dataset y requisitos de la práctica',[
'Se descargó el archivo completo de la dirección de Kaggle elegida. El archivo se llama bank-additional-full.csv y usa punto y coma.',
'Resultado comprobado: 41.188 registros y 21 columnas. Contiene diez entradas numéricas y diez categóricas, además de y.',
'Cumple los mínimos de 5.000 registros, 13 columnas, diez numéricas y tres categóricas. La respuesta y no se contó para cumplir las categorías.',
'Requiere preparación: hay etiquetas unknown, 12 filas idénticas, distintas escalas y categorías que deben convertirse a números.',
'La fuente es identificable y se guarda su diccionario original bank-additional-names.txt. UCI identifica los datos y su licencia CC BY 4.0.',
'La tabla original tiene diez numéricas contando duration. Para la predicción se retira duration y se incorpora contactado_antes, una variable derivada de pdays. No se presenta esa variable como original.',
'El dataset es pertinente porque y registra la contratación, las entradas describen cliente y campaña, y el histórico permite construir un entorno de contacto hipotético.',
'La reserva del dataset con el docente sigue pendiente de confirmación. Este archivo no permite comprobar qué eligieron otros equipos.'],None),
('3 Diccionario de variables numéricas',[f'{k}: {v}' for k,v in numericas]+[
'Variable derivada contactado_antes: 1 cuando pdays original no era 999 y 0 cuando nunca hubo contacto anterior.'],None),
('4 Diccionario de categorías',[f'{k}: {v}' for k,v in categoricas]+[
'unknown significa información no reportada. Se conserva como una categoría explícita, sin inventar una respuesta del cliente.'],None),
('5 Análisis exploratorio',[
'El archivo tiene 36.548 respuestas no y 4.640 yes. La clase positiva representa '+pct(4640/41188)+' del original.',
'La clase mayoritaria hace fácil obtener un accuracy alto sin detectar a las personas que contratarían. Por eso se analizan precision, recall, F1 y curvas.',
'Las edades y los contactos no se distribuyen uniformemente. La gráfica agrupa diez o más contactos solo para facilitar la lectura, sin modificar el entrenamiento.',
'No se encontraron celdas vacías de pandas. Sí existen datos no informados con unknown, por ejemplo 8.597 en default y 1.731 en education.'], '01_distribuciones.png'),
('6 Correlaciones y límites del histórico',[
'La correlación compara cómo cambian dos números juntos. Valores próximos a 1 o -1 indican asociación lineal fuerte.',
'Los indicadores económicos se relacionan entre sí. Esa dependencia limita el supuesto de independencia condicional de Naive Bayes.',
'Una asociación no demuestra causalidad. No se concluye que cambiar un indicador económico produzca una contratación.',
'duration se relaciona con el resultado, pero se conoce al terminar la llamada. Incluirla para elegir clientes antes de llamar produciría fuga de información.',
'El registro no incluye costos, ingresos reales por conversión ni asignación experimental de promociones. Esos valores del refuerzo serán supuestos explícitos.'], '02_correlaciones.png'),
('7 Preprocesamiento sin fuga de información',[
'Se eliminan 12 filas idénticas antes de dividir. Quedan 41.176 registros. Es una decisión conservadora: sin identificador no se puede comprobar si eran eventos legítimos idénticos.',
'pdays = 999 se reemplaza por 0 y se agrega contactado_antes. Así se distingue ausencia de contacto de una distancia real de cero días.',
'duration se excluye. y se convierte de no/yes a 0/1. Las entradas no contienen y.',
'La separación estratificada reserva 20 % para prueba: 32.940 registros de entrenamiento y 8.236 de prueba. SEMILLA = 42 repite la selección.',
'Del entrenamiento se reserva otro 25 % para validación: 24.705 registros ajustan candidatos y 8.235 eligen el suavizado. Después se reajusta con todo el entrenamiento.',
'StandardScaler transforma cada número con z = (x - media) / desviación. OneHotEncoder crea indicadores 0/1 para las categorías.',
'Los imputadores son una protección para futuras celdas vacías. En esta ejecución no reemplazan unknown, que permanece como categoría.',
'Las medias, desviaciones, rellenos y categorías se aprenden únicamente en entrenamiento. Los datos de prueba se transforman sin reajustar.',
'La división aleatoria compara registros de períodos mezclados. Una validación temporal futura sería más exigente para afirmar desempeño en nuevas campañas.'],None),
('8 Fundamento de Naive Bayes',[
'Naive Bayes clasifica combinando la frecuencia de cada clase y la evidencia de las entradas. Su supuesto es independencia condicional entre entradas dada la clase (Bishop, 2006).',
'Fórmula: P(y | x) es proporcional a P(y) por el producto de P(x_j | y). Se elige la clase con mayor probabilidad estimada.',
'GaussianNB aproxima cada variable con una distribución normal por clase: densidad proporcional a exp[-(x - media_y)^2 / (2 varianza_y)] / raíz(2 pi varianza_y).',
'El ajuste calcula medias y varianzas por clase, además de sus frecuencias. Maximiza la verosimilitud bajo esas hipótesis y clasifica por máxima probabilidad posterior.',
'var_smoothing agrega estabilidad a varianzas pequeñas. Se compararon 1e-9, 0,001 y 0,1 utilizando F1 en validación. Ganó 1e-9.',
'El umbral principal es 0,50. Cambiarlo modifica la relación entre falsas alarmas y positivos encontrados. Para elegirlo se debe usar validación, no prueba.',
'Ventaja: rápido y fácil de repetir. Limitación: las categorías codificadas son binarias y varias entradas están relacionadas. La distribución normal y la independencia son aproximaciones.',
'predict_proba aporta puntuaciones útiles para ordenar, pero no se afirma que sus probabilidades estén calibradas. Una probabilidad 0,8 no garantiza 80 % de conversión.'],None),
('9 Resultados de clasificación',[
f'Naive Bayes: accuracy {pct(m.accuracy)}, precision {pct(m.precision)}, recall {pct(m.recall)}, F1 {pct(m.F1)} y ROC-AUC {num(m.ROC_AUC,4)}.',
f'PR-AUC reportado como Average Precision: {num(m.PR_AUC_AP,4)}. Es útil con la clase positiva minoritaria.',
'Siempre no: accuracy 88,73 %, recall 0 % y F1 0 %. Ese punto de referencia no encuentra ninguna contratación positiva.',
'Matriz de prueba: 6.239 negativos correctos, 1.069 falsas alarmas, 387 positivos perdidos y 541 positivos encontrados.',
'Precision: de las respuestas positivas que anunció el modelo, 33,60 % eran positivas reales. Recall: encontró 58,30 % de los positivos de prueba.',
'F1 combina precision y recall. El resultado muestra una primera aproximación con falsas alarmas importantes, no un sistema listo para uso real.',
'Fórmulas: accuracy = (VP + VN) / total; precision = VP / (VP + FP); recall = VP / (VP + FN); F1 = 2 precision recall / (precision + recall).',
'ROC-AUC evalúa ordenamiento a distintos umbrales. Average Precision resume precision y recall. Ninguna de estas medidas constituye una ganancia comercial.'], '03_naive_bayes.png'),
('10 PCA y varianza explicada',[
'PCA crea combinaciones de las entradas numéricas para conservar la mayor variación posible en menos dimensiones (Hastie et al., 2009).',
'Se aplicó a diez entradas numéricas preparadas, incluida contactado_antes. Se mantuvo fuera duration. Las categorías no entran en este PCA numérico.',
'Las entradas se estandarizan con entrenamiento. PCA no utiliza y para ajustar. El color de la proyección se agrega después para interpretar.',
'Base matemática: para datos centrados Z, la covarianza es S = Z^T Z / (n - 1). Z^T indica la matriz transpuesta. Los autovectores principales definen las combinaciones ZW.',
'Objetivo: maximizar la varianza proyectada bajo componentes ortogonales. Equivale a minimizar el error de reconstrucción de rango reducido.',
f'Con objetivo de 95 %, se eligieron {len(pc)} componentes que conservan {pct(pc.acumulada.iloc[-1])}. Dos componentes muestran solo {pct(pc.acumulada.iloc[1])}.',
'PC1 resume sobre todo el contexto económico: euribor3m (0,465), emp.var.rate (0,459) y nr.employed (0,454). PC2 destaca el contacto anterior: pdays (0,553) y contactado_antes (0,553). PC3 combina principalmente edad (0,701) y confianza del consumidor (0,622).',
'Las cargas son pesos, no efectos causales. El signo completo puede cambiar sin alterar la solución.',
'PCA reduce dimensiones. No crea grupos de clientes ni evalúa clasificación por sí mismo. Conservar 98,13 % de varianza no significa 98,13 % de aciertos.'], '04_pca.png'),
('11 Entorno de campañas para Monte Carlo',[
'Se construyó un entorno con reset y step. Cada episodio representa una campaña de hasta tres decisiones para un cliente simulado.',
'Estado: segmento e intento. Segmento 0 significa sin éxito anterior y 1 con éxito anterior. Intento va de 0 a 2.',
'Acciones: no contactar, contacto normal o contacto con promoción. No contactar termina el episodio con recompensa 0.',
'Conversión termina el episodio. Un fallo lleva al siguiente intento y reduce la respuesta por fatiga. Tres intentos también terminan el episodio.',
'Probabilidad simulada = mínimo(0,95; tasa histórica del segmento × multiplicador de acción × 0,65^intento).',
'Las tasas iniciales provienen únicamente del entrenamiento. La promoción multiplica la probabilidad por 1,6 como supuesto, no como efecto probado.',
'Supuestos de recompensa: conversión aporta 100 unidades; contacto normal cuesta 10 y promoción cuesta 18. r = 100 × convierte - costo.',
'Ejemplos: una promoción que convierte recompensa 82. Una promoción que falla recompensa -18. Una campaña puede acumular varios costos antes de convertir.',
'No hay evidencia experimental del efecto de promoción en este CSV. El entorno es una herramienta para enseñar decisiones bajo esos supuestos.'],None),
('12 Cómo aprende Monte Carlo',[
'Se usa control Monte Carlo de primera visita. Se espera al final del episodio para conocer su retorno y actualizar las acciones visitadas (Sutton & Barto, 2018).',
'Retorno G_t = r_(t+1) + gamma r_(t+2) + ... hasta terminar. gamma = 1 conserva todas las recompensas del episodio finito.',
'Actualización: N(s,a) aumenta en 1; Q(s,a) = Q(s,a) + [G_t - Q(s,a)] / N(s,a). Q estima el retorno medio.',
'Exploración epsilon-greedy: con epsilon = 0,15 se prueba una acción aleatoria. En caso contrario se elige una acción con mayor Q.',
'Se entrenaron 30.000 episodios. Los estados iniciales del entrenamiento se muestrean para visitar ambos segmentos y todos los intentos.',
'En evaluación todos comienzan en el primer intento, con la proporción histórica de segmentos. Se usan 10.000 episodios nuevos y se elimina la exploración del agente.',
'La política final elige la acción con Q más alto. No se actualiza usando la Q del siguiente estado: eso distingue esta implementación de aprendizaje por diferencia temporal.',
'La media móvil de 1.000 episodios muestra retorno del entrenamiento con exploración y estados iniciales variados. No debe compararse directamente con la media final de evaluación.'],None),
('13 Resultados del entorno simulado',[
f'Monte Carlo obtuvo recompensa media {num(rl.loc[rl.politica=="Monte Carlo","recompensa_media"].iloc[0],3)} por cliente simulado, con margen aproximado de IC 95 % de ±{num(rl.loc[rl.politica=="Monte Carlo","margen_IC95"].iloc[0],3)}.',
'En 10.000 episodios logró 327 conversiones con 345 contactos y recompensa total 26.490 unidades simuladas.',
'No contactar obtuvo 0. Contacto normal permanente obtuvo -6,474 por cliente. Promoción permanente obtuvo -15,358. Azar obtuvo -4,141.',
'La política aprendió a no contactar al segmento sin éxito anterior y ofrecer promoción al de éxito anterior. Esa decisión depende de las tasas y costos definidos.',
'La política evita costos y por eso puede ganar más recompensa aunque convierta menos personas que contactar a todos.',
'El IC aproxima incertidumbre de la simulación condicionada a tasas fijas. No incluye incertidumbre del histórico ni demuestra rentabilidad real.',
'Se evaluaron costos de promoción 12, 18 y 25 manteniendo la misma política. Si cambia el costo de producción, conviene reentrenar y volver a evaluar.'], '05_monte_carlo.png'),
('14 Comparación e interpretación',[
'Naive Bayes responde quién podría contratar. Se evalúa con errores de clasificación y discriminación.',
'PCA resume la variación numérica. Se evalúa con varianza explicada y cargas de sus componentes.',
'Monte Carlo elige acciones en una dinámica simulada. Se evalúa con retorno, costos de contacto y conversiones simuladas.',
'Estas medidas no comparten unidad. No se ordenan F1, varianza y recompensa para anunciar un ganador único.',
'Comparación adicional sobre las mismas entradas numéricas: NB numérico F1 0,4242 y NB numérico con PCA F1 0,4448.',
'Esta comparación no equivale al NB principal con categorías. No demuestra que PCA siempre mejore la clasificación. La prueba no selecciona parámetros.',
'Relación práctica: el clasificador orienta el estudio de respuestas, PCA ayuda a entender redundancias y el simulador explora costos bajo hipótesis.'],None),
('15 Conclusiones y mejoras',[
'El dataset cumple los requisitos de tamaño y tipos. La preparación identifica información no reportada y evita usar duration para anticipar llamadas.',
'Naive Bayes encuentra parte de la clase positiva, pero sus falsas alarmas son altas. El resultado requiere mejora y validación antes de una aplicación real.',
'PCA conserva 98,13 % de variación con siete componentes. Resume redundancias sin convertirlas en segmentos ni en precisión de predicción.',
'Monte Carlo aprende una política con retorno positivo dentro del entorno diseñado. La utilidad depende de costos y probabilidades supuestos.',
'Mejoras: validar por tiempo, revisar calibración y umbral usando validación, estudiar variables redundantes y ampliar sensibilidad del simulador.',
'La ausencia de identificadores y fechas exactas limita controles por cliente y evaluación temporal detallada. El dataset registra contratación, no satisfacción ni monto invertido.',
'Para trabajo real se necesitan costos, respuestas a acciones comparables y una evaluación prospectiva. No se utiliza esta entrega para decidir sobre personas reales.',
'Pendientes administrativos: confirmar reserva del dataset y acceso del docente al repositorio. El correo solicitado es efrainf.luna@gmail.com.'],None),
('16 Referencias bibliográficas',refs,None)]

def build_document(name, sections):
    d=Document()
    d.core_properties.author='Hiber Leandro Veizaga Crespo'
    d.core_properties.title=sections[0][0]
    d.core_properties.comments=''
    sec=d.sections[0]
    sec.page_width=Inches(8.5); sec.page_height=Inches(11)
    sec.top_margin=sec.bottom_margin=Inches(.65)
    sec.left_margin=sec.right_margin=Inches(.75)
    normal=d.styles['Normal']; normal.font.name='Arial'; normal.font.size=Pt(12)
    normal.paragraph_format.space_after=Pt(7)
    normal.paragraph_format.line_spacing=1.08
    foot=sec.footer.paragraphs[0]; foot.alignment=2
    foot.add_run('LI22  ')
    field=OxmlElement('w:fldSimple'); field.set(qn('w:instr'),'PAGE'); foot._p.append(field)
    for index,(title,paragraphs,img) in enumerate(sections):
        if index: d.add_page_break()
        p=d.add_paragraph(); p.paragraph_format.keep_with_next=True
        r=p.add_run(title); r.bold=True; r.font.color.rgb=RGBColor.from_string('16385B'); r.font.size=Pt(14)
        for text in paragraphs: d.add_paragraph(text)
        if img: d.add_picture(str(ROOT/'evidencias'/img),width=Inches(6.9))
    d.save(DOCS/(name+'.docx'))
    styles=getSampleStyleSheet()
    styles.add(ParagraphStyle(name='BodyLI',fontName='Helvetica',fontSize=11.5,leading=15,spaceAfter=9))
    styles.add(ParagraphStyle(name='TitleLI',fontName='Helvetica-Bold',fontSize=16,leading=20,textColor=HexColor('#16385B'),spaceAfter=14))
    story=[]
    for index,(title,paragraphs,img) in enumerate(sections):
        if index: story.append(PageBreak())
        story.append(Paragraph(escape(title),styles['TitleLI']))
        for text in paragraphs: story.append(Paragraph(escape(text),styles['BodyLI']))
        if img:
            path=ROOT/'evidencias'/img
            w,h=ImageReader(str(path)).getSize()
            story.append(Spacer(1,6)); story.append(Image(str(path),width=490,height=490*h/w))
    def footer(c,doc):
        c.setFont('Helvetica',9); c.setFillColor(HexColor('#516779'))
        c.drawRightString(558,25,'LI22   '+str(doc.page))
    SimpleDocTemplate(str(DOCS/(name+'.pdf')),pagesize=(612,792),leftMargin=54,rightMargin=54,topMargin=42,bottomMargin=42).build(story,onFirstPage=footer,onLaterPages=footer)

for number, title, description, filename in [
    (17, 'Captura de Naive Bayes', 'Se observan las métricas, la matriz de confusión y las curvas del clasificador.', '01_naive_bayes.png'),
    (18, 'Captura de PCA', 'Se observan los pesos de las variables, la varianza acumulada y la proyección de prueba.', '02_pca.png'),
    (19, 'Captura de Monte Carlo', 'Se observan las estrategias comparadas y las curvas del entorno simulado.', '03_monte_carlo.png')]:
    if (ROOT/'evidencias/vscode'/filename).exists():
        sections.append((f'{number} {title}', [description, 'Captura completa de la ejecución del cuaderno en Visual Studio Code. Se utiliza el entorno Python local del proyecto. La barra de tareas y la hora permanecen visibles. Los PNG originales están en evidencias/vscode/.'], 'vscode/'+filename))
    elif (ROOT/'evidencias/capturas'/filename).exists():
        sections.append((f'{number} {title}', [description, 'Captura completa de la vista de GitHub con los resultados guardados de una ejecución local. La barra de tareas y la hora permanecen visibles. Los archivos PNG originales están en evidencias/capturas/.'], 'capturas/'+filename))
build_document('informe_final',sections)

guide=[
('Guía para defender y modificar el proyecto',[
'Esta guía es para practicar. El informe es la entrega formal. Los seis cuadernos conservan el código que ejecuta cada etapa.',
'Explicación inicial: «Mi escenario es efectividad de campañas. Uso Naive Bayes para clasificar respuestas, PCA para resumir medidas y Monte Carlo para aprender decisiones simuladas».',
'No memorices porcentajes sin su significado. Una contratación positiva es y = yes. Una campaña es el proceso de contactar para ofrecer el depósito.',
'Datos: 41.188 filas originales, 21 columnas, diez numéricas y diez categóricas sin contar y. Después de quitar 12 duplicados quedan 41.176.',
'Los únicos campos de configuración que normalmente necesitas están al principio: SEMILLA y PORCENTAJE_PRUEBA. Cada notebook puede ejecutarse por separado.',
'Para usar Colab abre el enlace de su cuaderno en README. Ejecuta desde la primera celda. Si Kaggle falla, sube el CSV a data/raw.',
'Regla para los cambios: modifica el parámetro, ejecuta de nuevo el cuaderno y explica qué cambió. No cambies los resultados escritos a mano.'],None),
('1 Qué decir del dataset',[
'«Son registros de llamadas de un banco portugués. La respuesta dice si se contrató un depósito a plazo».',
'Un depósito a plazo es un producto donde el cliente deja dinero durante un período acordado. El trabajo estudia contratación, no monto ni rentabilidad real.',
'«Lo elegí porque cumple los mínimos y contiene características del cliente, antecedentes y respuesta conocida».',
'Numéricas: medidas o conteos. Categóricas: nombres o alternativas como trabajo, día o canal.',
'unknown es dato no reportado. No significa no. pdays = 999 indica que no hubo contacto anterior.',
'duration mide duración de la llamada. Se elimina porque al decidir antes de llamar todavía no existe esa información.',
'«No puedo asegurar que cada fila sea un cliente distinto porque no hay identificador».',
'Debes confirmar con el docente la reserva. Cambiar de enlace no vuelve diferente al mismo dataset.'],None),
('2 Entender el cuaderno 01 EDA',[
'EDA significa revisar los datos antes de modelar. No crea todavía un predictor.',
'Path localiza carpetas. pandas lee y maneja tablas. numpy realiza operaciones numéricas. matplotlib dibuja gráficos.',
'pd.read_csv lee el CSV. sep=";" indica punto y coma. shape informa filas y columnas. head muestra ejemplos.',
'select_dtypes separa columnas numéricas. Las demás entradas se cuentan como categorías. Se excluye y del conteo de entradas.',
'isna cuenta celdas vacías. eq("unknown") cuenta faltantes codificados. duplicated busca filas completas repetidas.',
'value_counts cuenta respuestas. normalize=True las convierte en proporciones. describe muestra promedio, mínimo y máximo.',
'En las gráficas, el conteo de no es mayor. Esa diferencia explica por qué accuracy puede engañar.',
'La correlación describe asociación lineal. No prueba una causa. Los indicadores económicos relacionados explican por qué PCA puede resumir información.'],None),
('3 Entender el cuaderno 02 Preparación',[
'drop_duplicates elimina filas idénticas. copy crea una tabla independiente para no cambiar el original.',
'contactado_antes vale 1 si pdays no era 999. Después pdays = 999 pasa a 0. La bandera conserva el significado del cambio.',
'X es la información que recibe el modelo. y es la respuesta que intentamos acertar. duration e y se quitan de X.',
'map convierte no en 0 y yes en 1. No transforma una variable de respuesta en entrada.',
'train_test_split separa datos. test_size = 0.20 reserva 20 %. stratify = y mantiene proporciones parecidas de sí y no.',
'SEMILLA = 42 permite repetir la misma selección. Otro número cambia la selección, no mejora mágicamente el modelo.',
'SimpleImputer rellena vacíos si aparecen. StandardScaler pone las medidas en escalas comparables. OneHotEncoder transforma categorías en columnas 0/1.',
'Pipeline une preparación y modelo. fit aprende parámetros. transform aplica lo aprendido. En prueba se utiliza transform, sin volver a aprender.',
'¿Por qué no escalar antes de separar? Porque las medias de prueba se filtrarían hacia el entrenamiento.'],None),
('4 Entender Naive Bayes sin complicarse',[
'«Aprende cómo son los ejemplos sí y no y combina esa evidencia para clasificar otro registro».',
'P(y) es la frecuencia inicial de cada clase. P(x_j | y) expresa qué tan compatible es una entrada con esa clase.',
'Naive significa que supone independencia de las entradas una vez conocida la clase. No significa que todos los datos sean independientes de cualquier forma.',
'GaussianNB usa una curva normal por entrada y clase. En categorías binarias esta curva es una aproximación imperfecta.',
'var_smoothing evita problemas con varianzas muy pequeñas. Se elige entre tres valores usando validación interna.',
'Se entrena con 24.705 filas, se elige el parámetro con 8.235 y se reajusta con 32.940. La prueba final tiene 8.236.',
'predict_proba da una puntuación entre 0 y 1. UMBRAL = 0.50 anuncia sí cuando la puntuación es al menos 0,50.',
'Un umbral menor suele anunciar más sí. Puede encontrar más positivos y también causar más falsas alarmas.',
'Las probabilidades de NB no están calibradas. No las presentes como certezas de negocio.'],None),
('5 Explicar las métricas de clasificación',[
'VP: anunció sí y era sí. VN: anunció no y era no. FP: anunció sí pero era no. FN: anunció no pero era sí.',
'Accuracy es la proporción total acertada. Aquí NB tuvo 82,32 %. La mayoría no hace que siempre no alcance 88,73 %.',
'Precision responde: de los sí que anuncié, ¿cuántos eran verdaderos? Resultado: 33,60 %.',
'Recall responde: de los sí reales, ¿cuántos encontré? Resultado: 58,30 %.',
'F1 equilibra precision y recall. Resultado: 42,63 %. No significa porcentaje de clientes que contrataron.',
'ROC-AUC es 0,7761 y resume ordenamiento a distintos umbrales. Average Precision es 0,3597 y mira precision-recall con énfasis en los positivos.',
'«El modelo encuentra más positivos que siempre no, pero produce muchas falsas alarmas. Todavía necesita mejoras».',
'Para marketing, la elección entre precision y recall depende del costo de llamar y del valor de una conversión. No se decide solo con accuracy.'],None),
('6 Entender PCA y sus componentes',[
'«PCA resume varias medidas numéricas en unas combinaciones llamadas componentes».',
'Primero estandarizo porque una medida grande no debe dominar solo por su unidad.',
'PCA recibe diez entradas numéricas preparadas y no recibe y. Las categorías quedan fuera de este PCA numérico.',
'VARIANZA_OBJETIVO = 0.95 significa conservar al menos 95 % de la variación numérica de entrenamiento.',
'El resultado seleccionó siete componentes y conservó 98,13 %. Se supera 95 % porque no se puede tomar una fracción de componente.',
'Dos componentes de la gráfica conservan 59,38 %. Esa vista pierde información respecto a las siete dimensiones.',
'Los pesos muestran qué columnas forman cada componente. PC1 resume principalmente el contexto económico. PC2 resume el contacto anterior. PC3 combina edad y confianza del consumidor. El signo puede invertirse sin cambiar lo esencial.',
'PCA no crea grupos. El color de los puntos usa la respuesta después del ajuste únicamente para interpretar.',
'Varianza explicada no es precisión. PCA puede conservar mucha información sin mejorar la predicción.'],None),
('7 Entender la campaña simulada',[
'«El CSV no es un juego interactivo. Construí un entorno que responde a las acciones del agente».',
'Estado = (segmento, intento). Un segmento tiene éxito en campaña anterior y el otro no. Hay hasta tres intentos.',
'Acciones: no contactar, contactar normal o contactar con promoción.',
'reset inicia un episodio. step recibe una acción, produce una recompensa y devuelve el siguiente estado.',
'Si convierte termina. Si no convierte se puede intentar otra vez hasta el máximo. No contactar termina con recompensa cero.',
'Los valores 100, 10 y 18 son unidades simuladas. Una conversión aporta 100 y una llamada normal cuesta 10.',
'Si una promoción convierte: 100 - 18 = 82. Si falla: 0 - 18 = -18.',
'El historial fija tasas iniciales. El multiplicador 1,6 y la fatiga 0,65 son supuestos. El CSV no demuestra que una promoción cause ese cambio.',
'Nunca presentes el retorno como ganancia real del banco.'],None),
('8 Cómo funciona Monte Carlo',[
'«Pruebo una campaña completa y al final sumo sus recompensas. Con muchos ejemplos aprendo qué acciones convienen».',
'Q guarda el retorno medio de cada estado y acción. visitas cuenta cuántos ejemplos forman ese promedio.',
'EPSILON = 0.15 hace que 15 % de las decisiones prueben una acción aleatoria. En las demás se elige un Q alto.',
'GAMMA = 1 suma todas las recompensas sin disminuir las futuras. Los episodios terminan, por eso no hay una suma infinita.',
'Se recorren los pasos al revés para calcular cuánto retorno quedó después de cada acción.',
'La actualización usa el promedio: Q nuevo = Q anterior + (retorno - Q anterior) / visitas.',
'El conjunto vistos evita actualizar dos veces el mismo par en un episodio. Esta es la versión de primera visita.',
'Al entrenar se comienza en estados variados para practicar todos. Al evaluar se inicia en el primer intento con pesos históricos.',
'«Es Monte Carlo porque espera el retorno del episodio. No usa la Q del siguiente estado para actualizar».'],None),
('9 Defender resultados y limitaciones',[
'En 10.000 episodios de evaluación, Monte Carlo obtuvo 2,649 unidades por cliente y 327 conversiones con 345 contactos.',
'«La política evita clientes costosos bajo mis supuestos. Por eso puede mejorar retorno aunque convierta menos personas».',
'El segmento sin éxito anterior elige no contactar. El segmento con éxito anterior elige promoción. Cambiar costos o tasas puede cambiar esa política.',
'Las políticas de comparación son no contactar, contacto normal permanente, promoción permanente y azar.',
'El intervalo de confianza describe variación de episodios simulados. No demuestra una rentabilidad garantizada ni contempla todas las dudas del mundo real.',
'No comparo 42,63 % de F1 con 98,13 % de varianza y 2,649 de recompensa como si fueran tres notas iguales.',
'Limitaciones principales: registros antiguos, ausencia de identificador, división aleatoria, supuestos de NB y costos simulados.',
'Mejoraría la validación temporal, la calibración del clasificador y los supuestos de campaña con datos reales.'],None),
('10 Cambios fáciles que pueden pedir en clase',[
'Reservar 30 % para prueba: cambia PORCENTAJE_PRUEBA = 0.30 en la primera celda y reejecuta desde el inicio.',
'Cambiar semilla: modifica SEMILLA. Explica que cambia la selección aleatoria y por eso pueden variar los resultados.',
'Probar otro suavizado: añade un valor a SUAVIZADOS en el cuaderno 03 y reejecuta desde su celda 5.',
'Anunciar más sí: baja UMBRAL en 03. Reejecuta selección y evaluación. Explica falsas alarmas y recall. Selecciona con validación.',
'Conservar 90 % en PCA: cambia VARIANZA_OBJETIVO = 0.90 en 04. Reejecuta y mira cuántos componentes necesita.',
'PCA con dos componentes: cambia n_components=2 para una demostración. Reporta su varianza real y no afirmes que conserva 95 %.',
'Entrenar menos episodios: cambia EPISODIOS = 10000 en 05. Vuelve a ejecutar desde la celda 3.',
'Subir costo de promoción: cambia COSTOS[2] o la lista COSTOS. Para aprender otra política reejecuta entrenamiento y evaluación.',
'Cambiar ingreso por conversión: modifica INGRESO_CONVERSION. Es una hipótesis del entorno, no una modificación del histórico.',
'Cambiar intentos: modifica MAX_INTENTOS antes de crear Q. Reejecuta desde los parámetros para que las dimensiones coincidan.'],None),
('11 Orden para demostrar y preguntas rápidas',[
'Abre primero 01 para mostrar requisitos y calidad. Después 02 para explicar que se prepara sin mirar la prueba.',
'Ejecuta 03 y señala matriz, precision y recall. Ejecuta 04 y distingue componentes de grupos.',
'Ejecuta 05 y muestra estados, acciones, recompensa y curva. Termina con 06 para comparar propósitos.',
'¿Por qué no duration? Porque se conoce al terminar la llamada y la decisión es anterior.',
'¿Por qué unknown no se convierte en no? Porque no conocer un dato no equivale a una respuesta negativa.',
'¿Cómo cumples diez numéricas al quitar duration? El original cumple con diez y el modelo usa nueve originales más una bandera derivada.',
'¿PCA conoce la respuesta? No. Se puede colorear después sin usarla para ajustar.',
'¿Hay un modelo ganador? No hay un ganador entre tareas distintas. Cada uno responde una pregunta diferente.',
'¿La promoción funciona de verdad? Este trabajo no lo demuestra. Su efecto en el entorno se eligió como supuesto.',
'¿Los cuadernos tienen resultados reales? Sí, contienen salidas de ejecución local. No se presenta esa ejecución como una sesión de Colab.'],None)]
guide.insert(1, ('Preparar la demostración en Visual Studio Code', [
'Abre la carpeta repositorio-TI26-Veizaga. Usa las extensiones Python y Jupyter. En este equipo ya están instaladas.',
'Abre 03_supervised_model.ipynb. Selecciona arriba a la derecha el Python de .venv. Es el entorno que contiene las librerías del proyecto.',
'Run All ejecuta todas las celdas en orden. El triángulo de una celda ejecuta solamente esa parte. El número entre corchetes indica el orden de ejecución.',
'Espera hasta que termine. Si aparece un error rojo, lee el mensaje y no presentes resultados viejos como si pertenecieran a la nueva ejecución.',
'Muestra las métricas y explica qué significan. Repite con 04 para PCA y con 05 para Monte Carlo.',
'Ctrl+S guarda el cuaderno y sus resultados. Reiniciar el kernel borra variables temporales. Después de reiniciar debes ejecutar desde el principio.',
'Para cambiar algo modifica un parámetro y ejecuta de nuevo las celdas que dependen de él. Lo más sencillo para practicar es volver a ejecutar todo.',
'No necesitas Docker ni CMD durante esta demostración. Necesitas Visual Studio Code, el entorno Python y los archivos del proyecto.'
], None))
build_document('guia_defensa',guide)

# Diccionario y procedencia en texto para consultar desde GitHub.
dictionary='# Diccionario de datos\n\nFuente: bank-additional-names.txt y UCI Bank Marketing.\n\n'
dictionary+='\n'.join(f'- `{k}`: {v}.' for k,v in numericas+categoricas)
dictionary+='\n\n`contactado_antes` se deriva de pdays y no es una columna original.\n'
(DOCS/'diccionario_datos.txt').write_text(dictionary.replace('# ','').replace('`',''),encoding='utf8')
source={'dataset_url':'https://www.kaggle.com/datasets/volodymyrgavrysh/bank-marketing-campaigns-dataset',
        'download_date':'2026-12-08','rows':len(raw),'columns':len(raw.columns),
        'sha256':hashlib.sha256((ROOT/'data/raw/bank-additional-full.csv').read_bytes()).hexdigest(),
        'source_description':'data/raw/bank-additional-names.txt','license':'CC BY 4.0 según UCI'}
(ROOT/'data/raw/procedencia.json').write_text(json.dumps(source,ensure_ascii=False,indent=2),encoding='utf8')
packages=['numpy','pandas','matplotlib','scikit-learn','nbformat','nbclient','ipykernel']
(ROOT/'requirements.txt').write_text('\n'.join(p+'=='+importlib.metadata.version(p) for p in packages)+'\n',encoding='utf8')
(ROOT/'requirements_documentos.txt').write_text('python-docx==1.2.0\nreportlab==4.4.9\n',encoding='utf8')
readme='''# Campañas de marketing bancario

Hiber Leandro Veizaga Crespo

Proyecto LI22 del escenario 4. Naive Bayes clasifica respuestas, PCA resume variables y Monte Carlo aprende acciones en una campaña simulada.

## Datos

[Dataset elegido en Kaggle](https://www.kaggle.com/datasets/volodymyrgavrysh/bank-marketing-campaigns-dataset).
El original tiene 41.188 registros, 21 columnas, diez entradas numéricas y diez categóricas. La respuesta `y` indica contratación.
El diccionario original está en `data/raw/bank-additional-names.txt` y su versión sencilla en `docs/diccionario_datos.txt`.

## Ejecutar en CMD

Requiere Python 3.11 o posterior. Probado con Python {python}.

```cmd
python -m venv .venv
.venv\\Scripts\\activate
python -m pip install -r requirements.txt
python scripts\\ejecutar_cuadernos.py
```

Los cuadernos también se abren y ejecutan por separado en Google Colab. Si el CSV no está disponible lo descargan desde Kaggle.
Si Kaggle rechaza una descarga, coloca el CSV en `data/raw/bank-additional-full.csv`.

## Cuadernos

'''.format(python=platform.python_version())
for file in sorted((ROOT/'notebooks').glob('*.ipynb')):
    readme+=f'- [{file.name}](notebooks/{file.name}) — [Abrir en Colab](https://colab.research.google.com/github/Lhvc1018/repositorio-TI26-Veizaga/blob/main/notebooks/{file.name})\n'
readme+='''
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
'''
(ROOT/'README.md').write_text(readme,encoding='utf8')
print('Informe, guía, diccionario y README preparados')
