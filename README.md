# Análisis mecánico de apósitos de alginato-miel

## Descripción

Este repositorio contiene el código fuente desarrollado en Python para el procesamiento y análisis de los ensayos de tracción realizados en apósitos experimentales de alginato-miel.

El programa permite normalizar las curvas experimentales, calcular propiedades mecánicas, realizar regresiones lineales, evaluar la relación entre el módulo de Young aparente y la humedad residual, generar visualizaciones y exportar los resultados a archivos Excel y CSV.

## Metodología de procesamiento

El código contempla:

- Detección automática del inicio efectivo de carga.
- Corrección de deformación y esfuerzo.
- Cálculo del módulo de Young aparente mediante regresión lineal entre 0 y 5 % de deformación.
- Determinación del esfuerzo máximo y otros parámetros mecánicos.
- Evaluación de ajustes del módulo aparente respecto de la humedad mediante validación cruzada.
- Generación de gráficos y tablas de resultados.
- Exportación de resultados y registros de control de calidad.

## Requisitos

- Python 3.
- NumPy.
- Pandas.
- Matplotlib.
- SciPy.
- OpenPyXL.

Las dependencias se encuentran especificadas en `requirements.txt`.

## Archivos de entrada

Para ejecutar el programa se requieren los siguientes archivos:

- `Base_datos_ensayos_traccion_v8.xlsx`
- `Miel4_DATOS_ORIGINALES.csv`

Estos archivos deben encontrarse en la misma carpeta que el script.

## Ejecución

Una vez instaladas las dependencias y disponibles los archivos de entrada, ejecutar:

```bash
pip install -r requirements.txt
python analisis_traccion.py
```

## Resultados

Los resultados del procesamiento se almacenan en la carpeta `Resultados_traccion`, incluyendo tablas de propiedades mecánicas, datos normalizados, registros de control de calidad, gráficos y archivos Excel consolidados.

## Uso académico

Código desarrollado en el marco de una investigación de tesis sobre el desarrollo y caracterización mecánica de apósitos experimentales de alginato-miel.
