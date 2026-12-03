# -*- coding: utf-8 -*-
"""
ANÁLISIS DE ENSAYOS DE TRACCIÓN – APÓSITOS DE ALGINATO-MIEL
Versión 9

Entrada:
 Base_datos_ensayos_traccion_v8.xlsx

Criterio:
 - Detecta el origen en las primeras 3 fuerzas positivas consecutivas.
 - Corrige deformación y esfuerzo respecto de ese origen.
 - Calcula el módulo aparente mediante regresión entre 0 y 5% de deformación.
 - Informa R², esfuerzo máximo corregido y deformación al esfuerzo máximo.
 - Conserva los datos originales y todas las probetas.
 - Genera curvas agrupadas por humedad en intervalos de 5 puntos porcentuales.
 - Muestra los datos como puntos y la regresión individual como línea continua.
 - Genera gráficos por humedad (bandas 5%), por tiempo y por % de miel.
 - Selecciona un ajuste de módulo vs humedad mediante validación cruzada y muestra su ecuación.
 - Omite de gráficos, regresiones globales y resúmenes dos probetas extremas identificadas.
 - Conserva las mediciones originales y el registro de las probetas excluidas.

Ejecutar desde la terminal de Visual Studio Code:
 python analisis_traccion_v8.py
"""

from pathlib import Path
import numpy as np
import pandas as pd
import matplotlib.pyplot as plt
from scipy.stats import linregress
from openpyxl import Workbook
from openpyxl.cell import WriteOnlyCell
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

ARCHIVO_ENTRADA = "Base_datos_ensayos_traccion_v8.xlsx"
ARCHIVO_MIEL4 = "Miel4_DATOS_ORIGINALES.csv"
CARPETA_SALIDA = Path("Resultados_traccion")

DEFORMACION_MIN = 0.00
DEFORMACION_MAX = 0.05
MIN_PUNTOS_REGRESION = 3
N_FUERZAS_POSITIVAS_CONSECUTIVAS = 3
R2_MINIMO_ALERTA = 0.95

# Se mantienen en la base original; solo se excluyen de los resúmenes grupales.
# Solo se excluyen del análisis y de las figuras estas dos probetas,
# identificadas a partir de las gráficas E aparente vs humedad.
# Sus curvas originales permanecen intactas en DATOS_ORIGINALES.
EXCLUSIONES_ANALISIS = {
 "R006_Miel0_T120_M1": "Valor extremo: 0% miel, 120 min, 37% HR; E≈6711.87 kPa.",
 "R015_Miel2_T90_M4": "Valor extremo: 2% miel, 90 min, 15% HR; E≈948.69 kPa.",
}


def muestras_incluidas(tabla):
 """Devuelve las filas no excluidas; preserva la tabla original."""
 return tabla.loc[~tabla["id_muestra"].isin(EXCLUSIONES_ANALISIS)].copy()



def normalizar_curvas(datos):
 """Corrige deformación y esfuerzo tomando el inicio efectivo de carga."""
 curvas, auditoria = [], []

 for id_muestra, original in datos.groupby("id_muestra", sort=False):
 curva = original.sort_values("punto").copy().reset_index(drop=True)

 fuerza = curva["fuerza_N"].to_numpy(dtype=float)
 deformacion = curva["deformacion_mm_mm"].to_numpy(dtype=float)
 esfuerzo = curva["esfuerzo_MPa"].to_numpy(dtype=float)

 validos = np.isfinite(fuerza) & np.isfinite(deformacion) & np.isfinite(esfuerzo)
 positivos = validos & (fuerza > 0)

 inicio = None
 n_consecutivos = N_FUERZAS_POSITIVAS_CONSECUTIVAS
 for i in range(max(0, len(curva) - n_consecutivos + 1)):
 if positivos[i:i + n_consecutivos].all():
 inicio = i
 break

 curva["esfuerzo_original_kPa"] = curva["esfuerzo_MPa"] * 1000.0

 if inicio is None:
 curva["incluido_desde_origen"] = False
 curva["deformacion_corregida_mm_mm"] = np.nan
 curva["esfuerzo_corregido_kPa"] = np.nan
 curva["fuerza_corregida_N"] = np.nan
 curva["desplazamiento_corregido_mm"] = np.nan
 curva["n_puntos_antes_origen"] = len(curva)
 auditoria.append({
 "id_muestra": id_muestra,
 "estado_origen": "SIN_ORIGEN_AUTOMATICO",
 "punto_origen": np.nan,
 "n_puntos_antes_origen": len(curva),
 })
 curvas.append(curva)
 continue

 origen = curva.iloc[inicio]
 curva["incluido_desde_origen"] = np.arange(len(curva)) >= inicio
 curva["punto_origen"] = origen["punto"]
 curva["n_puntos_antes_origen"] = inicio

 curva["deformacion_corregida_mm_mm"] = np.where(
 curva["incluido_desde_origen"],
 deformacion - float(origen["deformacion_mm_mm"]),
 np.nan,
 )
 curva["esfuerzo_corregido_kPa"] = np.where(
 curva["incluido_desde_origen"],
 (esfuerzo - float(origen["esfuerzo_MPa"])) * 1000.0,
 np.nan,
 )
 curva["fuerza_corregida_N"] = np.where(
 curva["incluido_desde_origen"],
 fuerza - float(origen["fuerza_N"]),
 np.nan,
 )
 curva["desplazamiento_corregido_mm"] = np.where(
 curva["incluido_desde_origen"],
 curva["desplazamiento_mm"].to_numpy(dtype=float)
 - float(origen["desplazamiento_mm"]),
 np.nan,
 )

 auditoria.append({
 "id_muestra": id_muestra,
 "estado_origen": "ORIGEN_DETECTADO",
 "punto_origen": origen["punto"],
 "n_puntos_antes_origen": inicio,
 "fuerza_origen_N": origen["fuerza_N"],
 "deformacion_origen_mm_mm": origen["deformacion_mm_mm"],
 "esfuerzo_origen_MPa": origen["esfuerzo_MPa"],
 })
 curvas.append(curva)

 return pd.concat(curvas, ignore_index=True), pd.DataFrame(auditoria)


def calcular_propiedades(datos_normalizados):
 """Calcula las propiedades mecánicas por probeta."""
 resultados, puntos_regresion = [], []

 for id_muestra, curva in datos_normalizados.groupby("id_muestra", sort=False):
 curva = curva.sort_values("punto").copy()
 primera = curva.iloc[0]
 post = curva[curva["incluido_desde_origen"]].copy()

 seleccion = post[
 post["deformacion_corregida_mm_mm"].between(
 DEFORMACION_MIN, DEFORMACION_MAX, inclusive="both"
 )
 ].dropna(subset=["deformacion_corregida_mm_mm", "esfuerzo_corregido_kPa"])

 n_reg = len(seleccion)
 modulo = intercepto = r2 = np.nan
 estado = "No calculado: puntos insuficientes"

 if n_reg >= MIN_PUNTOS_REGRESION and seleccion["deformacion_corregida_mm_mm"].nunique() >= 2:
 ajuste = linregress(
 seleccion["deformacion_corregida_mm_mm"].to_numpy(dtype=float),
 seleccion["esfuerzo_corregido_kPa"].to_numpy(dtype=float),
 )
 modulo = float(ajuste.slope)
 intercepto = float(ajuste.intercept)
 r2 = float(ajuste.rvalue ** 2)
 estado = "Calculado"
 if modulo <= 0:
 estado = "Revisar: pendiente nula o negativa"
 elif r2 < R2_MINIMO_ALERTA:
 estado = f"Revisar linealidad: R² inferior a {R2_MINIMO_ALERTA:.2f}"
 puntos_regresion.append(seleccion)

 if len(post):
 maximo = post.loc[post["esfuerzo_corregido_kPa"].idxmax()]
 esfuerzo_max = float(maximo["esfuerzo_corregido_kPa"])
 deformacion_max = float(maximo["deformacion_corregida_mm_mm"])
 desplazamiento_max = float(maximo["desplazamiento_corregido_mm"])
 fuerza_max = float(maximo["fuerza_corregida_N"])
 deformacion_final = float(post["deformacion_corregida_mm_mm"].iloc[-1])

 diferencias = post["deformacion_corregida_mm_mm"].diff().dropna()
 monotona = bool((diferencias >= -1e-12).all())
 energia = (
 float(np.trapezoid(
 post["esfuerzo_corregido_kPa"].to_numpy(dtype=float) / 1000.0,
 post["deformacion_corregida_mm_mm"].to_numpy(dtype=float),
 ))
 if monotona and len(post) >= 2 else np.nan
 )
 else:
 esfuerzo_max = deformacion_max = desplazamiento_max = np.nan
 fuerza_max = deformacion_final = energia = np.nan

 n_antes = int(primera.get("n_puntos_antes_origen", 0))
 negativos_antes = int((curva.iloc[:n_antes]["fuerza_N"] < 0).sum())
 exclusion = id_muestra in EXCLUSIONES_ANALISIS

 resultados.append({
 "id_muestra": id_muestra,
 "registro_id": primera["registro_id"],
 "concentracion_miel_pct": primera["concentracion_miel_pct"],
 "tiempo_secado_min": primera["tiempo_secado_min"],
 "id_probeta": primera["id_probeta"],
 "humedad_pct": primera["humedad_pct"],
 "n_puntos_originales": len(curva),
 "punto_origen": primera.get("punto_origen", np.nan),
 "n_puntos_antes_origen": n_antes,
 "fuerzas_negativas_antes_origen": negativos_antes,
 "modulo_aparente_kPa": modulo,
 "modulo_aparente_MPa": modulo / 1000.0 if pd.notna(modulo) else np.nan,
 "intercepto_regresion_kPa": intercepto,
 "R2_modulo": r2,
 "n_puntos_regresion": n_reg,
 "estado_regresion": estado,
 "esfuerzo_maximo_corregido_kPa": esfuerzo_max,
 "deformacion_en_esfuerzo_maximo": deformacion_max,
 "desplazamiento_en_esfuerzo_maximo_mm": desplazamiento_max,
 "fuerza_maxima_corregida_N": fuerza_max,
 "deformacion_final_corregida_mm_mm": deformacion_final,
 "deformacion_final_corregida_pct": deformacion_final * 100.0 if pd.notna(deformacion_final) else np.nan,
 "energia_area_curva_MJ_m3": energia,
 "exclusion_analitica_previa": exclusion,
 "motivo_exclusion": EXCLUSIONES_ANALISIS.get(id_muestra, ""),
 "incluida_en_resumen": not exclusion,
 })

 regresion_df = pd.concat(puntos_regresion, ignore_index=True) if puntos_regresion else pd.DataFrame()
 return pd.DataFrame(resultados), regresion_df


def crear_resumen(propiedades, plan):
 filas = []
 for _, p in plan.iterrows():
 grupo = propiedades[
 (propiedades["concentracion_miel_pct"] == p["concentracion_miel_pct"])
 & (propiedades["tiempo_secado_min"] == p["tiempo_secado_min"])
 & (propiedades["incluida_en_resumen"])
 ]
 filas.append({
 "concentracion_miel_pct": p["concentracion_miel_pct"],
 "tiempo_secado_min": p["tiempo_secado_min"],
 "n_planificadas": p["n_planificadas"],
 "n_disponibles": p["n_disponibles"],
 "n_incluidas_analisis": len(grupo),
 "modulo_aparente_media_kPa": grupo["modulo_aparente_kPa"].mean(),
 "modulo_aparente_sd_kPa": grupo["modulo_aparente_kPa"].std(ddof=1),
 "esfuerzo_maximo_media_kPa": grupo["esfuerzo_maximo_corregido_kPa"].mean(),
 "esfuerzo_maximo_sd_kPa": grupo["esfuerzo_maximo_corregido_kPa"].std(ddof=1),
 "deformacion_en_esfuerzo_maximo_media": grupo["deformacion_en_esfuerzo_maximo"].mean(),
 "deformacion_en_esfuerzo_maximo_sd": grupo["deformacion_en_esfuerzo_maximo"].std(ddof=1),
 })
 return pd.DataFrame(filas)


def escribir_hoja(wb, nombre, df):
 """Escritura en modo streaming para manejar hojas con muchas filas."""
 ws = wb.create_sheet(nombre)
 encabezado = []
 for campo in df.columns:
 celda = WriteOnlyCell(ws, value=str(campo))
 celda.font = Font(bold=True, color="FFFFFF")
 celda.fill = PatternFill("solid", fgColor="244062")
 celda.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
 encabezado.append(celda)
 ws.append(encabezado)

 for fila in df.astype(object).itertuples(index=False, name=None):
 salida = []
 for valor in fila:
 if valor is None or (isinstance(valor, (float, np.floating)) and not np.isfinite(valor)):
 salida.append(None)
 elif pd.isna(valor):
 salida.append(None)
 elif isinstance(valor, np.integer):
 salida.append(int(valor))
 elif isinstance(valor, np.floating):
 salida.append(float(valor))
 else:
 salida.append(valor)
 ws.append(salida)

 ws.freeze_panes = "A2"
 ws.auto_filter.ref = f"A1:{get_column_letter(len(df.columns))}{len(df) + 1}"


def guardar_grafico(resumen, variable, desviacion, etiqueta, nombre):
 fig, ax = plt.subplots(figsize=(9, 5.5))
 for miel in sorted(resumen["concentracion_miel_pct"].dropna().unique()):
 sub = resumen[resumen["concentracion_miel_pct"] == miel].sort_values("tiempo_secado_min")
 ax.errorbar(
 sub["tiempo_secado_min"], sub[variable], yerr=sub[desviacion],
 marker="o", capsize=3, label=f"{miel}% miel",
 )
 ax.set_xlabel("Tiempo de secado (min)")
 ax.set_ylabel(etiqueta)
 ax.grid(True, alpha=0.25)
 ax.legend(title="Concentración")
 fig.tight_layout()
 fig.savefig(CARPETA_SALIDA / nombre, dpi=300)
 plt.close(fig)


def generar_graficos_por_humedad(normalizados, propiedades):
 """Dispersión y tendencias lineales por muestra, agrupadas en bandas de humedad.

 Cada muestra mantiene sus puntos originales. La línea continua muestra
 la regresión lineal de esfuerzo (kPa) vs deformación corregida (mm/mm),
 en el intervalo 0–5 %. La pendiente E es el módulo aparente (kPa).
 No se obliga a la regresión a pasar por el origen.
 """
 carpeta = CARPETA_SALIDA / "Graficos_por_humedad_5pct"
 carpeta.mkdir(parents=True, exist_ok=True)
 # Eliminar PNG antiguos para no conservar figuras obsoletas tras las exclusiones.
 for archivo_anterior in carpeta.glob("*.png"):
 archivo_anterior.unlink()


 columnas = [
 "id_muestra", "concentracion_miel_pct", "tiempo_secado_min",
 "humedad_pct", "id_probeta", "punto", "deformacion_corregida_mm_mm",
 "esfuerzo_corregido_kPa",
 ]
 normalizados_para_grafico = muestras_incluidas(normalizados)
 curvas = normalizados_para_grafico.loc[
 normalizados_para_grafico["incluido_desde_origen"].fillna(False), columnas
 ].copy()
 curvas = curvas.dropna(subset=[
 "concentracion_miel_pct", "humedad_pct",
 "deformacion_corregida_mm_mm", "esfuerzo_corregido_kPa",
 ])
 curvas = curvas[curvas["deformacion_corregida_mm_mm"].between(
 DEFORMACION_MIN, DEFORMACION_MAX
 )].copy()
 curvas["humedad_intervalo_inicio"] = (
 np.floor(curvas["humedad_pct"].astype(float) / 5.0) * 5
 ).astype(int)

 propiedades_por_id = propiedades.set_index("id_muestra")
 registros = []
 for (miel, inicio), grupo in curvas.groupby(
 ["concentracion_miel_pct", "humedad_intervalo_inicio"], sort=True
 ):
 fin = int(inicio) + 5
 muestras = list(grupo.groupby("id_muestra", sort=True))
 # El tamaño se adapta al número de muestras para que sus ecuaciones
 # permanezcan legibles, incluso con varias curvas en el mismo gráfico.
 alto = max(6.4, min(15.0, 0.34 * len(muestras) + 5.0))
 fig, ax = plt.subplots(figsize=(14.5, alto))
 etiquetas = []
 n_con_tendencia = 0

 for id_muestra, muestra in muestras:
 muestra = muestra.sort_values("punto")
 if muestra.empty:
 continue
 meta = muestra.iloc[0]
 descripcion = (
 f"{int(meta['tiempo_secado_min'])} min · {meta['id_probeta']} "
 f"· HR {meta['humedad_pct']:g}%"
 )

 # Dispersión: cada punto corresponde al registro original de una muestra.
 dispersion = ax.scatter(
 muestra["deformacion_corregida_mm_mm"],
 muestra["esfuerzo_corregido_kPa"],
 s=13, alpha=0.68, linewidths=0, label=descripcion,
 )
 color = dispersion.get_facecolor()[0]

 ecuacion = "Sin ajuste lineal calculable"
 E = b = r2 = float("nan")

 if id_muestra in propiedades_por_id.index:
 propiedad = propiedades_por_id.loc[id_muestra]
 E = float(propiedad["modulo_aparente_kPa"])
 b = float(propiedad["intercepto_regresion_kPa"])
 r2 = float(propiedad["R2_modulo"])
 n_puntos = int(propiedad["n_puntos_regresion"])

 if np.isfinite(E) and np.isfinite(b) and np.isfinite(r2) and n_puntos >= MIN_PUNTOS_REGRESION:
 x = muestra["deformacion_corregida_mm_mm"].to_numpy(dtype=float)
 x_min, x_max = float(np.min(x)), float(np.max(x))
 x_ajuste = np.linspace(x_min, x_max, 100)
 y_ajuste = E * x_ajuste + b
 ax.plot(
 x_ajuste, y_ajuste,
 linestyle="-", linewidth=2.0, alpha=0.98, color=color,
 )
 ecuacion = (
 f"σ = {E:.3f}·ε {b:+.3f} kPa; "
 f"R² = {r2:.4f}"
 )
 n_con_tendencia += 1

 # Ecuaciones en un panel lateral en vez de encimarlas sobre las
 # curvas: facilita distinguir los resultados de cada probeta.
 etiquetas.append((color, descripcion, ecuacion))
 registros.append({
 "concentracion_miel_pct": miel,
 "humedad_desde_inclusive_pct": int(inicio),
 "humedad_hasta_exclusive_pct": fin,
 "id_muestra": id_muestra,
 "tiempo_secado_min": int(meta["tiempo_secado_min"]),
 "id_probeta": meta["id_probeta"],
 "humedad_pct": float(meta["humedad_pct"]),
 "modulo_aparente_kPa": E,
 "intercepto_regresion_kPa": b,
 "R2_modulo": r2,
 "ecuacion": ecuacion,
 })

 ax.set_xlim(DEFORMACION_MIN, DEFORMACION_MAX)
 ax.set_xlabel("Deformación corregida, ε (mm/mm)")
 ax.set_ylabel("Esfuerzo, σ (kPa)")
 ax.set_title(
 f"{miel:g}% miel · humedad {inicio}–<{fin}% · "
 "dispersión y regresiones lineales 0–5%"
 )
 ax.grid(alpha=0.22)
 fig.subplots_adjust(left=0.08, right=0.58, top=0.91, bottom=0.10)

 fig.text(0.61, 0.92, "PROBETAS Y ECUACIONES", fontsize=11, weight="bold")
 fig.text(0.61, 0.89, "Puntos: datos | Línea continua: ajuste lineal", fontsize=9)
 n = len(etiquetas)
 paso = min(0.065, 0.77 / max(n, 1))
 for idx, (color, descripcion, ecuacion) in enumerate(etiquetas):
 y = 0.85 - idx * paso
 fig.text(0.61, y, descripcion, color=color, fontsize=9, weight="bold")
 fig.text(0.61, y - 0.020, ecuacion, fontsize=8.4, color="#333333")
 fig.text(0.61, 0.035,
 "σ en kPa; ε adimensional. E es la pendiente (kPa); b es el intercepto.",
 fontsize=8, color="#555555")

 nombre = f"miel_{miel:g}pct_humedad_{int(inicio):02d}_a_menor_{fin:02d}pct.png"
 fig.savefig(carpeta / nombre, dpi=165)
 plt.close(fig)
 print(f"{nombre}: {len(etiquetas)} curvas, {n_con_tendencia} tendencias")

 # Esfuerzo máximo frente a humedad: puntos, sin inventar ecuación física.
 propiedades = muestras_incluidas(propiedades)
 for miel, grupo in propiedades.groupby("concentracion_miel_pct", sort=True):
 fig, ax = plt.subplots(figsize=(9.4, 5.8))
 for tiempo, sub in grupo.groupby("tiempo_secado_min", sort=True):
 ax.scatter(sub["humedad_pct"], sub["esfuerzo_maximo_corregido_kPa"],
 s=38, alpha=0.85, label=f"{int(tiempo)} min")
 ax.set_xlabel("Humedad (%)")
 ax.set_ylabel("Esfuerzo máximo (kPa)")
 ax.set_title(f"{miel:g}% miel · esfuerzo máximo por humedad")
 ax.grid(alpha=0.22)
 ax.legend(title="Secado")
 fig.tight_layout()
 fig.savefig(carpeta / f"miel_{miel:g}pct_esfuerzo_maximo_vs_humedad.png", dpi=170)
 plt.close(fig)

 if registros:
 pd.DataFrame(registros).to_csv(
 carpeta / "ecuaciones_por_probeta_y_humedad_5pct.csv",
 index=False, encoding="utf-8-sig",
 )
 print(f"Grupos humedad 5%: {len(set((r['concentracion_miel_pct'], r['humedad_desde_inclusive_pct']) for r in registros))}")
 print(f"Ecuaciones y gráficos guardados en: {carpeta.resolve()}")



def generar_graficos_por_tiempo(normalizados, propiedades):
 """Un gráfico por concentración de miel y tiempo de secado.

 Las mediciones se muestran como dispersión; la tendencia es la regresión
 individual 0–5% de cada probeta. No se unen los puntos experimentales.
 """
 carpeta = CARPETA_SALIDA / "Graficos_por_tiempo_y_miel"
 carpeta.mkdir(parents=True, exist_ok=True)
 # Eliminar PNG antiguos para no conservar figuras obsoletas tras las exclusiones.
 for archivo_anterior in carpeta.glob("*.png"):
 archivo_anterior.unlink()

 cols = ["id_muestra", "concentracion_miel_pct", "tiempo_secado_min",
 "id_probeta", "humedad_pct", "punto", "deformacion_corregida_mm_mm",
 "esfuerzo_corregido_kPa"]
 normalizados_para_grafico = muestras_incluidas(normalizados)
 curvas = normalizados_para_grafico.loc[
 normalizados_para_grafico["incluido_desde_origen"].fillna(False), cols
 ].dropna(subset=["deformacion_corregida_mm_mm", "esfuerzo_corregido_kPa"])
 curvas = curvas[curvas["deformacion_corregida_mm_mm"].between(DEFORMACION_MIN, DEFORMACION_MAX)]
 propiedades_indice = propiedades.set_index("id_muestra")
 ecuaciones = []
 for (miel, tiempo), grupo in curvas.groupby(["concentracion_miel_pct", "tiempo_secado_min"], sort=True):
 muestras = list(grupo.groupby("id_muestra", sort=True))
 alto = max(6.0, 5.2 + len(muestras) * 0.38)
 fig, ax = plt.subplots(figsize=(14.2, alto))
 etiquetas = []
 for ident, muestra in muestras:
 muestra = muestra.sort_values("punto")
 meta = muestra.iloc[0]
 nombre = f"{meta['id_probeta']} · HR {meta['humedad_pct']:g}%"
 puntos = ax.scatter(muestra["deformacion_corregida_mm_mm"],
 muestra["esfuerzo_corregido_kPa"],
 s=15, alpha=0.68, linewidths=0)
 color = puntos.get_facecolor()[0]
 ecuacion = "Sin ajuste calculable"
 if ident in propiedades_indice.index:
 p = propiedades_indice.loc[ident]
 E, b, r2 = (float(p["modulo_aparente_kPa"]),
 float(p["intercepto_regresion_kPa"]), float(p["R2_modulo"]))
 if np.isfinite(E) and np.isfinite(b) and np.isfinite(r2):
 xx = np.linspace(float(muestra["deformacion_corregida_mm_mm"].min()),
 float(muestra["deformacion_corregida_mm_mm"].max()), 100)
 ax.plot(xx, E * xx + b, color=color, linewidth=2)
 ecuacion = f"σ = {E:.3f}·ε {b:+.3f} kPa; R²={r2:.4f}"
 ecuaciones.append({"concentracion_miel_pct": miel, "tiempo_secado_min": tiempo,
 "id_muestra": ident, "humedad_pct": meta["humedad_pct"],
 "modulo_aparente_kPa": E, "intercepto_regresion_kPa": b,
 "R2_modulo": r2, "ecuacion": ecuacion})
 etiquetas.append((color, nombre, ecuacion))
 ax.set_xlabel("Deformación corregida, ε (mm/mm)")
 ax.set_ylabel("Esfuerzo, σ (kPa)")
 ax.set_xlim(DEFORMACION_MIN, DEFORMACION_MAX)
 ax.set_title(f"{miel:g}% miel · {int(tiempo)} min · dispersión y tendencia 0–5%")
 ax.grid(alpha=0.2)
 fig.subplots_adjust(left=0.075, right=0.565, bottom=0.10, top=0.89)
 fig.text(0.60, 0.91, "PROBETAS Y ECUACIONES", fontsize=11, weight="bold")
 fig.text(0.60, 0.88, "Puntos = datos; línea continua = regresión 0–5%", fontsize=9)
 paso = min(0.085, 0.76 / max(1, len(etiquetas)))
 for j, (color, nombre, ecuacion) in enumerate(etiquetas):
 yy = 0.83 - j * paso
 fig.text(0.60, yy, nombre, fontsize=9, color=color, weight="bold")
 fig.text(0.60, yy - 0.025, ecuacion, fontsize=8.2)
 fig.savefig(carpeta / f"miel_{miel:g}pct_tiempo_{int(tiempo)}min.png", dpi=165)
 plt.close(fig)
 if ecuaciones:
 pd.DataFrame(ecuaciones).to_csv(carpeta / "ecuaciones_por_tiempo_y_miel.csv",
 index=False, encoding="utf-8-sig")
 print(f"Gráficos por tiempo y miel: {curvas.groupby(['concentracion_miel_pct','tiempo_secado_min']).ngroups}")


def _ecuacion_polinomio(coeficientes):
 """Ecuación en humedad porcentual x; coeficientes de mayor a menor grado."""
 terms = []
 grado = len(coeficientes) - 1
 for idx, a in enumerate(coeficientes):
 power = grado - idx
 if power == 0:
 term = f"{abs(a):.5g}"
 elif power == 1:
 term = f"{abs(a):.5g}·H"
 else:
 term = f"{abs(a):.5g}·H^{power}"
 if idx == 0:
 terms.append(("-" if a < 0 else "") + term)
 else:
 terms.append((" - " if a < 0 else " + ") + term)
 return "E = " + "".join(terms)


def _ajustar_modelo_cv(x, y):
 """Comparación 1,2,3 grados por validación cruzada dejando 1 fuera.

 Se requiere al menos grado+3 datos y grado+2 valores de H distintos,
 y se prioriza el menor grado salvo mejora CV >2%.
 """
 from numpy.polynomial import Polynomial
 x = np.asarray(x, dtype=float)
 y = np.asarray(y, dtype=float)
 validos = np.isfinite(x) & np.isfinite(y)
 x, y = x[validos], y[validos]
 if len(x) < 4 or np.unique(x).size < 2:
 return None
 evaluados = []
 for grado in (1, 2, 3):
 if len(x) < grado + 3 or np.unique(x).size < grado + 2:
 continue
 errores = []
 valido = True
 for i in range(len(x)):
 xt, yt = np.delete(x, i), np.delete(y, i)
 if np.unique(xt).size <= grado:
 valido = False
 break
 try:
 with np.errstate(all="ignore"):
 pred = Polynomial.fit(xt, yt, grado)(x[i])
 if not np.isfinite(pred):
 valido = False
 break
 errores.append((y[i] - pred) ** 2)
 except (ValueError, np.linalg.LinAlgError, FloatingPointError):
 valido = False
 break
 if not valido:
 continue
 pol = Polynomial.fit(x, y, grado).convert()
 pred = pol(x)
 ss_tot = float(np.sum((y - y.mean()) ** 2))
 r2 = 1 - float(np.sum((y - pred) ** 2)) / ss_tot if ss_tot > 0 else np.nan
 # coeficientes de mayor a menor potencia en humedad % H
 coef = np.asarray(pol.coef[::-1], dtype=float)
 evaluados.append({"grado": grado, "coef": coef, "r2": r2,
 "rmse_cv": float(np.sqrt(np.mean(errores))), "pol": pol})
 if not evaluados:
 return None
 mejor = evaluados[0]
 for modelo in evaluados[1:]:
 if modelo["rmse_cv"] < 0.98 * mejor["rmse_cv"]:
 mejor = modelo
 return mejor


def generar_ajustes_modulo_vs_humedad(propiedades):
 """Dispersión E vs H por concentración y ajuste elegido por CV (grados 1-3)."""
 carpeta = CARPETA_SALIDA / "Modulo_vs_Humedad_ajustes"
 carpeta.mkdir(parents=True, exist_ok=True)
 # Eliminar PNG antiguos para no conservar figuras obsoletas tras las exclusiones.
 for archivo_anterior in carpeta.glob("*.png"):
 archivo_anterior.unlink()

 salida = []
 propiedades_para_ajuste = muestras_incluidas(propiedades)
 for miel, todos in propiedades_para_ajuste.groupby("concentracion_miel_pct", sort=True):
 grupo = todos.dropna(subset=["humedad_pct", "modulo_aparente_kPa"]).copy()
 if grupo.empty:
 continue
 x = grupo["humedad_pct"].to_numpy(dtype=float)
 y = grupo["modulo_aparente_kPa"].to_numpy(dtype=float)
 modelo = _ajustar_modelo_cv(x, y)
 fig, ax = plt.subplots(figsize=(11.5, 7.0))
 for tiempo, sub in grupo.groupby("tiempo_secado_min", sort=True):
 ax.scatter(sub["humedad_pct"], sub["modulo_aparente_kPa"],
 s=45, alpha=0.82, label=f"{int(tiempo)} min")
 if modelo is not None:
 xx = np.linspace(float(np.min(x)), float(np.max(x)), 300)
 yy = modelo["pol"](xx)
 ax.plot(xx, yy, color="black", linewidth=2.2, label=f"Ajuste grado {modelo['grado']}")
 ecuacion = _ecuacion_polinomio(modelo["coef"])
 texto = (ecuacion + f"\nR² = {modelo['r2']:.4f} | "
 f"RMSE-CV = {modelo['rmse_cv']:.3f} kPa | n = {len(grupo)}")
 ax.text(0.02, -0.23, texto, transform=ax.transAxes,
 ha="left", va="top", fontsize=10,
 bbox=dict(boxstyle="round,pad=0.5", facecolor="white", edgecolor="0.7"))
 datos = {"concentracion_miel_pct": miel, "n": len(grupo),
 "grado": modelo["grado"], "R2": modelo["r2"],
 "RMSE_CV_kPa": modelo["rmse_cv"], "ecuacion": ecuacion}
 datos.update({f"coef_H^{i}": float(c) for i, c in enumerate(modelo["pol"].coef)})
 salida.append(datos)
 else:
 ax.text(0.02, -0.23, "Sin suficientes humedades distintas para estimar un ajuste.",
 transform=ax.transAxes, va="top")
 ax.set_xlabel("Humedad, H (%)")
 ax.set_ylabel("Módulo de Young aparente, E (kPa)")
 ax.set_title(f"{miel:g}% miel · Módulo aparente vs humedad")
 ax.grid(alpha=0.23)
 ax.legend(title="Tiempo de secado")
 fig.subplots_adjust(bottom=0.30, top=0.90, right=0.96, left=0.10)
 fig.savefig(carpeta / f"miel_{miel:g}pct_modulo_vs_humedad_ajuste.png", dpi=180)
 plt.close(fig)
 if salida:
 pd.DataFrame(salida).to_csv(carpeta / "modelos_modulo_vs_humedad.csv",
 index=False, encoding="utf-8-sig")
 print(f"Modelos módulo vs humedad: {len(salida)}")




def generar_modulo_vs_concentracion(propiedades):
 """E aparente vs % miel: puntos individuales y media ± DE por formulación.

 Se agregan las distintas duraciones de secado (comparación descriptiva).
 Como comprobación adicional, se genera la comparación separada por duración.
 Las dos exclusiones explícitas permanecen fuera de los análisis, sin borrarse.
 """
 carpeta = CARPETA_SALIDA / "Modulo_vs_Concentracion_miel"
 carpeta.mkdir(parents=True, exist_ok=True)
 for anterior in carpeta.glob("*.png"):
 anterior.unlink()

 incluidos = muestras_incluidas(propiedades).copy()
 incluidos = incluidos.dropna(subset=["concentracion_miel_pct", "modulo_aparente_kPa"])
 incluidos = incluidos[np.isfinite(incluidos["modulo_aparente_kPa"])].copy()
 if incluidos.empty:
 print("Módulo vs miel: no se encontraron módulos válidos.")
 return

 grupo = (incluidos.groupby("concentracion_miel_pct", as_index=False)
 .agg(n=("modulo_aparente_kPa", "count"),
 modulo_media_kPa=("modulo_aparente_kPa", "mean"),
 modulo_desviacion_kPa=("modulo_aparente_kPa", "std"),
 modulo_mediana_kPa=("modulo_aparente_kPa", "median")))
 grupo.to_csv(carpeta / "resumen_modulo_vs_concentracion_miel.csv",
 index=False, encoding="utf-8-sig")

 # Gráfico 1: cada medición en su concentración exacta y su media ± DE.
 fig, ax = plt.subplots(figsize=(11, 7))
 tiempos = sorted(incluidos["tiempo_secado_min"].dropna().unique())
 cmap = plt.get_cmap("tab10")
 for i, tiempo in enumerate(tiempos):
 datos = incluidos[incluidos["tiempo_secado_min"] == tiempo]
 ax.scatter(datos["concentracion_miel_pct"], datos["modulo_aparente_kPa"],
 s=42, alpha=0.65, color=cmap(i % 10), label=f"{int(tiempo)} min")
 x = grupo["concentracion_miel_pct"].to_numpy(dtype=float)
 y = grupo["modulo_media_kPa"].to_numpy(dtype=float)
 dev = grupo["modulo_desviacion_kPa"].fillna(0).to_numpy(dtype=float)
 ax.errorbar(x, y, yerr=dev, marker="D", color="black", linestyle="-",
 linewidth=2, capsize=5, markersize=7, zorder=10,
 label="Media ± desviación estándar")
 ax.set_xticks(sorted(incluidos["concentracion_miel_pct"].unique()))
 ax.set_xlabel("Concentración de miel (%)")
 ax.set_ylabel("Módulo de Young aparente (kPa)")
 ax.set_title("Módulo aparente vs concentración de miel · todos los secados")
 ax.grid(alpha=0.23)
 ax.legend(title="Tiempo de secado", loc="best")
 fig.tight_layout()
 fig.savefig(carpeta / "modulo_vs_concentracion_miel_todos_los_secados.png", dpi=200)
 plt.close(fig)

 # Gráfico 2: perfiles de medias por tiempo. No se fuerzan grupos ausentes.
 by_time = (incluidos.groupby(["tiempo_secado_min", "concentracion_miel_pct"], as_index=False)
 .agg(n=("modulo_aparente_kPa", "count"),
 modulo_media_kPa=("modulo_aparente_kPa", "mean"),
 modulo_desviacion_kPa=("modulo_aparente_kPa", "std")))
 by_time.to_csv(carpeta / "resumen_modulo_vs_concentracion_por_tiempo.csv",
 index=False, encoding="utf-8-sig")
 fig, ax = plt.subplots(figsize=(11, 7))
 for i, tiempo in enumerate(tiempos):
 datos = by_time[by_time["tiempo_secado_min"] == tiempo].sort_values("concentracion_miel_pct")
 ax.errorbar(datos["concentracion_miel_pct"], datos["modulo_media_kPa"],
 yerr=datos["modulo_desviacion_kPa"].fillna(0),
 marker="o", markersize=6, linewidth=1.7, capsize=3,
 color=cmap(i % 10), label=f"{int(tiempo)} min")
 ax.set_xticks(sorted(incluidos["concentracion_miel_pct"].unique()))
 ax.set_xlabel("Concentración de miel (%)")
 ax.set_ylabel("Módulo de Young aparente promedio (kPa)")
 ax.set_title("Módulo aparente vs concentración de miel · por tiempo de secado")
 ax.grid(alpha=0.23)
 ax.legend(title="Tiempo de secado")
 fig.tight_layout()
 fig.savefig(carpeta / "modulo_vs_concentracion_miel_por_tiempo.png", dpi=200)
 plt.close(fig)
 print(f"Módulo vs concentración de miel: {len(grupo)} concentraciones, 2 gráficos.")


def exportar_excel_unificado(datos, plan, normalizados, propiedades, resumen,
 control, origen, puntos_regresion):
 """Reúne TODOS los resultados y CSV existentes en un solo Excel navegable.

 No altera los cálculos, la normalización, los CSV ni los gráficos del análisis.
 """
 archivo_excel = CARPETA_SALIDA / "Resultados_completos_ordenados.xlsx"
 libro = Workbook(write_only=True)

 def agregar_hoja(nombre, tabla):
 """Exportación por filas: permite grandes tablas sin ocupar mucha RAM."""
 hoja = libro.create_sheet(nombre)
 columnas = list(tabla.columns)
 hoja.freeze_panes = "A2"
 hoja.sheet_view.showGridLines = False
 hoja.sheet_properties.pageSetUpPr.fitToPage = True

 # Anchos moderados para facilitar la lectura en Excel.
 for indice, columna in enumerate(columnas, start=1):
 titulo = str(columna)
 if titulo == "id_muestra":
 ancho = 34
 elif titulo == "ecuacion" or "observ" in titulo or "motivo" in titulo:
 ancho = 46
 elif "archivo" in titulo or "estado" in titulo:
 ancho = 32
 elif "_pct" in titulo or "_min" in titulo or titulo in ("id_probeta", "punto"):
 ancho = 19
 elif "R2" in titulo:
 ancho = 16
 else:
 ancho = min(32, max(17, len(titulo) + 3))
 hoja.column_dimensions[get_column_letter(indice)].width = ancho

 encabezados = []
 for columna in columnas:
 celda = WriteOnlyCell(hoja, value=str(columna))
 celda.font = Font(name="Aptos", bold=True, color="FFFFFF", size=10)
 celda.fill = PatternFill("solid", fgColor="233E5D")
 celda.alignment = Alignment(horizontal="center", vertical="center",
 wrap_text=True)
 encabezados.append(celda)
 hoja.append(encabezados)

 for valores in tabla.itertuples(index=False, name=None):
 fila = []
 for valor in valores:
 if valor is None or (isinstance(valor, (float, np.floating))
 and not np.isfinite(valor)):
 fila.append(None)
 elif pd.isna(valor):
 fila.append(None)
 elif isinstance(valor, np.integer):
 fila.append(int(valor))
 elif isinstance(valor, np.floating):
 fila.append(float(valor))
 else:
 fila.append(valor)
 hoja.append(fila)

 hoja.auto_filter.ref = f"A1:{get_column_letter(len(columnas))}{len(tabla) + 1}"

 propiedades_orden_humedad = propiedades.sort_values(
 ["concentracion_miel_pct", "humedad_pct", "tiempo_secado_min", "id_probeta"],
 na_position="last"
 ).reset_index(drop=True)
 propiedades_orden_tiempo = propiedades.sort_values(
 ["concentracion_miel_pct", "tiempo_secado_min", "humedad_pct", "id_probeta"],
 na_position="last"
 ).reset_index(drop=True)

 # Hoja de ecuaciones individuales, calculadas por el código existente.
 ecuaciones = propiedades[[
 "id_muestra", "concentracion_miel_pct", "tiempo_secado_min",
 "id_probeta", "humedad_pct", "modulo_aparente_kPa",
 "intercepto_regresion_kPa", "R2_modulo", "n_puntos_regresion"
 ]].copy()
 ecuaciones["ecuacion"] = ecuaciones.apply(
 lambda r: (
 f"σ = {r['modulo_aparente_kPa']:.6g}·ε "
 f"{r['intercepto_regresion_kPa']:+.6g} kPa"
 if pd.notna(r["modulo_aparente_kPa"])
 and pd.notna(r["intercepto_regresion_kPa"])
 else "Sin ajuste calculable"
 ), axis=1
 )

 def leer_csv_generado(carpeta, nombre):
 ruta = CARPETA_SALIDA / carpeta / nombre
 return pd.read_csv(ruta, encoding="utf-8-sig") if ruta.is_file() else pd.DataFrame()

 # Estos tres CSV son creados por las funciones de gráficos sin modificarlas.
 ecuaciones_humedad = leer_csv_generado(
 "Graficos_por_humedad_5pct", "ecuaciones_por_probeta_y_humedad_5pct.csv"
 )
 ecuaciones_tiempo = leer_csv_generado(
 "Graficos_por_tiempo_y_miel", "ecuaciones_por_tiempo_y_miel.csv"
 )
 modelos_humedad = leer_csv_generado(
 "Modulo_vs_Humedad_ajustes", "modelos_modulo_vs_humedad.csv"
 )
 modulo_por_miel = leer_csv_generado(
 "Modulo_vs_Concentracion_miel", "resumen_modulo_vs_concentracion_miel.csv"
 )
 modulo_por_miel_tiempo = leer_csv_generado(
 "Modulo_vs_Concentracion_miel", "resumen_modulo_vs_concentracion_por_tiempo.csv"
 )

 indice = pd.DataFrame([
 ("ORDEN_HUMEDAD", "Módulo, R² y propiedades por concentración y humedad."),
 ("ORDEN_TIEMPO", "Mismas propiedades ordenadas por concentración y secado."),
 ("PROPIEDADES", "Todas las probetas, incluidas las 2 marcadas como excluidas del análisis."),
 ("EXCLUIDAS", "Dos probetas omitidas de gráficos, modelos y promedios; se conserva la trazabilidad."),
 ("ECUACIONES", "Pendiente, intercepto, ecuación lineal y R² por probeta."),
 ("AJUSTES_HUMEDAD", "Ajuste de E aparente frente a humedad con ecuación y R²."),
 ("MODULO_VS_MIEL", "Media, desviación y mediana del módulo aparente por % miel."),
 ("MODULO_MIEL_TIEMPO", "Módulo aparente por % miel separado por secado."),
 ("ECUACIONES_HUMEDAD", "Ecuaciones exportadas para los gráficos por bandas de 5%."),
 ("ECUACIONES_TIEMPO", "Ecuaciones exportadas para los gráficos por tiempo."),
 ("RESUMEN_GRUPOS", "Medias y desviaciones por concentración y tiempo."),
 ("PLAN_EXPERIMENTAL", "Grupos y número de probetas previstas/disponibles."),
 ("CONTROL_CALIDAD", "Alertas y verificaciones sin borrar mediciones."),
 ("ORIGEN_CURVAS", "Punto de inicio de carga detectado por probeta."),
 ("REGRESION_0_5", "Puntos usados en los ajustes lineales 0–5%."),
 ("DATOS_NORMALIZADOS", "Todas las mediciones originales más sus valores corregidos."),
 ("DATOS_ORIGINALES", "Datos originales de desplazamiento, fuerza, deformación y esfuerzo."),
 ], columns=["Hoja", "Contenido"])

 # Escribir una vez, evitando volver a abrir los miles de registros en Excel.
 for nombre, tabla in [
 ("INDICE", indice),
 ("ORDEN_HUMEDAD", propiedades_orden_humedad),
 ("ORDEN_TIEMPO", propiedades_orden_tiempo),
 ("PROPIEDADES", propiedades),
 ("EXCLUIDAS", propiedades.loc[~propiedades["incluida_en_resumen"]]),
 ("ECUACIONES", ecuaciones),
 ("AJUSTES_HUMEDAD", modelos_humedad),
 ("MODULO_VS_MIEL", modulo_por_miel),
 ("MODULO_MIEL_TIEMPO", modulo_por_miel_tiempo),
 ("ECUACIONES_HUMEDAD", ecuaciones_humedad),
 ("ECUACIONES_TIEMPO", ecuaciones_tiempo),
 ("RESUMEN_GRUPOS", resumen),
 ("PLAN_EXPERIMENTAL", plan),
 ("CONTROL_CALIDAD", control),
 ("ORIGEN_CURVAS", origen),
 ("REGRESION_0_5", puntos_regresion),
 ("DATOS_NORMALIZADOS", normalizados),
 ("DATOS_ORIGINALES", datos),
 ]:
 if tabla.empty and len(tabla.columns) == 0:
 tabla = pd.DataFrame({"Nota": ["No hay resultados disponibles para esta hoja."]})
 agregar_hoja(nombre, tabla)

 libro.save(archivo_excel)
 print(f"Excel unificado guardado en: {archivo_excel.resolve()}")

def main():
 CARPETA_SALIDA.mkdir(parents=True, exist_ok=True)
 entrada = Path(ARCHIVO_ENTRADA)
 if not entrada.exists():
 raise FileNotFoundError(
 f"No se encontró {ARCHIVO_ENTRADA}. Déjalo en la misma carpeta que este script."
 )

 datos = pd.read_excel(entrada, sheet_name="DATOS_ORIGINALES")
 plan = pd.read_excel(entrada, sheet_name="PLAN_EXPERIMENTAL")
 # Anexar nueva formulación (sin sobrescribir ensayos anteriores).
 nueva_fuente = Path(ARCHIVO_MIEL4)
 if not nueva_fuente.is_file():
 raise FileNotFoundError(f"Falta {ARCHIVO_MIEL4} en la carpeta de trabajo.")
 miel4 = pd.read_csv(nueva_fuente, encoding="utf-8-sig", dtype={"registro_id": str})
 miel4["registro_id"] = miel4["registro_id"].astype(str).str.zfill(3)
 miel4_ids = set(miel4["id_muestra"].unique())
 preexistentes = set(datos["id_muestra"].unique())
 if colision := (miel4_ids & preexistentes):
 raise ValueError(f"Los siguientes ID están repetidos con la base: {sorted(colision)}")
 datos = pd.concat([datos, miel4], ignore_index=True)
 grupos4 = miel4.groupby(["concentracion_miel_pct", "tiempo_secado_min"]).id_muestra.nunique().reset_index(name="n_disponibles")
 grupos4["n_planificadas"] = 8
 grupos4["n_pendientes"] = grupos4["n_planificadas"] - grupos4["n_disponibles"]
 grupos4["estado_grupo"] = np.where(grupos4["n_pendientes"].eq(0), "Completo con observaciones QC", "Incompleto")
 plan = pd.concat([plan, grupos4[plan.columns]], ignore_index=True)
 print(f"Incorporadas {len(miel4_ids)} probetas de miel 4 % y {len(miel4)} puntos originales.")

 requeridas = [
 "id_muestra", "registro_id", "concentracion_miel_pct", "tiempo_secado_min",
 "humedad_pct", "id_probeta", "punto", "desplazamiento_mm", "fuerza_N",
 "deformacion_mm_mm", "esfuerzo_MPa",
 ]
 faltan = [c for c in requeridas if c not in datos.columns]
 if faltan:
 raise ValueError(f"Faltan columnas en DATOS_ORIGINALES: {faltan}")

 for col in [
 "concentracion_miel_pct", "tiempo_secado_min", "humedad_pct", "punto",
 "desplazamiento_mm", "fuerza_N", "deformacion_mm_mm", "esfuerzo_MPa",
 ]:
 datos[col] = pd.to_numeric(datos[col], errors="coerce")

 normalizados, origen = normalizar_curvas(datos)
 propiedades, puntos_regresion = calcular_propiedades(normalizados)
 resumen = crear_resumen(propiedades, plan)

 control = propiedades[[
 "id_muestra", "concentracion_miel_pct", "tiempo_secado_min", "humedad_pct",
 "n_puntos_originales", "punto_origen", "fuerzas_negativas_antes_origen",
 "n_puntos_regresion", "R2_modulo", "estado_regresion",
 "exclusion_analitica_previa", "motivo_exclusion",
 ]].copy()
 control["observaciones"] = np.where(
 control["R2_modulo"].lt(R2_MINIMO_ALERTA),
 "Revisar R² inferior a 0,95.",
 "Sin alerta automática por R².",
 )
 control.loc[control["humedad_pct"].lt(30), "observaciones"] += " Verificar humedad inferior a 30%."
 # Alertas manuales trazables sin alterar mediciones originales.
 control.loc[control["id_muestra"].isin(["R024_Miel4_T75_M6", "R024_Miel4_T75_M7"]), "observaciones"] += " Curvas M6 y M7 idénticas; verificar independencia."
 control.loc[control["id_muestra"].eq("R025_Miel4_T90_M6"), "observaciones"] += " Fuerzas negativas extremas al final; revisar por rotura/adquisición."
 control.loc[control["id_muestra"].eq("R024_Miel4_T75_M1"), "observaciones"] += " Fuerzas negativas extremas al final; revisar por rotura/adquisición."

 propiedades.to_csv(CARPETA_SALIDA / "propiedades_mecanicas.csv", index=False, encoding="utf-8-sig")
 resumen.to_csv(CARPETA_SALIDA / "resumen_grupos.csv", index=False, encoding="utf-8-sig")
 normalizados.to_csv(CARPETA_SALIDA / "datos_normalizados.csv", index=False, encoding="utf-8-sig")
 puntos_regresion.to_csv(CARPETA_SALIDA / "puntos_regresion_0a5.csv", index=False, encoding="utf-8-sig")

 salida = Workbook(write_only=True)
 escribir_hoja(salida, "PROPIEDADES", propiedades)
 escribir_hoja(salida, "RESUMEN_GRUPOS", resumen)
 escribir_hoja(salida, "CONTROL_CALIDAD", control)
 escribir_hoja(salida, "ORIGEN_CURVAS", origen)
 escribir_hoja(salida, "DATOS_NORMALIZADOS", normalizados)
 escribir_hoja(salida, "REGRESION_0_5", puntos_regresion)
 salida.save(CARPETA_SALIDA / "Resultados_mecanicos_v8.xlsx")

 guardar_grafico(
 resumen, "modulo_aparente_media_kPa", "modulo_aparente_sd_kPa",
 "Módulo aparente (kPa)", "modulo_vs_tiempo.png",
 )
 guardar_grafico(
 resumen, "esfuerzo_maximo_media_kPa", "esfuerzo_maximo_sd_kPa",
 "Esfuerzo máximo (kPa)", "esfuerzo_maximo_vs_tiempo.png",
 )

 generar_graficos_por_humedad(normalizados, propiedades)
 generar_graficos_por_tiempo(normalizados, propiedades)
 generar_ajustes_modulo_vs_humedad(propiedades)
 generar_modulo_vs_concentracion(propiedades)

 # NUEVO: un único Excel con todas las tablas, ecuaciones y datos originales.
 exportar_excel_unificado(
 datos, plan, normalizados, propiedades, resumen, control, origen,
 puntos_regresion,
 )

 print("Análisis terminado.")
 print(f"Probetas con datos: {len(propiedades)}")
 print(f"Curvas normalizadas: {normalizados['id_muestra'].nunique()}")
 print(f"Resultados en: {CARPETA_SALIDA.resolve()}")


if __name__ == "__main__":
 main()