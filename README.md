# EVOCADO INTEGRAL

[![DOI](https://zenodo.org/badge/DOI/10.5281/zenodo.24699957.svg)](https://doi.org/10.5281/zenodo.24699957)
[![License: GPL v3](https://img.shields.io/badge/License-GPLv3-blue.svg)](https://www.gnu.org/licenses/gpl-3.0)
[![Python 3.9+](https://img.shields.io/badge/python-3.9%2B-blue.svg)](https://www.python.org/)

**Análisis multimodal de señales fisiológicas: respiración, ECG, onda de pulso y actividad electrodérmica.**

EVOCADO INTEGRAL es una aplicación de escritorio de código abierto, escrita en Python (PyQt5), para el análisis latido a latido y respiración a respiración de registros fisiológicos simultáneos. Integra en un solo entorno la segmentación de las fases respiratorias, la detección de puntos fiduciales del ECG y de la onda de pulso, los intervalos sistólicos, la conductancia de la piel (SCL/SCR), el promediado alineado por evento y el análisis de recuperación post-respiratoria, con edición manual de todas las marcas y exportación completa a Excel.

Fue desarrollada en el marco de la tesis doctoral *Sincronización y Acoplamiento Cardiovascular-Respiratorio: Análisis Multimodal de la Regulación Autonómica* (Doctorado en Ciencias Biomédicas, Universidad Industrial de Santander).

> **English summary.** EVOCADO INTEGRAL is an open-source Python/PyQt5 desktop application for the beat-to-beat and breath-to-breath analysis of simultaneously recorded respiration, ECG, photoplethysmographic pulse and electrodermal activity. It provides automatic detection with full manual editing of respiratory phases (including breath-holds and pauses), Q/R/S points, pulse-wave onset/peak/end, systolic time intervals, skin conductance level and responses, event-aligned ensemble averages with 95 % CI, post-breath recovery analysis, batch processing and multi-sheet Excel export. The interface is in Spanish.

---

## Módulos de análisis

| Módulo | Qué calcula |
|---|---|
| **Carga** | TXT, CSV, DAT, ASC, TSV y Excel (XLSX/XLS/XLSM). Delimitador y encabezado automáticos o configurables; salta los metadatos de exportaciones de BIOPAC/AcqKnowledge. Frecuencia de muestreo definida por el usuario y selección de un intervalo de análisis. |
| **Respiración** | Inicio de inspiración, pico inspiratorio y fin de espiración (modos continuo y de respiración única). Detección de mesetas (retención inspiratoria, retención espiratoria, pausa). Protocolos respiratorios configurables. Ti, Te (brutos y netos), Ti/Te, amplitudes crudas y normalizadas, dResp/dt máx., período y frecuencia respiratoria. |
| **ECG** | Ondas Q, R y S; intervalo Q→R, duración y amplitud del QRS, dECG/dt de ascenso y descenso, RR y frecuencia cardíaca (lpm y Hz). |
| **Onda de pulso** | Inicio P0 (tangentes cruzadas, despegue de dP/dt, máximo de d²P/dt² o mínimo local), pico P1 y fin de onda; amplitud, integral total y sistólica, dP/dt de ascenso y descenso, tiempos de descenso e intervalos P1–P1 y P0–P0. |
| **Intervalos sistólicos** | RP0, RP1, P0P1, P1R y RR por latido. |
| **EDA** | SCL acoplado a seis eventos (R, P0, P1, inicio de inspiración, pico inspiratorio, fin de espiración), SCL por ciclo respiratorio y SCR automáticos y manuales. |
| **Resultante** | Promedio de épocas alineadas a un evento sincronizador, con media, DE, n, EE e IC 95 % por muestra; filtrable por fase respiratoria. |
| **Recuperación** | Desviación máxima de cada variable cardíaca, de pulso y de EDA durante la maniobra respiratoria, y tiempo y número de latidos hasta volver a la basal y al valor de arranque. Numeración de latidos respecto del pico inspiratorio (…, −1, 0, +1, …) y latencias del SCL sobre la señal continua. |
| **Lote** | Varios archivos con la misma configuración, corrección archivo por archivo, sesiones guardables (.json) con autoguardado y exportación de todo el lote a un solo Excel. |

Todas las métricas quedan etiquetadas con la fase respiratoria, el número de ciclo y, si se configuró, la fase y repetición del protocolo.

---

## Requisitos

- Python 3.9 o superior (probado con Python 3.13)
- numpy, scipy, pandas, matplotlib, PyQt5, openpyxl (ver `requirements.txt`)

---

## Instalación y ejecución

### macOS (recomendado)

1. Descargue y descomprima el repositorio (o la versión archivada en Zenodo).
2. La primera vez, abra la Terminal en esa carpeta y dé permiso de ejecución al iniciador:
   ```bash
   chmod +x EVOCADO_INTEGRAL.command
   ```
3. Haga doble clic en `EVOCADO_INTEGRAL.command`. Si macOS lo bloquea por ser de un desarrollador no identificado, haga clic derecho → **Abrir** → **Abrir**.

El iniciador busca Python 3, crea un entorno virtual en `/tmp/evocado_integral_venv` (fuera de iCloud, para evitar el error 134 de los complementos de Qt), instala solo las librerías que falten y abre el programa.

### Windows y Linux

```bash
python -m venv venv
# Windows:  venv\Scripts\activate
# Linux:    source venv/bin/activate
pip install -r requirements.txt
python evocado_integral.py
```

---

## Flujo de trabajo básico

1. **Cargar archivo**: elegir el formato, la frecuencia de muestreo y qué columna corresponde a ECG, pulso, respiración y EDA. El tiempo se reconstruye a partir de la frecuencia de muestreo.
2. **Intervalo de análisis** (opcional): restringir el análisis a un tramo sin modificar el archivo.
3. **Filtrado** (opcional): Butterworth de fase cero, pasa altas, pasa bajas o pasa banda.
4. **Calcular todas las métricas**: detección automática de todas las señales asignadas.
5. **Revisar y corregir** en las pestañas de Respiración, ECG, Pulso y EDA (clic sobre el gráfico para añadir, mover o eliminar marcas) y recalcular.
6. **Resultante** y **Recuperación**, según la pregunta de investigación.
7. **Exportar todo a Excel**.

## Salidas

El archivo Excel contiene, según las señales analizadas, las hojas: `Resumen`, `Respiracion`, `Protocolo_Fases`, `Mesetas_Pausas`, `Marcas_Respiratorias`, `ECG_Latidos`, `Pulso_Ondas`, `Intervalos_Sistolicos`, `EDA_SCL_Eventos`, `EDA_SCL_por_Ciclo`, `EDA_SCR`, `Recuperacion`, `Recuperacion_Ancha`, `Recuperacion_Basal`, `Recuperacion_Latidos`, `EDA_Latencias_SCL`, una hoja por cada resultante calculada (`Rst_…`) y `Parametros` (archivo, frecuencia de muestreo, intervalo, versión del programa y fecha). Cualquier tabla puede guardarse además como CSV (separador `;`, coma decimal).

---

## Cómo citar

Si utiliza EVOCADO INTEGRAL en su investigación, por favor cítelo así:

> Naranjo-Garcia, A. S., & Conde-Cotes, C. A. (2026). *EVOCADO INTEGRAL: análisis multimodal de señales fisiológicas* (Versión 1.2) [Software]. Universidad Industrial de Santander. https://doi.org/10.5281/zenodo.24699957

```bibtex
@software{naranjo_garcia_2026_evocado_integral,
  author    = {Naranjo-Garcia, Angie Sidney and Conde-Cotes, Carlos Arturo},
  title     = {{EVOCADO INTEGRAL: análisis multimodal de señales fisiológicas}},
  year      = {2026},
  version   = {1.2},
  publisher = {Zenodo},
  doi       = {10.5281/zenodo.24699957},
  url       = {https://doi.org/10.5281/zenodo.24699957}
}
```

GitHub también ofrece la cita en el botón **"Cite this repository"** (generado a partir de `CITATION.cff`).

## Autores

- **Angie Sidney Naranjo García**, Enf., MSc, PhD (c) — Universidad Industrial de Santander
- **Carlos Arturo Conde Cotes**, MD, PhD — Universidad Industrial de Santander

Grupo de Investigación en Neurociencias y Comportamiento UIS–UPB, Bucaramanga, Colombia.

## Software relacionado

- **RespiRA** — guía de respiración controlada usada en los protocolos de la misma tesis.
- **EVOCADO GSR** — análisis de la actividad electrodérmica promediada por el pico de la onda de pulso (PTA).

## Licencia

Copyright © 2026 Angie Sidney Naranjo García y Carlos Arturo Conde Cotes.

Este programa es software libre: puede redistribuirlo y modificarlo bajo los términos de la **GNU General Public License versión 3** (ver [`LICENSE`](LICENSE)). Se distribuye con la esperanza de que sea útil, pero **sin ninguna garantía**. EVOCADO INTEGRAL es una herramienta de investigación y no está destinada al diagnóstico clínico.
