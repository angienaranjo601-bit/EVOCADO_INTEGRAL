"""
╔══════════════════════════════════════════════════════════════════════════════╗
║                          E V O C A D O   I N T E G R A L                     ║
║        Análisis multimodal de señales fisiológicas — Tema claro              ║
╠══════════════════════════════════════════════════════════════════════════════╣
║  CARGA      TXT / CSV / XLSX con frecuencia de muestreo definida por usuario ║
║             Delimitador y encabezado configurables o automáticos             ║
║  RESP       Fases automáticas + edición manual + protocolos de retención     ║
║             Ti, Te, amplitudes cruda/normalizada, dR/dt máx, período, FR     ║
║  ECG        Q, R, S, PPI (Q→R), QRS, dECG/dt asc/desc, RR, FC (lpm y Hz)     ║
║  PULSO      P0, P1, amplitud, integral, dP/dt asc/desc, intervalos PP        ║
║  SISTÓLICOS RP0, RP1, P0P1, P1R                                              ║
║  EDA        SCL acoplado a 6 eventos + SCR automáticos y manuales            ║
║  RESULTANTE Promedio alineado por evento: media, DE, n, EE, LI, LS           ║
╚══════════════════════════════════════════════════════════════════════════════╝

Dependencias:
    numpy scipy matplotlib PyQt5 pandas openpyxl

Uso:
    python3 evocado_integral.py
"""

import sys
import os
import json
import traceback
from pathlib import Path

import numpy as np
import pandas as pd
from scipy.signal import find_peaks, butter, filtfilt, savgol_filter
from scipy.integrate import trapezoid
from scipy import stats as sstats

from PyQt5.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout,
    QGroupBox, QLabel, QPushButton, QSpinBox, QDoubleSpinBox,
    QComboBox, QFileDialog, QTabWidget, QStatusBar, QMessageBox,
    QSplitter, QCheckBox, QFrame, QGridLayout, QSizePolicy, QDialog,
    QDialogButtonBox, QTableWidget, QTableWidgetItem, QHeaderView,
    QScrollArea, QListWidget, QListWidgetItem, QRadioButton, QButtonGroup,
    QLineEdit, QProgressBar, QPlainTextEdit, QAbstractItemView
)
from PyQt5.QtCore import Qt, QThread, pyqtSignal, QSize
from PyQt5.QtGui import QFont, QColor

import matplotlib
matplotlib.use('Qt5Agg')
from matplotlib.backends.backend_qt5agg import FigureCanvasQTAgg as FigureCanvas
from matplotlib.backends.backend_qt5agg import NavigationToolbar2QT as NavigationToolbar
from matplotlib.figure import Figure
from matplotlib.lines import Line2D
from matplotlib.patches import Patch

APP_NOMBRE = "EVOCADO INTEGRAL"
APP_VERSION = "1.2"


# =============================================================================
# PALETA — Catppuccin Latte (tema claro)
# =============================================================================
C = {
    'bg':        '#eff1f5',
    'mantle':    '#e6e9ef',
    'crust':     '#dce0e8',
    'surface':   '#ccd0da',
    'overlay':   '#9ca0b0',
    'text':      '#4c4f69',
    'subtext':   '#6c6f85',
    'blue':      '#1e66f5',
    'sapphire':  '#209fb5',
    'sky':       '#04a5e5',
    'teal':      '#179299',
    'green':     '#40a02b',
    'yellow':    '#df8e1d',
    'peach':     '#fe640b',
    'maroon':    '#e64553',
    'red':       '#d20f39',
    'mauve':     '#8839ef',
    'pink':      '#ea76cb',
    'lavender':  '#7287fd',
    'grid':      '#bcc0cc',
    'insp':      '#1e66f5',
    'esp':       '#df8e1d',
    'ret':       '#8839ef',
    'empty':     '#9ca0b0',
}

# Color por tipo de fase respiratoria
COLOR_FASE = {
    'Inspiración': C['insp'],
    'Espiración':  C['esp'],
    'Retención':   C['ret'],
    'Retención inspiratoria': C['ret'],
    'Retención espiratoria':  C['pink'],
    'Pausa respiratoria':     C['sapphire'],
    'Pre-inspiración':        C['teal'],
    'Desconocida': C['empty'],
}

STYLESHEET = f"""
QMainWindow, QWidget {{
    background-color: {C['bg']};
    color: {C['text']};
    font-family: 'SF Pro Text', 'Segoe UI', 'Helvetica Neue', sans-serif;
    font-size: 12px;
}}
QGroupBox {{
    background-color: {C['mantle']};
    border: 1px solid {C['surface']};
    border-radius: 8px;
    margin-top: 13px;
    padding-top: 8px;
    font-weight: 600;
    color: {C['subtext']};
}}
QGroupBox::title {{
    subcontrol-origin: margin;
    left: 10px;
    padding: 0 6px;
    color: {C['blue']};
}}
QPushButton {{
    background-color: {C['bg']};
    color: {C['text']};
    border: 1px solid {C['surface']};
    border-radius: 6px;
    padding: 6px 12px;
    font-weight: 500;
}}
QPushButton:hover {{
    background-color: {C['crust']};
    border-color: {C['blue']};
    color: {C['blue']};
}}
QPushButton:pressed {{
    background-color: {C['blue']};
    color: {C['bg']};
}}
QPushButton:disabled {{
    color: {C['overlay']};
    border-color: {C['crust']};
}}
QPushButton#primary {{
    background-color: {C['blue']};
    color: #ffffff;
    border: none;
    font-weight: 600;
}}
QPushButton#primary:hover {{ background-color: {C['lavender']}; }}
QPushButton#success {{
    background-color: {C['green']};
    color: #ffffff;
    border: none;
    font-weight: 600;
}}
QPushButton#danger {{
    background-color: {C['red']};
    color: #ffffff;
    border: none;
    font-weight: 600;
}}
QPushButton:checked {{
    background-color: {C['mauve']};
    color: #ffffff;
    border-color: {C['mauve']};
}}
QLineEdit, QSpinBox, QDoubleSpinBox, QComboBox, QPlainTextEdit {{
    background-color: #ffffff;
    color: {C['text']};
    border: 1px solid {C['surface']};
    border-radius: 5px;
    padding: 4px 6px;
    selection-background-color: {C['blue']};
    selection-color: #ffffff;
}}
QLineEdit:focus, QSpinBox:focus, QDoubleSpinBox:focus, QComboBox:focus {{
    border-color: {C['blue']};
}}
QComboBox::drop-down {{ border: none; width: 18px; }}
QComboBox QAbstractItemView {{
    background-color: #ffffff;
    color: {C['text']};
    selection-background-color: {C['blue']};
    selection-color: #ffffff;
    border: 1px solid {C['surface']};
}}
QTabWidget::pane {{
    border: 1px solid {C['surface']};
    border-radius: 8px;
    background-color: {C['mantle']};
    top: -1px;
}}
QTabBar::tab {{
    background-color: {C['crust']};
    color: {C['subtext']};
    padding: 7px 14px;
    margin-right: 2px;
    border-top-left-radius: 7px;
    border-top-right-radius: 7px;
}}
QTabBar::tab:selected {{
    background-color: {C['mantle']};
    color: {C['blue']};
    font-weight: 600;
    border-bottom: 2px solid {C['blue']};
}}
QTableWidget {{
    background-color: #ffffff;
    alternate-background-color: {C['mantle']};
    gridline-color: {C['surface']};
    border: 1px solid {C['surface']};
    border-radius: 6px;
}}
QHeaderView::section {{
    background-color: {C['crust']};
    color: {C['subtext']};
    padding: 5px;
    border: none;
    border-right: 1px solid {C['surface']};
    font-weight: 600;
}}
QCheckBox, QRadioButton {{ color: {C['text']}; spacing: 6px; }}
QStatusBar {{ background-color: {C['crust']}; color: {C['subtext']}; }}
QScrollArea {{ border: none; background: transparent; }}
QProgressBar {{
    border: 1px solid {C['surface']};
    border-radius: 5px;
    background-color: #ffffff;
    text-align: center;
    color: {C['text']};
}}
QProgressBar::chunk {{ background-color: {C['blue']}; border-radius: 4px; }}
QListWidget {{
    background-color: #ffffff;
    border: 1px solid {C['surface']};
    border-radius: 6px;
}}
QListWidget::item:selected {{ background-color: {C['blue']}; color: #ffffff; }}
QSplitter::handle {{ background-color: {C['surface']}; }}
QLabel#titulo {{ font-size: 16px; font-weight: 700; color: {C['blue']}; }}
QLabel#sub {{ color: {C['subtext']}; font-size: 11px; }}
QLabel#ok {{ color: {C['green']}; font-weight: 600; }}
QLabel#warn {{ color: {C['peach']}; font-weight: 600; }}
"""


# =============================================================================
# UTILIDADES DE CARGA
# =============================================================================
DELIMITADORES = {
    'Automático': None,
    'Tabulación (\\t)': '\t',
    'Coma (,)': ',',
    'Punto y coma (;)': ';',
    'Espacio(s)': ' ',
}


def _linea_a_campos(linea, delim):
    """Divide una línea según el delimitador. delim=' ' significa espacios múltiples."""
    linea = linea.replace('\r', '').rstrip('\n')
    if delim is None or delim == ' ':
        return [p for p in linea.split() if p != '']
    return [p.strip() for p in linea.split(delim)]


def _a_float(txt):
    """Convierte texto a float aceptando coma decimal."""
    t = txt.strip().replace('\x00', '')
    if t == '' or t.lower() in ('nan', 'na', '-', '--'):
        return np.nan
    t = t.replace(',', '.') if t.count(',') == 1 and t.count('.') == 0 else t
    return float(t)


def _es_linea_numerica(linea, delim, min_campos=1):
    campos = _linea_a_campos(linea, delim)
    if len(campos) < min_campos:
        return False
    try:
        vals = [_a_float(c) for c in campos]
    except Exception:
        return False
    return not all(np.isnan(v) for v in vals)


def detectar_delimitador(lineas):
    """Detecta el delimitador más probable en las primeras líneas."""
    muestra = [l for l in lineas[:60] if l.strip()]
    if not muestra:
        return None
    puntajes = {}
    for nombre, d in [('\t', '\t'), (',', ','), (';', ';'), (' ', ' ')]:
        n_ok = 0
        conteos = []
        for l in muestra:
            campos = _linea_a_campos(l, d)
            if len(campos) >= 2:
                conteos.append(len(campos))
                if _es_linea_numerica(l, d, 2):
                    n_ok += 1
        if conteos:
            consistencia = conteos.count(max(set(conteos), key=conteos.count)) / len(conteos)
            puntajes[d] = n_ok * consistencia
    if not puntajes:
        return None
    mejor = max(puntajes, key=puntajes.get)
    return mejor if puntajes[mejor] > 0 else None


def cargar_archivo(filepath, delim=None, modo_encabezado='auto', filas_omitir=0):
    """
    Carga TXT / CSV / DAT / ASC / XLSX.
      delim: None = autodetectar
      modo_encabezado: 'auto' | 'si' | 'no'
      filas_omitir: filas de metadatos a saltar antes de analizar (0 = automático)
    Retorna (ok, data (np.ndarray 2D), headers (list[str]), mensaje)
    """
    p = Path(filepath)
    try:
        # ---------------- EXCEL ----------------
        if p.suffix.lower() in ('.xlsx', '.xls', '.xlsm'):
            df = pd.read_excel(filepath, header=None)
            if filas_omitir > 0:
                df = df.iloc[filas_omitir:].reset_index(drop=True)
            primera = df.iloc[0].tolist()
            def _texto(v):
                if isinstance(v, str):
                    try:
                        float(v.replace(',', '.'))
                        return False
                    except Exception:
                        return True
                return False
            tiene_enc = any(_texto(v) for v in primera)
            if modo_encabezado == 'si':
                tiene_enc = True
            elif modo_encabezado == 'no':
                tiene_enc = False
            if tiene_enc:
                headers = [str(v) for v in primera]
                cuerpo = df.iloc[1:]
            else:
                headers = [f"Col_{i+1}" for i in range(df.shape[1])]
                cuerpo = df
            data = cuerpo.apply(pd.to_numeric, errors='coerce').values.astype(float)
            data = data[~np.all(np.isnan(data), axis=1)]
            return True, data, headers, f"Excel: {data.shape[0]} filas × {data.shape[1]} columnas"

        # ---------------- TEXTO ----------------
        with open(filepath, 'r', encoding='utf-8', errors='replace') as f:
            lineas = f.readlines()
        lineas = [l for l in lineas if l.strip() != '']
        if not lineas:
            return False, None, [], "El archivo está vacío"

        if filas_omitir > 0:
            lineas = lineas[filas_omitir:]

        if delim is None:
            delim = detectar_delimitador(lineas)

        # Primera línea completamente numérica (salta metadatos tipo BIOPAC)
        idx_num = None
        for i, l in enumerate(lineas[:200]):
            if _es_linea_numerica(l, delim, 1):
                # confirmar con la siguiente
                if i + 1 < len(lineas) and _es_linea_numerica(lineas[i + 1], delim, 1):
                    idx_num = i
                    break
                if i + 1 >= len(lineas):
                    idx_num = i
                    break
        if idx_num is None:
            return False, None, [], "No se encontraron filas numéricas en el archivo"

        n_campos = len(_linea_a_campos(lineas[idx_num], delim))

        # Encabezado: última línea no numérica antes de los datos
        headers = []
        if modo_encabezado in ('auto', 'si') and idx_num > 0:
            for j in range(idx_num - 1, -1, -1):
                cand = _linea_a_campos(lineas[j], delim)
                if len(cand) == n_campos:
                    headers = [c.strip().strip('"') for c in cand]
                    break
            if not headers and modo_encabezado == 'si':
                headers = [c.strip() for c in _linea_a_campos(lineas[idx_num - 1], delim)]
        if not headers:
            headers = [f"Col_{i+1}" for i in range(n_campos)]

        filas = []
        descartadas = 0
        for l in lineas[idx_num:]:
            campos = _linea_a_campos(l, delim)
            if not campos:
                continue
            try:
                filas.append([_a_float(c) for c in campos])
            except Exception:
                descartadas += 1
                continue
        if not filas:
            return False, None, [], "No fue posible convertir ninguna fila a números"

        max_c = max(len(f) for f in filas)
        filas = [f + [np.nan] * (max_c - len(f)) for f in filas]
        data = np.array(filas, dtype=float)
        data = data[~np.all(np.isnan(data), axis=1)]

        if len(headers) < data.shape[1]:
            headers += [f"Col_{i+1}" for i in range(len(headers), data.shape[1])]
        headers = headers[:data.shape[1]]

        msg = f"{data.shape[0]} filas × {data.shape[1]} columnas"
        if descartadas:
            msg += f" ({descartadas} filas descartadas)"
        return True, data, headers, msg

    except Exception as e:
        return False, None, [], f"{type(e).__name__}: {e}"


# =============================================================================
# UTILIDADES NUMÉRICAS
# =============================================================================
def derivada(senal, fs, suavizar=True, ventana=9, polyorder=3):
    """Derivada numérica (unidades/s) con suavizado Savitzky-Golay opcional."""
    y = np.asarray(senal, dtype=float)
    if len(y) < 5:
        return np.zeros_like(y)
    if suavizar:
        v = int(ventana)
        if v % 2 == 0:
            v += 1
        v = min(v, len(y) - (0 if len(y) % 2 == 1 else 1))
        if v < polyorder + 2:
            v = polyorder + 2 if (polyorder + 2) % 2 == 1 else polyorder + 3
        if v >= len(y):
            v = len(y) - 1 if (len(y) - 1) % 2 == 1 else len(y) - 2
        if v >= polyorder + 1 and v >= 3:
            y = savgol_filter(y, v, polyorder)
    return np.gradient(y, 1.0 / float(fs))


def stats_resultante(matriz, confianza=0.95):
    """
    matriz: (n_epocas, n_muestras)
    Retorna dict con media, sd, n, ee, li, ls por muestra (IC con t de Student).
    """
    M = np.asarray(matriz, dtype=float)
    if M.ndim == 1:
        M = M[None, :]
    n = np.sum(~np.isnan(M), axis=0).astype(float)
    media = np.nanmean(M, axis=0)
    sd = np.nanstd(M, axis=0, ddof=1) if M.shape[0] > 1 else np.zeros(M.shape[1])
    with np.errstate(divide='ignore', invalid='ignore'):
        ee = np.where(n > 0, sd / np.sqrt(n), np.nan)
    gl = np.maximum(n - 1, 1)
    tcrit = sstats.t.ppf(0.5 + confianza / 2.0, gl)
    li = media - tcrit * ee
    ls = media + tcrit * ee
    return {'media': media, 'sd': sd, 'n': n, 'ee': ee, 'li': li, 'ls': ls}


def _seg(v, fs):
    """Índice -> segundos."""
    return np.asarray(v, dtype=float) / float(fs)


def _idx(t, fs):
    """Segundos -> índice."""
    return int(round(float(t) * float(fs)))


def _limpiar_json(o):
    """Convierte tipos de numpy/pandas a tipos nativos serializables."""
    if isinstance(o, (np.integer,)):
        return int(o)
    if isinstance(o, (np.floating,)):
        return float(o)
    if isinstance(o, (np.bool_,)):
        return bool(o)
    if isinstance(o, np.ndarray):
        return {'__np__': [int(x) for x in o.tolist()]}
    if isinstance(o, set):
        return {'__set__': [_limpiar_json(x) for x in o]}
    if isinstance(o, tuple):
        return {'__tupla__': [_limpiar_json(x) for x in o]}
    if isinstance(o, dict):
        return {'__claves_int__' if any(isinstance(k, (int, np.integer))
                                        for k in o) else '__dict__':
                {str(k): _limpiar_json(v) for k, v in o.items()}}
    if isinstance(o, list):
        return [_limpiar_json(x) for x in o]
    return o


def _restaurar_json(o):
    """Inversa de _limpiar_json."""
    if isinstance(o, dict):
        if '__np__' in o:
            return np.array(o['__np__'], dtype=int)
        if '__set__' in o:
            return set(_restaurar_json(x) for x in o['__set__'])
        if '__tupla__' in o:
            return tuple(_restaurar_json(x) for x in o['__tupla__'])
        if '__claves_int__' in o:
            return {int(k): _restaurar_json(v) for k, v in o['__claves_int__'].items()}
        if '__dict__' in o:
            return {k: _restaurar_json(v) for k, v in o['__dict__'].items()}
        return {k: _restaurar_json(v) for k, v in o.items()}
    if isinstance(o, list):
        return [_restaurar_json(x) for x in o]
    return o


def _pct(x, ref):
    """Porcentaje de x respecto de ref, tolerando NaN o ref = 0."""
    try:
        if ref is None or np.isnan(ref) or ref == 0 or x is None or np.isnan(x):
            return np.nan
        return float(x) / float(ref) * 100.0
    except Exception:
        return np.nan


def _dentro(x, ref, banda):
    """'Sí' / 'No' / '' si no se puede evaluar."""
    try:
        if np.isnan(x) or np.isnan(ref) or np.isnan(banda):
            return ''
        return 'Sí' if abs(float(x) - float(ref)) <= float(banda) else 'No'
    except Exception:
        return ''


def val_o_nan(arr, i):
    try:
        if arr is None or i is None:
            return np.nan
        i = int(i)
        if i < 0 or i >= len(arr):
            return np.nan
        return float(arr[i])
    except Exception:
        return np.nan


def mas_cercano(vector, valor):
    """Índice del elemento de `vector` más cercano a `valor`. None si vacío."""
    if vector is None or len(vector) == 0:
        return None
    v = np.asarray(vector)
    return int(np.argmin(np.abs(v - valor)))


TOOLBARS = []


def crear_toolbar(canvas, parent):
    """Barra de matplotlib con iconos pequeños (evita el render gigante en Retina)."""
    tb = NavigationToolbar(canvas, parent)
    tb.setIconSize(QSize(16, 16))
    tb.setMaximumHeight(30)
    tb.setStyleSheet(
        f"QToolBar {{ background: {C['mantle']}; border: none; spacing: 2px; }}"
        f"QToolButton {{ padding: 2px; margin: 0px; }}"
        f"QLabel {{ font-size: 10px; color: {C['subtext']}; }}")
    for hijo in tb.findChildren(QLabel):
        hijo.setMaximumHeight(22)
    TOOLBARS.append(tb)
    return tb


def reiniciar_zoom():
    """Borra el historial de zoom para que los ejes vuelvan a autoescalarse."""
    for tb in TOOLBARS:
        try:
            tb.update()
        except Exception:
            pass


class MplCanvas(FigureCanvas):
    def __init__(self, nrows=1, ncols=1, figsize=(11, 5), sharex=False, **kw):
        self.fig = Figure(figsize=figsize, dpi=100, facecolor=C['mantle'],
                          constrained_layout=True)
        if nrows == 1 and ncols == 1:
            self.axes = self.fig.add_subplot(111)
        else:
            self.axes = self.fig.subplots(nrows, ncols, sharex=sharex, **kw)
        super().__init__(self.fig)
        self.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Expanding)


def estilo_ax(ax, titulo='', xlabel='', ylabel=''):
    ax.set_facecolor('#ffffff')
    ax.grid(True, alpha=0.35, color=C['grid'], linewidth=0.6)
    for s in ax.spines.values():
        s.set_color(C['surface'])
    ax.tick_params(colors=C['subtext'], labelsize=8)
    if titulo:
        ax.set_title(titulo, color=C['blue'], fontsize=10, fontweight='bold')
    if xlabel:
        ax.set_xlabel(xlabel, color=C['subtext'], fontsize=9)
    if ylabel:
        ax.set_ylabel(ylabel, color=C['subtext'], fontsize=9)


# =============================================================================
# DIÁLOGO DE CARGA — frecuencia de muestreo, formato y asignación de columnas
# =============================================================================
class CargaDialog(QDialog):
    """Configura formato del archivo, fs y qué columna es cada señal."""

    def __init__(self, filepath, parent=None):
        super().__init__(parent)
        self.filepath = filepath
        self.data = None
        self.headers = []
        self.setWindowTitle(f"Cargar archivo — {Path(filepath).name}")
        self.setMinimumSize(880, 640)
        self._build_ui()
        self._previsualizar()

    # ---------------------------------------------------------------- UI
    def _build_ui(self):
        lay = QVBoxLayout(self)
        lay.setSpacing(10)

        tit = QLabel(f"📂  {Path(self.filepath).name}")
        tit.setObjectName('titulo')
        lay.addWidget(tit)

        # --- Formato ---
        gb_fmt = QGroupBox("1 · Formato del archivo")
        g = QGridLayout(gb_fmt)

        g.addWidget(QLabel("Delimitador:"), 0, 0)
        self.cb_delim = QComboBox()
        self.cb_delim.addItems(list(DELIMITADORES.keys()))
        g.addWidget(self.cb_delim, 0, 1)

        g.addWidget(QLabel("Encabezado:"), 0, 2)
        self.cb_header = QComboBox()
        self.cb_header.addItems(["Automático", "Sí, tiene títulos", "No, solo datos"])
        g.addWidget(self.cb_header, 0, 3)

        g.addWidget(QLabel("Filas a omitir:"), 0, 4)
        self.sp_skip = QSpinBox()
        self.sp_skip.setRange(0, 100000)
        self.sp_skip.setValue(0)
        self.sp_skip.setToolTip("Metadatos previos. 0 = detección automática.")
        g.addWidget(self.sp_skip, 0, 5)

        btn_prev = QPushButton("🔄 Releer")
        btn_prev.clicked.connect(self._previsualizar)
        g.addWidget(btn_prev, 0, 6)

        g.addWidget(QLabel("Frecuencia de muestreo (Hz):"), 1, 0, 1, 2)
        self.sp_fs = QDoubleSpinBox()
        self.sp_fs.setRange(0.1, 100000.0)
        self.sp_fs.setDecimals(3)
        self.sp_fs.setValue(1000.0)
        self.sp_fs.setSingleStep(1.0)
        self.sp_fs.setStyleSheet(f"font-weight:700; color:{C['blue']};")
        g.addWidget(self.sp_fs, 1, 2)

        for txt, val in [("20", 20.0), ("200", 200.0), ("250", 250.0),
                         ("500", 500.0), ("1000", 1000.0), ("2000", 2000.0)]:
            b = QPushButton(txt)
            b.setMaximumWidth(58)
            b.clicked.connect(lambda _, v=val: self.sp_fs.setValue(v))
            g.addWidget(b, 1, 3 + [20.0, 200.0, 250.0, 500.0, 1000.0, 2000.0].index(val) % 4)

        self.lb_info = QLabel("—")
        self.lb_info.setObjectName('sub')
        g.addWidget(self.lb_info, 2, 0, 1, 7)
        lay.addWidget(gb_fmt)

        # --- Vista previa ---
        gb_prev = QGroupBox("2 · Vista previa (primeras filas)")
        vp = QVBoxLayout(gb_prev)
        self.tabla = QTableWidget()
        self.tabla.setMaximumHeight(180)
        self.tabla.setAlternatingRowColors(True)
        vp.addWidget(self.tabla)
        lay.addWidget(gb_prev)

        # --- Asignación ---
        gb_col = QGroupBox("3 · Asignación de señales")
        gc = QGridLayout(gb_col)
        self.combos = {}
        etiquetas = [
            ('ecg',   'ECG (electrocardiograma)', C['red']),
            ('pulso', 'Pulso / PPG',              C['green']),
            ('resp',  'Respiración',              C['blue']),
            ('eda',   'EDA / Conductancia',       C['mauve']),
        ]
        for i, (clave, texto, color) in enumerate(etiquetas):
            lb = QLabel(texto)
            lb.setStyleSheet(f"color:{color}; font-weight:600;")
            gc.addWidget(lb, i // 2, (i % 2) * 2)
            cb = QComboBox()
            gc.addWidget(cb, i // 2, (i % 2) * 2 + 1)
            self.combos[clave] = cb
        lay.addWidget(gb_col)

        # --- Intervalo ---
        gb_r = QGroupBox("4 · Intervalo de análisis")
        gr = QGridLayout(gb_r)
        self.chk_todo = QCheckBox("Analizar todo el registro")
        self.chk_todo.setChecked(True)
        gr.addWidget(self.chk_todo, 0, 0, 1, 2)
        gr.addWidget(QLabel("Desde (s):"), 0, 2)
        self.sp_t_ini = QDoubleSpinBox(); self.sp_t_ini.setRange(0, 1e7)
        self.sp_t_ini.setDecimals(3); self.sp_t_ini.setEnabled(False)
        gr.addWidget(self.sp_t_ini, 0, 3)
        gr.addWidget(QLabel("Hasta (s):"), 0, 4)
        self.sp_t_fin = QDoubleSpinBox(); self.sp_t_fin.setRange(0, 1e7)
        self.sp_t_fin.setDecimals(3); self.sp_t_fin.setEnabled(False)
        gr.addWidget(self.sp_t_fin, 0, 5)
        self.chk_todo.toggled.connect(
            lambda v: (self.sp_t_ini.setEnabled(not v), self.sp_t_fin.setEnabled(not v)))
        nota_r = QLabel("Útil para saltarse tramos con artefactos sin modificar el "
                        "archivo. Podrás cambiarlo después desde la ventana principal.")
        nota_r.setObjectName('sub'); nota_r.setWordWrap(True)
        gr.addWidget(nota_r, 1, 0, 1, 6)
        lay.addWidget(gb_r)

        nota = QLabel("Selecciona «— ninguna —» para las señales que no vayas a analizar. "
                      "El tiempo se reconstruye a partir de la frecuencia de muestreo, "
                      "no de una columna de tiempo.")
        nota.setObjectName('sub')
        nota.setWordWrap(True)
        lay.addWidget(nota)

        bb = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        bb.button(QDialogButtonBox.Ok).setText("Cargar")
        bb.button(QDialogButtonBox.Ok).setObjectName('primary')
        bb.accepted.connect(self._aceptar)
        bb.rejected.connect(self.reject)
        lay.addWidget(bb)

    # ------------------------------------------------------------- lógica
    def _previsualizar(self):
        delim = DELIMITADORES[self.cb_delim.currentText()]
        modo = {0: 'auto', 1: 'si', 2: 'no'}[self.cb_header.currentIndex()]
        ok, data, headers, msg = cargar_archivo(
            self.filepath, delim=delim, modo_encabezado=modo,
            filas_omitir=self.sp_skip.value())
        if not ok:
            self.lb_info.setText(f"⚠ {msg}")
            self.lb_info.setObjectName('warn')
            self.lb_info.setStyleSheet(f"color:{C['red']};")
            self.data = None
            return
        self.data, self.headers = data, headers
        dur = data.shape[0] / max(self.sp_fs.value(), 1e-9)
        self.lb_info.setStyleSheet(f"color:{C['green']};")
        self.lb_info.setText(f"✓ {msg}  |  duración estimada: {dur:.2f} s "
                             f"a {self.sp_fs.value():g} Hz")
        if hasattr(self, 'sp_t_fin'):
            self.sp_t_ini.setMaximum(dur); self.sp_t_fin.setMaximum(dur)
            if self.chk_todo.isChecked() or self.sp_t_fin.value() == 0:
                self.sp_t_fin.setValue(dur)

        # tabla
        nf = min(8, data.shape[0])
        self.tabla.setRowCount(nf)
        self.tabla.setColumnCount(data.shape[1])
        self.tabla.setHorizontalHeaderLabels(headers)
        for r in range(nf):
            for c in range(data.shape[1]):
                self.tabla.setItem(r, c, QTableWidgetItem(f"{data[r, c]:.6g}"))
        self.tabla.resizeColumnsToContents()

        # combos
        opciones = ["— ninguna —"] + [f"{i+1}: {h}" for i, h in enumerate(headers)]
        sugerencias = {
            'ecg':   ['ecg', 'ekg', 'electro', 'dii', 'lead'],
            'pulso': ['puls', 'ppg', 'pleti', 'plet', 'bvp'],
            'resp':  ['resp', 'rsp', 'respir', 'breath', 'torac', 'tórax'],
            'eda':   ['eda', 'gsr', 'conduc', 'scl', 'skin', 'piel'],
        }
        for clave, cb in self.combos.items():
            actual = cb.currentIndex()
            cb.blockSignals(True)
            cb.clear()
            cb.addItems(opciones)
            elegido = 0
            if actual <= 0 or actual >= len(opciones):
                for i, h in enumerate(headers):
                    hl = str(h).lower()
                    if any(s in hl for s in sugerencias[clave]):
                        elegido = i + 1
                        break
            else:
                elegido = actual
            cb.setCurrentIndex(elegido)
            cb.blockSignals(False)

    def _aceptar(self):
        if self.data is None:
            QMessageBox.warning(self, "Sin datos", "No se pudo leer el archivo con este formato.")
            return
        if all(cb.currentIndex() == 0 for cb in self.combos.values()):
            QMessageBox.warning(self, "Sin señales", "Asigna al menos una señal.")
            return
        if (not self.chk_todo.isChecked()
                and self.sp_t_fin.value() <= self.sp_t_ini.value()):
            QMessageBox.warning(self, "Intervalo inválido",
                                "El tiempo final debe ser mayor que el inicial.")
            return
        self.accept()

    def resultado(self):
        cols = {}
        for clave, cb in self.combos.items():
            i = cb.currentIndex()
            cols[clave] = (i - 1) if i > 0 else None
        if self.chk_todo.isChecked():
            t_ini = t_fin = None
        else:
            t_ini, t_fin = float(self.sp_t_ini.value()), float(self.sp_t_fin.value())
        return {
            'data': self.data,
            'headers': self.headers,
            'fs': float(self.sp_fs.value()),
            'cols': cols,
            't_ini': t_ini,
            't_fin': t_fin,
            'delim': DELIMITADORES[self.cb_delim.currentText()],
            'modo_encabezado': {0: 'auto', 1: 'si', 2: 'no'}[self.cb_header.currentIndex()],
            'skip': int(self.sp_skip.value()),
        }


# =============================================================================
# DIÁLOGO DE INTERVALO DE ANÁLISIS
# =============================================================================
class RangoDialog(QDialog):
    """Elige si se analiza todo el registro o solo un tramo."""

    def __init__(self, duracion, t_ini=0.0, t_fin=None, aviso=False, parent=None):
        super().__init__(parent)
        self.duracion = float(duracion)
        self.setWindowTitle("Intervalo de análisis")
        self.setMinimumWidth(520)
        lay = QVBoxLayout(self)

        tit = QLabel("✂  Intervalo de análisis")
        tit.setObjectName('titulo')
        lay.addWidget(tit)

        info = QLabel(f"Duración total del registro: <b>{self.duracion:.2f} s</b> "
                      f"({self.duracion/60:.2f} min).<br>"
                      "Todo lo que quede fuera del intervalo se ignora en las "
                      "detecciones, las métricas y la exportación, sin tocar el "
                      "archivo original. Los tiempos que se informan siguen siendo "
                      "los del registro completo.")
        info.setWordWrap(True)
        info.setObjectName('sub')
        lay.addWidget(info)

        self.rb_todo = QRadioButton("Analizar todo el registro")
        self.rb_tramo = QRadioButton("Analizar solo un intervalo")
        grupo = QButtonGroup(self)
        grupo.addButton(self.rb_todo); grupo.addButton(self.rb_tramo)
        lay.addWidget(self.rb_todo)
        lay.addWidget(self.rb_tramo)

        caja = QGroupBox()
        g = QGridLayout(caja)
        g.addWidget(QLabel("Desde (s):"), 0, 0)
        self.sp_ini = QDoubleSpinBox()
        self.sp_ini.setRange(0, max(self.duracion, 1)); self.sp_ini.setDecimals(3)
        g.addWidget(self.sp_ini, 0, 1)
        g.addWidget(QLabel("Hasta (s):"), 0, 2)
        self.sp_fin = QDoubleSpinBox()
        self.sp_fin.setRange(0, max(self.duracion, 1)); self.sp_fin.setDecimals(3)
        g.addWidget(self.sp_fin, 0, 3)

        g.addWidget(QLabel("Desde (min):"), 1, 0)
        self.sp_ini_m = QDoubleSpinBox()
        self.sp_ini_m.setRange(0, max(self.duracion / 60, 1)); self.sp_ini_m.setDecimals(3)
        g.addWidget(self.sp_ini_m, 1, 1)
        g.addWidget(QLabel("Hasta (min):"), 1, 2)
        self.sp_fin_m = QDoubleSpinBox()
        self.sp_fin_m.setRange(0, max(self.duracion / 60, 1)); self.sp_fin_m.setDecimals(3)
        g.addWidget(self.sp_fin_m, 1, 3)

        atajos = QHBoxLayout()
        for txt, fn in [("Primer tercio", lambda: self._set(0, self.duracion / 3)),
                        ("Tercio central", lambda: self._set(self.duracion / 3,
                                                             2 * self.duracion / 3)),
                        ("Último tercio", lambda: self._set(2 * self.duracion / 3,
                                                            self.duracion)),
                        ("Primeros 5 min", lambda: self._set(0, min(300, self.duracion))),
                        ("Descartar 1er min", lambda: self._set(min(60, self.duracion),
                                                                self.duracion))]:
            b = QPushButton(txt); b.clicked.connect(fn); atajos.addWidget(b)
        g.addLayout(atajos, 2, 0, 1, 4)

        self.lb_dur = QLabel("—")
        self.lb_dur.setStyleSheet(f"color:{C['blue']}; font-weight:700;")
        g.addWidget(self.lb_dur, 3, 0, 1, 4)
        lay.addWidget(caja)

        if aviso:
            av = QLabel("⚠ Al cambiar el intervalo se borran las detecciones actuales "
                        "para rehacerlas sobre el nuevo tramo: tendrás que volver a "
                        "pulsar «Calcular todas las métricas» y se pierden las "
                        "correcciones manuales de Q, S, P0 y fin de onda. Las mesetas "
                        "y los SCR marcados a mano dentro del tramo se conservan.")
            av.setWordWrap(True)
            av.setStyleSheet(f"color:{C['peach']}; font-weight:600;")
            lay.addWidget(av)

        bb = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        bb.button(QDialogButtonBox.Ok).setText("Aplicar")
        bb.button(QDialogButtonBox.Ok).setObjectName('primary')
        bb.accepted.connect(self._aceptar); bb.rejected.connect(self.reject)
        lay.addWidget(bb)

        # sincronización s ↔ min
        self._bloqueo = False
        self.sp_ini.valueChanged.connect(lambda v: self._sync('ini', 's'))
        self.sp_fin.valueChanged.connect(lambda v: self._sync('fin', 's'))
        self.sp_ini_m.valueChanged.connect(lambda v: self._sync('ini', 'm'))
        self.sp_fin_m.valueChanged.connect(lambda v: self._sync('fin', 'm'))
        self.rb_todo.toggled.connect(lambda: caja.setEnabled(self.rb_tramo.isChecked()))

        t_fin = self.duracion if t_fin is None else float(t_fin)
        completo = (t_ini <= 0) and (t_fin >= self.duracion - 1e-6)
        self.rb_todo.setChecked(completo)
        self.rb_tramo.setChecked(not completo)
        caja.setEnabled(not completo)
        self._set(t_ini, t_fin)

    def _set(self, a, b):
        self.sp_ini.setValue(max(0.0, float(a)))
        self.sp_fin.setValue(min(self.duracion, float(b)))
        self.rb_tramo.setChecked(True)

    def _sync(self, cual, unidad):
        if self._bloqueo:
            return
        self._bloqueo = True
        if unidad == 's':
            (self.sp_ini_m if cual == 'ini' else self.sp_fin_m).setValue(
                (self.sp_ini if cual == 'ini' else self.sp_fin).value() / 60.0)
        else:
            (self.sp_ini if cual == 'ini' else self.sp_fin).setValue(
                (self.sp_ini_m if cual == 'ini' else self.sp_fin_m).value() * 60.0)
        self._bloqueo = False
        d = self.sp_fin.value() - self.sp_ini.value()
        self.lb_dur.setText(f"Duración seleccionada: {d:.2f} s  ({d/60:.2f} min)"
                            if d > 0 else "⚠ El fin debe ser posterior al inicio")

    def _aceptar(self):
        if self.rb_tramo.isChecked() and self.sp_fin.value() <= self.sp_ini.value():
            QMessageBox.warning(self, "Intervalo inválido",
                                "El tiempo final debe ser mayor que el inicial.")
            return
        self.accept()

    def resultado(self):
        if self.rb_todo.isChecked():
            return None, None
        return float(self.sp_ini.value()), float(self.sp_fin.value())


# =============================================================================
# DIÁLOGO DE PROTOCOLO RESPIRATORIO
# =============================================================================
TIPOS_FASE = ["Inspiración", "Retención inspiratoria", "Espiración", "Retención espiratoria"]

# Tipos de pausa/meseta que se pueden marcar sobre la señal respiratoria
TIPOS_PAUSA = ["Retención inspiratoria", "Retención espiratoria",
               "Pausa respiratoria", "Retención"]


class ProtocoloDialog(QDialog):
    """
    Define un ejercicio respiratorio como secuencia de fases con duración fija.
    Ej.: toma aire (3 s) → retiene (10 s) → vota aire (3 s)
         toma aire (3 s) → vota aire (3 s) → retiene (10 s)
    """

    def __init__(self, protocolo=None, dur_total=None, parent=None):
        super().__init__(parent)
        self.setWindowTitle("Configurar protocolo respiratorio")
        self.setMinimumSize(700, 560)
        self.dur_total = dur_total
        self._build_ui()
        if protocolo:
            self._cargar(protocolo)

    def _build_ui(self):
        lay = QVBoxLayout(self)
        tit = QLabel("🫁  Protocolo de fases respiratorias")
        tit.setObjectName('titulo')
        lay.addWidget(tit)

        desc = QLabel("Define la secuencia de un ciclo del ejercicio. El protocolo se repite "
                      "desde el tiempo de inicio tantas veces como indiques; todas las métricas "
                      "(respiración, ECG, pulso, EDA) quedan etiquetadas con la fase "
                      "correspondiente.")
        desc.setWordWrap(True)
        desc.setObjectName('sub')
        lay.addWidget(desc)

        # Plantillas
        gb_pl = QGroupBox("Plantillas rápidas")
        hp = QHBoxLayout(gb_pl)
        plantillas = [
            ("Inspira–Retén 5 s–Espira", [("Inspiración", 3), ("Retención inspiratoria", 5), ("Espiración", 3)]),
            ("Inspira–Retén 10 s–Espira", [("Inspiración", 3), ("Retención inspiratoria", 10), ("Espiración", 3)]),
            ("Inspira–Retén 15 s–Espira", [("Inspiración", 3), ("Retención inspiratoria", 15), ("Espiración", 3)]),
            ("Inspira–Espira–Retén 10 s", [("Inspiración", 3), ("Espiración", 3), ("Retención espiratoria", 10)]),
            ("Respiración libre 6 rpm", [("Inspiración", 5), ("Espiración", 5)]),
        ]
        for nombre, fases in plantillas:
            b = QPushButton(nombre)
            b.clicked.connect(lambda _, f=fases: self._aplicar_plantilla(f))
            hp.addWidget(b)
        lay.addWidget(gb_pl)

        # Tabla de fases
        gb_t = QGroupBox("Secuencia de fases del ciclo")
        vt = QVBoxLayout(gb_t)
        self.tabla = QTableWidget(0, 2)
        self.tabla.setHorizontalHeaderLabels(["Tipo de fase", "Duración (s)"])
        self.tabla.horizontalHeader().setSectionResizeMode(0, QHeaderView.Stretch)
        self.tabla.horizontalHeader().setSectionResizeMode(1, QHeaderView.ResizeToContents)
        vt.addWidget(self.tabla)

        hb = QHBoxLayout()
        b_add = QPushButton("➕ Añadir fase")
        b_add.clicked.connect(lambda: self._add_fila("Inspiración", 3.0))
        b_del = QPushButton("🗑 Eliminar seleccionada")
        b_del.setObjectName('danger')
        b_del.clicked.connect(self._del_fila)
        b_up = QPushButton("↑")
        b_up.clicked.connect(lambda: self._mover(-1))
        b_dn = QPushButton("↓")
        b_dn.clicked.connect(lambda: self._mover(1))
        for b in (b_add, b_del, b_up, b_dn):
            hb.addWidget(b)
        hb.addStretch()
        vt.addLayout(hb)
        lay.addWidget(gb_t)

        # Repetición
        gb_r = QGroupBox("Ubicación temporal")
        gr = QGridLayout(gb_r)
        gr.addWidget(QLabel("Tiempo de inicio (s):"), 0, 0)
        self.sp_inicio = QDoubleSpinBox()
        self.sp_inicio.setRange(0, 1e6)
        self.sp_inicio.setDecimals(3)
        gr.addWidget(self.sp_inicio, 0, 1)

        gr.addWidget(QLabel("Repeticiones:"), 0, 2)
        self.sp_rep = QSpinBox()
        self.sp_rep.setRange(1, 999)
        self.sp_rep.setValue(1)
        gr.addWidget(self.sp_rep, 0, 3)

        gr.addWidget(QLabel("Pausa entre repeticiones (s):"), 1, 0)
        self.sp_pausa = QDoubleSpinBox()
        self.sp_pausa.setRange(0, 1e5)
        self.sp_pausa.setDecimals(2)
        gr.addWidget(self.sp_pausa, 1, 1)

        self.chk_llenar = QCheckBox("Repetir hasta el final del registro")
        gr.addWidget(self.chk_llenar, 1, 2, 1, 2)
        lay.addWidget(gb_r)

        self.lb_resumen = QLabel("—")
        self.lb_resumen.setObjectName('sub')
        self.lb_resumen.setWordWrap(True)
        lay.addWidget(self.lb_resumen)

        bb = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        bb.button(QDialogButtonBox.Ok).setText("Aplicar protocolo")
        bb.button(QDialogButtonBox.Ok).setObjectName('primary')
        bb.accepted.connect(self._aceptar)
        bb.rejected.connect(self.reject)
        lay.addWidget(bb)

        self._add_fila("Inspiración", 3.0)
        self._add_fila("Retención inspiratoria", 10.0)
        self._add_fila("Espiración", 3.0)
        self._actualizar_resumen()

    # ------------------------------------------------------------ helpers
    def _add_fila(self, tipo, dur):
        r = self.tabla.rowCount()
        self.tabla.insertRow(r)
        cb = QComboBox()
        cb.addItems(TIPOS_FASE)
        cb.setCurrentText(tipo)
        cb.currentTextChanged.connect(self._actualizar_resumen)
        self.tabla.setCellWidget(r, 0, cb)
        sp = QDoubleSpinBox()
        sp.setRange(0.01, 3600)
        sp.setDecimals(2)
        sp.setValue(float(dur))
        sp.valueChanged.connect(self._actualizar_resumen)
        self.tabla.setCellWidget(r, 1, sp)
        self._actualizar_resumen()

    def _del_fila(self):
        r = self.tabla.currentRow()
        if r >= 0:
            self.tabla.removeRow(r)
            self._actualizar_resumen()

    def _mover(self, d):
        r = self.tabla.currentRow()
        n = self.tabla.rowCount()
        if r < 0 or not (0 <= r + d < n):
            return
        fases = self._leer_fases()
        fases[r], fases[r + d] = fases[r + d], fases[r]
        self.tabla.setRowCount(0)
        for t, du in fases:
            self._add_fila(t, du)
        self.tabla.setCurrentCell(r + d, 0)

    def _leer_fases(self):
        out = []
        for r in range(self.tabla.rowCount()):
            cb = self.tabla.cellWidget(r, 0)
            sp = self.tabla.cellWidget(r, 1)
            if cb and sp:
                out.append((cb.currentText(), float(sp.value())))
        return out

    def _aplicar_plantilla(self, fases):
        self.tabla.setRowCount(0)
        for t, d in fases:
            self._add_fila(t, d)

    def _cargar(self, proto):
        self.tabla.setRowCount(0)
        for t, d in proto.get('fases', []):
            self._add_fila(t, d)
        self.sp_inicio.setValue(proto.get('inicio', 0.0))
        self.sp_rep.setValue(proto.get('repeticiones', 1))
        self.sp_pausa.setValue(proto.get('pausa', 0.0))
        self.chk_llenar.setChecked(proto.get('llenar', False))

    def _actualizar_resumen(self):
        fases = self._leer_fases()
        if not fases:
            self.lb_resumen.setText("—")
            return
        dur = sum(d for _, d in fases)
        txt = " → ".join(f"{t.split()[0][:4]}. {d:g}s" for t, d in fases)
        extra = ""
        if self.dur_total:
            extra = f"  |  registro: {self.dur_total:.1f} s"
        self.lb_resumen.setText(f"Ciclo de {dur:g} s: {txt}{extra}")

    def _aceptar(self):
        if not self._leer_fases():
            QMessageBox.warning(self, "Vacío", "Añade al menos una fase.")
            return
        self.accept()

    def resultado(self):
        return {
            'fases': self._leer_fases(),
            'inicio': float(self.sp_inicio.value()),
            'repeticiones': int(self.sp_rep.value()),
            'pausa': float(self.sp_pausa.value()),
            'llenar': bool(self.chk_llenar.isChecked()),
        }


# =============================================================================
# PROCESADOR PRINCIPAL
# =============================================================================
class IntegralProcessor:
    """Motor de análisis: carga, detección, métricas y exportación."""

    def __init__(self):
        self.reset()

    def reset(self):
        self.fs = 1000.0
        self.tiempo = None
        self.archivo = ''
        self.i_ini = 0
        self.i_fin = 0
        self.headers = []
        # señales
        for s in ('ecg', 'pulso', 'resp', 'eda'):
            setattr(self, s, None)
            setattr(self, s + '_raw', None)
        # respiración
        self.resp_valles = np.array([], dtype=int)
        self.resp_picos = np.array([], dtype=int)
        self.resp_fines = np.array([], dtype=int)
        self.fines_manual = set()
        self.retenciones = []          # [{'ini':idx,'fin':idx,'tipo':str,'manual':bool}]
        self.protocolo = None
        self.fases_protocolo = []      # [{'ini':s,'fin':s,'tipo':str,'rep':int,'orden':int}]
        # ECG
        self.r_peaks = np.array([], dtype=int)
        self.q_puntos = {}             # {i_latido: idx}
        self.s_puntos = {}
        self.q_manual = set()
        self.s_manual = set()
        # pulso
        self.p1_picos = np.array([], dtype=int)
        self.p0_onsets = np.array([], dtype=int)
        self.p_fin = np.array([], dtype=int)
        self.p0_manual = set()
        self.pfin_manual = set()
        # ventanas de suavizado de las derivadas (nº de muestras, impar)
        self.vent_deriv = {'ecg': 9, 'pulso': 51, 'resp': 11, 'eda': 11}
        # EDA
        self.scr_auto = []             # [{'ini':idx,'pico':idx}]
        self.scr_manual = []
        self.scr_eliminados = set()
        # resultados
        self.df_resp = None
        self.df_ecg = None
        self.df_pulso = None
        self.df_sist = None
        self.df_scl = None
        self.df_scr = None
        self.df_recup = None
        self.df_recup_lat = None
        self.df_lat_scl = None
        self.resultantes = {}
        self.params = {}

    # =====================================================================
    # CARGA
    # =====================================================================
    def cargar_senales(self, data, headers, cols, fs, archivo='',
                       t_inicio=None, t_final=None):
        self.reset()
        self.fs = float(fs)
        self.headers = list(headers)
        self.archivo = archivo
        n = data.shape[0]
        self.tiempo = np.arange(n) / self.fs
        asignadas = []
        for clave in ('ecg', 'pulso', 'resp', 'eda'):
            c = cols.get(clave)
            if c is not None and 0 <= c < data.shape[1]:
                v = data[:, c].astype(float)
                # interpolar NaN aislados
                if np.any(np.isnan(v)):
                    idx = np.arange(len(v))
                    bueno = ~np.isnan(v)
                    if bueno.sum() > 1:
                        v = np.interp(idx, idx[bueno], v[bueno])
                setattr(self, clave + '_raw', v)
                setattr(self, clave, v.copy())
                asignadas.append(f"{clave.upper()}={headers[c] if c < len(headers) else c+1}")
        self.i_ini, self.i_fin = 0, n - 1
        if t_inicio is not None or t_final is not None:
            self.fijar_rango(t_inicio, t_final)
        self.params = {
            'Archivo': Path(archivo).name if archivo else '',
            'Frecuencia de muestreo (Hz)': self.fs,
            'Muestras': n,
            'Duración (s)': n / self.fs,
            'Intervalo analizado': self.texto_rango,
            'Señales asignadas': ', '.join(asignadas),
        }
        return True, (f"{n} muestras · {n/self.fs:.2f} s a {self.fs:g} Hz · "
                      f"{' | '.join(asignadas)} · {self.texto_rango}")

    @property
    def duracion(self):
        return 0.0 if self.tiempo is None else float(self.tiempo[-1])

    # ------------------------------------------------- intervalo de análisis
    @property
    def t_ini(self):
        return self.i_ini / self.fs

    @property
    def t_fin(self):
        return self.i_fin / self.fs

    @property
    def rango_completo(self):
        return (self.tiempo is None or
                (self.i_ini == 0 and self.i_fin >= len(self.tiempo) - 1))

    @property
    def texto_rango(self):
        if self.tiempo is None:
            return "—"
        if self.rango_completo:
            return f"Todo el registro (0 – {self.duracion:.2f} s)"
        return (f"{self.t_ini:.2f} – {self.t_fin:.2f} s "
                f"({self.t_fin - self.t_ini:.2f} s de {self.duracion:.2f} s)")

    def fijar_rango(self, t_inicio=None, t_final=None):
        """Restringe todo el análisis a un intervalo del registro."""
        if self.tiempo is None:
            return False, "No hay datos cargados"
        n = len(self.tiempo)
        i0 = 0 if t_inicio is None else int(np.clip(_idx(t_inicio, self.fs), 0, n - 1))
        i1 = n - 1 if t_final is None else int(np.clip(_idx(t_final, self.fs), 0, n - 1))
        if i1 - i0 < 10:
            return False, "El intervalo es demasiado corto"
        self.i_ini, self.i_fin = i0, i1
        self._aplicar_rango_a_marcas()
        self.params['Intervalo analizado'] = self.texto_rango
        return True, f"Intervalo de análisis: {self.texto_rango}"

    def _filtrar_rango(self, indices):
        """Deja solo los índices que caen dentro del intervalo de análisis."""
        if indices is None or len(indices) == 0:
            return np.array([], dtype=int)
        a = np.asarray(indices, dtype=int)
        return a[(a >= self.i_ini) & (a <= self.i_fin)]

    def _aplicar_rango_a_marcas(self):
        """
        Al cambiar el intervalo se borran las detecciones automáticas para que
        se rehagan sobre el nuevo tramo. Se conservan las marcas manuales que
        caen dentro (mesetas y SCR marcados a mano).
        """
        self.resp_valles = np.array([], dtype=int)
        self.resp_picos = np.array([], dtype=int)
        self.resp_fines = np.array([], dtype=int)
        self.fines_manual = set()
        self.r_peaks = np.array([], dtype=int)
        self.q_puntos, self.s_puntos = {}, {}
        self.q_manual, self.s_manual = set(), set()
        self.p1_picos = np.array([], dtype=int)
        self.p0_onsets = np.array([], dtype=int)
        self.p_fin = np.array([], dtype=int)
        self.p0_manual, self.pfin_manual = set(), set()
        self.scr_auto = []
        self.scr_eliminados = set()
        self.retenciones = [r for r in self.retenciones
                            if r.get('manual')
                            and self.i_ini <= (r['ini'] + r['fin']) // 2 <= self.i_fin]
        self.scr_manual = [x for x in self.scr_manual
                           if self.i_ini <= x['pico'] <= self.i_fin]
        for attr in ('df_resp', 'df_ecg', 'df_pulso', 'df_sist', 'df_scl', 'df_scr'):
            setattr(self, attr, None)

    def tiene(self, nombre):
        return getattr(self, nombre, None) is not None

    # =====================================================================
    # FILTROS
    # =====================================================================
    def filtrar(self, nombre, low=None, high=None, order=4):
        raw = getattr(self, nombre + '_raw', None)
        if raw is None:
            return False, f"No hay señal {nombre}"
        nyq = self.fs / 2.0
        try:
            if low and high:
                b, a = butter(order, [min(low / nyq, 0.99), min(high / nyq, 0.99)], btype='band')
            elif low:
                b, a = butter(order, min(low / nyq, 0.99), btype='high')
            elif high:
                b, a = butter(order, min(high / nyq, 0.99), btype='low')
            else:
                setattr(self, nombre, raw.copy())
                return True, "Señal restaurada"
            setattr(self, nombre, filtfilt(b, a, raw))
            return True, f"Filtro aplicado a {nombre.upper()}"
        except Exception as e:
            return False, str(e)

    def restaurar(self, nombre):
        raw = getattr(self, nombre + '_raw', None)
        if raw is not None:
            setattr(self, nombre, raw.copy())

    def deriv(self, nombre, suavizar=True, ventana=11, poly=3):
        s = getattr(self, nombre, None)
        if s is None:
            return None
        return derivada(s, self.fs, suavizar, ventana, poly)

    # =====================================================================
    # RESPIRACIÓN — detección
    # =====================================================================
    def detectar_resp(self, dist_picos_ms=2000, dist_valles_ms=2000,
                      prom_picos=0.0, prom_valles=0.0, forzar_alternancia=True,
                      refinar=True, modo='Automático', tol_pct=5.0):
        if self.resp is None:
            return False, "No hay señal de respiración"
        dp = max(1, int(dist_picos_ms * self.fs / 1000))
        dv = max(1, int(dist_valles_ms * self.fs / 1000))
        kp = {'distance': dp}
        kv = {'distance': dv}
        if prom_picos and prom_picos > 0:
            kp['prominence'] = prom_picos
        if prom_valles and prom_valles > 0:
            kv['prominence'] = prom_valles
        picos, _ = find_peaks(self.resp, **kp)
        valles, _ = find_peaks(-self.resp, **kv)
        picos = self._filtrar_rango(picos)
        valles = self._filtrar_rango(valles)

        # Respiración única / línea de base plana: los valles se derivan del pico
        unica = (modo == 'Respiración única') or (
            modo == 'Automático' and len(picos) >= 1
            and (len(valles) < 2 or len(picos) == 1
                 or len(valles) < len(picos)))
        if unica:
            self.resp_picos = np.asarray(picos, dtype=int)
            ok, msg = self.derivar_marcas_desde_picos(tol_pct)
            if ok:
                return True, (f"Respiración única · {msg}")

        if forzar_alternancia:
            valles, picos = self._alternar(valles, picos)
        self.resp_valles = np.asarray(valles, dtype=int)
        self.resp_picos = np.asarray(picos, dtype=int)
        if refinar:
            self.refinar_valles()
        self.detectar_fin_espiracion()
        return True, (f"Respiración: {len(self.resp_valles)} valles, "
                      f"{len(self.resp_picos)} picos → "
                      f"{max(0, len(self.resp_valles)-1)} ciclos")

    def derivar_marcas_desde_picos(self, tolerancia_pct=5.0):
        """
        Segmentación pensada para registros de UNA respiración sobre línea de
        base plana, donde `find_peaks` no encuentra valles porque el inicio de
        la inspiración no es un mínimo local sino el borde de una meseta.

        Partiendo de cada pico inspiratorio se retrocede hasta el nivel basal
        (inicio de la inspiración) y se avanza hasta volver a ese nivel
        (fin de la espiración).
        """
        if self.resp is None or len(self.resp_picos) == 0:
            return False, "Detecta primero los picos inspiratorios"
        picos = np.sort(self.resp_picos)
        y = self.resp
        valles, fines = [], []
        for k, pk in enumerate(picos):
            pk = int(pk)
            lim_i = int(picos[k - 1]) if k > 0 else self.i_ini
            lim_d = int(picos[k + 1]) if k + 1 < len(picos) else self.i_fin

            # --- hacia atrás: inicio de la inspiración ---
            seg = y[lim_i:pk] if pk > lim_i + 2 else y[max(self.i_ini, pk - 3):pk + 1]
            # percentil en vez de mínimo: inmune a un artefacto aislado o a deriva
            base = float(np.percentile(seg, 5)) if len(seg) else float(y[pk])
            tol = max(float(y[pk]) - base, 1e-12) * tolerancia_pct / 100.0
            j = pk
            while j > lim_i + 1 and float(y[j - 1]) > base + tol:
                j -= 1
            v_ini = int(max(lim_i, j - 1))
            if v_ini >= pk - 1:                     # el retroceso no avanzó: usa el mínimo
                v_ini = int(lim_i + np.argmin(seg)) if len(seg) else int(max(lim_i, pk - 1))
            valles.append(v_ini)

            # --- hacia delante: fin de la espiración ---
            seg2 = y[pk:lim_d] if lim_d > pk + 2 else y[pk:min(self.i_fin, pk + 3) + 1]
            base2 = float(np.percentile(seg2, 5)) if len(seg2) else float(y[pk])
            tol2 = max(float(y[pk]) - base2, 1e-12) * tolerancia_pct / 100.0
            j = pk
            while j < lim_d - 1 and float(y[j + 1]) > base2 + tol2:
                j += 1
            f_esp = int(min(lim_d, j + 1))
            if f_esp <= pk + 1:
                f_esp = int(pk + np.argmin(seg2)) if len(seg2) else int(min(lim_d, pk + 1))
            fines.append(f_esp)
        valles.append(int(fines[-1]))          # cierra el último ciclo
        self.resp_valles = np.unique(np.array(valles, dtype=int))
        self.resp_fines = np.unique(np.array(fines, dtype=int))
        self.fines_manual = set()
        return True, (f"Marcas derivadas de {len(picos)} pico(s): "
                      f"{len(self.resp_valles)} valles, {len(self.resp_fines)} fines")

    def refinar_valles(self, tolerancia_pct=5.0):
        """
        Cuando hay una pausa antes de inspirar, `find_peaks` deja el valle en
        cualquier punto de la meseta. Aquí se desplaza hacia delante hasta el
        último punto plano, es decir, donde de verdad arranca la inspiración.
        """
        if self.resp is None or len(self.resp_valles) == 0:
            return False, "Sin valles que refinar"
        pk = np.sort(self.resp_picos)
        nuevos, movidos = [], 0
        n = len(self.resp)
        for v in np.sort(self.resp_valles):
            v = int(v)
            sig = pk[pk > v]
            if len(sig) == 0:
                nuevos.append(v)
                continue
            i1 = int(sig[0])
            base = float(self.resp[v])
            amp = float(self.resp[i1]) - base
            if amp <= 0:
                nuevos.append(v)
                continue
            tol = amp * tolerancia_pct / 100.0
            j = v
            while j + 1 < min(i1, n) and (float(self.resp[j + 1]) - base) <= tol:
                j += 1
                if float(self.resp[j]) < base:      # mínimo aún más bajo
                    base = float(self.resp[j])
            if j > v:
                movidos += 1
            nuevos.append(j)
        self.resp_valles = np.unique(np.array(nuevos, dtype=int))
        return True, f"Valles ajustados al inicio de la inspiración: {movidos}"

    def detectar_fin_espiracion(self, tolerancia_pct=5.0):
        """
        Marca el FIN DE ESPIRACIÓN de cada ciclo: el punto en el que la señal
        deja de bajar. Cuando después viene una pausa o una retención, ese punto
        es anterior al valle que abre la respiración siguiente; cuando la
        respiración encadena sin pausa, coincide prácticamente con el valle.

        Se recorre hacia atrás desde el valle final mientras la señal siga dentro
        de una banda de `tolerancia_pct` % de la amplitud del ciclo. Los fines
        colocados a mano se conservan.
        """
        if self.resp is None:
            return False, "Sin señal respiratoria"
        v = np.sort(self.resp_valles)
        pk = np.sort(self.resp_picos)
        if len(v) < 2 or len(pk) < 1:
            return False, "Detecta primero valles y picos respiratorios"

        manuales = sorted(self.fines_manual)
        fines = []
        n_pausa = 0
        for i in range(len(v) - 1):
            i0, i2 = int(v[i]), int(v[i + 1])
            dentro = pk[(pk > i0) & (pk < i2)]
            if len(dentro) == 0:
                continue
            i1 = int(dentro[np.argmax(self.resp[dentro])])

            # ¿hay un fin puesto a mano en esta espiración?
            man = [m for m in manuales if i1 < m <= i2]
            if man:
                fines.append(int(man[0]))
                continue

            # ¿hay una meseta que termina junto al valle? el fin es su inicio
            tol_idx = max(2, int(0.05 * self.fs))
            inicio_meseta = None
            for r in self.retenciones:
                if r['fin'] >= i2 - tol_idx and r['ini'] > i1:
                    inicio_meseta = (r['ini'] if inicio_meseta is None
                                     else min(inicio_meseta, r['ini']))
            if inicio_meseta is not None:
                fines.append(int(inicio_meseta))
                n_pausa += 1
                continue

            # retroceso dentro de la banda de tolerancia
            base = float(self.resp[i2])
            amp = float(self.resp[i1]) - base
            if amp <= 0:
                fines.append(i2)
                continue
            tol = amp * tolerancia_pct / 100.0
            j = i2
            while j > i1 + 1 and abs(float(self.resp[j - 1]) - base) <= tol:
                j -= 1
            fines.append(int(j))
            if (i2 - j) / self.fs > 0.3:
                n_pausa += 1

        self.resp_fines = np.unique(np.array(fines, dtype=int))
        return True, (f"Fines de espiración: {len(self.resp_fines)} "
                      f"({n_pausa} con pausa posterior · "
                      f"{len(self.fines_manual)} manuales)")

    def ciclos(self):
        """
        Construye los ciclos respiratorios a partir de los PICOS, no de pares de
        valles. Cada ciclo es {'i0': inicio de inspiración, 'i1': pico,
        'ife': fin de espiración, 'i2': inicio de la inspiración siguiente}.

        Basta con un valle, un pico y un fin de espiración para que se reconozca
        una respiración aislada; si falta el fin, lo cierra el valle siguiente y
        viceversa.
        """
        if self.resp is None:
            return []
        v = np.sort(np.asarray(self.resp_valles, dtype=int))
        p = np.sort(np.asarray(self.resp_picos, dtype=int))
        f = np.sort(np.asarray(self.resp_fines, dtype=int))
        salida = []
        for k, i1 in enumerate(p):
            i1 = int(i1)
            v_ant = v[v < i1]
            if len(v_ant) == 0:
                continue                       # sin inicio de inspiración marcado
            i0 = int(v_ant[-1])
            if k > 0 and i0 <= int(p[k - 1]):
                continue                       # ese valle ya cerró el ciclo anterior
            f_post = f[f > i1]
            v_post = v[v > i1]
            if k + 1 < len(p):                 # no invadir el ciclo siguiente
                f_post = f_post[f_post <= p[k + 1]]
                v_post = v_post[v_post <= p[k + 1]]
            if len(f_post):
                ife = int(f_post[0])
            elif len(v_post):
                ife = int(v_post[0])
            else:
                ife = int(min(self.i_fin, len(self.resp) - 1))
            i2 = int(v_post[0]) if len(v_post) else ife
            if i2 < ife:
                i2 = ife
            if ife <= i1:
                continue
            salida.append({'i0': i0, 'i1': i1, 'ife': ife, 'i2': i2})
        return salida

    def fin_espiracion_de(self, i1, i2):
        """Fin de espiración del ciclo cuyo pico es i1 y cuyo valle final es i2."""
        f = self.resp_fines
        if f is None or len(f) == 0:
            return int(i2)
        dentro = f[(f > i1) & (f <= i2)]
        if len(dentro) == 0:
            return int(i2)
        manual = [x for x in dentro if int(x) in self.fines_manual]
        return int(manual[0]) if manual else int(dentro[-1])

    def _alternar(self, valles, picos):
        """Fuerza la secuencia valle → pico → valle conservando extremos óptimos."""
        if len(valles) == 0 or len(picos) == 0:
            return valles, picos
        eventos = [(int(i), 'v') for i in valles] + [(int(i), 'p') for i in picos]
        eventos.sort()
        limpio = []
        for idx, tipo in eventos:
            if not limpio:
                limpio.append((idx, tipo))
                continue
            if tipo == limpio[-1][1]:
                # conservar el más extremo del par
                prev_idx = limpio[-1][0]
                if tipo == 'p':
                    mejor = idx if self.resp[idx] > self.resp[prev_idx] else prev_idx
                else:
                    mejor = idx if self.resp[idx] < self.resp[prev_idx] else prev_idx
                limpio[-1] = (mejor, tipo)
            else:
                limpio.append((idx, tipo))
        v = np.array([i for i, t in limpio if t == 'v'], dtype=int)
        p = np.array([i for i, t in limpio if t == 'p'], dtype=int)
        return v, p

    # ---------------------------------------------------- edición manual
    NOMBRE_MARCA = {'valle': 'Valle (inicio de inspiración)',
                    'pico': 'Pico inspiratorio',
                    'fin': 'Fin de espiración'}

    def _attr_marca(self, tipo):
        return {'valle': 'resp_valles', 'pico': 'resp_picos',
                'fin': 'resp_fines'}.get(tipo)

    def agregar_marca_resp(self, t_seg, tipo, ajustar_ms=0):
        """tipo: 'valle' | 'pico' | 'fin'. ajustar_ms>0 busca el extremo local."""
        if self.resp is None:
            return False, "Sin señal respiratoria"
        attr = self._attr_marca(tipo)
        if attr is None:
            return False, f"Tipo de marca desconocido: {tipo}"
        idx = np.clip(_idx(t_seg, self.fs), 0, len(self.resp) - 1)
        if ajustar_ms > 0 and tipo in ('valle', 'pico'):
            w = max(1, int(ajustar_ms * self.fs / 1000))
            a, b = max(0, idx - w), min(len(self.resp), idx + w + 1)
            seg = self.resp[a:b]
            idx = a + (int(np.argmin(seg)) if tipo == 'valle' else int(np.argmax(seg)))
        if tipo == 'fin':
            # el fin manual sustituye a cualquier fin automático de esa espiración
            pk = np.sort(self.resp_picos); v = np.sort(self.resp_valles)
            ant = pk[pk < idx]
            sig = v[v > idx]
            lo = int(ant[-1]) if len(ant) else 0
            hi = int(sig[0]) if len(sig) else len(self.resp) - 1
            viejos = getattr(self, attr)
            conservar = [x for x in viejos
                         if not (lo < x <= hi and int(x) not in self.fines_manual)]
            setattr(self, attr, np.array(sorted(conservar), dtype=int))
            self.fines_manual.add(int(idx))
        setattr(self, attr, np.unique(np.append(getattr(self, attr), idx)))
        return True, f"{self.NOMBRE_MARCA[tipo]} en {idx/self.fs:.3f} s"

    def eliminar_marca_resp(self, t_seg, tipo, tol_s=1.0):
        attr = self._attr_marca(tipo)
        if attr is None:
            return False, f"Tipo de marca desconocido: {tipo}"
        arr = getattr(self, attr)
        if arr is None or len(arr) == 0:
            return False, "No hay marcas de ese tipo"
        t = _seg(arr, self.fs)
        j = mas_cercano(t, t_seg)
        if j is None or abs(t[j] - t_seg) > tol_s:
            return False, "No hay ninguna marca cercana"
        self.fines_manual.discard(int(arr[j]))
        setattr(self, attr, np.delete(arr, j))
        return True, f"{self.NOMBRE_MARCA[tipo]} eliminado ({t[j]:.3f} s)"

    def mover_marca_resp(self, t_origen, t_destino, tipo, tol_s=1.5):
        ok, msg = self.eliminar_marca_resp(t_origen, tipo, tol_s)
        if not ok:
            return False, msg
        return self.agregar_marca_resp(t_destino, tipo, ajustar_ms=0)

    # ------------------------------------------------------- retenciones
    def detectar_pausas(self, dur_min_s=1.0, umbral_pct=10.0,
                        tipo_bajas='Pausa respiratoria'):
        """
        Detecta mesetas de la señal respiratoria por criterio de AMPLITUD: tramos
        en los que la señal no varía más de `umbral_pct` % de la amplitud
        respiratoria durante al menos `dur_min_s` segundos.

        Sirve igual para retenciones voluntarias del ejercicio y para las pausas
        espontáneas que aparecen entre respiraciones en reposo. Es más estable
        que el criterio de derivada porque no se contamina con el ruido.
        Las mesetas marcadas a mano se conservan.
        """
        if self.resp is None:
            return False, "Sin señal respiratoria"
        from scipy.ndimage import maximum_filter1d, minimum_filter1d

        y = np.asarray(self.resp, dtype=float)
        n_min = max(3, int(dur_min_s * self.fs))
        k = n_min if n_min % 2 == 1 else n_min + 1
        k = min(k, len(y) - 1 if len(y) % 2 == 0 else len(y) - 2)
        if k < 3:
            return False, "Registro demasiado corto para esa duración mínima"

        lo, hi = np.percentile(y[self.i_ini:self.i_fin + 1], [5, 95])
        amp_ref = float(hi - lo)
        if amp_ref <= 0:
            return False, "La señal respiratoria no tiene variación"
        banda = amp_ref * umbral_pct / 100.0

        recorrido = maximum_filter1d(y, k) - minimum_filter1d(y, k)
        quieto = recorrido < banda

        self.retenciones = [r for r in self.retenciones if r.get('manual')]
        n_manuales = len(self.retenciones)
        ocupado = np.zeros(len(y), dtype=bool)
        for r in self.retenciones:
            ocupado[r['ini']:r['fin'] + 1] = True

        quieto[:self.i_ini] = False
        quieto[self.i_fin + 1:] = False

        nuevos = {}
        i = 0
        while i < len(quieto):
            if not quieto[i]:
                i += 1
                continue
            j = i
            while j < len(quieto) and quieto[j]:
                j += 1
            # el filtro centrado encoge la meseta: la reexpandimos hasta el
            # punto en que la señal se sale de la banda
            a, b = i, j - 1
            centro = float(np.median(y[a:b + 1]))
            while a > 0 and abs(y[a - 1] - centro) <= banda / 2:
                a -= 1
            while b < len(y) - 1 and abs(y[b + 1] - centro) <= banda / 2:
                b += 1
            if (b - a) >= n_min and not ocupado[a:b + 1].any():
                tipo = self._tipo_pausa(a, b, tipo_bajas)
                self.retenciones.append({'ini': int(a), 'fin': int(b),
                                         'tipo': tipo, 'manual': False})
                ocupado[a:b + 1] = True
                nuevos[tipo] = nuevos.get(tipo, 0) + 1
            i = j

        self.retenciones.sort(key=lambda r: r['ini'])
        total = sum(nuevos.values())
        detalle = ', '.join(f"{k2}: {v}" for k2, v in nuevos.items())
        return True, (f"Mesetas automáticas: {total}"
                      + (f" ({detalle})" if detalle else "")
                      + f" · manuales conservadas: {n_manuales}")

    # alias por compatibilidad
    detectar_retenciones = detectar_pausas

    def _tipo_pausa(self, i, j, tipo_bajas='Pausa respiratoria', ventana_s=30.0):
        """
        Clasifica una meseta por su NIVEL dentro del rango respiratorio local:
        nivel alto → retención inspiratoria (aire retenido dentro)
        nivel bajo → pausa espontánea o retención espiratoria (pulmón vacío)
        """
        seg = self.resp[i:j + 1]
        if len(seg) == 0:
            return 'Retención'
        nivel = float(np.mean(seg))
        w = int(ventana_s * self.fs)
        a, b = max(0, i - w), min(len(self.resp), j + w)
        local = self.resp[a:b]
        lo, hi = np.percentile(local, [5, 95])
        if hi - lo <= 0:
            return 'Retención'
        pos = (nivel - lo) / (hi - lo)
        if pos >= 0.60:
            return 'Retención inspiratoria'
        if pos <= 0.40:
            return tipo_bajas
        return 'Retención'

    def _tipo_retencion(self, idx):
        return self._tipo_pausa(idx, idx)

    def cambiar_tipo_pausa(self, t_seg, tipo):
        """Reclasifica manualmente la meseta que contiene el tiempo indicado."""
        idx = _idx(t_seg, self.fs)
        for r in self.retenciones:
            if r['ini'] <= idx <= r['fin']:
                previo = r['tipo']
                r['tipo'] = tipo
                r['manual'] = True
                return True, f"Meseta {previo} → {tipo}"
        return False, "No hay ninguna meseta en ese punto"

    def agregar_retencion(self, t1, t2, tipo=None):
        if self.resp is None:
            return False, "Sin señal respiratoria"
        i1, i2 = sorted([_idx(t1, self.fs), _idx(t2, self.fs)])
        i1 = max(0, i1)
        i2 = min(len(self.resp) - 1, i2)
        if i2 - i1 < 2:
            return False, "Intervalo demasiado corto"
        if tipo is None:
            tipo = self._tipo_pausa(i1, i2)
        self.retenciones.append({'ini': i1, 'fin': i2, 'tipo': tipo, 'manual': True})
        self.retenciones.sort(key=lambda r: r['ini'])
        return True, f"Meseta manual {i1/self.fs:.2f}–{i2/self.fs:.2f} s ({tipo})"

    def eliminar_retencion(self, t_seg):
        idx = _idx(t_seg, self.fs)
        for k, r in enumerate(self.retenciones):
            if r['ini'] <= idx <= r['fin']:
                self.retenciones.pop(k)
                return True, "Retención eliminada"
        return False, "No hay retención en ese punto"

    def _retencion_en(self, idx):
        for r in self.retenciones:
            if r['ini'] <= idx <= r['fin']:
                return r
        return None

    def _retenciones_en_rango(self, i1, i2):
        out = []
        for r in self.retenciones:
            a, b = max(i1, r['ini']), min(i2, r['fin'])
            if b > a:
                out.append((a, b, r['tipo']))
        return out

    # ---------------------------------------------------------- protocolo
    def aplicar_protocolo(self, proto):
        """Convierte la definición del protocolo en una lista de fases temporales."""
        self.protocolo = proto
        fases = proto.get('fases', [])
        if not fases:
            self.fases_protocolo = []
            return False, "Protocolo vacío"
        dur_ciclo = sum(d for _, d in fases) + proto.get('pausa', 0.0)
        t = float(proto.get('inicio', 0.0))
        limite = self.t_fin
        n_rep = int(proto.get('repeticiones', 1))
        if proto.get('llenar') and dur_ciclo > 0:
            n_rep = max(1, int(np.floor((limite - t) / dur_ciclo)))
        salida = []
        for rep in range(n_rep):
            for k, (tipo, dur) in enumerate(fases):
                if t > limite:
                    break
                salida.append({'ini': t, 'fin': min(t + dur, limite),
                               'tipo': tipo, 'rep': rep + 1, 'orden': k + 1})
                t += dur
            t += proto.get('pausa', 0.0)
        self.fases_protocolo = salida
        return True, f"Protocolo aplicado: {n_rep} repeticiones, {len(salida)} fases"

    def limpiar_protocolo(self):
        self.protocolo = None
        self.fases_protocolo = []

    def fase_protocolo_en(self, idx):
        """Retorna (tipo, repetición, orden) del protocolo para el índice dado."""
        if not self.fases_protocolo:
            return ('', np.nan, np.nan)
        t = idx / self.fs
        for f in self.fases_protocolo:
            if f['ini'] <= t < f['fin']:
                return (f['tipo'], f['rep'], f['orden'])
        return ('', np.nan, np.nan)

    def sincronizar_protocolo_con_marcas(self):
        """Genera valles/picos coherentes con el protocolo (para métricas por respiración)."""
        if not self.fases_protocolo or self.resp is None:
            return False, "No hay protocolo aplicado"
        valles, picos, fines = [], [], []
        for f in self.fases_protocolo:
            i0 = np.clip(_idx(f['ini'], self.fs), 0, len(self.resp) - 1)
            i1 = np.clip(_idx(f['fin'], self.fs), 0, len(self.resp) - 1)
            if f['tipo'] == 'Inspiración':
                valles.append(i0)
                picos.append(i1)
            elif f['tipo'] == 'Espiración':
                valles.append(i1)
                fines.append(i1)
        # retenciones del protocolo
        self.retenciones = [r for r in self.retenciones if r.get('manual')]
        for f in self.fases_protocolo:
            if f['tipo'].startswith('Retención'):
                self.retenciones.append({
                    'ini': np.clip(_idx(f['ini'], self.fs), 0, len(self.resp) - 1),
                    'fin': np.clip(_idx(f['fin'], self.fs), 0, len(self.resp) - 1),
                    'tipo': f['tipo'], 'manual': False})
        self.retenciones.sort(key=lambda r: r['ini'])
        self.resp_valles = np.unique(np.array(valles, dtype=int))
        self.resp_picos = np.unique(np.array(picos, dtype=int))
        self.resp_fines = np.unique(np.array(fines, dtype=int))
        self.fines_manual = set()
        return True, (f"Marcas generadas desde el protocolo: {len(self.resp_valles)} valles, "
                      f"{len(self.resp_picos)} picos, {len(self.resp_fines)} fines")

    def retenciones_de_respiracion(self, i0, i1, ife, i_lim):
        """
        Retenciones de una respiración → {tipo: (inicio_s, fin_s)}

          inspiratoria → la primera que empieza entre el inicio de la inspiración
                         y el fin de la espiración
          espiratoria  → la primera que empieza después del pico inspiratorio y
                         antes del inicio de la respiración siguiente (o el final
                         del intervalo); incluye la que sigue al fin de espiración

        Así la línea de base en reposo que queda tras la maniobra no se toma como
        retención inspiratoria aunque la detección automática la etiquete así.
        """
        limites = {'Retención inspiratoria': (i0, ife),
                   'Retención espiratoria': (i1 + 1, i_lim)}
        out = {}
        for tipo, (a, b) in limites.items():
            sel = sorted((r for r in self.retenciones
                          if r['tipo'] == tipo and a <= int(r['ini']) < b),
                         key=lambda r: int(r['ini']))
            out[tipo] = ((int(sel[0]['ini']) / self.fs, int(sel[0]['fin']) / self.fs)
                         if sel else (np.nan, np.nan))
        return out

    # ------------------------------------------------------- fase por idx
    def fase_respiratoria(self, idx):
        """'Inspiración' | 'Espiración' | 'Retención ...' | 'Desconocida'."""
        r = self._retencion_en(idx)
        if r is not None:
            return r['tipo']
        if self.fases_protocolo:
            tipo, _, _ = self.fase_protocolo_en(idx)
            if tipo:
                return tipo
        if len(self.resp_picos) == 0 and len(self.resp_valles) == 0:
            return 'Desconocida'
        if len(self.resp_valles) and idx < int(np.min(self.resp_valles)):
            return 'Pre-inspiración'
        p_ant = self.resp_picos[self.resp_picos <= idx] if len(self.resp_picos) else np.array([])
        v_ant = self.resp_valles[self.resp_valles <= idx] if len(self.resp_valles) else np.array([])
        if len(p_ant) == 0 and len(v_ant) == 0:
            return 'Pre-inspiración'
        if len(p_ant) == 0:
            return 'Inspiración'
        if len(v_ant) == 0:
            return 'Espiración'
        if v_ant[-1] > p_ant[-1]:
            return 'Inspiración'
        # tras el pico: espiración hasta el fin marcado, después pausa
        f = self.resp_fines
        if f is not None and len(f):
            f_ant = f[(f <= idx) & (f > p_ant[-1])]
            if len(f_ant):
                return 'Pausa respiratoria'
        return 'Espiración'

    def ciclo_respiratorio_en(self, idx):
        """Número de ciclo (1-based) al que pertenece el índice."""
        for k, c in enumerate(self.ciclos()):
            if c['i0'] <= idx <= c['i2']:
                return int(k + 1)
        return np.nan

    # =====================================================================
    # RESPIRACIÓN — métricas por respiración
    # =====================================================================
    def metricas_respiracion(self, suavizar_deriv=True, ventana_deriv=None):
        if self.resp is None:
            return None, "No hay señal de respiración"
        if ventana_deriv is None:
            ventana_deriv = self.vent_deriv.get('resp', 11)
        ciclos = self.ciclos()
        if not ciclos and len(self.resp_picos) >= 1:
            # último intento: derivar las marcas a partir de los picos
            self.derivar_marcas_desde_picos()
            ciclos = self.ciclos()
        if not ciclos:
            return None, ("No se pudo delimitar ninguna respiración. Hace falta al "
                          "menos un valle de inicio y un pico inspiratorio; el fin de "
                          "espiración se deduce si no está marcado.")
        d = derivada(self.resp, self.fs, suavizar_deriv, ventana_deriv)
        filas = []
        for i, cic in enumerate(ciclos):
            i0, i1, ife, i2 = cic['i0'], cic['i1'], cic['ife'], cic['i2']

            t0, t1, t2 = i0 / self.fs, i1 / self.fs, i2 / self.fs
            tfe = ife / self.fs
            # Retenciones por posición (para descontarlas de Ti y Te)
            dur_en_rama_i = sum((b - a) for a, b, _ in
                                self._retenciones_en_rango(i0, i1)) / self.fs
            dur_en_rama_e = sum((b - a) for a, b, _ in
                                self._retenciones_en_rango(i1, ife)) / self.fs
            # Retenciones por tipo dentro del ciclo completo
            ret_ciclo = self._retenciones_en_rango(i0, i2)
            dur_ret_i = sum((b - a) for a, b, tp in ret_ciclo
                            if tp == 'Retención inspiratoria') / self.fs
            dur_ret_e = sum((b - a) for a, b, tp in ret_ciclo
                            if tp == 'Retención espiratoria') / self.fs
            dur_pausa = sum((b - a) for a, b, tp in ret_ciclo
                            if tp == 'Pausa respiratoria') / self.fs
            dur_ret_o = sum((b - a) for a, b, tp in ret_ciclo
                            if tp not in ('Retención inspiratoria',
                                          'Retención espiratoria',
                                          'Pausa respiratoria')) / self.fs

            # Tiempo entre el fin de espiración y el arranque de la siguiente
            # inspiración: pausa o retención post-espiratoria del ciclo
            dur_post = max(0.0, (i2 - ife) / self.fs)

            ti_bruto = t1 - t0
            te_bruto = tfe - t1                 # pico → fin de espiración marcado
            te_hasta_valle = t2 - t1            # pico → valle siguiente

            amp_i = float(self.resp[i1] - self.resp[i0])
            amp_e = float(self.resp[i1] - self.resp[ife])

            seg_i = d[i0:max(i1, i0 + 1)]
            seg_e = d[i1:max(ife, i1 + 1)]
            if len(seg_i) > 0:
                k_i = int(np.argmax(seg_i))
                dmax_i, t_dmax_i = float(seg_i[k_i]), (i0 + k_i) / self.fs
            else:
                dmax_i, t_dmax_i = np.nan, np.nan
            if len(seg_e) > 0:
                k_e = int(np.argmin(seg_e))
                dmax_e, t_dmax_e = float(seg_e[k_e]), (i1 + k_e) / self.fs
            else:
                dmax_e, t_dmax_e = np.nan, np.nan

            fase_pr, rep_pr, orden_pr = self.fase_protocolo_en(i0)

            # Retenciones de esta respiración: las que empiezan entre su inicio de
            # inspiración y el de la siguiente (incluye la retención espiratoria
            # posterior al fin de espiración)
            i_lim = ciclos[i + 1]['i0'] if i + 1 < len(ciclos) else self.i_fin + 1
            ret_r = self.retenciones_de_respiracion(i0, i1, ife, i_lim)
            ri_a, ri_b = ret_r['Retención inspiratoria']
            re_a, re_b = ret_r['Retención espiratoria']

            filas.append({
                'N_Respiracion': len(filas) + 1,
                'Intervalo_entre_valles': i + 1,
                'Inicio_Insp_s': t0,
                'Pico_Insp_s': t1,
                'Fin_Esp_s': tfe,
                'Inicio_Insp_siguiente_s': t2,
                'Fin_Esp_Manual': 'Sí' if ife in self.fines_manual else 'No',
                'Tiempo_Inspiratorio_s': ti_bruto,
                'Tiempo_Inspiratorio_neto_s': ti_bruto - dur_en_rama_i,
                'Tiempo_Espiratorio_s': te_bruto,
                'Tiempo_Espiratorio_neto_s': te_bruto - dur_en_rama_e,
                'Tiempo_Espiratorio_hasta_valle_s': te_hasta_valle,
                'Retencion_inspiratoria_s': dur_ret_i,
                'Retencion_espiratoria_s': dur_ret_e,
                'Pausa_respiratoria_s': dur_pausa,
                'Pausa_post_espiratoria_s': dur_post,
                'Meseta_sin_clasificar_s': dur_ret_o,
                'Pausa_total_s': dur_ret_i + dur_ret_e + dur_pausa + dur_ret_o,
                'Inicio_Ret_Insp_s': ri_a,
                'Fin_Ret_Insp_s': ri_b,
                'Duracion_Ret_Insp_s': ri_b - ri_a,
                'Inicio_Ret_Esp_s': re_a,
                'Fin_Ret_Esp_s': re_b,
                'Duracion_Ret_Esp_s': re_b - re_a,
                'Duracion_Ciclo_s': t2 - t0,
                'Relacion_Ti_Te': (ti_bruto / te_bruto) if te_bruto > 0 else np.nan,
                'Amplitud_Insp_cruda': amp_i,
                'Amplitud_Esp_cruda': amp_e,
                'Valor_Valle_Inicial': float(self.resp[i0]),
                'Valor_Pico': float(self.resp[i1]),
                'Valor_Fin_Esp': float(self.resp[ife]),
                'Valor_Valle_Final': float(self.resp[i2]),
                'dResp_dt_max_insp': dmax_i,
                'Tiempo_dResp_dt_max_insp_s': t_dmax_i,
                'dResp_dt_max_esp': dmax_e,
                'Tiempo_dResp_dt_max_esp_s': t_dmax_e,
                'dResp_dt_max_esp_abs': abs(dmax_e) if not np.isnan(dmax_e) else np.nan,
                'Fase_Protocolo': fase_pr,
                'Repeticion_Protocolo': rep_pr,
                'Orden_Fase_Protocolo': orden_pr,
            })

        if not filas:
            return None, "No se pudo construir ningún ciclo respiratorio válido"

        df = pd.DataFrame(filas)
        # Período entre respiraciones y frecuencia respiratoria
        df['Periodo_Respiratorio_s'] = df['Inicio_Insp_s'].diff().shift(-1)
        df.loc[df.index[-1], 'Periodo_Respiratorio_s'] = df['Duracion_Ciclo_s'].iloc[-1]
        df['Frecuencia_Respiratoria_rpm'] = 60.0 / df['Periodo_Respiratorio_s']
        df['Frecuencia_Respiratoria_Hz'] = 1.0 / df['Periodo_Respiratorio_s']
        # Amplitudes corregidas por la amplitud máxima
        max_i = df['Amplitud_Insp_cruda'].abs().max()
        max_e = df['Amplitud_Esp_cruda'].abs().max()
        df['Amplitud_Insp_normalizada'] = df['Amplitud_Insp_cruda'] / max_i if max_i else np.nan
        df['Amplitud_Esp_normalizada'] = df['Amplitud_Esp_cruda'] / max_e if max_e else np.nan
        df['Amplitud_Insp_max_referencia'] = max_i
        df['Amplitud_Esp_max_referencia'] = max_e

        orden = ['N_Respiracion', 'Intervalo_entre_valles',
                 'Inicio_Insp_s', 'Pico_Insp_s', 'Fin_Esp_s',
                 'Inicio_Insp_siguiente_s', 'Fin_Esp_Manual',
                 'Tiempo_Inspiratorio_s', 'Tiempo_Inspiratorio_neto_s',
                 'Tiempo_Espiratorio_s', 'Tiempo_Espiratorio_neto_s',
                 'Tiempo_Espiratorio_hasta_valle_s',
                 'Retencion_inspiratoria_s', 'Retencion_espiratoria_s',
                 'Pausa_respiratoria_s', 'Pausa_post_espiratoria_s',
                 'Meseta_sin_clasificar_s', 'Pausa_total_s',
                 'Inicio_Ret_Insp_s', 'Fin_Ret_Insp_s', 'Duracion_Ret_Insp_s',
                 'Inicio_Ret_Esp_s', 'Fin_Ret_Esp_s', 'Duracion_Ret_Esp_s',
                 'Duracion_Ciclo_s', 'Relacion_Ti_Te',
                 'Amplitud_Insp_cruda', 'Amplitud_Insp_normalizada',
                 'Amplitud_Esp_cruda', 'Amplitud_Esp_normalizada',
                 'Amplitud_Insp_max_referencia', 'Amplitud_Esp_max_referencia',
                 'Valor_Valle_Inicial', 'Valor_Pico', 'Valor_Fin_Esp',
                 'Valor_Valle_Final',
                 'dResp_dt_max_insp', 'Tiempo_dResp_dt_max_insp_s',
                 'dResp_dt_max_esp', 'dResp_dt_max_esp_abs', 'Tiempo_dResp_dt_max_esp_s',
                 'Periodo_Respiratorio_s', 'Frecuencia_Respiratoria_rpm',
                 'Frecuencia_Respiratoria_Hz',
                 'Fase_Protocolo', 'Repeticion_Protocolo', 'Orden_Fase_Protocolo']
        df = df[[c for c in orden if c in df.columns]]
        self.df_resp = df
        return df, f"{len(df)} respiraciones analizadas"

    # =====================================================================
    # ECG
    # =====================================================================
    def detectar_r(self, dist_ms=400, prominencia=0.0, altura_pct=None, invertir=False):
        if self.ecg is None:
            return False, "No hay señal ECG"
        senal = -self.ecg if invertir else self.ecg
        kw = {'distance': max(1, int(dist_ms * self.fs / 1000))}
        if prominencia and prominencia > 0:
            kw['prominence'] = prominencia
        if altura_pct is not None:
            kw['height'] = np.percentile(senal, float(altura_pct))
        self.r_peaks, _ = find_peaks(senal, **kw)
        self.r_peaks = self._filtrar_rango(self.r_peaks)
        self.q_puntos, self.s_puntos = {}, {}
        self.q_manual, self.s_manual = set(), set()
        return True, f"R detectadas: {len(self.r_peaks)}"

    def detectar_qs(self, ventana_q_ms=80, ventana_s_ms=80):
        """Q = mínimo antes de R; S = mínimo después de R."""
        if self.ecg is None or len(self.r_peaks) == 0:
            return False, "Detecta primero las ondas R"
        wq = max(1, int(ventana_q_ms * self.fs / 1000))
        ws = max(1, int(ventana_s_ms * self.fs / 1000))
        n = len(self.ecg)
        for i, r in enumerate(self.r_peaks):
            r = int(r)
            if i not in self.q_manual:
                a = max(0, r - wq)
                seg = self.ecg[a:r]
                self.q_puntos[i] = (a + int(np.argmin(seg))) if len(seg) >= 2 else None
            if i not in self.s_manual:
                b = min(n, r + ws + 1)
                seg = self.ecg[r + 1:b]
                self.s_puntos[i] = (r + 1 + int(np.argmin(seg))) if len(seg) >= 2 else None
        return True, (f"Q/S detectadas en {len(self.r_peaks)} latidos "
                      f"(manuales conservadas: Q={len(self.q_manual)}, S={len(self.s_manual)})")

    def fijar_q_manual(self, i_latido, t_seg):
        idx = np.clip(_idx(t_seg, self.fs), 0, len(self.ecg) - 1)
        self.q_puntos[i_latido] = int(idx)
        self.q_manual.add(i_latido)
        return True, f"Q del latido {i_latido+1} → {idx/self.fs:.4f} s"

    def fijar_s_manual(self, i_latido, t_seg):
        idx = np.clip(_idx(t_seg, self.fs), 0, len(self.ecg) - 1)
        self.s_puntos[i_latido] = int(idx)
        self.s_manual.add(i_latido)
        return True, f"S del latido {i_latido+1} → {idx/self.fs:.4f} s"

    def restaurar_q_auto(self, i_latido, ventana_q_ms=80):
        self.q_manual.discard(i_latido)
        r = int(self.r_peaks[i_latido])
        w = max(1, int(ventana_q_ms * self.fs / 1000))
        a = max(0, r - w)
        seg = self.ecg[a:r]
        self.q_puntos[i_latido] = (a + int(np.argmin(seg))) if len(seg) >= 2 else None

    def restaurar_s_auto(self, i_latido, ventana_s_ms=80):
        self.s_manual.discard(i_latido)
        r = int(self.r_peaks[i_latido])
        w = max(1, int(ventana_s_ms * self.fs / 1000))
        b = min(len(self.ecg), r + w + 1)
        seg = self.ecg[r + 1:b]
        self.s_puntos[i_latido] = (r + 1 + int(np.argmin(seg))) if len(seg) >= 2 else None

    def metricas_ecg(self, suavizar_deriv=True, ventana_deriv=None, ventana_desc_ms=120):
        if self.ecg is None or len(self.r_peaks) == 0:
            return None, "No hay ondas R detectadas"
        if not self.q_puntos:
            self.detectar_qs()
        if ventana_deriv is None:
            ventana_deriv = self.vent_deriv.get('ecg', 9)
        d = derivada(self.ecg, self.fs, suavizar_deriv, ventana_deriv)
        n = len(self.ecg)
        w_desc = max(2, int(ventana_desc_ms * self.fs / 1000))
        filas = []
        for i, r in enumerate(self.r_peaks):
            r = int(r)
            q = self.q_puntos.get(i)
            s = self.s_puntos.get(i)
            tq = q / self.fs if q is not None else np.nan
            tr = r / self.fs
            ts = s / self.fs if s is not None else np.nan

            ppi = (tr - tq) * 1000.0 if q is not None else np.nan
            qrs_dur = (ts - tq) * 1000.0 if (q is not None and s is not None) else np.nan
            v_r = float(self.ecg[r])
            v_q = val_o_nan(self.ecg, q)
            v_s = val_o_nan(self.ecg, s)
            qrs_amp = v_r - np.nanmin([v_q, v_s]) if not (np.isnan(v_q) and np.isnan(v_s)) else np.nan

            # derivada máxima de ascenso: Q→R (o ventana equivalente)
            a_asc = q if q is not None else max(0, r - w_desc)
            seg_a = d[a_asc:max(r + 1, a_asc + 1)]
            if len(seg_a) > 0:
                k = int(np.argmax(seg_a))
                d_asc, t_d_asc = float(seg_a[k]), (a_asc + k) / self.fs
            else:
                d_asc, t_d_asc = np.nan, np.nan
            # derivada máxima de descenso: R→S (o ventana fija)
            b_desc = (s + 1) if s is not None else min(n, r + w_desc)
            seg_b = d[r:max(b_desc, r + 1)]
            if len(seg_b) > 0:
                k = int(np.argmin(seg_b))
                d_desc, t_d_desc = float(seg_b[k]), (r + k) / self.fs
            else:
                d_desc, t_d_desc = np.nan, np.nan

            fase = self.fase_respiratoria(r)
            fase_pr, rep_pr, ord_pr = self.fase_protocolo_en(r)

            filas.append({
                'N_Latido': i + 1,
                'Tiempo_R_s': tr,
                'Tiempo_Q_s': tq,
                'Tiempo_S_s': ts,
                'Amplitud_R': v_r,
                'Amplitud_Q': v_q,
                'Amplitud_S': v_s,
                'PPI_Q_R_ms': ppi,
                'QRS_Duracion_ms': qrs_dur,
                'QRS_Amplitud_pico_pico': qrs_amp,
                'QRS_R_menos_Q': v_r - v_q,
                'QRS_R_menos_S': v_r - v_s,
                'dECG_dt_max_ascenso': d_asc,
                'Tiempo_dECG_dt_max_ascenso_s': t_d_asc,
                'dECG_dt_max_descenso': d_desc,
                'dECG_dt_max_descenso_abs': abs(d_desc) if not np.isnan(d_desc) else np.nan,
                'Tiempo_dECG_dt_max_descenso_s': t_d_desc,
                'Fase_Respiratoria': fase,
                'N_Ciclo_Respiratorio': self.ciclo_respiratorio_en(r),
                'Fase_Protocolo': fase_pr,
                'Repeticion_Protocolo': rep_pr,
                'Q_Manual': 'Sí' if i in self.q_manual else 'No',
                'S_Manual': 'Sí' if i in self.s_manual else 'No',
            })

        df = pd.DataFrame(filas)
        df['RR_previo_ms'] = df['Tiempo_R_s'].diff() * 1000.0
        df['RR_siguiente_ms'] = df['Tiempo_R_s'].diff().shift(-1) * 1000.0
        df['FC_lpm'] = 60000.0 / df['RR_previo_ms']
        df['FC_Hz'] = 1000.0 / df['RR_previo_ms']
        df['FC_siguiente_lpm'] = 60000.0 / df['RR_siguiente_ms']

        orden = ['N_Latido', 'Tiempo_R_s', 'Tiempo_Q_s', 'Tiempo_S_s',
                 'Amplitud_R', 'Amplitud_Q', 'Amplitud_S',
                 'PPI_Q_R_ms', 'QRS_Duracion_ms', 'QRS_Amplitud_pico_pico',
                 'QRS_R_menos_Q', 'QRS_R_menos_S',
                 'dECG_dt_max_ascenso', 'Tiempo_dECG_dt_max_ascenso_s',
                 'dECG_dt_max_descenso', 'dECG_dt_max_descenso_abs',
                 'Tiempo_dECG_dt_max_descenso_s',
                 'RR_previo_ms', 'RR_siguiente_ms', 'FC_lpm', 'FC_Hz', 'FC_siguiente_lpm',
                 'Fase_Respiratoria', 'N_Ciclo_Respiratorio',
                 'Fase_Protocolo', 'Repeticion_Protocolo', 'Q_Manual', 'S_Manual']
        df = df[[c for c in orden if c in df.columns]]
        df = self._añadir_numeracion(df, 'Tiempo_R_s', 'N_Latido_rel_Pico_Insp')
        self.df_ecg = df
        return df, f"{len(df)} latidos analizados"

    # =====================================================================
    # PULSO
    # =====================================================================
    def detectar_pulso_picos(self, dist_ms=400, prominencia=0.0):
        if self.pulso is None:
            return False, "No hay señal de pulso"
        kw = {'distance': max(1, int(dist_ms * self.fs / 1000))}
        if prominencia and prominencia > 0:
            kw['prominence'] = prominencia
        self.p1_picos, _ = find_peaks(self.pulso, **kw)
        self.p1_picos = self._filtrar_rango(self.p1_picos)
        self.p0_manual = set()
        return True, f"Picos de pulso (P1): {len(self.p1_picos)}"

    def detectar_pulso_onsets(self, ventana_ms=600, metodo='tangente'):
        """
        Detecta P0 (pie de la onda de pulso).

        La búsqueda parte del mínimo diastólico situado entre el pico anterior
        y el pico actual, y desde ahí localiza el pie con el método elegido:

          'tangente'  → intersección de la tangente de máxima pendiente con la
                        línea de base diastólica (método de tangentes cruzadas)
          'dpdt'      → último punto antes del máximo de dP/dt en el que la
                        derivada aún no ha despegado (umbral 5 % del máximo)
          'd2pdt2'    → máximo de la segunda derivada antes del pico de dP/dt
          'min_local' → mínimo diastólico puro
        """
        if self.pulso is None or len(self.p1_picos) == 0:
            return False, "Detecta primero los picos de pulso"
        w = max(3, int(ventana_ms * self.fs / 1000))
        vent = self.vent_deriv.get('pulso', 51)
        d1 = derivada(self.pulso, self.fs, True, vent)
        d2 = derivada(d1, self.fs, True, vent)
        onsets = []
        for k, pk in enumerate(self.p1_picos):
            pk = int(pk)
            # límite izquierdo: pico anterior o ventana máxima
            lim = int(self.p1_picos[k - 1]) + 1 if k > 0 else 0
            a = max(lim, pk - w)
            seg = self.pulso[a:pk]
            if len(seg) < 4:
                onsets.append(a)
                continue
            valle = a + int(np.argmin(seg))
            if metodo == 'min_local' or valle >= pk - 2:
                onsets.append(valle)
                continue

            sd = d1[valle:pk]
            if len(sd) < 3:
                onsets.append(valle)
                continue
            k_max = int(np.argmax(sd))               # máxima pendiente de subida
            idx_max = valle + k_max

            if metodo == 'd2pdt2':
                s2 = d2[valle:max(idx_max, valle + 2)]
                onsets.append(valle + int(np.argmax(s2)) if len(s2) > 1 else valle)
                continue

            if metodo == 'dpdt':
                umbral = 0.05 * sd[k_max]
                j = k_max
                while j > 0 and sd[j] > umbral:
                    j -= 1
                onsets.append(valle + j)
                continue

            # tangente: y = m (t - t_max) + y_max ; corte con y = y_valle
            m = float(d1[idx_max])
            if m <= 0:
                onsets.append(valle)
                continue
            y_max = float(self.pulso[idx_max])
            y_base = float(self.pulso[valle])
            t_corte = idx_max / self.fs + (y_base - y_max) / m
            idx_corte = int(round(t_corte * self.fs))
            onsets.append(int(np.clip(idx_corte, valle, pk - 1)))

        self.p0_onsets = np.array(onsets, dtype=int)
        self.p0_manual = set()
        self.detectar_pulso_fin()
        return True, f"Inicios de onda (P0): {len(self.p0_onsets)} · método {metodo}"

    def detectar_pulso_fin(self, ventana_max_ms=2000):
        """
        Detecta el FIN de cada onda de pulso: el mínimo diastólico posterior al
        pico, justo antes de que arranque la onda siguiente.
        """
        if self.pulso is None or len(self.p1_picos) == 0:
            return False, "Detecta primero los picos de pulso"
        n = len(self.pulso)
        w = max(3, int(ventana_max_ms * self.fs / 1000))
        fines = []
        for k, pk in enumerate(self.p1_picos):
            pk = int(pk)
            if k + 1 < len(self.p1_picos):
                tope = int(self.p1_picos[k + 1])
            else:
                tope = min(n, pk + w)
            tope = min(tope, pk + w, n)
            seg = self.pulso[pk + 1:tope]
            if len(seg) < 2:
                fines.append(min(n - 1, pk + 1))
                continue
            fines.append(pk + 1 + int(np.argmin(seg)))
        self.p_fin = np.array(fines, dtype=int)
        self.pfin_manual = set()
        return True, f"Fines de onda detectados: {len(self.p_fin)}"

    def fijar_pfin_manual(self, i_onda, t_seg):
        if len(self.p_fin) == 0:
            return False, "Sin fines de onda detectados"
        i_onda = int(np.clip(i_onda, 0, len(self.p_fin) - 1))
        idx = np.clip(_idx(t_seg, self.fs), 0, len(self.pulso) - 1)
        self.p_fin[i_onda] = int(idx)
        self.pfin_manual.add(i_onda)
        return True, f"Fin de la onda {i_onda+1} → {idx/self.fs:.4f} s"

    def fijar_p0_manual(self, i_onda, t_seg):
        if len(self.p0_onsets) == 0:
            return False, "Sin P0 detectados"
        idx = np.clip(_idx(t_seg, self.fs), 0, len(self.pulso) - 1)
        self.p0_onsets[i_onda] = int(idx)
        self.p0_manual.add(i_onda)
        return True, f"P0 de la onda {i_onda+1} → {idx/self.fs:.4f} s"

    def metricas_pulso(self, suavizar_deriv=True, ventana_deriv=None,
                       ventana_desc_ms=400, integrar_hasta='fin_onda'):
        if self.pulso is None or len(self.p1_picos) == 0:
            return None, "No hay picos de pulso"
        if len(self.p0_onsets) != len(self.p1_picos):
            self.detectar_pulso_onsets()
        if len(self.p_fin) != len(self.p1_picos):
            self.detectar_pulso_fin()
        if ventana_deriv is None:
            ventana_deriv = self.vent_deriv.get('pulso', 51)
        d = derivada(self.pulso, self.fs, suavizar_deriv, ventana_deriv)
        n = len(self.pulso)
        w_desc = max(2, int(ventana_desc_ms * self.fs / 1000))
        filas = []
        for i, (p0, p1) in enumerate(zip(self.p0_onsets, self.p1_picos)):
            p0, p1 = int(p0), int(p1)
            if p1 <= p0:
                p0 = max(0, p1 - 2)
            t0, t1 = p0 / self.fs, p1 / self.fs
            v0, v1 = float(self.pulso[p0]), float(self.pulso[p1])
            amp = v1 - v0

            # fin de la onda: mínimo diastólico posterior (editable a mano)
            if integrar_hasta == 'fin_onda' and i < len(self.p_fin):
                fin = int(self.p_fin[i])
            elif integrar_hasta == 'siguiente_p0' and i + 1 < len(self.p0_onsets):
                fin = int(self.p0_onsets[i + 1])
            else:
                fin = min(n - 1, p1 + w_desc)
            fin = int(np.clip(fin, p1 + 2, n - 1))

            seg = self.pulso[p0:fin]
            integral = float(trapezoid(seg - v0, dx=1.0 / self.fs)) if len(seg) > 2 else np.nan
            integral_sist = (float(trapezoid(self.pulso[p0:p1 + 1] - v0, dx=1.0 / self.fs))
                             if p1 > p0 + 1 else np.nan)

            seg_a = d[p0:p1 + 1]
            if len(seg_a) > 0:
                k = int(np.argmax(seg_a))
                d_asc, t_d_asc = float(seg_a[k]), (p0 + k) / self.fs
            else:
                d_asc, t_d_asc = np.nan, np.nan
            seg_b = d[p1:fin + 1]
            if len(seg_b) > 0:
                k = int(np.argmin(seg_b))
                d_desc, t_d_desc = float(seg_b[k]), (p1 + k) / self.fs
            else:
                d_desc, t_d_desc = np.nan, np.nan

            # Índices de descenso que no dependen de toda la diástole (y por tanto
            # del RR): P1 → 50 % de caída de la amplitud y P1 → máxima pendiente
            baja = np.where(self.pulso[p1:fin + 1] <= v1 - 0.5 * amp)[0]
            t_desc50 = (float(baja[0]) / self.fs * 1000.0
                        if (amp > 0 and len(baja)) else np.nan)

            fase = self.fase_respiratoria(p1)
            fase_pr, rep_pr, _ = self.fase_protocolo_en(p1)

            filas.append({
                'N_Onda': i + 1,
                'Tiempo_P0_s': t0,
                'Tiempo_P1_s': t1,
                'Tiempo_Fin_Onda_s': fin / self.fs,
                'Valor_Fin_Onda': float(self.pulso[fin]),
                'Duracion_Onda_ms': (fin - p0) / self.fs * 1000.0,
                'Tiempo_Pico_a_Fin_ms': (fin - p1) / self.fs * 1000.0,
                'Tiempo_descenso_50pct_ms': t_desc50,
                'Tiempo_P1_a_dPdt_min_ms': ((t_d_desc - t1) * 1000.0
                                            if not np.isnan(t_d_desc) else np.nan),
                'Fraccion_descenso': ((fin - p1) / (fin - p0)) if fin > p0 else np.nan,
                'Tiempo_al_Pico_ms': (t1 - t0) * 1000.0,
                'Amplitud_cruda': amp,
                'Valor_P0': v0,
                'Valor_P1': v1,
                'Integral_cruda': integral,
                'Integral_sistolica_cruda': integral_sist,
                'dP_dt_max_ascenso': d_asc,
                'Tiempo_dP_dt_max_ascenso_s': t_d_asc,
                'dP_dt_max_descenso': d_desc,
                'dP_dt_max_descenso_abs': abs(d_desc) if not np.isnan(d_desc) else np.nan,
                'Tiempo_dP_dt_max_descenso_s': t_d_desc,
                'Fase_Respiratoria': fase,
                'N_Ciclo_Respiratorio': self.ciclo_respiratorio_en(p1),
                'Fase_Protocolo': fase_pr,
                'Repeticion_Protocolo': rep_pr,
                'P0_Manual': 'Sí' if i in self.p0_manual else 'No',
                'Fin_Onda_Manual': 'Sí' if i in self.pfin_manual else 'No',
            })

        df = pd.DataFrame(filas)
        df['Intervalo_P1P1_ms'] = df['Tiempo_P1_s'].diff() * 1000.0
        df['Intervalo_P0P0_ms'] = df['Tiempo_P0_s'].diff() * 1000.0
        df['FC_Pulso_lpm'] = 60000.0 / df['Intervalo_P1P1_ms']
        df['FC_Pulso_Hz'] = 1000.0 / df['Intervalo_P1P1_ms']
        max_amp = df['Amplitud_cruda'].abs().max()
        max_int = df['Integral_cruda'].abs().max()
        max_int_s = df['Integral_sistolica_cruda'].abs().max()
        df['Amplitud_normalizada'] = df['Amplitud_cruda'] / max_amp if max_amp else np.nan
        df['Integral_normalizada'] = df['Integral_cruda'] / max_int if max_int else np.nan
        df['Integral_sistolica_normalizada'] = (df['Integral_sistolica_cruda'] / max_int_s
                                                if max_int_s else np.nan)
        df['Amplitud_max_referencia'] = max_amp
        df['Integral_max_referencia'] = max_int

        orden = ['N_Onda', 'Tiempo_P0_s', 'Tiempo_P1_s', 'Tiempo_Fin_Onda_s',
                 'Tiempo_al_Pico_ms', 'Duracion_Onda_ms', 'Tiempo_Pico_a_Fin_ms',
                 'Tiempo_descenso_50pct_ms', 'Tiempo_P1_a_dPdt_min_ms',
                 'Fraccion_descenso',
                 'Valor_Fin_Onda',
                 'Amplitud_cruda', 'Amplitud_normalizada', 'Amplitud_max_referencia',
                 'Valor_P0', 'Valor_P1',
                 'Integral_cruda', 'Integral_normalizada', 'Integral_max_referencia',
                 'Integral_sistolica_cruda', 'Integral_sistolica_normalizada',
                 'dP_dt_max_ascenso', 'Tiempo_dP_dt_max_ascenso_s',
                 'dP_dt_max_descenso', 'dP_dt_max_descenso_abs',
                 'Tiempo_dP_dt_max_descenso_s',
                 'Intervalo_P1P1_ms', 'Intervalo_P0P0_ms', 'FC_Pulso_lpm', 'FC_Pulso_Hz',
                 'Fase_Respiratoria', 'N_Ciclo_Respiratorio',
                 'Fase_Protocolo', 'Repeticion_Protocolo',
                 'P0_Manual', 'Fin_Onda_Manual']
        df = df[[c for c in orden if c in df.columns]]
        df = self._añadir_numeracion(df, 'Tiempo_P1_s', 'N_Onda_rel_Pico_Insp')
        self.df_pulso = df
        return df, f"{len(df)} ondas de pulso analizadas"

    # =====================================================================
    # INTERVALOS SISTÓLICOS
    # =====================================================================
    def metricas_sistolicos(self, ventana_max_ms=600):
        """RP0, RP1, P0P1, P1R (siguiente R)."""
        if len(self.r_peaks) == 0:
            return None, "No hay ondas R"
        if len(self.p1_picos) == 0:
            return None, "No hay picos de pulso"
        if len(self.p0_onsets) != len(self.p1_picos):
            self.detectar_pulso_onsets()

        t_r = _seg(self.r_peaks, self.fs)
        t_p0 = _seg(self.p0_onsets, self.fs)
        t_p1 = _seg(self.p1_picos, self.fs)
        vmax = ventana_max_ms / 1000.0
        filas = []
        for i, tr in enumerate(t_r):
            # primer P0 posterior a R dentro de la ventana
            cand = np.where((t_p0 > tr) & (t_p0 - tr <= vmax))[0]
            if len(cand) == 0:
                j = None
            else:
                j = int(cand[0])
            tp0 = t_p0[j] if j is not None else np.nan
            tp1 = t_p1[j] if j is not None else np.nan
            tr_sig = t_r[i + 1] if i + 1 < len(t_r) else np.nan

            fase = self.fase_respiratoria(int(self.r_peaks[i]))
            fase_pr, rep_pr, _ = self.fase_protocolo_en(int(self.r_peaks[i]))
            filas.append({
                'N_Latido': i + 1,
                'N_Onda_Pulso': (j + 1) if j is not None else np.nan,
                'Tiempo_R_s': tr,
                'Tiempo_P0_s': tp0,
                'Tiempo_P1_s': tp1,
                'Tiempo_R_siguiente_s': tr_sig,
                'RP0_ms': (tp0 - tr) * 1000.0,
                'RP1_ms': (tp1 - tr) * 1000.0,
                'P0P1_ms': (tp1 - tp0) * 1000.0,
                'P1R_ms': (tr_sig - tp1) * 1000.0,
                'RR_ms': (tr_sig - tr) * 1000.0,
                'Fase_Respiratoria': fase,
                'N_Ciclo_Respiratorio': self.ciclo_respiratorio_en(int(self.r_peaks[i])),
                'Fase_Protocolo': fase_pr,
                'Repeticion_Protocolo': rep_pr,
            })
        df = pd.DataFrame(filas)
        self.df_sist = df
        n_ok = int(df['RP0_ms'].notna().sum())
        return df, f"{n_ok}/{len(df)} latidos con onda de pulso emparejada"

    # =====================================================================
    # EDA — SCL acoplado a eventos y SCR
    # =====================================================================
    EVENTOS_EDA = ['Pico R (ECG)', 'Inicio de pulso (P0)', 'Pico de pulso (P1)',
                   'Inicio de inspiración', 'Pico inspiratorio', 'Fin de espiración']

    def _indices_evento(self, nombre):
        """Devuelve los índices de muestra del evento solicitado."""
        if nombre == 'Pico R (ECG)':
            return np.asarray(self.r_peaks, dtype=int)
        if nombre == 'Inicio de pulso (P0)':
            return np.asarray(self.p0_onsets, dtype=int)
        if nombre == 'Pico de pulso (P1)':
            return np.asarray(self.p1_picos, dtype=int)
        if nombre == 'Inicio de inspiración':
            v = np.sort(self.resp_valles)
            return v[:-1] if len(v) > 1 else v
        if nombre == 'Pico inspiratorio':
            return np.sort(self.resp_picos)
        if nombre == 'Fin de espiración':
            if self.resp_fines is not None and len(self.resp_fines):
                return np.sort(self.resp_fines)
            v = np.sort(self.resp_valles)
            return v[1:] if len(v) > 1 else v
        if nombre == 'Inicio de SCR':
            return np.array([s['ini'] for s in self.scr_vigentes()], dtype=int)
        return np.array([], dtype=int)

    def metricas_scl(self, promediar_ms=0.0):
        """SCL en cada evento fisiológico. promediar_ms>0 promedia una ventana centrada."""
        if self.eda is None:
            return None, "No hay señal de EDA"
        eda = self.eda
        max_eda = np.nanmax(np.abs(eda)) if len(eda) else np.nan
        w = max(0, int(promediar_ms * self.fs / 2000))
        filas = []
        for ev in self.EVENTOS_EDA:
            idxs = self._indices_evento(ev)
            for k, idx in enumerate(idxs):
                idx = int(idx)
                if idx < 0 or idx >= len(eda):
                    continue
                if w > 0:
                    a, b = max(0, idx - w), min(len(eda), idx + w + 1)
                    val = float(np.nanmean(eda[a:b]))
                else:
                    val = float(eda[idx])
                fase_pr, rep_pr, _ = self.fase_protocolo_en(idx)
                filas.append({
                    'Evento': ev,
                    'N_Evento': k + 1,
                    'Tiempo_s': idx / self.fs,
                    'SCL': val,
                    'SCL_normalizado_por_max': val / max_eda if max_eda else np.nan,
                    'Fase_Respiratoria': self.fase_respiratoria(idx),
                    'N_Ciclo_Respiratorio': self.ciclo_respiratorio_en(idx),
                    'Fase_Protocolo': fase_pr,
                    'Repeticion_Protocolo': rep_pr,
                })
        if not filas:
            return None, "No hay eventos detectados para acoplar el SCL"
        df = pd.DataFrame(filas).sort_values(['Evento', 'N_Evento']).reset_index(drop=True)
        self.df_scl = df
        return df, f"{len(df)} valores de SCL acoplados a {df['Evento'].nunique()} eventos"

    def scl_por_ciclo(self):
        """Tabla ancha: SCL en inicio de inspiración, pico inspiratorio y fin de espiración."""
        if self.eda is None:
            return None
        filas = []
        for i, cic in enumerate(self.ciclos()):
            i0, i1, ife, i2 = cic['i0'], cic['i1'], cic['ife'], cic['i2']
            s0, s1, s2 = (val_o_nan(self.eda, i0), val_o_nan(self.eda, i1),
                          val_o_nan(self.eda, ife))
            fase_pr, rep_pr, _ = self.fase_protocolo_en(i0)
            filas.append({
                'N_Ciclo': i + 1,
                'Tiempo_Inicio_Insp_s': i0 / self.fs,
                'SCL_Inicio_Insp': s0,
                'Tiempo_Pico_Insp_s': i1 / self.fs,
                'SCL_Pico_Insp': s1,
                'Tiempo_Fin_Esp_s': ife / self.fs,
                'Tiempo_Inicio_Insp_siguiente_s': i2 / self.fs,
                'SCL_Fin_Esp': s2,
                'Delta_SCL_Insp': s1 - s0,
                'Delta_SCL_Esp': s2 - s1,
                'Delta_SCL_Ciclo': s2 - s0,
                'Fase_Protocolo': fase_pr,
                'Repeticion_Protocolo': rep_pr,
            })
        return pd.DataFrame(filas) if filas else None

    # ------------------------------------------------------------- SCR
    def detectar_scr(self, umbral_uS=0.02, dist_ms=1000, suavizado_ms=200,
                     max_subida_s=6.0):
        if self.eda is None:
            return False, "No hay señal de EDA"
        w = int(suavizado_ms * self.fs / 1000)
        if w % 2 == 0:
            w += 1
        w = max(5, min(w, len(self.eda) - 1 if len(self.eda) % 2 == 0 else len(self.eda) - 2))
        try:
            suave = savgol_filter(self.eda, w, 3)
        except Exception:
            suave = self.eda
        picos, props = find_peaks(suave, prominence=umbral_uS,
                                  distance=max(1, int(dist_ms * self.fs / 1000)))
        max_w = int(max_subida_s * self.fs)
        self.scr_auto = []
        for k, pk in enumerate(picos):
            pk = int(pk)
            a = max(0, pk - max_w)
            seg = suave[a:pk]
            if len(seg) < 2:
                continue
            ini = a + int(np.argmin(seg))
            amp = float(self.eda[pk] - self.eda[ini])
            if amp < umbral_uS:
                continue
            if not (self.i_ini <= pk <= self.i_fin):
                continue
            self.scr_auto.append({'ini': ini, 'pico': pk})
        self.scr_eliminados = set()
        return True, f"SCR automáticos: {len(self.scr_auto)}"

    def agregar_scr_manual(self, t_ini, t_pico):
        if self.eda is None:
            return False, "No hay señal de EDA"
        i0 = np.clip(_idx(t_ini, self.fs), 0, len(self.eda) - 1)
        i1 = np.clip(_idx(t_pico, self.fs), 0, len(self.eda) - 1)
        if i1 <= i0:
            return False, "El pico debe ir después del inicio"
        self.scr_manual.append({'ini': int(i0), 'pico': int(i1)})
        return True, f"SCR manual añadido ({i0/self.fs:.2f}–{i1/self.fs:.2f} s)"

    def eliminar_scr(self, t_seg, tol_s=1.0):
        """Elimina el SCR (manual o automático) más cercano al tiempo indicado."""
        cand = []
        for k, s in enumerate(self.scr_manual):
            cand.append(('manual', k, abs(s['pico'] / self.fs - t_seg)))
        for k, s in enumerate(self.scr_auto):
            if k in self.scr_eliminados:
                continue
            cand.append(('auto', k, abs(s['pico'] / self.fs - t_seg)))
        if not cand:
            return False, "No hay SCR"
        tipo, k, dist = min(cand, key=lambda x: x[2])
        if dist > tol_s:
            return False, "No hay SCR cercano"
        if tipo == 'manual':
            self.scr_manual.pop(k)
        else:
            self.scr_eliminados.add(k)
        return True, f"SCR {tipo} eliminado"

    def restaurar_scr_auto(self):
        self.scr_eliminados = set()

    def scr_vigentes(self):
        out = []
        for k, s in enumerate(self.scr_auto):
            if k not in self.scr_eliminados:
                out.append({**s, 'tipo': 'Automático'})
        for s in self.scr_manual:
            out.append({**s, 'tipo': 'Manual'})
        out.sort(key=lambda s: s['pico'])
        return out

    def metricas_scr(self):
        if self.eda is None:
            return None, "No hay señal de EDA"
        scrs = self.scr_vigentes()
        if not scrs:
            return None, "No hay SCR marcados"
        max_eda = np.nanmax(np.abs(self.eda))
        amps = [float(self.eda[s['pico']] - self.eda[s['ini']]) for s in scrs]
        max_amp = max(np.abs(amps)) if amps else np.nan
        filas = []
        for k, s in enumerate(scrs):
            i0, i1 = int(s['ini']), int(s['pico'])
            amp = float(self.eda[i1] - self.eda[i0])
            fase_pr, rep_pr, _ = self.fase_protocolo_en(i0)
            filas.append({
                'N_SCR': k + 1,
                'Tipo': s['tipo'],
                'Tiempo_Inicio_s': i0 / self.fs,
                'Tiempo_Pico_s': i1 / self.fs,
                'Tiempo_Subida_s': (i1 - i0) / self.fs,
                'Valor_Inicio': float(self.eda[i0]),
                'Valor_Pico': float(self.eda[i1]),
                'Amplitud_SCR': amp,
                'Amplitud_normalizada_por_max_SCR': amp / max_amp if max_amp else np.nan,
                'Amplitud_normalizada_por_max_EDA': amp / max_eda if max_eda else np.nan,
                'Pendiente_media_uS_s': amp / max((i1 - i0) / self.fs, 1e-9),
                'Fase_Respiratoria_Inicio': self.fase_respiratoria(i0),
                'Fase_Respiratoria_Pico': self.fase_respiratoria(i1),
                'N_Ciclo_Respiratorio': self.ciclo_respiratorio_en(i0),
                'Fase_Protocolo': fase_pr,
                'Repeticion_Protocolo': rep_pr,
            })
        df = pd.DataFrame(filas)
        self.df_scr = df
        n_man = int((df['Tipo'] == 'Manual').sum())
        return df, f"{len(df)} SCR ({n_man} manuales)"

    # =====================================================================
    # RESULTANTE — promedio alineado por evento
    # =====================================================================
    EVENTOS_ALINEACION = ['Pico R (ECG)', 'Pico de pulso (P1)', 'Inicio de pulso (P0)',
                          'Pico inspiratorio', 'Inicio de inspiración',
                          'Fin de espiración', 'Inicio de SCR']

    ABREV_EVENTO = {'Pico R (ECG)': 'R', 'Pico de pulso (P1)': 'P1',
                    'Inicio de pulso (P0)': 'P0', 'Pico inspiratorio': 'PicoInsp',
                    'Inicio de inspiración': 'IniInsp', 'Fin de espiración': 'FinEsp',
                    'Inicio de SCR': 'SCR'}
    ABREV_FASE = {'Inspiración': 'Insp', 'Espiración': 'Esp',
                  'Retención inspiratoria': 'RetI', 'Retención espiratoria': 'RetE'}

    def calcular_resultante(self, senal, evento, pre_ms=200, post_ms=400,
                            restar_basal=True, normalizar=False,
                            filtro_fase=None, confianza=0.95):
        """
        senal: 'ecg' | 'pulso' | 'resp' | 'eda'
        evento: uno de EVENTOS_ALINEACION (posición 0 = evento sincronizador)
        filtro_fase: None | 'Inspiración' | 'Espiración' | 'Retención...'
        """
        y = getattr(self, senal, None)
        if y is None:
            return None, f"No hay señal {senal.upper()}"
        idxs = self._indices_evento(evento)
        if idxs is None or len(idxs) == 0:
            return None, f"No hay eventos «{evento}» detectados"
        pre = max(1, int(pre_ms * self.fs / 1000))
        post = max(1, int(post_ms * self.fs / 1000))
        epocas, usados = [], []
        for idx in idxs:
            idx = int(idx)
            if idx - pre < 0 or idx + post >= len(y):
                continue
            if filtro_fase and self.fase_respiratoria(idx) != filtro_fase:
                continue
            seg = y[idx - pre: idx + post + 1].astype(float).copy()
            if restar_basal:
                seg = seg - seg[0]
            epocas.append(seg)
            usados.append(idx)
        if len(epocas) == 0:
            return None, "Ninguna época válida con esos parámetros"
        M = np.vstack(epocas)
        if normalizar:
            picos = np.nanmax(np.abs(M), axis=1, keepdims=True)
            picos[picos == 0] = np.nan
            M = M / picos
        st = stats_resultante(M, confianza)
        t_ms = (np.arange(-pre, post + 1) / self.fs) * 1000.0
        res = {
            'senal': senal, 'evento': evento, 'tiempo_ms': t_ms, 'matriz': M,
            'indices': np.array(usados), 'filtro_fase': filtro_fase or 'Todas',
            'confianza': confianza, **st
        }
        corta = (f"Rst_{senal.capitalize()}_{self.ABREV_EVENTO.get(evento, 'Ev')}"
                 + (f"_{self.ABREV_FASE.get(filtro_fase, 'Fase')}" if filtro_fase else ""))
        res['clave_corta'] = corta
        clave = f"{senal}_{evento}" + (f"_{filtro_fase}" if filtro_fase else "")
        self.resultantes[clave] = res
        return res, f"Resultante de {senal.upper()} sobre {len(epocas)} épocas ({evento})"

    @staticmethod
    def resultante_a_df(res):
        return pd.DataFrame({
            'Tiempo_ms': res['tiempo_ms'],
            'Media': res['media'],
            'DE': res['sd'],
            'n': res['n'],
            'EE': res['ee'],
            'LI_IC95': res['li'],
            'LS_IC95': res['ls'],
        })

    # =====================================================================
    # ESTADO GUARDABLE (para trabajar con varios archivos)
    # =====================================================================
    def snapshot(self):
        """Congela todas las marcas y correcciones manuales del archivo actual."""
        return {
            'resp_valles': np.array(self.resp_valles, dtype=int).copy(),
            'resp_picos': np.array(self.resp_picos, dtype=int).copy(),
            'resp_fines': np.array(self.resp_fines, dtype=int).copy(),
            'fines_manual': set(self.fines_manual),
            'retenciones': [dict(r) for r in self.retenciones],
            'protocolo': self.protocolo,
            'fases_protocolo': [dict(f) for f in self.fases_protocolo],
            'r_peaks': np.array(self.r_peaks, dtype=int).copy(),
            'q_puntos': dict(self.q_puntos), 's_puntos': dict(self.s_puntos),
            'q_manual': set(self.q_manual), 's_manual': set(self.s_manual),
            'p1_picos': np.array(self.p1_picos, dtype=int).copy(),
            'p0_onsets': np.array(self.p0_onsets, dtype=int).copy(),
            'p_fin': np.array(self.p_fin, dtype=int).copy(),
            'p0_manual': set(self.p0_manual), 'pfin_manual': set(self.pfin_manual),
            'scr_auto': [dict(x) for x in self.scr_auto],
            'scr_manual': [dict(x) for x in self.scr_manual],
            'scr_eliminados': set(self.scr_eliminados),
            'i_ini': self.i_ini, 'i_fin': self.i_fin,
            'vent_deriv': dict(self.vent_deriv),
        }

    def restaurar_snapshot(self, d):
        if not d:
            return False
        for k, v in d.items():
            if k in ('fases_protocolo', 'retenciones', 'scr_auto', 'scr_manual'):
                setattr(self, k, [dict(x) for x in v])
            elif isinstance(v, np.ndarray):
                setattr(self, k, v.copy())
            elif isinstance(v, set):
                setattr(self, k, set(v))
            elif isinstance(v, dict):
                setattr(self, k, dict(v))
            else:
                setattr(self, k, v)
        self.params['Intervalo analizado'] = self.texto_rango
        return True

    def resultados(self):
        """Devuelve todas las tablas calculadas del archivo actual."""
        return {
            'Respiracion': self.df_resp,
            'ECG_Latidos': self.df_ecg,
            'Pulso_Ondas': self.df_pulso,
            'Intervalos_Sistolicos': self.df_sist,
            'EDA_SCL_Eventos': self.df_scl,
            'EDA_SCL_por_Ciclo': self.scl_por_ciclo(),
            'EDA_SCR': self.df_scr,
            'Recuperacion': self.df_recup,
            'Recuperacion_Ancha': self.tabla_recuperacion_ancha(),
            'Recuperacion_Basal': self.tabla_recuperacion_basal(),
            'Recuperacion_Latidos': self.df_recup_lat,
            'EDA_Latencias_SCL': self.df_lat_scl,
            'Mesetas_Pausas': self.df_retenciones(),
            'Marcas_Respiratorias': self.df_marcas(),
            'Resumen': self.tabla_resumen(),
        }

    # =====================================================================
    # NUMERACIÓN DE LATIDOS RESPECTO DEL PICO INSPIRATORIO
    # =====================================================================
    def numeracion_relativa(self, tiempos):
        """
        Asigna cada evento (latido u onda) al pico inspiratorio más cercano y lo
        numera dentro de ese grupo: 0 = el más próximo al pico, negativos antes,
        positivos después. En un archivo de respiración única todos los eventos
        caen en el mismo pico, de modo que la numeración recorre el registro
        completo (…, -3, -2, -1, 0, 1, 2, …).
        """
        picos = np.sort(self.resp_picos)
        t = np.asarray(tiempos, dtype=float)
        if len(picos) == 0 or len(t) == 0:
            vac = np.full(len(t), np.nan)
            return vac, vac, np.zeros(len(t), dtype=int), vac
        t_pico = picos / self.fs
        ref = np.array([int(np.argmin(np.abs(t_pico - x))) for x in t])
        n_rel = np.zeros(len(t), dtype=int)
        for k in np.unique(ref):
            sel = np.where(ref == k)[0]
            cero = int(np.argmin(np.abs(t[sel] - t_pico[k])))
            n_rel[sel] = np.arange(len(sel)) - cero
        return t_pico[ref], (ref + 1).astype(float), n_rel, t - t_pico[ref]

    def _añadir_numeracion(self, df, col_tiempo, nombre):
        if df is None or len(df) == 0 or len(self.resp_picos) == 0:
            return df
        ref, nciclo, nrel, trel = self.numeracion_relativa(df[col_tiempo].values)
        df['Pico_Insp_Referencia_s'] = ref
        df['N_Pico_Referencia'] = nciclo
        df[nombre] = nrel
        df['Tiempo_rel_Pico_Insp_s'] = trel
        df['Posicion_vs_Pico'] = np.where(nrel < 0, 'Antes del pico',
                                  np.where(nrel == 0, 'En el pico', 'Después del pico'))
        return df

    # =====================================================================
    # RECUPERACIÓN POST-RESPIRACIÓN
    # =====================================================================
    VARS_RECUPERACION = {
        'ECG': ('df_ecg', 'Tiempo_R_s', 'N_Latido_rel_Pico_Insp',
                ['FC_lpm', 'RR_previo_ms', 'PPI_Q_R_ms', 'QRS_Duracion_ms',
                 'QRS_Amplitud_pico_pico']),
        'Pulso': ('df_pulso', 'Tiempo_P1_s', 'N_Onda_rel_Pico_Insp',
                  ['Amplitud_cruda', 'Amplitud_normalizada', 'Integral_cruda',
                   'Tiempo_al_Pico_ms', 'FC_Pulso_lpm', 'dP_dt_max_ascenso',
                   'dP_dt_max_descenso_abs', 'Duracion_Onda_ms',
                   'Tiempo_Pico_a_Fin_ms', 'Tiempo_descenso_50pct_ms',
                   'Tiempo_P1_a_dPdt_min_ms', 'Fraccion_descenso']),
    }

    def calcular_recuperacion(self, umbral_pct=10.0, n_consecutivos=1,
                              basal_s=0.0, post_max_s=0.0, sostenido_eda_s=0.5,
                              min_basal_s=2.0):
        """
        Para cada respiración: cuánto se desvían las variables cardíacas y de
        pulso durante la maniobra y en qué momento vuelven a la línea de base
        una vez terminada la espiración.

          basal_s = 0     → la basal son todos los latidos entre el fin de la
                            espiración anterior y el inicio de esta inspiración
          post_max_s = 0  → la ventana post llega hasta la inspiración siguiente
                            (o hasta el final del intervalo de análisis)

        El tiempo de recuperación se mide desde el fin de espiración y exige que
        `n_consecutivos` latidos seguidos caigan dentro de ±umbral_pct % de la
        basal.
        """
        if self.df_resp is None or len(self.df_resp) == 0:
            return None, None, "Calcula primero las métricas de respiración"
        if self.df_ecg is None and self.df_pulso is None and self.eda is None:
            return None, None, "No hay señales cardíacas ni de EDA analizadas"

        R = self.df_resp
        filas, filas_lat, filas_scl = [], [], []
        t_limite = self.t_fin
        eda_suave = self._eda_suave() if self.eda is not None else None

        for k in range(len(R)):
            t_ini = float(R['Inicio_Insp_s'].iloc[k])
            t_pico = float(R['Pico_Insp_s'].iloc[k])
            t_fin = float(R['Fin_Esp_s'].iloc[k])
            rets = self._rets_de_fila(R, k)
            # ventana basal
            if basal_s > 0:
                t_bas0 = t_ini - basal_s
                fuente_basal = f"Ventana fija de {basal_s:g} s"
            elif k == 0:
                t_bas0 = max(self.t_ini, t_ini - 60.0)
                fuente_basal = "Desde el inicio del registro"
            else:
                t_bas0 = float(R['Fin_Esp_s'].iloc[k - 1])
                fuente_basal = "Entre respiraciones"
                # En respiración continua no queda hueco entre el fin de una
                # espiración y la inspiración siguiente: se usa el ciclo anterior
                if (t_ini - t_bas0) < min_basal_s:
                    t_bas0 = float(R['Inicio_Insp_s'].iloc[k - 1])
                    fuente_basal = "Ciclo respiratorio anterior completo"
            t_bas0 = max(t_bas0, self.t_ini)
            # ventana post
            if post_max_s > 0:
                t_post1 = min(t_fin + post_max_s, t_limite)
            else:
                t_post1 = (float(R['Inicio_Insp_s'].iloc[k + 1]) if k + 1 < len(R)
                           else t_limite)

            for bloque, (attr, tcol, ncol, cols) in self.VARS_RECUPERACION.items():
                df = getattr(self, attr, None)
                if df is None or len(df) == 0:
                    continue
                tt = df[tcol].values
                nrel = (df[ncol].values if ncol in df.columns
                        else np.full(len(df), np.nan))
                m_bas = (tt >= t_bas0) & (tt < t_ini)
                m_dur = (tt >= t_ini) & (tt <= t_fin)
                m_post = (tt > t_fin) & (tt <= t_post1)
                m_prog = (tt >= t_bas0) & (tt <= t_post1)

                for col in cols:
                    if col not in df.columns:
                        continue
                    v = pd.to_numeric(df[col], errors='coerce').values
                    basal = v[m_bas][~np.isnan(v[m_bas])]
                    if len(basal) > 0:
                        mu = float(np.mean(basal))
                        sd = float(np.std(basal, ddof=1)) if len(basal) > 1 else np.nan
                        banda = abs(mu) * umbral_pct / 100.0
                    else:
                        # Sin latidos basales la variable se informa igual: se
                        # publican los valores latido a latido y la referencia
                        # pasa a ser el valor de arranque de la maniobra.
                        mu, sd, banda = np.nan, np.nan, np.nan

                    # --- latido de arranque de la maniobra (referencia inicial) ---
                    idx_dur = np.where(m_dur & ~np.isnan(v))[0]
                    if len(idx_dur):
                        j_ref = int(idx_dur[0])
                        v_ref, n_ref, t_ref = float(v[j_ref]), nrel[j_ref], float(tt[j_ref])
                    else:
                        j_ref, v_ref, n_ref, t_ref = None, np.nan, np.nan, np.nan
                    banda_ref = abs(v_ref) * umbral_pct / 100.0 if not np.isnan(v_ref) else np.nan

                    # --- desviación máxima durante la maniobra ---
                    ref_ext = mu if not np.isnan(mu) else v_ref
                    if len(idx_dur) and not np.isnan(ref_ext):
                        j = int(idx_dur[int(np.argmax(np.abs(v[idx_dur] - ref_ext)))])
                        extremo, t_extremo, n_extremo = float(v[j]), float(tt[j]), nrel[j]
                        j_extremo = j
                    else:
                        extremo = t_extremo = np.nan
                        n_extremo = np.nan
                        j_extremo = None

                    # --- recuperación respecto de la MEDIA BASAL (tras la espiración) ---
                    idx_post = np.where(m_post & ~np.isnan(v))[0]
                    t_recup = n_recup = valor_recup = np.nan
                    n_rel_recup = np.nan
                    dentro_b = (np.abs(v[idx_post] - mu) <= banda
                                if (len(idx_post) and not np.isnan(banda))
                                else np.zeros(len(idx_post), dtype=bool))
                    for j in range(len(idx_post) - n_consecutivos + 1):
                        if bool(np.all(dentro_b[j:j + n_consecutivos])):
                            k_ = int(idx_post[j])
                            t_recup = float(tt[k_] - t_fin)
                            n_recup = j + 1
                            valor_recup = float(v[k_])
                            n_rel_recup = nrel[k_]
                            break

                    # --- vuelta al VALOR DE ARRANQUE (busca a partir del extremo) ---
                    t_vuelta = n_rel_vuelta = valor_vuelta = np.nan
                    lat_hasta = t_hasta = np.nan
                    if j_extremo is not None and not np.isnan(v_ref):
                        idx_busq = np.where((np.arange(len(v)) > j_extremo) & m_prog
                                            & ~np.isnan(v))[0]
                        dentro_r = np.abs(v[idx_busq] - v_ref) <= banda_ref
                        for j in range(len(idx_busq) - n_consecutivos + 1):
                            if bool(np.all(dentro_r[j:j + n_consecutivos])):
                                k_ = int(idx_busq[j])
                                valor_vuelta = float(v[k_])
                                n_rel_vuelta = nrel[k_]
                                t_vuelta = float(tt[k_])
                                t_hasta = float(tt[k_] - t_ref)
                                lat_hasta = (float(n_rel_vuelta - n_ref)
                                             if not (np.isnan(n_rel_vuelta) or np.isnan(n_ref))
                                             else np.nan)
                                break

                    # --- progresión latido a latido ---
                    for k_ in np.where(m_prog & ~np.isnan(v))[0]:
                        k_ = int(k_)
                        t_k = float(tt[k_])
                        momento = self._momento_latido(t_k, t_ini, t_pico, t_fin, rets)
                        i_k = int(np.clip(_idx(t_k, self.fs), 0,
                                          len(self.tiempo) - 1))
                        filas_lat.append({
                            'N_Respiracion': int(R['N_Respiracion'].iloc[k]),
                            'Bloque': bloque, 'Variable': col,
                            'N_Latido_rel_Pico_Insp': nrel[k_],
                            'Momento': momento,
                            'Fase_Respiratoria': self.fase_respiratoria(i_k),
                            'Valor_Respiracion': (float(self.resp[i_k])
                                                  if self.resp is not None else np.nan),
                            'Tiempo_s': t_k,
                            'Tiempo_rel_Pico_Insp_s': t_k - t_pico,
                            'Tiempo_post_fin_esp_s': t_k - t_fin,
                            'Valor': float(v[k_]),
                            'Basal_media': mu,
                            'Basal_n': len(basal),
                            'Valor_inicial': v_ref,
                            'Desviacion_vs_basal': float(v[k_]) - mu,
                            'Basal_media': mu,
                            'Porcentaje_de_basal': _pct(v[k_], mu),
                            'Desviacion_vs_valor_inicial': (float(v[k_]) - v_ref
                                                            if not np.isnan(v_ref) else np.nan),
                            'Porcentaje_del_valor_inicial': _pct(v[k_], v_ref),
                            'Dentro_banda_basal': _dentro(v[k_], mu, banda),
                            'Dentro_banda_valor_inicial': _dentro(v[k_], v_ref, banda_ref),
                            'Es_valor_inicial': 'Sí' if k_ == j_ref else 'No',
                            'Es_extremo': 'Sí' if k_ == j_extremo else 'No',
                        })

                    primero = float(v[idx_post[0]]) if len(idx_post) else np.nan
                    filas.append({
                        'N_Respiracion': int(R['N_Respiracion'].iloc[k]),
                        'Bloque': bloque, 'Variable': col,
                        'Inicio_Insp_s': t_ini, 'Pico_Insp_s': t_pico, 'Fin_Esp_s': t_fin,
                        'Basal_media': mu, 'Basal_DE': sd, 'Basal_n': len(basal),
                        'Basal_fuente': fuente_basal,
                        'Basal_ventana_s': t_ini - t_bas0,
                        'Banda_tolerancia': banda,
                        # --- valor de arranque de la maniobra ---
                        'Valor_inicial': v_ref,
                        'N_Latido_inicial': n_ref,
                        'Tiempo_inicial_s': t_ref,
                        'Banda_valor_inicial': banda_ref,
                        # --- desviación máxima ---
                        'Extremo_durante': extremo,
                        'N_Latido_extremo': n_extremo,
                        'Tiempo_extremo_s': t_extremo,
                        'Delta_durante': extremo - mu,
                        'Delta_durante_pct': _pct(extremo - mu, mu),
                        'Delta_extremo_vs_inicial_pct': _pct(extremo - v_ref, v_ref),
                        # --- vuelta al valor de arranque ---
                        'Valor_al_volver_al_inicial': valor_vuelta,
                        'N_Latido_vuelta_al_inicial': n_rel_vuelta,
                        'Latidos_hasta_valor_inicial': lat_hasta,
                        'Tiempo_hasta_valor_inicial_s': t_hasta,
                        'Tiempo_vuelta_al_inicial_s': t_vuelta,
                        'Recuperado_vs_valor_inicial': ('Sí' if not np.isnan(t_vuelta)
                                                        else 'No'),
                        # --- recuperación respecto de la media basal ---
                        'Primer_valor_post': primero,
                        'Delta_primer_post': primero - mu,
                        'N_latidos_post': int(len(idx_post)),
                        'T_recuperacion_s': t_recup,
                        'N_latidos_hasta_recuperacion': n_recup,
                        'N_Latido_recuperacion': n_rel_recup,
                        'Valor_al_recuperar': valor_recup,
                        'Recuperado': ('Sí' if not np.isnan(t_recup)
                                       else ('Sin basal' if np.isnan(mu)
                                             else ('No' if len(idx_post)
                                                   else 'Sin latidos post'))),
                        'Ventana_post_s': t_post1 - t_fin,
                        'Aviso': (
                            'Sin latidos en la ventana basal: se informa solo la '
                            'trayectoria y la referencia de arranque' if len(basal) == 0
                            else 'Basal con menos de 3 latidos' if len(basal) < 3
                            else ('Ventana post con menos de 3 latidos: la vuelta a la '
                                  'basal no es interpretable (respiración encadenada)'
                                  if len(idx_post) < 3 else '')),
                        'Fase_Protocolo': R['Fase_Protocolo'].iloc[k]
                                          if 'Fase_Protocolo' in R.columns else '',
                    })
            # ---------------- EDA (señal continua) ----------------
            if self.eda is not None:
                i_b0 = max(self.i_ini, _idx(t_bas0, self.fs))
                i_b1 = max(i_b0 + 1, _idx(t_ini, self.fs))
                i_d1 = _idx(t_fin, self.fs)
                i_p1 = min(self.i_fin, _idx(t_post1, self.fs))
                basal = self.eda[i_b0:i_b1]
                if len(basal) > 0:
                    mu = float(np.mean(basal))
                    sd = float(np.std(basal, ddof=1)) if len(basal) > 1 else np.nan
                    dur = self.eda[i_b1:max(i_d1, i_b1 + 1)]
                    if len(dur):
                        j = int(np.argmax(np.abs(dur - mu)))
                        extremo, t_extremo = float(dur[j]), (i_b1 + j) / self.fs
                    else:
                        extremo, t_extremo = np.nan, np.nan
                    banda = max(abs(extremo - mu) * umbral_pct / 100.0,
                                abs(mu) * umbral_pct / 1000.0)
                    post = self.eda[i_d1:max(i_p1, i_d1 + 1)]
                    n_sost = max(1, int(sostenido_eda_s * self.fs))
                    dentro = np.abs(post - mu) <= banda
                    t_recup = np.nan
                    for j in range(len(post) - n_sost + 1):
                        if bool(np.all(dentro[j:j + n_sost])):
                            t_recup = j / self.fs
                            break
                    filas.append({
                        'N_Respiracion': int(R['N_Respiracion'].iloc[k]),
                        'Bloque': 'EDA', 'Variable': 'SCL',
                        'Inicio_Insp_s': t_ini, 'Pico_Insp_s': t_pico, 'Fin_Esp_s': t_fin,
                        'Basal_media': mu, 'Basal_DE': sd, 'Basal_n': len(basal),
                        'Basal_fuente': fuente_basal,
                        'Basal_ventana_s': t_ini - t_bas0,
                        'Banda_tolerancia': banda,
                        'Valor_inicial': float(self.eda[i_b1]),
                        'N_Latido_inicial': np.nan,
                        'Tiempo_inicial_s': i_b1 / self.fs,
                        'Banda_valor_inicial': banda,
                        'Extremo_durante': extremo,
                        'N_Latido_extremo': np.nan,
                        'Tiempo_extremo_s': t_extremo,
                        'Delta_durante': extremo - mu,
                        'Delta_durante_pct': ((extremo - mu) / mu * 100) if mu else np.nan,
                        'Delta_extremo_vs_inicial_pct': np.nan,
                        'Valor_al_volver_al_inicial': np.nan,
                        'N_Latido_vuelta_al_inicial': np.nan,
                        'Latidos_hasta_valor_inicial': np.nan,
                        'Tiempo_hasta_valor_inicial_s': np.nan,
                        'Tiempo_vuelta_al_inicial_s': np.nan,
                        'Recuperado_vs_valor_inicial': 'No aplica',
                        'Primer_valor_post': float(post[0]) if len(post) else np.nan,
                        'Delta_primer_post': (float(post[0]) - mu) if len(post) else np.nan,
                        'N_latidos_post': int(len(post)),
                        'T_recuperacion_s': t_recup,
                        'N_latidos_hasta_recuperacion': np.nan,
                        'N_Latido_recuperacion': np.nan,
                        'Valor_al_recuperar': (float(post[int(t_recup * self.fs)])
                                               if not np.isnan(t_recup) else np.nan),
                        'Recuperado': 'Sí' if not np.isnan(t_recup) else 'No',
                        'Ventana_post_s': t_post1 - t_fin,
                        'Aviso': ('Ventana post inferior a 1 s' if (t_post1 - t_fin) < 1
                                  else ''),
                        'Fase_Protocolo': R['Fase_Protocolo'].iloc[k]
                                          if 'Fase_Protocolo' in R.columns else '',
                    })
                # SCL latido a latido (valor de la EDA en el instante de cada R)
                self._scl_por_latido_recuperacion(
                    filas_lat, int(R['N_Respiracion'].iloc[k]),
                    t_bas0, t_ini, t_pico, t_fin, t_post1,
                    banda if len(basal) > 0 else np.nan, rets)
                # latencias del SCL sobre la señal continua
                f_scl = self._latencia_scl_continua(
                    eda_suave, int(R['N_Respiracion'].iloc[k]),
                    t_ini, t_pico, t_fin, t_post1, rets)
                if f_scl is not None:
                    f_scl['Fase_Protocolo'] = (R['Fase_Protocolo'].iloc[k]
                                               if 'Fase_Protocolo' in R.columns else '')
                    filas_scl.append(f_scl)

        if not filas:
            return None, None, "No se pudo estimar la recuperación (falta basal o latidos post)"
        self.df_recup = pd.DataFrame(filas)
        self.df_recup_lat = pd.DataFrame(filas_lat) if filas_lat else None
        self.df_lat_scl = pd.DataFrame(filas_scl) if filas_scl else None
        n_ok = int((self.df_recup['Recuperado'] == 'Sí').sum())
        n_ini = int((self.df_recup['Recuperado_vs_valor_inicial'] == 'Sí').sum())
        n_resp = self.df_recup['N_Respiracion'].nunique()
        n_var = self.df_recup['Variable'].nunique()
        n_avisos = int((self.df_recup['Aviso'].astype(str) != '').sum())
        txt = (f"{n_resp} respiración(es) × {n_var} variables = {len(self.df_recup)} "
               f"análisis · {n_ok} vuelven a la media basal · {n_ini} vuelven al "
               f"valor de arranque")
        if n_avisos:
            txt += (f" · ⚠ {n_avisos} con ventana insuficiente (revisa la columna "
                    f"«Aviso»; sube la ventana post si la respiración es continua)")
        return self.df_recup, self.df_recup_lat, txt

    @staticmethod
    def _rets_de_fila(R, k):
        """Retenciones de la respiración k de df_resp → [(inicio_s, fin_s, tipo)]."""
        out = []
        for tipo, c in (('Retención inspiratoria', 'Ret_Insp'),
                        ('Retención espiratoria', 'Ret_Esp')):
            ci, cf = f'Inicio_{c}_s', f'Fin_{c}_s'
            if ci in R.columns and cf in R.columns:
                a, b = R[ci].iloc[k], R[cf].iloc[k]
                if not (pd.isna(a) or pd.isna(b)):
                    out.append((float(a), float(b), tipo))
        return out

    @staticmethod
    def _momento_latido(t_k, t_ini, t_pico, t_fin, rets=()):
        """
        Momento de un latido dentro de la respiración. Un latido que cae dentro
        de una retención de esa respiración toma el tipo de la retención.
        """
        if t_k < t_ini:
            return 'Basal (pre-inspiración)'
        for a, b, tipo in rets:
            if a <= t_k <= b:
                return tipo
        if t_k <= t_pico:
            return 'Inspiración'
        if t_k <= t_fin:
            return 'Espiración'
        return 'Post-espiración'

    def _eda_suave(self, suavizado_ms=200):
        """EDA suavizada (Savitzky-Golay, orden 3), como en la detección de SCR."""
        y = np.asarray(self.eda, dtype=float)
        w = int(suavizado_ms * self.fs / 1000)
        if w % 2 == 0:
            w += 1
        w = max(5, min(w, len(y) - 1 if len(y) % 2 == 0 else len(y) - 2))
        try:
            return savgol_filter(y, w, 3)
        except Exception:
            return y

    REFS_LATENCIA_SCL = ['Inicio_Insp', 'Pico_Insp', 'Fin_Esp',
                         'Inicio_Ret_Insp', 'Inicio_Ret_Esp']

    def _latencia_scl_continua(self, eda_suave, n_resp, t_ini, t_pico, t_fin,
                               t_post1, rets=()):
        """
        Latencias del SCL sobre la señal continua (resolución de una muestra).

        Ventana: del inicio de la inspiración al final de la ventana post de la
        recuperación. Valor de referencia = SCL al inicio de la respiración.

          Máximo        → SCL máximo de la ventana
          Mínimo previo → SCL mínimo entre el inicio y el máximo
          Cruce         → inicio del incremento: primera muestra por encima del
                          valor del inicio de la respiración en el tramo que lleva
                          al máximo (el último cruce ascendente antes del máximo)

        Latencia = evento − referencia (positiva = el evento ocurre después).
        """
        if eda_suave is None:
            return None
        n = len(eda_suave)
        i0 = int(np.clip(_idx(t_ini, self.fs), 0, n - 1))
        i1 = int(np.clip(_idx(t_post1, self.fs), 0, n - 1))
        if i1 - i0 < 3:
            return None
        seg = np.asarray(eda_suave[i0:i1 + 1], dtype=float)
        scl0 = float(seg[0])
        k_max = int(np.argmax(seg))
        k_min = int(np.argmin(seg[:k_max + 1]))
        avisos = []
        k_cruce = None
        if float(seg[k_max]) <= scl0:
            avisos.append('El SCL no supera el valor del inicio de la respiración')
        else:
            bajo = np.where(seg[:k_max + 1] <= scl0)[0]
            k_cruce = int(bajo[-1]) + 1
            if int(bajo[-1]) == 0:
                avisos.append('El SCL no bajó del valor inicial antes del máximo: el '
                              'cruce coincide con el inicio de la respiración '
                              '(posible deriva ascendente)')
        if k_max == len(seg) - 1:
            avisos.append('El máximo está en el borde de la ventana: la respuesta '
                          'puede seguir después (amplía la ventana post)')

        ret = {tipo: (a, b) for a, b, tipo in rets}
        ri = ret.get('Retención inspiratoria', (np.nan, np.nan))
        re_ = ret.get('Retención espiratoria', (np.nan, np.nan))
        refs = {'Inicio_Insp': t_ini, 'Pico_Insp': t_pico, 'Fin_Esp': t_fin,
                'Inicio_Ret_Insp': ri[0], 'Inicio_Ret_Esp': re_[0]}
        t_c = (i0 + k_cruce) / self.fs if k_cruce is not None else np.nan
        t_mn = (i0 + k_min) / self.fs
        t_mx = (i0 + k_max) / self.fs
        fila = {
            'N_Respiracion': n_resp,
            'Inicio_Insp_s': t_ini, 'Pico_Insp_s': t_pico, 'Fin_Esp_s': t_fin,
            'Inicio_Ret_Insp_s': ri[0], 'Fin_Ret_Insp_s': ri[1],
            'Duracion_Ret_Insp_s': ri[1] - ri[0],
            'Inicio_Ret_Esp_s': re_[0], 'Fin_Ret_Esp_s': re_[1],
            'Duracion_Ret_Esp_s': re_[1] - re_[0],
            'Fin_Ventana_s': i1 / self.fs,
            'SCL_inicio_resp': scl0,
            'Tiempo_cruce_s': t_c,
            'SCL_min_previo': float(seg[k_min]),
            'Tiempo_min_previo_s': t_mn,
            'SCL_max': float(seg[k_max]),
            'Tiempo_max_s': t_mx,
            'Delta_SCL_max': float(seg[k_max]) - scl0,
            'Delta_SCL_max_pct': _pct(float(seg[k_max]) - scl0, scl0),
        }
        for ev, t_ev in (('Cruce', t_c), ('Min_previo', t_mn), ('Max', t_mx)):
            for ref in self.REFS_LATENCIA_SCL:
                fila[f'Lat_{ev}_desde_{ref}_s'] = t_ev - refs[ref]
        fila['Aviso'] = ' · '.join(avisos)
        return fila

    def _scl_por_latido_recuperacion(self, filas_lat, n_resp, t_bas0, t_ini,
                                     t_pico, t_fin, t_post1, banda_eda=np.nan,
                                     rets=()):
        """
        SCL latido a latido para Recuperacion_Latidos (Bloque = 'EDA',
        Variable = 'SCL').

        El SCL se lee en el instante de cada onda R (o del pico de pulso si no
        hay ECG) y hereda la numeración de ese latido respecto del pico
        inspiratorio, así que en Recuperacion_Ancha queda en la misma fila que
        el RR del latido.

          Basal_media     → media del SCL en los latidos de la ventana basal
          Valor_inicial   → SCL en el primer latido de la maniobra
          Es_extremo      → latido con la mayor desviación respecto de la basal
                            durante la maniobra (inicio insp. → fin esp.)
          Dentro_banda_*  → misma banda de tolerancia que la recuperación de la
                            EDA continua (el ±% de las variables cardíacas no
                            tiene sentido en µS)
        """
        if self.eda is None:
            return
        if self.df_ecg is not None and len(self.df_ecg):
            df, tcol, ncol = self.df_ecg, 'Tiempo_R_s', 'N_Latido_rel_Pico_Insp'
        elif self.df_pulso is not None and len(self.df_pulso):
            df, tcol, ncol = self.df_pulso, 'Tiempo_P1_s', 'N_Onda_rel_Pico_Insp'
        else:
            return
        tt = pd.to_numeric(df[tcol], errors='coerce').values.astype(float)
        nrel = (df[ncol].values if ncol in df.columns
                else np.full(len(df), np.nan))
        m_prog = (tt >= t_bas0) & (tt <= t_post1)
        if not m_prog.any():
            return
        n = len(self.eda)
        idx = np.clip(np.nan_to_num(np.round(tt * self.fs), nan=0.0).astype(int),
                      0, n - 1)
        v = np.asarray(self.eda, dtype=float)[idx]
        v[np.isnan(tt)] = np.nan

        m_bas = (tt >= t_bas0) & (tt < t_ini)
        m_dur = (tt >= t_ini) & (tt <= t_fin)
        basal = v[m_bas][~np.isnan(v[m_bas])]
        mu = float(np.mean(basal)) if len(basal) else np.nan
        idx_dur = np.where(m_dur & ~np.isnan(v))[0]
        j_ref = int(idx_dur[0]) if len(idx_dur) else None
        v_ref = float(v[j_ref]) if j_ref is not None else np.nan
        ref_ext = mu if not np.isnan(mu) else v_ref
        j_ext = (int(idx_dur[int(np.argmax(np.abs(v[idx_dur] - ref_ext)))])
                 if (len(idx_dur) and not np.isnan(ref_ext)) else None)

        for k_ in np.where(m_prog & ~np.isnan(v))[0]:
            k_ = int(k_)
            t_k = float(tt[k_])
            momento = self._momento_latido(t_k, t_ini, t_pico, t_fin, rets)
            i_k = int(idx[k_])
            val = float(v[k_])
            filas_lat.append({
                'N_Respiracion': n_resp,
                'Bloque': 'EDA', 'Variable': 'SCL',
                'N_Latido_rel_Pico_Insp': nrel[k_],
                'Momento': momento,
                'Fase_Respiratoria': self.fase_respiratoria(i_k),
                'Valor_Respiracion': (float(self.resp[i_k])
                                      if self.resp is not None else np.nan),
                'Tiempo_s': t_k,
                'Tiempo_rel_Pico_Insp_s': t_k - t_pico,
                'Tiempo_post_fin_esp_s': t_k - t_fin,
                'Valor': val,
                'Basal_media': mu,
                'Basal_n': len(basal),
                'Valor_inicial': v_ref,
                'Desviacion_vs_basal': val - mu,
                'Porcentaje_de_basal': _pct(val, mu),
                'Desviacion_vs_valor_inicial': (val - v_ref
                                                if not np.isnan(v_ref) else np.nan),
                'Porcentaje_del_valor_inicial': _pct(val, v_ref),
                'Dentro_banda_basal': _dentro(val, mu, banda_eda),
                'Dentro_banda_valor_inicial': _dentro(val, v_ref, banda_eda),
                'Es_valor_inicial': 'Sí' if k_ == j_ref else 'No',
                'Es_extremo': 'Sí' if k_ == j_ext else 'No',
            })

    def tabla_recuperacion_ancha(self):
        """
        Tabla latido a latido con las VARIABLES EN COLUMNAS: una fila por latido
        (−n … 0 … +n) y una columna por variable, más el valor de la señal
        respiratoria en ese latido.
        """
        d = self.df_recup_lat
        if d is None or len(d) == 0:
            return None
        META = ['Momento', 'Fase_Respiratoria', 'Valor_Respiracion',
                'Tiempo_rel_Pico_Insp_s', 'Tiempo_post_fin_esp_s']
        idx = ['N_Respiracion', 'N_Latido_rel_Pico_Insp']
        partes, meta_total = [], None
        for bloque in d['Bloque'].unique():
            sub = d[d['Bloque'] == bloque]
            val = sub.pivot_table(index=idx, columns='Variable', values='Valor',
                                  aggfunc='first')
            pct = sub.pivot_table(index=idx, columns='Variable',
                                  values='Porcentaje_de_basal', aggfunc='first')
            pct.columns = [f"{c}_pct_basal" for c in pct.columns]
            meta = (sub.drop_duplicates(idx).set_index(idx)[META + ['Tiempo_s']]
                    .rename(columns={'Tiempo_s': f"Tiempo_{bloque}_s"}))
            partes.append(pd.concat([meta[[f"Tiempo_{bloque}_s"]], val, pct], axis=1))
            m = meta[META]
            meta_total = m if meta_total is None else meta_total.combine_first(m)

        ancha = partes[0]
        for otra in partes[1:]:
            ancha = ancha.join(otra, how='outer')
        ancha = meta_total.join(ancha, how='outer').reset_index()

        cabecera = idx + ['Momento', 'Fase_Respiratoria', 'Valor_Respiracion',
                          'Tiempo_rel_Pico_Insp_s', 'Tiempo_post_fin_esp_s']
        tiempos = [f"Tiempo_{b}_s" for b in d['Bloque'].unique()
                   if f"Tiempo_{b}_s" in ancha.columns]
        pcts = [c for c in ancha.columns if c.endswith('_pct_basal')]
        usadas = set(cabecera) | set(tiempos) | set(pcts)
        valores = [c for c in ancha.columns if c not in usadas]
        orden = cabecera + tiempos + valores + pcts
        vistas, final = set(), []
        for c in orden:                      # sin columnas repetidas
            if c not in vistas and c in ancha.columns:
                vistas.add(c); final.append(c)
        ancha = ancha.loc[:, final]
        return ancha.sort_values(idx).reset_index(drop=True)

    def tabla_recuperacion_basal(self):
        """Valores basales de cada variable, en columnas, por respiración."""
        d = self.df_recup
        if d is None or len(d) == 0:
            return None
        base = d.pivot_table(index='N_Respiracion', columns='Variable',
                             values='Basal_media', aggfunc='first')
        de = d.pivot_table(index='N_Respiracion', columns='Variable',
                           values='Basal_DE', aggfunc='first')
        de.columns = [f"{c}_DE" for c in de.columns]
        n = d.pivot_table(index='N_Respiracion', columns='Variable',
                          values='Basal_n', aggfunc='first')
        n.columns = [f"{c}_n" for c in n.columns]
        extra = (d.drop_duplicates('N_Respiracion')
                 .set_index('N_Respiracion')[['Basal_fuente', 'Basal_ventana_s',
                                              'Inicio_Insp_s', 'Pico_Insp_s',
                                              'Fin_Esp_s']])
        return pd.concat([extra, base, de, n], axis=1).reset_index()

    # =====================================================================
    # RESÚMENES Y EXPORTACIÓN
    # =====================================================================
    VARS_RESUMEN = {
        'Respiración': ('df_resp', ['Tiempo_Inspiratorio_s', 'Tiempo_Espiratorio_s',
                                    'Amplitud_Insp_cruda', 'Amplitud_Insp_normalizada',
                                    'dResp_dt_max_insp', 'dResp_dt_max_esp_abs',
                                    'Pausa_respiratoria_s', 'Pausa_total_s',
                                    'Periodo_Respiratorio_s', 'Frecuencia_Respiratoria_rpm']),
        'ECG': ('df_ecg', ['PPI_Q_R_ms', 'QRS_Duracion_ms', 'QRS_Amplitud_pico_pico',
                           'dECG_dt_max_ascenso', 'dECG_dt_max_descenso_abs',
                           'RR_previo_ms', 'FC_lpm', 'FC_Hz']),
        'Pulso': ('df_pulso', ['Amplitud_cruda', 'Amplitud_normalizada',
                               'Integral_cruda', 'Integral_normalizada',
                               'Tiempo_al_Pico_ms', 'Duracion_Onda_ms',
                               'Tiempo_Pico_a_Fin_ms', 'Tiempo_descenso_50pct_ms',
                               'Tiempo_P1_a_dPdt_min_ms', 'Fraccion_descenso',
                               'dP_dt_max_ascenso',
                               'dP_dt_max_descenso_abs', 'Intervalo_P1P1_ms', 'FC_Pulso_lpm']),
        'Intervalos sistólicos': ('df_sist', ['RP0_ms', 'RP1_ms', 'P0P1_ms', 'P1R_ms', 'RR_ms']),
        'EDA — SCR': ('df_scr', ['Amplitud_SCR', 'Tiempo_Subida_s', 'Pendiente_media_uS_s']),
    }

    def tabla_resumen(self, por_fase=True):
        filas = []
        for bloque, (attr, cols) in self.VARS_RESUMEN.items():
            df = getattr(self, attr, None)
            if df is None or len(df) == 0:
                continue
            col_fase = ('Fase_Respiratoria' if 'Fase_Respiratoria' in df.columns
                        else ('Fase_Respiratoria_Inicio' if 'Fase_Respiratoria_Inicio' in df.columns
                              else None))
            for c in cols:
                if c not in df.columns:
                    continue
                grupos = [('Todas', df[c])]
                if por_fase and col_fase:
                    for f, sub in df.groupby(col_fase):
                        grupos.append((str(f), sub[c]))
                for nombre_f, serie in grupos:
                    s = pd.to_numeric(serie, errors='coerce').dropna()
                    if len(s) == 0:
                        continue
                    n = len(s)
                    sd = float(s.std(ddof=1)) if n > 1 else np.nan
                    ee = sd / np.sqrt(n) if n > 1 else np.nan
                    t = sstats.t.ppf(0.975, max(n - 1, 1))
                    filas.append({
                        'Bloque': bloque, 'Variable': c, 'Fase': nombre_f,
                        'n': n, 'Media': float(s.mean()), 'DE': sd, 'EE': ee,
                        'LI_IC95': float(s.mean()) - t * ee if n > 1 else np.nan,
                        'LS_IC95': float(s.mean()) + t * ee if n > 1 else np.nan,
                        'Mediana': float(s.median()),
                        'Mínimo': float(s.min()), 'Máximo': float(s.max()),
                    })
        return pd.DataFrame(filas) if filas else None

    def df_protocolo(self):
        if not self.fases_protocolo:
            return None
        d = pd.DataFrame(self.fases_protocolo)
        d = d.rename(columns={'ini': 'Inicio_s', 'fin': 'Fin_s', 'tipo': 'Tipo_Fase',
                              'rep': 'Repeticion', 'orden': 'Orden_en_ciclo'})
        d['Duracion_s'] = d['Fin_s'] - d['Inicio_s']
        return d[['Repeticion', 'Orden_en_ciclo', 'Tipo_Fase', 'Inicio_s', 'Fin_s', 'Duracion_s']]

    def df_retenciones(self):
        if not self.retenciones:
            return None
        filas = [{'N': k + 1, 'Tipo_Meseta': r['tipo'],
                  'Inicio_s': r['ini'] / self.fs, 'Fin_s': r['fin'] / self.fs,
                  'Duracion_s': (r['fin'] - r['ini']) / self.fs,
                  'Origen': 'Manual' if r.get('manual') else 'Automática'}
                 for k, r in enumerate(self.retenciones)]
        return pd.DataFrame(filas)

    def df_marcas(self):
        filas = []
        for i in np.sort(self.resp_valles):
            filas.append({'Tipo': 'Valle (inicio de inspiración)', 'Indice': int(i),
                          'Tiempo_s': i / self.fs, 'Origen': 'Automática'})
        for i in np.sort(self.resp_picos):
            filas.append({'Tipo': 'Pico inspiratorio', 'Indice': int(i),
                          'Tiempo_s': i / self.fs, 'Origen': 'Automática'})
        for i in np.sort(self.resp_fines):
            filas.append({'Tipo': 'Fin de espiración', 'Indice': int(i),
                          'Tiempo_s': i / self.fs,
                          'Origen': 'Manual' if int(i) in self.fines_manual
                                    else 'Automática'})
        return pd.DataFrame(filas).sort_values('Tiempo_s') if filas else None

    def exportar_excel(self, filepath, progreso=None):
        """Escribe todas las hojas disponibles."""
        def _p(v, txt=''):
            if progreso:
                progreso(v, txt)
        try:
            hojas = []
            _p(5, "Resumen…")
            resumen = self.tabla_resumen()
            if resumen is not None:
                hojas.append(('Resumen', resumen))
            if self.df_resp is not None:
                hojas.append(('Respiracion', self.df_resp))
            dp = self.df_protocolo()
            if dp is not None:
                hojas.append(('Protocolo_Fases', dp))
            dr = self.df_retenciones()
            if dr is not None:
                hojas.append(('Mesetas_Pausas', dr))
            dm = self.df_marcas()
            if dm is not None:
                hojas.append(('Marcas_Respiratorias', dm))
            if self.df_ecg is not None:
                hojas.append(('ECG_Latidos', self.df_ecg))
            if self.df_pulso is not None:
                hojas.append(('Pulso_Ondas', self.df_pulso))
            if self.df_sist is not None:
                hojas.append(('Intervalos_Sistolicos', self.df_sist))
            if self.df_scl is not None:
                hojas.append(('EDA_SCL_Eventos', self.df_scl))
            dsc = self.scl_por_ciclo()
            if dsc is not None:
                hojas.append(('EDA_SCL_por_Ciclo', dsc))
            if self.df_scr is not None:
                hojas.append(('EDA_SCR', self.df_scr))
            if self.df_recup is not None:
                hojas.append(('Recuperacion', self.df_recup))
            anc = self.tabla_recuperacion_ancha()
            if anc is not None:
                hojas.append(('Recuperacion_Ancha', anc))
            bas = self.tabla_recuperacion_basal()
            if bas is not None:
                hojas.append(('Recuperacion_Basal', bas))
            if self.df_recup_lat is not None:
                hojas.append(('Recuperacion_Latidos', self.df_recup_lat))
            if self.df_lat_scl is not None:
                hojas.append(('EDA_Latencias_SCL', self.df_lat_scl))

            _p(25, "Resultantes…")
            usados = set()
            for clave, res in self.resultantes.items():
                base = res.get('clave_corta') or ('Rst_' + clave[:24])
                base = base[:28]
                nombre = base
                k = 2
                while nombre in usados:
                    nombre = f"{base[:26]}_{k}"
                    k += 1
                usados.add(nombre)
                hojas.append((nombre, self.resultante_a_df(res)))

            params = pd.DataFrame(
                [{'Parámetro': k, 'Valor': v} for k, v in self.params.items()] +
                [{'Parámetro': 'Programa', 'Valor': f"{APP_NOMBRE} v{APP_VERSION}"},
                 {'Parámetro': 'Fecha de exportación',
                  'Valor': pd.Timestamp.now().strftime('%Y-%m-%d %H:%M:%S')}])
            hojas.append(('Parametros', params))

            _p(40, "Escribiendo Excel…")
            with pd.ExcelWriter(filepath, engine='openpyxl') as xl:
                total = len(hojas)
                for i, (nombre, df) in enumerate(hojas):
                    df.to_excel(xl, sheet_name=nombre[:31], index=False)
                    _p(40 + int(55 * (i + 1) / max(total, 1)), f"Hoja {nombre}")

            _p(96, "Formato…")
            self._formatear_excel(filepath)
            _p(100, "Listo")
            return True, f"Exportado: {Path(filepath).name} ({len(hojas)} hojas)"
        except Exception as e:
            return False, f"{type(e).__name__}: {e}\n{traceback.format_exc(limit=2)}"

    @staticmethod
    def _formatear_excel(filepath):
        try:
            from openpyxl import load_workbook
            from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
            wb = load_workbook(filepath)
            enc_fill = PatternFill('solid', fgColor='FF1E66F5')
            enc_font = Font(color='FFFFFFFF', bold=True, size=10)
            borde = Border(bottom=Side(style='thin', color='FFCCD0DA'))
            for ws in wb.worksheets:
                ws.freeze_panes = 'A2'
                for c in ws[1]:
                    c.fill = enc_fill
                    c.font = enc_font
                    c.alignment = Alignment(horizontal='center', vertical='center',
                                            wrap_text=True)
                    c.border = borde
                for col in ws.columns:
                    letra = col[0].column_letter
                    largo = max((len(str(c.value)) for c in col[:200] if c.value is not None),
                                default=8)
                    ws.column_dimensions[letra].width = min(max(largo + 2, 10), 26)
                ws.row_dimensions[1].height = 30
                for fila in ws.iter_rows(min_row=2):
                    for c in fila:
                        if isinstance(c.value, float):
                            c.number_format = '0.0000'
            wb.save(filepath)
        except Exception:
            pass


# =============================================================================
# HILO DE EXPORTACIÓN
# =============================================================================
class ExportThread(QThread):
    progreso = pyqtSignal(int, str)
    terminado = pyqtSignal(bool, str)

    def __init__(self, proc, filepath):
        super().__init__()
        self.proc = proc
        self.filepath = filepath

    def run(self):
        ok, msg = self.proc.exportar_excel(
            self.filepath, progreso=lambda v, t: self.progreso.emit(v, t))
        self.terminado.emit(ok, msg)


# =============================================================================
# UTILIDAD DE TABLAS
# =============================================================================
def llenar_tabla(tabla, df, max_filas=3000):
    if df is None or len(df) == 0:
        tabla.setRowCount(0)
        tabla.setColumnCount(0)
        return
    d = df.head(max_filas)
    tabla.setRowCount(len(d))
    tabla.setColumnCount(len(d.columns))
    tabla.setHorizontalHeaderLabels([str(c) for c in d.columns])
    for i in range(len(d)):
        for j, col in enumerate(d.columns):
            v = d.iloc[i, j]
            if isinstance(v, (float, np.floating)):
                txt = '' if np.isnan(v) else f"{v:.4f}"
            else:
                txt = str(v)
            it = QTableWidgetItem(txt)
            it.setFlags(it.flags() & ~Qt.ItemIsEditable)
            if isinstance(v, str) and v in COLOR_FASE:
                it.setForeground(QColor(COLOR_FASE[v]))
            tabla.setItem(i, j, it)
    tabla.resizeColumnsToContents()


# =============================================================================
# VENTANA PRINCIPAL
# =============================================================================
class MainWindow(QMainWindow):

    def __init__(self):
        super().__init__()
        self.proc = IntegralProcessor()
        self.modo_resp = None
        self.modo_eda = None
        self.pendiente = None          # primer clic de operaciones de 2 pasos
        self.i_latido = 0
        self.i_onda = 0
        self.modo_qs = None
        self.modo_pulso = None
        self.export_thread = None
        self.lote = None
        self._cargando_lote = False
        self.setWindowTitle(f"{APP_NOMBRE}  v{APP_VERSION}")
        self.setMinimumSize(1400, 880)
        self._build_ui()
        self._estado("Listo. Carga un archivo de señales para comenzar.")

    # ================================================================= UI
    def _build_ui(self):
        central = QWidget()
        self.setCentralWidget(central)
        lay = QHBoxLayout(central)
        lay.setContentsMargins(8, 8, 8, 8)

        split = QSplitter(Qt.Horizontal)
        lay.addWidget(split)

        # --- panel izquierdo ---
        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        scroll.setMinimumWidth(370)
        scroll.setMaximumWidth(430)
        panel = QWidget()
        pl = QVBoxLayout(panel)
        pl.setSpacing(8)

        cab = QLabel(f"🫀  {APP_NOMBRE}")
        cab.setObjectName('titulo')
        pl.addWidget(cab)
        sub = QLabel("Análisis multimodal · respiración · ECG · pulso · EDA")
        sub.setObjectName('sub')
        sub.setWordWrap(True)
        pl.addWidget(sub)

        pl.addWidget(self._g_archivo())
        pl.addWidget(self._g_lote())
        pl.addWidget(self._g_filtros())
        pl.addWidget(self._g_resp())
        pl.addWidget(self._g_ecg())
        pl.addWidget(self._g_pulso())
        pl.addWidget(self._g_eda())
        pl.addWidget(self._g_recuperacion())
        pl.addWidget(self._g_calculo())
        pl.addWidget(self._g_export())
        pl.addStretch()
        scroll.setWidget(panel)
        split.addWidget(scroll)

        # --- pestañas ---
        self.tabs = QTabWidget()
        self.tabs.addTab(self._tab_senales(), "📈 Señales")
        self.tabs.addTab(self._tab_resp(), "🫁 Respiración")
        self.tabs.addTab(self._tab_ecg(), "❤️ ECG (Q/R/S)")
        self.tabs.addTab(self._tab_pulso(), "💧 Pulso (P0/P1)")
        self.tabs.addTab(self._tab_eda(), "⚡ EDA (SCL/SCR)")
        self.tabs.addTab(self._tab_sist(), "⏱ Sistólicos")
        self.tabs.addTab(self._tab_recuperacion(), "🔄 Recuperación")
        self.tabs.addTab(self._tab_resultante(), "📊 Resultante")
        self.tabs.addTab(self._tab_lote(), "📁 Lote")
        self.tabs.addTab(self._tab_tablas(), "📋 Tablas")
        self.tabs.currentChanged.connect(self._cambiar_pestana)
        split.addWidget(self.tabs)
        split.setSizes([390, 1100])

        self.status = QStatusBar()
        self.setStatusBar(self.status)

    # ---------------------------------------------------------- grupos
    def _g_archivo(self):
        gb = QGroupBox("1 · Archivo")
        v = QVBoxLayout(gb)
        b = QPushButton("📂  Cargar archivo (TXT / CSV / Excel)")
        b.setObjectName('primary')
        b.clicked.connect(self._cargar)
        v.addWidget(b)
        self.lb_archivo = QLabel("Sin datos cargados")
        self.lb_archivo.setObjectName('sub')
        self.lb_archivo.setWordWrap(True)
        v.addWidget(self.lb_archivo)
        b2 = QPushButton("✂  Intervalo de análisis…")
        b2.clicked.connect(self._configurar_rango)
        v.addWidget(b2)
        self.lb_rango = QLabel("—")
        self.lb_rango.setStyleSheet(f"color:{C['blue']}; font-weight:600;")
        self.lb_rango.setWordWrap(True)
        v.addWidget(self.lb_rango)
        return gb

    def _g_lote(self):
        gb = QGroupBox("1b · Lote de archivos")
        v = QVBoxLayout(gb)
        b = QPushButton("📁  Cargar varios archivos…")
        b.setToolTip("Aplica el mismo formato, frecuencia de muestreo y asignación de "
                     "columnas a todos los archivos. Pensado para registros de una "
                     "sola respiración.")
        b.clicked.connect(self._cargar_lote)
        v.addWidget(b)

        self.cb_lote = QComboBox()
        self.cb_lote.setToolTip("Archivo activo del lote")
        self.cb_lote.currentIndexChanged.connect(self._cambiar_archivo_lote)
        v.addWidget(self.cb_lote)

        nav = QHBoxLayout()
        for txt, d in [("◀ Anterior", -1), ("Siguiente ▶", 1)]:
            bn = QPushButton(txt)
            bn.clicked.connect(lambda _, dd=d: self._mover_lote(dd))
            nav.addWidget(bn)
        v.addLayout(nav)

        self.chk_revisado = QCheckBox("Archivo revisado")
        self.chk_revisado.stateChanged.connect(self._marcar_revisado)
        v.addWidget(self.chk_revisado)

        self.lb_lote = QLabel("Sin lote cargado")
        self.lb_lote.setObjectName('sub'); self.lb_lote.setWordWrap(True)
        v.addWidget(self.lb_lote)

        b2 = QPushButton("⚙  Procesar todo el lote")
        b2.setObjectName('success')
        b2.clicked.connect(self._procesar_lote)
        v.addWidget(b2)
        b3 = QPushButton("💾  Exportar lote a un solo Excel")
        b3.setObjectName('primary')
        b3.clicked.connect(self._exportar_lote)
        v.addWidget(b3)

        hs = QHBoxLayout()
        b4 = QPushButton("💾 Guardar sesión")
        b4.setToolTip("Guarda el lote con todas tus correcciones manuales en un "
                      "archivo .json para retomarlo después.")
        b4.clicked.connect(self._guardar_sesion_lote)
        b5 = QPushButton("📂 Abrir sesión")
        b5.clicked.connect(self._abrir_sesion_lote)
        hs.addWidget(b4); hs.addWidget(b5)
        v.addLayout(hs)
        self.lb_autoguardado = QLabel("—")
        self.lb_autoguardado.setObjectName('sub')
        self.lb_autoguardado.setWordWrap(True)
        v.addWidget(self.lb_autoguardado)
        self.pb_lote = QProgressBar(); self.pb_lote.setVisible(False)
        v.addWidget(self.pb_lote)
        return gb

    def _g_filtros(self):
        gb = QGroupBox("2 · Filtrado (opcional)")
        g = QGridLayout(gb)
        g.addWidget(QLabel("Señal:"), 0, 0)
        self.cb_filtro_senal = QComboBox()
        self.cb_filtro_senal.addItems(['ecg', 'pulso', 'resp', 'eda'])
        g.addWidget(self.cb_filtro_senal, 0, 1, 1, 3)
        g.addWidget(QLabel("Pasa altas (Hz):"), 1, 0)
        self.sp_hp = QDoubleSpinBox(); self.sp_hp.setRange(0, 500); self.sp_hp.setDecimals(3)
        g.addWidget(self.sp_hp, 1, 1)
        g.addWidget(QLabel("Pasa bajas (Hz):"), 1, 2)
        self.sp_lp = QDoubleSpinBox(); self.sp_lp.setRange(0, 5000); self.sp_lp.setDecimals(2)
        g.addWidget(self.sp_lp, 1, 3)
        b1 = QPushButton("Aplicar"); b1.clicked.connect(self._aplicar_filtro)
        b2 = QPushButton("Restaurar"); b2.clicked.connect(self._restaurar_filtro)
        g.addWidget(b1, 2, 0, 1, 2); g.addWidget(b2, 2, 2, 1, 2)
        return gb

    def _g_resp(self):
        gb = QGroupBox("3 · Respiración")
        g = QGridLayout(gb)
        g.addWidget(QLabel("Dist. mín. picos (ms):"), 0, 0)
        self.sp_r_dp = QSpinBox(); self.sp_r_dp.setRange(50, 120000); self.sp_r_dp.setValue(2000)
        g.addWidget(self.sp_r_dp, 0, 1)
        g.addWidget(QLabel("Dist. mín. valles (ms):"), 0, 2)
        self.sp_r_dv = QSpinBox(); self.sp_r_dv.setRange(50, 120000); self.sp_r_dv.setValue(2000)
        g.addWidget(self.sp_r_dv, 0, 3)
        g.addWidget(QLabel("Prominencia picos:"), 1, 0)
        self.sp_r_pp = QDoubleSpinBox(); self.sp_r_pp.setRange(0, 1e6); self.sp_r_pp.setDecimals(4)
        g.addWidget(self.sp_r_pp, 1, 1)
        g.addWidget(QLabel("Prominencia valles:"), 1, 2)
        self.sp_r_pv = QDoubleSpinBox(); self.sp_r_pv.setRange(0, 1e6); self.sp_r_pv.setDecimals(4)
        g.addWidget(self.sp_r_pv, 1, 3)
        g.addWidget(QLabel("Modo de segmentación:"), 13, 0, 1, 2)
        self.cb_modo_resp = QComboBox()
        self.cb_modo_resp.addItems(['Automático', 'Ciclos continuos', 'Respiración única'])
        self.cb_modo_resp.setToolTip(
            "Automático: usa valles y, si no los encuentra, deriva las marcas del pico.\n"
            "Ciclos continuos: respiración espontánea encadenada.\n"
            "Respiración única: una inspiración sobre línea de base plana; el inicio "
            "y el fin se obtienen retrocediendo y avanzando desde el pico.")
        g.addWidget(self.cb_modo_resp, 13, 2, 1, 2)

        self.chk_refinar = QCheckBox("Ajustar valles al inicio real de la inspiración")
        self.chk_refinar.setChecked(True)
        self.chk_refinar.setToolTip("Con pausas respiratorias el valle detectado cae "
                                    "dentro de la meseta; esto lo lleva al punto en que "
                                    "de verdad arranca la inspiración.")
        g.addWidget(self.chk_refinar, 12, 0, 1, 4)

        g.addWidget(QLabel("Ventana derivada (muestras):"), 2, 0, 1, 2)
        self.sp_r_vd = QSpinBox(); self.sp_r_vd.setRange(3, 5001); self.sp_r_vd.setSingleStep(2)
        self.sp_r_vd.setValue(11)
        g.addWidget(self.sp_r_vd, 2, 2, 1, 2)

        b = QPushButton("Detectar fases respiratorias")
        b.clicked.connect(self._detectar_resp)
        g.addWidget(b, 3, 0, 1, 4)

        g.addWidget(QLabel("Meseta mín. (s):"), 4, 0)
        self.sp_ret_dur = QDoubleSpinBox(); self.sp_ret_dur.setRange(0.1, 120); self.sp_ret_dur.setValue(1.0)
        g.addWidget(self.sp_ret_dur, 4, 1)
        g.addWidget(QLabel("Umbral meseta (%):"), 4, 2)
        self.sp_ret_umb = QDoubleSpinBox(); self.sp_ret_umb.setRange(0.5, 90); self.sp_ret_umb.setValue(10.0)
        self.sp_ret_umb.setToolTip("Porcentaje de la amplitud respiratoria que la señal "
                                   "puede variar durante la meseta. Súbelo si la señal "
                                   "tiene ruido o deriva.")
        g.addWidget(self.sp_ret_umb, 4, 3)
        g.addWidget(QLabel("Mesetas de nivel bajo →"), 5, 0, 1, 2)
        self.cb_bajas = QComboBox()
        self.cb_bajas.addItems(['Pausa respiratoria', 'Retención espiratoria'])
        self.cb_bajas.setToolTip("Cómo etiquetar las mesetas al final de la espiración: "
                                 "pausa espontánea (respiración en reposo) o retención "
                                 "voluntaria (ejercicio controlado).")
        g.addWidget(self.cb_bajas, 5, 2, 1, 2)
        b2 = QPushButton("Detectar mesetas (retenciones y pausas)")
        b2.clicked.connect(self._detectar_retenciones)
        g.addWidget(b2, 6, 0, 1, 4)

        g.addWidget(QLabel("Tolerancia fin espiración (%):"), 10, 0, 1, 2)
        self.sp_fin_tol = QDoubleSpinBox(); self.sp_fin_tol.setRange(0.1, 50)
        self.sp_fin_tol.setValue(5.0); self.sp_fin_tol.setDecimals(1)
        self.sp_fin_tol.setToolTip(
            "Banda, en % de la amplitud del ciclo, dentro de la cual se considera "
            "que la señal ya dejó de bajar.\n"
            "Valores bajos (1–3 %) sitúan el fin más tarde, pegado al valle: úsalos "
            "con señales limpias.\n"
            "Valores altos (5–10 %) lo sitúan antes y toleran mejor el ruido.\n"
            "Se aplica igual al ajuste de los valles.")
        g.addWidget(self.sp_fin_tol, 10, 2, 1, 2)
        b6 = QPushButton("Detectar fin de espiración")
        b6.clicked.connect(self._detectar_fin_esp)
        g.addWidget(b6, 11, 0, 1, 4)

        b3 = QPushButton("⚙  Configurar protocolo respiratorio…")
        b3.clicked.connect(self._configurar_protocolo)
        g.addWidget(b3, 7, 0, 1, 4)
        b4 = QPushButton("Generar marcas desde protocolo")
        b4.clicked.connect(self._marcas_desde_protocolo)
        g.addWidget(b4, 8, 0, 1, 2)
        b5 = QPushButton("Quitar protocolo")
        b5.clicked.connect(self._quitar_protocolo)
        g.addWidget(b5, 8, 2, 1, 2)
        self.lb_proto = QLabel("Sin protocolo")
        self.lb_proto.setObjectName('sub'); self.lb_proto.setWordWrap(True)
        g.addWidget(self.lb_proto, 9, 0, 1, 4)
        return gb

    def _g_ecg(self):
        gb = QGroupBox("4 · ECG")
        g = QGridLayout(gb)
        g.addWidget(QLabel("Dist. mín. R (ms):"), 0, 0)
        self.sp_e_dist = QSpinBox(); self.sp_e_dist.setRange(50, 5000); self.sp_e_dist.setValue(400)
        g.addWidget(self.sp_e_dist, 0, 1)
        g.addWidget(QLabel("Prominencia R:"), 0, 2)
        self.sp_e_prom = QDoubleSpinBox(); self.sp_e_prom.setRange(0, 1e6)
        self.sp_e_prom.setDecimals(4); self.sp_e_prom.setValue(0.3)
        g.addWidget(self.sp_e_prom, 0, 3)
        self.chk_e_inv = QCheckBox("Invertir señal (R negativas)")
        g.addWidget(self.chk_e_inv, 1, 0, 1, 4)
        g.addWidget(QLabel("Ventana Q (ms):"), 2, 0)
        self.sp_e_q = QSpinBox(); self.sp_e_q.setRange(5, 500); self.sp_e_q.setValue(80)
        g.addWidget(self.sp_e_q, 2, 1)
        g.addWidget(QLabel("Ventana S (ms):"), 2, 2)
        self.sp_e_s = QSpinBox(); self.sp_e_s.setRange(5, 500); self.sp_e_s.setValue(80)
        g.addWidget(self.sp_e_s, 2, 3)
        g.addWidget(QLabel("Ventana derivada (muestras):"), 3, 0, 1, 2)
        self.sp_e_vd = QSpinBox(); self.sp_e_vd.setRange(3, 5001); self.sp_e_vd.setSingleStep(2)
        self.sp_e_vd.setValue(9)
        g.addWidget(self.sp_e_vd, 3, 2, 1, 2)
        b1 = QPushButton("Detectar R"); b1.clicked.connect(self._detectar_r)
        b2 = QPushButton("Detectar Q y S"); b2.clicked.connect(self._detectar_qs)
        g.addWidget(b1, 4, 0, 1, 2); g.addWidget(b2, 4, 2, 1, 2)
        return gb

    def _g_pulso(self):
        gb = QGroupBox("5 · Onda de pulso")
        g = QGridLayout(gb)
        g.addWidget(QLabel("Dist. mín. picos (ms):"), 0, 0)
        self.sp_p_dist = QSpinBox(); self.sp_p_dist.setRange(50, 5000); self.sp_p_dist.setValue(400)
        g.addWidget(self.sp_p_dist, 0, 1)
        g.addWidget(QLabel("Prominencia:"), 0, 2)
        self.sp_p_prom = QDoubleSpinBox(); self.sp_p_prom.setRange(0, 1e6)
        self.sp_p_prom.setDecimals(4); self.sp_p_prom.setValue(0.05)
        g.addWidget(self.sp_p_prom, 0, 3)
        g.addWidget(QLabel("Método P0:"), 1, 0)
        self.cb_p_met = QComboBox()
        self.cb_p_met.addItems(['tangente', 'dpdt', 'd2pdt2', 'min_local'])
        self.cb_p_met.setToolTip("tangente: tangentes cruzadas (recomendado) · "
                                 "dpdt: despegue de la derivada · "
                                 "d2pdt2: máximo de la 2ª derivada · "
                                 "min_local: mínimo diastólico")
        g.addWidget(self.cb_p_met, 1, 1)
        g.addWidget(QLabel("Ventana P0 (ms):"), 1, 2)
        self.sp_p_vent = QSpinBox(); self.sp_p_vent.setRange(20, 5000); self.sp_p_vent.setValue(600)
        g.addWidget(self.sp_p_vent, 1, 3)
        g.addWidget(QLabel("Ventana derivada (muestras):"), 2, 0, 1, 2)
        self.sp_p_vd = QSpinBox(); self.sp_p_vd.setRange(3, 5001); self.sp_p_vd.setSingleStep(2)
        self.sp_p_vd.setValue(51)
        self.sp_p_vd.setToolTip("Nº de muestras del suavizado Savitzky-Golay usado para "
                                "calcular dP/dt. Valores altos dan una derivada más limpia.")
        g.addWidget(self.sp_p_vd, 2, 2, 1, 2)
        b1 = QPushButton("Detectar picos P1"); b1.clicked.connect(self._detectar_pulso)
        b2 = QPushButton("Detectar inicios P0"); b2.clicked.connect(self._detectar_p0)
        g.addWidget(b1, 3, 0, 1, 2); g.addWidget(b2, 3, 2, 1, 2)
        b3 = QPushButton("Detectar fin de onda"); b3.clicked.connect(self._detectar_pfin)
        g.addWidget(b3, 4, 0, 1, 2)
        g.addWidget(QLabel("Ventana R→P0 (ms):"), 4, 2)
        self.sp_sist_vent = QSpinBox(); self.sp_sist_vent.setRange(50, 3000); self.sp_sist_vent.setValue(600)
        g.addWidget(self.sp_sist_vent, 4, 3)
        return gb

    def _g_eda(self):
        gb = QGroupBox("6 · Conductancia (EDA)")
        g = QGridLayout(gb)
        g.addWidget(QLabel("Umbral SCR (µS):"), 0, 0)
        self.sp_scr_um = QDoubleSpinBox(); self.sp_scr_um.setRange(0.0001, 100)
        self.sp_scr_um.setDecimals(4); self.sp_scr_um.setValue(0.02)
        g.addWidget(self.sp_scr_um, 0, 1)
        g.addWidget(QLabel("Dist. mín. (ms):"), 0, 2)
        self.sp_scr_dist = QSpinBox(); self.sp_scr_dist.setRange(100, 60000); self.sp_scr_dist.setValue(1000)
        g.addWidget(self.sp_scr_dist, 0, 3)
        g.addWidget(QLabel("Suavizado (ms):"), 1, 0)
        self.sp_scr_suav = QSpinBox(); self.sp_scr_suav.setRange(10, 5000); self.sp_scr_suav.setValue(200)
        g.addWidget(self.sp_scr_suav, 1, 1)
        g.addWidget(QLabel("Ventana SCL (ms):"), 1, 2)
        self.sp_scl_vent = QSpinBox(); self.sp_scl_vent.setRange(0, 10000); self.sp_scl_vent.setValue(0)
        self.sp_scl_vent.setToolTip("0 = valor instantáneo; >0 promedia una ventana centrada")
        g.addWidget(self.sp_scl_vent, 1, 3)
        b = QPushButton("Detectar SCR automáticos"); b.clicked.connect(self._detectar_scr)
        g.addWidget(b, 2, 0, 1, 4)
        return gb

    def _g_recuperacion(self):
        gb = QGroupBox("7b · Recuperación post-respiración")
        g = QGridLayout(gb)
        g.addWidget(QLabel("Banda de recuperación (%):"), 0, 0)
        self.sp_rec_umb = QDoubleSpinBox(); self.sp_rec_umb.setRange(0.5, 100)
        self.sp_rec_umb.setValue(10.0); self.sp_rec_umb.setDecimals(1)
        self.sp_rec_umb.setToolTip("Se considera recuperada la variable cuando vuelve a "
                                   "±este porcentaje de su valor basal.")
        g.addWidget(self.sp_rec_umb, 0, 1)
        g.addWidget(QLabel("Latidos consecutivos:"), 0, 2)
        self.sp_rec_cons = QSpinBox(); self.sp_rec_cons.setRange(1, 20)
        self.sp_rec_cons.setValue(1)
        self.sp_rec_cons.setToolTip("Cuántos latidos seguidos deben caer dentro de la "
                                    "banda para dar por recuperada la variable.")
        g.addWidget(self.sp_rec_cons, 0, 3)
        g.addWidget(QLabel("Ventana basal (s):"), 1, 0)
        self.sp_rec_bas = QDoubleSpinBox(); self.sp_rec_bas.setRange(0, 600)
        self.sp_rec_bas.setValue(0.0); self.sp_rec_bas.setDecimals(1)
        self.sp_rec_bas.setToolTip("0 = desde el fin de la espiración anterior hasta el "
                                   "inicio de esta inspiración.")
        g.addWidget(self.sp_rec_bas, 1, 1)
        g.addWidget(QLabel("Ventana post (s):"), 1, 2)
        self.sp_rec_post = QDoubleSpinBox(); self.sp_rec_post.setRange(0, 3600)
        self.sp_rec_post.setValue(0.0); self.sp_rec_post.setDecimals(1)
        self.sp_rec_post.setToolTip("0 = hasta la inspiración siguiente o el final del "
                                    "intervalo de análisis.")
        g.addWidget(self.sp_rec_post, 1, 3)
        b = QPushButton("Calcular recuperación")
        b.clicked.connect(self._calcular_recuperacion)
        g.addWidget(b, 2, 0, 1, 4)
        return gb

    def _g_calculo(self):
        gb = QGroupBox("7 · Cálculo de métricas")
        v = QVBoxLayout(gb)
        b = QPushButton("⚡  CALCULAR TODAS LAS MÉTRICAS")
        b.setObjectName('success')
        b.setMinimumHeight(38)
        b.clicked.connect(self._calcular_todo)
        v.addWidget(b)
        self.lb_calc = QLabel("—")
        self.lb_calc.setObjectName('sub'); self.lb_calc.setWordWrap(True)
        v.addWidget(self.lb_calc)
        return gb

    def _g_export(self):
        gb = QGroupBox("8 · Exportación")
        v = QVBoxLayout(gb)
        b = QPushButton("💾  Exportar todo a Excel")
        b.setObjectName('primary')
        b.clicked.connect(self._exportar)
        v.addWidget(b)
        self.pb = QProgressBar(); self.pb.setVisible(False)
        v.addWidget(self.pb)
        return gb

    # =================================================================
    # PESTAÑA: SEÑALES
    # =================================================================
    def _tab_senales(self):
        w = QWidget(); v = QVBoxLayout(w)
        barra = QHBoxLayout()
        barra.addWidget(QLabel("Inicio (s):"))
        self.sp_v_ini = QDoubleSpinBox(); self.sp_v_ini.setRange(0, 1e7); self.sp_v_ini.setDecimals(2)
        barra.addWidget(self.sp_v_ini)
        barra.addWidget(QLabel("Ventana (s):"))
        self.sp_v_dur = QDoubleSpinBox(); self.sp_v_dur.setRange(0.5, 1e7)
        self.sp_v_dur.setValue(60.0); self.sp_v_dur.setDecimals(2)
        barra.addWidget(self.sp_v_dur)
        for txt, f in [("◀◀", -1.0), ("◀", -0.25), ("▶", 0.25), ("▶▶", 1.0)]:
            b = QPushButton(txt); b.setMaximumWidth(48)
            b.clicked.connect(lambda _, ff=f: self._desplazar(ff))
            barra.addWidget(b)
        b_all = QPushButton("Todo"); b_all.clicked.connect(self._ver_todo)
        barra.addWidget(b_all)
        b_seg = QPushButton("Segmento"); b_seg.clicked.connect(self._ver_segmento)
        b_seg.setToolTip("Ir al inicio del intervalo de análisis")
        barra.addWidget(b_seg)
        self.chk_sombrear = QCheckBox("Sombrear fases"); self.chk_sombrear.setChecked(True)
        self.chk_sombrear.stateChanged.connect(lambda: self._graficar_senales())
        barra.addWidget(self.chk_sombrear)
        self.chk_marcas = QCheckBox("Mostrar marcas"); self.chk_marcas.setChecked(True)
        self.chk_marcas.stateChanged.connect(lambda: self._graficar_senales())
        barra.addWidget(self.chk_marcas)
        b_r = QPushButton("🔄 Redibujar"); b_r.clicked.connect(self._graficar_senales)
        barra.addWidget(b_r)
        barra.addStretch()
        v.addLayout(barra)
        self.sp_v_ini.valueChanged.connect(self._graficar_senales)
        self.sp_v_dur.valueChanged.connect(self._graficar_senales)

        self.canvas_sen = MplCanvas(4, 1, figsize=(12, 9), sharex=True)
        v.addWidget(crear_toolbar(self.canvas_sen, w))
        v.addWidget(self.canvas_sen)
        return w

    def _rango_vista(self):
        t0 = float(self.sp_v_ini.value())
        t1 = t0 + float(self.sp_v_dur.value())
        return t0, min(t1, self.proc.duracion if self.proc.duracion else t1)

    def _desplazar(self, frac):
        d = self.sp_v_dur.value()
        self.sp_v_ini.setValue(max(0.0, self.sp_v_ini.value() + frac * d))

    def _ver_todo(self):
        self.sp_v_ini.setValue(0.0)
        self.sp_v_dur.setValue(max(self.proc.duracion, 1.0))

    def _ver_segmento(self):
        p = self.proc
        if p.tiempo is None:
            return
        self.sp_v_ini.setValue(p.t_ini)
        self.sp_v_dur.setValue(max(min(60.0, p.t_fin - p.t_ini), 1.0))

    def _mascara(self, t0, t1):
        t = self.proc.tiempo
        return (t >= t0) & (t <= t1)

    def _autoescala_y(self, ax, senal, mascara):
        """
        Ajusta el eje vertical a los datos realmente visibles y, si hay un
        intervalo de análisis definido, solo a los que caen dentro: así un tramo
        con artefactos fuera del intervalo no aplasta la escala.
        """
        try:
            p = self.proc
            m = np.asarray(mascara).copy()
            if not p.rango_completo:
                dentro = np.zeros(len(m), dtype=bool)
                dentro[p.i_ini:p.i_fin + 1] = True
                if (m & dentro).sum() > 10:
                    m = m & dentro
            y = np.asarray(senal)[m]
            y = y[~np.isnan(y)]
            if len(y) < 2:
                return
            lo, hi = float(np.min(y)), float(np.max(y))
            # un pico aislado no debe aplastar la escala: se acota el rango a la
            # dispersión típica de la señal ampliada un tanto
            lo_p, hi_p = np.percentile(y, [0.1, 99.9])
            span = float(hi_p - lo_p)
            if span > 0:
                lo = max(lo, float(lo_p) - span)
                hi = min(hi, float(hi_p) + span)
            if hi <= lo:
                lo, hi = float(np.min(y)), float(np.max(y))
            margen = (hi - lo) * 0.08 if hi > lo else (abs(hi) * 0.05 or 1.0)
            ax.set_ylim(lo - margen, hi + margen)
        except Exception:
            pass

    def _fuera_de_rango(self, ax, t0, t1):
        """Cubre en gris lo que queda fuera del intervalo de análisis."""
        p = self.proc
        if p.tiempo is None or p.rango_completo:
            return
        if p.t_ini > t0:
            ax.axvspan(t0, min(p.t_ini, t1), color=C['overlay'], alpha=0.30, lw=0, zorder=3)
        if p.t_fin < t1:
            ax.axvspan(max(p.t_fin, t0), t1, color=C['overlay'], alpha=0.30, lw=0, zorder=3)
        for x in (p.t_ini, p.t_fin):
            if t0 <= x <= t1:
                ax.axvline(x, color=C['red'], ls='-', lw=1.4, alpha=0.8, zorder=4)

    def _sombrear(self, ax, t0, t1):
        """Sombrea fases respiratorias y retenciones en el rango visible."""
        p = self.proc
        if p.fases_protocolo:
            for f in p.fases_protocolo:
                if f['fin'] < t0 or f['ini'] > t1:
                    continue
                ax.axvspan(max(f['ini'], t0), min(f['fin'], t1),
                           color=COLOR_FASE.get(f['tipo'], C['empty']), alpha=0.10, lw=0)
            return
        for cic in p.ciclos():
            i0, i1, ife, i2 = cic['i0'], cic['i1'], cic['ife'], cic['i2']
            a, b, c = i0 / p.fs, i1 / p.fs, i2 / p.fs
            f = ife / p.fs
            if c < t0 or a > t1:
                continue
            ax.axvspan(max(a, t0), min(b, t1), color=C['insp'], alpha=0.10, lw=0)
            ax.axvspan(max(b, t0), min(f, t1), color=C['esp'], alpha=0.10, lw=0)
            if c - f > 1e-6:
                ax.axvspan(max(f, t0), min(c, t1), color=C['sapphire'],
                           alpha=0.12, lw=0)
        for r in p.retenciones:
            a, b = r['ini'] / p.fs, r['fin'] / p.fs
            if b < t0 or a > t1:
                continue
            ax.axvspan(max(a, t0), min(b, t1),
                       color=COLOR_FASE.get(r['tipo'], C['ret']), alpha=0.22, lw=0)

    def _graficar_senales(self):
        p = self.proc
        axes = np.atleast_1d(self.canvas_sen.axes).ravel()
        for ax in axes:
            ax.clear()
        if p.tiempo is None:
            self.canvas_sen.draw()
            return
        t0, t1 = self._rango_vista()
        m = self._mascara(t0, t1)
        t = p.tiempo[m]
        cfg = [('resp', 'Respiración', C['blue']), ('ecg', 'ECG', C['red']),
               ('pulso', 'Pulso', C['green']), ('eda', 'EDA (µS)', C['mauve'])]
        for ax, (clave, etiq, col) in zip(axes, cfg):
            y = getattr(p, clave, None)
            estilo_ax(ax, ylabel=etiq)
            if y is None:
                ax.text(0.5, 0.5, f"Sin señal de {etiq}", ha='center', va='center',
                        transform=ax.transAxes, color=C['empty'], fontsize=10)
                continue
            if self.chk_sombrear.isChecked():
                self._sombrear(ax, t0, t1)
            ax.plot(t, y[m], color=col, lw=0.9)
            if self.chk_marcas.isChecked():
                self._marcas_en(ax, clave, t0, t1)
            self._fuera_de_rango(ax, t0, t1)
            ax.set_xlim(t0, t1)
            self._autoescala_y(ax, y, m)
        axes[-1].set_xlabel("Tiempo (s)", color=C['subtext'])
        self.canvas_sen.draw()

    def _marcas_en(self, ax, clave, t0, t1):
        p = self.proc
        def _sel(idxs):
            if idxs is None or len(idxs) == 0:
                return np.array([], dtype=int)
            a = np.asarray(idxs, dtype=int)
            tt = a / p.fs
            return a[(tt >= t0) & (tt <= t1)]
        if clave == 'resp':
            for arr, col, mk, lab, ms in [
                    (p.resp_valles, C['teal'], 'v', 'Valle / inicio insp.', 6),
                    (p.resp_picos, C['peach'], '^', 'Pico inspiratorio', 6),
                    (p.resp_fines, C['maroon'], 'D', 'Fin de espiración', 5)]:
                sel = _sel(arr)
                if len(sel):
                    ax.plot(sel / p.fs, p.resp[sel], mk, color=col, ms=ms, label=lab,
                            ls='none')
        elif clave == 'ecg':
            s = _sel(p.r_peaks)
            if len(s):
                ax.plot(s / p.fs, p.ecg[s], 'o', color=C['red'], ms=5, mfc='none', label='R')
            qs = [q for i, q in p.q_puntos.items() if q is not None]
            ss = [x for i, x in p.s_puntos.items() if x is not None]
            for arr, col, lab in [(qs, C['sapphire'], 'Q'), (ss, C['mauve'], 'S')]:
                a = _sel(arr)
                if len(a):
                    ax.plot(a / p.fs, p.ecg[a], '.', color=col, ms=6, label=lab)
        elif clave == 'pulso':
            s = _sel(p.p1_picos)
            if len(s):
                ax.plot(s / p.fs, p.pulso[s], 'o', color=C['green'], ms=5, mfc='none', label='P1')
            s0 = _sel(p.p0_onsets)
            if len(s0):
                ax.plot(s0 / p.fs, p.pulso[s0], 's', color=C['teal'], ms=4, label='P0')
            sf = _sel(p.p_fin)
            if len(sf):
                ax.plot(sf / p.fs, p.pulso[sf], 'D', color=C['maroon'], ms=3.5, label='Fin')
        elif clave == 'eda':
            for s in p.scr_vigentes():
                t_i, t_p = s['ini'] / p.fs, s['pico'] / p.fs
                if t_p < t0 or t_i > t1:
                    continue
                col = C['pink'] if s['tipo'] == 'Manual' else C['mauve']
                ax.plot([t_i], [p.eda[s['ini']]], 'o', color=col, ms=4, mfc='none')
                ax.plot([t_p], [p.eda[s['pico']]], '*', color=col, ms=9)
        h, l = ax.get_legend_handles_labels()
        if h:
            ax.legend(loc='upper right', fontsize=7, framealpha=0.85, ncol=4)

    # =================================================================
    # PESTAÑA: RESPIRACIÓN (edición manual)
    # =================================================================
    def _tab_resp(self):
        w = QWidget(); v = QVBoxLayout(w)

        gb = QGroupBox("Edición manual de fases — activa un modo y haz clic sobre el gráfico")
        h = QHBoxLayout(gb)
        self.btn_modo_resp = {}
        modos = [('valle', "➕ Valle (inicio insp.)"), ('pico', "➕ Pico inspiratorio"),
                 ('borrar_valle', "🗑 Valle"), ('borrar_pico', "🗑 Pico"),
                 ('fin', "➕ Fin de espiración"),
                 ('mover_valle', "↔ Mover valle"), ('mover_pico', "↔ Mover pico"),
                 ('mover_fin', "↔ Mover fin"), ('borrar_fin', "🗑 Fin esp."),
                 ('retencion', "⏸ Meseta / pausa (2 clics)"), ('borrar_ret', "🗑 Meseta"),
                 ('tipo_ret', "🏷 Cambiar tipo")]
        rejilla = QGridLayout()
        for k, (clave, texto) in enumerate(modos):
            b = QPushButton(texto)
            b.setCheckable(True)
            b.clicked.connect(lambda _, c=clave: self._set_modo_resp(c))
            self.btn_modo_resp[clave] = b
            rejilla.addWidget(b, k // 6, k % 6)
        h.addLayout(rejilla)
        v.addWidget(gb)

        h2 = QHBoxLayout()
        h2.addWidget(QLabel("Ajuste al extremo local (ms):"))
        self.sp_ajuste = QSpinBox(); self.sp_ajuste.setRange(0, 5000); self.sp_ajuste.setValue(300)
        self.sp_ajuste.setToolTip("Al añadir una marca busca el mínimo/máximo dentro de ±X ms. "
                                  "0 = usar el punto exacto del clic.")
        h2.addWidget(self.sp_ajuste)
        h2.addWidget(QLabel("Tipo de meseta:"))
        self.cb_tipo_ret = QComboBox()
        self.cb_tipo_ret.addItems(['Automático'] + TIPOS_PAUSA)
        self.cb_tipo_ret.setToolTip("Tipo que se asigna al marcar una meseta nueva o al "
                                    "usar «Cambiar tipo» sobre una existente.")
        h2.addWidget(self.cb_tipo_ret)
        self.lb_modo = QLabel("Modo: navegación")
        self.lb_modo.setStyleSheet(f"color:{C['mauve']}; font-weight:700;")
        h2.addWidget(self.lb_modo)
        h2.addStretch()
        b_calc = QPushButton("Recalcular métricas de respiración")
        b_calc.setObjectName('primary')
        b_calc.clicked.connect(self._calcular_resp)
        h2.addWidget(b_calc)
        v.addLayout(h2)

        split = QSplitter(Qt.Vertical)
        cw = QWidget(); cv = QVBoxLayout(cw); cv.setContentsMargins(0, 0, 0, 0)
        self.canvas_resp = MplCanvas(2, 1, figsize=(12, 6), sharex=True)
        cv.addWidget(crear_toolbar(self.canvas_resp, w))
        cv.addWidget(self.canvas_resp)
        self.canvas_resp.mpl_connect('button_press_event', self._clic_resp)
        split.addWidget(cw)

        self.tabla_resp = QTableWidget(); self.tabla_resp.setAlternatingRowColors(True)
        split.addWidget(self.tabla_resp)
        split.setSizes([560, 260])
        v.addWidget(split)
        return w

    def _set_modo_resp(self, clave):
        for k, b in self.btn_modo_resp.items():
            if k != clave:
                b.setChecked(False)
        activo = self.btn_modo_resp[clave].isChecked()
        self.modo_resp = clave if activo else None
        self.pendiente = None
        self.lb_modo.setText(f"Modo: {clave}" if activo else "Modo: navegación")

    def _clic_resp(self, event):
        if event.inaxes is None or event.xdata is None or self.proc.resp is None:
            return
        if self.modo_resp is None:
            return
        t = float(event.xdata)
        p = self.proc
        aj = self.sp_ajuste.value()
        modo = self.modo_resp
        tol_clic = max(0.2, self.sp_v_dur.value() / 60)
        if modo in ('valle', 'pico', 'fin'):
            ok, msg = p.agregar_marca_resp(t, modo, aj)
        elif modo in ('borrar_valle', 'borrar_pico', 'borrar_fin'):
            tipo = {'borrar_valle': 'valle', 'borrar_pico': 'pico',
                    'borrar_fin': 'fin'}[modo]
            ok, msg = p.eliminar_marca_resp(t, tipo, tol_s=tol_clic)
        elif modo in ('mover_valle', 'mover_pico', 'mover_fin'):
            tipo = {'mover_valle': 'valle', 'mover_pico': 'pico',
                    'mover_fin': 'fin'}[modo]
            if self.pendiente is None:
                self.pendiente = t
                self._estado(f"Marca origen en {t:.3f} s — haz clic en el destino")
                return
            ok, msg = p.mover_marca_resp(self.pendiente, t, tipo,
                                         tol_s=max(0.3, self.sp_v_dur.value() / 40))
            self.pendiente = None
        elif modo == 'retencion':
            if self.pendiente is None:
                self.pendiente = t
                self._estado(f"Inicio de retención en {t:.3f} s — haz clic en el final")
                return
            tipo = self.cb_tipo_ret.currentText()
            tipo = None if tipo == 'Automático' else tipo
            ok, msg = p.agregar_retencion(self.pendiente, t, tipo)
            self.pendiente = None
        elif modo == 'borrar_ret':
            ok, msg = p.eliminar_retencion(t)
        elif modo == 'tipo_ret':
            tipo = self.cb_tipo_ret.currentText()
            if tipo == 'Automático':
                ok, msg = False, "Elige un tipo concreto en el desplegable"
            else:
                ok, msg = p.cambiar_tipo_pausa(t, tipo)
        else:
            return
        self._estado(msg)
        self._graficar_resp()

    def _graficar_resp(self):
        p = self.proc
        axes = np.atleast_1d(self.canvas_resp.axes).ravel()
        for ax in axes:
            ax.clear()
        if p.resp is None:
            self.canvas_resp.draw()
            return
        t0, t1 = self._rango_vista()
        m = self._mascara(t0, t1)
        t = p.tiempo[m]
        ax = axes[0]
        estilo_ax(ax, titulo="Señal respiratoria — fases y marcas", ylabel="Amplitud")
        self._sombrear(ax, t0, t1)
        ax.plot(t, p.resp[m], color=C['blue'], lw=1.0)
        self._marcas_en(ax, 'resp', t0, t1)
        self._autoescala_y(ax, p.resp, m)
        self._fuera_de_rango(ax, t0, t1)
        if self.pendiente is not None:
            ax.axvline(self.pendiente, color=C['red'], ls='--', lw=1.2)
        ax.set_xlim(t0, t1)
        handles = [Patch(facecolor=C['insp'], alpha=0.3, label='Inspiración'),
                   Patch(facecolor=C['esp'], alpha=0.3, label='Espiración'),
                   Patch(facecolor=C['ret'], alpha=0.4, label='Retención insp.'),
                   Patch(facecolor=C['pink'], alpha=0.4, label='Retención esp.'),
                   Patch(facecolor=C['sapphire'], alpha=0.4, label='Pausa respiratoria'),
                   Line2D([], [], color=C['maroon'], marker='D', ls='none',
                          label='Fin de espiración')]
        ax.legend(handles=handles, loc='upper right', fontsize=7, ncol=3)

        ax2 = axes[1]
        estilo_ax(ax2, ylabel="dResp/dt", xlabel="Tiempo (s)")
        d = derivada(p.resp, p.fs, True, p.vent_deriv.get('resp', 11))
        ax2.plot(t, d[m], color=C['teal'], lw=0.8)
        ax2.axhline(0, color=C['overlay'], lw=0.6)
        self._fuera_de_rango(ax2, t0, t1)
        ax2.set_xlim(t0, t1)
        self.canvas_resp.draw()

    # =================================================================
    # PESTAÑA: ECG — verificación de Q/R/S
    # =================================================================
    def _tab_ecg(self):
        w = QWidget(); v = QVBoxLayout(w)
        gb = QGroupBox("Verificación latido a latido")
        h = QHBoxLayout(gb)
        h.addWidget(QLabel("Latido:"))
        self.sp_latido = QSpinBox(); self.sp_latido.setRange(1, 999999)
        self.sp_latido.valueChanged.connect(self._ir_latido)
        h.addWidget(self.sp_latido)
        for txt, d in [("◀◀", -10), ("◀", -1), ("▶", 1), ("▶▶", 10)]:
            b = QPushButton(txt); b.setMaximumWidth(48)
            b.clicked.connect(lambda _, dd=d: self.sp_latido.setValue(
                max(1, self.sp_latido.value() + dd)))
            h.addWidget(b)
        self.lb_latido = QLabel("—"); self.lb_latido.setObjectName('sub')
        h.addWidget(self.lb_latido)
        h.addStretch()
        self.btn_q = QPushButton("🖱 Fijar Q con clic"); self.btn_q.setCheckable(True)
        self.btn_q.clicked.connect(lambda: self._set_modo_qs('q'))
        self.btn_s = QPushButton("🖱 Fijar S con clic"); self.btn_s.setCheckable(True)
        self.btn_s.clicked.connect(lambda: self._set_modo_qs('s'))
        h.addWidget(self.btn_q); h.addWidget(self.btn_s)
        v.addWidget(gb)

        h2 = QHBoxLayout()
        h2.addWidget(QLabel("Q (ms antes de R):"))
        self.sp_q_ms = QDoubleSpinBox(); self.sp_q_ms.setRange(0, 500); self.sp_q_ms.setDecimals(1)
        h2.addWidget(self.sp_q_ms)
        b_q = QPushButton("Aplicar Q"); b_q.clicked.connect(lambda: self._aplicar_qs_manual('q'))
        h2.addWidget(b_q)
        h2.addWidget(QLabel("S (ms después de R):"))
        self.sp_s_ms = QDoubleSpinBox(); self.sp_s_ms.setRange(0, 500); self.sp_s_ms.setDecimals(1)
        h2.addWidget(self.sp_s_ms)
        b_s = QPushButton("Aplicar S"); b_s.clicked.connect(lambda: self._aplicar_qs_manual('s'))
        h2.addWidget(b_s)
        b_auto = QPushButton("↺ Restaurar automático (este latido)")
        b_auto.clicked.connect(self._restaurar_qs_latido)
        h2.addWidget(b_auto)
        h2.addStretch()
        b_re = QPushButton("Recalcular métricas de ECG"); b_re.setObjectName('primary')
        b_re.clicked.connect(self._calcular_ecg)
        h2.addWidget(b_re)
        v.addLayout(h2)

        split = QSplitter(Qt.Vertical)
        cw = QWidget(); cv = QVBoxLayout(cw); cv.setContentsMargins(0, 0, 0, 0)
        self.canvas_ecg = MplCanvas(1, 2, figsize=(12, 5))
        cv.addWidget(crear_toolbar(self.canvas_ecg, w))
        cv.addWidget(self.canvas_ecg)
        self.canvas_ecg.mpl_connect('button_press_event', self._clic_ecg)
        split.addWidget(cw)
        self.tabla_ecg = QTableWidget(); self.tabla_ecg.setAlternatingRowColors(True)
        split.addWidget(self.tabla_ecg)
        split.setSizes([520, 280])
        v.addWidget(split)
        return w

    def _set_modo_qs(self, cual):
        otro = self.btn_s if cual == 'q' else self.btn_q
        otro.setChecked(False)
        btn = self.btn_q if cual == 'q' else self.btn_s
        self.modo_qs = cual if btn.isChecked() else None
        self._estado(f"Clic para fijar {cual.upper()}" if self.modo_qs else "Modo navegación")

    def _ir_latido(self):
        self.i_latido = max(0, self.sp_latido.value() - 1)
        self._graficar_ecg()

    def _clic_ecg(self, event):
        if self.modo_qs is None or event.xdata is None or event.inaxes is None:
            return
        if len(self.proc.r_peaks) == 0:
            return
        i = min(self.i_latido, len(self.proc.r_peaks) - 1)
        if self.modo_qs == 'q':
            ok, msg = self.proc.fijar_q_manual(i, float(event.xdata))
        else:
            ok, msg = self.proc.fijar_s_manual(i, float(event.xdata))
        self._estado(msg)
        self._graficar_ecg()

    def _aplicar_qs_manual(self, cual):
        p = self.proc
        if len(p.r_peaks) == 0:
            return
        i = min(self.i_latido, len(p.r_peaks) - 1)
        tr = p.r_peaks[i] / p.fs
        if cual == 'q':
            ok, msg = p.fijar_q_manual(i, tr - self.sp_q_ms.value() / 1000.0)
        else:
            ok, msg = p.fijar_s_manual(i, tr + self.sp_s_ms.value() / 1000.0)
        self._estado(msg)
        self._graficar_ecg()

    def _restaurar_qs_latido(self):
        p = self.proc
        if len(p.r_peaks) == 0:
            return
        i = min(self.i_latido, len(p.r_peaks) - 1)
        p.restaurar_q_auto(i, self.sp_e_q.value())
        p.restaurar_s_auto(i, self.sp_e_s.value())
        self._estado(f"Latido {i+1}: Q y S restaurados automáticamente")
        self._graficar_ecg()

    def _graficar_ecg(self):
        p = self.proc
        axes = np.atleast_1d(self.canvas_ecg.axes).ravel()
        for ax in axes:
            ax.clear()
        if p.ecg is None or len(p.r_peaks) == 0:
            self.canvas_ecg.draw()
            return
        i = min(self.i_latido, len(p.r_peaks) - 1)
        self.sp_latido.setMaximum(len(p.r_peaks))
        r = int(p.r_peaks[i])
        pre = int(0.25 * p.fs); post = int(0.35 * p.fs)
        a, b = max(0, r - pre), min(len(p.ecg), r + post)
        t = p.tiempo[a:b]
        q = p.q_puntos.get(i); s = p.s_puntos.get(i)

        ax = axes[0]
        estilo_ax(ax, titulo=f"Latido {i+1}/{len(p.r_peaks)}", xlabel="Tiempo (s)", ylabel="ECG")
        ax.plot(t, p.ecg[a:b], color=C['red'], lw=1.4)
        ax.plot([r / p.fs], [p.ecg[r]], 'o', color=C['red'], ms=9, label='R')
        if q is not None:
            ax.plot([q / p.fs], [p.ecg[q]], 'v', color=C['sapphire'], ms=10,
                    label='Q' + (' (manual)' if i in p.q_manual else ''))
            ax.axvline(q / p.fs, color=C['sapphire'], ls=':', lw=1)
        if s is not None:
            ax.plot([s / p.fs], [p.ecg[s]], '^', color=C['mauve'], ms=10,
                    label='S' + (' (manual)' if i in p.s_manual else ''))
            ax.axvline(s / p.fs, color=C['mauve'], ls=':', lw=1)
        ax.axvline(r / p.fs, color=C['red'], ls='--', lw=1)
        ax.legend(loc='upper right', fontsize=8)

        ax2 = axes[1]
        estilo_ax(ax2, titulo="Derivada dECG/dt", xlabel="Tiempo (s)", ylabel="u/s")
        d = derivada(p.ecg, p.fs, True, p.vent_deriv.get('ecg', 9))[a:b]
        ax2.plot(t, d, color=C['teal'], lw=1.1)
        ax2.axhline(0, color=C['overlay'], lw=0.6)
        ax2.axvline(r / p.fs, color=C['red'], ls='--', lw=1)

        info = []
        if q is not None:
            info.append(f"PPI (Q→R) = {(r-q)/p.fs*1000:.1f} ms")
            self.sp_q_ms.blockSignals(True); self.sp_q_ms.setValue((r - q) / p.fs * 1000)
            self.sp_q_ms.blockSignals(False)
        if s is not None:
            info.append(f"R→S = {(s-r)/p.fs*1000:.1f} ms")
            self.sp_s_ms.blockSignals(True); self.sp_s_ms.setValue((s - r) / p.fs * 1000)
            self.sp_s_ms.blockSignals(False)
        if q is not None and s is not None:
            info.append(f"QRS = {(s-q)/p.fs*1000:.1f} ms")
        info.append(f"Fase: {p.fase_respiratoria(r)}")
        self.lb_latido.setText("   |   ".join(info))
        self.canvas_ecg.draw()

    # =================================================================
    # PESTAÑA: PULSO — verificación de P0
    # =================================================================
    def _tab_pulso(self):
        w = QWidget(); v = QVBoxLayout(w)
        gb = QGroupBox("Verificación onda a onda")
        h = QHBoxLayout(gb)
        h.addWidget(QLabel("Onda:"))
        self.sp_onda = QSpinBox(); self.sp_onda.setRange(1, 999999)
        self.sp_onda.valueChanged.connect(self._ir_onda)
        h.addWidget(self.sp_onda)
        for txt, d in [("◀◀", -10), ("◀", -1), ("▶", 1), ("▶▶", 10)]:
            b = QPushButton(txt); b.setMaximumWidth(48)
            b.clicked.connect(lambda _, dd=d: self.sp_onda.setValue(
                max(1, self.sp_onda.value() + dd)))
            h.addWidget(b)
        self.lb_onda = QLabel("—"); self.lb_onda.setObjectName('sub')
        h.addWidget(self.lb_onda)
        h.addStretch()
        self.btn_p0 = QPushButton("🖱 Fijar P0 con clic"); self.btn_p0.setCheckable(True)
        self.btn_p0.clicked.connect(lambda: self._set_modo_pulso('p0'))
        h.addWidget(self.btn_p0)
        self.btn_pfin = QPushButton("🖱 Fijar fin de onda con clic")
        self.btn_pfin.setCheckable(True)
        self.btn_pfin.clicked.connect(lambda: self._set_modo_pulso('fin'))
        h.addWidget(self.btn_pfin)
        b_auto = QPushButton("↺ Restaurar automáticos")
        b_auto.clicked.connect(self._detectar_p0)
        h.addWidget(b_auto)
        b_re = QPushButton("Recalcular métricas de pulso"); b_re.setObjectName('primary')
        b_re.clicked.connect(self._calcular_pulso)
        h.addWidget(b_re)
        v.addWidget(gb)

        split = QSplitter(Qt.Vertical)
        cw = QWidget(); cv = QVBoxLayout(cw); cv.setContentsMargins(0, 0, 0, 0)
        self.canvas_pulso = MplCanvas(1, 2, figsize=(12, 5))
        cv.addWidget(crear_toolbar(self.canvas_pulso, w))
        cv.addWidget(self.canvas_pulso)
        self.canvas_pulso.mpl_connect('button_press_event', self._clic_pulso)
        split.addWidget(cw)
        self.tabla_pulso = QTableWidget(); self.tabla_pulso.setAlternatingRowColors(True)
        split.addWidget(self.tabla_pulso)
        split.setSizes([520, 280])
        v.addWidget(split)
        return w

    def _set_modo_pulso(self, cual):
        otro = self.btn_pfin if cual == 'p0' else self.btn_p0
        otro.setChecked(False)
        btn = self.btn_p0 if cual == 'p0' else self.btn_pfin
        self.modo_pulso = cual if btn.isChecked() else None
        self._estado({'p0': "Clic sobre el gráfico para fijar el inicio P0",
                      'fin': "Clic sobre el gráfico para fijar el fin de la onda"}
                     .get(self.modo_pulso, "Modo navegación"))

    def _ir_onda(self):
        self.i_onda = max(0, self.sp_onda.value() - 1)
        self._graficar_pulso()

    def _clic_pulso(self, event):
        if getattr(self, 'modo_pulso', None) is None:
            return
        if event.xdata is None or event.inaxes is None or len(self.proc.p1_picos) == 0:
            return
        i = min(self.i_onda, len(self.proc.p1_picos) - 1)
        if self.modo_pulso == 'p0':
            ok, msg = self.proc.fijar_p0_manual(i, float(event.xdata))
        else:
            ok, msg = self.proc.fijar_pfin_manual(i, float(event.xdata))
        self._estado(msg)
        self._graficar_pulso()

    def _graficar_pulso(self):
        p = self.proc
        axes = np.atleast_1d(self.canvas_pulso.axes).ravel()
        for ax in axes:
            ax.clear()
        if p.pulso is None or len(p.p1_picos) == 0:
            self.canvas_pulso.draw()
            return
        if len(p.p0_onsets) != len(p.p1_picos):
            p.detectar_pulso_onsets(self.sp_p_vent.value(), self.cb_p_met.currentText())
        if len(p.p_fin) != len(p.p1_picos):
            p.detectar_pulso_fin()
        i = min(self.i_onda, len(p.p1_picos) - 1)
        self.sp_onda.setMaximum(len(p.p1_picos))
        p1 = int(p.p1_picos[i]); p0 = int(p.p0_onsets[i]); fin = int(p.p_fin[i])
        a = max(0, p0 - int(0.25 * p.fs)); b = min(len(p.pulso), fin + int(0.25 * p.fs))
        t = p.tiempo[a:b]
        vent = p.vent_deriv.get('pulso', 51)
        d_full = derivada(p.pulso, p.fs, True, vent)

        ax = axes[0]
        estilo_ax(ax, titulo=f"Onda {i+1}/{len(p.p1_picos)}", xlabel="Tiempo (s)", ylabel="Pulso")
        ax.plot(t, p.pulso[a:b], color=C['green'], lw=1.4)
        ax.plot([p0 / p.fs], [p.pulso[p0]], 's', color=C['teal'], ms=10,
                label='P0' + (' (manual)' if i in p.p0_manual else ''))
        ax.plot([p1 / p.fs], [p.pulso[p1]], 'o', color=C['green'], ms=10, label='P1')
        ax.plot([fin / p.fs], [p.pulso[fin]], 'D', color=C['maroon'], ms=9,
                label='Fin' + (' (manual)' if i in p.pfin_manual else ''))
        seg_x = p.tiempo[p0:fin + 1]
        ax.fill_between(seg_x, p.pulso[p0:fin + 1], p.pulso[p0],
                        color=C['green'], alpha=0.15, label='Integral')
        ax.axvline(p0 / p.fs, color=C['teal'], ls=':', lw=1)
        ax.axvline(p1 / p.fs, color=C['green'], ls='--', lw=1)
        ax.axvline(fin / p.fs, color=C['maroon'], ls=':', lw=1)
        ax.legend(loc='upper right', fontsize=8)

        ax2 = axes[1]
        estilo_ax(ax2, titulo=f"Derivada dP/dt (ventana {vent} muestras)",
                  xlabel="Tiempo (s)", ylabel="u/s")
        d = d_full[a:b]
        ax2.plot(t, d, color=C['sapphire'], lw=1.1)
        ax2.axhline(0, color=C['overlay'], lw=0.6)
        # máximos de ascenso y descenso de esta onda
        sa = d_full[p0:p1 + 1]
        if len(sa):
            ka = p0 + int(np.argmax(sa))
            ax2.plot([ka / p.fs], [d_full[ka]], '^', color=C['green'], ms=9,
                     label=f"máx. ascenso {d_full[ka]:.3f}")
        sb = d_full[p1:fin + 1]
        if len(sb):
            kb = p1 + int(np.argmin(sb))
            ax2.plot([kb / p.fs], [d_full[kb]], 'v', color=C['red'], ms=9,
                     label=f"máx. descenso {d_full[kb]:.3f}")
        ax2.axvline(p0 / p.fs, color=C['teal'], ls=':', lw=1)
        ax2.axvline(p1 / p.fs, color=C['green'], ls='--', lw=1)
        ax2.axvline(fin / p.fs, color=C['maroon'], ls=':', lw=1)
        ax2.legend(loc='upper right', fontsize=8)

        amp = p.pulso[p1] - p.pulso[p0]
        self.lb_onda.setText(f"Amplitud = {amp:.4f}   |   "
                             f"P0→P1 = {(p1-p0)/p.fs*1000:.1f} ms   |   "
                             f"P1→fin = {(fin-p1)/p.fs*1000:.1f} ms   |   "
                             f"Duración = {(fin-p0)/p.fs*1000:.1f} ms   |   "
                             f"Fase: {p.fase_respiratoria(p1)}")
        self.canvas_pulso.draw()

    # =================================================================
    # PESTAÑA: EDA
    # =================================================================
    def _tab_eda(self):
        w = QWidget(); v = QVBoxLayout(w)
        gb = QGroupBox("Verificación manual de SCR")
        h = QHBoxLayout(gb)
        self.btn_scr_add = QPushButton("➕ Marcar SCR (clic inicio → clic pico)")
        self.btn_scr_add.setCheckable(True)
        self.btn_scr_add.clicked.connect(lambda: self._set_modo_eda('add'))
        self.btn_scr_del = QPushButton("🗑 Eliminar SCR")
        self.btn_scr_del.setCheckable(True)
        self.btn_scr_del.clicked.connect(lambda: self._set_modo_eda('del'))
        b_rest = QPushButton("↺ Restaurar SCR automáticos eliminados")
        b_rest.clicked.connect(self._restaurar_scr)
        h.addWidget(self.btn_scr_add); h.addWidget(self.btn_scr_del); h.addWidget(b_rest)
        self.chk_eventos = QCheckBox("Mostrar eventos de acoplamiento (R, P0, P1, resp.)")
        h.addWidget(self.chk_eventos)
        self.chk_eventos.stateChanged.connect(lambda: self._graficar_eda())
        h.addStretch()
        b_calc = QPushButton("Recalcular SCL y SCR"); b_calc.setObjectName('primary')
        b_calc.clicked.connect(self._calcular_eda)
        h.addWidget(b_calc)
        v.addWidget(gb)

        split = QSplitter(Qt.Vertical)
        cw = QWidget(); cv = QVBoxLayout(cw); cv.setContentsMargins(0, 0, 0, 0)
        self.canvas_eda = MplCanvas(1, 1, figsize=(12, 5))
        cv.addWidget(crear_toolbar(self.canvas_eda, w))
        cv.addWidget(self.canvas_eda)
        self.canvas_eda.mpl_connect('button_press_event', self._clic_eda)
        split.addWidget(cw)

        tw = QTabWidget()
        self.tabla_scr = QTableWidget(); self.tabla_scr.setAlternatingRowColors(True)
        self.tabla_scl = QTableWidget(); self.tabla_scl.setAlternatingRowColors(True)
        self.tabla_scl_ciclo = QTableWidget(); self.tabla_scl_ciclo.setAlternatingRowColors(True)
        tw.addTab(self.tabla_scr, "SCR")
        tw.addTab(self.tabla_scl, "SCL por evento")
        tw.addTab(self.tabla_scl_ciclo, "SCL por ciclo respiratorio")
        split.addWidget(tw)
        split.setSizes([480, 320])
        v.addWidget(split)
        return w

    def _set_modo_eda(self, clave):
        otro = self.btn_scr_del if clave == 'add' else self.btn_scr_add
        otro.setChecked(False)
        btn = self.btn_scr_add if clave == 'add' else self.btn_scr_del
        self.modo_eda = clave if btn.isChecked() else None
        self.pendiente = None
        self._estado({'add': "Clic en el inicio del SCR, luego en el pico",
                      'del': "Clic cerca del SCR a eliminar"}.get(self.modo_eda,
                                                                  "Modo navegación"))

    def _restaurar_scr(self):
        self.proc.restaurar_scr_auto()
        self._estado("SCR automáticos restaurados")
        self._graficar_eda()

    def _clic_eda(self, event):
        if self.modo_eda is None or event.xdata is None or event.inaxes is None:
            return
        t = float(event.xdata)
        if self.modo_eda == 'add':
            if self.pendiente is None:
                self.pendiente = t
                self._estado(f"Inicio del SCR en {t:.2f} s — ahora marca el pico")
                self._graficar_eda()
                return
            ok, msg = self.proc.agregar_scr_manual(self.pendiente, t)
            self.pendiente = None
        else:
            ok, msg = self.proc.eliminar_scr(t, tol_s=max(0.5, self.sp_v_dur.value() / 40))
        self._estado(msg)
        self._graficar_eda()

    def _graficar_eda(self):
        p = self.proc
        ax = self.canvas_eda.axes
        ax.clear()
        if p.eda is None:
            self.canvas_eda.draw()
            return
        t0, t1 = self._rango_vista()
        m = self._mascara(t0, t1)
        estilo_ax(ax, titulo="Conductancia — SCL y SCR", xlabel="Tiempo (s)", ylabel="EDA (µS)")
        self._sombrear(ax, t0, t1)
        ax.plot(p.tiempo[m], p.eda[m], color=C['mauve'], lw=1.1)
        self._autoescala_y(ax, p.eda, m)

        for s in p.scr_vigentes():
            ti, tp = s['ini'] / p.fs, s['pico'] / p.fs
            if tp < t0 or ti > t1:
                continue
            col = C['pink'] if s['tipo'] == 'Manual' else C['sapphire']
            ax.plot([ti], [p.eda[s['ini']]], 'o', color=col, ms=6, mfc='none')
            ax.plot([tp], [p.eda[s['pico']]], '*', color=col, ms=12)
            ax.plot([ti, tp], [p.eda[s['ini']], p.eda[s['pico']]], color=col, lw=1.0, alpha=0.7)

        if self.chk_eventos.isChecked():
            estilos = [('Pico R (ECG)', C['red'], '|'), ('Inicio de pulso (P0)', C['teal'], '.'),
                       ('Pico de pulso (P1)', C['green'], '.'),
                       ('Inicio de inspiración', C['blue'], '^'),
                       ('Pico inspiratorio', C['peach'], 'v'),
                       ('Fin de espiración', C['yellow'], 's')]
            for ev, col, mk in estilos:
                idxs = p._indices_evento(ev)
                if idxs is None or len(idxs) == 0:
                    continue
                idxs = np.asarray(idxs, dtype=int)
                tt = idxs / p.fs
                sel = idxs[(tt >= t0) & (tt <= t1)]
                if len(sel):
                    ax.plot(sel / p.fs, p.eda[sel], mk, color=col, ms=5,
                            alpha=0.75, label=ev, ls='none')
        self._fuera_de_rango(ax, t0, t1)
        if self.pendiente is not None:
            ax.axvline(self.pendiente, color=C['red'], ls='--', lw=1.2)
        ax.set_xlim(t0, t1)
        h, l = ax.get_legend_handles_labels()
        if h:
            ax.legend(loc='upper right', fontsize=7, ncol=3, framealpha=0.85)
        leyenda = [Line2D([], [], color=C['sapphire'], marker='*', ls='none', label='SCR automático'),
                   Line2D([], [], color=C['pink'], marker='*', ls='none', label='SCR manual')]
        ax.add_artist(ax.legend(handles=leyenda, loc='upper left', fontsize=7))
        self.canvas_eda.draw()

    # =================================================================
    # PESTAÑA: INTERVALOS SISTÓLICOS
    # =================================================================
    def _tab_sist(self):
        w = QWidget(); v = QVBoxLayout(w)
        h = QHBoxLayout()
        b = QPushButton("Calcular intervalos sistólicos"); b.setObjectName('primary')
        b.clicked.connect(self._calcular_sist)
        h.addWidget(b)
        self.lb_sist = QLabel("RP0 · RP1 · P0P1 · P1R")
        self.lb_sist.setObjectName('sub')
        h.addWidget(self.lb_sist)
        h.addStretch()
        v.addLayout(h)

        split = QSplitter(Qt.Vertical)
        cw = QWidget(); cv = QVBoxLayout(cw); cv.setContentsMargins(0, 0, 0, 0)
        self.canvas_sist = MplCanvas(1, 2, figsize=(12, 5))
        cv.addWidget(crear_toolbar(self.canvas_sist, w))
        cv.addWidget(self.canvas_sist)
        split.addWidget(cw)
        self.tabla_sist = QTableWidget(); self.tabla_sist.setAlternatingRowColors(True)
        split.addWidget(self.tabla_sist)
        split.setSizes([500, 300])
        v.addWidget(split)
        return w

    def _graficar_sist(self):
        p = self.proc
        axes = np.atleast_1d(self.canvas_sist.axes).ravel()
        for ax in axes:
            ax.clear()
        df = p.df_sist
        if df is None or len(df) == 0:
            self.canvas_sist.draw()
            return
        ax = axes[0]
        estilo_ax(ax, titulo="Intervalos sistólicos por latido",
                  xlabel="Tiempo del latido (s)", ylabel="ms")
        for col, color in [('RP0_ms', C['teal']), ('RP1_ms', C['blue']),
                           ('P0P1_ms', C['green']), ('P1R_ms', C['peach'])]:
            if col in df.columns:
                ax.plot(df['Tiempo_R_s'], df[col], '.-', color=color, lw=0.8, ms=4,
                        label=col.replace('_ms', ''))
        ax.legend(fontsize=8, ncol=4)

        ax2 = axes[1]
        estilo_ax(ax2, titulo="Distribución por fase respiratoria", ylabel="ms")
        cols = ['RP0_ms', 'RP1_ms', 'P0P1_ms', 'P1R_ms']
        fases = [f for f in ['Inspiración', 'Espiración'] if f in df['Fase_Respiratoria'].values]
        datos, etiquetas, colores = [], [], []
        for c in cols:
            for f in fases:
                s = pd.to_numeric(df.loc[df['Fase_Respiratoria'] == f, c],
                                  errors='coerce').dropna()
                if len(s) > 0:
                    datos.append(s.values)
                    etiquetas.append(f"{c.replace('_ms','')}\n{f[:4]}.")
                    colores.append(COLOR_FASE.get(f, C['empty']))
        if datos:
            try:                      # matplotlib >= 3.9
                bp = ax2.boxplot(datos, tick_labels=etiquetas,
                                 patch_artist=True, widths=0.6)
            except TypeError:         # matplotlib < 3.9
                bp = ax2.boxplot(datos, labels=etiquetas,
                                 patch_artist=True, widths=0.6)
            for caja, col in zip(bp['boxes'], colores):
                caja.set_facecolor(col); caja.set_alpha(0.35); caja.set_edgecolor(col)
            for med in bp['medians']:
                med.set_color(C['text'])
            ax2.tick_params(axis='x', labelsize=7)
        self.canvas_sist.draw()

    # =================================================================
    # PESTAÑA: RESULTANTE
    # =================================================================
    def _tab_resultante(self):
        w = QWidget(); v = QVBoxLayout(w)
        gb = QGroupBox("Promedio de ondas alineadas por evento sincronizador (posición 0)")
        g = QGridLayout(gb)
        g.addWidget(QLabel("Señal a promediar:"), 0, 0)
        self.cb_rs_senal = QComboBox(); self.cb_rs_senal.addItems(['ecg', 'pulso', 'resp', 'eda'])
        g.addWidget(self.cb_rs_senal, 0, 1)
        g.addWidget(QLabel("Alinear por:"), 0, 2)
        self.cb_rs_evento = QComboBox()
        self.cb_rs_evento.addItems(IntegralProcessor.EVENTOS_ALINEACION)
        g.addWidget(self.cb_rs_evento, 0, 3)
        g.addWidget(QLabel("Filtrar por fase:"), 0, 4)
        self.cb_rs_fase = QComboBox()
        self.cb_rs_fase.addItems(['Todas', 'Inspiración', 'Espiración',
                                  'Retención inspiratoria', 'Retención espiratoria'])
        g.addWidget(self.cb_rs_fase, 0, 5)

        g.addWidget(QLabel("Ventana previa (ms):"), 1, 0)
        self.sp_rs_pre = QSpinBox(); self.sp_rs_pre.setRange(1, 600000); self.sp_rs_pre.setValue(200)
        g.addWidget(self.sp_rs_pre, 1, 1)
        g.addWidget(QLabel("Ventana posterior (ms):"), 1, 2)
        self.sp_rs_post = QSpinBox(); self.sp_rs_post.setRange(1, 600000); self.sp_rs_post.setValue(400)
        g.addWidget(self.sp_rs_post, 1, 3)
        self.chk_rs_basal = QCheckBox("Restar valor inicial de cada época")
        self.chk_rs_basal.setChecked(True)
        g.addWidget(self.chk_rs_basal, 1, 4)
        self.chk_rs_norm = QCheckBox("Normalizar cada época por su máximo")
        g.addWidget(self.chk_rs_norm, 1, 5)

        self.chk_rs_epocas = QCheckBox("Mostrar épocas individuales")
        g.addWidget(self.chk_rs_epocas, 2, 0, 1, 2)
        b = QPushButton("📊 Calcular resultante"); b.setObjectName('primary')
        b.clicked.connect(self._calcular_resultante)
        g.addWidget(b, 2, 2, 1, 2)
        b2 = QPushButton("🗑 Vaciar resultantes guardadas")
        b2.clicked.connect(self._vaciar_resultantes)
        g.addWidget(b2, 2, 4, 1, 2)
        v.addWidget(gb)

        self.lb_rs = QLabel("Las resultantes calculadas se guardan y se exportan cada una "
                            "en su propia hoja de Excel.")
        self.lb_rs.setObjectName('sub')
        v.addWidget(self.lb_rs)

        split = QSplitter(Qt.Vertical)
        cw = QWidget(); cv = QVBoxLayout(cw); cv.setContentsMargins(0, 0, 0, 0)
        self.canvas_rs = MplCanvas(1, 1, figsize=(12, 5))
        cv.addWidget(crear_toolbar(self.canvas_rs, w))
        cv.addWidget(self.canvas_rs)
        split.addWidget(cw)
        self.tabla_rs = QTableWidget(); self.tabla_rs.setAlternatingRowColors(True)
        split.addWidget(self.tabla_rs)
        split.setSizes([480, 300])
        v.addWidget(split)
        return w

    def _vaciar_resultantes(self):
        self.proc.resultantes = {}
        self.lb_rs.setText("Resultantes guardadas: 0")
        self._estado("Resultantes eliminadas")

    def _graficar_resultante(self, res):
        ax = self.canvas_rs.axes
        ax.clear()
        estilo_ax(ax,
                  titulo=(f"{res['senal'].upper()} promediado por «{res['evento']}» "
                          f"— fase: {res['filtro_fase']}"),
                  xlabel="Tiempo relativo al sincronizador (ms)",
                  ylabel=res['senal'].upper())
        t = res['tiempo_ms']
        if self.chk_rs_epocas.isChecked():
            for fila in res['matriz'][:200]:
                ax.plot(t, fila, color=C['overlay'], lw=0.4, alpha=0.30)
        ax.fill_between(t, res['li'], res['ls'], color=C['blue'], alpha=0.22,
                        label='IC 95 %')
        ax.plot(t, res['media'], color=C['blue'], lw=2.0, label='Media')
        ax.plot(t, res['media'] + res['sd'], color=C['sapphire'], lw=0.8, ls='--', label='± DE')
        ax.plot(t, res['media'] - res['sd'], color=C['sapphire'], lw=0.8, ls='--')
        ax.axvline(0, color=C['red'], ls='--', lw=1.2, label='Sincronizador')
        ax.legend(fontsize=8)
        n_med = int(np.nanmedian(res['n']))
        ax.text(0.02, 0.96, f"n = {n_med} épocas", transform=ax.transAxes,
                fontsize=9, color=C['subtext'], va='top')
        self.canvas_rs.draw()

    # =================================================================
    # PESTAÑA: RECUPERACIÓN
    # =================================================================
    def _tab_recuperacion(self):
        w = QWidget(); v = QVBoxLayout(w)
        h = QHBoxLayout()
        h.addWidget(QLabel("Respiración:"))
        self.cb_rec_resp = QComboBox()
        self.cb_rec_resp.currentIndexChanged.connect(
            lambda: None if self._cargando_lote else self._rellenar_vars_recup())
        h.addWidget(self.cb_rec_resp)
        h.addWidget(QLabel("Variable:"))
        self.cb_rec_var = QComboBox()
        self.cb_rec_var.currentIndexChanged.connect(self._graficar_recuperacion)
        h.addWidget(self.cb_rec_var)
        h.addWidget(QLabel("Eje X:"))
        self.cb_rec_eje = QComboBox()
        self.cb_rec_eje.addItems(['Número de latido', 'Tiempo (s)'])
        self.cb_rec_eje.currentIndexChanged.connect(self._graficar_recuperacion)
        h.addWidget(self.cb_rec_eje)
        self.chk_rec_resp = QCheckBox("Respiración de fondo")
        self.chk_rec_resp.setChecked(True)
        self.chk_rec_resp.setToolTip("Superpone la señal respiratoria de esa respiración "
                                     "detrás de la variable, para ver el acople.")
        self.chk_rec_resp.stateChanged.connect(self._graficar_recuperacion)
        h.addWidget(self.chk_rec_resp)
        b = QPushButton("Calcular recuperación"); b.setObjectName('primary')
        b.clicked.connect(self._calcular_recuperacion)
        h.addWidget(b)
        self.lb_rec = QLabel("—"); self.lb_rec.setObjectName('sub')
        self.lb_rec.setWordWrap(True)
        h.addWidget(self.lb_rec)
        h.addStretch()
        v.addLayout(h)
        nota = QLabel("Una sola pulsación de «Calcular recuperación» analiza todas las "
                      "variables y todas las respiraciones a la vez. Los desplegables "
                      "solo eligen qué se dibuja aquí; las tablas de abajo y las hojas "
                      "de Excel ya contienen todo. ✓ = volvió al valor de arranque, "
                      "✗ = no volvió.")
        nota.setObjectName('sub'); nota.setWordWrap(True)
        v.addWidget(nota)

        split = QSplitter(Qt.Vertical)
        cw = QWidget(); cv = QVBoxLayout(cw); cv.setContentsMargins(0, 0, 0, 0)
        self.canvas_rec = MplCanvas(1, 1, figsize=(12, 5))
        cv.addWidget(crear_toolbar(self.canvas_rec, w))
        cv.addWidget(self.canvas_rec)
        split.addWidget(cw)
        tw = QTabWidget()
        self.tabla_rec = QTableWidget(); self.tabla_rec.setAlternatingRowColors(True)
        self.tabla_rec_lat = QTableWidget(); self.tabla_rec_lat.setAlternatingRowColors(True)
        self.tabla_rec_anc = QTableWidget(); self.tabla_rec_anc.setAlternatingRowColors(True)
        self.tabla_rec_bas = QTableWidget(); self.tabla_rec_bas.setAlternatingRowColors(True)
        tw.addTab(self.tabla_rec_anc, "Latidos × variables")
        tw.addTab(self.tabla_rec, "Resumen por respiración")
        tw.addTab(self.tabla_rec_bas, "Basales")
        tw.addTab(self.tabla_rec_lat, "Largo (una fila por variable)")
        split.addWidget(tw)
        split.setSizes([460, 340])
        v.addWidget(split)
        return w

    def _calcular_recuperacion(self):
        p = self.proc
        if p.df_resp is None:
            self._calcular_resp()
        df, dfl, msg = p.calcular_recuperacion(
            umbral_pct=self.sp_rec_umb.value(),
            n_consecutivos=self.sp_rec_cons.value(),
            basal_s=self.sp_rec_bas.value(),
            post_max_s=self.sp_rec_post.value())
        self._estado(msg)
        self.lb_rec.setText(msg)
        llenar_tabla(self.tabla_rec, df)
        llenar_tabla(self.tabla_rec_lat, dfl)
        llenar_tabla(self.tabla_rec_anc, p.tabla_recuperacion_ancha())
        llenar_tabla(self.tabla_rec_bas, p.tabla_recuperacion_basal())
        if df is not None:
            self._cargando_lote = True
            self.cb_rec_resp.clear()
            for x in sorted(df['N_Respiracion'].unique()):
                sub = df[df['N_Respiracion'] == x]
                n_i = int((sub['Recuperado_vs_valor_inicial'] == 'Sí').sum())
                self.cb_rec_resp.addItem(
                    f"{int(x)}  ({n_i}/{len(sub)} vuelven al arranque)", int(x))
            self._cargando_lote = False
            self._rellenar_vars_recup()
        return df is not None

    def _rellenar_vars_recup(self):
        """Lista las variables de la respiración elegida, marcando cuáles volvieron."""
        p = self.proc
        if p.df_recup is None:
            return
        n_resp = self.cb_rec_resp.currentData()
        if n_resp is None:
            return
        sub = p.df_recup[p.df_recup['N_Respiracion'] == n_resp]
        anterior = self.cb_rec_var.currentData()
        self._cargando_lote = True
        self.cb_rec_var.clear()
        for _, f in sub.iterrows():
            marca = '✓' if f['Recuperado_vs_valor_inicial'] == 'Sí' else (
                    '—' if f['Recuperado_vs_valor_inicial'] == 'No aplica' else '✗')
            self.cb_rec_var.addItem(f"{marca}  {f['Bloque']} · {f['Variable']}",
                                    (f['Bloque'], f['Variable']))
        if anterior is not None:
            for i in range(self.cb_rec_var.count()):
                if self.cb_rec_var.itemData(i) == anterior:
                    self.cb_rec_var.setCurrentIndex(i)
                    break
        self._cargando_lote = False
        self._graficar_recuperacion()

    def _graficar_recuperacion(self):
        if self._cargando_lote:
            return
        ax = self.canvas_rec.axes
        bg = getattr(self, '_ax_rec_bg', None)
        if bg is not None:
            try:
                bg.remove()
            except Exception:
                pass
            self._ax_rec_bg = None
        ax.clear()
        p = self.proc
        if p.df_recup is None or self.cb_rec_var.count() == 0:
            self.canvas_rec.draw()
            return
        n_resp = self.cb_rec_resp.currentData()
        datos_var = self.cb_rec_var.currentData()
        if n_resp is None or datos_var is None:
            self.canvas_rec.draw()
            return
        bloque, var = datos_var
        fila = p.df_recup[(p.df_recup['N_Respiracion'] == n_resp)
                          & (p.df_recup['Bloque'] == bloque)
                          & (p.df_recup['Variable'] == var)]
        if len(fila) == 0:
            estilo_ax(ax, titulo="Sin datos para esa combinación")
            self.canvas_rec.draw()
            return
        f = fila.iloc[0]
        mu, banda = float(f['Basal_media']), float(f['Banda_tolerancia'])
        v_ini = float(f['Valor_inicial']) if not pd.isna(f['Valor_inicial']) else np.nan
        banda_ini = (float(f['Banda_valor_inicial'])
                     if not pd.isna(f['Banda_valor_inicial']) else np.nan)
        por_latido = (self.cb_rec_eje.currentIndex() == 0) and bloque != 'EDA'
        t_ini_c = float(f['Inicio_Insp_s'])
        t_pico_c = float(f['Pico_Insp_s'])
        t_fin_c = float(f['Fin_Esp_s'])

        d = None
        if p.df_recup_lat is not None:
            d = p.df_recup_lat[(p.df_recup_lat['N_Respiracion'] == n_resp)
                               & (p.df_recup_lat['Bloque'] == bloque)
                               & (p.df_recup_lat['Variable'] == var)].sort_values('Tiempo_s')

        # --- conversión de tiempo absoluto a la coordenada X del eje elegido ---
        tb = nb = None
        if d is not None and len(d) > 1:
            tb = d['Tiempo_s'].values.astype(float)
            nb = pd.to_numeric(d['N_Latido_rel_Pico_Insp'], errors='coerce').values
            ok_b = ~np.isnan(nb)
            tb, nb = tb[ok_b], nb[ok_b]

        def x_de(t_abs):
            """Coordenada X de un instante absoluto, en latidos o en segundos."""
            if t_abs is None or (isinstance(t_abs, float) and np.isnan(t_abs)):
                return np.nan
            if por_latido:
                if tb is None or len(tb) < 2:
                    return np.nan
                return float(np.interp(float(t_abs), tb, nb))
            return float(t_abs) - t_pico_c      # 0 = pico inspiratorio

        estilo_ax(ax, titulo=f"Recuperación de {var} — respiración {n_resp}",
                  xlabel=("Nº de latido respecto del pico inspiratorio" if por_latido
                          else "Tiempo respecto del pico inspiratorio (s)"),
                  ylabel=var)

        # --- fases respiratorias sombreadas ---
        x_ini, x_pico, x_fin = x_de(t_ini_c), 0.0 if not por_latido else x_de(t_pico_c), x_de(t_fin_c)
        if not (np.isnan(x_ini) or np.isnan(x_pico)):
            ax.axvspan(x_ini, x_pico, color=C['insp'], alpha=0.09, lw=0, zorder=0)
        if not (np.isnan(x_pico) or np.isnan(x_fin)):
            ax.axvspan(x_pico, x_fin, color=C['esp'], alpha=0.09, lw=0, zorder=0)

        # --- bandas horizontales de referencia ---
        if not (np.isnan(mu) or np.isnan(banda)):
            ax.axhspan(mu - banda, mu + banda, color=C['green'], alpha=0.10,
                       label=f"Basal ±{self.sp_rec_umb.value():g} %")
            ax.axhline(mu, color=C['green'], lw=1.5, label=f"Basal = {mu:.3f}")
        else:
            ax.plot([], [], ' ', label='Sin latidos basales')
        if not (np.isnan(v_ini) or np.isnan(banda_ini)):
            ax.axhspan(v_ini - banda_ini, v_ini + banda_ini, color=C['peach'],
                       alpha=0.10)
            ax.axhline(v_ini, color=C['peach'], lw=1.5, ls='-.',
                       label=f"Valor de arranque = {v_ini:.3f}")
        if not pd.isna(f['Extremo_durante']):
            ax.axhline(float(f['Extremo_durante']), color=C['red'], ls=':', lw=1.1,
                       alpha=0.8, label=f"Extremo = {float(f['Extremo_durante']):.3f}")

        # --- puntos latido a latido ---
        if d is not None and len(d):
            x = ([x_de(t) for t in d['Tiempo_s'].values] if not por_latido
                 else d['N_Latido_rel_Pico_Insp'].values)
            ax.plot(x, d['Valor'], '-', color=C['overlay'], lw=1.0, zorder=1)
            colores = {'Basal (pre-inspiración)': C['teal'], 'Inspiración': C['blue'],
                       'Retención inspiratoria': C['ret'],
                       'Espiración': C['esp'], 'Retención espiratoria': C['pink'],
                       'Post-espiración': C['mauve']}
            for mom, col in colores.items():
                sub = d[d['Momento'] == mom]
                if len(sub):
                    xs = ([x_de(t) for t in sub['Tiempo_s'].values] if not por_latido
                          else sub['N_Latido_rel_Pico_Insp'].values)
                    ax.plot(xs, sub['Valor'], 'o', color=col, ms=7, ls='none',
                            label=mom, zorder=3)
            for _, fl in d.iterrows():
                if fl['Es_valor_inicial'] == 'Sí' or fl['Es_extremo'] == 'Sí':
                    xa = (fl['N_Latido_rel_Pico_Insp'] if por_latido
                          else x_de(fl['Tiempo_s']))
                    if not pd.isna(xa):
                        eti = (f"{int(fl['N_Latido_rel_Pico_Insp'])}"
                               if not pd.isna(fl['N_Latido_rel_Pico_Insp'])
                               else ('arranque' if fl['Es_valor_inicial'] == 'Sí'
                                     else 'extremo'))
                        ax.annotate(eti, (xa, fl['Valor']), textcoords='offset points',
                                    xytext=(0, 11), ha='center', fontsize=9,
                                    color=C['text'], fontweight='bold', zorder=4)

        # --- marcas respiratorias: siempre las tres, en los dos ejes ---
        for xv, col, ls, lw, eti in [
                (x_ini, C['teal'], '--', 1.3, 'Inicio de inspiración'),
                (x_pico, C['red'], '--', 2.0, 'Pico inspiratorio (0)'),
                (x_fin, C['maroon'], '--', 1.6, 'Fin de espiración')]:
            if not (xv is None or (isinstance(xv, float) and np.isnan(xv))):
                ax.axvline(xv, color=col, ls=ls, lw=lw, alpha=0.85, zorder=2, label=eti)
        if not (isinstance(x_pico, float) and np.isnan(x_pico)):
            ax.annotate("▼ PICO", xy=(x_pico, 0.985),
                        xycoords=('data', 'axes fraction'), ha='center', va='top',
                        fontsize=9, fontweight='bold', color=C['red'], zorder=5)

        # --- marcas del análisis de recuperación ---
        x_arr = (float(f['N_Latido_inicial']) if por_latido
                 and not pd.isna(f['N_Latido_inicial']) else x_de(f['Tiempo_inicial_s']))
        if not (isinstance(x_arr, float) and np.isnan(x_arr)):
            ax.axvline(x_arr, color=C['peach'], ls=':', lw=1.4, zorder=2)
        x_ext = (float(f['N_Latido_extremo']) if por_latido
                 and not pd.isna(f['N_Latido_extremo']) else x_de(f['Tiempo_extremo_s']))
        if not (isinstance(x_ext, float) and np.isnan(x_ext)):
            ax.axvline(x_ext, color=C['red'], ls=':', lw=1.4, zorder=2)
        if not pd.isna(f['Tiempo_vuelta_al_inicial_s']):
            x_v = (float(f['N_Latido_vuelta_al_inicial']) if por_latido
                   and not pd.isna(f['N_Latido_vuelta_al_inicial'])
                   else x_de(f['Tiempo_vuelta_al_inicial_s']))
            lat = f['Latidos_hasta_valor_inicial']
            if not (isinstance(x_v, float) and np.isnan(x_v)):
                ax.axvline(x_v, color=C['mauve'], lw=2.0, zorder=2,
                           label=("Vuelve al valor de arranque"
                                  + (f" ({int(lat)} latidos)" if not pd.isna(lat) else "")))
        if not pd.isna(f['T_recuperacion_s']):
            x_r = x_de(t_fin_c + float(f['T_recuperacion_s']))
            if not (isinstance(x_r, float) and np.isnan(x_r)):
                ax.axvline(x_r, color=C['green'], lw=1.8, ls='-', alpha=0.8, zorder=2,
                           label=f"Vuelta a la basal ({float(f['T_recuperacion_s']):.2f} s)")

        # ---------- respiración muestreada en cada latido ----------
        if (self.chk_rec_resp.isChecked() and p.resp is not None
                and d is not None and len(d) > 1):
            try:
                dd = d.sort_values('Tiempo_s')
                if 'Valor_Respiracion' in dd.columns:
                    y_r = pd.to_numeric(dd['Valor_Respiracion'],
                                        errors='coerce').values
                else:
                    y_r = np.array([float(p.resp[int(np.clip(_idx(tk, p.fs), 0,
                                                             len(p.resp) - 1))])
                                    for tk in dd['Tiempo_s'].values])
                x_r = (dd['N_Latido_rel_Pico_Insp'].values if por_latido
                       else np.array([x_de(t) for t in dd['Tiempo_s'].values]))
                ok_r = ~(pd.isna(x_r) | np.isnan(y_r))
                x_r, y_r = np.asarray(x_r)[ok_r].astype(float), y_r[ok_r]
                if len(x_r) > 1:
                    bg = ax.twinx()
                    self._ax_rec_bg = bg
                    bg.plot(x_r, y_r, 'o-', color=C['blue'], lw=1.6, ms=4,
                            alpha=0.55, zorder=0)
                    bg.fill_between(x_r, y_r, float(np.min(y_r)),
                                    color=C['blue'], alpha=0.10, zorder=0)
                    bg.set_ylabel("Respiración (valor en cada latido)",
                                  color=C['blue'], fontsize=9)
                    bg.tick_params(axis='y', colors=C['blue'], labelsize=8)
                    for sp in bg.spines.values():
                        sp.set_color(C['surface'])
                    rango = float(np.ptp(y_r)) or 1.0
                    bg.set_ylim(float(np.min(y_r)) - 0.15 * rango,
                                float(np.max(y_r)) + 0.60 * rango)
                    bg.set_xlim(ax.get_xlim())
                    ax.set_zorder(bg.get_zorder() + 1)
                    ax.patch.set_visible(False)
                    ax.plot([], [], 'o-', color=C['blue'], lw=1.6, ms=4, alpha=0.55,
                            label='Respiración (eje derecho)')
            except Exception:
                pass

        # ---------- autoescala vertical sobre los datos, no sobre las bandas ----------
        try:
            vals = []
            if d is not None and len(d):
                vals += list(pd.to_numeric(d['Valor'], errors='coerce').dropna())
            for extra in (mu, v_ini, float(f['Extremo_durante'])):
                if extra is not None and not np.isnan(extra):
                    vals.append(float(extra))
            if vals:
                lo, hi = float(np.min(vals)), float(np.max(vals))
                margen = (hi - lo) * 0.12 if hi > lo else (abs(hi) * 0.05 or 1.0)
                ax.set_ylim(lo - margen, hi + margen)
        except Exception:
            pass

        ax.legend(fontsize=6.5, loc='best', ncol=3, framealpha=0.88,
                  borderpad=0.4, labelspacing=0.3, columnspacing=1.0)
        self.canvas_rec.draw()

    # =================================================================
    # PESTAÑA: LOTE
    # =================================================================
    def _tab_lote(self):
        w = QWidget(); v = QVBoxLayout(w)
        h = QHBoxLayout()
        info = QLabel("Doble clic en una fila para abrir ese archivo y corregirlo con "
                      "todas las herramientas del programa. Lo que corrijas se guarda "
                      "al cambiar de archivo.")
        info.setObjectName('sub'); info.setWordWrap(True)
        h.addWidget(info)
        b = QPushButton("🔄 Actualizar"); b.clicked.connect(self._refrescar_tabla_lote)
        h.addWidget(b)
        v.addLayout(h)
        self.tabla_lote = QTableWidget()
        self.tabla_lote.setAlternatingRowColors(True)
        self.tabla_lote.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.tabla_lote.doubleClicked.connect(
            lambda idx: self.cb_lote.setCurrentIndex(idx.row()))
        v.addWidget(self.tabla_lote)
        return w

    def _refrescar_tabla_lote(self):
        if not self.lote:
            llenar_tabla(self.tabla_lote, None)
            return
        filas = []
        for i, f in enumerate(self.lote['archivos']):
            r = self.lote['resultados'].get(f, {})
            def _n(clave):
                d = r.get(clave)
                return len(d) if d is not None else 0
            filas.append({
                'N': i + 1,
                'Archivo': Path(f).name,
                'Estado': ('Procesado' if len(r) > 0 else
                           ('Abierto' if f in self.lote['estados'] else 'Pendiente')),
                'Revisado': 'Sí' if f in self.lote['revisados'] else 'No',
                'Respiraciones': _n('Respiracion'),
                'Latidos': _n('ECG_Latidos'),
                'Ondas_Pulso': _n('Pulso_Ondas'),
                'SCR': _n('EDA_SCR'),
                'Recuperacion': _n('Recuperacion'),
            })
        llenar_tabla(self.tabla_lote, pd.DataFrame(filas))

    # =================================================================
    # PESTAÑA: TABLAS
    # =================================================================
    def _tab_tablas(self):
        w = QWidget(); v = QVBoxLayout(w)
        h = QHBoxLayout()
        h.addWidget(QLabel("Tabla:"))
        self.cb_tabla = QComboBox()
        self.cb_tabla.addItems(['Resumen', 'Respiración', 'ECG', 'Pulso',
                                'Intervalos sistólicos', 'SCL por evento',
                                'SCL por ciclo', 'SCR',
                                'Recuperación', 'Recuperación latidos × variables',
                                'Recuperación basales', 'Recuperación latido a latido',
                                'Latencias SCL (señal continua)',
                                'Protocolo', 'Mesetas / pausas',
                                'Marcas respiratorias'])
        self.cb_tabla.currentIndexChanged.connect(self._mostrar_tabla)
        h.addWidget(self.cb_tabla)
        b = QPushButton("🔄 Actualizar"); b.clicked.connect(self._mostrar_tabla)
        h.addWidget(b)
        b2 = QPushButton("💾 Guardar esta tabla como CSV")
        b2.clicked.connect(self._guardar_csv)
        h.addWidget(b2)
        h.addStretch()
        self.lb_tabla = QLabel("—"); self.lb_tabla.setObjectName('sub')
        h.addWidget(self.lb_tabla)
        v.addLayout(h)
        self.tabla_gen = QTableWidget(); self.tabla_gen.setAlternatingRowColors(True)
        self.tabla_gen.setSelectionBehavior(QAbstractItemView.SelectRows)
        v.addWidget(self.tabla_gen)
        return w

    def _cambiar_pestana(self, i):
        """Al entrar en «Tablas» se refresca sola con lo que haya calculado."""
        try:
            if self.tabs.tabText(i).endswith("Tablas"):
                self._mostrar_tabla()
        except Exception:
            pass

    def _df_actual(self):
        """Tabla seleccionada. Se construye solo la pedida, no todas."""
        p = self.proc
        n = self.cb_tabla.currentText()
        fuentes = {
            'Resumen': lambda: p.tabla_resumen(),
            'Respiración': lambda: p.df_resp,
            'ECG': lambda: p.df_ecg,
            'Pulso': lambda: p.df_pulso,
            'Intervalos sistólicos': lambda: p.df_sist,
            'SCL por evento': lambda: p.df_scl,
            'SCL por ciclo': lambda: p.scl_por_ciclo(),
            'SCR': lambda: p.df_scr,
            'Recuperación': lambda: p.df_recup,
            'Recuperación latidos × variables': lambda: p.tabla_recuperacion_ancha(),
            'Recuperación basales': lambda: p.tabla_recuperacion_basal(),
            'Recuperación latido a latido': lambda: p.df_recup_lat,
            'Latencias SCL (señal continua)': lambda: p.df_lat_scl,
            'Protocolo': lambda: p.df_protocolo(),
            'Mesetas / pausas': lambda: p.df_retenciones(),
            'Marcas respiratorias': lambda: p.df_marcas(),
        }
        fn = fuentes.get(n)
        return fn() if fn is not None else None

    PISTAS_TABLA = {
        'Respiración': "marca o detecta valle, pico y fin de espiración",
        'ECG': "detecta las ondas R",
        'Pulso': "detecta los picos de pulso",
        'Intervalos sistólicos': "hacen falta ECG y pulso analizados",
        'SCL por evento': "hace falta la señal de EDA asignada",
        'SCL por ciclo': "hacen falta EDA y al menos un ciclo respiratorio",
        'SCR': "pulsa «Detectar SCR automáticos» o márcalos a mano",
        'Recuperación': "pulsa «Calcular recuperación»",
        'Recuperación latidos × variables': "pulsa «Calcular recuperación»",
        'Recuperación basales': "pulsa «Calcular recuperación»",
        'Recuperación latido a latido': "pulsa «Calcular recuperación»",
        'Latencias SCL (señal continua)': "pulsa «Calcular recuperación» (hace falta la EDA)",
        'Protocolo': "solo se llena si configuras un protocolo respiratorio",
        'Mesetas / pausas': "solo se llena si hay retenciones o pausas marcadas",
        'Marcas respiratorias': "marca o detecta las fases respiratorias",
    }

    def _mostrar_tabla(self):
        nombre = self.cb_tabla.currentText()
        try:
            df = self._df_actual()
        except Exception as e:
            llenar_tabla(self.tabla_gen, None)
            self.lb_tabla.setText(f"Error al construir «{nombre}»: {e}")
            return
        llenar_tabla(self.tabla_gen, df)
        if df is not None and len(df):
            self.lb_tabla.setText(f"«{nombre}»: {len(df)} filas × "
                                  f"{len(df.columns)} columnas")
        else:
            pista = self.PISTAS_TABLA.get(nombre, "calcula las métricas primero")
            self.lb_tabla.setText(f"«{nombre}» está vacía — {pista}")

    def _guardar_csv(self):
        df = self._df_actual()
        if df is None:
            QMessageBox.information(self, "Sin datos", "Esta tabla aún no tiene datos.")
            return
        ruta, _ = QFileDialog.getSaveFileName(
            self, "Guardar CSV", f"{self.cb_tabla.currentText()}.csv", "CSV (*.csv)")
        if ruta:
            df.to_csv(ruta, index=False, sep=';', decimal=',', encoding='utf-8-sig')
            self._estado(f"Guardado: {Path(ruta).name}")

    # =================================================================
    # ACCIONES
    # =================================================================
    def _estado(self, msg):
        self.status.showMessage(str(msg), 12000)

    def _cargar(self):
        ruta, _ = QFileDialog.getOpenFileName(
            self, "Seleccionar archivo de señales", "",
            "Señales (*.txt *.csv *.dat *.asc *.tsv *.xlsx *.xls *.xlsm);;Todos (*.*)")
        if not ruta:
            return
        dlg = CargaDialog(ruta, self)
        if dlg.exec_() != QDialog.Accepted:
            return
        r = dlg.resultado()
        ok, msg = self.proc.cargar_senales(r['data'], r['headers'], r['cols'],
                                           r['fs'], ruta,
                                           r.get('t_ini'), r.get('t_fin'))
        if not ok:
            QMessageBox.critical(self, "Error", msg)
            return
        self.lb_archivo.setText(f"<b>{Path(ruta).name}</b><br>{msg}")
        self.lb_rango.setText(f"Intervalo: {self.proc.texto_rango}")
        self.lb_proto.setText("Sin protocolo")
        self._ver_segmento()
        self.lb_calc.setText("—")
        self._sugerir_parametros()
        reiniciar_zoom()
        self._redibujar_todo()
        self._estado(msg)

    def _configurar_rango(self):
        p = self.proc
        if p.tiempo is None:
            QMessageBox.warning(self, "Sin datos", "Carga primero un archivo.")
            return
        hay_marcas = bool(len(p.r_peaks) or len(p.p1_picos))
        dlg = RangoDialog(p.duracion, p.t_ini, p.t_fin, aviso=hay_marcas, parent=self)
        if dlg.exec_() != QDialog.Accepted:
            return
        t_ini, t_fin = dlg.resultado()
        ok, msg = p.fijar_rango(t_ini, t_fin)
        if not ok:
            QMessageBox.warning(self, "Intervalo", msg)
            return
        self.lb_rango.setText(f"Intervalo: {p.texto_rango}")
        self._sugerir_parametros()
        self._estado(msg + " — vuelve a pulsar «Calcular todas las métricas»")
        self._ver_segmento()
        self._redibujar_todo()

    # =================================================================
    # LOTE DE ARCHIVOS
    # =================================================================
    def _cargar_lote(self):
        rutas, _ = QFileDialog.getOpenFileNames(
            self, "Seleccionar archivos del lote", "",
            "Señales (*.txt *.csv *.dat *.asc *.tsv *.xlsx *.xls *.xlsm);;Todos (*.*)")
        if not rutas:
            return
        dlg = CargaDialog(rutas[0], self)
        dlg.setWindowTitle(f"Configurar {len(rutas)} archivos — formato del primero")
        if dlg.exec_() != QDialog.Accepted:
            return
        cfg = dlg.resultado()
        self.lote = {
            'archivos': list(rutas),
            'cfg': {k: cfg[k] for k in ('fs', 'cols', 't_ini', 't_fin',
                                        'delim', 'modo_encabezado', 'skip')},
            'estados': {}, 'resultados': {}, 'revisados': set(), 'actual': None,
        }
        self._cargando_lote = True
        self.cb_lote.clear()
        self.cb_lote.addItems([f"{i+1}. {Path(r).name}" for i, r in enumerate(rutas)])
        self._cargando_lote = False
        self.cb_lote.setCurrentIndex(0)
        self._abrir_archivo_lote(0)
        self._refrescar_tabla_lote()

    # ------------------------------------------------- sesión del lote
    def _sesion_a_dict(self):
        return {
            'programa': APP_NOMBRE, 'version': APP_VERSION,
            'fecha': pd.Timestamp.now().strftime('%Y-%m-%d %H:%M:%S'),
            'archivos': list(self.lote['archivos']),
            'cfg': _limpiar_json(self.lote['cfg']),
            'revisados': list(self.lote['revisados']),
            'actual': self.lote.get('actual'),
            'estados': {ruta: _limpiar_json(est)
                        for ruta, est in self.lote['estados'].items()},
        }

    def _escribir_sesion(self, ruta):
        with open(ruta, 'w', encoding='utf-8') as fh:
            json.dump(self._sesion_a_dict(), fh, ensure_ascii=False, indent=1)
        return ruta

    def _respaldo_lote(self):
        """Copia de seguridad automática; devuelve la ruta escrita."""
        if not self.lote:
            return "(sin lote)"
        candidatas = []
        try:
            candidatas.append(str(Path(self.lote['archivos'][0]).parent /
                                  "_EVOCADO_lote_autoguardado.json"))
        except Exception:
            pass
        candidatas.append("/tmp/evocado_lote_autoguardado.json")
        for ruta in candidatas:
            try:
                self._escribir_sesion(ruta)
                self.lb_autoguardado.setText(f"Autoguardado: {ruta}")
                return ruta
            except Exception:
                continue
        return "(no se pudo escribir la copia)"

    def _guardar_sesion_lote(self):
        if not self.lote:
            QMessageBox.warning(self, "Sin lote", "Carga primero varios archivos.")
            return
        self._guardar_estado_actual()
        base = Path(self.lote['archivos'][0]).parent / "sesion_lote_EVOCADO.json"
        ruta, _ = QFileDialog.getSaveFileName(self, "Guardar sesión del lote",
                                              str(base), "Sesión (*.json)")
        if not ruta:
            return
        try:
            self._escribir_sesion(ruta)
            QMessageBox.information(
                self, "Sesión guardada",
                f"{Path(ruta).name}\n{len(self.lote['archivos'])} archivos · "
                f"{len(self.lote['estados'])} con correcciones guardadas")
            self._estado(f"Sesión guardada: {Path(ruta).name}")
        except Exception as e:
            QMessageBox.critical(self, "Error", f"{type(e).__name__}: {e}")

    def _abrir_sesion_lote(self):
        ruta, _ = QFileDialog.getOpenFileName(self, "Abrir sesión del lote", "",
                                              "Sesión (*.json);;Todos (*.*)")
        if not ruta:
            return
        try:
            with open(ruta, 'r', encoding='utf-8') as fh:
                dat = json.load(fh)
            archivos = [a for a in dat['archivos'] if Path(a).exists()]
            faltan = [a for a in dat['archivos'] if not Path(a).exists()]
            if not archivos:
                QMessageBox.critical(self, "Sesión", "Ninguno de los archivos existe "
                                                     "ya en esas rutas.")
                return
            self.lote = {
                'archivos': archivos,
                'cfg': _restaurar_json(dat['cfg']),
                'estados': {r: _restaurar_json(e)
                            for r, e in dat.get('estados', {}).items()
                            if r in archivos},
                'resultados': {},
                'revisados': set(r for r in dat.get('revisados', []) if r in archivos),
                'actual': None,
            }
            self._cargando_lote = True
            self.cb_lote.clear()
            self.cb_lote.addItems([f"{i+1}. {Path(r).name}"
                                   for i, r in enumerate(archivos)])
            self._cargando_lote = False
            self._abrir_archivo_lote(0)
            self._refrescar_tabla_lote()
            msg = (f"Sesión restaurada: {len(archivos)} archivos, "
                   f"{len(self.lote['estados'])} con correcciones")
            if faltan:
                msg += f"\n\nNo se encontraron {len(faltan)} archivos:\n- " + \
                       "\n- ".join(Path(x).name for x in faltan[:10])
            QMessageBox.information(self, "Sesión", msg)
            self._estado(msg.splitlines()[0])
        except Exception as e:
            QMessageBox.critical(self, "Error al abrir la sesión",
                                 f"{type(e).__name__}: {e}")

    def _cambiar_archivo_lote(self, i):
        if self._cargando_lote or not self.lote or i < 0:
            return
        self._abrir_archivo_lote(i)

    def _mover_lote(self, d):
        if not self.lote:
            return
        n = len(self.lote['archivos'])
        self.cb_lote.setCurrentIndex(int(np.clip(self.cb_lote.currentIndex() + d, 0, n - 1)))

    def _guardar_estado_actual(self):
        """Guarda marcas, correcciones y tablas del archivo que se está dejando."""
        if not self.lote or self.lote['actual'] is None:
            return
        f = self.lote['archivos'][self.lote['actual']]
        self.lote['estados'][f] = self.proc.snapshot()
        res = {k: v for k, v in self.proc.resultados().items() if v is not None}
        if res:
            self.lote['resultados'][f] = res
        try:                       # copia de seguridad silenciosa
            self._respaldo_lote()
        except Exception:
            pass

    def _abrir_archivo_lote(self, i, auto=True):
        if not self.lote:
            return False, "Sin lote"
        self._guardar_estado_actual()
        ruta = self.lote['archivos'][i]
        c = self.lote['cfg']
        ok, data, headers, msg = cargar_archivo(
            ruta, delim=c['delim'], modo_encabezado=c['modo_encabezado'],
            filas_omitir=c['skip'])
        if not ok:
            self._estado(f"No se pudo leer {Path(ruta).name}: {msg}")
            return False, msg
        ok, msg = self.proc.cargar_senales(data, headers, c['cols'], c['fs'], ruta,
                                           c.get('t_ini'), c.get('t_fin'))
        self.lote['actual'] = i
        self._cargando_lote = True
        self.cb_lote.setCurrentIndex(i)
        self.chk_revisado.setChecked(ruta in self.lote['revisados'])
        self._cargando_lote = False

        estado = self.lote['estados'].get(ruta)
        if estado:
            self.proc.restaurar_snapshot(estado)
            self._sincronizar_ventanas()
            # se recalculan todas las métricas sobre las marcas restauradas:
            # respiración, ECG, pulso, sistólicos, EDA y recuperación
            try:
                self._calcular_todo_interno()
            except Exception as e:
                self._estado(f"Aviso al recalcular {Path(ruta).name}: {e}")
            nota = "correcciones recuperadas"
        else:
            self._sugerir_parametros()
            if auto:
                try:
                    self._calcular_todo_interno()
                except Exception as e:
                    self._estado(f"Aviso en {Path(ruta).name}: {e}")
            nota = "detección automática"

        self.lb_archivo.setText(f"<b>{Path(ruta).name}</b><br>{msg}")
        self.lb_rango.setText(f"Intervalo: {self.proc.texto_rango}")
        self.lb_lote.setText(f"Archivo {i+1} de {len(self.lote['archivos'])} · {nota} · "
                             f"revisados: {len(self.lote['revisados'])}")
        self._ver_segmento()
        reiniciar_zoom()
        self._redibujar_todo()
        self._mostrar_tabla()
        return True, nota

    def _marcar_revisado(self):
        if self._cargando_lote or not self.lote or self.lote['actual'] is None:
            return
        f = self.lote['archivos'][self.lote['actual']]
        if self.chk_revisado.isChecked():
            self.lote['revisados'].add(f)
        else:
            self.lote['revisados'].discard(f)
        self.lb_lote.setText(f"Archivo {self.lote['actual']+1} de "
                             f"{len(self.lote['archivos'])} · revisados: "
                             f"{len(self.lote['revisados'])}")
        self._refrescar_tabla_lote()

    def _procesar_lote(self):
        if not self.lote:
            QMessageBox.warning(self, "Sin lote", "Carga primero varios archivos.")
            return
        n = len(self.lote['archivos'])
        self.pb_lote.setVisible(True); self.pb_lote.setMaximum(n)
        actual = self.lote['actual']
        errores = []
        for i in range(n):
            self.pb_lote.setValue(i)
            self._estado(f"Procesando {i+1}/{n}: {Path(self.lote['archivos'][i]).name}")
            QApplication.processEvents()
            try:
                ok, _ = self._abrir_archivo_lote(i, auto=True)
                if not ok:
                    errores.append(Path(self.lote['archivos'][i]).name)
                    continue
                if self.proc.df_resp is not None:
                    self._calcular_recuperacion()
                self._guardar_estado_actual()
            except Exception as e:
                errores.append(f"{Path(self.lote['archivos'][i]).name}: {e}")
        self.pb_lote.setValue(n)
        self.pb_lote.setVisible(False)
        if actual is not None:
            self._abrir_archivo_lote(actual)
        self._refrescar_tabla_lote()
        respaldo = self._respaldo_lote()
        proc_ok = len(self.lote['resultados'])
        txt = (f"Lote procesado: {proc_ok}/{n} archivos con resultados"
               f"\nCopia de seguridad automática en:\n{respaldo}")
        if errores:
            txt += f"\n\nCon problemas:\n- " + "\n- ".join(errores[:12])
        QMessageBox.information(self, "Lote", txt)
        self._estado(txt.splitlines()[0])

    def _exportar_lote(self):
        if not self.lote or not self.lote['resultados']:
            QMessageBox.warning(self, "Sin resultados",
                                "Pulsa antes «Procesar todo el lote».")
            return
        self._guardar_estado_actual()
        ruta, _ = QFileDialog.getSaveFileName(
            self, "Guardar resultados del lote", "LOTE_EVOCADO_INTEGRAL.xlsx",
            "Excel (*.xlsx)")
        if not ruta:
            return
        try:
            combinado = {}
            for archivo in self.lote['archivos']:
                res = self.lote['resultados'].get(archivo)
                if not res:
                    continue
                for hoja, df in res.items():
                    if df is None or len(df) == 0:
                        continue
                    d = df.copy()
                    d.insert(0, 'Archivo', Path(archivo).stem)
                    combinado.setdefault(hoja, []).append(d)

            def _n_filas(archivo, hoja):
                d = self.lote['resultados'].get(archivo, {}).get(hoja)
                return 0 if d is None else int(len(d))

            indice = pd.DataFrame([{
                'Archivo': Path(f).stem,
                'Ruta': f,
                'Revisado': 'Sí' if f in self.lote['revisados'] else 'No',
                'Procesado': 'Sí' if f in self.lote['resultados'] else 'No',
                'Respiraciones': _n_filas(f, 'Respiracion'),
                'Latidos': _n_filas(f, 'ECG_Latidos'),
                'Ondas_Pulso': _n_filas(f, 'Pulso_Ondas'),
                'Recuperacion': _n_filas(f, 'Recuperacion'),
            } for f in self.lote['archivos']])

            with pd.ExcelWriter(ruta, engine='openpyxl') as xl:
                indice.to_excel(xl, sheet_name='Indice_Archivos', index=False)
                pd.DataFrame([
                    {'Parámetro': 'Programa', 'Valor': f"{APP_NOMBRE} v{APP_VERSION}"},
                    {'Parámetro': 'Archivos en el lote',
                     'Valor': len(self.lote['archivos'])},
                    {'Parámetro': 'Frecuencia de muestreo (Hz)',
                     'Valor': self.lote['cfg']['fs']},
                    {'Parámetro': 'Intervalo aplicado',
                     'Valor': (f"{self.lote['cfg']['t_ini']} – "
                               f"{self.lote['cfg']['t_fin']} s"
                               if self.lote['cfg'].get('t_ini') is not None
                               else 'Todo el registro')},
                    {'Parámetro': 'Fecha',
                     'Valor': pd.Timestamp.now().strftime('%Y-%m-%d %H:%M:%S')},
                ]).to_excel(xl, sheet_name='Parametros', index=False)
                for hoja, lista in combinado.items():
                    pd.concat(lista, ignore_index=True).to_excel(
                        xl, sheet_name=hoja[:31], index=False)
            IntegralProcessor._formatear_excel(ruta)
            n = len(combinado) + 2
            QMessageBox.information(self, "Lote exportado",
                                    f"{Path(ruta).name}\n{n} hojas · "
                                    f"{len(self.lote['resultados'])} archivos")
            self._estado(f"Lote exportado: {Path(ruta).name}")
        except Exception as e:
            detalle = traceback.format_exc(limit=6)
            respaldo = self._respaldo_lote()
            QMessageBox.critical(
                self, "Error al exportar el lote",
                f"{type(e).__name__}: {e}\n\n"
                f"No se ha perdido nada: el lote sigue cargado en el programa y se "
                f"guardó una copia de seguridad en\n{respaldo}\n\n{detalle}")

    def _sugerir_parametros(self):
        """Ajusta prominencias y ventanas por defecto a la escala de cada señal."""
        p = self.proc
        # Las ventanas de derivada están en MUESTRAS: se reescalan con la fs
        # para que representen siempre la misma duración física.
        def impar(v, minimo=3):
            v = max(minimo, int(round(v)))
            return v if v % 2 == 1 else v + 1
        self.sp_p_vd.setValue(impar(51 * p.fs / 1000.0, 5))   # ≈ 51 ms
        self.sp_e_vd.setValue(impar(9 * p.fs / 1000.0, 5))    # ≈ 9 ms
        self.sp_r_vd.setValue(impar(11 * p.fs / 1000.0, 5))   # ≈ 11 ms
        self._sincronizar_ventanas()
        # Las escalas se calculan SOLO dentro del intervalo de análisis, para que
        # un tramo con artefactos fuera del intervalo no infle los umbrales.
        def escala(y):
            seg = y[p.i_ini:p.i_fin + 1]
            if len(seg) < 3:
                seg = y
            lo, hi = np.percentile(seg, [1, 99])
            return float(hi - lo)
        if p.ecg is not None:
            self.sp_e_prom.setValue(round(escala(p.ecg) * 0.30, 4))
        if p.pulso is not None:
            self.sp_p_prom.setValue(round(escala(p.pulso) * 0.20, 4))
        if p.resp is not None:
            self.sp_r_pp.setValue(round(escala(p.resp) * 0.15, 4))
            self.sp_r_pv.setValue(round(escala(p.resp) * 0.15, 4))
        if p.eda is not None:
            self.sp_scr_um.setValue(max(0.001, round(escala(p.eda) * 0.02, 4)))

    def _aplicar_filtro(self):
        n = self.cb_filtro_senal.currentText()
        low = self.sp_hp.value() or None
        high = self.sp_lp.value() or None
        ok, msg = self.proc.filtrar(n, low, high)
        self._estado(msg)
        self._redibujar_todo()

    def _restaurar_filtro(self):
        n = self.cb_filtro_senal.currentText()
        self.proc.restaurar(n)
        self._estado(f"{n.upper()} restaurada a su versión original")
        self._redibujar_todo()

    # ------------------------------------------------------- respiración
    def _sincronizar_ventanas(self):
        """Lleva al procesador las ventanas de derivada elegidas en el panel."""
        def impar(v):
            v = int(v)
            return v if v % 2 == 1 else v + 1
        self.proc.vent_deriv['ecg'] = impar(self.sp_e_vd.value())
        self.proc.vent_deriv['pulso'] = impar(self.sp_p_vd.value())
        self.proc.vent_deriv['resp'] = impar(self.sp_r_vd.value())

    def _detectar_resp(self):
        self._sincronizar_ventanas()
        ok, msg = self.proc.detectar_resp(self.sp_r_dp.value(), self.sp_r_dv.value(),
                                          self.sp_r_pp.value(), self.sp_r_pv.value(),
                                          refinar=self.chk_refinar.isChecked(),
                                          modo=self.cb_modo_resp.currentText(),
                                          tol_pct=self.sp_fin_tol.value())
        if ok:
            self.proc.detectar_fin_espiracion(self.sp_fin_tol.value())
        self._estado(msg)
        if ok:
            self._graficar_senales(); self._graficar_resp()

    def _detectar_fin_esp(self):
        ok, msg = self.proc.detectar_fin_espiracion(self.sp_fin_tol.value())
        self._estado(msg)
        self._graficar_senales(); self._graficar_resp()

    def _detectar_retenciones(self):
        self._sincronizar_ventanas()
        ok, msg = self.proc.detectar_pausas(self.sp_ret_dur.value(),
                                            self.sp_ret_umb.value(),
                                            self.cb_bajas.currentText())
        if ok and len(self.proc.resp_valles):
            self.proc.detectar_fin_espiracion(self.sp_fin_tol.value())
        self._estado(msg)
        self._graficar_senales(); self._graficar_resp()

    def _configurar_protocolo(self):
        dlg = ProtocoloDialog(self.proc.protocolo, self.proc.duracion, self)
        if dlg.exec_() != QDialog.Accepted:
            return
        ok, msg = self.proc.aplicar_protocolo(dlg.resultado())
        self._estado(msg)
        if ok:
            fases = self.proc.protocolo['fases']
            txt = " → ".join(f"{t} {d:g}s" for t, d in fases)
            self.lb_proto.setText(f"<b>Protocolo activo</b><br>{txt}<br>"
                                  f"{len(self.proc.fases_protocolo)} fases desde "
                                  f"{self.proc.protocolo['inicio']:g} s")
        self._redibujar_todo()

    def _marcas_desde_protocolo(self):
        ok, msg = self.proc.sincronizar_protocolo_con_marcas()
        self._estado(msg)
        self._graficar_senales(); self._graficar_resp()

    def _quitar_protocolo(self):
        self.proc.limpiar_protocolo()
        self.lb_proto.setText("Sin protocolo")
        self._estado("Protocolo eliminado")
        self._redibujar_todo()

    # -------------------------------------------------------------- ECG
    def _detectar_r(self):
        self._sincronizar_ventanas()
        ok, msg = self.proc.detectar_r(self.sp_e_dist.value(), self.sp_e_prom.value(),
                                       invertir=self.chk_e_inv.isChecked())
        self._estado(msg)
        if ok:
            self.proc.detectar_qs(self.sp_e_q.value(), self.sp_e_s.value())
            self.sp_latido.setMaximum(max(1, len(self.proc.r_peaks)))
            self._graficar_senales(); self._graficar_ecg()

    def _detectar_qs(self):
        ok, msg = self.proc.detectar_qs(self.sp_e_q.value(), self.sp_e_s.value())
        self._estado(msg)
        self._graficar_senales(); self._graficar_ecg()

    # ------------------------------------------------------------ PULSO
    def _detectar_pulso(self):
        self._sincronizar_ventanas()
        ok, msg = self.proc.detectar_pulso_picos(self.sp_p_dist.value(),
                                                 self.sp_p_prom.value())
        self._estado(msg)
        if ok:
            self.proc.detectar_pulso_onsets(self.sp_p_vent.value(),
                                            self.cb_p_met.currentText())
            self.sp_onda.setMaximum(max(1, len(self.proc.p1_picos)))
            self._graficar_senales(); self._graficar_pulso()

    def _detectar_p0(self):
        self._sincronizar_ventanas()
        ok, msg = self.proc.detectar_pulso_onsets(self.sp_p_vent.value(),
                                                  self.cb_p_met.currentText())
        self._estado(msg)
        self._graficar_senales(); self._graficar_pulso()

    def _detectar_pfin(self):
        ok, msg = self.proc.detectar_pulso_fin()
        self._estado(msg)
        self._graficar_senales(); self._graficar_pulso()

    # -------------------------------------------------------------- EDA
    def _detectar_scr(self):
        ok, msg = self.proc.detectar_scr(self.sp_scr_um.value(), self.sp_scr_dist.value(),
                                         self.sp_scr_suav.value())
        self._estado(msg)
        self._graficar_eda(); self._graficar_senales()

    # ------------------------------------------------------- cálculos
    def _calcular_resp(self):
        self._sincronizar_ventanas()
        df, msg = self.proc.metricas_respiracion()
        self._estado(msg)
        llenar_tabla(self.tabla_resp, df)
        self._graficar_resp()
        return df is not None

    def _calcular_ecg(self):
        self._sincronizar_ventanas()
        df, msg = self.proc.metricas_ecg()
        self._estado(msg)
        llenar_tabla(self.tabla_ecg, df)
        self._graficar_ecg()
        return df is not None

    def _calcular_pulso(self):
        self._sincronizar_ventanas()
        df, msg = self.proc.metricas_pulso()
        self._estado(msg)
        llenar_tabla(self.tabla_pulso, df)
        self._graficar_pulso()
        return df is not None

    def _calcular_sist(self):
        df, msg = self.proc.metricas_sistolicos(self.sp_sist_vent.value())
        self._estado(msg)
        llenar_tabla(self.tabla_sist, df)
        self.lb_sist.setText(msg)
        try:
            self._graficar_sist()
        except Exception as e:
            self._estado(f"Aviso al graficar sistólicos: {e}")
        return df is not None

    def _calcular_eda(self):
        p = self.proc
        df1, m1 = p.metricas_scl(self.sp_scl_vent.value())
        df2, m2 = p.metricas_scr()
        llenar_tabla(self.tabla_scl, df1)
        llenar_tabla(self.tabla_scr, df2)
        llenar_tabla(self.tabla_scl_ciclo, p.scl_por_ciclo())
        self._estado(f"{m1} · {m2}")
        self._graficar_eda()
        return df1 is not None or df2 is not None

    def _calcular_resultante(self):
        fase = self.cb_rs_fase.currentText()
        res, msg = self.proc.calcular_resultante(
            self.cb_rs_senal.currentText(), self.cb_rs_evento.currentText(),
            self.sp_rs_pre.value(), self.sp_rs_post.value(),
            restar_basal=self.chk_rs_basal.isChecked(),
            normalizar=self.chk_rs_norm.isChecked(),
            filtro_fase=None if fase == 'Todas' else fase)
        self._estado(msg)
        if res is None:
            QMessageBox.information(self, "Resultante", msg)
            return
        self._graficar_resultante(res)
        llenar_tabla(self.tabla_rs, self.proc.resultante_a_df(res))
        self.lb_rs.setText(f"Resultantes guardadas: {len(self.proc.resultantes)}  "
                           f"→ se exportarán en hojas independientes")

    def _calcular_todo(self):
        try:
            self._calcular_todo_interno()
        except Exception as e:
            detalle = traceback.format_exc(limit=6)
            QMessageBox.critical(self, "Error durante el cálculo",
                                 f"{type(e).__name__}: {e}\n\n{detalle}")
            self._estado(f"Error: {e}")

    def _calcular_todo_interno(self):
        p = self.proc
        if p.tiempo is None:
            QMessageBox.warning(self, "Sin datos", "Carga primero un archivo.")
            return
        self._sincronizar_ventanas()
        hechos = []
        if p.resp is not None:
            if len(p.resp_valles) == 0:
                self._detectar_resp()
            if self._calcular_resp():
                hechos.append(f"Respiración: {len(p.df_resp)} ciclos")
        if p.ecg is not None:
            if len(p.r_peaks) == 0:
                self._detectar_r()
            if self._calcular_ecg():
                hechos.append(f"ECG: {len(p.df_ecg)} latidos")
        if p.pulso is not None:
            if len(p.p1_picos) == 0:
                self._detectar_pulso()
            if self._calcular_pulso():
                hechos.append(f"Pulso: {len(p.df_pulso)} ondas")
        if p.ecg is not None and p.pulso is not None:
            if self._calcular_sist():
                hechos.append(f"Sistólicos: {len(p.df_sist)} latidos")
        if p.eda is not None:
            if not p.scr_auto and not p.scr_manual:
                self._detectar_scr()
            if self._calcular_eda():
                n_scr = 0 if p.df_scr is None else len(p.df_scr)
                hechos.append(f"EDA: {n_scr} SCR")
        if p.df_resp is not None and (p.df_ecg is not None or p.df_pulso is not None
                                      or p.eda is not None):
            try:
                if self._calcular_recuperacion() and p.df_recup is not None:
                    hechos.append(f"Recuperación: {len(p.df_recup)} variables")
            except Exception as e:
                self._estado(f"Aviso en recuperación: {e}")
        self.lb_calc.setText(" · ".join(hechos) if hechos else "Nada que calcular")
        self._redibujar_todo()
        self._mostrar_tabla()
        self._estado("Métricas calculadas. Revisa las pestañas o exporta a Excel.")

    def _refrescar_todo_lo_visible(self):
        self._redibujar_todo()
        self._mostrar_tabla()

    def _redibujar_todo(self):
        for nombre, fn in [('señales', self._graficar_senales),
                           ('respiración', self._graficar_resp),
                           ('ECG', self._graficar_ecg),
                           ('pulso', self._graficar_pulso),
                           ('EDA', self._graficar_eda),
                           ('sistólicos', self._graficar_sist)]:
            try:
                fn()
            except Exception as e:
                self._estado(f"Aviso al graficar {nombre}: {type(e).__name__}: {e}")

    # --------------------------------------------------------- exportar
    def _exportar(self):
        p = self.proc
        if all(getattr(p, a) is None for a in ('df_resp', 'df_ecg', 'df_pulso',
                                               'df_sist', 'df_scl', 'df_scr')):
            QMessageBox.warning(self, "Sin resultados",
                                "Calcula las métricas antes de exportar.")
            return
        base = Path(p.archivo).stem if p.archivo else "evocado"
        ruta, _ = QFileDialog.getSaveFileName(
            self, "Guardar resultados", f"{base}_EVOCADO_INTEGRAL.xlsx",
            "Excel (*.xlsx)")
        if not ruta:
            return
        self.pb.setVisible(True); self.pb.setValue(0)
        self.export_thread = ExportThread(p, ruta)
        self.export_thread.progreso.connect(
            lambda v, t: (self.pb.setValue(v), self._estado(t)))
        self.export_thread.terminado.connect(self._fin_export)
        self.export_thread.start()

    def _fin_export(self, ok, msg):
        self.pb.setVisible(False)
        if ok:
            QMessageBox.information(self, "Exportación completada", msg)
        else:
            QMessageBox.critical(self, "Error al exportar", msg)
        self._estado(msg)


# =============================================================================
# MAIN
# =============================================================================
def main():
    QApplication.setAttribute(Qt.AA_EnableHighDpiScaling, True)
    QApplication.setAttribute(Qt.AA_UseHighDpiPixmaps, True)
    matplotlib.rcParams['figure.dpi'] = 100
    matplotlib.rcParams['savefig.dpi'] = 150
    app = QApplication(sys.argv)
    app.setStyle('Fusion')
    app.setStyleSheet(STYLESHEET)
    fuente = QFont()
    fuente.setPointSize(11 if sys.platform == 'darwin' else 9)
    app.setFont(fuente)
    win = MainWindow()
    win.show()
    sys.exit(app.exec_())


if __name__ == '__main__':
    main()
