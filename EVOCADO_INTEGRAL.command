#!/bin/bash
# =============================================================================
#  EVOCADO INTEGRAL — Iniciador automático
#  · Verifica Python 3
#  · Crea un entorno virtual en /tmp (evita el error 134 de PyQt5 en iCloud)
#  · Comprueba cada librería y la instala solo si falta
#  · Lanza el programa
# =============================================================================

set -o pipefail

# --- Colores ---
AZUL='\033[1;34m'; VERDE='\033[1;32m'; AMAR='\033[1;33m'; ROJO='\033[1;31m'
GRIS='\033[0;90m'; NEG='\033[0m'

DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
APP="$DIR/evocado_integral.py"
VENV="/tmp/evocado_integral_venv"
LIBS=(numpy scipy pandas matplotlib PyQt5 openpyxl)
IMPORTS=(numpy scipy pandas matplotlib PyQt5 openpyxl)

clear
echo -e "${AZUL}"
echo "  ╔══════════════════════════════════════════════════════════════╗"
echo "  ║              E V O C A D O   I N T E G R A L                 ║"
echo "  ║     Análisis multimodal de señales fisiológicas               ║"
echo "  ╚══════════════════════════════════════════════════════════════╝"
echo -e "${NEG}"
echo -e "${GRIS}  Carpeta: $DIR${NEG}\n"

# -----------------------------------------------------------------------------
# 1. Comprobar el archivo del programa
# -----------------------------------------------------------------------------
if [ ! -f "$APP" ]; then
    echo -e "${ROJO}✗ No se encuentra 'evocado_integral.py' en esta carpeta.${NEG}"
    echo -e "${AMAR}  Coloca el iniciador junto al programa y vuelve a intentarlo.${NEG}"
    echo ""; read -p "Pulsa Enter para cerrar..."
    exit 1
fi

# -----------------------------------------------------------------------------
# 2. Buscar Python 3
# -----------------------------------------------------------------------------
echo -e "${AZUL}▸ Buscando Python 3...${NEG}"
PY=""
for cand in /opt/homebrew/bin/python3 /usr/local/bin/python3 \
            "$(command -v python3.12)" "$(command -v python3.11)" \
            "$(command -v python3)" /usr/bin/python3; do
    if [ -n "$cand" ] && [ -x "$cand" ]; then PY="$cand"; break; fi
done

if [ -z "$PY" ]; then
    echo -e "${ROJO}✗ No se encontró Python 3.${NEG}"
    echo -e "${AMAR}  Instálalo con:  brew install python${NEG}"
    echo -e "${AMAR}  o descárgalo de https://www.python.org/downloads/${NEG}"
    echo ""; read -p "Pulsa Enter para cerrar..."
    exit 1
fi
echo -e "${VERDE}  ✓ $PY  ($("$PY" -V 2>&1))${NEG}"

# -----------------------------------------------------------------------------
# 3. Entorno virtual (en /tmp: rutas cortas y sin espacios ni iCloud)
# -----------------------------------------------------------------------------
echo -e "\n${AZUL}▸ Preparando entorno virtual...${NEG}"
if [ ! -f "$VENV/bin/python" ]; then
    echo -e "${GRIS}  Creando entorno nuevo en $VENV${NEG}"
    rm -rf "$VENV"
    "$PY" -m venv "$VENV" || {
        echo -e "${ROJO}✗ No fue posible crear el entorno virtual.${NEG}"
        echo ""; read -p "Pulsa Enter para cerrar..."; exit 1; }
    "$VENV/bin/python" -m pip install --upgrade pip --quiet
    echo -e "${VERDE}  ✓ Entorno creado${NEG}"
else
    echo -e "${VERDE}  ✓ Entorno existente reutilizado${NEG}"
fi
PYV="$VENV/bin/python"

# -----------------------------------------------------------------------------
# 4. Comprobar e instalar librerías
# -----------------------------------------------------------------------------
echo -e "\n${AZUL}▸ Comprobando librerías...${NEG}"
FALTAN=()
for i in "${!IMPORTS[@]}"; do
    mod="${IMPORTS[$i]}"; pkg="${LIBS[$i]}"
    if "$PYV" -c "import $mod" >/dev/null 2>&1; then
        VER=$("$PYV" -c "import $mod; print(getattr($mod,'__version__','—'))" 2>/dev/null)
        printf "${VERDE}  ✓ %-14s %s${NEG}\n" "$pkg" "$VER"
    else
        printf "${AMAR}  • %-14s falta${NEG}\n" "$pkg"
        FALTAN+=("$pkg")
    fi
done

if [ ${#FALTAN[@]} -gt 0 ]; then
    echo -e "\n${AZUL}▸ Instalando ${#FALTAN[@]} librería(s): ${FALTAN[*]}${NEG}"
    echo -e "${GRIS}  Puede tardar unos minutos la primera vez...${NEG}\n"
    for pkg in "${FALTAN[@]}"; do
        echo -e "${GRIS}  → $pkg${NEG}"
        "$PYV" -m pip install "$pkg" --quiet --disable-pip-version-check || {
            echo -e "${ROJO}  ✗ Falló la instalación de $pkg${NEG}"
            echo -e "${AMAR}    Prueba manualmente:  $PYV -m pip install $pkg${NEG}"
            echo ""; read -p "Pulsa Enter para cerrar..."; exit 1; }
    done
    echo -e "\n${AZUL}▸ Verificación final...${NEG}"
    ERR=0
    for mod in "${IMPORTS[@]}"; do
        if "$PYV" -c "import $mod" >/dev/null 2>&1; then
            printf "${VERDE}  ✓ %s${NEG}\n" "$mod"
        else
            printf "${ROJO}  ✗ %s${NEG}\n" "$mod"; ERR=1
        fi
    done
    [ $ERR -eq 1 ] && { echo -e "\n${ROJO}Faltan librerías por instalar.${NEG}"; \
                        read -p "Pulsa Enter para cerrar..."; exit 1; }
else
    echo -e "${VERDE}\n  ✓ Todas las librerías están disponibles${NEG}"
fi

# -----------------------------------------------------------------------------
# 5. Ejecutar
# -----------------------------------------------------------------------------
echo -e "\n${AZUL}▸ Iniciando EVOCADO INTEGRAL...${NEG}\n"
export QT_MAC_WANTS_LAYER=1
export MPLBACKEND=Qt5Agg
cd "$DIR" || exit 1

"$PYV" "$APP"
CODIGO=$?

echo ""
if [ $CODIGO -eq 0 ]; then
    echo -e "${VERDE}▸ Programa cerrado correctamente.${NEG}"
else
    echo -e "${ROJO}▸ El programa terminó con código $CODIGO${NEG}"
    if [ $CODIGO -eq 134 ] || [ $CODIGO -eq 133 ]; then
        echo -e "${AMAR}  Error típico de los plugins de Qt. Solución:${NEG}"
        echo -e "${AMAR}    rm -rf $VENV${NEG}"
        echo -e "${AMAR}  y vuelve a ejecutar este iniciador.${NEG}"
    fi
    echo ""
    read -p "Pulsa Enter para cerrar..."
fi
