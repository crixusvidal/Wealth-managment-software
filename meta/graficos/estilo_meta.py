"""Paleta y utilidades de formato de los gráficos de Meta (ruta independiente de secciones/, que es Mallplaza).

Colores permitidos:
    AZUL #0082fb (identifica siempre a Meta) · AZUL_OSCURO #0064e0 · NEGRO · BLANCO
    Grises solo para ejes, grillas y texto secundario (TINTA_SECUNDARIA, GRILLA).
    Tintas: mezcla de AZUL o AZUL_OSCURO con blanco, solo para rellenos de área, series secundarias y celdas.

Con solo dos azules, negro y blanco, las series se distinguen por color + estilo de línea + marcador (ver serie()).
"""
from pathlib import Path

import matplotlib.pyplot as plt
from matplotlib.colors import to_rgb
from matplotlib.patches import Rectangle

RAIZ_META = Path(__file__).resolve().parents[1]
FIGS = Path(__file__).parent / "figuras"

AZUL = "#0082fb"
AZUL_OSCURO = "#0064e0"
NEGRO = "#000000"
BLANCO = "#ffffff"
TINTA_SECUNDARIA = "#5f5f5f"
GRILLA = "#e6e6e6"

ANCHO = 3550 / 1440            # columna de figuras del informe (pulgadas)
ANCHO_COMPLETO = 10666 / 1440  # ancho completo (anexos)
DPI = 400

plt.rcParams.update({"font.family": "DejaVu Sans", "axes.facecolor": "white", "figure.facecolor": "white",
                     "hatch.linewidth": 0.4})


def num(x, lang, dec=0):
    """Número con separadores del idioma (es: 1.234,5 · en: 1,234.5) y signo menos tipográfico."""
    s = f"{x:,.{dec}f}".replace("-", "−")
    return s.translate(str.maketrans(",.", ".,")) if lang == "es" else s


def pct(x, lang, dec=1):
    return num(x * 100, lang, dec) + "%"


def tinte(color, fuerza):
    """Mezcla el color con blanco (fuerza 1 = color puro)."""
    return tuple(1 - fuerza * (1 - c) for c in to_rgb(color))


# Series: (color, estilo de línea, marcador). La primera es siempre Meta.
SERIES = [(AZUL, "-", "o"), (NEGRO, "-", "s"), (AZUL_OSCURO, "-", "^"), (NEGRO, "--", "D"),
          (tinte(AZUL, 0.5), "-", "v"), (AZUL_OSCURO, "--", "x")]


def serie(i):
    return SERIES[i % len(SERIES)]


def figura(alto, ancho=ANCHO):
    fig = plt.figure(figsize=(ancho, alto))
    return fig


def ejes(fig, rect=(0.12, 0.14, 0.84, 0.76)):
    ax = fig.add_axes(rect)
    limpiar(ax)
    return ax


def limpiar(ax, grilla="y"):
    for lado in ax.spines.values():
        lado.set_visible(False)
    ax.tick_params(length=0, colors=TINTA_SECUNDARIA, labelsize=4.6, pad=1.5)
    if grilla:
        ax.grid(axis=grilla, color=GRILLA, linewidth=0.4)
        ax.set_axisbelow(True)


def guardar(fig, ruta):
    Path(ruta).parent.mkdir(parents=True, exist_ok=True)
    fig.savefig(ruta, dpi=DPI, facecolor="white")
    plt.close(fig)


def titulado(png, titulo, notas, salida):
    """Copia con nombre arriba (barra azul + título) y fuente abajo, para compartir fuera del informe."""
    import textwrap
    ancho = 5.0
    img = plt.imread(png)
    alto_img = ancho * img.shape[0] / img.shape[1]
    lin_t = textwrap.wrap(titulo, 62)
    lin_n = [l for n in notas for l in textwrap.wrap(n, 100)]
    cab, pie = 0.2 + 0.2 * len(lin_t), 0.14 + 0.14 * len(lin_n)
    h = alto_img + cab + pie
    fig = plt.figure(figsize=(ancho, h))
    ax = fig.add_axes([0, pie / h, 1, alto_img / h])
    ax.imshow(img)
    ax.axis("off")
    y = h - 0.14
    fig.add_artist(Rectangle((0.03, (y - 0.2 * len(lin_t) + 0.02) / h), 0.05 / ancho, (0.2 * len(lin_t) - 0.02) / h,
                             color=AZUL, transform=fig.transFigure))
    for l in lin_t:
        fig.text(0.03 + 0.1 / ancho, y / h, l, fontsize=10.5, fontweight="bold", color=NEGRO, va="top")
        y -= 0.2
    for k, l in enumerate(lin_n):
        fig.text(0.03, (pie - 0.08 - k * 0.14) / h, l, fontsize=6.8, color=TINTA_SECUNDARIA, va="top")
    guardar(fig, salida)
