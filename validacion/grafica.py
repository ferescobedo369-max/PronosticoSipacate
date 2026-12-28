"""Imágenes de validación. La dirección SIEMPRE se muestra como hacia dónde va el viento."""
import matplotlib
matplotlib.use("Agg")
import matplotlib.dates as mdates
import matplotlib.pyplot as plt
import textwrap

import numpy as np
import pandas as pd
from matplotlib import font_manager
from matplotlib.lines import Line2D
from matplotlib.patches import FancyBboxPatch, Patch

import config as c
import metricas as m

_hay = {f.name for f in font_manager.fontManager.ttflist}
plt.rcParams.update({"font.family": [f for f in ("Arial", "Liberation Sans", "DejaVu Sans") if f in _hay], "font.size": 11,
                     "axes.spines.top": False, "axes.spines.right": False, "axes.edgecolor": "#b8bec6",
                     "xtick.color": "#4a5560", "ytick.color": "#4a5560", "text.color": "#1d2b3a"})
OSCURO, GRIS, TENUE = "#1d2b3a", "#5b6671", "#e6e9ed"
CAL = "#0b7a75"
VERDE, AMARILLO, ROJO = "#2e9e5b", "#e8b526", "#d1403f"
DIAS = ["Lunes", "Martes", "Miércoles", "Jueves", "Viernes", "Sábado", "Domingo"]
MESES = ["ene", "feb", "mar", "abr", "may", "jun", "jul", "ago", "sep", "oct", "nov", "dic"]


def fecha(d):
    return f"{DIAS[d.weekday()]} {d.day:02d}-{MESES[d.month - 1]}"


def eje_dir(s):
    """De dónde viene → rumbo hacia dónde va, con 0 = Norte y ±180 = Sur."""
    return s % 360 - 180


def linea_dir(ax, s, **kw):
    y = eje_dir(s.dropna())
    y[y.diff().abs() > 180] = np.nan       # no unir los puntos que cruzan por el Sur
    ax.plot(y.index, y, **kw)


def _marco(ax, x):
    hoy = x["hoy"]
    ax.set_xlim(hoy, hoy + pd.DateOffset(days=3))
    ax.grid(axis="y", color=TENUE, lw=.8)
    ax.set_axisbelow(True)
    ax.tick_params(length=0, pad=6)
    for k in range(3):
        d = hoy + pd.DateOffset(days=k)
        if k:
            ax.axvline(d, color="#b8bec6", lw=1)
        ax.axvspan(d + pd.Timedelta(hours=c.VENTANA[0]), d + pd.Timedelta(hours=c.VENTANA[1]), color="#f2a03d", alpha=.13, lw=0)
        ax.axvspan(d + pd.Timedelta(hours=c.VENTANA_BUFFER[0]), d + pd.Timedelta(hours=c.VENTANA_BUFFER[1]),
                   color="#f2a03d", alpha=.17, lw=0)
    ax.axvline(x["ahora"], color=ROJO, lw=1.6)
    ax.xaxis.set_major_locator(mdates.HourLocator(byhour=range(0, 24, 4), tz=c.TZ))
    ax.xaxis.set_major_formatter(mdates.DateFormatter("%H", tz=c.TZ))


def _titulo(ax, t, sub=""):
    ax.text(0, 1.045, t, transform=ax.transAxes, fontsize=14, weight="bold", va="bottom")
    if sub:
        ax.text(1, 1.045, sub, transform=ax.transAxes, fontsize=10.5, color=GRIS, va="bottom", ha="right")


def _tarjeta(ax, titulo):
    ax.axis("off")
    ax.set(xlim=(0, 1), ylim=(0, 1))
    ax.add_patch(FancyBboxPatch((.01, .01), .98, .98, boxstyle="round,pad=0,rounding_size=.03", fc="#f6f7f9",
                                ec="#d5dae0", lw=1, transform=ax.transAxes))
    ax.text(.06, .9, titulo, fontsize=12.5, weight="bold", va="center")


def diaria(x, ruta, marca=None):
    fig = plt.figure(figsize=(16, 19.4), dpi=100, facecolor="white")
    gs = fig.add_gridspec(4, 1, height_ratios=[4.6, 3.1, 1.9, 2.5], left=.105, right=.975, top=.765, bottom=.018, hspace=.3)
    a1, a2, a3 = (fig.add_subplot(gs[i]) for i in range(3))
    hoy, corr = x["hoy"], x["corridas"]
    fig.text(.03, .979, "VALIDACIÓN · Pronóstico Open-Meteo (ECMWF) vs. estaciones REDMET", fontsize=21, weight="bold", va="center")
    fig.text(.03, .96, f"Generado el {fecha(x['ahora']).lower()} de {x['ahora']:%Y} a las {x['ahora']:%H:%M} · uso interno"
             + (f"   |   {marca}" if marca else ""), fontsize=13, color=ROJO if marca else GRIS, va="center",
             weight="bold" if marca else "normal")

    # Lo principal: relación y decisión
    tono = {"SÍ": VERDE, "PARCIAL": AMARILLO, "NO": ROJO, "verde": VERDE, "amarillo": AMARILLO, "rojo": ROJO}
    rel, dec = x["relacion"], x["decision"]
    for x0, w, col, enc, tit, cuerpo in (
            (.03, .42, tono.get(rel["nivel"], GRIS), x.get("titulo_rel", "Relación entre el pronóstico y las estaciones"), rel["nivel"], [rel["texto"]]),
            (.46, .515, tono.get(dec["color"], GRIS), f"Recomendación para el {fecha(x['dia_dec']).lower()}", dec["titulo"], [dec["texto"], dec["zonas"]])):
        b = fig.add_axes([x0, .85, w, .093])
        b.axis("off")
        b.set(xlim=(0, 1), ylim=(0, 1))
        b.add_patch(plt.Rectangle((0, 0), 1, 1, fc="#f6f7f9", ec="#d5dae0", lw=1))
        b.add_patch(plt.Rectangle((0, 0), .012, 1, fc=col, ec="none"))
        b.text(.035, .87, enc, fontsize=12, color=GRIS, va="center")
        b.text(.035, .65, tit, fontsize=18, weight="bold", va="center")
        for tam in (12, 11.3, 10.6, 10, 9.4, 8.8):       # la letra se ajusta para que el texto quepa en el recuadro
            lin = [z for q in cuerpo if q for z in textwrap.wrap(q, int(w * 195 * 12 / tam))]
            if len(lin) * tam <= 47:
                break
        b.text(.035, .5, "\n".join(lin), fontsize=tam, va="top", linespacing=1.3)

    # Leyenda, con el estado de cada estación
    ley = [Line2D([], [], color=OSCURO, lw=2, label="ECMWF original de hoy"),
           Line2D([], [], color="#7d8791", lw=1.6, ls="--", label="Corrida de ayer"),
           Line2D([], [], color="#7d8791", lw=1.6, ls=":", label="Corrida de hace 2 días")]
    if x["cal"] is not None:
        ley.insert(0, Line2D([], [], color=CAL, lw=3.5, label="Calibrado (dirección: promedio)"))
    for e, i in c.ESTACIONES.items():
        s = x["series"][e].dropna(subset=["vel"])
        s = s[s.index <= x["ahora"]]
        ult = s.index.max() if len(s) else None
        viejo = ult is None or x["ahora"] - ult > pd.Timedelta(hours=c.HORAS_SIN_DATOS)
        nota = "" if not viejo else " (sin datos)" if ult is None else f" (sin datos desde {ult.day:02d}-{MESES[ult.month-1]} {ult:%H:%M})"
        ley.append(Line2D([], [], color=i["color"], marker="o", ls="", ms=8, label=i["nombre"] + nota))
    ley += [Patch(color="#f2a03d", alpha=.42, label="Ventana buffer 12:30–15:30"),
            Patch(color="#f2a03d", alpha=.18, label="Climática y prevención 12:00–16:00")]
    fig.legend(handles=ley, loc="upper left", bbox_to_anchor=(.025, .843), ncol=3 if x["cal"] is None else 4, frameon=False, fontsize=11.5, columnspacing=2.5)

    # Panel 1: hacia dónde va
    _marco(a1, x)
    a1.axhspan(-90, 90, color=VERDE, alpha=.12, lw=0)
    for k, est in ((2, ":"), (1, "--")):
        if corr[k] is not None:
            linea_dir(a1, corr[k]["dir"][corr[k].index >= hoy], color="#7d8791", lw=1.6, ls=est)
    if corr[0] is not None:
        linea_dir(a1, corr[0]["dir"], color=OSCURO, lw=3 if x["cal"] is None else 1.8)
    for e, i in c.ESTACIONES.items():
        s = x["series"][e]
        s = s[(s.index >= hoy) & (s.index <= x["ahora"])].dropna()
        a1.plot(s.index, eje_dir(s["dir"]), "o", ms=5.5, color=i["color"], mec="white", mew=.6)
        a2.plot(s.index, s["vel"], "-", lw=1.2 if x["cal"] is not None else 2, color=i["color"])
    if x["cal"] is not None:
        q = x["cal"]
        linea_dir(a1, q["dir"], color=CAL, lw=3.5, zorder=5)
        for e, i in c.ESTACIONES.items():        # una línea por estación: el promedio no se parece a ninguna
            a2.plot(q.index, q[f"vel_{e}"], color=i["color"], lw=3, zorder=5)
    a1.set_ylim(-180, 180)
    a1.set_yticks([-180, -135, -90, -45, 0, 45, 90, 135, 180],
                  ["Sur · Pacífico", "Suroeste", "Oeste", "Noroeste", "Norte · tierra", "Noreste", "Este", "Sureste", "Sur · Pacífico"])
    _titulo(a1, "1. Dirección hacia donde va el viento (10 m)", "Franja verde: favorable, hacia tierra adentro")
    a1.text(x["ahora"], 176, " Ahora", color=ROJO, fontsize=11, weight="bold", va="top", ha="left")
    for k in range(3):
        a1.text(hoy + pd.Timedelta(hours=24 * k + 12), -207, fecha(hoy + pd.DateOffset(days=k)), fontsize=12, weight="bold",
                color=GRIS, ha="center", va="center")

    # Panel 2: velocidad
    _marco(a2, x)
    if corr[0] is not None:
        a2.plot(corr[0].index, corr[0]["vel"], color=OSCURO, lw=3 if x["cal"] is None else 1.8)
        a2.plot(corr[0].index, corr[0]["raf"], color=OSCURO, lw=1.5, ls=(0, (4, 2)))
        p = corr[0]["raf"].iloc[24:].idxmax()
        a2.annotate("Ráfagas pronosticadas", (p, corr[0]["raf"][p]), xytext=(0, 6), textcoords="offset points", ha="center", fontsize=10.5)
    a2.axhline(c.LIMITE_VEL, color=ROJO, lw=1.4, ls="--")
    a2.text(hoy + pd.Timedelta(hours=.4), c.LIMITE_VEL + 1.2, "Límite 15 km/h", color=ROJO, fontsize=10.5, va="bottom",
            bbox={"fc": "white", "ec": "none", "alpha": .8, "pad": 1})
    a2.set_ylim(0, a2.get_ylim()[1] * 1.08)
    a2.set_ylabel("km/h", color=GRIS)
    _titulo(a2, "2. Velocidad del viento (10 m)", "Estaciones: lectura de cada 15 min" + ("" if x["cal"] is None else " (fina) · Línea gruesa: calibrado de cada estación"))

    # Panel 3: probabilidad
    _marco(a3, x)
    pr = x["prob"]
    if pr is not None:
        col = [VERDE if v >= c.PROB_ALTA else AMARILLO if v >= c.PROB_MEDIA else ROJO for v in pr["prob_favorable"]]
        a3.bar(pr.index, pr["prob_favorable"].clip(lower=1.5), width=.85 / 24, color=col)
    else:
        a3.text(.5, .5, "Sin datos del ensamble", transform=a3.transAxes, ha="center", color=GRIS)
    a3.set_ylim(0, 105)
    a3.set_yticks([0, 50, 80, 100], ["0 %", "50 %", "80 %", "100 %"])
    _titulo(a3, "3. Probabilidad de viento favorable por hora (" + ("ensamble ECMWF)" if x["cal"] is None else "calibrada)"))
    a3.legend(handles=[Patch(color=VERDE, label="80 % o más"), Patch(color=AMARILLO, label="50–79 %"), Patch(color=ROJO, label="Menos de 50 %")],
              loc="lower right", bbox_to_anchor=(1.005, 1.0), ncol=3, frameon=False, fontsize=10.5)

    # Panel 4: tarjetas
    g4 = gs[3].subgridspec(1, 5)
    t = [fig.add_subplot(g4[i]) for i in range(5)]
    for i, a in enumerate(t):      # las tarjetas usan todo el ancho
        b, w = a.get_position(), .183
        a.set_position([.03 + i * (w + .0075), b.y0, w, b.height])
    av = x.get("avance")
    _tarjeta(t[0], f"Acierto {fecha(x['dia_eval']).lower()}" if av is None else f"Avance hasta las {x['ahora']:%H:%M}")
    for j, (e, i) in enumerate(c.ESTACIONES.items()):
        y = .68 - j * .2
        f = x["eval_t"][x["eval_t"]["estacion"] == e] if len(x["eval_t"]) else []
        t[0].plot(.09, y, "o", ms=10, color=i["color"])
        t[0].text(.15, y, i["nombre"], fontsize=12, va="center")
        if av is not None:
            f = [1] if e in av else []
        t[0].text(.94, y, "sin datos" if not len(f) else av[e] if av is not None else f"{f.iloc[0]['acierto_pct']:.0f} %", fontsize=16 if len(f) else 11,
                  weight="bold" if len(f) else "normal", color=OSCURO if len(f) else GRIS, va="center", ha="right")
    t[0].text(.06, .1, "Horas que coincidieron, 12–16 h" if av is None else "Horas acertadas desde las 9:00", fontsize=10, color=GRIS, va="center")
    for a, y in zip(t[1:4], x["dias"]):
        _tarjeta(a, fecha(y["dia"]))
        cc = {"ALTA": VERDE, "MEDIA": AMARILLO, "BAJA": ROJO}.get(y["confianza"], GRIS)
        a.text(.06, .65, "s/d" if y["prob"] is None else f"{y['prob']:.0f} %", fontsize=28, weight="bold", va="center")
        a.text(.94, .65, "favorable\nen la ventana", fontsize=10.5, color=GRIS, va="center", ha="right")
        a.plot(.09, .41, "o", ms=12, color=cc)
        a.text(.15, .41, f"Confianza {y['confianza']}", fontsize=13, weight="bold", va="center")
        a.text(.06, .2, "Hora más baja: " + ("s/d" if y["min"] is None else f"{y['min']:.0f} %")
               + "\nAcierto histórico: " + ("sin historial" if y["hist"] is None else f"{y['hist']:.0f} %")
               + (f"\nLas corridas difieren en {y['desacuerdo']} h" if y["desacuerdo"] else ""), fontsize=10.5, color=GRIS, va="center", linespacing=1.4)
    _tarjeta(t[4], "Historial")
    r = x["resumen"]
    if r:
        t[4].text(.06, .65, f"{r['acierto']:.0f} %", fontsize=28, weight="bold", va="center")
        t[4].text(.94, .65, f"de acierto\nen {r['dias']} días", fontsize=10.5, color=GRIS, va="center", ha="right")
        t[4].text(.06, .27, f"Decir siempre «favorable»: {r['siempre_fav']:.0f} %\n"
                            f"Horas no favorables:\n   avisó {r['avisadas']} de {r['nofav']}\n"
                            f"Días con gran variación: {r['gran_var']}", fontsize=10.5, color=GRIS, va="center", linespacing=1.5)
    else:
        t[4].text(.06, .6, "Aún sin días comparados", fontsize=11, color=GRIS)
    fig.savefig(ruta)
    plt.close(fig)


def analisis(t, horarias, ruta):
    """Acierto por anticipación y mes, horas no favorables avisadas y climatología de las estaciones."""
    fig, ax = plt.subplots(2, 2, figsize=(16, 12), dpi=100)
    fig.subplots_adjust(left=.06, right=.97, top=.87, bottom=.06, hspace=.36, wspace=.16)
    fig.text(.03, .965, "VALIDACIÓN histórica · Pronóstico ECMWF vs. estaciones REDMET", fontsize=21, weight="bold", va="center")
    fig.text(.03, .93, f"Ventana 12:00–16:00 · {t['fecha'].min()} a {t['fecha'].max()} · {t['fecha'].nunique()} días · uso interno",
             fontsize=13, color=GRIS, va="center")
    a = ax[0, 0]
    est = [e for e in c.ESTACIONES if (t["estacion"] == e).any()]
    for j, e in enumerate(est):
        g = t[t["estacion"] == e].groupby("anticipacion")[["aciertos", "horas"]].sum()
        v, pos = 100 * g["aciertos"] / g["horas"], g.index + (j - (len(est) - 1) / 2) * .27
        a.bar(pos, v, .25, color=c.ESTACIONES[e]["color"], label=c.ESTACIONES[e]["nombre"])
        for p, q in zip(pos, v):
            a.text(p, q + 1, f"{q:.0f}", ha="center", fontsize=11)
    a.set_xticks([0, 1, 2], ["Mismo día", "1 día antes", "2 días antes"])
    a.set_ylim(0, 118); a.set_yticks([0, 25, 50, 75, 100])
    a.legend(ncol=3, frameon=False, loc="upper left")
    _titulo(a, "Acierto por anticipación (%)")
    a = ax[0, 1]
    g = t.assign(mes=t["fecha"].str[:7]).groupby("mes")[["aciertos", "horas", "horas_nofav_obs"]].sum()
    v = 100 * g["aciertos"] / g["horas"]
    nom = [f"{MESES[int(q[5:]) - 1]} {q[2:4]}" for q in g.index]
    a.bar(nom, v, .55, color=OSCURO)
    for k, q in enumerate(v):
        a.text(k, q / 2, f"{q:.0f}", ha="center", va="center", fontsize=13, weight="bold", color="white")
    base = 100 * (1 - g["horas_nofav_obs"] / g["horas"])
    a.plot(nom, base, "D", color="#f2a03d", ms=9, mec="white", label="Si siempre se dijera «favorable»")
    a.set_ylim(0, 118); a.set_yticks([0, 25, 50, 75, 100])
    a.legend(frameon=False, loc="upper left")
    _titulo(a, "Acierto por mes (%), todas las anticipaciones")
    todo = pd.concat([h[["dir"]].dropna() for h in horarias.values()])
    fav = m.favorable(todo["dir"])
    z = 100 * fav.groupby([todo.index.month, todo.index.hour]).mean().unstack().reindex(range(1, 13), columns=range(24))
    a = ax[1, 0]
    im = a.imshow(z, aspect="auto", cmap="Greens", vmin=0, vmax=100)
    a.set_yticks(range(12), MESES); a.set_xticks(range(0, 24, 2)); a.tick_params(length=0)
    for h0 in (c.VENTANA[0] - .5, c.VENTANA[1] + .5):
        a.axvline(h0, color="#f2a03d", lw=2)
    fig.colorbar(im, ax=a, pad=.015, fraction=.04, format="%d %%").outline.set_visible(False)
    _titulo(a, "Climatología observada: horas con viento favorable", "por mes y hora")
    a = ax[1, 1]
    for e, h in horarias.items():
        d = h["dir"].dropna()
        if d.empty:
            continue
        b = {dia: m.hora_brisa(g.to_frame(), dia) for dia, g in d.groupby(d.index.normalize())}
        b = pd.Series(b).dropna()
        q = b.groupby(pd.DatetimeIndex(b.index).month).median().reindex(range(1, 13))
        a.plot(range(12), q, "-o", lw=2, ms=8, color=c.ESTACIONES[e]["color"], label=c.ESTACIONES[e]["nombre"])
    a.set_xticks(range(12), MESES); a.set_ylim(5, 16); a.set_yticks(range(6, 17, 2), [f"{q:02d}:00" for q in range(6, 17, 2)])
    a.legend(ncol=3, frameon=False, loc="upper left")
    _titulo(a, "Hora típica de entrada de la brisa (mediana)")
    for q in (ax[0, 0], ax[0, 1], ax[1, 1]):
        q.grid(axis="y", color=TENUE); q.set_axisbelow(True); q.tick_params(length=0)
    fig.savefig(ruta)
    plt.close(fig)



def examen(tab, mej, conf, met, dias, ruta):
    """Resultado del examen final: calibrado frente a original, climatología y persistencia."""
    fig, ax = plt.subplots(2, 2, figsize=(16, 12), dpi=100)
    fig.subplots_adjust(left=.07, right=.97, top=.86, bottom=.07, hspace=.42, wspace=.2)
    fig.text(.03, .965, "PRONÓSTICO CALIBRADO CON LAS ESTACIONES · Examen", fontsize=21, weight="bold", va="center")
    fig.text(.03, .93, f"{dias} días de nov-dic 2026 que el modelo no usó para aprender · 9:00–17:00 · pronóstico a 3 días · en validación, uso interno",
             fontsize=13, color=GRIS, va="center")
    orden = ["ECMWF original", "Persistencia", "Climatología", met]
    et = ["ECMWF\noriginal", "Repetir\nel día de ayer", "Promedio\nhistórico", "Calibrado"]
    x = tab[tab["parte"] == "Examen 9–17 h"].set_index("metodo").loc[orden]
    for a, k, t, u in ((ax[0, 0], "error_dir", "Error de dirección", "°"), (ax[0, 1], "error_vel", "Error de velocidad", " km/h")):
        a.bar(et, x[k], .55, color=["#9aa4ae"] * 3 + [VERDE])
        for i, v in enumerate(x[k]):
            a.text(i, v, f"{v:.0f}{u}" if u == "°" else f"{v:.1f}{u}", ha="center", va="bottom", fontsize=14, weight="bold")
        a.set_ylim(0, x[k].max() * 1.15)
        a.grid(axis="y", color=TENUE)
        _titulo(a, t, "Menos es mejor")
    a = ax[1, 0]
    partes = ["Examen, hoy", "Examen, mañana", "Examen, pasado mañana"]
    for j, (n, col, nom) in enumerate((("ECMWF original", "#9aa4ae", "ECMWF original"), (met, VERDE, "Calibrado"))):
        v = [tab[(tab["parte"] == p) & (tab["metodo"] == n)]["error_vector"].iloc[0] for p in partes]
        pos = np.arange(3) + (j - .5) * .36
        a.bar(pos, v, .33, color=col, label=nom)
        for p, q in zip(pos, v):
            a.text(p, q, f"{q:.1f}", ha="center", va="bottom", fontsize=12)
    a.set_xticks(range(3), ["Hoy", "Mañana", "Pasado mañana"])
    a.set_ylim(0, a.get_ylim()[1] * 1.18)
    a.grid(axis="y", color=TENUE)
    a.legend(frameon=False, ncol=2, loc="upper left")
    _titulo(a, "Error conjunto (dirección y velocidad), km/h", "Por día de pronóstico")
    a = ax[1, 1]
    a.plot([0, 100], [0, 100], color="#b8bec6", ls="--")
    a.plot(100 * conf["p"], 100 * conf["y"], "-o", color=VERDE, ms=9, lw=2)
    a.set(xlim=(0, 104), ylim=(0, 104))
    a.set_xlabel("Probabilidad de viento favorable que dio (%)", color=GRIS)
    a.set_ylabel("Veces que fue favorable (%)", color=GRIS)
    _titulo(a, "¿La probabilidad es creíble?", "Ideal: sobre la línea gris")
    for q in ax.flat:
        q.tick_params(length=0)
        q.set_axisbelow(True)
    fig.savefig(ruta)
    plt.close(fig)


def pruebas(t, w, sem, f, g, cal, ruta):
    """Resumen gráfico de las pruebas: dispersión, errores por semana y significancia."""
    fig = plt.figure(figsize=(16, 13), dpi=100)
    gs = fig.add_gridspec(2, 2, left=.07, right=.97, top=.86, bottom=.06, hspace=.38, wspace=.2)
    fig.text(.03, .965, "PRUEBAS ESTADÍSTICAS · Pronóstico calibrado", fontsize=21, weight="bold", va="center")
    fig.text(.03, .933, f"{len(w)} días de nov-dic 2026 que el modelo no usó para aprender · 9:00–17:00 · 3 estaciones · uso interno",
             fontsize=13, color=GRIS, va="center")
    for i, (n, nom) in enumerate((("ECMWF original", "ECMWF original"), (cal, "Calibrado"))):
        a = fig.add_subplot(gs[0, i])
        mx = float(np.nanpercentile(np.r_[t["y_vel"], t["ECMWF original|vel"]], 99.8))
        a.hexbin(t[f"{n}|vel"], t["y_vel"], gridsize=32, extent=(0, mx, 0, mx), cmap="Greys" if i == 0 else "Greens", mincnt=1, bins="log")
        a.plot([0, mx], [0, mx], color=ROJO, lw=1.5, ls="--")
        q = g[(g["metodo"] == n) & (g["estacion"] == "Todas")].iloc[0]
        a.text(.03, .96, f"r = {q['r']:.2f}\nNSE = {q['NSE']:.2f}\nKGE = {q['KGE']:.2f}\nRMSE = {q['RMSE']:.1f} km/h", transform=a.transAxes, va="top",
               fontsize=13, bbox={"fc": "white", "ec": "#d5dae0"})
        a.set(xlim=(0, mx), ylim=(0, mx))
        a.set_xlabel("Velocidad pronosticada (km/h)", color=GRIS)
        a.set_ylabel("Velocidad medida (km/h)", color=GRIS)
        _titulo(a, f"Velocidad: {nom}", "Ideal: sobre la línea roja")
    a = fig.add_subplot(gs[1, 0])
    for n, col, nom in (("ECMWF original", "#7d8791", "ECMWF original"), ("Climatología", "#f2a03d", "Promedio histórico"), (cal, VERDE, "Calibrado")):
        a.plot(range(1, len(sem) + 1), sem[n], "-o", color=col, lw=2.5 if n == cal else 2, ms=8, label=nom)
    a.set_ylim(0, sem.to_numpy().max() * 1.25)
    a.set_xticks(range(1, len(sem) + 1))
    a.set_xlabel("Semana del examen", color=GRIS)
    a.set_ylabel("km/h", color=GRIS)
    a.legend(frameon=False, ncol=3, loc="upper left")
    _titulo(a, "Error conjunto por semana", "Menos es mejor")
    a = fig.add_subplot(gs[1, 1])
    a.axis("off")
    _titulo(a, "¿La diferencia es real o casualidad?")
    a.text(0, .93, "Prueba de Diebold-Mariano, valor p corregido (Holm). Menor a 0.05 = real", fontsize=11.5, color=GRIS, transform=a.transAxes)
    med = ["Conjunto", "Dirección", "Velocidad", "Probabilidad"]
    for j, k in enumerate(med):
        a.text(.42 + j * .165, .82, k, fontsize=11.5, weight="bold", ha="center", transform=a.transAxes)
    for i, (b, nom) in enumerate((("ECMWF original", "Contra ECMWF original"), ("Climatología", "Contra promedio histórico"),
                                  ("Persistencia", "Contra repetir ayer"), ("Solo estaciones", "Contra solo estaciones"))):
        y = .68 - i * .17
        a.text(0, y, nom, fontsize=12, va="center", transform=a.transAxes)
        for j, k in enumerate(med):
            r = f[(f["contra"] == b) & (f["medida"] == k)].iloc[0]
            col = {"mejor": "#d8efe1", "peor": "#f7d9d8"}.get(r["significativo"], "#eceff2")
            a.add_patch(plt.Rectangle((.345 + j * .165, y - .065), .15, .13, fc=col, ec="none", transform=a.transAxes))
            a.text(.42 + j * .165, y, ("<0.001" if r["p_Holm"] < .001 else f"{r['p_Holm']:.3f}") + "\n" + r["significativo"], fontsize=10.5, ha="center",
                   va="center", transform=a.transAxes)
    for q in fig.axes[:3]:
        q.tick_params(length=0)
    fig.savefig(ruta)
    plt.close(fig)


def por_estacion(x, pred, ruta, marca=None):
    """Una columna por estación: medido, ECMWF original y calibrado. Arriba dirección, abajo velocidad."""
    fig, ax = plt.subplots(2, 3, figsize=(16, 12.4), dpi=100, sharex=True, sharey="row")
    fig.subplots_adjust(left=.085, right=.985, top=.83, bottom=.065, hspace=.13, wspace=.05)
    fig.text(.03, .968, "VALIDACIÓN POR ESTACIÓN · Medido, ECMWF original y calibrado", fontsize=21, weight="bold", va="center")
    fig.text(.03, .937, f"{fecha(x['ahora'])} de {x['ahora']:%Y}, {x['ahora']:%H:%M} · uso interno" + (f"   |   {marca}" if marca else ""),
             fontsize=13, color=ROJO if marca else GRIS, va="center")
    fig.legend(handles=[Line2D([], [], color="#6b7480", marker="o", ls="", ms=8, label="Medido por la estación (cada 15 min)"),
                        Line2D([], [], color=OSCURO, lw=2, ls="--", label="ECMWF original"), Line2D([], [], color=CAL, lw=3.5, label="Calibrado"),
                        Patch(color=CAL, alpha=.18, label="Rango esperado (8 de cada 10 veces)"), Patch(color="#f2a03d", alpha=.3, label="Ventana de quema")],
               loc="upper left", bbox_to_anchor=(.025, .922), ncol=5, frameon=False, fontsize=11.5, columnspacing=2)
    tope = 0
    for j, (e, i) in enumerate(c.ESTACIONES.items()):
        a, b = ax[:, j]
        for q in (a, b):
            _marco(q, x)
            q.xaxis.set_major_locator(mdates.HourLocator(byhour=(0, 6, 12, 18), tz=c.TZ))
        p = pred[pred["estacion"] == e].set_index("fecha").sort_index()
        p.index = p.index.tz_localize(c.TZ)
        s = x["series"][e]
        s = s[(s.index >= x["hoy"]) & (s.index <= x["ahora"])]
        a.axhspan(-90, 90, color=VERDE, alpha=.12, lw=0)
        o = x["corridas"][0]
        if o is not None:
            linea_dir(a, o["dir"], color=OSCURO, lw=1.8, ls="--")
            b.plot(o.index, o["vel"], color=OSCURO, lw=1.8, ls="--")
        dc = pd.Series(np.rad2deg(np.arctan2(-p["u"], -p["v"])) % 360, index=p.index)
        rm = c.RESULTADOS / "margen_direccion.csv"
        if rm.exists():                  # margen que se cumple 8 de cada 10 veces, de 9:00 a 17:00
            mg = pd.read_csv(rm).query("estacion == @e").set_index("hora")["m80"].reindex(p.index.hour).to_numpy()
            y = eje_dir(dc)
            y = y.where(y.diff().abs().fillna(0) <= 180)
            a.fill_between(y.index, (y - mg).clip(lower=-180), (y + mg).clip(upper=180), color=CAL, alpha=.18, lw=0)
        linea_dir(a, dc, color=CAL, lw=3.5)
        b.fill_between(p.index, p["rlo"].clip(lower=0), p["rhi"], color=CAL, alpha=.18, lw=0)
        b.plot(p.index, p["vel"], color=CAL, lw=3.5)
        d = s.dropna()
        a.plot(d.index, eje_dir(d["dir"]), "o", ms=5, color=i["color"], mec="white", mew=.5, zorder=6)
        b.plot(s.index, s["vel"], "o", ms=4.5, color=i["color"], mec="white", mew=.5, zorder=6)
        b.axhline(c.LIMITE_VEL, color=ROJO, lw=1.3, ls="--")
        tope = max(tope, p["rhi"].max(), 0 if s.empty else np.nan_to_num(s["vel"].max()), 0 if o is None else o["vel"].max())
        a.set_title(i["nombre"], fontsize=15, weight="bold", loc="left", pad=8)
        a.set_title("Hacia dónde va el viento", fontsize=11, color=GRIS, loc="right", pad=8)
        b.set_title("Velocidad a 10 m", fontsize=11, color=GRIS, loc="right", pad=6)
        if d.empty or x["ahora"] - s["vel"].dropna().index.max() > pd.Timedelta(hours=c.HORAS_SIN_DATOS):
            u = x["series"][e]["vel"].dropna()
            b.text(.02, .96, "Sin datos" + (f" desde {u.index.max():%d/%m %H:%M}" if len(u) else ""), transform=b.transAxes, va="top", color=ROJO, fontsize=11.5)
        for k in range(3):
            b.text(x["hoy"] + pd.Timedelta(hours=24 * k + 12), -.105, fecha(x["hoy"] + pd.DateOffset(days=k)), transform=b.get_xaxis_transform(),
                   ha="center", fontsize=11, weight="bold", color=GRIS)
    ax[0, 0].set_ylim(-180, 180)
    ax[0, 0].set_yticks([-180, -135, -90, -45, 0, 45, 90, 135, 180],
                        ["Sur · Pacífico", "Suroeste", "Oeste", "Noroeste", "Norte · tierra", "Noreste", "Este", "Sureste", "Sur · Pacífico"])
    ax[1, 0].set_ylim(0, tope * 1.12)
    ax[1, 0].yaxis.set_major_locator(plt.MultipleLocator(5))
    ax[1, 0].set_ylabel("km/h", color=GRIS)
    fig.savefig(ruta)
    plt.close(fig)
