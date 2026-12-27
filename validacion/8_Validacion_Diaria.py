"""Corrida diaria (17:00): actualiza estaciones, métricas y probabilidad, y envía la imagen."""
import tempfile
from pathlib import Path

import pandas as pd

import config as c
import ensamble
import grafica
import metricas as m
import redmet
import telegram
from seguro import correr


def preparar(ahora, series, prob, tabla):
    """Reúne lo que muestran la imagen y el pie."""
    hoy = ahora.normalize()
    corridas = [m.pronostico(hoy - pd.DateOffset(days=k)) for k in range(3)]
    acierto_ant = {k: m.resumen(tabla[tabla["anticipacion"] == k]) if len(tabla) else None for k in range(3)}
    futuros = []
    for k in (1, 2):
        dia = hoy + pd.DateOffset(days=k)
        v = m.ventana(prob, dia)["prob_favorable"] if prob is not None else pd.Series(dtype=float)
        hist = acierto_ant[k]["acierto"] if acierto_ant[k] else None
        des = m.desacuerdo(dia, corridas)
        p = v.mean() if len(v) else None
        futuros.append({"dia": dia, "prob": p, "min": v.min() if len(v) else None, "hist": hist,
                        "desacuerdo": des, "confianza": m.confianza(p, hist, des)})
    hoy_t = tabla[(tabla["fecha"] == f"{hoy:%Y-%m-%d}") & (tabla["anticipacion"] == 0)] if len(tabla) else tabla
    return {"ahora": ahora, "hoy": hoy, "corridas": corridas, "series": series, "prob": prob,
            "futuros": futuros, "hoy_t": hoy_t, "resumen": m.resumen(tabla), "ultima": {}}


def pie(x):
    r = m.resumen(x["hoy_t"])
    a = f"Hoy acertó {r['acierto']:.0f} % en la ventana" if r else "Hoy sin datos suficientes de estaciones"
    f = [f"{n}: {y['prob']:.0f} % favorable, confianza {y['confianza']}" if y["prob"] is not None
         else f"{n}: sin probabilidad" for n, y in zip(("Mañana", "Pasado mañana"), x["futuros"])]
    return "\n".join([f"VALIDACIÓN {x['ahora']:%d/%m/%Y %H:%M} · uso interno", a, " · ".join(f)])


def main():
    redmet.exigir_formato()
    ahora = pd.Timestamp.now(tz=c.TZ)
    hoy = ahora.normalize()
    aviso = None
    try:       # se piden 7 días para recoger lecturas que llegaron tarde (margen por si la hora es UTC)
        t0 = hoy.tz_localize(None) - pd.Timedelta(days=7)
        tablas = redmet.a_tabla(redmet.pedir(t0, ahora.tz_localize(None).floor("min") + pd.Timedelta(hours=7),
                                             list(c.ESTACIONES)))
        for e in c.ESTACIONES:
            print(f"{c.ESTACIONES[e]['nombre']}: {redmet.guardar(e, tablas[e]) if e in tablas else 0} lecturas nuevas")
    except redmet.ErrorValidacion as e:
        aviso = str(e)
        print(f"AVISO: {e}")

    series = {e: redmet.leer(e) for e in c.ESTACIONES}
    recientes = {e: redmet.por_hora(s[s.index >= hoy - pd.DateOffset(days=8)]) for e, s in series.items()}
    tabla = m.acumular(m.calcular(recientes, pd.date_range(hoy - pd.DateOffset(days=7), hoy, freq="D")))
    prob = ensamble.descargar()
    if prob is not None:
        ensamble.guardar(prob, hoy)
    x = preparar(ahora, series, prob, tabla)
    if x["corridas"][0] is None:
        print("AVISO: falta el pronóstico de hoy en main.")
        aviso = " ".join(filter(None, [aviso, "Falta el pronóstico de hoy en main."]))
    with tempfile.TemporaryDirectory() as tmp:
        p = Path(tmp) / "validacion.png"
        grafica.diaria(x, p)
        telegram.imagen(p, pie(x) + (f"\nAviso: {aviso}" if aviso else ""))


if __name__ == "__main__":
    correr(main)
