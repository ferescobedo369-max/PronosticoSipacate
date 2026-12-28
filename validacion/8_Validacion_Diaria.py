"""Corrida diaria (8:00): actualiza estaciones, métricas y probabilidad, y envía la imagen
con la interpretación y la decisión sugerida, a tiempo para las recomendaciones de las 9:00."""
import os
import tempfile
import time
from pathlib import Path

import pandas as pd

import calibracion
import config as c
import ensamble
import grafica
import interpretacion
import metricas as m
import redmet
import telegram
from seguro import correr


def esperar(hora):
    """Espera hasta esa hora de Guatemala (el horario de GitHub no es puntual). Si ya pasó, sigue."""
    if hora:
        falta = (pd.Timestamp(f"{pd.Timestamp.now(tz=c.TZ):%Y-%m-%d} {hora}", tz=c.TZ) - pd.Timestamp.now(tz=c.TZ)).total_seconds()
        if falta > 0:
            print(f"Esperando {falta / 60:.0f} min hasta las {hora}.")
            time.sleep(falta)


def preparar(ahora, series, recientes, prob, tabla):
    """Reúne lo que muestran la imagen y el pie.
    Por la mañana evalúa la ventana de ayer y decide para hoy; después de las 16:00, evalúa hoy y decide para mañana."""
    hoy = ahora.normalize()
    tarde = ahora.hour > c.VENTANA[1]
    dia_eval, k_dec = (hoy, 1) if tarde else (hoy - pd.DateOffset(days=1), 0)
    corridas = [m.pronostico(hoy - pd.DateOffset(days=k)) for k in range(3)]
    dias = []
    for k in range(3):
        dia = hoy + pd.DateOffset(days=k)
        v = m.ventana(prob, dia)["prob_favorable"] if prob is not None else pd.Series(dtype=float)
        r = m.resumen(tabla[tabla["anticipacion"] == k]) if len(tabla) else None
        hist, des, p = r["acierto"] if r else None, m.desacuerdo(dia, corridas), v.mean() if len(v) else None
        dias.append({"dia": dia, "prob": p, "min": v.min() if len(v) else None, "hist": hist,
                     "desacuerdo": des, "confianza": m.confianza(p, hist, des)})
    eval_t = tabla[(tabla["fecha"] == f"{dia_eval:%Y-%m-%d}") & (tabla["anticipacion"] == 0)] if len(tabla) else tabla
    rel = interpretacion.relacion(eval_t, dia_eval, recientes, corridas[0], ahora)
    d = dias[k_dec]
    dec = interpretacion.decidir(corridas[0], d["prob"], d["dia"], rel["nivel"], d["desacuerdo"])
    return {"ahora": ahora, "hoy": hoy, "corridas": corridas, "series": series, "prob": prob, "dias": dias,
            "dia_eval": dia_eval, "eval_t": eval_t, "resumen": m.resumen(tabla), "relacion": rel,
            "decision": dec, "dia_dec": d["dia"]}


def pie(x):
    icono = {"verde": "✅", "amarillo": "⚠️", "rojo": "⛔", "gris": "❔"}[x["decision"]["color"]]
    r, d = x["relacion"], x["decision"]
    return "\n".join([f"VALIDACIÓN {x['ahora']:%d/%m/%Y %H:%M} · uso interno", "",
                      f"📊 ¿Hay relación? {r['nivel']}", r["texto"], "",
                      f"{icono} Decisión para el {grafica.fecha(x['dia_dec']).lower()}: {d['titulo']}", d["texto"], d["zonas"], "",
                      interpretacion.AVISO])


def main():
    redmet.exigir_formato()
    esperar(os.environ.get("ESPERAR_HASTA", "").strip())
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
    x = preparar(ahora, series, recientes, prob, tabla)
    if x["corridas"][0] is None:
        print("AVISO: falta el pronóstico de hoy en main.")
        aviso = " ".join(filter(None, [aviso, "Falta el pronóstico de hoy en main."]))
    prueba = ""
    if ahora.hour < c.VENTANA[0]:        # solo cuenta si se predice antes de la ventana
        pc = calibracion.predecir(recientes, hoy)
        if pc is not None:
            calibracion.registrar(pc)
            prueba = "\n\n" + calibracion.linea(pc, calibracion.marcador({e: redmet.por_hora(s) for e, s in series.items()}))
    with tempfile.TemporaryDirectory() as tmp:
        p = Path(tmp) / "validacion.png"
        grafica.diaria(x, p)
        telegram.imagen(p, pie(x) + prueba + (f"\nAviso: {aviso}" if aviso else ""))


if __name__ == "__main__":
    correr(main)
