"""Corrida diaria (8:00): actualiza estaciones, métricas y probabilidad, y envía la imagen
con la interpretación y la decisión sugerida, a tiempo para las recomendaciones de las 9:00."""
import os
import tempfile
import time
from pathlib import Path

import pandas as pd

import config as c
import ensamble
import frentes
import grafica
import interpretacion
import metricas as m
import mos
import redmet
import seguimiento
import semaforo
import telegram
from seguro import correr


def esperar(hora):
    """Espera hasta esa hora de Guatemala (el horario de GitHub no es puntual). Si ya pasó, sigue."""
    if hora:
        falta = (pd.Timestamp(f"{pd.Timestamp.now(tz=c.TZ):%Y-%m-%d} {hora}", tz=c.TZ) - pd.Timestamp.now(tz=c.TZ)).total_seconds()
        if falta > 0:
            print(f"Esperando {falta / 60:.0f} min hasta las {hora}.")
            time.sleep(falta)


def del_calibrado(cal):
    """Promedio de las estaciones, por hora: tabla como la del pronóstico original más la probabilidad."""
    g = cal["pred"].groupby("fecha")
    q = g[["u", "v", "vel", "p"]].mean()
    q["dir"], q["pmin"] = mos.rumbo_de(q["u"], q["v"]), g["p"].min()
    q = q.join(cal["pred"].pivot(index="fecha", columns="estacion", values="vel").add_prefix("vel_"))
    q.index = q.index.tz_localize(c.TZ)
    return q


def preparar(ahora, series, recientes, prob, tabla, cal=None, frente="no"):
    """Reúne lo que muestran la imagen y el pie.
    Por la mañana evalúa la ventana de ayer y decide para hoy; después de las 16:00, evalúa hoy y decide para mañana."""
    hoy = ahora.normalize()
    tarde = ahora.hour > c.VENTANA[1]
    dia_eval, k_dec = (hoy, 1) if tarde else (hoy - pd.DateOffset(days=1), 0)
    corridas = [m.pronostico(hoy - pd.DateOffset(days=k)) for k in range(3)]
    dias = []
    pc = del_calibrado(cal) if cal else None
    if pc is not None:          # la probabilidad calibrada con las estaciones reemplaza a la del ensamble
        prob = pc.assign(prob_favorable=100 * pc["p"], prob_min=100 * pc["pmin"])
    for k in range(3):
        dia = hoy + pd.DateOffset(days=k)
        v = m.ventana(prob, dia)["prob_favorable"] if prob is not None else pd.Series(dtype=float)
        r = m.resumen(tabla[tabla["anticipacion"] == k]) if len(tabla) else None
        hist, des, p = r["acierto"] if r else None, m.desacuerdo(dia, corridas), v.mean() if len(v) else None
        dias.append({"dia": dia, "prob": p, "min": (m.ventana(prob, dia)["prob_min"].min() if pc is not None else v.min()) if len(v) else None, "hist": hist,
                     "desacuerdo": des, "confianza": m.confianza(p, hist, des)})
    eval_t = tabla[(tabla["fecha"] == f"{dia_eval:%Y-%m-%d}") & (tabla["anticipacion"] == 0)] if len(tabla) else tabla
    rel = interpretacion.relacion(eval_t, dia_eval, recientes, corridas[0], ahora)
    d = dias[k_dec]
    dec = interpretacion.decidir(corridas[0] if pc is None else pc, d["prob"], d["dia"], rel["nivel"], d["desacuerdo"], pc is not None)
    if cal:        # semáforo: ¿el horario establecido coincide con lo calibrado?
        dec = semaforo.decidir(cal, d["dia"].tz_localize(None), {e: i["nombre"] for e, i in c.ESTACIONES.items()}) or dec
    if frente == "hay":
        dec = {**dec, "color": "rojo", "titulo": "HAY FRENTE FRÍO: NO CONFIRMAR QUEMAS SIN REVISAR",
               "texto": "Seguir el protocolo del ICC. Por el viento, sin contar el frente: " + dec["texto"]}
    elif frente == "aprox":
        dec = {**dec, "color": "amarillo" if dec["color"] == "verde" else dec["color"], "texto": "Se aproxima un frente frío: revisar las estaciones antes de encender. " + dec["texto"]}
    return {"ahora": ahora, "hoy": hoy, "corridas": corridas, "series": series, "prob": prob, "dias": dias,
            "dia_eval": dia_eval, "eval_t": eval_t, "resumen": m.resumen(tabla), "relacion": rel,
            "decision": dec, "dia_dec": d["dia"], "cal": pc,
            "marcador": seguimiento.marcador(cal["obs"]) if cal else None}


def marcador(e):
    if not e or e["Titular"]["dias"] < 3:
        return []
    a, b = e["ECMWF original"], e["Titular"]
    return ["", f"🧪 {b['dias']} días de prueba · error de dirección: original {a['dir']:.0f}°, calibrado {b['dir']:.0f}° · "
                f"velocidad: {a['vel']:.1f} y {b['vel']:.1f} km/h"]


def pie(x):
    icono = {"verde": "🟢", "amarillo": "🟡", "rojo": "🔴", "gris": "❔"}[x["decision"]["color"]]
    r, d = x["relacion"], x["decision"]
    raras = d.get("raras") or []
    zonas = d["zonas"].split(" Atípico:")[0]
    return "\n".join([f"VALIDACIÓN {x['ahora']:%d/%m/%Y %H:%M} · uso interno", "",
                      f"{icono} {grafica.fecha(x['dia_dec'])}: {d['titulo']}", f"👉 {d['texto']}", zonas,
                      *([f"⚠️ Condiciones atípicas: {'; '.join(raras)}."] if raras else []), "",
                      f"📊 ¿El ECMWF coincidió con las estaciones? {r['nivel']}. {r['texto']}", *marcador(x["marcador"]), "",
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
    dia, ya = hoy.tz_localize(None), ahora.tz_localize(None)
    cal = seguimiento.pronosticar(dia, ya)
    nota = seguimiento.revisar_modelo(dia, cal["obs"]) if cal else None
    with tempfile.TemporaryDirectory() as tmp:      # 1) frente frío: mensaje, mapa NOAA e imagen del INSIVUMEH
        fr = frentes.revisar(ahora, tmp)
        x = preparar(ahora, series, recientes, prob, tabla, cal, fr["estado"])
        ef = (frentes.cambio_direccion(cal, x["dia_dec"].tz_localize(None), {e: i["nombre"] for e, i in c.ESTACIONES.items()})
              if cal else ["Hoy no hay pronóstico calibrado."])
        telegram.texto(frentes.mensaje(fr, ahora, grafica.fecha(x["dia_dec"]), ef))
        for ruta, leyenda in fr["imagenes"]:
            telegram.imagen(ruta, leyenda)
    if not cal:
        aviso = " ".join(filter(None, [aviso, "Hoy no hay pronóstico calibrado: se usa el original."]))
    if x["corridas"][0] is None:
        print("AVISO: falta el pronóstico de hoy en main.")
        aviso = " ".join(filter(None, [aviso, "Falta el pronóstico de hoy en main."]))
    with tempfile.TemporaryDirectory() as tmp:
        p = Path(tmp) / "validacion.png"
        grafica.diaria(x, p)
        telegram.imagen(p, pie(x) + (f"\nModelo: {nota}" if nota else "") + (f"\nAviso: {aviso}" if aviso else ""))
        if cal:
            q = Path(tmp) / "estaciones.png"
            grafica.por_estacion(x, cal["pred"], q)
            telegram.imagen(q, "Dirección y velocidad por estación: puntos = medido, línea punteada = ECMWF original, "
                               "línea gruesa = calibrado, franja = rango esperado.")


if __name__ == "__main__":
    correr(main)
