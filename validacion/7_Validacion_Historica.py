"""Histórico. Uso: python 7_Validacion_Historica.py descargar | analizar | calibrar"""
import sys
import tempfile
import time
from pathlib import Path

import pandas as pd

import calibracion
import config as c
import corridas
import grafica
import metricas as m
import redmet
import telegram
from seguro import correr


def descargar():
    redmet._fernet()                       # avisa antes de descargar si falta la clave
    hoy = pd.Timestamp.now(tz=c.TZ).tz_localize(None)
    fallas = []
    for mes in pd.period_range(c.INICIO_HISTORICO, hoy, freq="M"):
        # Un mes ya guardado no se vuelve a pedir, salvo los dos últimos
        ids = [e for e in c.ESTACIONES if not redmet.ruta(e, mes).exists() or mes >= hoy.to_period("M") - 1]
        if not ids:
            continue
        try:
            tablas = redmet.a_tabla(redmet.pedir(mes.start_time, mes.end_time.floor("min"), ids))
        except redmet.ErrorValidacion as e:
            print(f"{mes}: {e}")
            if "acceso" in str(e) or "secrets" in str(e):
                raise
            fallas.append(str(mes))
            continue
        for est, d in tablas.items():
            redmet.guardar(est, d)
        print(f"{mes}: " + ", ".join(f"{c.ESTACIONES[e]['nombre']} {len(tablas.get(e, []))}" for e in ids) + " registros")
        time.sleep(1)
    for est, i in c.ESTACIONES.items():      # solo fechas: permite ver huecos y retrasos
        meses = sorted(p.name.split("_")[2][:7] for p in c.DATOS.glob(f"estacion_{est}_*.csv.enc"))
        if meses:
            print(f"{i['nombre']}: {len(meses)} meses, de {redmet.leer_mes(est, meses[0])['fecha'].min()} "
                  f"a {redmet.leer_mes(est, meses[-1])['fecha'].max()}")
    if fallas:
        raise redmet.ErrorValidacion(f"Meses sin descargar (volver a correr): {', '.join(fallas)}")


def analizar():
    horarias = {e: redmet.por_hora(redmet.leer(e)) for e in c.ESTACIONES}
    ayer = pd.Timestamp.now(tz=c.TZ).normalize() - pd.DateOffset(days=1)
    dias = pd.date_range(pd.Timestamp(c.INICIO_PRONOSTICOS, tz=c.TZ), ayer, freq="D")
    t = m.acumular(m.calcular(horarias, dias))
    if t.empty:
        raise redmet.ErrorValidacion("No hay días con pronóstico y estación a la vez.")
    print(f"Días comparados: {t['fecha'].nunique()}")
    r = m.resumen(t)
    gv = t[(t["gran_variacion"] == 1) & (t["anticipacion"] == 0)].groupby("fecha")["estacion"].nunique()
    peores = gv.sort_values(ascending=False, kind="stable").head(15).sort_index()
    with tempfile.TemporaryDirectory() as tmp:
        p = Path(tmp) / "analisis.png"
        grafica.analisis(t, horarias, p)
        telegram.imagen(p, f"VALIDACIÓN histórica · {r['dias']} días · acierto {r['acierto']:.0f} % "
                           f"(decir siempre «favorable» daría {r['siempre_fav']:.0f} %)")
    lineas = [f"Horas no favorables observadas: {r['nofav']}; el pronóstico avisó {r['avisadas']} "
              f"y dio {r['falsas']} falsas alarmas (suma de estaciones y anticipaciones).", ""]
    for e, d in t[t["anticipacion"] == 0].groupby("estacion"):
        lineas.append(f"{c.ESTACIONES[e]['nombre']} (mismo día): error de dirección {d['error_dir'].mean():.0f}°, "
                      f"sesgo de velocidad {d['sesgo_vel'].mean():+.1f} km/h, "
                      f"desfase medio de la brisa {d['desfase_brisa'].mean():+.1f} h")
    lineas += ["", "Días con gran variación (n.º de estaciones):",
               ", ".join(f"{pd.Timestamp(f):%d/%m/%y} ({n})" for f, n in peores.items()) or "ninguno"]
    telegram.texto("\n".join(lineas))


def bajar_corridas():
    f = corridas.actualizar(pd.Timestamp.now(tz=c.TZ).tz_localize(None).normalize())
    d = corridas.leer()
    print(f"Corridas guardadas: {d['corrida'].nunique()}. No disponibles: {len(f)} {f[:15]}")
    print("Porcentaje sin dato por variable:", (100 * d.isna().mean()).round(1).to_dict())


def calibrar():
    horarias = {e: redmet.por_hora(redmet.leer(e)) for e in c.ESTACIONES}
    ayer = pd.Timestamp.now(tz=c.TZ).normalize() - pd.DateOffset(days=0 if pd.Timestamp.now(tz=c.TZ).hour > 17 else 1)
    t, ev, br = calibracion.entrenar(horarias, ayer)
    print(ev.to_string(index=False))            # solo conteos agregados
    print(f"Error de velocidad: {(t['pro_vel'] - t['vel_obs']).abs().mean():.1f} -> {(t['vel_cal'] - t['vel_obs']).abs().mean():.1f} km/h")
    print(f"Error de la brisa: {br['antes'].mean():.1f} -> {br['despues'].mean():.1f} h")
    g = ev[ev["periodo"] == "todo"].set_index("modelo")
    o, k = g.loc["Pronóstico original"], g.loc["Calibrado"]
    with tempfile.TemporaryDirectory() as tmp:
        p = Path(tmp) / "calibracion.png"
        grafica.calibracion(t, ev, br, p)
        telegram.imagen(p, f"CALIBRACIÓN en prueba · {t['dia'].nunique()} días, evaluada con días que el modelo no usó\n"
                           f"Horas no favorables avisadas: original {o['avisadas']} de {o['malas']}, calibrado {k['avisadas']} de {k['malas']}\n"
                           f"Falsas alarmas: original {o['falsas']}, calibrado {k['falsas']} (de {k['horas']} horas)")


if __name__ == "__main__":
    accion = {"descargar": descargar, "analizar": analizar, "calibrar": calibrar, "corridas": bajar_corridas}.get(sys.argv[1] if len(sys.argv) > 1 else "")
    if not accion:
        sys.exit("Uso: descargar | analizar | calibrar")
    correr(accion)
