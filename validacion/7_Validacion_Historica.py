"""Histórico. Uso: python 7_Validacion_Historica.py descargar | analizar | corridas | entrenar"""
import sys
import tempfile
import time
from pathlib import Path

import pandas as pd

import config as c
import corridas
import grafica
import metricas as m
import mos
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
    f = corridas.actualizar(pd.Timestamp.now(tz=c.TZ).tz_localize(None).normalize(), minutos=6)
    d = corridas.leer()
    print(f"Corridas guardadas: {d['corrida'].nunique()}. No disponibles: {len(f)} {f[:15]}")
    print("Porcentaje sin dato por variable:", (100 * d.isna().mean()).round(1).to_dict())


def entrenar():
    """Elige el método con datos hasta jun-2026, lo examina con los posteriores y guarda el modelo titular."""
    obs = mos.observado()
    datos = mos.preparar(obs)
    t = mos.validar(datos, obs)
    ev = t[t["hora"].isin(mos.HORAS_EVAL)]
    sel, exa = ev[ev["corrida"] < mos.EXAMEN], ev[ev["corrida"] >= mos.EXAMEN]
    rs = mos.resumen(sel)
    met = rs[rs["metodo"].isin(mos.METODOS)].sort_values("error_vector")["metodo"].iloc[0]
    v = exa[exa["hora"].between(*c.VENTANA)]
    partes = [("Selección 9–17 h", sel), ("Examen 9–17 h", exa), ("Examen ventana 12–16 h", v)]
    partes += [(f"Examen, {n}", exa[exa["lead"] == k]) for k, n in enumerate(("hoy", "mañana", "pasado mañana"))]
    partes += [(f"Examen, {i['nombre']}", exa[exa["estacion"] == e]) for e, i in c.ESTACIONES.items()]
    partes += [("Examen, zafra nov-dic", exa[exa["corrida"] >= "2026-11-01"]),
               ("Zafra ene-abr 2026 (selección)", sel[(sel["corrida"] >= "2026-01-01") & (sel["corrida"] < "2026-05-01")])]
    tab = pd.concat([mos.resumen(z).assign(parte=n) for n, z in partes if len(z)])
    mej = pd.DataFrame([{"parte": n, "metodo": met, **mos.mejora(z, met, b)} for n, z in partes if len(z)
                        for b in ("ECMWF original", "Climatología", "Persistencia")])
    c.RESULTADOS.mkdir(exist_ok=True)
    tab.to_csv(c.RESULTADOS / "mos_evaluacion.csv", index=False)
    mej.to_csv(c.RESULTADOS / "mos_mejora.csv", index=False)
    pd.set_option("display.width", 250, "display.max_columns", 40)
    print(tab.to_string(index=False))
    print(mej.drop(columns="metodo").to_string(index=False))
    b = pd.cut(exa[f"{met}|p"], [0, .2, .5, .7, .8, .9, .95, 1.001], right=False)
    conf = exa.groupby(b, observed=True).agg(p=(f"{met}|p", "mean"), y=("y_fav", "mean"), n=("y_fav", "size")).reset_index(drop=True)
    print("Fiabilidad de la probabilidad:"); print(conf.round(3).to_string(index=False))
    conf.to_csv(c.RESULTADOS / "mos_fiabilidad.csv", index=False)
    modelo = mos.ajustar_final(datos, met, pd.Timestamp.now(tz=c.TZ).tz_localize(None).normalize())
    # Rango del 80 % de la velocidad, con los errores de los bloques de selección; se comprueba en el examen
    err = (sel["y_vel"] - sel[f"{met}|vel"]).groupby([sel["estacion"], sel["hora"]]).quantile([.1, .9]).unstack()
    q = err.reindex(pd.MultiIndex.from_frame(exa[["estacion", "hora"]])).to_numpy() + exa[[f"{met}|vel"]].to_numpy()
    print(f"Rango del 80 % de la velocidad: contiene {100 * ((exa['y_vel'] >= q[:, 0]) & (exa['y_vel'] <= q[:, 1])).mean():.0f} % en el examen")
    modelo["rango"] = err
    mos.guardar(modelo, "titular")
    (mos.DIR_MODELOS / "aspirante.enc").unlink(missing_ok=True)
    print(f"Método elegido: {met}. Modelo titular guardado.")
    with tempfile.TemporaryDirectory() as tmp:
        p = Path(tmp) / "examen.png"
        grafica.examen(tab, mej, conf, met, exa["corrida"].nunique(), p)
        m1 = mej[(mej["parte"] == "Examen 9–17 h") & (mej["comparado_con"] == "ECMWF original")].iloc[0]
        telegram.imagen(p, f"PRONÓSTICO CALIBRADO · examen con {exa['corrida'].nunique()} días que no usó para aprender\n"
                           f"Frente al ECMWF original: error de dirección {-m1['dir_mejora']:+.0f} %, error de velocidad {-m1['vel_mejora']:+.0f} %\n"
                           "Sigue en validación: no cambia el pronóstico oficial.")


if __name__ == "__main__":
    accion = {"descargar": descargar, "analizar": analizar, "entrenar": entrenar, "corridas": bajar_corridas}.get(sys.argv[1] if len(sys.argv) > 1 else "")
    if not accion:
        sys.exit("Uso: descargar | analizar | corridas | entrenar")
    correr(accion)
