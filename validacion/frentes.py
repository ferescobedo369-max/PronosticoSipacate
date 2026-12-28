"""¿Hay frente frío o se aproxima? Junta NOAA, INSIVUMEH y el ensamble ECMWF, y lo cruza con el calibrado.
Reutiliza las funciones de la rama validacion-frentes (solo lectura). Toda fuente vencida se descarta y se avisa:
una fuente que no se pudo leer nunca cuenta como «no hay frente»."""
import importlib.util
import io
import os
import re
from pathlib import Path

import pandas as pd

import config as c

DIR = Path(os.environ.get("DIR_FRENTES") or c.BASE.parent / "_frentes")
HORAS_VIGENCIA_NOAA = 18
INSIV_FUERTE = ["frente frío", "frente frio", "empuje de aire frío", "empuje de aire frio", "aire frío", "aire frio",
                "nortes", "norte fuerte", "norte moderado a fuerte"]
NIEGA = r"\b(no se (espera|prev[eé]|pronostica)|sin (frente|presencia)|se disip[aó]|fuera del pa[ií]s)"
MES_EN = {m: i for i, m in enumerate("Jan Feb Mar Apr May Jun Jul Aug Sep Oct Nov Dec".split(), 1)}
TITULO = {"hay": "🔴 HAY FRENTE FRÍO", "aprox": "🟠 SE APROXIMA UN FRENTE FRÍO", "vigilar": "🟡 FRENTE LEJOS: DAR SEGUIMIENTO",
          "no": "🟢 SIN FRENTE FRÍO", "sin": "❔ NO SE PUDO CONFIRMAR SI HAY FRENTE FRÍO"}
ACCION = {"hay": "Revisa los mapas y manda boletín.", "aprox": "Revisa los mapas y ten listo el boletín.",
          "vigilar": "Todavía no es para boletín. Revisar de nuevo mañana.", "no": "No hace falta boletín por frente frío.",
          "sin": "Faltan fuentes al día: revisa los mapas antes de decidir."}


def _modulo():
    p = DIR / "8_Validacion_Frentes.py"
    s = importlib.util.spec_from_file_location("frentes_icc", p)
    m = importlib.util.module_from_spec(s)
    s.loader.exec_module(m)
    return m


def fecha_noaa(txt):
    """'0015 UTC Tue Dec 01 2026' → fecha en hora de Guatemala."""
    m = re.search(r"\b(\d{4}) UTC \w{3} (\w{3}) (\d{1,2}) (20\d\d)", txt)
    if not m or m.group(2) not in MES_EN:
        return None
    h, mes, d, a = m.groups()
    return pd.Timestamp(int(a), MES_EN[mes], int(d), int(h[:2]), int(h[2:]), tz="UTC").tz_convert(c.TZ)


def leer_noaa(f, ahora):
    """Frases vigentes sobre frentes. Prueba todas las direcciones y se queda con la emisión más reciente."""
    r = {"cerca": [], "lejos": [], "tehuantepec": False, "fecha": None, "vigente": False}
    for zona, urls in f.URLS_TWD.items():
        op = []
        for u in urls:
            t, _ = f.leer_twd([u])
            d = fecha_noaa(t) if t else None
            print(f"NOAA {zona}: {u.split('/')[2]} emitido {d:%d/%m/%Y %H:%M}" if d is not None else f"NOAA {zona}: {u.split('/')[2]} sin fecha o sin respuesta")
            if d is not None:
                op.append((d, t))
        if not op:
            continue
        d, t = max(op, key=lambda x: x[0])
        r["fecha"] = max(filter(None, [r["fecha"], d]))
        if (ahora - d).total_seconds() / 3600 > HORAS_VIGENCIA_NOAA:
            continue
        if zona.startswith("Atl"):
            r["vigente"] = True
        for x in f.frases_frente(t):
            y = x.lower()
            if "gulf of california" in y or "special features" in y:
                continue
            if "tehuantepec" in y and re.search(r"gale|strong|storm", y):
                r["tehuantepec"] = True
            if re.search(r"(cold|stationary|stalled) front|frontal boundary", y):
                r["cerca" if any(z in y for z in f.ZONAS_CERCA) else "lejos"].append(f.resumen_es(x))
    return r


def leer_insivumeh(f, ahora):
    """Menciones claras de frente o aire frío en el pronóstico oficial del día."""
    r = {"frases": [], "vigente": False, "fecha": None}
    f.PDF_INSIVUMEH.clear()
    f.texto_pronostico_insivumeh()
    b = f.PDF_INSIVUMEH.get("bytes")
    if not b:
        return r
    from pypdf import PdfReader
    t = re.sub(r"\s+", " ", "\n".join((p.extract_text() or "") for p in PdfReader(io.BytesIO(b)).pages))
    m = re.search(r"(\d{1,2}) de ([a-záéíóú]+) (?:de|del) (20\d\d)", t, re.I)
    if m and m.group(2).lower() in f.MESES_LARGOS:
        d = pd.Timestamp(int(m.group(3)), f.MESES_LARGOS.index(m.group(2).lower()) + 1, int(m.group(1)), tz=c.TZ)
        r["fecha"], r["vigente"] = d, d >= ahora.normalize() - pd.Timedelta(days=1 if ahora.hour < 11 else 0)
    if r["vigente"]:
        r["frases"] = [x.strip() for x in re.split(r"(?<=[.!?])\s+", t) if any(k in x.lower() for k in INSIV_FUERTE)
                       and not re.search(NIEGA, x.lower()) and 15 < len(x) < 400][:3]
    return r


def clasificar(noaa, ins, prob, prob_hoy):
    """Regla de estado. prob: % del ensamble a 5 días (None si no hay)."""
    p, p0 = prob or 0, prob_hoy or 0
    if (ins["frases"] and (noaa["cerca"] or p0 >= 50)) or p0 >= 90:
        return "hay"
    if ins["frases"] or noaa["cerca"] or p >= 40:
        return "aprox"
    if not (noaa["vigente"] and ins["vigente"]):
        return "sin"
    return "vigilar" if noaa["lejos"] or p >= 10 else "no"


def revisar(ahora, carpeta):
    """Estado, texto de fuentes e imágenes [(ruta, pie)]."""
    r = {"estado": "sin", "fuentes": [], "imagenes": []}
    try:
        f = _modulo()
    except Exception as e:
        print(f"Frentes: no se pudo cargar el módulo ({type(e).__name__}).")
        return r
    noaa = {"cerca": [], "lejos": [], "tehuantepec": False, "fecha": None, "vigente": False}
    ins, pr = {"frases": [], "vigente": False, "fecha": None}, None
    for n, k in (("NOAA", lambda: leer_noaa(f, ahora)), ("INSIVUMEH", lambda: leer_insivumeh(f, ahora)),
                 ("ensamble", lambda: f.probabilidad_frente([c.PUNTO], ahora.normalize()))):
        try:
            v = k()
        except Exception as e:
            print(f"Frentes: {n} falló ({type(e).__name__}).")
            continue
        if n == "NOAA":
            noaa = v
        elif n == "INSIVUMEH":
            ins = v
        else:
            pr = v
    total = pr["total"] if pr else None
    r["estado"] = clasificar(noaa, ins, total, next(iter(pr["por_dia"].values())) if pr else None)
    fe = lambda d: "sin fecha" if d is None else f"{d:%d/%m/%Y}"
    s = r["fuentes"]
    if not noaa["vigente"]:
        s.append(f"NOAA: el texto no está al día ({fe(noaa['fecha'])}); guíate por el mapa.")
    else:
        s.append("NOAA: " + (noaa["cerca"][0] + "." if noaa["cerca"] else noaa["lejos"][0] + ", lejos de Guatemala." if noaa["lejos"]
                             else "no menciona frentes en la región.") + (" Norte fuerte en Tehuantepec." if noaa["tehuantepec"] else ""))
    s.append(f"INSIVUMEH ({fe(ins['fecha'])}): " + (f"«{ins['frases'][0]}»" if ins["frases"] else "no menciona frente ni aire frío." if ins["vigente"]
                                                   else "el pronóstico no está al día o no se pudo leer."))
    s.append("Modelo ECMWF: " + ("sin dato." if total is None else f"{total:.0f} % de probabilidad de que llegue a Sipacate en 5 días."))
    m = Path(carpeta) / "noaa.png"
    if f.descargar_imagen(f.URL_MAPA_NOAA, str(m)):
        r["imagenes"].append((m, "NOAA · Mapa de superficie más reciente. Frente frío = línea azul con triángulos."))
    g = Path(carpeta) / "insivumeh.png"
    if 7 <= ahora.hour < 17 and f.descargar_imagen(f.URL_SAT_INSIVUMEH, str(g)):
        r["imagenes"].append((g, f"INSIVUMEH · Satélite de Guatemala, color verdadero.\nPronóstico oficial: {f.URL_PRONOSTICO_INSIVUMEH}"))
    elif f.descargar_animacion(f.URL_ANIM_IR_CA, str(Path(carpeta) / "ir.gif")):      # de noche: último cuadro del infrarrojo
        from PIL import Image
        im = Image.open(Path(carpeta) / "ir.gif")
        im.seek(getattr(im, "n_frames", 1) - 1)
        im.convert("RGB").save(g)
        r["imagenes"].append((g, f"INSIVUMEH · Satélite infrarrojo de Centroamérica.\nPronóstico oficial: {f.URL_PRONOSTICO_INSIVUMEH}"))
    print("Frentes:", r["estado"], "|", " ".join(s))
    return r


# ---------- Efecto en las quemas ----------
def cambio_direccion(cal, dia, nombres):
    """¿El viento puede ir hacia el Pacífico entre 11:30 y 16:00? Con la probabilidad calibrada."""
    import semaforo
    p = cal["pred"]
    p = p[p["fecha"].dt.normalize().eq(dia) & p["hora"].isin(semaforo.HORAS)]
    if p.empty:
        return ["No hay pronóstico calibrado para este día."]
    fin = {12: "12:30", 13: "13:30", 14: "14:30", 15: "15:30", 16: "16:00"}
    ini = {12: "11:30", 13: "12:30", 14: "13:30", 15: "14:30", 16: "15:30"}
    l = []
    for e, g in p.sort_values("hora").groupby("estacion", sort=False):
        mal = g[g["p"] < semaforo.P_INICIO]
        rum = semaforo.mos.rumbo_de(g["u"].mean(), g["v"].mean())
        import interpretacion
        va = interpretacion.rumbo(pd.Series([rum]))
        l.append(f"• {nombres[e]}: hacia el {va}. " + ("Favorable toda la ventana." if mal.empty else
                 f"Puede ir hacia el Pacífico de {ini[mal['hora'].min()]} a {fin[mal['hora'].max()]} (hasta {100 * (1 - mal['p'].min()):.0f} %)."))
    malas = (p["p"] < semaforo.P_INICIO).any()
    return ["¿Puede cambiar la dirección entre 11:30 y 16:00? " + ("SÍ, en parte del horario:" if malas else "No se espera:"), *l]


def mensaje(fr, ahora, fecha_txt, efecto):
    e = fr["estado"]
    return "\n".join([TITULO[e], f"{fecha_txt} · {ahora:%d/%m/%Y %H:%M} · uso interno", f"👉 {ACCION[e]}", "", *[f"• {x}" for x in fr["fuentes"]], "",
                      "Favorable = hacia tierra adentro (norte). No favorable = hacia el Pacífico (sur).", *efecto,
                      *(["", "Con frente frío el calibrado puede fallar más: aún no se ha probado con uno real. Revisa las estaciones antes de encender."]
                        if e in ("hay", "aprox") else [])])
