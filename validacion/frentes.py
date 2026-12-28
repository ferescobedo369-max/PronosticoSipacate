"""¿Hay frente frío o se aproxima? Junta NOAA, INSIVUMEH y el ensamble ECMWF, y lo cruza con el calibrado.

NOAA: el texto «Tropical Weather Discussion» está en pausa del 1-dic-2026 a mayo de 2027. En su lugar se usan
las posiciones codificadas de los frentes (WPC, CODSUS), que permiten medir la distancia a Sipacate, y los
boletines marinos del Golfo y el Caribe (OFFNT4 y OFFNT3).

Reutiliza las funciones de la rama validacion-frentes (solo lectura). Toda fuente vencida se descarta y se avisa:
una fuente que no se pudo leer nunca cuenta como «no hay frente»."""
import importlib.util
import io
import os
import re
from pathlib import Path

import numpy as np
import pandas as pd

import config as c

DIR = Path(os.environ.get("DIR_FRENTES") or c.BASE.parent / "_frentes")
HORAS_VIGENCIA_NOAA = 18
INSIV_FUERTE = ["frente frío", "frente frio", "empuje de aire frío", "empuje de aire frio", "aire frío", "aire frio",
                "nortes", "norte fuerte", "norte moderado a fuerte"]
NIEGA = r"\b(no se (espera|prev[eé]|pronostica)|sin (frente|presencia)|se disip[aó]|fuera del pa[ií]s)"
MES_EN = {m: i for i, m in enumerate("Jan Feb Mar Apr May Jun Jul Aug Sep Oct Nov Dec".split(), 1)}
TITULO = {"hay": "PRESENCIA DE FRENTE FRÍO", "aprox": "FRENTE FRÍO EN LAS CERCANÍAS DE GUATEMALA", "vigilar": "FRENTE FRÍO DISTANTE, EN SEGUIMIENTO",
          "no": "SIN PRESENCIA DE FRENTE FRÍO", "sin": "PRESENCIA DE FRENTE FRÍO SIN CONFIRMAR"}
ACCION = {"hay": "Se recomienda revisar los mapas y emitir el boletín.",
          "aprox": "Se recomienda revisar los mapas y preparar el boletín.",
          "vigilar": "Todavía está lejos, por ahora solo se le da seguimiento.",
          "no": "No hay necesidad de enviar boletín por frente frío.",
          "sin": "Hoy no todas las fuentes están actualizadas, conviene revisar los mapas antes de tomar una decisión."}


def _modulo():
    p = DIR / "8_Validacion_Frentes.py"
    s = importlib.util.spec_from_file_location("frentes_icc", p)
    m = importlib.util.module_from_spec(s)
    s.loader.exec_module(m)
    return m


def fecha_noaa(txt):
    """'1028 PM EST Sun Dec 27 2026' → hora de Guatemala."""
    m = re.search(r"\b(\d{1,2}?)(\d{2}) (AM|PM) (EST|EDT|CST|CDT|AST) \w{3} (\w{3}) (\d{1,2}) (20\d\d)", txt, re.I)
    if not m or m.group(5).title() not in MES_EN:
        return None
    h, mi, ap, z, mes, d, a = m.groups()
    dif = {"EST": 5, "EDT": 4, "CST": 6, "CDT": 5, "AST": 4}[z.upper()]
    t = pd.Timestamp(int(a), MES_EN[mes.title()], int(d), int(h) % 12 + (12 if ap.upper() == "PM" else 0), int(mi), tz="UTC")
    return (t + pd.Timedelta(hours=dif)).tz_convert(c.TZ)


URL_FRENTES = ["https://www.wpc.ncep.noaa.gov/discussions/codsus"]
URL_MARINOS = {"Golfo de México": ["https://www.nhc.noaa.gov/text/MIAOFFNT4.shtml", "https://tgftp.nws.noaa.gov/data/raw/fz/fznt24.knhc.off.nt4.txt"],
               "Caribe": ["https://www.nhc.noaa.gov/text/MIAOFFNT3.shtml", "https://tgftp.nws.noaa.gov/data/raw/fz/fznt23.knhc.off.nt3.txt"]}
SIPACATE = (13.92, 91.15)          # latitud norte y longitud oeste
KM_ENCIMA, KM_CERCA, KM_LEJOS = 250, 900, 1800


def frentes_codificados(txt):
    """[(tipo, [(lat, lon oeste), …])]. Código: 2 cifras de latitud y 2 o 3 de longitud."""
    t = re.split(r"\bVALID\b", txt, maxsplit=1)[-1]
    res = []
    for m in re.finditer(r"\b(COLD|STNRY|WARM|OCFNT|TROF|HIGHS|LOWS)\b((?:\s+(?:WK|MDT|STG|\d{4,5}))+)", t):
        p = [(int(x[:2]), int(x[2:])) for x in re.findall(r"\d{4,5}", m.group(2))]
        if m.group(1) in ("COLD", "STNRY", "OCFNT") and p:
            res.append((m.group(1), p))
    return res


def km(a, b):
    la, lo, lb, lp = np.deg2rad([a[0], a[1], b[0], b[1]])
    q = np.sin((lb - la) / 2) ** 2 + np.cos(la) * np.cos(lb) * np.sin((lp - lo) / 2) ** 2
    return 12742 * np.arcsin(np.sqrt(q))


def distancia(fr):
    """Kilómetros de Sipacate al frente más cercano (siguiendo la línea entre puntos)."""
    d = [km(SIPACATE, (a[0] + (b[0] - a[0]) * k, a[1] + (b[1] - a[1]) * k))
         for _, p in fr for a, b in zip(p, p[1:] or p) for k in np.linspace(0, 1, 11)]
    return float(min(d)) if d else None


def leer_noaa(f, ahora):
    """Distancia al frente y frases de los boletines marinos. Lo vencido se descarta."""
    r = {"km": None, "frases": [], "temporal": [], "fecha": None, "vigente": False}
    t, _ = f.leer_twd(URL_FRENTES)
    d = fecha_noaa(re.sub(r"<[^>]+>", " ", t)) if t else None
    print("NOAA frentes codificados:", "sin respuesta" if d is None else f"emitido {d:%d/%m/%Y %H:%M}")
    if d is not None:
        r["fecha"], r["vigente"] = d, (ahora - d).total_seconds() / 3600 <= HORAS_VIGENCIA_NOAA
        fr = frentes_codificados(re.sub(r"<[^>]+>", " ", t))
        r["vigente"] &= len(fr) >= 3                 # si cambiara el formato, no se da por leído
        if r["vigente"]:
            r["km"] = distancia(fr)
            # las coordenadas suelen cortarse cerca de 18° N aunque el mapa dibuje el frente más al sur
            r["corta"] = r["km"] is not None and any(min(q[0] for q in p) <= 19 and distancia([(k, p)]) <= r["km"] + 1 for k, p in fr)
    for zona, urls in URL_MARINOS.items():
        t, _ = f.leer_twd(urls)
        d = fecha_noaa(t) if t else None
        print(f"NOAA {zona}:", "sin respuesta" if d is None else f"emitido {d:%d/%m/%Y %H:%M}")
        if d is None or (ahora - d).total_seconds() / 3600 > HORAS_VIGENCIA_NOAA:
            continue
        m = re.search(r"\.SYNOPSIS\.\.\.(.+?)\$\$", t, re.S)
        s = re.sub(r"\s+", " ", m.group(1)) if m else ""
        r["frases"] += [f.resumen_es(x) for x in re.split(r"(?<=[.!?])\s+", s) if re.search(r"(cold|stationary) front", x, re.I)][:2]
        if re.search(r"gale", s, re.I):
            r["temporal"].append(zona)
    return r


HISTORIAL = c.RESULTADOS / "frentes.csv"


def tendencia(d, ahora):
    """Compara con la distancia de la revisión de ayer y guarda la de hoy."""
    v = pd.read_csv(HISTORIAL) if HISTORIAL.exists() else pd.DataFrame(columns=["dia", "km"])
    ay = v.loc[v["dia"] == f"{ahora - pd.Timedelta(days=1):%Y-%m-%d}", "km"]
    if d is not None:
        n = pd.DataFrame([{"dia": f"{ahora:%Y-%m-%d}", "km": round(d)}])
        v = v[v["dia"] != n["dia"][0]]
        (pd.concat([v, n]) if len(v) else n).to_csv(HISTORIAL, index=False)
    if d is None or ay.empty or np.isnan(ay.iloc[0]):
        return ""
    q = d - ay.iloc[0]
    return f" El día anterior se ubicaba a {ay.iloc[0]:.0f} km, por lo que " + ("se aproxima." if q < -100 else "se aleja." if q > 100 else "se mantiene casi en la misma posición.")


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
    p, p0, d = prob or 0, prob_hoy or 0, noaa["km"] if noaa["km"] is not None else 1e9
    if d <= KM_ENCIMA or p0 >= 90 or (ins["frases"] and (d <= KM_CERCA or p0 >= 50)):
        return "hay"
    if ins["frases"] or d <= KM_CERCA or p >= 40:
        return "aprox"
    if not (noaa["vigente"] and ins["vigente"]):
        return "sin"
    return "vigilar" if d <= KM_LEJOS or p >= 10 else "no"


def mapa(f, ruta):
    """Mapa de la NOAA ampliado a Centroamérica y el Golfo, con Sipacate marcado."""
    from PIL import Image, ImageDraw, ImageFont
    if not f.descargar_imagen(f.URL_MAPA_NOAA, str(ruta)):
        return False
    im = Image.open(ruta).convert("RGB")
    if im.size == (2448, 1584):                      # si cambiara el tamaño, se manda completo
        x0, y0, k = 900, 500, 2.6
        im = im.crop((x0, y0, 1420, 930)).resize((1352, 1118), Image.LANCZOS)
        x, y = (1095 - x0) * k, (835 - y0) * k
        d = ImageDraw.Draw(im)
        d.ellipse((x - 11, y - 11, x + 11, y + 11), fill="#d1403f", outline="white", width=3)
        from matplotlib import font_manager
        ft = ImageFont.truetype(font_manager.findfont("DejaVu Sans:bold"), 26)
        d.text((x - 20, y + 16), "Sipacate", font=ft, fill="#d1403f", anchor="rt", stroke_width=4, stroke_fill="white")
        im.save(ruta)
    return True


def revisar(ahora, carpeta):
    """Estado, texto de fuentes e imágenes [(ruta, pie)]."""
    r = {"estado": "sin", "fuentes": [], "imagenes": []}
    try:
        f = _modulo()
    except Exception as e:
        print(f"Frentes: no se pudo cargar el módulo ({type(e).__name__}).")
        return r
    noaa = {"km": None, "frases": [], "temporal": [], "fecha": None, "vigente": False}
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
        s.append(f"NOAA: la posición de los frentes no está actualizada ({fe(noaa['fecha'])}); se recomienda consultar el mapa.")
    else:
        d = noaa["km"]
        s.append("NOAA: " + (f"el frente más cercano se ubica a unos {round(d, -1):.0f} km de Sipacate" + (" o menos, ya que el mapa puede mostrarlo más al sur." if noaa.get("corta") else ".") + tendencia(d, ahora) if d is not None and d <= KM_LEJOS
                             else "no se registran frentes a menos de 1,800 km." + (tendencia(d, ahora) and "")))
    if noaa["frases"]:
        s.append("NOAA, boletín marino: " + noaa["frases"][0] + "." + (f" Se reporta viento de temporal en {', '.join(noaa['temporal'])}." if noaa["temporal"] else ""))
    r["prob"], r["insiv"], r["km"] = total, bool(ins["frases"]), noaa["km"]
    s.append(f"INSIVUMEH ({fe(ins['fecha'])}): " + (f"«{ins['frases'][0]}»" if ins["frases"] else "no reporta frente frío ni ingreso de aire frío." if ins["vigente"]
                                                   else "no se dispone de un pronóstico actualizado."))
    s.append("Modelo ECMWF: " + ("sin dato disponible." if total is None else f"{total:.0f} % de probabilidad de llegada a Sipacate en los próximos 5 días."))
    m = Path(carpeta) / "noaa.png"
    if mapa(f, m):
        r["imagenes"].append((m, "Mapa de superficie de la NOAA. El frente frío se representa con una línea azul con triángulos y el frente estacionario con azul y rojo. "
                                 f"La ubicación de Sipacate es una referencia agregada.\nFuente: {f.URL_MAPA_NOAA}"))
    g = Path(carpeta) / "insivumeh.png"
    if 7 <= ahora.hour < 17 and f.descargar_imagen(f.URL_SAT_INSIVUMEH, str(g)):
        r["imagenes"].append((g, f"Imagen satelital de Guatemala, INSIVUMEH.\nPronóstico oficial: {f.URL_PRONOSTICO_INSIVUMEH}"))
    elif f.descargar_animacion(f.URL_ANIM_IR_CA, str(Path(carpeta) / "ir.gif")):      # de noche: último cuadro del infrarrojo
        from PIL import Image
        im = Image.open(Path(carpeta) / "ir.gif")
        im.seek(getattr(im, "n_frames", 1) - 1)
        im.convert("RGB").save(g)
        r["imagenes"].append((g, f"Imagen satelital infrarroja de Centroamérica, INSIVUMEH.\nPronóstico oficial: {f.URL_PRONOSTICO_INSIVUMEH}"))
    print("Frentes:", r["estado"], "|", " ".join(s))
    return r


# ---------- Efecto en las quemas ----------
def cambio_direccion(cal, dia, nombres):
    """¿El viento puede ir hacia el Pacífico entre 11:30 y 16:00? Con la probabilidad calibrada."""
    import semaforo
    p = cal["pred"]
    p = p[p["fecha"].dt.normalize().eq(dia) & p["hora"].isin(semaforo.HORAS)]
    if p.empty:
        return ["No se dispone de pronóstico calibrado para este día."]
    fin = {12: "12:30", 13: "13:30", 14: "14:30", 15: "15:30", 16: "16:00"}
    ini = {12: "11:30", 13: "12:30", 14: "13:30", 15: "14:30", 16: "15:30"}
    l = []
    for e, g in p.sort_values("hora").groupby("estacion", sort=False):
        mal = g[g["p"] < semaforo.P_INICIO]
        rum = semaforo.mos.rumbo_de(g["u"].mean(), g["v"].mean())
        import interpretacion
        va = interpretacion.rumbo(pd.Series([rum]))
        l.append(f"- {nombres[e]}: viento hacia el {va}. " + ("Se mantiene favorable en todo el horario." if mal.empty else
                 f"Entre las {ini[mal['hora'].min()]} y las {fin[mal['hora'].max()]} puede cambiar hacia el Pacífico, con hasta {100 * (1 - mal['p'].min()):.0f} % de probabilidad."))
    malas = (p["p"] < semaforo.P_INICIO).any()
    return ["Dirección del viento entre las 11:30 y las 16:00: " + ("puede cambiar en parte del horario." if malas else "no se esperan cambios."), *l]


def mensaje(fr, ahora, fecha_txt, efecto):
    e = fr["estado"]
    acc = ACCION[e]
    if e == "aprox" and not fr.get("insiv") and fr.get("prob") is not None and fr["prob"] < 10:
        acc = "El modelo no muestra que llegue a Sipacate y el INSIVUMEH tampoco lo reporta, por ahora solo se le da seguimiento."
    return "\n".join([TITULO[e], f"{fecha_txt} · {ahora:%d/%m/%Y %H:%M} · uso interno", acc, "", *[f"- {x}" for x in fr["fuentes"]], "",
                      "Es favorable cuando el viento va hacia tierra adentro (norte) y no favorable cuando va hacia el Pacífico (sur).", *efecto,
                      *(["", "Con un frente cerca el pronóstico puede variar más, por lo que conviene revisar las estaciones antes de iniciar las quemas."]
                        if e in ("hay", "aprox") else [])])
