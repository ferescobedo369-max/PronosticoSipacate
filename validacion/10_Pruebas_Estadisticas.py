"""Pruebas estadísticas del pronóstico calibrado. Solo imprime y guarda valores agregados.

Se usan los pronósticos del examen (nov-dic 2026), hechos sin conocer esas fechas. La unidad de análisis es el
DÍA, no la hora: las horas de un mismo día y las 3 estaciones se parecen y contarlas por separado inflaría la certeza.
"""
import tempfile
from pathlib import Path

import numpy as np
import pandas as pd
from scipy import stats
from sklearn.metrics import roc_auc_score

import config as c
import grafica
import mos
import telegram
from seguro import correr

CAL = "Estaciones + ECMWF"
BASES = ["ECMWF original", "Climatología", "Persistencia", "Solo estaciones"]
MED = {"vector": "Conjunto", "dir": "Dirección", "vel": "Velocidad", "brier": "Probabilidad"}
R = 4000


def nw(d, lag=7):
    """Media, error estándar Newey-West (admite que los días seguidos se parezcan) y n."""
    d = np.asarray(d, float)
    e, n = d - d.mean(), len(d)
    s = e @ e / n + 2 * sum((1 - k / (lag + 1)) * (e[k:] @ e[:-k]) / n for k in range(1, lag + 1))
    return d.mean(), np.sqrt(max(s, 1e-12) / n), n


def diebold_mariano(a, b):
    """H0: ambos pronósticos tienen el mismo error. Dos colas, t con n−1 grados de libertad."""
    m, ee, n = nw(b - a)
    return m / ee, 2 * stats.t.sf(abs(m / ee), n - 1)


def holm(p):
    p = np.asarray(p, float)
    o, r, mx = np.argsort(p), np.empty(len(p)), 0
    for i, k in enumerate(o):
        mx = max(mx, min(1, (len(p) - i) * p[k]))
        r[k] = mx
    return r


def remuestreo(t, f, semilla=5):
    """Intervalo del 95 % remuestreando semanas completas."""
    g = [x for _, x in t.groupby((t["corrida"] - t["corrida"].min()).dt.days // 7)]
    rng, v = np.random.default_rng(semilla), []
    for _ in range(600):
        try:
            v.append(f(pd.concat([g[i] for i in rng.integers(0, len(g), len(g))])))
        except ValueError:
            pass
    return np.nanpercentile(v, [2.5, 97.5])


def bondad(o, p):
    r = np.corrcoef(o, p)[0, 1]
    return {"r": r, "NSE": 1 - ((o - p) ** 2).sum() / ((o - o.mean()) ** 2).sum(),
            "KGE": 1 - np.sqrt((r - 1) ** 2 + (p.std() / o.std() - 1) ** 2 + (p.mean() / o.mean() - 1) ** 2),
            "d": 1 - ((o - p) ** 2).sum() / ((abs(p - o.mean()) + abs(o - o.mean())) ** 2).sum(),
            "RMSE": np.sqrt(((o - p) ** 2).mean()), "sesgo": (p - o).mean(), "razon_desv": p.std() / o.std()}


def mincer_zarnowitz(t, lag=7):
    """Regresión observado = a + b·pronosticado. Ideal a=0, b=1. Prueba conjunta con errores robustos por día."""
    X, y = np.c_[np.ones(len(t)), t[f"{CAL}|vel"]], t["y_vel"].to_numpy()
    b = np.linalg.lstsq(X, y, rcond=None)[0]
    s = pd.DataFrame(X * (y - X @ b)[:, None]).groupby(t["corrida"].to_numpy()).sum().to_numpy()
    S = s.T @ s
    for k in range(1, lag + 1):
        G = s[k:].T @ s[:-k]
        S += (1 - k / (lag + 1)) * (G + G.T)
    I = np.linalg.inv(X.T @ X)
    V, q = I @ S @ I, b - [0, 1]
    n = len(s)
    return b, stats.f.sf(q @ np.linalg.solve(V, q) / 2, 2, n - 1)


def main():
    obs = mos.observado()
    bases, datos = mos.ajustar_estaciones(obs), mos.preparar(obs)
    t = mos.validar(datos, obs, bases)
    t = t[t["hora"].isin(mos.HORAS_EVAL) & (t["corrida"] >= mos.EXAMEN)].dropna(subset=["Persistencia|u"]).reset_index(drop=True)
    dia = {n: mos.perdidas(t, n).groupby(t["corrida"]).mean() for n in [CAL, *BASES]}
    nd = len(dia[CAL])
    out, pd_opt = [], pd.set_option("display.width", 220, "display.max_columns", 30)
    print(f"EXAMEN: {nd} días, {len(t)} horas-estación")

    # 1. ¿El error es menor? Diebold-Mariano, Wilcoxon por día y corrección de Holm por las 16 comparaciones
    f = []
    for b in BASES:
        for k, nom in MED.items():
            A, B = dia[CAL][k], dia[b][k]
            z, p = diebold_mariano(A.to_numpy(), B.to_numpy())
            f.append({"contra": b, "medida": nom, "error_calibrado": A.mean(), "error_otro": B.mean(), "DM": z, "p_DM": p,
                      "p_Wilcoxon": stats.wilcoxon(B - A).pvalue, "dias_ganados_pct": 100 * (A < B).mean()})
    f = pd.DataFrame(f)
    f["p_Holm"] = holm(f["p_DM"])
    f["significativo"] = np.where(f["p_Holm"] < .05, np.where(f["DM"] > 0, "mejor", "peor"), "sin diferencia")
    print("1) DIEBOLD-MARIANO"); print(f.round(4).to_string(index=False))
    f.round(5).to_csv(c.RESULTADOS / "pruebas_comparacion.csv", index=False)

    # 2. Bondad de ajuste de la velocidad y componentes
    g = []
    for n in (CAL, "ECMWF original", "Climatología"):
        for e, z in [("Todas", t), *[(c.ESTACIONES[q]["nombre"], w) for q, w in t.groupby("estacion")]]:
            g.append({"metodo": n, "estacion": e, **bondad(z["y_vel"].to_numpy(), z[f"{n}|vel"].to_numpy()),
                      "r_u": np.corrcoef(z["y_u"], z[f"{n}|u"])[0, 1], "r_v": np.corrcoef(z["y_v"], z[f"{n}|v"])[0, 1]})
    g = pd.DataFrame(g).round(3)
    print("2) BONDAD DE AJUSTE (velocidad)"); print(g.to_string(index=False)); g.to_csv(c.RESULTADOS / "pruebas_ajuste.csv", index=False)

    # 3. Sesgo de velocidad y dirección; Mincer-Zarnowitz
    s = []
    for e, z in [("Todas", t), *[(c.ESTACIONES[q]["nombre"], w) for q, w in t.groupby("estacion")]]:
        r = (z[f"{CAL}|vel"] - z["y_vel"]).groupby(z["corrida"]).mean()
        d = ((mos.rumbo_de(z[f"{CAL}|u"], z[f"{CAL}|v"]) - z["y_dir"] + 180) % 360 - 180).groupby(z["corrida"]).mean()
        fila = {"estacion": e}
        for nom, x in (("vel", r), ("dir", d)):
            m, ee, n = nw(x)
            fila |= {f"sesgo_{nom}": m, f"p_{nom}": 2 * stats.t.sf(abs(m / ee), n - 1)}
        b, p = mincer_zarnowitz(z)
        s.append({**fila, "MZ_a": b[0], "MZ_b": b[1], "MZ_p": p})
    s = pd.DataFrame(s).round(4)
    print("3) SESGO Y MINCER-ZARNOWITZ"); print(s.to_string(index=False)); s.to_csv(c.RESULTADOS / "pruebas_sesgo.csv", index=False)

    # 4. Probabilidad: ¿distingue (AUC) y es creíble (error de calibración, Spiegelhalter con remuestreo)?
    pr = []
    for nom, z in (("9–17 h", t), ("Ventana 12–16 h", t[t["hora"].between(*c.VENTANA)])):
        for n in (CAL, "Climatología", "ECMWF original"):
            auc = lambda w: roc_auc_score(w["y_fav"], w[f"{n}|p"])
            li, ls = remuestreo(z, auc)
            dif = (z[f"{n}|p"] - z["y_fav"]).groupby(z["corrida"]).mean()
            m, ee, k = nw(dif)
            q = pd.qcut(z[f"{n}|p"].rank(method="first"), 10, labels=False)
            h = z.groupby(q).agg(p=(f"{n}|p", "mean"), y=("y_fav", "mean"), k=("y_fav", "size"))
            pr.append({"horas": nom, "metodo": n, "AUC": auc(z), "AUC_min": li, "AUC_max": ls, "sesgo_prob": m,
                       "p_sesgo": 2 * stats.t.sf(abs(m / ee), k - 1), "ECE": (abs(h["p"] - h["y"]) * h["k"]).sum() / len(z)})
    pr = pd.DataFrame(pr).round(4)
    print("4) PROBABILIDAD"); print(pr.to_string(index=False)); pr.to_csv(c.RESULTADOS / "pruebas_probabilidad.csv", index=False)

    # 5. ¿Es estable? por semana, y dependencia entre días
    w = pd.DataFrame({n: dia[n]["vector"] for n in (CAL, "ECMWF original", "Climatología")})
    sem = w.groupby((w.index - w.index.min()).days // 7).mean()
    dif = (w["Climatología"] - w[CAL])
    print("5) ESTABILIDAD: semanas ganadas a ECMWF", int((sem[CAL] < sem["ECMWF original"]).sum()), "y a climatología",
          int((sem[CAL] < sem["Climatología"]).sum()), "de", len(sem), "| autocorrelación diaria de la diferencia:", round(dif.autocorr(1), 2))
    print(sem.round(2).to_string())

    # 6. Placebo: si el ECMWF se asigna a días equivocados, su aporte debe desaparecer
    rng, pl = np.random.default_rng(11), []
    real = 100 * (1 - dia[CAL]["vector"].mean() / dia["Solo estaciones"]["vector"].mean())
    for _ in range(20):
        dd = np.array(sorted(datos[75]["corrida"].unique()))
        otra = dict(zip(dd, rng.permutation(dd)))
        fal = {}
        for e, x in datos.items():
            k = x[["corrida", "lead", "hora"]].assign(corrida=x["corrida"].map(otra))
            v = k.merge(x[["corrida", "lead", "hora", *mos.VP]], on=["corrida", "lead", "hora"], how="left")
            fal[e] = x.assign(**{q: v[q].to_numpy() for q in mos.VP if not q.startswith(("err7", "maderr"))})
        num = den = 0
        for e, x in fal.items():
            ent = x[x["fecha"] < mos.EXAMEN].dropna(subset=["y_u", "y_v", "y_vel"]).reset_index(drop=True)
            pru = x[(x["corrida"] >= mos.EXAMEN) & x["hora"].isin(mos.HORAS_EVAL)].dropna(subset=["y_u", "y_dir"])
            for q, m in ((mos.Combinado(bases[e]).fit(ent).predict(pru), 0), (bases[e].predict(pru), 1)):
                er = np.hypot(q["u"] - pru["y_u"], q["v"] - pru["y_v"]).sum()
                num, den = (num + er, den) if m == 0 else (num, den + er)
        pl.append(100 * (1 - num / den))
    pl = np.array(pl)
    print(f"6) PLACEBO: aporte real del ECMWF {real:.1f} %; con días revueltos {pl.mean():.1f} % (rango {pl.min():.1f} a {pl.max():.1f}); "
          f"p = {(1 + (pl >= real).sum()) / (1 + len(pl)):.3f}")
    pd.DataFrame({"aporte_real": [real], "placebo_medio": [pl.mean()], "placebo_max": [pl.max()], "repeticiones": [len(pl)]}).round(2).to_csv(
        c.RESULTADOS / "pruebas_placebo.csv", index=False)
    with tempfile.TemporaryDirectory() as tmp:
        p = Path(tmp) / "pruebas.png"
        grafica.pruebas(t, w, sem, f, g, CAL, p)
        telegram.imagen(p, f"PRUEBAS ESTADÍSTICAS del pronóstico calibrado · {nd} días de examen\n"
                           f"Comparaciones ganadas con significancia (Holm, 5 %): {(f['significativo'] == 'mejor').sum()} de {len(f)}")


if __name__ == "__main__":
    correr(main)
