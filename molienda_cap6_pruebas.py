# -*- coding: utf-8 -*-
"""
Pruebas inferenciales del Capítulo 6 (artefactos de molienda)
=============================================================
Tesis doctoral "Prácticas de molienda en la Patagonia central extraandina:
una aproximación paleoetnobotánica" (M. E. Prieto, FCNyM-UNLP).

Script complementario de ArchaeoStat (versión 1.1; M. E. Prieto y N. Scivetti, 2026). Calcula las pruebas que ArchaeoStat no
incluye y que se informan en el Capítulo 6:
  - prueba exacta de Fisher (tablas 2 × 2) y de Fisher-Freeman-Halton (2 × k);
  - pruebas de permutación con el estadístico chi-cuadrado (20.000 permutaciones);
  - prueba U de Mann-Whitney;
  - correlación de Spearman con intervalos de confianza por remuestreo (4000 réplicas);
  - corrección de Benjamini y Hochberg (1995) dentro de cada sector;
  - V de Cramér con la corrección de sesgo de Bergsma (2013), la misma que usa ArchaeoStat.

Uso:
    python molienda_cap6_pruebas.py Analisis_Base_molienda_CostaNorte.xlsx Analisis_Base_molienda_Sarmiento.xlsx

Lee las hojas SUMARIA (una fila por artefacto) y OQUEDADES (una fila por zona
activa). Los encabezados están en la tercera fila de cada hoja.
Las semillas aleatorias están fijas (SEMILLA = 1), de modo que los valores de p de
las permutaciones y los intervalos por remuestreo se reproducen exactamente.

Dependencias: pandas, numpy, scipy, openpyxl.
"""
import sys
import warnings

import numpy as np
import pandas as pd
from scipy.special import gammaln
from scipy.stats import chi2_contingency, fisher_exact, mannwhitneyu, spearmanr

warnings.filterwarnings("ignore")

SEMILLA = 1
N_PERM = 20000
N_BOOT = 4000

# ---------------------------------------------------------------------------
#  Nombres de columnas de las planillas
# ---------------------------------------------------------------------------
CAT = "CATEGORÍA MORFOLÓGICO-FUNCIONAL (80)"
GT_SUP = "GRUPO TIPOLÓGICO (73)"


# ===========================================================================
#  1. CARGA Y VARIABLES DERIVADAS
# ===========================================================================
def _limpiar(d):
    d.columns = [str(c).strip() for c in d.columns]
    for c in d.columns:
        if d[c].dtype == object:
            d[c] = d[c].apply(lambda x: x.strip() if isinstance(x, str) else x)
    return d


def grupo_tipologico(cat):
    """Grupo tipológico a partir de la categoría morfológico-funcional."""
    c = str(cat).strip()
    if c in ("nan", "-"):
        return "indefinido"
    if "no diferenciado" in c:
        return "no diferenciado"
    if "compuesto" in c:
        return "compuesto"
    if c.startswith("molino"):
        return "molino"
    if c.startswith("mortero"):
        return "mortero"
    if c.startswith("mano de molino"):
        return "mano"
    return "otro"


def posicion_uso(fila):
    """Pasivo (molinos y mortero), activo (manos y activos compuestos),
    compuesto (zonas activas de ambas posiciones) o indeterminado."""
    g, c = fila["GRUPO"], str(fila[CAT])
    if g in ("molino", "mortero"):
        return "pasivo"
    if g == "mano":
        return "activo"
    if g == "compuesto":
        return "activo" if ("activo compuesto" in c or "percutor" in c) else "compuesto"
    return "indeterminado"


def cargar_sumaria(ruta, sector):
    d = pd.read_excel(ruta, sheet_name="SUMARIA", header=2)
    d = _limpiar(d)
    d = d[d["ID pieza"].notna()].copy()
    d = d[~d["ID pieza"].astype(str).str.lower().str.startswith(("id", "ej"))]
    d["SECTOR"] = sector
    d["GRUPO"] = d[CAT].apply(grupo_tipologico)
    d["POS"] = d.apply(posicion_uso, axis=1)
    d["MP"] = d["MP (18)"]                              # sed. / pir. / ígn.
    d["FB"] = d["FB característica"]                    # LA, NCh, NE, BL, CL...
    d["ENTERA"] = d["ESTADO (10)"] == "E"
    d["AGOTADA"] = d["Vida útil (79)"] == "AGO"
    d["MANUF"] = d["MODALIDAD MANUFACTURA (75)"]
    d["CON_MANUF"] = d["MANUF"].isin(["uni", "poli"])
    d["FRACT"] = d["Tipo de fractura (10)"].fillna("E")
    # enteras y fragmentos mayores a la mitad (2a reconstruida, 2c > 3/4, 2d > 1/2)
    d["MAYOR_MITAD"] = d["FRACT"].isin(["E", "2a", "2c", "2d"])
    d["PESO"] = pd.to_numeric(d["PESO (Kg) (26)"], errors="coerce")
    d["A"] = pd.to_numeric(d["A largo"], errors="coerce")
    d["B"] = pd.to_numeric(d["B ancho"], errors="coerce")
    d["C"] = pd.to_numeric(d["C espesor"], errors="coerce")
    # piezas enteras con largo y ancho no remanentes y las tres medidas registradas
    d["COMPLETA"] = (d["ENTERA"] & (d["A est"] != "f") & (d["B est"] != "f")
                     & d["A"].notna() & d["B"].notna() & d["C"].notna())
    return d


def cargar_oquedades(ruta, sector, piezas):
    o = pd.read_excel(ruta, sheet_name="OQUEDADES", header=2)
    o = _limpiar(o)
    o = o[o["ID pieza"].notna() & o["ID zona"].notna()].copy()
    o["SECTOR"] = sector
    o["COND"] = o["CONDICIÓN (70)"].astype(str).str.strip().str[-1]   # L, M, F, A
    p = piezas.set_index("ID pieza")
    o["MP"] = o["ID pieza"].map(p["MP"])
    o["C"] = o["ID pieza"].map(p["C"])
    o["ENTERA"] = o["ID pieza"].map(p["ENTERA"])
    o["PROF"] = pd.to_numeric(o["PROF máx pmáx (51) mm"], errors="coerce")
    o["AREA"] = pd.to_numeric(o["ÁREA (50) cm²"], errors="coerce")
    return o


# ===========================================================================
#  2. PRUEBAS
# ===========================================================================
def fisher(tabla):
    return fisher_exact(np.asarray(tabla)).pvalue


def permutacion(x, y, n=N_PERM, semilla=SEMILLA):
    """Prueba de permutación para tablas r × c con el estadístico chi-cuadrado."""
    xi = pd.factorize(np.asarray(x))[0]
    yi = pd.factorize(np.asarray(y))[0]
    R, C, N = xi.max() + 1, yi.max() + 1, len(xi)
    E = np.outer(np.bincount(xi, minlength=R), np.bincount(yi, minlength=C)) / N

    def chi(t):
        return ((t - E) ** 2 / E).sum(axis=(-2, -1))

    obs = chi(np.bincount(xi * C + yi, minlength=R * C).reshape(R, C))
    rng = np.random.default_rng(semilla)
    P = np.array([rng.permutation(yi) for _ in range(n)])
    cod = xi[None, :] * C + P
    tablas = np.zeros((n, R * C))
    for k in range(R * C):
        tablas[:, k] = (cod == k).sum(1)
    est = chi(tablas.reshape(n, R, C))
    return (np.sum(est >= obs - 1e-9) + 1) / (n + 1)


def asociacion(x, y):
    """Fisher si la tabla es 2 × 2; permutación en otro caso."""
    t = pd.crosstab(np.asarray(x), np.asarray(y))
    return fisher(t.values) if t.shape == (2, 2) else permutacion(x, y)


def fisher_freeman_halton_2xk(tabla):
    """Prueba exacta de Fisher-Freeman-Halton para tablas de 2 filas y 3 columnas."""
    t = np.asarray(tabla)
    r, c, N = t.sum(1), t.sum(0), t.sum()
    const = gammaln(r + 1).sum() + gammaln(c + 1).sum() - gammaln(N + 1)

    def logp(f0):
        return -(gammaln(f0 + 1).sum() + gammaln(c - f0 + 1).sum())

    obs, cola = logp(t[0]), 0.0
    for a in range(c[0] + 1):
        for b in range(c[1] + 1):
            cc = r[0] - a - b
            if 0 <= cc <= c[2]:
                v = logp(np.array([a, b, cc]))
                if v <= obs + 1e-9:
                    cola += np.exp(const + v)
    return cola


def v_cramer_bergsma(x, y):
    """V de Cramér con corrección de sesgo (Bergsma, 2013)."""
    t = pd.crosstab(np.asarray(x), np.asarray(y)).values.astype(float)
    n, (r, k) = t.sum(), t.shape
    chi2 = chi2_contingency(t, correction=False)[0]
    phi2 = max(0.0, chi2 / n - (k - 1) * (r - 1) / (n - 1))
    rc = r - (r - 1) ** 2 / (n - 1)
    kc = k - (k - 1) ** 2 / (n - 1)
    return np.sqrt(phi2 / min(kc - 1, rc - 1))


def mw(a, b):
    return mannwhitneyu(pd.Series(a).dropna(), pd.Series(b).dropna()).pvalue


def spearman_ic(a, b, n=N_BOOT, semilla=SEMILLA):
    """rho de Spearman e intervalo de confianza del 95 % por remuestreo de casos."""
    a, b = np.asarray(a), np.asarray(b)
    rng = np.random.default_rng(semilla)
    v = []
    for _ in range(n):
        i = rng.integers(0, len(a), len(a))
        r = spearmanr(a[i], b[i])[0]
        if not np.isnan(r):
            v.append(r)
    return spearmanr(a, b)[0], np.percentile(v, 2.5), np.percentile(v, 97.5)


def benjamini_hochberg(p):
    p = np.asarray(p, float)
    n = len(p)
    o = np.argsort(p)
    q = p[o] * n / np.arange(1, n + 1)
    q = np.minimum.accumulate(q[::-1])[::-1]
    out = np.empty(n)
    out[o] = np.minimum(q, 1)
    return out


# ===========================================================================
#  3. SALIDA
# ===========================================================================
def fp(p):
    return "p<0,001" if p < 0.001 else f"p={p:.3f}".replace(".", ",")


def fn(x, d=2):
    return f"{x:.{d}f}".replace(".", ",").replace("-", "−")


def titulo(t):
    print("\n" + "=" * 78 + "\n" + t + "\n" + "=" * 78)


def main(ruta_cn, ruta_bs):
    cn = cargar_sumaria(ruta_cn, "CN")
    bs = cargar_sumaria(ruta_bs, "BS")
    sectores = {"Costa norte": cn, "Bajo de Sarmiento": bs}
    oq = pd.concat([cargar_oquedades(ruta_cn, "CN", cn), cargar_oquedades(ruta_bs, "BS", bs)],
                   ignore_index=True)

    # ------------------------------------------------------------- 6.1.1
    titulo("6.1.1  Composición de los conjuntos")
    t = [[int((cn.POS == "pasivo").sum()), int((cn.POS == "activo").sum())],
         [int((bs.POS == "pasivo").sum()), int((bs.POS == "activo").sum())]]
    print(f"Pasivos y activos entre sectores {t}: Fisher {fp(fisher(t))}")
    caras = pd.concat([cn, bs], ignore_index=True)
    caras = caras[caras["Nº y f caras (78)"].isin(["simple", "doble", "compuesto"])]
    tb = pd.crosstab(caras.SECTOR, caras["Nº y f caras (78)"])[["simple", "doble", "compuesto"]]
    print(f"Simples, dobles y compuestos {tb.values.tolist()}: Fisher-Freeman-Halton "
          f"{fp(fisher_freeman_halton_2xk(tb.loc[['CN', 'BS']].values))}")

    # ------------------------------------------------------------- 6.1.2
    titulo("6.1.2  Materias primas y posición de uso")
    pa = cn[cn.POS.isin(["pasivo", "activo"])]
    print(f"Costa norte, sedimentarias frente al resto: Fisher {fp(fisher(pd.crosstab(pa.MP == 'sed.', pa.POS).values))}")
    pb = bs[bs.POS.isin(["pasivo", "activo"])]
    print(f"Bajo de Sarmiento, sedimentarias e ígneas: Fisher {fp(fisher(pd.crosstab(pb.MP, pb.POS).values))}")
    pb2 = bs[bs.POS != "indeterminado"].copy()
    pb2["P2"] = pb2.POS.replace({"compuesto": "activo"})
    print(f"Bajo de Sarmiento, compuestos como activos: Fisher {fp(fisher(pd.crosstab(pb2.MP, pb2.P2).values))}")

    # ------------------------------------------------------------- 6.1.3
    titulo("6.1.3  Dimensiones entre sectores (enteras y fragmentos mayores a la mitad)")
    for nombre, sel in (("Molinos", lambda d: d.GRUPO == "molino"), ("Activos", lambda d: d.POS == "activo")):
        g = {s: d[d.MAYOR_MITAD & sel(d)] for s, d in (("CN", cn), ("BS", bs))}
        for s in ("CN", "BS"):
            x = g[s]
            print(f"{nombre} {s} (n={len(x)}): " + "; ".join(
                f"{v} {fn(x[v].median(), 2)} ({fn(x[v].min(), 2)}–{fn(x[v].max(), 2)}), CV {x[v].std() / x[v].mean() * 100:.0f}%"
                for v in ("PESO", "A", "B", "C")))
        print(f"  Mann-Whitney CN frente a BS: " + "; ".join(f"{v} {fp(mw(g['CN'][v], g['BS'][v]))}" for v in ("A", "B", "C", "PESO")))

    titulo("6.1.3  Descarte")
    t = [[int(bs.AGOTADA.sum()), int(bs["Vida útil (79)"].notna().sum() - bs.AGOTADA.sum())],
         [int(cn.AGOTADA.sum()), int(cn["Vida útil (79)"].notna().sum() - cn.AGOTADA.sum())]]
    print(f"Piezas agotadas, BS frente a CN {t}: Fisher {fp(fisher(t))}")

    titulo("6.1.3  Superficies activas")
    mol = oq[oq[GT_SUP] == "molino"]
    man = oq[oq[GT_SUP] == "mano de molino"]
    print(f"Profundidad de oquedades de molinos, CN frente a BS: Mann-Whitney {fp(mw(mol[mol.SECTOR == 'CN'].PROF, mol[mol.SECTOR == 'BS'].PROF))}")
    print(f"Área de molinos: {fp(mw(mol[mol.SECTOR == 'CN'].AREA, mol[mol.SECTOR == 'BS'].AREA))}; "
          f"área de manos: {fp(mw(man[man.SECTOR == 'CN'].AREA, man[man.SECTOR == 'BS'].AREA))}")
    print(f"Superficies de molino agotadas, CN frente a BS: Fisher {fp(fisher(pd.crosstab(mol.SECTOR, mol.COND == 'A').values))}")

    # curvatura de las superficies de molino
    m = mol[mol["Curv. long."].notna() & mol["Curv. transv."].notna()].copy()
    iguales = (m["Curv. long."].astype(str) == m["Curv. transv."].astype(str)).sum()
    m["CURV"] = np.where(m["Curv. transv."].astype(str) == "pl", "plana", "cóncava")
    print(f"Curvatura longitudinal y transversal iguales en {iguales} de {len(m)} superficies; "
          f"planas {(m.CURV == 'plana').sum()}, cóncavas {(m.CURV == 'cóncava').sum()}")
    print(f"Curvatura y materia prima: conjunto {fp(asociacion(m.MP, m.CURV))}; "
          f"CN {fp(asociacion(m[m.SECTOR == 'CN'].MP, m[m.SECTOR == 'CN'].CURV))}; "
          f"BS {fp(asociacion(m[m.SECTOR == 'BS'].MP, m[m.SECTOR == 'BS'].CURV))}")
    print(f"Curvatura y espesor de la pieza: medianas cóncavas {fn(m[m.CURV == 'cóncava'].C.median(), 1)} y planas "
          f"{fn(m[m.CURV == 'plana'].C.median(), 1)} mm; Mann-Whitney {fp(mw(m[m.CURV == 'plana'].C, m[m.CURV == 'cóncava'].C))}")
    print(f"Curvatura y estado de la pieza: {fp(asociacion(m.ENTERA, m.CURV))}")
    for s, a_, b_ in (("CN", "sed.", "pir."), ("BS", "sed.", "ígn.")):
        x = mol[mol.SECTOR == s]
        print(f"Espesor según materia prima, molinos {s}: {a_} {fn(x[x.MP == a_].C.median(), 0)} mm, "
              f"{b_} {fn(x[x.MP == b_].C.median(), 0)} mm; Mann-Whitney {fp(mw(x[x.MP == a_].C, x[x.MP == b_].C))}")
    y = m.dropna(subset=["PROF"])
    print(f"Profundidad de superficies cóncavas y planas: medianas {fn(y[y.CURV == 'cóncava'].PROF.median(), 0)} y "
          f"{fn(y[y.CURV == 'plana'].PROF.median(), 0)} mm; {fp(mw(y[y.CURV == 'plana'].PROF, y[y.CURV == 'cóncava'].PROF))}; n={len(y)}")
    y = m.dropna(subset=["PROF", "C"])
    r, p = spearmanr(y.PROF, y.C)
    print(f"Profundidad y espesor: Spearman {fn(r)}; {fp(p)}; n={len(y)}")
    na = m[m.COND.isin(["L", "M", "F"])]
    print(f"Desgaste y curvatura en superficies no agotadas (n={len(na)}): permutación {fp(permutacion(na.COND.values, na.CURV.values))}")

    # ------------------------------------------------------------- 6.1.4
    titulo("6.1.4  Relaciones entre atributos dentro de cada sector (Tabla 6.7)")
    for nombre, d in sectores.items():
        pa = d[d.POS.isin(["pasivo", "activo"])]
        c = pa[pa.COMPLETA].copy()
        c["LA"], c["BC"] = c.A / c.B, c.B / c.C
        P, Ac = c[c.POS == "pasivo"], c[c.POS == "activo"]
        con_dato = d[d.MANUF.notna()]
        pruebas = {
            "Materia prima y posición de uso": asociacion(pa.MP, pa.POS),
            "Peso según posición de uso": mw(P.PESO, Ac.PESO),
            "Largo según posición de uso": mw(P.A, Ac.A),
            "Ancho según posición de uso": mw(P.B, Ac.B),
            "Espesor según posición de uso": mw(P.C, Ac.C),
            "Relación largo/ancho": mw(P.LA, Ac.LA),
            "Relación ancho/espesor": mw(P.BC, Ac.BC),
            "Posición de uso y fractura": asociacion(pa.POS, pa.ENTERA),
            "Fractura y vida útil": asociacion(d.ENTERA[d["Vida útil (79)"].notna()], d.AGOTADA[d["Vida útil (79)"].notna()]),
            "Manufactura y posición de uso": asociacion(pa.CON_MANUF, pa.POS),
            "Manufactura y materia prima": asociacion(con_dato.CON_MANUF, con_dato.MP),
            "Materia prima y fractura": asociacion(d.MP, d.ENTERA),
        }
        q = benjamini_hochberg(list(pruebas.values()))
        print(f"\n{nombre}: piezas enteras con medidas completas, {len(P)} pasivos y {len(Ac)} activos")
        for (k, v), qq in zip(pruebas.items(), q):
            print(f"  {k:34s} {fp(v):10s} {'*' if qq < 0.05 else ''}  (BH q={fn(qq, 3)})")
        print(f"  Medianas pasivos/activos: espesor {fn(P.C.median(), 1)}/{fn(Ac.C.median(), 1)} mm; "
              f"ancho/espesor {fn(P.BC.median(), 1)}/{fn(Ac.BC.median(), 1)}; largo/ancho {fn(P.LA.median(), 1)}/{fn(Ac.LA.median(), 1)}")
        dd = d[d.COMPLETA]
        for a_, b_ in (("A", "B"), ("C", "PESO"), ("C", "A"), ("C", "B")):
            x = dd[[a_, b_]].dropna()
            r, lo, hi = spearman_ic(x[a_], x[b_])
            print(f"  Spearman {a_}-{b_} (n={len(x)}): {fn(r)} (IC 95 % {fn(lo)}–{fn(hi)})")
        fb = pa[pa.FB.notna() & (pa.FB != "I")]
        print(f"  V de Cramér (Bergsma): forma base {fn(v_cramer_bergsma(fb.FB, fb.POS))} "
              f"({fp(asociacion(fb.FB, fb.POS))}; n={len(fb)}); materia prima {fn(v_cramer_bergsma(pa.MP, pa.POS))}")
        nod = fb.FB.isin(["NE", "NCh", "NF", "NT"])
        print(f"  Formas base agrupadas (nódulos frente a lajas, bloques y clastos): V {fn(v_cramer_bergsma(nod, fb.POS))}; "
              f"{fp(fisher(pd.crosstab(nod, fb.POS).values))}")

    # análisis de sensibilidad
    pa = cn[cn.POS.isin(["pasivo", "activo"])]
    sin = pa[pa["Sitio arqueológico"] != "La Azucena 2"]
    print(f"\nCN sin La Azucena 2: materia prima y posición {fp(asociacion(sin.MP, sin.POS))}; "
          f"posición y fractura {fp(asociacion(sin.POS, sin.ENTERA))}")
    pb = bs[bs.POS.isin(["pasivo", "activo"])]
    sin = pb[pb["Sitio arqueológico"] != "La Campanita Bajo 1"]
    print(f"BS sin La Campanita Bajo 1: materia prima y posición {fp(asociacion(sin.MP, sin.POS))}; "
          f"manufactura y posición {fp(asociacion(sin.CON_MANUF, sin.POS))}")

    # ------------------------------------------------------------- 6.3
    titulo("6.3  Distribución según localidad y sitio")
    pb = bs[bs.POS.isin(["pasivo", "activo"])]
    loc = pb["Localidad arqueológica"]
    print(f"BS, posición de uso entre localidades: permutación {fp(permutacion(loc.values, pb.POS.values))}; "
          f"V de Cramér (Bergsma) {fn(v_cramer_bergsma(loc, pb.POS))}; n={len(pb)}")
    sitio = pb["Sitio arqueológico"]
    grandes = sitio.map(sitio.value_counts()) >= 3
    print(f"BS, sitios con tres o más piezas ({sitio[grandes].nunique()} sitios): permutación "
          f"{fp(permutacion(sitio[grandes].values, pb.POS[grandes].values))}")
    pa = cn[cn.POS.isin(["pasivo", "activo"]) & ~cn["Localidad arqueológica"].str.contains("sin procedencia", case=False, na=False)]
    print(f"CN, posición de uso entre localidades (sin los artefactos sin procedencia): permutación "
          f"{fp(permutacion(pa['Localidad arqueológica'].values, pa.POS.values))}; n={len(pa)}")
    se = pb[pb.Sector.astype(str).str.startswith("Sudeste")]
    print(f"BS, sector sudeste, materia prima y posición: Fisher {fp(fisher(pd.crosstab(se.MP, se.POS).values))}")


if __name__ == "__main__":
    if len(sys.argv) != 3:
        sys.exit(__doc__)
    main(sys.argv[1], sys.argv[2])
