# -*- coding: utf-8 -*-
"""
ArchaeoStat — Análisis estadístico para arqueología
Versión 1.1 (2026). Autores: M. E. Prieto y N. Scivetti.
Cambio respecto de la versión anterior: corrección del cálculo de la inercia ajustada del MCA
(se informa la inercia ajustada de Greenacre, 2007, y, como referencia, la de Benzécri).
====================================================================
Flujo:  1) Carga + análisis univariado
        2) Asociaciones (Spearman, chi-cuadrado, Kruskal-Wallis) y viabilidad (KMO/Bartlett)
        3) PCA o MCA + informe interpretado a partir de los resultados reales

Dependencias: pandas numpy scipy matplotlib   (opcional: openpyxl para leer .xlsx)
"""
import os
import io
import textwrap
import sys
import base64
import pickle
import traceback
import unicodedata
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

import numpy as np
import pandas as pd
from scipy import stats
import matplotlib
matplotlib.use("Agg")
from matplotlib.figure import Figure
from matplotlib.patches import Ellipse
from matplotlib.lines import Line2D
from matplotlib.backends.backend_agg import FigureCanvasAgg

ALFA = 0.05
MAX_CAT = 15          # máximo de categorías por variable para tests/MCA
MIN_N_GRUPO = 3       # tamaño mínimo de grupo para compararlo
NINGUNA = "(ninguna)"
EXT_EXCEL = (".xlsx", ".xls", ".xlsm")


# =====================================================================
#  UTILIDADES
# =====================================================================
def fmt_p(p):
    if p is None or not np.isfinite(p):
        return "=n/d"
    return "<0.001" if p < 0.001 else f"={p:.3f}"


def num(x, d=2):
    if x is None or not np.isfinite(x):
        return "n/d"
    return f"{x:.{d}f}"


def sin_acentos(t):
    return "".join(c for c in unicodedata.normalize("NFD", str(t)) if unicodedata.category(c) != "Mn")


def letra_columna(i):
    """0 -> A, 25 -> Z, 26 -> AA (como en Excel)."""
    s = ""
    i += 1
    while i:
        i, r = divmod(i - 1, 26)
        s = chr(65 + r) + s
    return s


# =====================================================================
#  CARGA Y LIMPIEZA
# =====================================================================
def listar_hojas(path):
    """Devuelve [(nombre_pestaña, (filas, columnas) o None), ...] de un archivo Excel."""
    xl = pd.ExcelFile(path)
    nombres = [str(n) for n in xl.sheet_names]
    try:
        xl.close()
    except Exception:
        pass
    dims = {}
    if os.path.splitext(path)[1].lower() in (".xlsx", ".xlsm"):
        try:
            from openpyxl import load_workbook
            wb = load_workbook(path, read_only=True)
            for ws in wb.worksheets:
                dims[str(ws.title)] = (ws.max_row, ws.max_column)
            wb.close()
        except Exception:
            pass
    return [(n, dims.get(n)) for n in nombres]


def cargar_archivo(path, filas_omitir=0, hoja=0):
    ext = os.path.splitext(path)[1].lower()
    if ext in EXT_EXCEL:
        df = pd.read_excel(path, sheet_name=(0 if hoja is None else hoja), skiprows=filas_omitir)
    else:
        df = None
        for enc in ("utf-8-sig", "latin-1"):
            try:
                try:
                    df = pd.read_csv(path, sep=None, engine="python", skiprows=filas_omitir, encoding=enc)
                except Exception:
                    df = pd.read_csv(path, sep=",", skiprows=filas_omitir, encoding=enc)
                break
            except UnicodeDecodeError:
                continue
        if df is None:
            raise ValueError("No se pudo leer el archivo (codificación desconocida).")
    return limpiar_df(df)


def limpiar_df(df):
    """Limpia la tabla SIN perder columnas: se conservan todas las columnas que tienen título, aunque estén vacías.
    Solo se descartan las columnas sin título y sin ningún dato. Los títulos repetidos se numeran."""
    df = df.copy()
    nombres, vistos, quitar = [], set(), []
    for i, c in enumerate(df.columns):
        nom = str(c).strip()
        if nom == "" or nom.lower() == "nan" or nom.startswith("Unnamed:"):
            if df.iloc[:, i].isna().all():
                quitar.append(i)
            nom = f"(sin título) col. {letra_columna(i)}"
        base, k = nom, 2
        while nom in vistos:
            nom = f"{base} ({k})"
            k += 1
        vistos.add(nom)
        nombres.append(nom)
    df.columns = nombres
    if quitar:
        df = df.drop(columns=[nombres[i] for i in quitar])
    df = df.dropna(how="all").reset_index(drop=True)
    for c in df.columns:
        if pd.api.types.is_numeric_dtype(df[c]) or pd.api.types.is_bool_dtype(df[c]):
            continue
        s = df[c].map(lambda v: np.nan if pd.isna(v) else str(v).strip())
        s = s.replace({"": np.nan, "nan": np.nan, "NaN": np.nan, "NA": np.nan, "N/A": np.nan, "-": np.nan})
        no_nulos = s.notna().sum()
        if no_nulos > 0:
            conv = pd.to_numeric(s.str.replace(",", ".", regex=False), errors="coerce")
            if conv.notna().sum() >= 0.9 * no_nulos:      # texto numérico (coma decimal)
                df[c] = conv
                continue
        df[c] = s
    return df


def clasificar(s, forzado="Auto"):
    """Devuelve ('cuant'|'cual', razón)."""
    if forzado == "Cuantitativa":
        return "cuant", "declarada por el usuario"
    if forzado == "Cualitativa":
        return "cual", "declarada por el usuario"
    if pd.api.types.is_bool_dtype(s):
        return "cual", "variable lógica"
    if pd.api.types.is_numeric_dtype(s):
        v = s.dropna()
        if len(v) >= 15 and v.nunique() <= 4 and np.all(np.mod(v, 1) == 0):
            return "cual", "numérica con ≤4 valores enteros distintos: se asume código de categoría (cambiala si es una variable cuantitativa)"
        return "cuant", "detectada automáticamente"
    return "cual", "texto"


def a_texto(s):
    def f(v):
        if pd.isna(v):
            return np.nan
        if isinstance(v, (int, np.integer, bool, np.bool_)):
            return str(int(v))
        if isinstance(v, (float, np.floating)) and float(v).is_integer():
            return str(int(v))
        return str(v).strip()
    return s.astype(object).map(f)


def unificar_categorias(s):
    """Une variantes que solo difieren en mayúsculas, acentos o espacios. Devuelve (serie, cambios)."""
    vals = s.dropna()
    if vals.empty:
        return s, []
    cuenta = vals.value_counts()
    clave = lambda v: " ".join(sin_acentos(v).lower().split())
    canon = {}
    for v in cuenta.index:                      # ordenadas de más a menos frecuente
        canon.setdefault(clave(v), v)
    mapa = {v: canon[clave(v)] for v in cuenta.index}
    cambios = [(v, mapa[v]) for v in cuenta.index if mapa[v] != v]
    return s.map(lambda v: v if pd.isna(v) else mapa[v]), cambios


def preparar_datos(df, cols, forzados, unificar=False):
    data = pd.DataFrame(index=df.index)
    tipos, razones, cambios = {}, {}, {}
    for c in cols:
        t, r = clasificar(df[c], forzados.get(c, "Auto"))
        if t == "cuant":
            if pd.api.types.is_numeric_dtype(df[c]):
                data[c] = df[c].astype(float)
            else:
                conv = pd.to_numeric(df[c].astype(str).str.replace(",", ".", regex=False), errors="coerce")
                if conv.notna().sum() < 0.5 * df[c].notna().sum():
                    raise ValueError(f"La columna '{c}' no es numérica; no puede tratarse como cuantitativa.")
                data[c] = conv
        else:
            serie = a_texto(df[c])
            if unificar:
                serie, cambios[c] = unificar_categorias(serie)
            data[c] = serie
        tipos[c], razones[c] = t, r
    return data, tipos, razones, cambios


# =====================================================================
#  ANÁLISIS UNIVARIADO
# =====================================================================
def diagnostico_distribucion(x):
    x = np.asarray(x, float)
    n = len(x)
    if n < 8:
        return "muestra muy pequeña (n<8): no se evalúa la distribución", None, None
    if np.std(x) == 0:
        return "constante (sin variación)", None, None
    sk = stats.skew(x, bias=False)
    if n <= 5000:
        _, p = stats.shapiro(x)
        prueba = "Shapiro-Wilk"
    else:
        _, p = stats.normaltest(x)
        prueba = "D'Agostino-Pearson"
    if abs(sk) >= 1:
        lado = ("positiva (cola a la derecha: muchas muestras chicas y pocas grandes)" if sk > 0
                else "negativa (cola a la izquierda)")
        txt = f"asimétrica {lado}"
    elif p <= ALFA:
        txt = "se aparta de la normalidad (asimetría moderada)"
    elif abs(sk) < 0.5:
        txt = "compatible con una distribución normal"
    else:
        txt = "aproximadamente simétrica (el test no rechaza normalidad, asimetría moderada)"
    return txt, p, prueba


def informe_cuant(nombre, s, razon):
    x = s.dropna().astype(float)
    n = len(x)
    L = [f"■ {nombre}  —  CUANTITATIVA  ({razon})"]
    L.append(f"   Casos válidos: {n}   |   Faltantes: {len(s) - n}")
    if n == 0:
        L.append("   [Sin datos válidos]")
        return L
    q1, q3 = x.quantile(0.25), x.quantile(0.75)
    iqr = q3 - q1
    atip = int(((x < q1 - 1.5 * iqr) | (x > q3 + 1.5 * iqr)).sum())
    media = x.mean()
    sd = x.std(ddof=1) if n > 1 else np.nan
    cv = sd / media * 100 if (n > 1 and media != 0) else np.nan
    L.append(f"   Media: {num(media)}   Mediana: {num(x.median())}   Desv. estándar: {num(sd)}   CV: {num(cv, 1)} %")
    L.append(f"   Mínimo: {num(x.min())}   Q1: {num(q1)}   Q3: {num(q3)}   Máximo: {num(x.max())}")
    if n >= 3:
        L.append(f"   Asimetría: {num(stats.skew(x, bias=False))}   Curtosis: {num(stats.kurtosis(x, bias=False))}")
    L.append(f"   Valores atípicos (criterio 1.5·IQR): {atip}")
    txt, p, prueba = diagnostico_distribucion(x)
    L.append(f"   Distribución: {txt}" + (f"  [{prueba}, p{fmt_p(p)}]" if p is not None else ""))
    if p is not None and (p <= ALFA or abs(stats.skew(x, bias=False)) >= 1):
        L.append("   → Conviene usar pruebas no paramétricas (Spearman, Kruskal-Wallis) y/o transformar con log10.")
    if n > 300 and p is not None and p <= ALFA:
        L.append("   (Con n grande, Shapiro rechaza normalidad por desvíos mínimos: guíate también por el histograma.)")
    return L


def informe_cual(nombre, s, razon):
    x = s.dropna()
    n = len(x)
    L = [f"■ {nombre}  —  CUALITATIVA  ({razon})"]
    L.append(f"   Casos válidos: {n}   |   Faltantes: {len(s) - n}   |   Categorías: {x.nunique()}")
    if n == 0:
        L.append("   [Sin datos válidos]")
        return L
    cnt = x.value_counts()
    for cat, c in cnt.items():
        L.append(f"     • {cat}: {c}  ({c / n * 100:.1f} %)")
    L.append(f"   Moda: {cnt.index[0]}")
    if cnt.iloc[0] / n > 0.7:
        L.append(f"   ⚠ La categoría '{cnt.index[0]}' domina ({cnt.iloc[0] / n * 100:.0f} %): puede sesgar los análisis posteriores.")
    raras = [str(k) for k, v in cnt.items() if v < 5]
    if raras:
        L.append(f"   ⚠ Categorías con menos de 5 casos: {', '.join(raras)} (los tests de asociación serán poco fiables).")
    if x.nunique() > MAX_CAT:
        L.append(f"   ⚠ Más de {MAX_CAT} categorías: se excluirá de tests y MCA (¿es un identificador?).")
    if x.nunique() == 1:
        L.append("   ⚠ Una sola categoría: no aporta variación.")
    return L


# =====================================================================
#  ASOCIACIONES
# =====================================================================
def cramer_v_corregida(chi2, n, r, k):
    phi2 = max(0.0, chi2 / n - (k - 1) * (r - 1) / (n - 1))
    rc = r - (r - 1) ** 2 / (n - 1)
    kc = k - (k - 1) ** 2 / (n - 1)
    den = min(kc - 1, rc - 1)
    return float(np.sqrt(phi2 / den)) if den > 0 else np.nan


def asociacion_categoricas(a, b, na, nb, rng):
    d = pd.DataFrame({"a": a, "b": b}).dropna()
    L = [f"  ▸ {na}  ×  {nb}"]
    ca, cb = pd.Categorical(d["a"]), pd.Categorical(d["b"])
    r, k, n = len(ca.categories), len(cb.categories), len(d)
    if r < 2 or k < 2 or n < 5:
        L.append("      No evaluable (menos de 2 categorías o muy pocos casos).")
        return L, dict(ok=False, na=na, nb=nb,
                       motivo="hay menos de 2 categorías o menos de 5 muestras con ambos datos")
    t = np.bincount(ca.codes * k + cb.codes, minlength=r * k).reshape(r, k).astype(float)
    rs, cs = t.sum(1), t.sum(0)
    exp = np.outer(rs, cs) / n
    chi2 = ((t - exp) ** 2 / exp).sum()
    dof = (r - 1) * (k - 1)
    p = stats.chi2.sf(chi2, dof)
    metodo = "chi-cuadrado de independencia"
    pct_bajo = (exp < 5).mean() * 100
    if pct_bajo > 20:
        B = 3000
        cont = 0
        for _ in range(B):
            pb = rng.permutation(cb.codes)
            tt = np.bincount(ca.codes * k + pb, minlength=r * k).reshape(r, k)
            if ((tt - exp) ** 2 / exp).sum() >= chi2 - 1e-9:
                cont += 1
        p = (cont + 1) / (B + 1)
        metodo = "chi-cuadrado con p por permutación (Monte Carlo)"
    V = cramer_v_corregida(chi2, n, r, k)
    fuerza = ("muy débil" if V < 0.1 else "débil" if V < 0.3 else "moderada" if V < 0.5 else "fuerte") if np.isfinite(V) else "n/d"
    L.append(f"      n={n}  |  {metodo}: χ²={num(chi2)}, gl={dof}, p{fmt_p(p)}  |  V de Cramér (corregida)={num(V)} ({fuerza})")
    if pct_bajo > 20:
        L.append(f"      Nota: {pct_bajo:.0f} % de las celdas tienen frecuencia esperada <5; por eso se usó permutación.")
    celdas = []
    if p <= ALFA:
        L.append("      → Hay asociación significativa: las variables NO son independientes.")
        res = (t - exp) / np.sqrt(exp * (1 - rs[:, None] / n) * (1 - cs[None, :] / n))
        celdas = [(abs(res[i, j]), res[i, j], ca.categories[i], cb.categories[j], int(t[i, j]), exp[i, j])
                  for i in range(r) for j in range(k) if abs(res[i, j]) >= 2]
        celdas.sort(key=lambda c: -c[0])
        for _, z, ia, jb, o, e in celdas[:6]:
            sentido = "SOBRE-representada" if z > 0 else "SUB-representada"
            L.append(f"        - {na}={ia} con {nb}={jb}: {sentido} (observado {o}, esperado {e:.1f}, residuo {z:+.1f})")
    else:
        L.append("      → No hay evidencia de asociación: compatible con independencia.")
    top = [(z, ia, jb, o, e) for _, z, ia, jb, o, e in celdas[:4]]
    return L, dict(ok=True, na=na, nb=nb, n=n, p=p, V=V, chi2=float(chi2), dof=int(dof), tabla=pd.DataFrame(t, index=ca.categories, columns=cb.categories), fuerza=fuerza, metodo=metodo, celdas=top, pct_bajo=pct_bajo)


def dunn_posthoc(grupos):
    nombres = list(grupos)
    datos = np.concatenate([grupos[g] for g in nombres])
    N = len(datos)
    rangos = stats.rankdata(datos)
    idx = np.cumsum([0] + [len(grupos[g]) for g in nombres])
    medios = {g: rangos[idx[i]:idx[i + 1]].mean() for i, g in enumerate(nombres)}
    tamano = {g: len(grupos[g]) for g in nombres}
    _, cuentas = np.unique(datos, return_counts=True)
    ajuste = (cuentas ** 3 - cuentas).sum() / (12 * (N - 1))
    base = N * (N + 1) / 12 - ajuste
    pares = [(nombres[i], nombres[j]) for i in range(len(nombres)) for j in range(i + 1, len(nombres))]
    out = []
    for g1, g2 in pares:
        se = np.sqrt(base * (1 / tamano[g1] + 1 / tamano[g2]))
        z = (medios[g1] - medios[g2]) / se if se > 0 else 0.0
        p = 2 * stats.norm.sf(abs(z))
        out.append((g1, g2, min(1.0, p * len(pares))))
    return out


# ---------------------------------------------------------------------
#  COMPARACIÓN DE GRUPOS: Kruskal-Wallis o ANOVA (con recomendación)
# ---------------------------------------------------------------------
def _normalidad_grupo(v):
    n = len(v)
    if n < 8:
        return None, None
    if np.std(v) == 0:
        return False, 0.0
    p = stats.shapiro(v)[1] if n <= 5000 else stats.normaltest(v)[1]
    sk = abs(stats.skew(v, bias=False))
    return bool(p > ALFA and sk < 1), float(p)


def evaluar_supuestos(grupos):
    """Normalidad por grupo (n ≥ 8, Shapiro-Wilk y asimetría) y homogeneidad de varianzas (Brown-Forsythe/Levene con mediana)."""
    normales, razones = {}, []
    for k, v in grupos.items():
        ok, p = _normalidad_grupo(v)
        normales[k] = (ok, p)
        if ok is None:
            razones.append(f"«{k}» tiene menos de 8 muestras (no se puede evaluar la normalidad)")
        elif not ok:
            razones.append(f"«{k}» no tiene distribución normal")
    try:
        plev = float(stats.levene(*grupos.values(), center="median")[1])
    except Exception:
        plev = None
    return dict(normales=normales, razones=razones, levene_p=plev,
                homogeneas=(plev is None or plev > ALFA),
                recomienda_anova=all(ok is True for ok, _ in normales.values()))


def anova_un_factor(grupos, welch):
    datos = list(grupos.values())
    k = len(datos)
    ns = np.array([len(v) for v in datos], float)
    N = ns.sum()
    medias = np.array([v.mean() for v in datos])
    vars_ = np.array([v.var(ddof=1) for v in datos])
    todo = np.concatenate(datos)
    gm = todo.mean()
    sst = float(((todo - gm) ** 2).sum())
    ssb = float((ns * (medias - gm) ** 2).sum())
    eta2 = ssb / sst if sst > 0 else 0.0
    if welch and np.all(vars_ > 0):
        w = ns / vars_
        W = w.sum()
        mw = (w * medias).sum() / W
        tmp = ((1 - w / W) ** 2 / (ns - 1)).sum()
        num_ = (w * (medias - mw) ** 2).sum() / (k - 1)
        den = 1 + 2 * (k - 2) / (k ** 2 - 1) * tmp
        F = num_ / den
        df1, df2 = k - 1, (k ** 2 - 1) / (3 * tmp)
        p = float(stats.f.sf(F, df1, df2))
        nombre = "ANOVA de Welch"
    else:
        F, p = stats.f_oneway(*datos)
        df1, df2 = k - 1, N - k
        nombre = "ANOVA de un factor"
    return dict(F=float(F), p=float(p), df1=float(df1), df2=float(df2), eta2=float(eta2), nombre=nombre)


def posthoc_tukey(grupos):
    nombres = list(grupos)
    res = stats.tukey_hsd(*grupos.values())
    out = []
    for i in range(len(nombres)):
        for j in range(i + 1, len(nombres)):
            p = float(res.pvalue[i][j])
            if p <= ALFA:
                out.append((nombres[i], nombres[j], p))
    return out


def posthoc_games_howell(grupos):
    from scipy.stats import studentized_range
    nombres = list(grupos)
    k = len(nombres)
    out = []
    for i in range(k):
        for j in range(i + 1, k):
            a, b = grupos[nombres[i]], grupos[nombres[j]]
            va, vb = a.var(ddof=1) / len(a), b.var(ddof=1) / len(b)
            se2 = va + vb
            if se2 <= 0:
                continue
            t = (a.mean() - b.mean()) / np.sqrt(se2)
            df = se2 ** 2 / (va ** 2 / (len(a) - 1) + vb ** 2 / (len(b) - 1))
            p = float(studentized_range.sf(abs(t) * np.sqrt(2), k, df))
            if p <= ALFA:
                out.append((nombres[i], nombres[j], p))
    return out


def efecto_palabra(valor, clave):
    if clave == "kw":      # ε²
        return "despreciable" if valor < 0.01 else "pequeño" if valor < 0.08 else "moderado" if valor < 0.26 else "grande"
    return "despreciable" if valor < 0.01 else "pequeño" if valor < 0.06 else "moderado" if valor < 0.14 else "grande"   # η² (Cohen)


def comparar_grupos(y, g, ny, ng, metodo="kw"):
    """metodo: 'kw' (Kruskal-Wallis), 'anova' o 'auto' (ANOVA si los datos cumplen los supuestos; si no, Kruskal-Wallis)."""
    d = pd.DataFrame({"y": y, "g": g}).dropna()
    L = [f"  ▸ {ny}  según  {ng}"]
    grupos, excl = {}, []
    for k, v in d.groupby("g")["y"]:
        if len(v) >= MIN_N_GRUPO:
            grupos[k] = v.values.astype(float)
        else:
            excl.append(f"{k} (n={len(v)})")
    if len(grupos) < 2:
        L.append(f"      No evaluable: se necesitan ≥2 grupos con al menos {MIN_N_GRUPO} muestras.")
        return L, dict(ok=False, ny=ny, ng=ng, excl=excl,
                       motivo=f"hace falta que al menos 2 grupos tengan {MIN_N_GRUPO} muestras o más")
    medianas = {k: (float(np.median(v)), len(v)) for k, v in grupos.items()}
    medias = {k: (float(np.mean(v)), len(v)) for k, v in grupos.items()}
    sup = evaluar_supuestos(grupos)
    usar = "anova" if (metodo == "anova" or (metodo == "auto" and sup["recomienda_anova"])) else "kw"
    if excl:
        excl_txt = f"      Grupos excluidos por tener <{MIN_N_GRUPO} muestras: {', '.join(excl)}"
    n_tot = sum(len(v) for v in grupos.values())
    # --- líneas de supuestos (siempre, para poder recomendar)
    norm_txt = "; ".join(f"{k}: " + ("sin datos suficientes" if ok is None else ("normal" if ok else "no normal")) for k, (ok, _) in sup["normales"].items())
    L_sup = [f"      Supuestos del ANOVA — normalidad por grupo (Shapiro-Wilk, n ≥ 8): {norm_txt}.",
             "      Igualdad de varianzas (Brown-Forsythe/Levene): " + (f"p{fmt_p(sup['levene_p'])}" if sup["levene_p"] is not None else "n/d") +
             ("." if sup["homogeneas"] else " → varianzas desiguales (corresponde ANOVA de Welch)."),
             "      → " + ("Los datos cumplen la normalidad: ANOVA es una opción recomendada." if sup["recomienda_anova"]
                           else "No se cumplen los supuestos del ANOVA: se recomienda Kruskal-Wallis.")]
    sig = []
    adv = []
    if usar == "kw":
        L.append("      " + "   ".join(f"{k}: mediana {num(m)} (n={c})" for k, (m, c) in medianas.items()))
        if excl:
            L.append(excl_txt)
        try:
            H, p = stats.kruskal(*grupos.values())
        except ValueError:
            L.append("      No evaluable: todos los valores son idénticos.")
            return L, dict(ok=False, ny=ny, ng=ng, excl=excl, motivo="todos los valores son idénticos")
        eps = min(1.0, H / (n_tot - 1))
        efecto = efecto_palabra(eps, "kw")
        prueba = "Kruskal-Wallis"
        L.append(f"      {prueba}{' (equivale a Mann-Whitney con 2 grupos)' if len(grupos) == 2 else ''}: H={num(H)}, p{fmt_p(p)}  |  ε²={num(eps)} (efecto {efecto}, orientativo)")
        estad, estad_nom, gl, efecto_nom, centros, centro_nom, corta = float(H), "H", f"{len(grupos) - 1}", "ε²", medianas, "mediana", "Kruskal"
        if p <= ALFA:
            L.append(f"      → {ny} difiere según {ng}: NO son independientes.")
            if len(grupos) > 2:
                sig = [(a, b, pa) for a, b, pa in dunn_posthoc(grupos) if pa <= ALFA]
                L.append("      Post-hoc de Dunn (Bonferroni), pares distintos: " + "; ".join(f"{a} vs {b} (p{fmt_p(pa)})" for a, b, pa in sig)
                         if sig else "      Post-hoc de Dunn: ningún par individual alcanza significación tras la corrección.")
            else:
                sig = [tuple(list(grupos)[:2]) + (p,)]
        else:
            L.append(f"      → Sin evidencia de que {ny} cambie según {ng}: compatible con independencia.")
    else:
        L.append("      " + "   ".join(f"{k}: promedio {num(m)} (DE {num(float(np.std(grupos[k], ddof=1)))}, n={c})" for k, (m, c) in medias.items()))
        if excl:
            L.append(excl_txt)
        if all(np.std(v) == 0 for v in grupos.values()):
            L.append("      No evaluable: todos los valores son idénticos.")
            return L, dict(ok=False, ny=ny, ng=ng, excl=excl, motivo="todos los valores son idénticos")
        welch = not sup["homogeneas"]
        a_ = anova_un_factor(grupos, welch)
        p, eps = a_["p"], a_["eta2"]
        if not np.isfinite(p):
            L.append("      No evaluable: el ANOVA no pudo calcularse con estos datos.")
            return L, dict(ok=False, ny=ny, ng=ng, excl=excl, motivo="el ANOVA no pudo calcularse con estos datos")
        efecto = efecto_palabra(eps, "anova")
        prueba = a_["nombre"]
        gl_txt = f"{a_['df1']:.0f}, {a_['df2']:.1f}" if welch else f"{a_['df1']:.0f}, {a_['df2']:.0f}"
        L.append(f"      {prueba}{' (con 2 grupos equivale a la prueba t)' if len(grupos) == 2 else ''}: F({gl_txt})={num(a_['F'])}, p{fmt_p(p)}  |  η²={num(eps)} (efecto {efecto}, Cohen)")
        estad, estad_nom, gl, efecto_nom, centros, centro_nom = a_["F"], "F", gl_txt, "η²", medias, "promedio"
        corta = "Welch" if welch else "ANOVA"
        if not sup["recomienda_anova"]:
            adv = list(sup["razones"])
            L.append("      ⚠ Se aplicó ANOVA aunque no se cumplen sus supuestos (" + "; ".join(adv) + "): interpretá con cautela; Kruskal-Wallis sería más apropiado.")
        if p <= ALFA:
            L.append(f"      → {ny} difiere según {ng}: NO son independientes.")
            if len(grupos) > 2:
                try:
                    sig = posthoc_games_howell(grupos) if welch else posthoc_tukey(grupos)
                except Exception:
                    sig = [(a, b, pa) for a, b, pa in dunn_posthoc(grupos) if pa <= ALFA]
                    L.append("      (No se pudo calcular el post-hoc paramétrico; se usó Dunn.)")
                nombre_ph = "Games-Howell" if welch else "Tukey HSD"
                L.append(f"      Post-hoc de {nombre_ph}, pares distintos: " + "; ".join(f"{a} vs {b} (p{fmt_p(pa)})" for a, b, pa in sig)
                         if sig else f"      Post-hoc de {nombre_ph}: ningún par individual alcanza significación.")
            else:
                sig = [tuple(list(grupos)[:2]) + (p,)]
        else:
            L.append(f"      → Sin evidencia de que {ny} cambie según {ng}: compatible con independencia.")
    L += L_sup
    return L, dict(ok=True, ny=ny, ng=ng, clave=usar, prueba=prueba, prueba_corta=corta, p=float(p), estad=estad, estad_nom=estad_nom,
                   H=estad, gl=gl, eps=float(eps), efecto=efecto, efecto_nom=efecto_nom, centros=centros, centro_nom=centro_nom,
                   medianas=medianas, medias=medias, excl=excl, pares=sig, ngr=len(grupos), recom=bool(sup["recomienda_anova"]),
                   sup=sup, adv=adv)


def spearman_matriz(df_num):
    cols = list(df_num.columns)
    rho = pd.DataFrame(np.eye(len(cols)), index=cols, columns=cols)
    pv = pd.DataFrame(np.zeros((len(cols), len(cols))), index=cols, columns=cols)
    for i, a in enumerate(cols):
        for j in range(i + 1, len(cols)):
            d = df_num[[a, cols[j]]].dropna()
            if len(d) >= 3 and d[a].nunique() > 1 and d[cols[j]].nunique() > 1:
                r, p = stats.spearmanr(d[a], d[cols[j]])
            else:
                r, p = np.nan, np.nan
            rho.iloc[i, j] = rho.iloc[j, i] = r
            pv.iloc[i, j] = pv.iloc[j, i] = p
    return rho, pv


# =====================================================================
#  VIABILIDAD: KMO / BARTLETT
# =====================================================================
def kmo_bartlett(X):
    X = np.asarray(X, float)
    n, p = X.shape
    R = np.corrcoef(X, rowvar=False)
    det = np.linalg.det(R)
    if det <= 1e-300:
        chi2, pb = np.inf, 0.0
    else:
        chi2 = -(n - 1 - (2 * p + 5) / 6) * np.log(det)
        pb = stats.chi2.sf(chi2, p * (p - 1) / 2)
    inv = np.linalg.pinv(R)
    d = np.sqrt(np.outer(np.diag(inv), np.diag(inv)))
    A = -inv / d
    np.fill_diagonal(A, 0)
    R0 = R.copy()
    np.fill_diagonal(R0, 0)
    kmo = (R0 ** 2).sum() / ((R0 ** 2).sum() + (A ** 2).sum())
    msa = (R0 ** 2).sum(0) / ((R0 ** 2).sum(0) + (A ** 2).sum(0))
    return kmo, msa, chi2, pb


def kmo_pal(k):
    return ("excelente" if k >= 0.9 else "muy buena" if k >= 0.8 else "adecuada" if k >= 0.7
            else "aceptable" if k >= 0.6 else "insuficiente")


def calif_kmo(k):
    return ("maravillosa" if k >= 0.9 else "meritoria" if k >= 0.8 else "mediana" if k >= 0.7
            else "mediocre" if k >= 0.6 else "mala" if k >= 0.5 else "inaceptable")


# =====================================================================
#  CONSTRUCCIÓN DE LA MATRIZ MULTIVARIADA
# =====================================================================
def construir_matriz(data, cuant, modo, usar_log, roles):
    """modo: 'vars' | 'vars+indices' | 'indices'"""
    notas, cols = [], {}
    if modo != "indices":
        for c in cuant:
            x = data[c].astype(float)
            if usar_log:
                if (x.dropna() > 0).all():
                    cols[f"log {c}"] = np.log10(x)
                else:
                    cols[c] = x
                    notas.append(f"'{c}' tiene valores ≤0: no se pudo aplicar log10 y se usó sin transformar.")
            else:
                cols[c] = x
    if modo != "vars":
        faltan = [k for k in ("mayor", "media", "menor") if roles.get(k) in (None, NINGUNA)]
        if faltan:
            raise ValueError("Para los índices de forma debes indicar las columnas de dimensión mayor, media y menor "
                             f"(falta: {', '.join(faltan)}).")
        ma, me, mi = (data[roles[k]].astype(float) for k in ("mayor", "media", "menor"))
        incons = int(((me > ma) | (mi > me)).sum())
        if incons:
            notas.append(f"{incons} muestra(s) no cumplen mayor ≥ media ≥ menor (posible error de registro o de rol de columna).")
        cols["Elongación (media/mayor)"] = me / ma
        cols["Aplanamiento (menor/media)"] = mi / me
    if not cols:
        raise ValueError("No hay variables cuantitativas marcadas. El PCA solo trabaja con variables cuantitativas.")
    X = pd.DataFrame(cols).replace([np.inf, -np.inf], np.nan)
    total = len(X)
    X = X.dropna()
    if len(X) < total:
        notas.append(f"{total - len(X)} fila(s) descartadas por valores faltantes ({len(X)} de {total} utilizadas).")
    const = [c for c in X.columns if X[c].std(ddof=1) == 0]
    if const:
        X = X.drop(columns=const)
        notas.append(f"Variables sin variación excluidas: {', '.join(const)}.")
    return X, notas


# =====================================================================
#  PCA
# =====================================================================
def calcular_pca(X):
    n, p = X.shape
    Z = ((X - X.mean()) / X.std(ddof=1)).values
    U, S, Vt = np.linalg.svd(Z, full_matrices=False)
    eig = S ** 2 / (n - 1)
    ratio = eig / eig.sum()
    load = Vt.T * np.sqrt(eig)
    scores = U * S
    for j in range(len(S)):
        if load[:, j].sum() < 0:
            load[:, j] *= -1
            scores[:, j] *= -1
    return eig, ratio, load, scores


def describir_componente(nombres, L_, solo_indices):
    """Devuelve (texto técnico, tipo) con tipo en {'tamano','contraste','dominado','difuso'}."""
    L_ = np.asarray(L_, float)
    es_ind = np.array([nm.startswith(("Elongación", "Aplanamiento")) for nm in nombres])
    fuertes = [(nm, v) for nm, v in zip(nombres, L_) if abs(v) >= 0.4]
    pos = [nm for nm, v in fuertes if v > 0]
    neg = [nm for nm, v in fuertes if v < 0]
    tam = L_[~es_ind]
    if (not solo_indices and len(tam) >= 2 and np.all(np.abs(tam) >= 0.5)
            and (np.all(tam > 0) or np.all(tam < 0))):
        extra = ""
        if es_ind.any():
            extra = " Los índices de forma cargan: " + "; ".join(
                f"{nm} {v:+.2f}" for nm, v in zip(nombres, L_) if nm.startswith(("Elongación", "Aplanamiento"))) + "."
        return ("TAMAÑO GENERAL: todas las variables de tamaño cargan con el mismo signo y con fuerza "
                f"(|carga| entre {np.min(np.abs(tam)):.2f} y {np.max(np.abs(tam)):.2f}). "
                "Las muestras con valores altos son las más grandes/pesadas." + extra), "tamano"
    if pos and neg:
        return (f"CONTRASTE entre [{', '.join(pos)}] (+) y [{', '.join(neg)}] (−). "
                "Un eje con cargas de signo opuesto no mide tamaño sino proporciones/forma."), "contraste"
    if fuertes:
        return (f"Dominado por [{', '.join(pos or neg)}] (|carga| ≥ 0.4), sin una estructura de tamaño completa "
                "ni de contraste claro."), "dominado"
    return ("Componente DIFUSO: ninguna variable carga con claridad (|carga|<0.4); "
            "probablemente aporta poco o es ruido."), "difuso"


def informe_pca(X, notas, modo, usar_log, grupos, nombre_grupo):
    n, p = X.shape
    nombres = list(X.columns)
    eig, ratio, load, scores = calcular_pca(X)
    k = len(eig)
    acum = np.cumsum(ratio) * 100
    bs = np.array([sum(1.0 / i for i in range(j, p + 1)) / p for j in range(1, p + 1)])
    L = ["═" * 62, "INFORME TÉCNICO — PCA", "═" * 62, ""]
    L.append("1. DATOS UTILIZADOS")
    desc = {"vars": "variables cuantitativas seleccionadas", "vars+indices": "variables seleccionadas + índices de forma",
            "indices": "solo índices de forma"}[modo]
    L.append(f"   Muestras analizadas: {n}   |   Variables: {p} ({desc})" + ("; con log10" if usar_log and modo != "indices" else ""))
    L.append(f"   Variables: {', '.join(nombres)}")
    L.append("   Todas las variables se estandarizaron (media 0, desv. 1) antes del PCA.")
    for nt in notas:
        L.append(f"   ⚠ {nt}")
    L.append("")
    L.append("2. VARIANZA EXPLICADA Y NÚMERO DE COMPONENTES")
    L.append("   Comp.   Autovalor   % var.   % acum.   Palo roto(%)   ¿Retener?")
    for j in range(k):
        ret = []
        if eig[j] > 1:
            ret.append("Kaiser")
        if ratio[j] > bs[j]:
            ret.append("Palo roto")
        L.append(f"   PC{j + 1:<5} {eig[j]:>9.3f}   {ratio[j] * 100:>6.1f}   {acum[j]:>7.1f}   {bs[j] * 100:>11.1f}   {' + '.join(ret) if ret else 'no'}")
    L.append("")
    L.append("3. CARGAS (correlación variable–componente)")
    tipos_pc = []
    for j in range(min(2, k)):
        L.append(f"   PC{j + 1} ({ratio[j] * 100:.1f} %):")
        orden = np.argsort(-np.abs(load[:, j]))
        L.append("     Cargas: " + "; ".join(f"{nombres[i]} {load[i, j]:+.2f}" for i in orden))
        txt, tipo = describir_componente(nombres, load[:, j], modo == "indices")
        tipos_pc.append(tipo)
        L.append("     → " + txt)
    L.append("")
    grp_res = []
    if grupos is not None:
        L.append(f"4. COMPARACIÓN DE GRUPOS EN EL ESPACIO DEL PCA  (grupos = {nombre_grupo})")
        g = pd.Series(grupos, index=X.index)
        for j in range(min(2, k)):
            sc = pd.Series(scores[:, j], index=X.index)
            L.append(f"   PC{j + 1}:")
            gr, medias = {}, {}
            for cat, v in sc.groupby(g):
                L.append(f"     • {cat}: n={len(v)}, media={v.mean():+.2f}, mediana={v.median():+.2f}")
                medias[cat] = (float(v.mean()), len(v))
                if len(v) >= MIN_N_GRUPO:
                    gr[cat] = v.values
            entrada = dict(pc=j, ok=False, medias=medias, pares=[], motivo="")
            if len(gr) >= 2:
                try:
                    H, pk = stats.kruskal(*gr.values())
                    nn = sum(len(v) for v in gr.values())
                    eps = min(1.0, H / (nn - 1))
                    L.append(f"     Kruskal-Wallis: H={num(H)}, p{fmt_p(pk)}, ε²={num(eps)}")
                    sig = []
                    if pk <= ALFA and len(gr) > 2:
                        sig = [(a, b, pa) for a, b, pa in dunn_posthoc(gr) if pa <= ALFA]
                        if sig:
                            L.append("       Pares distintos (Dunn-Bonferroni): " +
                                     "; ".join(f"{a} vs {b} (p{fmt_p(pa)})" for a, b, pa in sig))
                    elif pk <= ALFA and len(gr) == 2:
                        sig = [tuple(list(gr)[:2]) + (pk,)]
                    entrada.update(ok=True, p=pk, eps=eps, pares=sig, tested=list(gr), H=float(H), k=len(gr))
                except ValueError:
                    entrada["motivo"] = "todos los valores son idénticos"
            else:
                L.append(f"     No evaluable (se necesitan ≥2 grupos con ≥{MIN_N_GRUPO} muestras).")
                entrada["motivo"] = f"se necesitan al menos 2 grupos con {MIN_N_GRUPO} muestras o más"
            grp_res.append(entrada)
        L.append("")
    return "\n".join(L), (eig, ratio, load, scores, bs), grp_res, tipos_pc


# =====================================================================
#  MCA
# =====================================================================
def calcular_mca(dfc):
    bloques, etiquetas, var_de, frec = [], [], [], []
    for c in dfc.columns:
        d = pd.get_dummies(dfc[c]).astype(float)
        for cat in d.columns:
            etiquetas.append(f"{c}={cat}")
            var_de.append(c)
            frec.append(int(d[cat].sum()))
        bloques.append(d)
    Z = pd.concat(bloques, axis=1).values
    n, J = Z.shape
    Q = dfc.shape[1]
    P = Z / (n * Q)
    r, c = P.sum(1), P.sum(0)
    S = (P - np.outer(r, c)) / np.sqrt(np.outer(r, c))
    U, s, Vt = np.linalg.svd(S, full_matrices=False)
    nd = J - Q
    lam = s[:nd] ** 2
    F = (U[:, :nd] * s[:nd]) / np.sqrt(r)[:, None]
    G = (Vt[:nd].T * s[:nd]) / np.sqrt(c)[:, None]
    ctr = Vt[:nd].T ** 2
    # Inercias ajustadas (Greenacre, 2007, cap. 19). lam son las inercias principales de la
    # tabla disyuntiva completa, por lo que la corrección se aplica sobre lam (no sobre su raíz,
    # que solo corresponde cuando se parte de las inercias de la tabla de Burt).
    mask = lam > 1.0 / Q
    adj = np.zeros_like(lam)
    adj[mask] = (Q / (Q - 1.0)) ** 2 * (lam[mask] - 1.0 / Q) ** 2
    # Benzécri: porcentaje sobre la suma de las inercias ajustadas (tiende a sobrestimar).
    pct_benz = adj / adj.sum() * 100 if adj.sum() > 0 else adj
    # Greenacre: porcentaje sobre la inercia total ajustada (criterio informado en la tesis).
    tot_adj = (Q / (Q - 1.0)) * ((lam ** 2).sum() - (J - Q) / Q ** 2)
    pct_adj = adj / tot_adj * 100 if tot_adj > 0 else adj
    return dict(F=F, G=G, ctr=ctr, lam=lam, pct_raw=lam / lam.sum() * 100, pct_adj=pct_adj, pct_benz=pct_benz,
                etiquetas=etiquetas, var_de=var_de, frec=np.array(frec), n=n, J=J, Q=Q, nd=nd)


def preparar_mca(data, cual):
    notas, cols = [], []
    for c in cual:
        nu = data[c].nunique()
        if nu < 2:
            notas.append(f"'{c}' tiene una sola categoría: excluida.")
        elif nu > MAX_CAT:
            notas.append(f"'{c}' tiene {nu} categorías (> {MAX_CAT}): excluida.")
        else:
            cols.append(c)
    if len(cols) < 2:
        raise ValueError("El MCA necesita al menos 2 categorías (variables cualitativas) con entre 2 y "
                         f"{MAX_CAT} valores distintos. Las variables cuantitativas continuas no pueden entrar en un MCA "
                         "(salvo que antes se agrupen en rangos, por ejemplo chico/mediano/grande).\n" + "\n".join(notas))
    d = data[cols]
    tot = len(d)
    d = d.dropna()
    if len(d) < tot:
        notas.append(f"{tot - len(d)} fila(s) descartadas por valores faltantes ({len(d)} de {tot} utilizadas).")
    return d, notas


def informe_mca(m, notas, nombres_vars):
    n, J, Q, nd = m["n"], m["J"], m["Q"], m["nd"]
    L = ["═" * 62, "INFORME DE INTERPRETACIÓN — MCA", "═" * 62, ""]
    L.append("1. DATOS UTILIZADOS")
    L.append(f"   Muestras: {n}   |   Variables: {Q} ({', '.join(nombres_vars)})   |   Categorías totales: {J}")
    for nt in notas:
        L.append(f"   ⚠ {nt}")
    if n < 30:
        L.append(f"   ⚠ Con n={n} (<30) el MCA es inestable.")
    raras = [(e, f) for e, f in zip(m["etiquetas"], m["frec"]) if f < 5 or f / n < 0.05]
    if raras:
        L.append("   ⚠ Categorías raras (<5 casos o <5 %), que tienden a dominar los ejes: " +
                 ", ".join(f"{e} (n={f})" for e, f in raras))
    L.append("")
    L.append("2. INERCIA (VARIANZA) POR DIMENSIÓN")
    L.append("   Dim.   Autovalor   % bruto   % ajustado (Greenacre)   % Benzécri")
    for k in range(min(5, nd)):
        L.append(f"   {k + 1:<5} {m['lam'][k]:>9.3f}   {m['pct_raw'][k]:>7.1f}   {m['pct_adj'][k]:>19.1f}   {m['pct_benz'][k]:>10.1f}")
    L.append("   El % bruto en MCA suele subestimar mucho lo explicado; el % corregido es más realista.")
    L.append("")
    L.append("3. LECTURA DE LOS EJES (categorías que más contribuyen; contribución media = "
             f"{100.0 / J:.1f} %)")
    for k in range(min(2, nd)):
        L.append(f"   Dimensión {k + 1} ({m['pct_adj'][k]:.1f} % corregido):")
        c = m["ctr"][:, k]
        orden = [i for i in np.argsort(-c) if c[i] > 1.0 / J][:8]
        pos = [i for i in orden if m["G"][i, k] > 0]
        neg = [i for i in orden if m["G"][i, k] < 0]
        f = lambda ii: ", ".join(f"{m['etiquetas'][i]} ({c[i] * 100:.0f} %)" for i in ii) or "—"
        L.append(f"     Polo (+): {f(pos)}")
        L.append(f"     Polo (−): {f(neg)}")
        if orden and c[orden[0]] > 0.4 and m["frec"][orden[0]] < max(5, 0.05 * n):
            L.append(f"     ⚠ Este eje lo determina casi solo una categoría rara ({m['etiquetas'][orden[0]]}): "
                     "puede reflejar una rareza y no un patrón.")
        L.append("     → Categorías del mismo polo tienden a coincidir en las mismas muestras; las de polos opuestos, a excluirse.")
        L.append("")
    L.append("4. PRECAUCIONES")
    L.append("   • Cercanía en el mapa = asociación entre categorías; confirmala con chi-cuadrado (pestaña 2).")
    L.append("   • Las distancias entre categorías de variables distintas no son distancias exactas, sino tendencias.")
    return "\n".join(L)


# =====================================================================
#  ETIQUETAS SIN SUPERPOSICIÓN
# =====================================================================
def nueva_fig(w, h):
    fig = Figure(figsize=(w, h), layout="constrained")
    FigureCanvasAgg(fig)
    fig._etiquetas = []
    return fig


def _corto(t, n=28):
    t = str(t)
    return t if len(t) <= n else t[: n - 1] + "…"


def registrar_etiquetas(fig, ax, textos, anclas, obst):
    """Registra textos que deben separarse entre sí y de los puntos (obst).
    El reacomodo se hace al dibujar, con el tamaño final del gráfico."""
    lineas = []
    for a in anclas:
        ln = Line2D([a[0], a[0]], [a[1], a[1]], lw=0.6, color="#777777", alpha=0.85, zorder=2)
        ax.add_line(ln)
        lineas.append(ln)
    fig._etiquetas.append(dict(ax=ax, textos=textos, lineas=lineas, anclas=np.asarray(anclas, float).reshape(-1, 2),
                               orig=np.array([t.get_position() for t in textos], float),
                               obst=np.asarray(obst, float).reshape(-1, 2)))


def _repeler(e, rend, iters=300):
    ax, textos, lineas = e["ax"], e["textos"], e["lineas"]
    n = len(textos)
    if n == 0:
        return
    for t, o in zip(textos, e["orig"]):
        t.set_position((float(o[0]), float(o[1])))
    tr = ax.transData
    caja = ax.get_window_extent(rend)
    centro = np.array([(caja.x0 + caja.x1) / 2, (caja.y0 + caja.y1) / 2])
    pts = tr.transform(e["obst"]) if len(e["obst"]) else np.empty((0, 2))
    pos = np.array(tr.transform(e["orig"]), float)
    anc = np.array(tr.transform(e["anclas"]), float)
    wh = np.array([[b.width, b.height] for b in (t.get_window_extent(rend) for t in textos)], float)
    pad = 3.0
    lo = np.array([caja.x0, caja.y0]) + wh / 2 + 2
    hi = np.array([caja.x1, caja.y1]) - wh / 2 - 2
    for _ in range(iters):
        mov = np.zeros((n, 2))
        dx = pos[None, :, 0] - pos[:, None, 0]
        dy = pos[None, :, 1] - pos[:, None, 1]
        ox = (wh[:, None, 0] + wh[None, :, 0]) / 2 + pad - np.abs(dx)
        oy = (wh[:, None, 1] + wh[None, :, 1]) / 2 + pad - np.abs(dy)
        sol = np.triu((ox > 0) & (oy > 0), k=1)
        for i, j in zip(*np.nonzero(sol)):
            if ox[i, j] < oy[i, j]:
                s = np.sign(dx[i, j]) or (1.0 if i < j else -1.0)
                mov[i, 0] -= s * ox[i, j] / 2
                mov[j, 0] += s * ox[i, j] / 2
            else:
                s = np.sign(dy[i, j]) or (1.0 if i < j else -1.0)
                mov[i, 1] -= s * oy[i, j] / 2
                mov[j, 1] += s * oy[i, j] / 2
        if len(pts):
            for i in range(n):
                d = pts - pos[i]
                dentro = (np.abs(d[:, 0]) < wh[i, 0] / 2 + pad) & (np.abs(d[:, 1]) < wh[i, 1] / 2 + pad)
                if dentro.any():
                    v = pos[i] - pts[dentro].mean(axis=0)
                    nv = float(np.hypot(v[0], v[1]))
                    if nv < 1e-6:
                        v = pos[i] - centro
                        nv = float(np.hypot(v[0], v[1]))
                        if nv < 1e-6:
                            v, nv = np.array([1.0, 1.0]), 1.4142
                    mov[i] += v / nv * 3.0
        pos += mov * 0.9
        pos = np.minimum(np.maximum(pos, lo), np.maximum(lo, hi))
        if np.abs(mov).max() < 0.25:
            break
    nuevo = tr.inverted().transform(pos)
    lejos = np.hypot(*(pos - anc).T) > 0.7 * wh[:, 1]
    for t, ln, p_, a, v in zip(textos, lineas, nuevo, e["anclas"], lejos):
        t.set_position((float(p_[0]), float(p_[1])))
        ln.set_data([a[0], p_[0]], [a[1], p_[1]])
        ln.set_visible(bool(v))


def ajustar_etiquetas(fig):
    ents = getattr(fig, "_etiquetas", None)
    if not ents:
        return
    try:
        if not isinstance(fig.canvas, FigureCanvasAgg):
            FigureCanvasAgg(fig)
        fig.canvas.draw()
        rend = fig.canvas.get_renderer()
        for e in ents:
            _repeler(e, rend)
    except Exception:
        traceback.print_exc()


def _marcar_ticks(ax, k, eje="x"):
    """Si hay muchos ticks, muestra solo algunos para que no se superpongan."""
    if k > 10:
        paso = 2 if k <= 20 else 3
        ax.set_xticks([i for i in range(1, k + 1) if i % paso == 1 or i == k])


# =====================================================================
#  FIGURAS
# =====================================================================
def fig_pca(X, res, grupos, nombre_grupo):
    eig, ratio, load, scores, bs = res
    nombres = list(X.columns)
    fig = nueva_fig(6.0, 6.0)
    gs = fig.add_gridspec(2, 1, height_ratios=[3, 1.1])
    ax = fig.add_subplot(gs[0])
    cmap = matplotlib.colormaps["tab10" if (grupos is None or len(set(grupos)) <= 10) else "tab20"]
    if grupos is None:
        ax.scatter(scores[:, 0], scores[:, 1], s=34, color="#2b5c8f", edgecolor="k", alpha=0.8, linewidth=0.5)
    else:
        g = np.asarray(grupos, dtype=object)
        cats = sorted(set(g))
        for i, cat in enumerate(cats):
            m = g == cat
            col = cmap(i % cmap.N)
            ax.scatter(scores[m, 0], scores[m, 1], s=36, color=col, edgecolor="k", linewidth=0.5, alpha=0.85,
                       label=f"{_corto(cat, 22)} (n={m.sum()})")
            if m.sum() >= 5:
                pts = scores[m, :2]
                cov = np.cov(pts.T)
                if np.all(np.isfinite(cov)) and np.linalg.matrix_rank(cov) == 2:
                    w, v = np.linalg.eigh(cov)
                    ang = np.degrees(np.arctan2(v[1, 1], v[0, 1]))
                    sc = np.sqrt(stats.chi2.ppf(0.95, 2))
                    ax.add_patch(Ellipse(pts.mean(0), 2 * sc * np.sqrt(w[1]), 2 * sc * np.sqrt(w[0]), angle=ang,
                                         fill=False, edgecolor=col, linestyle="--", linewidth=1.1, alpha=0.8))
        muchos = len(cats) > 8
        ax.legend(title=_corto(nombre_grupo, 22), fontsize=6 if muchos else 8, title_fontsize=7 if muchos else 8,
                  loc="best", framealpha=0.85, ncol=2 if muchos else 1)
    esc = 0.8 * np.abs(scores[:, :2]).max() / max(np.abs(load[:, :2]).max(), 1e-9)
    fin = np.abs(load[:, :2] * esc)
    xm = max(np.abs(scores[:, 0]).max(), fin[:, 0].max() * 1.2) * 1.08
    ym = max(np.abs(scores[:, 1]).max(), fin[:, 1].max() * 1.2) * 1.08
    ax.set_xlim(-xm, xm)
    ax.set_ylim(-ym, ym)
    ax.axhline(0, color="grey", ls="--", lw=0.7)
    ax.axvline(0, color="grey", ls="--", lw=0.7)
    textos, anclas = [], []
    fs = 8 if len(nombres) <= 8 else 7 if len(nombres) <= 12 else 6
    for i, nm in enumerate(nombres):
        tip = (load[i, 0] * esc, load[i, 1] * esc)
        ax.annotate("", xy=tip, xytext=(0, 0), arrowprops=dict(arrowstyle="->", color="#b22222", lw=1.3))
        t = ax.text(tip[0] * 1.08, tip[1] * 1.08, _corto(nm, 30), color="#8b1a1a", fontsize=fs, fontweight="bold",
                    ha="center", va="center", zorder=6,
                    bbox=dict(boxstyle="round,pad=0.15", fc="white", ec="none", alpha=0.8))
        textos.append(t)
        anclas.append(tip)
    registrar_etiquetas(fig, ax, textos, anclas, scores[:, :2])
    ax.set_xlabel(f"PC1 ({ratio[0] * 100:.1f} %)")
    ax.set_ylabel(f"PC2 ({ratio[1] * 100:.1f} %)")
    ax.set_title("Biplot PCA (elipses 95 %, grupos con n≥5)" if grupos is not None else "Biplot PCA", fontsize=10)
    ax2 = fig.add_subplot(gs[1])
    idx = np.arange(1, len(ratio) + 1)
    ax2.bar(idx, ratio * 100, color="#2b5c8f", alpha=0.85, label="% varianza")
    ax2.plot(idx, bs * 100, "o--", color="#b22222", ms=4, label="Palo roto")
    ax2.plot(idx, np.cumsum(ratio) * 100, "s-", color="#444", ms=3, label="% acumulado")
    ax2.set_xticks(idx)
    ax2.set_xticklabels([f"PC{i}" for i in idx], fontsize=8 if len(idx) <= 10 else 6)
    if len(idx) > 10:
        ax2.set_xticks([i for i in idx if i % 2 == 1 or i == len(idx)])
        ax2.set_xticklabels([f"PC{i}" for i in idx if i % 2 == 1 or i == len(idx)], fontsize=6)
    ax2.set_ylabel("%")
    ax2.set_title("Varianza explicada", fontsize=9)
    ax2.legend(fontsize=7)
    return fig


def fig_mca(m):
    fig = nueva_fig(6.0, 6.0)
    gs = fig.add_gridspec(2, 1, height_ratios=[3, 1.1])
    ax = fig.add_subplot(gs[0])
    F2, G2 = m["F"][:, :2], m["G"][:, :2]
    if F2.shape[1] < 2:
        F2 = np.hstack([F2, np.zeros((len(F2), 1))])
        G2 = np.hstack([G2, np.zeros((len(G2), 1))])
    ax.scatter(F2[:, 0], F2[:, 1], s=14, color="#bbbbbb", alpha=0.5, label="Muestras")
    vars_u = list(dict.fromkeys(m["var_de"]))
    cmap = matplotlib.colormaps["tab10"]
    todo = np.vstack([F2, G2])
    mx, my = np.ptp(todo[:, 0]) or 1.0, np.ptp(todo[:, 1]) or 1.0
    ax.set_xlim(todo[:, 0].min() - 0.18 * mx, todo[:, 0].max() + 0.18 * mx)
    ax.set_ylim(todo[:, 1].min() - 0.18 * my, todo[:, 1].max() + 0.18 * my)
    fs = 8 if len(m["etiquetas"]) <= 14 else 7 if len(m["etiquetas"]) <= 24 else 6
    textos, anclas = [], []
    for i, (lab, v) in enumerate(zip(m["etiquetas"], m["var_de"])):
        col = cmap(vars_u.index(v) % 10)
        ax.scatter(G2[i, 0], G2[i, 1], s=70, color=col, edgecolor="k", zorder=3)
        t = ax.text(G2[i, 0], G2[i, 1], _corto(lab, 34), fontsize=fs, color=col, fontweight="bold", ha="center", va="center",
                    zorder=6, bbox=dict(boxstyle="round,pad=0.15", fc="white", ec="none", alpha=0.8))
        textos.append(t)
        anclas.append((G2[i, 0], G2[i, 1]))
    registrar_etiquetas(fig, ax, textos, anclas, np.vstack([F2, G2]))
    ax.axhline(0, color="grey", ls="--", lw=0.7)
    ax.axvline(0, color="grey", ls="--", lw=0.7)
    ax.set_xlabel(f"Dim 1 ({m['pct_adj'][0]:.1f} % corregido)")
    ax.set_ylabel(f"Dim 2 ({m['pct_adj'][1]:.1f} % corregido)" if m["nd"] > 1 else "Dim 2")
    ax.set_title("MCA: mapa de categorías (puntos grises = muestras)", fontsize=10)
    ax2 = fig.add_subplot(gs[1])
    k = min(8, m["nd"])
    idx = np.arange(1, k + 1)
    ax2.bar(idx, m["pct_adj"][:k], color="#2b5c8f", alpha=0.85, label="% corregido")
    ax2.plot(idx, m["pct_raw"][:k], "o--", color="#b22222", ms=4, label="% bruto")
    ax2.set_xticks(idx)
    ax2.set_xlabel("Dimensión")
    ax2.set_ylabel("%")
    ax2.set_title("Inercia por dimensión", fontsize=9)
    ax2.legend(fontsize=7)
    return fig


def fig_univariada(serie, nombre, tipo, usar_log=False):
    fig = nueva_fig(4.8, 3.4)
    if tipo == "cuant":
        x = serie.dropna().astype(float)
        et = nombre
        if usar_log and len(x) and (x > 0).all():
            x, et = np.log10(x), f"log10({nombre})"
        gs = fig.add_gridspec(2, 1, height_ratios=[3, 1])
        ax = fig.add_subplot(gs[0])
        if len(x):
            ax.hist(x, bins="auto" if len(x) > 4 else 3, density=True, color="#2b5c8f", alpha=0.75, edgecolor="white")
            if len(x) >= 5 and x.std() > 0:
                xs = np.linspace(x.min(), x.max(), 200)
                ax.plot(xs, stats.gaussian_kde(x)(xs), color="#b22222", lw=1.6)
        ax.set_title(f"Distribución de {_corto(et, 40)}", fontsize=10)
        ax.set_ylabel("Densidad")
        ax2 = fig.add_subplot(gs[1], sharex=ax)
        if len(x):
            ax2.boxplot(x, vert=False, showmeans=True, widths=0.6)
        ax2.set_yticks([])
        ax2.set_xlabel(_corto(et, 40))
    else:
        cnt = serie.dropna().value_counts()
        extra = max(0, len(cnt) - 20)
        cnt = cnt.head(20)
        ax = fig.add_subplot(111)
        fs = 9 if len(cnt) <= 10 else 8 if len(cnt) <= 14 else 7
        ax.barh(range(len(cnt)), cnt.values[::-1], color="#2b5c8f", alpha=0.85)
        ax.set_yticks(range(len(cnt)))
        ax.set_yticklabels([_corto(i, 28) for i in cnt.index][::-1], fontsize=fs)
        for i, v in enumerate(cnt.values[::-1]):
            ax.text(v, i, f" {v}", va="center", fontsize=fs - 1)
        ax.margins(x=0.12)
        ax.set_title(f"Frecuencias de {_corto(nombre, 40)}" + (f"  (20 más frecuentes; {extra} categorías más omitidas)" if extra else ""), fontsize=9 if extra else 10)
        ax.set_xlabel("Número de muestras")
    return fig


def fig_heatmap(rho):
    fig = nueva_fig(5, 4.2)
    ax = fig.add_subplot(111)
    cols = list(rho.columns)
    n = len(cols)
    fs = 9 if n <= 6 else 8 if n <= 9 else 7 if n <= 12 else 6
    im = ax.imshow(rho.values.astype(float), cmap="RdBu_r", vmin=-1, vmax=1)
    ax.set_xticks(range(n))
    ax.set_yticks(range(n))
    ax.set_xticklabels([_corto(c, 20) for c in cols], rotation=45, ha="right", fontsize=fs)
    ax.set_yticklabels([_corto(c, 20) for c in cols], fontsize=fs)
    if n <= 12:
        for i in range(n):
            for j in range(n):
                v = rho.values[i, j]
                if np.isfinite(v):
                    ax.text(j, i, f"{v:.2f}", ha="center", va="center", fontsize=fs, color="white" if abs(v) > 0.6 else "black")
    fig.colorbar(im, ax=ax, shrink=0.8)
    ax.set_title("Correlación de Spearman", fontsize=10)
    return fig


def fig_mensaje(texto):
    fig = nueva_fig(5, 3)
    ax = fig.add_subplot(111)
    ax.axis("off")
    ax.text(0.5, 0.5, texto, ha="center", va="center", wrap=True, fontsize=10, color="#555")
    return fig


# =====================================================================
#  GUÍA EN LENGUAJE SENCILLO
#  Cada elemento es (etiqueta, texto). Etiquetas:
#    paso  = título del paso      h    = subtítulo        p    = texto normal
#    sig   = significativo / hay relación (verde)         ok   = todo bien (verde)
#    nosig = sin diferencia / independiente (gris)        info = explicación (azul)
#    warn  = precaución (naranja)                         bad  = no se puede (rojo)
# =====================================================================
EXPLICA_P = ("Cómo leer los resultados: «significativo» quiere decir que es muy poco probable que lo observado "
             "se deba al azar (p menor a 0.05; cuanto más chico el p, más seguro). «No significativo» no prueba que "
             "no haya diferencia: solo que, con estos datos, no se puede afirmar.")


def f_num(x):
    if x is None or not np.isfinite(x):
        return "n/d"
    a = abs(x)
    return f"{x:.0f}" if a >= 100 else f"{x:.1f}" if a >= 1 else f"{x:.2f}"


def lista_y(items):
    items = [str(i) for i in items]
    if len(items) <= 1:
        return "".join(items)
    return ", ".join(items[:-1]) + " y " + items[-1]


def pal_fuerza_rho(r):
    a = abs(r)
    return ("muy fuerte" if a >= 0.9 else "fuerte" if a >= 0.7 else "moderada" if a >= 0.4
            else "débil" if a >= 0.2 else "prácticamente nula")


def items_a_texto(items, tecnico="", resumen=None):
    marca = {"paso": "\n=== ", "h": "\n-- "}
    out = []
    for tag, t in items:
        out.append(marca.get(tag, "") + t + (" ===" if tag == "paso" else ""))
    if tecnico:
        out += ["", "━━━━━━ DETALLE TÉCNICO ━━━━━━", tecnico]
    if resumen:
        out += ["", "━━━━━━ RESUMEN PARA INFORME ━━━━━━", ""] + ["\n".join([(p[1] if isinstance(p, tuple) else p), ""]) for p in resumen]
    return "\n".join(out)


# ---------------------------------------------------------------- PESTAÑA 1
def narrar_cuant(nombre, s):
    x = s.dropna().astype(float)
    n, falt = len(x), len(s) - len(x)
    G = [("h", f"{nombre}  —  una VARIABLE CUANTITATIVA (se expresa con números)")]
    if n == 0:
        G.append(("bad", "✖ No hay datos válidos en esta columna."))
        return G
    media, med = x.mean(), x.median()
    sd = x.std(ddof=1) if n > 1 else float("nan")
    cv = sd / media * 100 if (n > 1 and media != 0) else float("nan")
    t = (f"Hay {n} valores" + (f" (faltan {falt})" if falt else "") +
         f", que van de {f_num(x.min())} a {f_num(x.max())}. El valor típico (la mediana: la mitad de las muestras queda "
         f"por debajo y la otra mitad por encima) es {f_num(med)}; el promedio es {f_num(media)}.")
    if n >= 8 and med != 0 and abs(media - med) / abs(med) > 0.15:
        mayor = media > med
        t += (f" El promedio es {'mayor' if mayor else 'menor'} que la mediana porque unas pocas muestras muy "
              f"{'grandes' if mayor else 'chicas'} lo arrastran; para describir la muestra típica conviene la mediana.")
    G.append(("p", t))
    if np.isfinite(cv):
        niv = "poca" if cv < 15 else "moderada" if cv < 35 else "mucha"
        G.append(("p", f"Variación entre muestras: {niv}. La desviación estándar ({f_num(sd)}) equivale al {cv:.0f} % del promedio"
                       + (", es decir que las muestras son muy distintas entre sí." if cv >= 35 else ".")))
    diag, p, prueba = diagnostico_distribucion(x)
    sk = stats.skew(x, bias=False) if n >= 3 else 0.0
    if p is None:
        G.append(("info", f"Forma de la distribución: {diag}."))
    elif abs(sk) >= 1:
        lado = ("derecha: hay muchas muestras chicas y pocas muy grandes" if sk > 0
                else "izquierda: hay muchas muestras grandes y pocas muy chicas")
        G.append(("warn", f"⚠ NO tiene forma de campana (no es normal): está sesgada hacia la {lado} (asimetría = {sk:.1f}; "
                          "0 sería perfectamente simétrica). Es habitual en, por ejemplo, estudios líticos. Por eso conviene usar pruebas "
                          "no paramétricas (Spearman, Kruskal-Wallis) y/o trabajar con el logaritmo."))
    elif p <= ALFA:
        G.append(("warn", f"⚠ Se aparta algo de la forma de campana (asimetría = {sk:.1f}). Por prudencia, usá pruebas no paramétricas."))
    else:
        G.append(("ok", f"✔ Tiene forma de campana (distribución normal): los valores se reparten parejo alrededor del promedio "
                        f"(asimetría = {sk:.1f}). Se pueden usar pruebas paramétricas (ANOVA, Pearson)."))
    q1, q3 = x.quantile(0.25), x.quantile(0.75)
    iqr = q3 - q1
    atip = int(((x < q1 - 1.5 * iqr) | (x > q3 + 1.5 * iqr)).sum())
    if atip:
        G.append(("warn", f"⚠ Hay {atip} muestra(s) con valores atípicos (muy alejados del resto). Revisá si son errores de carga "
                          "o muestras realmente excepcionales."))
    if n < 8:
        G.append(("warn", f"⚠ Son pocas muestras (n={n}): no se puede juzgar bien la forma de la distribución."))
    return G


def narrar_cual(nombre, s):
    x = s.dropna()
    n = len(x)
    G = [("h", f"{nombre}  —  una CATEGORÍA (variable cualitativa)")]
    if n == 0:
        G.append(("bad", "✖ No hay datos válidos en esta columna."))
        return G
    cnt = x.value_counts()
    top = [f"{c} ({v} muestras, {v / n * 100:.0f} %)" for c, v in list(cnt.items())[:6]]
    G.append(("p", f"Se registraron {n} muestras en {len(cnt)} categoría(s): {lista_y(top)}" +
                   (" y otras." if len(cnt) > 6 else ".") +
                   " Al ser una categoría no se calcula promedio ni desviación: solo se cuentan frecuencias."))
    if len(cnt) == 1:
        G.append(("warn", "⚠ Hay una sola categoría: no aporta variación y no sirve para comparar."))
    elif cnt.iloc[0] / n > 0.7:
        G.append(("warn", f"⚠ La categoría «{cnt.index[0]}» domina ({cnt.iloc[0] / n * 100:.0f} %): puede sesgar los análisis siguientes."))
    elif cnt.iloc[-1] / n >= 0.1 and cnt.iloc[0] / n < 0.5:
        G.append(("ok", "✔ Las categorías están repartidas de forma bastante equilibrada, lo que favorece las comparaciones."))
    dups = {}
    for v in cnt.index:
        dups.setdefault(" ".join(sin_acentos(v).lower().split()), []).append(str(v))
    dup = [vs for vs in dups.values() if len(vs) > 1]
    if dup:
        G.append(("warn", "⚠ Posibles categorías duplicadas por escribirse distinto: " +
                          "; ".join(" / ".join(f"«{x}»" for x in vs) for vs in dup) +
                          ". Activá «Unificar mayúsculas/acentos» en el paso 1 o corregilas en tu planilla."))
    raras = [str(k) for k, v in cnt.items() if v < 5]
    if raras:
        G.append(("warn", f"⚠ Estas categorías tienen menos de 5 muestras: {lista_y(raras)}. Los tests que las incluyan serán poco fiables."))
    if len(cnt) > MAX_CAT:
        G.append(("bad", f"✖ Tiene más de {MAX_CAT} categorías (¿es un identificador?). Se excluirá de los tests y del MCA."))
    return G


def guia_univariada(data, cols, tipos):
    G = [("paso", "PASO 1 — Conocer cada variable por separado"),
         ("info", "Qué se hace acá: se describe cada columna una por una (qué valores toma, cómo se reparten). "
                  "Es el primer chequeo antes de relacionar variables entre sí.")]
    cuant = [c for c in cols if tipos[c] == "cuant"]
    cual = [c for c in cols if tipos[c] == "cual"]
    for c in cols:
        G += narrar_cuant(c, data[c]) if tipos[c] == "cuant" else narrar_cual(c, data[c])
    G.append(("h", "RESUMEN GENERAL"))
    G.append(("p", f"Seleccionaste {len(cuant)} variable(s) cuantitativa(s) y {len(cual)} variable(s) cualitativa(s) (categorías)."))
    if cuant:
        cvs, no_norm = {}, []
        for c in cuant:
            x = data[c].dropna().astype(float)
            if len(x) > 1 and x.mean() > 0:
                cvs[c] = x.std(ddof=1) / x.mean() * 100
            _, p, _ = diagnostico_distribucion(x)
            if len(x) >= 3 and (abs(stats.skew(x, bias=False)) >= 1 or (p is not None and p <= ALFA)):
                no_norm.append(c)
        if len(cvs) >= 2:
            mx, mn = max(cvs, key=cvs.get), min(cvs, key=cvs.get)
            G.append(("p", f"La variable cuantitativa con mayor variación relativa entre muestras es «{mx}» ({cvs[mx]:.0f} % del promedio) y la más "
                           f"homogénea es «{mn}» ({cvs[mn]:.0f} %). La variación relativa permite comparar variables cuantitativas con unidades distintas."))
        if no_norm:
            G.append(("warn", f"⚠ {len(no_norm)} de {len(cuant)} variables cuantitativas NO son normales ({lista_y(no_norm)}): usaremos pruebas "
                              "no paramétricas, que no exigen forma de campana."))
        else:
            G.append(("ok", "✔ Todas las variables cuantitativas son razonablemente normales."))
    if cuant and cual:
        G.append(("bad", "✖ Ojo: no se puede calcular el promedio de una categoría ni correlacionar directamente una variable cuantitativa con "
                         "una categoría (por ejemplo peso con tipo de material): son datos de distinta naturaleza. Lo que sí se hace es "
                         "comparar la variable cuantitativa ENTRE las categorías. Eso lo resuelve la pestaña 2."))
    if len(cuant) >= 2 and cual:
        G.append(("info", "Qué podés hacer: (1) ver si las variables cuantitativas se relacionan entre sí; (2) comparar las variables cuantitativas entre las "
                          "categorías; (3) resumir las variables cuantitativas con un PCA"
                          + ("; (4) ver si las categorías se asocian entre sí y resumirlas con un MCA." if len(cual) >= 2 else ".")))
    elif len(cuant) >= 2:
        G.append(("info", "Solo tenés variables cuantitativas: podés ver cómo se relacionan y resumirlas con un PCA. Agregá una categoría "
                          "(por ejemplo tipo de material, sitio) para comparar grupos."))
    elif len(cual) >= 2 and not cuant:
        G.append(("info", "Solo tenés categorías: podés ver si se asocian entre sí (chi-cuadrado) y resumirlas con un MCA."))
    else:
        G.append(("warn", "⚠ Con esta selección hay muy pocas variables para relacionar. Marcá más columnas (idealmente 2 o más variables cuantitativas y 1 o 2 categorías)."))
    G.append(("paso", "Siguiente paso: pasá a la pestaña 2 para ver si las variables se relacionan."))
    return G


# ---------------------------------------------------------------- PESTAÑA 2
def frase_rho(a, b, r, p):
    if not np.isfinite(r):
        return ("info", f"● {a} y {b}: no se pudo calcular (faltan datos o una de las dos no varía).")
    f = pal_fuerza_rho(r)
    sentido = "directa" if r > 0 else "inversa"
    efecto = f"cuando {a} aumenta, {b} tiende a {'aumentar' if r > 0 else 'disminuir'}"
    if p <= ALFA:
        if abs(r) >= 0.9:
            extra = " Miden casi lo mismo (son redundantes entre sí)."
        elif abs(r) < 0.3:
            extra = " Es detectable pero muy débil: explica muy poco."
        else:
            extra = ""
        return ("sig", f"✔ {a} y {b} SÍ se relacionan: relación {f} y {sentido} (ρ = {r:+.2f}); {efecto}.{extra} "
                       f"Es significativa (p{fmt_p(p)}).")
    return ("nosig", f"● {a} y {b}: NO se detecta relación (ρ = {r:+.2f}, p{fmt_p(p)}). Son independientes con estos datos.")


def frase_chi(res):
    na, nb = res["na"], res["nb"]
    if not res["ok"]:
        return [("warn", f"⚠ {na} × {nb}: no se pudo evaluar porque {res['motivo']}.")]
    out = []
    if res["p"] <= ALFA:
        out.append(("sig", f"✔ {na} y {nb} NO son independientes: están asociadas (asociación {res['fuerza']}, V de Cramér = "
                           f"{res['V']:.2f}; p{fmt_p(res['p'])}). Es decir, no se reparten al azar una respecto de la otra: "
                           f"cada {na} tiende a ir con ciertas {nb}."))
        if res["celdas"]:
            frs = []
            for z, ia, jb, o, e in res["celdas"]:
                frs.append(f"{ia} + {jb}: {o} muestras cuando por azar se esperaban {e:.1f} "
                           f"({'aparece MÁS de lo normal' if z > 0 else 'aparece MENOS de lo normal'})")
            out.append(("p", "Combinaciones más marcadas: " + "; ".join(frs) + "."))
    else:
        out.append(("nosig", f"● {na} y {nb} son independientes: no se detecta asociación (p{fmt_p(res['p'])}). "
                             f"Cualquier {na} aparece con cualquier {nb} sin un patrón claro."))
    if res.get("pct_bajo", 0) > 20:
        out.append(("warn", "⚠ Hay muchas combinaciones con pocas muestras; se usó un método de permutación para que el resultado sea fiable."))
    return out


def sep_pal(eps):
    return "mínima" if eps < 0.01 else "pequeña" if eps < 0.08 else "moderada" if eps < 0.26 else "grande"


def sep_pal_res(res):
    return {"despreciable": "mínima", "pequeño": "pequeña", "moderado": "moderada", "grande": "grande"}[res["efecto"]]


def frase_grupos(res):
    ny, ng = res["ny"], res["ng"]
    if not res["ok"]:
        return [("warn", f"⚠ {ny} según {ng}: no se pudo evaluar porque {res['motivo']}.")]
    cen, cn = res["centros"], res["centro_nom"]
    alto = max(cen, key=lambda k: cen[k][0])
    bajo = min(cen, key=lambda k: cen[k][0])
    out = []
    if res["p"] <= ALFA:
        t = (f"✔ {ny} SÍ cambia según {ng} ({res['prueba']}, p{fmt_p(res['p'])}): «{alto}» tiene los valores más altos ({cn} "
             f"{f_num(cen[alto][0])}) y «{bajo}» los más bajos ({cn} {f_num(cen[bajo][0])}). "
             f"La magnitud de la diferencia es {sep_pal_res(res)}")
        t += (" (los grupos se superponen bastante)." if res["efecto"] in ("despreciable", "pequeño") else ".")
        out.append(("sig", t))
        if res["ngr"] > 2:
            if res["pares"]:
                out.append(("p", "Los pares de grupos que se distinguen entre sí son: " +
                            lista_y([f"{a} vs {b}" for a, b, _ in res["pares"]]) + "."))
            else:
                out.append(("p", "Aunque en conjunto hay diferencias, ningún par de grupos por separado alcanza significación tras la corrección."))
    else:
        parec = "las medianas son parecidas" if cn == "mediana" else "los promedios son parecidos"
        out.append(("nosig", f"● {ny} NO cambia de forma detectable según {ng} ({res['prueba']}, p{fmt_p(res['p'])}): {parec} "
                             f"({', '.join(f'{k}: {f_num(v[0])}' for k, v in cen.items())}). Son independientes con estos datos."))
    if res["clave"] == "kw" and res["recom"]:
        extra = "" if res["sup"]["homogeneas"] else " (como las varianzas son desiguales, correspondería ANOVA de Welch)"
        out.append(("info", f"ℹ Los datos de {ny} son normales en todos los grupos: ANOVA es una opción recomendada{extra}. "
                            "Podés elegirla arriba, en «Comparación entre grupos»."))
    if res["clave"] == "anova" and res["adv"]:
        out.append(("warn", "⚠ Se aplicó ANOVA, pero no se cumplen sus supuestos (" + "; ".join(res["adv"]) +
                            "): interpretá con cautela; Kruskal-Wallis sería más apropiado."))
    if res["clave"] == "anova" and res["sup"]["levene_p"] is not None and not res["sup"]["homogeneas"]:
        out.append(("info", f"ℹ Las varianzas entre grupos son desiguales (Brown-Forsythe p{fmt_p(res['sup']['levene_p'])}): se usó ANOVA de Welch."))
    if res["excl"]:
        out.append(("info", f"Se dejaron fuera por tener muy pocas muestras: {', '.join(res['excl'])}."))
    return out


# ---------------------------------------------------------------- PESTAÑA 3
def frase_var(nm, alto):
    if nm.startswith("Elongación"):
        return "poco alargadas (más equidimensionales)" if alto else "más alargadas"
    if nm.startswith("Aplanamiento"):
        return "más gruesas" if alto else "más planas"
    base = nm[4:] if nm.startswith("log ") else nm
    return f"con {base} {'alto' if alto else 'bajo'}"


ETIQ_TIPO = {"tamano": "tamaño", "contraste": "forma / proporciones", "dominado": "una variable dominante",
             "difuso": "sin lectura clara"}


def explica_eje(j, nombres, L_, tipo):
    mas, menos = (("derecha", "izquierda"), ("arriba", "abajo"))[j]
    fuertes = [(nm, v) for nm, v in zip(nombres, L_) if abs(v) >= 0.4]
    if tipo == "tamano":
        return (f"Eje {j + 1} = TAMAÑO. Todas las variables cuantitativas de tamaño crecen juntas hacia la {mas}: una muestra ubicada a la {mas} "
                f"es más grande y pesada; hacia la {menos}, más chica y liviana.")
    if tipo == "contraste":
        pos = [frase_var(nm, True) for nm, v in fuertes if v > 0] + [frase_var(nm, False) for nm, v in fuertes if v < 0]
        neg = [frase_var(nm, False) for nm, v in fuertes if v > 0] + [frase_var(nm, True) for nm, v in fuertes if v < 0]
        return (f"Eje {j + 1} = FORMA / PROPORCIONES (no mide tamaño, porque algunas variables suben y otras bajan). "
                f"Hacia {mas} se ubican muestras {lista_y(pos)}; hacia {menos}, muestras {lista_y(neg)}.")
    if tipo == "dominado":
        return f"Eje {j + 1} está definido sobre todo por {lista_y([nm for nm, _ in fuertes])}; no es un eje de tamaño completo ni de forma clara."
    return f"Eje {j + 1} no tiene una lectura clara (ninguna variable pesa mucho): aporta poco y conviene no interpretarlo."


def guia_pca(X, res, notas, modo, usar_log, grp_res, nombre_grupo, tipos_pc, n_cual_sel):
    eig, ratio, load, scores, bs = res
    n, p = X.shape
    nombres = list(X.columns)
    k = len(eig)
    G = [("paso", "PASO 3 — Resumen de tus variables cuantitativas con PCA"),
         ("info", "Qué es el PCA: toma varias variables cuantitativas y las resume en unos pocos «ejes» nuevos, perdiendo la menor información posible. "
                  "Sirve para ver, en un solo gráfico, cómo se parecen y se diferencian tus muestras.")]
    G.append(("h", "¿Qué se analizó?"))
    t = f"Se usaron {n} muestras y {p} variables: {lista_y(nombres)}."
    if usar_log and modo != "indices":
        t += " Se aplicó logaritmo para que unas pocas muestras enormes no dominen el resultado."
    t += " Además, todas las variables se pusieron en la misma escala: ninguna pesa más por tener números más grandes (por ejemplo, el peso en gramos no opaca a las dimensiones en mm)."
    G.append(("p", t))
    for nt in notas:
        G.append(("warn", "⚠ " + nt))
    if n < 30:
        G.append(("warn", f"⚠ Tenés pocas muestras (n={n}). Con menos de 30 el PCA es inestable: tomalo como una exploración, no como una conclusión."))
    elif n < 5 * p:
        G.append(("warn", f"⚠ Tenés {n} muestras para {p} variables: lo recomendable son al menos {5 * p}. Los resultados pueden variar mucho con pocas muestras más."))
    G.append(("h", "¿Cuánta información se conserva y cuántos ejes hacen falta?"))
    a2 = ratio[:2].sum() * 100
    cal = "muy buena" if a2 >= 75 else "aceptable" if a2 >= 50 else "limitada (el gráfico simplifica demasiado)"
    G.append(("p", f"Los dos primeros ejes conservan el {a2:.0f} % de la variación total: es una conservación {cal}."))
    n_bs = int(sum(1 for j in range(k) if ratio[j] > bs[j]))
    n_ka = int((eig > 1).sum())
    G.append(("p", f"Los criterios estadísticos sugieren quedarse con {max(n_bs, 1)} eje(s) (palo roto) o {max(n_ka, 1)} (Kaiser)."))
    G.append(("h", "¿Dónde está la mayor variación?"))
    G.append(("p", f"El eje 1 concentra el {ratio[0] * 100:.0f} % de la variación: es la dirección en la que más se diferencian tus muestras."
                   + (f" El eje 2 agrega un {ratio[1] * 100:.0f} %." if k > 1 else "")))
    for j in range(min(2, k)):
        ctr = load[:, j] ** 2 / eig[j] * 100
        orden = np.argsort(-ctr)[:3]
        G.append(("p", f"Las variables que más definen el eje {j + 1} son: " +
                       lista_y([f"{nombres[i]} ({ctr[i]:.0f} %)" for i in orden]) + "."))
    if ratio[0] > 0.8:
        G.append(("warn", f"⚠ El eje 1 se lleva casi todo ({ratio[0] * 100:.0f} %): las variables son muy parecidas entre sí (miden casi lo mismo, el tamaño). "
                          "El eje 2 aporta poco y es frágil. Para estudiar la FORMA usá la opción «Variables + índices de forma» en la pestaña 2."))
    G.append(("h", "¿Qué significa cada eje?"))
    for j in range(min(2, k)):
        tipo = tipos_pc[j]
        tag = "sig" if tipo in ("tamano", "contraste") else "warn"
        G.append((tag, explica_eje(j, nombres, load[:, j], tipo)))
    G.append(("h", "¿Se separan los grupos? ¿Son independientes?"))
    if not grp_res:
        G.append(("info", "No coloreaste los puntos por ninguna categoría. Elegí una en «Colorear puntos por» (por ejemplo el tipo de material) y "
                          "ejecutá de nuevo para ver si los grupos se separan."))
        if n_cual_sel:
            G.append(("info", "Las categorías no entran en el PCA (no se pueden promediar): solo se usan para colorear los puntos."))
    else:
        algun, efs, ejes_sig = False, [], []
        for e in grp_res:
            j = e["pc"]
            et = ETIQ_TIPO[tipos_pc[j]] if j < len(tipos_pc) else ""
            if not e["ok"]:
                G.append(("warn", f"⚠ Eje {j + 1}: no se pudo comparar los grupos porque {e['motivo']}."))
                continue
            medias = {c: v[0] for c, v in e["medias"].items() if c in e["tested"]}
            alto, bajo = max(medias, key=medias.get), min(medias, key=medias.get)
            if e["p"] <= ALFA:
                algun = True
                ejes_sig.append(et)
                efs.append(e["eps"])
                t = (f"✔ En el eje {j + 1} ({et}) los grupos de «{nombre_grupo}» SÍ se separan (p{fmt_p(e['p'])}): "
                     f"«{alto}» tiende a valores altos y «{bajo}» a valores bajos. La magnitud de la separación es {sep_pal(e['eps'])}.")
                if e["pares"] and len(e["tested"]) > 2:
                    t += " Se distinguen entre sí: " + lista_y([f"{a} vs {b}" for a, b, _ in e["pares"]]) + "."
                G.append(("sig", t))
            else:
                G.append(("nosig", f"● En el eje {j + 1} ({et}) los grupos de «{nombre_grupo}» NO se distinguen (p{fmt_p(e['p'])}): "
                                   "las nubes de puntos se superponen."))
        if algun:
            G.append(("sig", f"Conclusión: «{nombre_grupo}» y las variables cuantitativas NO son independientes: el tipo de {nombre_grupo} se asocia con "
                             f"diferencias de {lista_y(list(dict.fromkeys(ejes_sig)))}."))
            if max(efs) < 0.08:
                G.append(("warn", "⚠ Pero la separación es leve: las nubes se superponen mucho y no hay poblaciones claramente distintas."))
            elif min(efs) >= 0.26:
                G.append(("p", "La separación es clara: los grupos forman poblaciones bastante diferenciadas."))
        elif any(e["ok"] for e in grp_res):
            G.append(("nosig", f"Conclusión: no se detectan poblaciones distintas según «{nombre_grupo}»: las variables cuantitativas son independientes de esa categoría."))
    G.append(("h", "Cómo leer el gráfico"))
    G.append(("info", "Cada punto es una muestra; muestras cercanas son parecidas. Las flechas rojas muestran hacia dónde crece cada variable: "
                      "flechas que apuntan al mismo lado están relacionadas. Las elipses encierran el 95 % de cada grupo (con 5 muestras o más): "
                      "si se superponen mucho, los grupos se parecen. Abajo, el gráfico de barras muestra cuánta variación aporta cada eje."))
    G.append(("paso", "Para probar otra versión, cambiá los ajustes en la pestaña 2 (log, índices de forma) y volvé a ejecutar."))
    return G


def guia_mca(m, notas, nombres_vars):
    n, J, Q, nd = m["n"], m["J"], m["Q"], m["nd"]
    G = [("paso", "PASO 3 — Resumen de tus categorías con MCA"),
         ("info", "Qué es el MCA: es el equivalente del PCA para categorías. Ubica en un mapa las categorías (por ejemplo granito, placa) "
                  "de modo que las que suelen aparecer juntas en las mismas muestras queden cerca.")]
    G.append(("h", "¿Qué se analizó?"))
    G.append(("p", f"{n} muestras y {Q} variables: {lista_y(nombres_vars)} ({J} categorías en total)."))
    for nt in notas:
        G.append(("warn", "⚠ " + nt))
    if n < 30:
        G.append(("warn", f"⚠ Tenés pocas muestras (n={n}): el MCA es inestable; usalo como exploración."))
    raras = [(e, f) for e, f in zip(m["etiquetas"], m["frec"]) if f < 5 or f / n < 0.05]
    if raras:
        G.append(("warn", "⚠ Categorías muy poco frecuentes (menos de 5 muestras o 5 %): " + lista_y([f"{e} (n={f})" for e, f in raras]) +
                          ". Suelen ubicarse lejos y condicionar los ejes; no saques conclusiones de ellas."))
    G.append(("h", "¿Cuánta información explican los ejes?"))
    a2 = float(m["pct_adj"][:2].sum())
    cal = "buena" if a2 >= 70 else "aceptable" if a2 >= 50 else "baja: hay estructura en otros ejes que este mapa no muestra"
    G.append(("p", f"La dimensión 1 explica el {m['pct_adj'][0]:.0f} % y la 2 el {m['pct_adj'][1] if nd > 1 else 0:.0f} % (porcentajes corregidos, "
                   f"que son los realistas en MCA): en total {a2:.0f} %, una explicación {cal}."))
    if Q == 2:
        G.append(("warn", "⚠ Con solo 2 variables, el MCA equivale a un análisis de correspondencias simple y los porcentajes corregidos suelen "
                          "sumar casi 100 %: no es una prueba de un ajuste perfecto. Para ver más estructura, sumá otra categoría (ej.: sitio, período)."))
    G.append(("h", "¿Qué categorías van juntas?"))
    for k in range(min(2, nd)):
        c = m["ctr"][:, k]
        orden = [i for i in np.argsort(-c) if c[i] > 1.0 / J][:8]
        pos = [m["etiquetas"][i] for i in orden if m["G"][i, k] > 0]
        neg = [m["etiquetas"][i] for i in orden if m["G"][i, k] < 0]
        if pos and neg:
            G.append(("sig", f"✔ Dimensión {k + 1}: de un lado se agrupan {lista_y(pos)}; del lado opuesto, {lista_y(neg)}. "
                             "Las categorías de un mismo lado tienden a darse en las mismas muestras; las de lados opuestos, a excluirse."))
        elif pos or neg:
            G.append(("p", f"Dimensión {k + 1}: la definen sobre todo {lista_y(pos or neg)}."))
    G.append(("h", "Cómo leer el gráfico"))
    G.append(("info", "Los puntos grises son las muestras y los puntos de color son las categorías. Dos categorías cercanas suelen aparecer juntas; "
                      "alejadas, no. La cercanía es una tendencia: confirmala con el chi-cuadrado de la pestaña 2 (que dice si la asociación es significativa)."))
    return G


# =====================================================================
#  GLOSARIO, OPCIONES DEL PCA Y «RESUMEN PARA INFORME»
# =====================================================================
GLOSARIO = [
    ("info", "Cómo leer los resultados (glosario rápido):"),
    ("info", "• p (valor p) es una PROBABILIDAD: la probabilidad de encontrar una diferencia o relación tan grande como la observada "
             "si en realidad NO existiera nada y solo actuara el azar. Va de 0 a 1. Si p es menor a 0.05 (menos de 5 %), se considera que "
             "el resultado es «significativo»: es poco probable que sea casualidad. «No significativo» no prueba que no haya diferencia: "
             "solo que con estos datos no se puede afirmar."),
    ("info", "• ρ (rho de Spearman) mide cuánto se relacionan dos variables cuantitativas: va de −1 a +1. Cerca de +1, cuando una sube la otra también; "
             "cerca de −1, cuando una sube la otra baja; cerca de 0, no hay relación."),
    ("info", "• V de Cramér mide la FUERZA de la asociación entre dos categorías (lleva el nombre del estadístico sueco Harald Cramér). "
             "Va de 0 (independientes, no se asocian) a 1 (asociación perfecta). Se interpreta así: menos de 0.1 muy débil, hasta 0.3 débil, "
             "hasta 0.5 moderada, más de 0.5 fuerte. A diferencia de p, no depende tanto de la cantidad de muestras."),
    ("info", "• ε² (épsilon cuadrado, para Kruskal-Wallis) y η² (eta cuadrado, para ANOVA) miden la magnitud de una diferencia entre grupos: cerca de 0, casi no hay "
             "diferencia; cerca de 1, los grupos son muy distintos. Un p chico con un valor chico significa «la diferencia existe pero es pequeña»."),
]

DESC_MODOS = {
    "vars": ("Variables seleccionadas",
             "Usa solo las variables cuantitativas que seleccionaste (ej. peso, dimensiones), con log10 si está activado.",
             "Es la opción base para explorar cómo se ordenan las muestras en general. Si las variables están muy correlacionadas entre sí "
             "(por ejemplo peso y dimensiones), el eje 1 casi siempre será «tamaño» y concentrará la mayor parte de la variación; el eje 2 suele ser débil."),
    "vars+indices": ("Variables + índices de forma",
                     "Suma a las variables cuantitativas dos índices que NO dependen del tamaño: elongación (media/mayor: cerca de 1 = forma equidimensional, "
                     "cerca de 0 = alargada) y aplanamiento (menor/media: cerca de 1 = gruesa, cerca de 0 = plana).",
                     "Elegila cuando querás estudiar tamaño y forma a la vez (suele ser la más completa): el eje 1 capta el tamaño y el eje 2 la forma. "
                     "Requiere indicar abajo qué columna es la dimensión mayor, media y menor."),
    "indices": ("Solo índices de forma",
                "El PCA usa únicamente la elongación y el aplanamiento: ignora el tamaño.",
                "Elegila cuando la pregunta sea si las muestras difieren en su FORMA independientemente de lo grandes que sean (por ejemplo, "
                "si un grupo es más plano que otro). Con solo 2 índices hay 2 ejes: sirve sobre todo para ver cómo se agrupan "
                "las muestras por forma y si los grupos se separan. Requiere indicar las tres dimensiones."),
}

DESC_LOG = ("Transformar a log10: variables como el peso y las dimensiones suelen tener muchas muestras pequeñas y pocas enormes. El logaritmo comprime "
            "esa asimetría para que unas pocas muestras grandes no dominen el resultado. Se recomienda dejarlo activado.")


def dec(x, n=2):
    if x is None or not np.isfinite(x):
        return "n/d"
    return f"{x:.{n}f}".replace(".", ",").replace("-", "−")


def dm(x):
    return dec(x, 0 if abs(x) >= 100 else 1)


def pes(p):
    if p is None or not np.isfinite(p):
        return "p = n/d"
    return "p < 0,001" if p < 0.001 else f"p = {dec(p, 3)}"


def guia_recomendacion(est, n_cuant, n_cual, nombres_cat, modo="vars"):
    G = [("h", "E. ¿Qué análisis resumen conviene: PCA o MCA?"),
         ("info", "PCA resume VARIABLES CUANTITATIVAS (ej.: peso, dimensiones) en pocos ejes. MCA resume CATEGORÍAS (ej.: material, sitio, forma). "
                  "Cada uno trabaja solo con su tipo de variable.")]
    pca, mca = est["pca"], est["mca"]
    if pca["nivel"] == "ok":
        G.append(("sig", "✔ PCA RECOMENDADO para tus variables cuantitativas: " + "; ".join(pca["buenas"]) +
                         ". Sirve para ver si las muestras se ordenan por tamaño o por forma."))
    elif pca["nivel"] == "res":
        G.append(("warn", "⚠ PCA POSIBLE, PERO CON RESERVAS: " + "; ".join(pca["razones"]) + ". Interpretalo con cautela."))
    else:
        G.append(("bad", "✖ PCA NO RECOMENDABLE: " + "; ".join(pca["razones"]) + "."))
    if pca["nivel"] != "no":
        tit, que, cuando = DESC_MODOS[modo]
        G.append(("info", f"Opción de variables elegida para el PCA: «{tit}». {que} {cuando}"))
    if mca["nivel"] == "ok":
        G.append(("sig", "✔ MCA RECOMENDADO para tus categorías: " + "; ".join(mca["buenas"]) +
                         ". Sirve para ver qué categorías suelen aparecer juntas."))
    elif mca["nivel"] == "res":
        G.append(("warn", "⚠ MCA POSIBLE, PERO CON RESERVAS: " + "; ".join(mca["razones"]) + "."))
    else:
        G.append(("bad", "✖ MCA NO es posible: " + "; ".join(mca["razones"]) + "."))
    if pca["nivel"] != "no" and mca["nivel"] != "no":
        G.append(("p", "Sugerencia: hacé primero el PCA con las variables cuantitativas y coloreá los puntos por " +
                       (f"«{nombres_cat[0]}»" if nombres_cat else "una categoría") +
                       " para ver si los grupos se separan; después hacé el MCA con las categorías para ver cuáles van juntas."))
    elif pca["nivel"] != "no":
        G.append(("p", "Sugerencia: hacé el PCA con tus variables cuantitativas" +
                       (f" y colorea los puntos por «{nombres_cat[0]}»." if nombres_cat else ".")))
    elif mca["nivel"] != "no":
        G.append(("p", "Sugerencia: hacé el MCA con tus categorías."))
    else:
        G.append(("bad", "✖ Con la selección actual no hay un análisis de resumen posible. Volvé a la pestaña 1 y marcá más columnas."))
    return G


def _fuerza_corr(r):
    a = abs(r)
    return "muy fuerte" if a >= 0.9 else "fuerte" if a >= 0.7 else "moderada" if a >= 0.4 else "débil"


# ---------------------------------------------------------------- RESUMEN PESTAÑA 2
def resumen_asociaciones(N, cuant, cual, norm, corr, chis, grps, ntests):
    P = []
    t = f"Se analizaron {N} muestras."
    if cuant:
        t += f" Las variables cuantitativas consideradas fueron {lista_y(cuant)}."
    if cual:
        t += f" Las variables categóricas fueron {lista_y(cual)}."
    if cuant:
        nn = [c for c, (sk, p_, n_) in norm.items() if n_ >= 8 and (abs(sk) >= 1 or (p_ is not None and p_ <= ALFA))]
        if nn:
            t += (f" La distribución de {lista_y(nn)} se apartó de la normalidad (prueba de Shapiro-Wilk, p < 0,05, y/o asimetría ≥ 1), "
                  "por lo que se priorizaron pruebas no paramétricas.")
        else:
            t += (" No se rechazó la normalidad de las variables cuantitativas; no obstante, se priorizaron pruebas no paramétricas "
                  "por su robustez frente a valores atípicos y muestras pequeñas.")
    usados = []
    if corr:
        usados.append("correlación de rangos de Spearman (ρ) entre las variables cuantitativas")
    if chis:
        usados.append("prueba de chi-cuadrado de independencia con V de Cramér corregida (Bergsma, 2013) entre variables categóricas "
                      "(con valor p por permutación cuando más del 20 % de las celdas tuvo frecuencias esperadas menores a 5)")
    claves = {r.get("clave") for r in grps if r.get("ok")}
    if "kw" in claves:
        usados.append("prueba de Kruskal-Wallis con comparaciones múltiples de Dunn (corrección de Bonferroni) y tamaño del efecto ε² "
                      "para comparar las variables cuantitativas entre categorías")
    if "anova" in claves:
        usados.append("ANOVA de un factor (ANOVA de Welch cuando las varianzas resultaron desiguales según la prueba de Brown-Forsythe), "
                      "con post-hoc de Tukey HSD o de Games-Howell y tamaño del efecto η², para comparar las variables cuantitativas entre "
                      "categorías en los casos con distribución normal en todos los grupos")
    if usados:
        t += " Se aplicaron: " + "; ".join(usados) + ". El nivel de significación adoptado fue α = 0,05."
    P.append(t)

    if corr:
        sig = sorted([c for c in corr if c[3] <= ALFA], key=lambda c: -abs(c[2]))
        nos = [c for c in corr if c[3] > ALFA]
        t = ""
        if sig:
            signos = {np.sign(c[2]) for c in sig}
            tipo = "positivas" if signos == {1.0} else "negativas" if signos == {-1.0} else "de signo mixto"
            t += (f"Entre las variables cuantitativas se detectaron {len(sig)} correlaciones significativas, {tipo}: " +
                  "; ".join(f"{a}–{b} (ρ = {dec(r)}; {pes(p_)}; n = {n_}; correlación {_fuerza_corr(r)})" for a, b, r, p_, n_ in sig) + ".")
            red = [f"{a}–{b}" for a, b, r, p_, n_ in sig if abs(r) >= 0.9]
            if red:
                t += (f" Los pares {lista_y(red)} resultaron prácticamente redundantes (|ρ| ≥ 0,90), es decir, aportan información casi idéntica.")
        if nos:
            t += (" " if t else "") + ("No se detectó correlación significativa entre " +
                                       "; ".join(f"{a}–{b} (ρ = {dec(r)}; {pes(p_)})" for a, b, r, p_, n_ in nos) + ", por lo que dichas variables son independientes entre sí.")
        P.append(t)

    if chis:
        partes = []
        for r in chis:
            na, nb = r["na"], r["nb"]
            if not r["ok"]:
                partes.append(f"No fue posible evaluar la asociación entre {na} y {nb} porque {r['motivo']}.")
                continue
            est = f"χ²({r['dof']}, N = {r['n']}) = {dec(r['chi2'])}; {pes(r['p'])}; V de Cramér = {dec(r['V'])}"
            perm = " (valor p por permutación)" if "permutación" in r["metodo"] else ""
            if r["p"] <= ALFA:
                s = (f"{na} y {nb} no resultaron independientes ({est}{perm}; asociación {r['fuerza']}). Es decir, {nb} depende de {na}: "
                     f"la frecuencia de cada categoría de {nb} varía según {na} (dependencia estadística, no necesariamente causal).")
                sob = [f"{ia} con {jb} (observado = {o}; esperado = {dec(e, 1)})" for z, ia, jb, o, e in r["celdas"] if z > 0]
                sub = [f"{ia} con {jb} (observado = {o}; esperado = {dec(e, 1)})" for z, ia, jb, o, e in r["celdas"] if z < 0]
                if sob:
                    s += " Se observó sobrerrepresentación de " + lista_y(sob) + "."
                if sub:
                    s += " Se observó subrepresentación de " + lista_y(sub) + "."
            else:
                s = (f"{na} y {nb} resultaron independientes ({est}{perm}): no se detectó asociación entre ambas variables, "
                     "es decir, la distribución de una no cambia de forma apreciable según la otra.")
            partes.append(s)
        P.append(" ".join(partes))

    if grps:
        partes = []
        for ng in dict.fromkeys(r["ng"] for r in grps):
            rs = [r for r in grps if r["ng"] == ng]
            ok = [r for r in rs if r["ok"]]
            for r in rs:
                if not r["ok"]:
                    partes.append(f"No fue posible comparar {r['ny']} según {ng} porque {r['motivo']}.")
            sig = [r for r in ok if r["p"] <= ALFA]
            nos = [r for r in ok if r["p"] > ALFA]
            if sig:
                frs = []
                for r in sig:
                    med = r["centros"]
                    alto, bajo = max(med, key=lambda k: med[k][0]), min(med, key=lambda k: med[k][0])
                    et, ab = ("medianas", "Md") if r["centro_nom"] == "mediana" else ("promedios", "M")
                    f = (f"{r['ny']} ({r['prueba']}: {r['estad_nom']}({r['gl']}) = {dec(r['estad'])}; {pes(r['p'])}; {r['efecto_nom']} = {dec(r['eps'])}, efecto {r['efecto']}): "
                         f"{et} mayores en {alto} ({ab} = {dm(med[alto][0])}) y menores en {bajo} ({ab} = {dm(med[bajo][0])})")
                    if r["pares"] and r["ngr"] > 2:
                        ph = "Dunn-Bonferroni" if r["clave"] == "kw" else ("Games-Howell" if r["prueba"] == "ANOVA de Welch" else "Tukey HSD")
                        f += "; difieren entre sí " + lista_y([f"{a} vs {b}" for a, b, _ in r["pares"]]) + f" ({ph})"
                    frs.append(f + ".")
                uno = len(sig) == 1
                partes.append((f"La variable cuantitativa no fue independiente de {ng}" if uno else f"Las variables cuantitativas no fueron independientes de {ng}") +
                              ": según sus categorías " + ("difirió" if uno else "difirieron") + " significativamente " +
                              " ".join(frs) + (f" Es decir, esta variable cuantitativa depende de {ng}." if uno else f" Es decir, estas variables cuantitativas dependen de {ng}."))
            if nos:
                uno = len(nos) == 1
                partes.append(("En cambio, " if sig else "") + f"{lista_y([r['ny'] for r in nos])} " + ("no difirió" if uno else "no difirieron") +
                              f" según {ng} (" + "; ".join(pes(r["p"]) for r in nos) + "), por lo que " +
                              ("resultó independiente" if uno else "resultaron independientes") + " de esa variable.")
        P.append(" ".join(partes))

    dep, ind = [], []
    for a, b, r, p_, n_ in corr:
        (dep if p_ <= ALFA else ind).append(f"{a} – {b}" + (f" (correlación {_fuerza_corr(r)}, ρ = {dec(r)})" if p_ <= ALFA else ""))
    for r in chis:
        if r["ok"]:
            (dep if r["p"] <= ALFA else ind).append(f"{r['na']} – {r['nb']}" + (f" (asociación {r['fuerza']}, V = {dec(r['V'])})" if r["p"] <= ALFA else ""))
    for r in grps:
        if r["ok"]:
            (dep if r["p"] <= ALFA else ind).append(f"{r['ny']} según {r['ng']}" + (f" (efecto {r['efecto']}, {r['efecto_nom']} = {dec(r['eps'])})" if r["p"] <= ALFA else ""))
    t = "Síntesis de la dependencia estadística. "
    t += ("Variables NO independientes (asociadas): " + "; ".join(dep) + ". ") if dep else "No se detectaron variables asociadas. "
    t += ("Variables independientes (sin asociación detectable): " + "; ".join(ind) + ". ") if ind else ""
    if ntests > 1:
        t += (f"Se realizaron {ntests} contrastes; con la corrección de Bonferroni el umbral de significación sería p < {dec(ALFA / ntests, 4)}, "
              "por lo que los valores cercanos a 0,05 deben interpretarse con cautela. ")
    t += "Las asociaciones descritas indican dependencia estadística y no implican, por sí solas, una relación causal."
    P.append(t)
    P += tablas_asociaciones(cuant, cual, corr, chis, grps)
    return P


# ---------------------------------------------------------------- RESUMEN PCA
def _frase_cargas(nombres, L_):
    fu = sorted([(nm, v) for nm, v in zip(nombres, L_) if abs(v) >= 0.4], key=lambda x: -abs(x[1]))
    return ([f"{nm} ({dec(v)})" for nm, v in fu if v > 0], [f"{nm} ({dec(v)})" for nm, v in fu if v < 0])


def resumen_pca(X, res, modo, usar_log, grp_res, nombre_grupo, tipos_pc, kmo):
    eig, ratio, load, scores, bs = res
    n, p = X.shape
    k = len(eig)
    nombres = list(X.columns)
    P = []
    esc = ("transformadas con logaritmo decimal (log10) y estandarizadas" if usar_log and modo != "indices" else "estandarizadas")
    desc = {"vars": "las variables cuantitativas seleccionadas",
            "vars+indices": "las variables cuantitativas seleccionadas y dos índices de forma (elongación = dimensión media/mayor; aplanamiento = dimensión menor/media)",
            "indices": "dos índices de forma (elongación = dimensión media/mayor; aplanamiento = dimensión menor/media)"}[modo]
    t = (f"Se aplicó un análisis de componentes principales (PCA) sobre la matriz de correlaciones de {n} muestras, utilizando {desc}. "
         f"Las variables incluidas fueron {lista_y(nombres)}, {esc} (media 0; desviación estándar 1).")
    if kmo:
        bart = (f"la prueba de esfericidad de Bartlett fue {'significativa' if kmo[2] <= ALFA else 'no significativa'} "
                f"(χ² = {dec(kmo[1], 1)}; gl = {p * (p - 1) // 2}; {pes(kmo[2])})") if np.isfinite(kmo[1]) else "la prueba de esfericidad de Bartlett fue significativa (p < 0,001)"
        t += f" La adecuación muestral fue {kmo_pal(kmo[0])} (KMO = {dec(kmo[0])}) y {bart}."
    P.append(t)
    n_bs = int(sum(1 for j in range(k) if ratio[j] > bs[j]))
    n_ka = int((eig > 1).sum())
    P.append(f"Los dos primeros componentes explicaron el {dec(ratio[0] * 100, 1)} % y el {dec(ratio[1] * 100, 1) if k > 1 else '0,0'} % de la varianza total, "
             f"respectivamente (acumulado: {dec(ratio[:2].sum() * 100, 1)} %). Según el criterio de Kaiser (autovalor > 1) corresponde retener {max(n_ka, 1)} componente(s) "
             f"y según el modelo del palo roto, {max(n_bs, 1)}.")
    frs = []
    for j in range(min(2, k)):
        pos, neg = _frase_cargas(nombres, load[:, j])
        tipo = tipos_pc[j]
        if tipo == "tamano":
            es_i = lambda x: x.startswith(("Elongación", "Aplanamiento"))
            tam_, ind_ = [x for x in pos if not es_i(x)], [x for x in pos + neg if es_i(x)]
            f = (f"El componente {j + 1} presentó cargas positivas elevadas en todas las variables de tamaño ({lista_y(tam_)}), "
                 "por lo que se interpreta como un eje de tamaño general de las muestras")
            f += (f"; los índices de forma cargaron de manera más débil ({lista_y(ind_)})." if ind_ else ".")
            frs.append(f)
        elif tipo == "contraste":
            frs.append(f"El componente {j + 1} contrapuso {lista_y(pos) or 'ninguna variable'} frente a {lista_y(neg) or 'ninguna variable'}, "
                       "lo que se interpreta como variación de forma o proporciones, independiente del tamaño.")
        elif tipo == "dominado":
            frs.append(f"El componente {j + 1} quedó definido principalmente por {lista_y(pos + neg)}, sin una estructura clara de tamaño o de forma.")
        else:
            frs.append(f"El componente {j + 1} no presentó cargas relevantes (|carga| < 0,40) y no admite una interpretación clara.")
    P.append(" ".join(frs))
    if grp_res:
        partes, algun, efs = [], False, []
        for e in grp_res:
            j = e["pc"]
            if not e["ok"]:
                partes.append(f"No fue posible comparar los grupos de {nombre_grupo} en el componente {j + 1} porque {e['motivo']}.")
                continue
            med = {c: v[0] for c, v in e["medias"].items() if c in e["tested"]}
            alto, bajo = max(med, key=med.get), min(med, key=med.get)
            est = f"Kruskal-Wallis: H({e['k'] - 1}) = {dec(e['H'])}; {pes(e['p'])}; ε² = {dec(e['eps'])}"
            if e["p"] <= ALFA:
                algun = True
                efs.append(e["eps"])
                s = (f"Los puntajes del componente {j + 1} difirieron significativamente entre los grupos de {nombre_grupo} ({est}), con valores más altos en "
                     f"{alto} (media = {dec(med[alto])}) y más bajos en {bajo} (media = {dec(med[bajo])})")
                if e["pares"] and e["k"] > 2:
                    s += "; difirieron entre sí " + lista_y([f"{a} vs {b}" for a, b, _ in e["pares"]]) + " (Dunn-Bonferroni)"
                partes.append(s + ".")
            else:
                partes.append(f"Los puntajes del componente {j + 1} no difirieron significativamente entre los grupos de {nombre_grupo} ({est}).")
        t = " ".join(partes)
        if algun:
            t += (f" En consecuencia, {nombre_grupo} y las variables morfométricas analizadas no son independientes: el tipo de {nombre_grupo} se asocia con diferencias en el espacio multivariado.")
            if max(efs) < 0.08:
                t += " Sin embargo, los efectos son pequeños y existe un solapamiento considerable entre grupos, por lo que no se configuran poblaciones claramente diferenciadas."
        elif any(e["ok"] for e in grp_res):
            t += f" No se detectaron poblaciones distintas según {nombre_grupo}: las variables morfométricas resultaron independientes de esta categoría."
        P.append(t)
    t = "Estos resultados describen la estructura de variación de la muestra y no prueban por sí solos la existencia de categorías tecnológicas distintas."
    if n < 30:
        t = f"Dado el tamaño muestral reducido (n = {n}), los resultados deben considerarse exploratorios. " + t
    P.append(t)
    P += simple_pca(X, res, grp_res, nombre_grupo, tipos_pc)
    return P


# ---------------------------------------------------------------- RESUMEN MCA
def resumen_mca(m, notas, nombres_vars, pares):
    n, J, Q, nd = m["n"], m["J"], m["Q"], m["nd"]
    P = []
    a1 = m["pct_adj"][0]
    a2 = m["pct_adj"][1] if nd > 1 else 0.0
    P.append(f"Se aplicó un análisis de correspondencias múltiples (MCA) sobre {n} muestras y {Q} variables categóricas ({lista_y(nombres_vars)}), "
             f"que suman {J} modalidades. La inercia total fue {dec(J / Q - 1)} y, con la inercia ajustada según Greenacre (2007), la dimensión 1 explicó el {dec(a1, 1)} % "
             f"y la dimensión 2 el {dec(a2, 1)} % (acumulado: {dec(a1 + a2, 1)} %).")
    frs = []
    for k in range(min(2, nd)):
        c = m["ctr"][:, k]
        orden = [i for i in np.argsort(-c) if c[i] > 1.0 / J][:8]
        pos = [m["etiquetas"][i] for i in orden if m["G"][i, k] > 0]
        neg = [m["etiquetas"][i] for i in orden if m["G"][i, k] < 0]
        if pos and neg:
            frs.append(f"La dimensión {k + 1} contrapuso {lista_y(pos)} frente a {lista_y(neg)}.")
        elif pos or neg:
            frs.append(f"La dimensión {k + 1} quedó definida principalmente por {lista_y(pos or neg)}.")
    if frs:
        P.append(" ".join(frs) + " Las modalidades situadas del mismo lado de un eje tienden a presentarse en las mismas muestras.")
    partes = []
    for r in pares:
        if not r["ok"]:
            partes.append(f"No fue posible evaluar la asociación entre {r['na']} y {r['nb']} porque {r['motivo']}.")
            continue
        est = f"χ²({r['dof']}, N = {r['n']}) = {dec(r['chi2'])}; {pes(r['p'])}; V de Cramér = {dec(r['V'])}"
        if r["p"] <= ALFA:
            s = f"La asociación entre {r['na']} y {r['nb']} fue {r['fuerza']} y significativa ({est}), por lo que no son independientes."
            sob = [f"{ia} con {jb} (observado = {o}; esperado = {dec(e, 1)})" for z, ia, jb, o, e in r["celdas"] if z > 0]
            if sob:
                s += " Las combinaciones más sobrerrepresentadas fueron " + lista_y(sob) + "."
        else:
            s = f"No se detectó asociación significativa entre {r['na']} y {r['nb']} ({est}); son independientes."
        partes.append(s)
    if partes:
        P.append(" ".join(partes))
    cand = []
    G2 = m["G"][:, :2]
    for i in range(J):
        for j in range(i + 1, J):
            if m["var_de"][i] != m["var_de"][j]:
                cand.append((float(np.linalg.norm(G2[i] - G2[j])), m["etiquetas"][i], m["etiquetas"][j]))
    cand.sort()
    if cand:
        P.append("En el plano factorial, las modalidades de variables distintas más próximas entre sí fueron " +
                 lista_y([f"{a} y {b} (distancia = {dec(d)})" for d, a, b in cand[:3]]) +
                 ", lo que indica que tienden a coincidir en las mismas muestras; la cercanía debe contrastarse con las pruebas de asociación.")
    t = ""
    raras = [(e, f) for e, f in zip(m["etiquetas"], m["frec"]) if f < 5]
    if raras:
        t += "Las modalidades con menos de 5 muestras (" + lista_y([f"{e}, n = {f}" for e, f in raras]) + ") tienden a ubicarse en posiciones extremas y deben interpretarse con cautela. "
    if Q == 2:
        t += "Con solo dos variables, el MCA equivale a un análisis de correspondencias simple, por lo que los porcentajes corregidos suman casi 100 %. "
    if n < 30:
        t += f"Dado el tamaño muestral reducido (n = {n}), los resultados son exploratorios."
    if t:
        P.append(t.strip())
    P += simple_mca(m, pares)
    return P




# =====================================================================
#  TABLAS Y EXPLICACIONES «EN PALABRAS SIMPLES» PARA LOS RESÚMENES
# =====================================================================
def tabla_texto(cab, filas, anchos):
    """Devuelve (texto alineado para mostrar, texto separado por tabuladores para pegar en Excel/Word)."""
    sep = "  "
    lineas = []

    def fila_txt(fila):
        cs = [textwrap.wrap(str(c), w) or [""] for c, w in zip(fila, anchos)]
        h = max(len(c) for c in cs)
        for k in range(h):
            lineas.append(sep.join((c[k] if k < len(c) else "").ljust(w) for c, w in zip(cs, anchos)).rstrip())
        return h

    fila_txt(cab)
    lineas.append(sep.join("─" * w for w in anchos))
    for f in filas:
        if fila_txt(f) > 1:
            lineas.append("")
    tsv = "\n".join(["\t".join(cab)] + ["\t".join(str(c) for c in f) for f in filas])
    return "\n".join(lineas).rstrip(), tsv


def _ptxt(p):
    return "< 0,001" if p < 0.001 else dec(p, 3)


def tablas_asociaciones(cuant, cual, corr, chis, grps):
    filas = []
    for a, b, r, p_, n_ in corr:
        sig = p_ <= ALFA
        filas.append(dict(a=a, b=b, nom=f"{a} – {b}", prueba="Spearman", sig=sig, p=p_,
                          fz=_fuerza_corr(r) if sig else "",
                          fuerza=(f"{_fuerza_corr(r)} (ρ = {dec(r)})" if sig else f"sin relación detectable (ρ = {dec(r)})"),
                          cons=(("positiva: si una sube, la otra también" if r > 0 else "negativa: si una sube, la otra baja") if sig else "—")))
    for r in chis:
        if not r["ok"]:
            continue
        sig = r["p"] <= ALFA
        top = [f"{ia} + {jb}" for z, ia, jb, o, e in r["celdas"] if z > 0][:2]
        filas.append(dict(a=r["na"], b=r["nb"], nom=f"{r['na']} – {r['nb']}", prueba="Chi²", sig=sig, p=r["p"],
                          fz=r["fuerza"] if sig else "",
                          fuerza=(f"{r['fuerza']} (V = {dec(r['V'])})" if sig else f"sin asociación detectable (V = {dec(r['V'])})"),
                          cons=("suelen ir juntas: " + "; ".join(top) if (sig and top) else "—")))
    for r in grps:
        if not r["ok"]:
            continue
        sig = r["p"] <= ALFA
        med = r["centros"]
        alto, bajo = max(med, key=lambda k: med[k][0]), min(med, key=lambda k: med[k][0])
        filas.append(dict(a=r["ny"], b=r["ng"], nom=f"{r['ny']} según {r['ng']}", prueba=r["prueba_corta"], sig=sig, p=r["p"],
                          fz=f"efecto {r['efecto']}" if sig else "",
                          fuerza=(f"efecto {r['efecto']} ({r['efecto_nom']} = {dec(r['eps'])})" if sig else f"sin diferencia detectable ({r['efecto_nom']} = {dec(r['eps'])})"),
                          cons=(f"mayor en {alto}, menor en {bajo}" if sig else "—")))
    P = []
    if not filas:
        return P
    orden = sorted(filas, key=lambda f: (not f["sig"]))
    t1, c1 = tabla_texto(["Variables", "Prueba", "¿Indep.?", "Fuerza de la relación", "En qué consiste", "p"],
                         [[f["nom"], f["prueba"], "NO" if f["sig"] else "SÍ", f["fuerza"], f["cons"], _ptxt(f["p"])] for f in orden],
                         [24, 8, 8, 22, 30, 7])
    P.append(("resh", "TABLA 1. Síntesis de las relaciones entre variables (por pares)"))
    P.append(("tabla", t1, c1))
    dep = {v: [] for v in cuant + cual}
    ind = {v: [] for v in cuant + cual}
    for f in orden:
        for u, w in ((f["a"], f["b"]), (f["b"], f["a"])):
            if u in dep:
                (dep if f["sig"] else ind)[u].append(f"{w} ({f['fz']})" if f["sig"] else w)
    filas2 = []
    for v in cuant + cual:
        filas2.append([v, "Cuantitativa" if v in cuant else "Cualitativa", "; ".join(dep[v]) or "—", "; ".join(ind[v]) or "—"])
    t2, c2 = tabla_texto(["Variable", "Tipo", "NO es independiente de (se relaciona con)", "Es independiente de"], filas2, [18, 12, 44, 28])
    P.append(("resh", "TABLA 2. ¿Con qué se relaciona cada variable y de cuáles es independiente?"))
    P.append(("tabla", t2, c2))
    P.append(("nota", "Cómo leer las tablas: «NO» en ¿Indep.? significa que las variables dependen una de otra (relación significativa, p < 0,05); «SÍ» significa que son "
                      "independientes (no se detecta relación). La fuerza dice cuánto se relacionan: en las correlaciones (ρ) y asociaciones entre categorías (V de Cramér) "
                      "va de débil a muy fuerte; en las comparaciones entre grupos (ε²) de efecto pequeño a grande. Para pegar las tablas en Excel o Word usá «Copiar resumen» "
                      "(quedan separadas por tabuladores)."))
    return P


def _frase_fuerza_v(V):
    if V < 0.1:
        return "casi no se relacionan: conocer una no ayuda a anticipar la otra"
    if V < 0.3:
        return "se relacionan débilmente: conocer una ayuda poco a anticipar la otra"
    if V < 0.5:
        return "se relacionan de forma moderada: conocer una ayuda algo a anticipar la otra"
    return "se relacionan con fuerza: conocer una ayuda bastante a anticipar la otra"


CIERRE_SIMPLE = ("Importante: esto describe lo que pasa en las muestras analizadas; no explica POR QUÉ ocurre (puede deberse a decisiones de las "
                 "personas, a la disponibilidad de materiales, al uso, al sitio, al contexto, etc.). Con pocas muestras, las tendencias pueden cambiar si "
                 "se suman más.")


def simple_mca(m, pares):
    P = [("resh", "EN PALABRAS SIMPLES (para quien no sabe estadística)"),
         ("simple", "¿Qué hizo este análisis? Miró qué características aparecen juntas en las mismas muestras (por ejemplo, qué roca se usó con qué forma) "
                    "y las dibujó en un mapa: las que suelen ir juntas quedan cerca y las que casi nunca coinciden quedan lejos.")]
    hubo = False
    for r in pares:
        if not r.get("ok"):
            continue
        na, nb, tab = r["na"], r["nb"], r.get("tabla")
        if r["p"] <= ALFA and tab is not None:
            hubo = True
            P.append(("simple", f"Sobre «{na}» y «{nb}»:"))
            for z, ia, jb, o, e in [c for c in r["celdas"] if c[0] > 0][:4]:
                tot = float(tab.loc[ia].sum())
                P.append(("simple", f"  • Las muestras de «{ia}» ({na}) suelen ser «{jb}» ({nb}): {o} de las {int(tot)} muestras de «{ia}» ({o / tot * 100:.0f} %) son «{jb}»."))
            for z, ia, jb, o, e in [c for c in r["celdas"] if c[0] < 0][:2]:
                P.append(("simple", f"  • «{ia}» y «{jb}» casi no coinciden: solo {o} muestras (por azar se esperaban unas {e:.0f})."))
            P.append(("simple", f"  En conjunto, «{na}» y «{nb}» {_frase_fuerza_v(r['V'])}."))
        else:
            P.append(("simple", f"«{na}» y «{nb}» no parecen relacionarse: cualquier «{na}» aparece con cualquier «{nb}» sin un patrón claro."))
    if not pares:
        P.append(("simple", "Con estas variables no hay pares de categorías para comparar."))
    P.append(("simple", "Cómo mirar el mapa: dos categorías cercanas suelen darse juntas; si están lejos, casi nunca coinciden. Las categorías muy poco frecuentes "
                        "tienden a aparecer lejos del resto solo por ser raras."))
    P.append(("simple", CIERRE_SIMPLE))
    return P


def _lados(nombres, L_):
    fu = [(nm, v) for nm, v in zip(nombres, L_) if abs(v) >= 0.4]
    alto = [frase_var(nm, True) for nm, v in fu if v > 0] + [frase_var(nm, False) for nm, v in fu if v < 0]
    bajo = [frase_var(nm, False) for nm, v in fu if v > 0] + [frase_var(nm, True) for nm, v in fu if v < 0]
    return alto, bajo


def simple_pca(X, res, grp_res, nombre_grupo, tipos_pc):
    eig, ratio, load, scores, bs = res
    nombres = list(X.columns)
    n = len(X)
    P = [("resh", "EN PALABRAS SIMPLES (para quien no sabe estadística)"),
         ("simple", "¿Qué hizo este análisis? Tomó varias variables cuantitativas de cada muestra (por ejemplo peso, largo, ancho o la concentración de un compuesto) y las resumió en un gráfico donde cada "
                    "punto es una muestra. Las muestras parecidas quedan cerca y las muy distintas, lejos. El gráfico tiene dos «criterios» (ejes) que "
                    "ordenan las muestras:")]
    dirs = [("del lado izquierdo", "del lado derecho", "De izquierda a derecha"), ("en la parte de abajo", "en la parte de arriba", "De abajo hacia arriba")]
    for j in range(min(2, len(eig))):
        tipo = tipos_pc[j]
        bajo_d, alto_d, eje = dirs[j]
        pct = ratio[j] * 100
        alto, bajo = _lados(nombres, load[:, j])
        if tipo == "tamano":
            P.append(("simple", f"  • {eje} el gráfico ordena las muestras por TAMAÑO: {bajo_d} están las más chicas y livianas y {alto_d} "
                                f"las más grandes y pesadas. Este criterio explica el {pct:.0f} % de las diferencias entre tus muestras."))
        elif tipo == "contraste":
            P.append(("simple", f"  • {eje} el gráfico ordena las muestras por FORMA (no por tamaño): {alto_d} hay muestras {lista_y(alto)}; "
                                f"{bajo_d}, muestras {lista_y(bajo)}. Explica el {pct:.0f} % de las diferencias."))
        elif tipo == "dominado":
            vs = [nm for nm, v in zip(nombres, load[:, j]) if abs(v) >= 0.4]
            P.append(("simple", f"  • {eje} las muestras se ordenan sobre todo según {lista_y(vs)} (explica el {pct:.0f} % de las diferencias)."))
        else:
            P.append(("simple", f"  • El {'segundo' if j else 'primer'} criterio no muestra un orden claro: no conviene interpretarlo."))
    if grp_res:
        for e in grp_res:
            if not e.get("ok"):
                continue
            j = e["pc"]
            tipo = tipos_pc[j] if j < len(tipos_pc) else "difuso"
            med = {c: v[0] for c, v in e["medias"].items() if c in e["tested"]}
            orden = sorted(med, key=med.get, reverse=True)
            ag, bg = orden[0], orden[-1]
            alto, bajo = _lados(nombres, load[:, j])
            ng = nombre_grupo
            if e["p"] <= ALFA:
                if tipo == "tamano":
                    t = f"las muestras de «{ag}» tienden a ser las más grandes y pesadas, y las de «{bg}» las más chicas y livianas"
                elif tipo == "contraste":
                    t = f"las muestras de «{ag}» tienden a ser {lista_y(alto)}, y las de «{bg}», {lista_y(bajo)}"
                else:
                    t = f"las muestras de «{ag}» y de «{bg}» quedan en lados opuestos del criterio {j + 1}"
                if len(orden) > 2:
                    t += f" (las de {lista_y(['«' + o + '»' for o in orden[1:-1]])} quedan en el medio)"
                mag = ("Esta diferencia es clara: los grupos se distinguen bien." if e["eps"] >= 0.26 else
                       "La diferencia es moderada: los grupos se solapan en parte." if e["eps"] >= 0.08 else
                       "La diferencia es chica: es una tendencia, no una regla, y muchas muestras de un grupo se parecen a las del otro.")
                P.append(("simple", f"Según «{ng}»: {t}. {mag}"))
            else:
                que = "tamaño" if tipo == "tamano" else "forma" if tipo == "contraste" else f"el criterio {j + 1}"
                P.append(("simple", f"Según «{ng}»: en {que} no se ven diferencias claras entre los grupos; sus muestras son parecidas."))
    else:
        P.append(("simple", "Si elegís «Colorear puntos por» una categoría (por ejemplo el tipo de material), este resumen también dirá qué grupos tienden "
                            "a ser más grandes o de qué forma."))
    P.append(("simple", "Cómo mirar el gráfico: si los colores forman nubes separadas, los grupos son distintos; si se montan unas sobre otras, se parecen."))
    P.append(("simple", CIERRE_SIMPLE + (f" Aquí hay solo {n} muestras: tomá esto como una exploración." if n < 30 else "")))
    return P




# =====================================================================
#  TUTORIAL (pestaña 4)
#  Etiquetas: paso, h, p, li (viñeta), info, ok, warn, formula
# =====================================================================
TUTORIAL = [
("1. Qué es ArchaeoStat y para qué sirve", [
    ("p", "ArchaeoStat es un programa para el análisis estadístico de datos arqueológicos: por ejemplo conjuntos de artefactos líticos, de microrrestos vegetales "
          "(almidones, fitolitos), de perfiles de ácidos grasos u otros materiales. Funciona en tu propia computadora: los datos no se envían a ningún lado."),
    ("h", "Las tres preguntas que ayuda a responder"),
    ("li", "• ¿Cómo es cada variable? Valores típicos, cuánto varían, si hay muestras atípicas y cómo se reparten las categorías. Por ejemplo: la distribución del peso "
           "de los artefactos, del tamaño de los granos de almidón o de la proporción de un ácido graso."),
    ("li", "• ¿Se relacionan las variables entre sí o son independientes? Por ejemplo: ¿el tipo de material depende del sitio? ¿El tamaño de los almidones cambia según "
           "la especie vegetal? ¿La proporción de un ácido graso cambia según el tipo de recipiente?"),
    ("li", "• ¿Las muestras se agrupan según algún criterio (tamaño, forma, composición)? ¿Los grupos se separan o se superponen? Para esto se usan el PCA y el MCA."),
    ("h", "Cómo está organizado"),
    ("li", "• Pestaña 1 — Carga y análisis univariado: abrís el archivo, elegís las columnas y obtenés la descripción de cada variable."),
    ("li", "• Pestaña 2 — Asociaciones y viabilidad: correlaciones, pruebas de independencia, comparación de variables cuantitativas entre grupos (Kruskal-Wallis o ANOVA) "
           "y diagnóstico de si conviene PCA o MCA."),
    ("li", "• Pestaña 3 — PCA / MCA: el análisis de resumen, con gráficos e informe."),
    ("li", "• Pestaña 4 — Tutorial: esta guía."),
    ("h", "Los colores del informe"),
    ("ok", "Verde: hay una relación o diferencia significativa (o algo está bien)."),
    ("info", "Gris / azul: no se detecta diferencia (las variables son independientes) o es una explicación."),
    ("warn", "Naranja: precaución (pocas muestras, categorías raras, datos faltantes, etc.)."),
    ("bad", "Rojo: ese análisis no se puede hacer con lo que marcaste (y el motivo)."),
    ("warn", "Importante: es una herramienta exploratoria y descriptiva. Los resultados orientan, pero la interpretación arqueológica depende de tu conocimiento "
             "del contexto, del sitio y de la muestra."),
]),
("2. Preparar tu archivo de datos", [
    ("p", "El programa lee archivos CSV (separados por coma o punto y coma) y Excel (.xlsx). La regla de oro: UNA FILA = UNA MUESTRA y UNA COLUMNA = UNA VARIABLE, "
          "con los títulos de las columnas en la primera fila. Los nombres de las columnas son libres."),
    ("formula", "id,sitio,material,forma,peso,largo,ancho,espesor\n"
                "1,Sitio 1,Granito,Bloque,4500,250,180,120\n"
                "2,Sitio 2,Basalto,Canto,1200,110,95,70\n"
                "3,Sitio 1,Arenisca,Placa,3100,310,240,60"),
    ("h", "Buenas prácticas"),
    ("li", "• Un solo dato por celda. Evitá combinar celdas o agregar filas de totales o notas dentro de la tabla."),
    ("li", "• Unidades coherentes dentro de cada columna: por ejemplo todo el peso en gramos y todas las dimensiones en milímetros."),
    ("li", "• Datos faltantes: dejá la celda VACÍA. Evitá escribir 0 (el programa lo tomaría como un valor real) o textos como «s/d» en columnas numéricas."),
    ("li", "• Decimales: se aceptan coma o punto (12,5 o 12.5). Evitá el separador de miles."),
    ("li", "• Categorías escritas siempre igual. «Bloque» y «bloque» o «Nódulo» y «Nodulo» se pueden unificar con la opción de la pestaña 1, pero los errores de tipeo "
           "(«Nodulo chto») tenés que corregirlos vos en la planilla."),
    ("li", "• Si usás códigos numéricos para categorías (1 = sitio A, 2 = sitio B), el programa puede confundirlos con variables cuantitativas: usá el selector «Tipo» "
           "y declaralos como «Cualitativa»."),
    ("li", "• Si arriba de los títulos hay filas con el nombre del sitio u otras notas, anotá cuántas son en «Filas a omitir arriba del título»."),
    ("li", "• Desde Excel: podés abrir directamente el archivo .xlsx. Si tiene varias pestañas (hojas), el programa te pregunta cuál cargar; después podés cambiarla "
           "con «Cambiar pestaña…». También podés guardar la hoja como CSV («Guardar como → CSV (delimitado por comas)»)."),
    ("li", "• Se listan todas las columnas que tienen título, aunque estén vacías. Las columnas sin título pero con datos aparecen como «(sin título) col. X», "
           "donde X es la letra de la columna en Excel: conviene ponerles un nombre en la planilla."),
    ("h", "Muestras completas y fragmentos"),
    ("p", "Si tu conjunto mezcla elementos enteros con fragmentos (artefactos rotos, granos dañados, etc.), agregá una columna (por ejemplo «integridad» con los valores "
          "entero / fragmento) y usá el filtro de la pestaña 1 para analizar solo los enteros. En un fragmento, las dimensiones y el peso no representan el tamaño original; "
          "si se mezclan, el eje principal del PCA mide en parte el grado de fragmentación y no el tamaño real."),
    ("h", "¿Cuántas muestras necesito?"),
    ("li", "• Descripción y comparaciones sencillas: desde unas 10 muestras por grupo, aunque con poca potencia."),
    ("li", "• PCA y MCA: idealmente 30 o más muestras (y al menos 5 por cada variable). Con menos, el programa avisa y los resultados son solo exploratorios."),
    ("li", "• ANOVA: al menos 8 muestras por grupo para poder evaluar la normalidad."),
    ("li", "• Cada categoría que se quiera comparar: al menos 5 muestras (con menos de 3, el grupo se excluye de las pruebas)."),
]),
("3. Recorrido por la pestaña 1", [
    ("h", "Abrir el archivo"),
    ("li", "• «Abrir archivo…» abre el explorador de Windows. «Recargar» vuelve a leer el archivo (útil después de cambiar «Filas a omitir»). «Ver datos» muestra una vista "
           "previa para comprobar que se leyó bien."),
    ("li", "• Si el Excel tiene más de una pestaña, aparece un aviso («Este archivo contiene X pestañas…») para elegir cuál cargar. La pestaña cargada se indica debajo "
           "del nombre del archivo; con «Cambiar pestaña…» podés pasar a otra sin volver a buscar el archivo."),
    ("h", "Elegir variables y su tipo"),
    ("li", "• La lista muestra TODAS las columnas del archivo (arriba dice cuántas son). Si no entran en el recuadro, usá la barra de desplazamiento o la rueda del mouse."),
    ("li", "• Marcá con el check las columnas que querés analizar. Evitá marcar identificadores (id, número de inventario): no aportan al análisis."),
    ("li", "• «Tipo»: Auto detecta solo. Cambialo a «Cuantitativa» si es una variable numérica, o a «Cualitativa» si es una categoría. Caso típico: una columna con códigos 1, 2, 3 "
           "que en realidad son categorías."),
    ("li", "• Si una columna numérica tiene solo unos pocos valores enteros distintos, Auto la trata como categoría y te lo avisa."),
    ("h", "Filtrar y unificar"),
    ("li", "• «Filtrar por columna»: elegís una columna y se abre una lista con casillas para marcar los valores que querés CONSERVAR. Podés quedarte con varios o desmarcar "
           "solo uno para excluirlo (botones «Marcar todos», «Desmarcar todos» e «Invertir selección»)."),
    ("li", "• Podés filtrar por varias columnas a la vez: al cambiar de columna, los filtros anteriores se mantienen y se aplican todos juntos. «Quitar todos los filtros» "
           "los elimina. Para sacar el filtro de una sola columna, volvé a abrirla y marcá todos los valores."),
    ("li", "• «Unificar mayúsculas/acentos»: junta variantes como Bloque/bloque o Nódulo/Nodulo en una sola categoría y te informa qué unificó."),
    ("h", "Ejecutar y leer"),
    ("li", "• «Ejecutar análisis univariado» genera el informe (arriba) y el gráfico de la variable elegida (abajo). La barra que separa ambos se puede arrastrar para dar más "
           "espacio al gráfico."),
    ("li", "• «Ver en log10» muestra el histograma con logaritmo: útil para ver si una variable asimétrica se vuelve simétrica."),
    ("li", "• «Mostrar detalle técnico» agrega los números exactos (para citarlos)."),
    ("li", "• En todos los gráficos, «Guardar imagen…» te pregunta el formato (JPG, PDF, SVG o PNG) y guarda en alta resolución; las etiquetas se reacomodan "
           "automáticamente para que no se superpongan. «Ampliar en ventana» abre el gráfico en una ventana grande."),
]),
("4. Tipos de variables", [
    ("p", "Todo el análisis depende de qué tipo de dato es cada columna."),
    ("h", "Variables cuantitativas"),
    ("p", "Números con sentido de cantidad: peso, largo, ancho, espesor, diámetro de un grano, concentración o proporción de un compuesto. Tiene sentido calcular "
          "promedio, desviación y correlaciones."),
    ("h", "Variables cualitativas (categorías)"),
    ("p", "Etiquetas: tipo de material, forma, sitio, especie, tipo de recipiente. Pueden ser nominales (sin orden) u ordinales (con orden, como grado de desgaste "
          "leve/medio/fuerte). Aunque estén codificadas con números, siguen siendo categorías: no se pueden promediar."),
    ("h", "Qué análisis corresponde a cada combinación"),
    ("formula", "Cuantitativa × cuantitativa    →  correlación de Spearman\n"
                "Categoría × categoría          →  chi-cuadrado de independencia (+ V de Cramér)\n"
                "Cuantitativa × categoría       →  comparar la variable entre grupos (Kruskal-Wallis o ANOVA)\n"
                "Varias cuantitativas           →  PCA\n"
                "Varias categorías              →  MCA"),
    ("bad", "No se puede: correlacionar una variable cuantitativa con una categoría, promediar una categoría, ni meter categorías en un PCA o variables cuantitativas "
           "continuas en un MCA (salvo agruparlas antes en rangos, por ejemplo chico / mediano / grande)."),
]),
("5. Estadística descriptiva (pestaña 1)", [
    ("h", "Indicadores de posición"),
    ("li", "• Promedio (media): suma de los valores dividida por la cantidad. Se ve muy afectado por valores extremos."),
    ("li", "• Mediana: el valor central: la mitad de las muestras queda por debajo y la otra mitad por encima. Es el «valor típico» más confiable cuando hay valores muy grandes o muy chicos."),
    ("li", "• Cuartiles Q1 y Q3: dejan 25 % de las muestras por debajo y por encima respectivamente. IQR = Q3 − Q1."),
    ("h", "Variación"),
    ("li", "• Desviación estándar: cuánto se alejan, en promedio, los valores del promedio."),
    ("li", "• Coeficiente de variación (CV) = desviación / promedio × 100. Permite comparar la variación de variables con unidades distintas (gramos vs milímetros). "
           "Menos de 15 %: poca variación; 15–35 %: moderada; más de 35 %: mucha."),
    ("h", "Forma de la distribución"),
    ("li", "• Asimetría: 0 = simétrica. Mayor a +1: cola larga hacia valores grandes (muchas muestras chicas y pocas enormes), algo habitual en estudios líticos y en muchas "
           "variables de tamaño. Menor a −1: cola hacia valores chicos."),
    ("li", "• Curtosis: qué tan «puntiaguda» o con colas pesadas es la distribución respecto de la campana normal."),
    ("li", "• Valores atípicos: muestras fuera del rango [Q1 − 1,5·IQR ; Q3 + 1,5·IQR]. Pueden ser errores de carga o casos realmente excepcionales: conviene revisarlos."),
    ("h", "Prueba de normalidad: Shapiro-Wilk"),
    ("p", "Hipótesis de partida (H0): «los datos provienen de una distribución normal (campana)». Si p es mayor a 0,05 no se rechaza la normalidad; si es menor, se rechaza. "
          "Con muchas muestras (cientos) la prueba rechaza hasta por diferencias mínimas, por eso el programa mira también la asimetría y el histograma."),
    ("ok", "Cómo se usa el resultado: si la variable es normal pueden usarse pruebas paramétricas (como ANOVA). Si no lo es, se usan pruebas no paramétricas (Spearman, "
           "Kruskal-Wallis), que es lo que hace el programa por defecto, y/o se transforma con logaritmo."),
    ("h", "¿Por qué el logaritmo?"),
    ("p", "Variables como el peso y las dimensiones suelen tener muchas muestras pequeñas y pocas enormes (y el peso crece aproximadamente con el cubo de las dimensiones). "
          "El logaritmo (log10) comprime los valores grandes y suele volver la distribución más simétrica y las relaciones más lineales. Por eso el PCA lo aplica por defecto."),
]),
("6. El valor p, la significación y el tamaño del efecto", [
    ("h", "¿Qué es el valor p?"),
    ("p", "El valor p es una PROBABILIDAD (entre 0 y 1). Responde: «si en realidad no existiera ninguna diferencia o relación (solo azar), ¿qué tan probable sería observar algo "
          "tan marcado como lo que encontré?»."),
    ("formula", "p = 0,50  →  muy compatible con el azar\n"
                "p = 0,04  →  solo 4 % de probabilidad de ver esto por azar: se considera significativo\n"
                "p < 0,001 →  menos de 1 en 1000: muy poco probable que sea casualidad"),
    ("li", "• Nivel de significación (α): el umbral que se fija, habitualmente 0,05. Si p ≤ α, el resultado es «estadísticamente significativo»."),
    ("li", "• Si p > 0,05 NO se demuestra que no haya diferencia; solo que con estos datos no se puede afirmar. Con pocas muestras es difícil detectar diferencias reales."),
    ("li", "• Un p muy chico no significa que el efecto sea grande: con muchas muestras hasta diferencias mínimas salen significativas."),
    ("h", "El tamaño del efecto: ¿cuánto?"),
    ("p", "Por eso el programa informa también la magnitud: ρ en las correlaciones, V de Cramér en las asociaciones entre categorías y ε² (Kruskal-Wallis) o η² (ANOVA) en las "
          "comparaciones entre grupos. Una diferencia puede ser significativa pero pequeña (poco relevante en la práctica), o grande pero no significativa si hay muy pocas muestras."),
    ("h", "Muchas pruebas a la vez"),
    ("p", "Cada prueba con α = 0,05 tiene un 5 % de probabilidad de dar un falso positivo. Si hacés 20 pruebas, es esperable que 1 salga «significativa» solo por azar. "
          "La corrección de Bonferroni exige p < 0,05 / número de pruebas. El programa te avisa cuántas pruebas se hicieron y cuál sería ese umbral más exigente."),
    ("warn", "Significativo ≠ causal. Que dos variables estén asociadas no prueba que una cause a la otra: describe dependencia estadística."),
]),
("7. Correlación de Spearman (cuantitativa × cuantitativa)", [
    ("p", "Mide cuánto se relacionan dos variables cuantitativas, sin exigir que la relación sea una línea recta ni que los datos sean normales."),
    ("h", "Cómo se calcula"),
    ("li", "1) Se ordena cada variable de menor a mayor y se reemplaza cada valor por su posición (rango)."),
    ("li", "2) Se calcula la correlación de Pearson entre los rangos."),
    ("formula", "Sin empates:   ρ = 1 − 6·Σd² / ( n·(n² − 1) )      d = diferencia entre los rangos de cada muestra\n"
                "Rango:        −1 ≤ ρ ≤ +1"),
    ("p", "Como solo usa el orden, aplicar logaritmo no cambia el resultado."),
    ("h", "Cómo se interpreta"),
    ("formula", "|ρ| ≥ 0,90   muy fuerte (variables casi redundantes)\n"
                "0,70 – 0,89  fuerte\n"
                "0,40 – 0,69  moderada\n"
                "0,20 – 0,39  débil\n"
                "< 0,20       prácticamente nula"),
    ("li", "• Signo positivo: cuando una crece, la otra también. Negativo: cuando una crece, la otra disminuye."),
    ("li", "• El programa informa además el p de cada correlación (si es significativa o no)."),
    ("info", "Cuando las variables miden tamaño (peso, largo, ancho) es esperable que estén muy correlacionadas. Por eso, para estudiar la FORMA, conviene trabajar con proporciones "
             "(índices de forma) y no solo con el tamaño."),
]),
("8. Independencia entre categorías: chi-cuadrado y V de Cramér", [
    ("p", "Responde: ¿la distribución de una categoría depende de otra? (por ejemplo, ¿el tipo de material depende del sitio?). «Independientes» significa que cada categoría de "
          "una aparece con cualquiera de la otra sin un patrón; «no independientes» significa que ciertas categorías se asocian entre sí."),
    ("h", "Ejemplo con números (ilustrativo)"),
    ("formula", "Observado (O)       Tipo A   Tipo B   Total\n"
                "Sitio 1               19        3      22\n"
                "Sitio 2                5       24      29\n"
                "Total                 24       27      51"),
    ("p", "Si fueran independientes, esperaríamos (E) que cada celda fuera: (total de la fila × total de la columna) / total general."),
    ("formula", "E(sitio 1, A) = 22 × 24 / 51 = 10,35      E(sitio 1, B) = 22 × 27 / 51 = 11,65\n"
                "E(sitio 2, A) = 29 × 24 / 51 = 13,65      E(sitio 2, B) = 29 × 27 / 51 = 15,35\n\n"
                "χ² = Σ (O − E)² / E = 7,23 + 6,42 + 5,48 + 4,87 = 24,0\n"
                "gl = (filas − 1) × (columnas − 1) = 1          →  p < 0,001"),
    ("p", "El χ² mide cuánto se alejan los datos observados de lo esperado por azar. El p se obtiene comparando ese χ² con su distribución teórica según los grados de libertad (gl)."),
    ("h", "V de Cramér: ¿qué tan fuerte es la asociación?"),
    ("p", "Un p significativo solo dice que existe asociación; la V de Cramér (nombre del estadístico sueco Harald Cramér) dice cuán fuerte es, en una escala de 0 a 1:"),
    ("formula", "V = raíz( χ² / ( N × min(filas − 1, columnas − 1) ) )          en el ejemplo:  V = raíz(24,0 / 51) = 0,69\n"
                "< 0,1 muy débil | 0,1–0,3 débil | 0,3–0,5 moderada | > 0,5 fuerte"),
    ("p", "El programa usa la versión corregida por sesgo de Bergsma (2013), que evita sobrestimar la asociación con pocas muestras."),
    ("h", "Residuos: ¿qué combinaciones explican la asociación?"),
    ("p", "Para cada celda se calcula el residuo estandarizado ajustado: (O − E) / error. Valores mayores a +2 indican que esa combinación aparece MÁS de lo esperado; menores a −2, "
          "MENOS de lo esperado. El informe te dice, por ejemplo, «sitio 1 + tipo A: 19 muestras cuando se esperaban 10,4»."),
    ("h", "Cuidados"),
    ("li", "• El chi-cuadrado clásico exige frecuencias esperadas de al menos 5 en la mayoría de las celdas. Si más del 20 % de las celdas tiene esperados menores a 5, el programa calcula "
           "el p por permutación (Monte Carlo): baraja miles de veces una variable y cuenta con qué frecuencia el azar produce un χ² tan grande."),
    ("li", "• Con categorías muy raras (menos de 5 muestras) los resultados son poco fiables: agrupalas si tiene sentido en tu estudio."),
]),
("9. Comparar variables cuantitativas entre grupos: Kruskal-Wallis y ANOVA", [
    ("p", "Responde: ¿una variable cuantitativa (peso, espesor, concentración) cambia según una categoría (material, sitio, especie)? Si no cambia, la variable es independiente "
          "de la categoría. El programa ofrece dos pruebas y lo elegís en la pestaña 2, en «Comparación entre grupos»."),
    ("h", "Kruskal-Wallis (opción por defecto, no paramétrica)"),
    ("li", "1) Se juntan todas las muestras y se ordenan de menor a mayor; cada una recibe un rango."),
    ("li", "2) Se suma el rango de las muestras de cada grupo. Si un grupo tiene valores sistemáticamente más altos, sus rangos serán más altos."),
    ("li", "3) El estadístico H mide qué tan distintas son esas sumas de rangos entre grupos."),
    ("formula", "H = 12 / ( N·(N+1) ) × Σ ( R_i² / n_i )  −  3·(N+1)        (con corrección por empates)\n"
                "R_i = suma de rangos del grupo i,  n_i = muestras del grupo i,  N = total\n"
                "gl = número de grupos − 1;  p se obtiene de la distribución χ² con esos gl"),
    ("p", "Con solo 2 grupos equivale a la prueba de Mann-Whitney. No exige normalidad y es válida siempre; es la opción más segura con asimetría, valores atípicos o pocas muestras. "
          "Los grupos con menos de 3 muestras se excluyen."),
    ("li", "• Tamaño del efecto ε² = H / (N − 1):  < 0,01 mínimo | < 0,08 pequeño | < 0,26 moderado | ≥ 0,26 grande (orientativo)."),
    ("li", "• Post-hoc de Dunn con corrección de Bonferroni: compara cada par de grupos para saber cuáles difieren entre sí."),
    ("h", "ANOVA de un factor (paramétrica)"),
    ("p", "Compara PROMEDIOS. Descompone la variación total en la que hay ENTRE grupos y la que hay DENTRO de los grupos; si la variación entre grupos es mucho mayor que la interna, "
          "los promedios difieren."),
    ("formula", "F = ( SC_entre / (k − 1) ) / ( SC_dentro / (N − k) )        k = número de grupos\n"
                "η² = SC_entre / SC_total        < 0,01 mínimo | < 0,06 pequeño | < 0,14 moderado | ≥ 0,14 grande (Cohen)"),
    ("p", "Es algo más potente que Kruskal-Wallis, pero solo es confiable si se cumplen sus supuestos:"),
    ("li", "• Normalidad: la variable debe tener distribución normal dentro de cada grupo. El programa la evalúa con Shapiro-Wilk y asimetría, y exige al menos 8 muestras por grupo."),
    ("li", "• Varianzas similares entre grupos (homocedasticidad): se evalúa con la prueba de Brown-Forsythe (Levene con la mediana). Si no se cumple, el programa usa ANOVA de Welch, "
           "que corrige los grados de libertad y pondera cada grupo según su variación."),
    ("li", "• Post-hoc: para saber qué pares de grupos difieren se usa Tukey HSD (varianzas similares) o Games-Howell (varianzas desiguales, con Welch)."),
    ("h", "¿Cuándo recomienda el programa ANOVA?"),
    ("p", "Cuando la variable es normal en todos los grupos (con al menos 8 muestras cada uno), el informe lo avisa: «ANOVA es una opción recomendada». Si los datos no cumplen "
          "esos supuestos, se mantiene Kruskal-Wallis."),
    ("formula", "Kruskal-Wallis (no paramétrica)                    → siempre; es el valor por defecto\n"
                "ANOVA (paramétrica)                               → en todas las comparaciones; advierte si no se cumplen los supuestos\n"
                "Automática (ANOVA si los datos son normales)      → ANOVA donde corresponde y Kruskal-Wallis en el resto"),
    ("ok", "Cómo se lee: «La variable SÍ cambia según el grupo (p < 0,001): el grupo A tiene los valores más altos (promedio 12,1) y el grupo B los más bajos (promedio 9,3); "
           "la magnitud de la diferencia es grande»."),
    ("info", "Cuando los datos son normales, ANOVA y Kruskal-Wallis casi siempre llegan a la misma conclusión. Elegí ANOVA si tu pregunta es específicamente sobre promedios o si "
             "tu disciplina o tu comité lo espera; con asimetría o pocas muestras, Kruskal-Wallis es la opción segura."),
]),
("10. ¿Tiene sentido hacer un PCA? KMO y Bartlett", [
    ("p", "El PCA solo es útil si las variables comparten información (están correlacionadas): si fueran independientes entre sí, no habría nada que resumir. Dos diagnósticos lo evalúan:"),
    ("li", "• KMO (Kaiser-Meyer-Olkin): compara las correlaciones simples con las parciales. Mide si las variables comparten suficiente información común. Escala orientativa: "
           "0,9 o más excelente; 0,8 muy buena; 0,7 adecuada; 0,6 aceptable; menos de 0,6 insuficiente."),
    ("li", "• Prueba de Bartlett: contrasta la hipótesis de que la matriz de correlaciones es la «identidad» (variables totalmente independientes). Se espera p < 0,05."),
    ("p", "Además el programa advierte si hay pares casi idénticos (|r| > 0,95), si hay pocas muestras (menos de 30 o menos de 5 por variable) y si hay variables sin variación."),
    ("warn", "Un KMO bajo a veces es resultado de incluir los índices de forma (que son independientes del tamaño). No es un error: indica que esas variables aportan información distinta."),
]),
("11. PCA paso a paso", [
    ("h", "La idea"),
    ("p", "Imaginá 90 muestras descritas por 6 variables cuantitativas: es imposible «ver» ese espacio de 6 dimensiones. El PCA (análisis de componentes principales) busca nuevos "
          "ejes, llamados componentes, que son combinaciones de las variables originales y que capturan la mayor variación posible: el primero toma la mayor variación; el segundo, "
          "la mayor de la que queda (y es perpendicular al primero); y así. Con 2 ejes podés dibujar todas las muestras en un plano perdiendo poca información."),
    ("h", "Cómo se calcula (lo que hace el programa)"),
    ("li", "1) Se toman las variables elegidas (con log10 si está activado) y se descartan las muestras con datos faltantes en alguna de ellas."),
    ("li", "2) Estandarización: cada variable se convierte a puntaje z (se resta el promedio y se divide por la desviación). Así ninguna pesa más por estar en gramos o en milímetros."),
    ("li", "3) Se calcula la matriz de correlaciones entre las variables."),
    ("li", "4) Se obtienen sus autovalores (λ) y autovectores. Cada autovector define un componente y su autovalor mide cuánta variación captura."),
    ("li", "5) Varianza explicada = λ / (número de variables). La suma de todos los componentes es 100 %."),
    ("li", "6) Cargas = correlación de cada variable con cada componente. Puntajes = posición de cada muestra sobre cada componente."),
    ("formula", "% varianza del componente j = λ_j / p × 100        (p = número de variables)\n"
                "carga(variable, componente) = autovector × raíz(λ)   →  va de −1 a +1"),
    ("h", "¿Cuántos ejes conservar?"),
    ("li", "• Criterio de Kaiser: conservar los componentes con autovalor mayor a 1 (explican más que una variable original)."),
    ("li", "• Palo roto (broken stick): se compara la varianza de cada componente con la que se obtendría si se repartiera al azar. Se conservan los que la superan (Jackson, 1993)."),
    ("li", "• Varianza acumulada: en general se busca que los ejes elegidos sumen 70–80 % o más. Con 2 ejes: más de 75 % es muy buena conservación, 50–75 % aceptable, menos de 50 % limitada."),
    ("h", "Cómo leer las cargas (la clave de la interpretación)"),
    ("formula", "Todas las variables de tamaño con carga alta y del MISMO signo   →  eje de TAMAÑO\n"
                "Cargas con signos OPUESTOS                                     →  eje de FORMA / PROPORCIONES (contraste)\n"
                "Ninguna carga mayor a 0,4                                      →  eje difuso, sin interpretación"),
    ("p", "El programa no da por sentado que el eje 1 es tamaño y el eje 2 forma: lo deduce de las cargas reales y te lo dice con palabras."),
    ("h", "Las tres opciones de variables (pestaña 2)"),
    ("ok", "Variables seleccionadas: usa solo las variables cuantitativas que marcaste. Es la opción base. Si están muy correlacionadas (por ejemplo peso y dimensiones), el eje 1 será casi seguro "
           "«tamaño» y acumulará la mayor parte de la varianza; el eje 2 suele aportar poco."),
    ("ok", "Variables + índices de forma: suma elongación (media/mayor) y aplanamiento (menor/media). Es la más completa: el eje 1 resume el tamaño y el eje 2 la forma. Elegila para estudiar ambas cosas."),
    ("ok", "Solo índices de forma: ignora el tamaño. Elegila si la pregunta es sobre forma sin que el tamaño interfiera."),
    ("p", "Los índices se calculan a partir de las tres dimensiones: por eso hay que indicar qué columna es la mayor, la media y la menor (el botón «?» al lado de esos desplegables explica "
          "cómo impacta la elección). Elongación cerca de 1: forma equidimensional; cerca de 0: alargada. Aplanamiento cerca de 1: gruesa; cerca de 0: plana. Son los mismos cocientes del "
          "diagrama de Zingg (1935), clásico en el estudio de la forma de clastos. Si tus muestras no se miden en tres dimensiones, usá «Variables seleccionadas»."),
    ("h", "Cómo leer el gráfico (biplot)"),
    ("li", "• Cada punto es una muestra; muestras cercanas son parecidas."),
    ("li", "• Las flechas rojas son las variables: apuntan hacia donde la variable aumenta. Flechas en la misma dirección están correlacionadas; opuestas, inversamente."),
    ("li", "• Colorear por una categoría te permite ver si los grupos ocupan zonas distintas. Las elipses (95 %) encierran a cada grupo con 5 o más muestras: si se superponen mucho, los grupos se parecen."),
    ("li", "• El gráfico de barras inferior muestra cuánta varianza explica cada eje y la referencia del palo roto."),
    ("h", "¿Los grupos se separan? ¿Son independientes?"),
    ("p", "El PCA no usa los grupos para calcularse. Después, el programa compara los puntajes de cada grupo en los ejes con Kruskal-Wallis. Si hay diferencias significativas, el grupo y las "
          "variables cuantitativas NO son independientes. La magnitud (ε²) indica si los grupos forman poblaciones claramente separadas o se superponen bastante aunque la diferencia sea significativa."),
    ("h", "Limitaciones"),
    ("li", "• Con pocas muestras el PCA es inestable. • Los valores atípicos pueden distorsionarlo. • Mezclar elementos enteros con fragmentos distorsiona el eje de tamaño. "
           "• Variables casi idénticas (|r| > 0,95) hacen que un solo eje absorba casi todo. • Una nube de puntos separada no prueba por sí sola categorías distintas."),
]),
("12. MCA paso a paso", [
    ("h", "La idea"),
    ("p", "El MCA (análisis de correspondencias múltiples) es el equivalente del PCA para CATEGORÍAS. Representa en un mapa las categorías de modo que las que suelen coincidir en las mismas "
          "muestras queden cerca, y las que casi nunca coinciden queden lejos. También ubica las muestras."),
    ("h", "Cómo se calcula"),
    ("li", "1) Se arma la tabla disyuntiva: una columna por cada categoría; cada muestra tiene un 1 en la categoría que le corresponde y 0 en las demás."),
    ("li", "2) Se calcula cuánto se aleja esa tabla de la independencia (parecido al chi-cuadrado) y se descompone en ejes con una descomposición en valores singulares (SVD)."),
    ("li", "3) Cada eje (dimensión) tiene una inercia (equivalente a la varianza): cuánta asociación entre categorías resume."),
    ("formula", "Inercia total = (número total de categorías / número de variables) − 1\n"
                "Número máximo de dimensiones = categorías totales − variables"),
    ("h", "Porcentaje de inercia: corrección de Benzécri y ajuste de Greenacre"),
    ("p", "En el MCA los porcentajes «brutos» suelen verse muy bajos aunque el mapa sea bueno. Por eso se ajustan las inercias de las dimensiones con autovalor mayor a 1/Q "
          "(Q = número de variables). La corrección de Benzécri reparte el 100 % entre esas dimensiones y tiende a sobrestimar lo explicado; el ajuste de Greenacre (2007), que es el que informa el programa, lo expresa sobre la inercia total ajustada:"),
    ("formula", "λ_ajustado = [ Q/(Q−1) × ( λ − 1/Q ) ]²        (solo para λ > 1/Q; λ = inercia de la tabla disyuntiva)\n"
                "% Benzécri  = λ_ajustado / Σ λ_ajustado            (tiende a sobrestimar lo explicado)\n"
                "% Greenacre = λ_ajustado / inercia total ajustada  (el que informa el programa)\n"
                "inercia total ajustada = Q/(Q−1) × ( Σ λ² − (J−Q)/Q² )"),
    ("h", "Cómo leer los resultados"),
    ("li", "• Contribución: cuánto aporta cada categoría a la definición de un eje. El programa lista las que superan la contribución media; las que quedan de un mismo lado del eje van juntas."),
    ("li", "• Mapa: dos categorías cercanas suelen darse juntas en las mismas muestras; lejanas, no. Es una tendencia: confirmala con el chi-cuadrado (pestaña 2), que dice si la asociación es "
           "significativa y qué tan fuerte es (V de Cramér)."),
    ("li", "• El resumen para informe agrega la fuerza de asociación (V) entre cada par de variables y las categorías más próximas en el plano."),
    ("h", "Limitaciones"),
    ("li", "• Las categorías muy raras (menos de 5 muestras) se ubican lejos y pueden determinar un eje por sí solas: evitá sacar conclusiones de ellas."),
    ("li", "• Con solo 2 variables el MCA equivale a un análisis de correspondencias simple y los porcentajes corregidos suman casi 100 %: no es señal de un ajuste perfecto. Sumá otras categorías "
           "para obtener un mapa más rico."),
    ("li", "• Con menos de 30 muestras es solo exploratorio."),
]),
("13. Flujo de trabajo recomendado para una tesis o un informe", [
    ("li", "1) Preparás el archivo (una fila por muestra, títulos claros, unidades coherentes, categorías bien escritas)."),
    ("li", "2) Pestaña 1: cargás, marcás las variables, revisás los avisos naranjas (datos faltantes, atípicos, categorías raras) y corregís el archivo si hace falta."),
    ("li", "3) Pestaña 2: leés qué variables se relacionan, qué categorías son independientes y qué variables cuantitativas cambian según la categoría. Decidís la opción de PCA "
           "(variables / variables + índices / solo índices) y la prueba de comparación entre grupos (Kruskal-Wallis, ANOVA o automática)."),
    ("li", "4) Pestaña 3: ejecutás el PCA coloreando por la categoría que te interesa y el MCA con las categorías."),
    ("li", "5) Activás «Resumen para informe» en las pestañas 2 y 3 y usás «Copiar resumen»: obtenés un texto descriptivo listo para pegar en la sección de Resultados. En la pestaña 2 incluye dos "
           "tablas (relaciones por pares y por variable, para pegar en Excel o Word); en la 3, una explicación «en palabras simples» para quien no sabe estadística. Revisalos y adaptalos."),
    ("li", "6) Guardás los gráficos («Guardar imagen…»), el informe («Guardar informe…») y las coordenadas («Exportar coordenadas (CSV)») para armar tablas o volver a graficar."),
    ("li", "7) Interpretás arqueológicamente: qué significan el tamaño, la forma, la composición o la selección de materiales en tu contexto."),
    ("h", "Cómo redactar los resultados (ejemplos con valores ilustrativos)"),
    ("formula", "«El tipo de material y el sitio no resultaron independientes (χ²(1, N = 51) = 24,0; p < 0,001; V de Cramér = 0,69): el material A se asoció con el sitio 1\n"
                "(19 casos observados frente a 10,4 esperados).»\n\n"
                "«La proporción del ácido graso X difirió según el tipo de recipiente (ANOVA de un factor: F(2, 57) = 6,3; p = 0,003; η² = 0,18), con promedios mayores en el recipiente B.»"),
    ("warn", "Los textos automáticos son un punto de partida: verificá que reflejen lo que querés decir y agregá el contexto (sitio, cronología, hipótesis)."),
]),
("14. Cómo citar los métodos (referencias)", [
    ("p", "Referencias de los métodos que usa el programa. Se incluyen los DOI confirmados al armar esta guía; las que no lo tienen son libros, publicaciones sin DOI o casos en que "
          "no se pudo confirmar."),
    ("li", "• Bartlett, M. S. (1954). A note on the multiplying factors for various χ² approximations. Journal of the Royal Statistical Society, Series B, 16(2), 296–298."),
    ("li", "• Bergsma, W. (2013). A bias-correction for Cramér's V and Tschuprow's T. Journal of the Korean Statistical Society, 42(3), 323–328. https://doi.org/10.1016/j.jkss.2012.10.002"),
    ("li", "• Brown, M. B. y Forsythe, A. B. (1974). Robust tests for the equality of variances. Journal of the American Statistical Association, 69(346), 364–367. "
           "https://doi.org/10.1080/01621459.1974.10482955"),
    ("li", "• Cohen, J. (1988). Statistical Power Analysis for the Behavioral Sciences (2.ª ed.). Lawrence Erlbaum Associates. https://doi.org/10.4324/9780203771587"),
    ("li", "• Cramér, H. (1946). Mathematical Methods of Statistics. Princeton University Press."),
    ("li", "• Dunn, O. J. (1961). Multiple comparisons among means. Journal of the American Statistical Association, 56(293), 52–64. https://doi.org/10.1080/01621459.1961.10482090"),
    ("li", "• Dunn, O. J. (1964). Multiple comparisons using rank sums. Technometrics, 6(3), 241–252. https://doi.org/10.1080/00401706.1964.10490181"),
    ("li", "• Games, P. A. y Howell, J. F. (1976). Pairwise multiple comparison procedures with unequal n's and/or variances: A Monte Carlo study. Journal of Educational Statistics, "
           "1(2), 113–125. https://doi.org/10.3102/10769986001002113"),
    ("li", "• Greenacre, M. (2007). Correspondence Analysis in Practice (2.ª ed.). Chapman & Hall/CRC."),
    ("li", "• Jackson, D. A. (1993). Stopping rules in principal components analysis: a comparison of heuristical and statistical approaches. Ecology, 74(8), 2204–2214."),
    ("li", "• Jolliffe, I. T. (2002). Principal Component Analysis (2.ª ed.). Springer. https://doi.org/10.1007/b98835"),
    ("li", "• Kaiser, H. F. (1970). A second generation little jiffy. Psychometrika, 35(4), 401–415. https://doi.org/10.1007/BF02291817"),
    ("li", "• Kaiser, H. F. y Rice, J. (1974). Little Jiffy, Mark IV. Educational and Psychological Measurement, 34(1), 111–117."),
    ("li", "• Kruskal, W. H. y Wallis, W. A. (1952). Use of ranks in one-criterion variance analysis. Journal of the American Statistical Association, 47(260), 583–621. "
           "https://doi.org/10.1080/01621459.1952.10483441"),
    ("li", "• Shapiro, S. S. y Wilk, M. B. (1965). An analysis of variance test for normality (complete samples). Biometrika, 52(3–4), 591–611. https://doi.org/10.1093/biomet/52.3-4.591"),
    ("li", "• Spearman, C. (1904). The proof and measurement of association between two things. The American Journal of Psychology, 15(1), 72–101. https://doi.org/10.2307/1412159"),
    ("li", "• Tomczak, M. y Tomczak, E. (2014). The need to report effect size estimates revisited. An overview of some recommended measures of effect size. Trends in Sport Sciences, "
           "21(1), 19–25."),
    ("li", "• Tukey, J. W. (1949). Comparing individual means in the analysis of variance. Biometrics, 5(2), 99–114. https://doi.org/10.2307/3001913"),
    ("li", "• Welch, B. L. (1951). On the comparison of several mean values: an alternative approach. Biometrika, 38(3–4), 330–336. https://doi.org/10.2307/2332579"),
    ("li", "• Zingg, T. (1935). Beitrag zur Schotteranalyse. Schweizerische Mineralogische und Petrographische Mitteilungen, 15, 39–140."),
    ("info", "Para citar el programa mismo, indicá su nombre (ArchaeoStat) y la versión que usaste."),
]),
("15. Problemas frecuentes", [
    ("h", "«No puedo hacer el análisis» (mensajes en rojo)"),
    ("li", "• PCA sin suficientes variables: marcá al menos 2 variables cuantitativas en la pestaña 1."),
    ("li", "• MCA sin suficientes categorías: marcá al menos 2 variables cualitativas con entre 2 y 15 valores distintos."),
    ("li", "• Los índices de forma piden indicar las columnas de dimensión mayor, media y menor (pestaña 2; el botón «?» explica para qué sirven)."),
    ("li", "• Comparación de grupos «no evaluable»: ningún grupo, o solo uno, tiene 3 o más muestras."),
    ("h", "Una columna numérica se trata como categoría (o al revés)"),
    ("p", "Cambiá el «Tipo» de esa columna en la pestaña 1 (Cuantitativa / Cualitativa) y volvé a ejecutar."),
    ("h", "No veo todas las columnas en la lista"),
    ("p", "Arriba de la lista se indica cuántas columnas tiene el archivo. Si son más de las que entran, desplazá la lista con la barra de la derecha o con la rueda del mouse. "
          "Si una columna no aparece, revisá que esté en la pestaña del Excel que cargaste («Cambiar pestaña…») y que «Filas a omitir» no esté salteando la fila de títulos."),
    ("h", "Aparecen demasiadas categorías casi iguales"),
    ("p", "Revisá la escritura en tu planilla (mayúsculas, tildes, espacios, errores de tipeo). Mantené activada la opción de unificar y corregí el resto en el archivo."),
    ("h", "Me faltan muestras en el análisis"),
    ("p", "El PCA y el MCA descartan las muestras con algún dato faltante en las variables usadas; el informe te dice cuántas se descartaron. Completá los datos o elegí menos variables."),
    ("h", "Se aplicó un filtro y no me acuerdo cuál"),
    ("p", "El panel «Opciones» de la pestaña 1 lista los filtros activos, y el informe indica cuál se aplicó. «Quitar todos los filtros» vuelve al conjunto completo."),
    ("h", "Los gráficos se ven distintos o muy chicos"),
    ("p", "Los gráficos se adaptan al espacio disponible. Arrastrá la barra divisoria (pestaña 1) o usá «Ampliar en ventana». «Guardar imagen…» te pregunta el formato (JPG, PDF, SVG o PNG) y "
          "guarda en alta resolución."),
    ("h", "El programa no abre mi Excel"),
    ("p", "Guardá la planilla como CSV (delimitado por comas) y abrila de nuevo. Comprobá también que el archivo no esté protegido con contraseña ni abierto en otro programa."),
]),
("16. Glosario", [
    ("li", "• ANOVA: prueba que compara los promedios de una variable cuantitativa entre grupos; exige normalidad y varianzas similares (o su versión de Welch)."),
    ("li", "• Asimetría: grado en que una distribución se estira hacia un lado."),
    ("li", "• Autovalor (λ): cantidad de variación que captura un componente."),
    ("li", "• Carga: correlación entre una variable y un componente."),
    ("li", "• Componente (eje): variable nueva, combinación de las originales, que resume variación."),
    ("li", "• Correlación: indicador de cuánto varían juntas dos variables."),
    ("li", "• Chi-cuadrado (χ²): estadístico que mide cuánto difiere lo observado de lo esperado bajo independencia."),
    ("li", "• Grados de libertad (gl): número de valores que pueden variar libremente; determina la distribución de referencia del estadístico."),
    ("li", "• Hipótesis nula (H0): suposición de «no hay diferencia / no hay relación» que se pone a prueba."),
    ("li", "• Inercia: en el MCA, el indicador de variación equivalente a la varianza."),
    ("li", "• Independencia: dos variables son independientes si conocer una no ayuda a predecir la otra."),
    ("li", "• Kruskal-Wallis: prueba no paramétrica que compara una variable cuantitativa entre grupos usando rangos."),
    ("li", "• Mediana: valor central; la mitad de los datos queda por debajo."),
    ("li", "• No paramétrica (prueba): no exige que los datos sean normales."),
    ("li", "• Normal (distribución): forma de campana simétrica."),
    ("li", "• p (valor p): probabilidad de observar un resultado tan extremo si solo actuara el azar."),
    ("li", "• Residuo ajustado: diferencia entre lo observado y lo esperado en una celda, estandarizada."),
    ("li", "• Significativo: resultado con p menor al nivel α (0,05), poco probable por azar."),
    ("li", "• V de Cramér: fuerza de la asociación entre dos categorías (0 a 1)."),
    ("li", "• Varianza explicada: porcentaje de la variación total que resume un componente."),
    ("li", "• Welch (ANOVA de): versión del ANOVA que no exige varianzas iguales entre grupos."),
]),
]


# =====================================================================
#  INTERFAZ
# =====================================================================
class ScrollFrame(ttk.Frame):
    """Marco con barra de desplazamiento vertical (y opcionalmente horizontal).
    La zona desplazable se recalcula cada vez que cambia el contenido, así se puede llegar a TODOS los elementos."""

    def __init__(self, parent, height=200, horizontal=False):
        super().__init__(parent)
        self.horizontal = horizontal
        self.canvas = tk.Canvas(self, highlightthickness=0, height=height)
        sb = ttk.Scrollbar(self, orient="vertical", command=self.canvas.yview)
        self.inner = ttk.Frame(self.canvas)
        self.win = self.canvas.create_window((0, 0), window=self.inner, anchor="nw")
        self.inner.bind("<Configure>", self._actualizar)
        self.canvas.bind("<Configure>", self._actualizar)
        self.canvas.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")
        if horizontal:
            sbx = ttk.Scrollbar(self, orient="horizontal", command=self.canvas.xview)
            self.canvas.configure(xscrollcommand=sbx.set)
            sbx.pack(side="bottom", fill="x")
        self.canvas.pack(side="left", fill="both", expand=True)
        top = self.winfo_toplevel()
        top.bind_all("<MouseWheel>", self._rueda, add="+")      # Windows / macOS
        top.bind_all("<Button-4>", self._rueda, add="+")        # Linux (arriba)
        top.bind_all("<Button-5>", self._rueda, add="+")        # Linux (abajo)

    def _actualizar(self, _e=None):
        try:
            cw = self.canvas.winfo_width()
            rw, rh = self.inner.winfo_reqwidth(), self.inner.winfo_reqheight()
            ancho = max(cw, rw) if self.horizontal else cw
            if ancho > 1:
                self.canvas.itemconfigure(self.win, width=ancho)
            self.canvas.configure(scrollregion=(0, 0, max(ancho, 1), rh))
        except tk.TclError:
            pass

    def refrescar(self, arriba=True):
        """Recalcula el área desplazable después de agregar o quitar elementos."""
        try:
            self.update_idletasks()
            self._actualizar()
            if arriba:
                self.canvas.yview_moveto(0)
                self.canvas.xview_moveto(0)
        except tk.TclError:
            pass

    def _rueda(self, e):
        try:
            if getattr(e, "num", None) == 4:
                paso = -1
            elif getattr(e, "num", None) == 5:
                paso = 1
            elif e.delta:
                paso = -max(1, abs(int(e.delta)) // 120) if e.delta > 0 else max(1, abs(int(e.delta)) // 120)
            else:
                return
            w = self.winfo_containing(e.x_root, e.y_root)
            while w is not None:
                if w is self:
                    if self.inner.winfo_reqheight() > self.canvas.winfo_height():
                        self.canvas.yview_scroll(paso, "units")
                    return
                w = w.master
        except (tk.TclError, KeyError, AttributeError):
            return


def preguntar_formato(parent):
    """Pregunta en qué formato guardar el gráfico. Devuelve 'jpg', 'png', 'pdf', 'svg' o None."""
    top = tk.Toplevel(parent)
    top.title("Guardar gráfico")
    top.transient(parent.winfo_toplevel())
    top.resizable(False, False)
    var = tk.StringVar(value="jpg")
    res = {"ext": None}
    ttk.Label(top, text="¿En qué formato querés guardar el gráfico?", font=("Segoe UI", 10, "bold")).pack(padx=18, pady=(14, 8))
    for ext, txt in (("jpg", "JPG — imagen liviana (ideal para Word y presentaciones)"),
                     ("pdf", "PDF — vectorial (ideal para imprimir y publicar)"),
                     ("svg", "SVG — vectorial editable (Inkscape, Illustrator)"),
                     ("png", "PNG — imagen sin pérdida de calidad")):
        ttk.Radiobutton(top, text=txt, value=ext, variable=var).pack(anchor="w", padx=26, pady=2)

    def aceptar():
        res["ext"] = var.get()
        top.destroy()

    fila = ttk.Frame(top)
    fila.pack(pady=14)
    ttk.Button(fila, text="Continuar", command=aceptar).pack(side="left", padx=6)
    ttk.Button(fila, text="Cancelar", command=top.destroy).pack(side="left", padx=6)
    top.update_idletasks()
    try:
        top.geometry(f"+{parent.winfo_rootx() + 60}+{parent.winfo_rooty() + 60}")
    except tk.TclError:
        pass
    top.grab_set()
    top.wait_window()
    return res["ext"]


class FigureView(ttk.Frame):
    """Muestra una figura de matplotlib ajustada SIEMPRE al espacio disponible.
    La figura se dibuja como imagen del tamaño exacto del recuadro y se redibuja al cambiar el tamaño.
    Las etiquetas se reacomodan en cada redibujado para que no se superpongan."""

    def __init__(self, parent, fig):
        super().__init__(parent)
        self.fig = fig
        self.canvas = tk.Canvas(self, highlightthickness=0, bg="white", width=1, height=1)
        self.canvas.pack(fill="both", expand=True)
        barra = ttk.Frame(self)
        barra.pack(fill="x")
        ttk.Button(barra, text="Guardar imagen…", command=self.guardar).pack(side="left", padx=4, pady=3)
        ttk.Button(barra, text="Ampliar en ventana", command=self.ampliar).pack(side="left", padx=2)
        self._job = None
        self._foto = None
        self.canvas.bind("<Configure>", self._al_cambiar)

    def _al_cambiar(self, _e=None):
        if self._job:
            self.after_cancel(self._job)
        self._job = self.after(100, self._dibujar)

    def _dibujar(self):
        self._job = None
        w, h = self.canvas.winfo_width(), self.canvas.winfo_height()
        if w < 80 or h < 80:
            return
        dpi = max(72.0, float(self.winfo_fpixels("1i")))
        try:
            self.fig.set_dpi(dpi)
            self.fig.set_size_inches(w / dpi, h / dpi, forward=False)
            ajustar_etiquetas(self.fig)
            buf = io.BytesIO()
            self.fig.savefig(buf, format="png", dpi=dpi, facecolor="white")
            foto = tk.PhotoImage(data=base64.b64encode(buf.getvalue()).decode("ascii"))
        except Exception:
            traceback.print_exc()
            return
        self._foto = foto
        self.canvas.delete("all")
        self.canvas.create_image(w // 2, h // 2, image=foto)

    def guardar(self):
        ext = preguntar_formato(self)
        if not ext:
            return
        nombres = {"jpg": "JPG", "png": "PNG", "pdf": "PDF", "svg": "SVG"}
        ruta = filedialog.asksaveasfilename(defaultextension="." + ext, initialfile="grafico." + ext,
                                            filetypes=[(nombres[ext], "*." + ext)])
        if not ruta:
            return
        try:
            dpi = 300
            self.fig.set_dpi(dpi)
            self.fig.set_size_inches(8, 7, forward=False)
            ajustar_etiquetas(self.fig)          # reacomoda etiquetas para el tamaño de la imagen guardada
            kw = dict(dpi=dpi, facecolor="white", format=("jpeg" if ext == "jpg" else ext))
            if ext == "jpg":
                kw["pil_kwargs"] = {"quality": 95}
            self.fig.savefig(ruta, **kw)
            messagebox.showinfo("Guardado", f"Gráfico guardado como {nombres[ext]}.")
        except Exception as e:
            messagebox.showerror("Error", f"No se pudo guardar el gráfico:\n{e}")
        finally:
            self._dibujar()

    def ampliar(self):
        try:
            fig2 = pickle.loads(pickle.dumps(self.fig))
        except Exception:
            messagebox.showinfo("Ampliar", "No se pudo abrir el gráfico en otra ventana; usá «Guardar imagen…».")
            return
        top = tk.Toplevel(self)
        top.title("Gráfico ampliado")
        top.geometry("1000x800")
        FigureView(top, fig2).pack(fill="both", expand=True)


def mostrar_figura(frame, fig):
    for w in frame.winfo_children():
        w.destroy()
    FigureView(frame, fig).pack(fill="both", expand=True)


COLORES = {
    "sig": ("#d6f0dc", "#14532d"), "ok": ("#d6f0dc", "#14532d"),
    "nosig": ("#e8ebee", "#37474f"), "warn": ("#fff1c9", "#7a4b00"),
    "bad": ("#f8d7da", "#7a1620"), "info": ("#e3f0fa", "#0b4f7a"),
}


def configurar_tags(t):
    t.tag_configure("paso", font=("Segoe UI", 11, "bold"), foreground="white", background="#2b5c8f",
                    lmargin1=6, lmargin2=6, spacing1=10, spacing3=6)
    t.tag_configure("h", font=("Segoe UI", 11, "bold"), foreground="#1f3f66", spacing1=12, spacing3=3)
    t.tag_configure("p", spacing3=4)
    t.tag_configure("li", lmargin1=14, lmargin2=28, spacing3=2)
    for k, (bg, fg) in COLORES.items():
        t.tag_configure(k, background=bg, foreground=fg, lmargin1=8, lmargin2=8, rmargin=6, spacing1=3, spacing3=3)
    t.tag_configure("formula", font=("Consolas", 10), background="#f1f3f5", foreground="#222", lmargin1=14, lmargin2=14,
                    spacing1=4, spacing3=4)
    t.tag_configure("resumen", font=("Georgia", 10), background="#fffdf3", foreground="#222", lmargin1=8, lmargin2=8,
                    rmargin=6, spacing1=4, spacing3=8)
    t.tag_configure("resh", font=("Segoe UI", 10, "bold"), foreground="#1f3f66", spacing1=12, spacing3=3)
    t.tag_configure("simple", font=("Segoe UI", 10), background="#eaf6ec", foreground="#1b3a24", lmargin1=10, lmargin2=24,
                    rmargin=8, spacing1=3, spacing3=3)
    t.tag_configure("tabla", font=("Consolas", 8), background="#ffffff", foreground="#222", lmargin1=6, lmargin2=6,
                    spacing1=0, spacing2=0, spacing3=0, wrap="none")
    t.tag_configure("nota", font=("Segoe UI", 9, "italic"), foreground="#555", spacing3=6)
    t.tag_configure("mono", font=("Consolas", 9))
    t.tag_configure("monoh", font=("Consolas", 9, "bold"), foreground="#1f3f66")
    t.tag_configure("monow", font=("Consolas", 9), foreground="#b25b00")
    t.tag_configure("monor", font=("Consolas", 9), foreground="#1b6b2f")


def pintar(txt, items, tecnico="", mostrar_tecnico=False, resumen=None, mostrar_resumen=False, ir_a=None):
    txt.configure(state="normal")
    txt.delete("1.0", tk.END)
    for tag, texto in items:
        txt.insert(tk.END, texto + "\n", tag)
    if mostrar_tecnico and tecnico:
        txt.mark_set("det_ini", "end-1c")
        txt.mark_gravity("det_ini", "left")
        txt.insert(tk.END, "\n━━━━━━ DETALLE TÉCNICO (para citar o publicar) ━━━━━━\n", "h")
        for linea in tecnico.split("\n"):
            s = linea.strip()
            if linea.startswith(("■", "═")) or s.startswith("▸") or s[:2] in ("1.", "2.", "3.", "4.", "5."):
                tag = "monoh"
            elif s.startswith("⚠"):
                tag = "monow"
            elif s.startswith("→"):
                tag = "monor"
            else:
                tag = "mono"
            txt.insert(tk.END, linea + "\n", tag)
    if mostrar_resumen and resumen:
        txt.mark_set("res_ini", "end-1c")
        txt.mark_gravity("res_ini", "left")
        txt.insert(tk.END, "\n━━━━━━ RESUMEN PARA INFORME (texto para copiar y pegar) ━━━━━━\n", "h")
        txt.insert(tk.END, "Texto generado automáticamente a partir de los resultados: revisalo y adaptalo antes de incluirlo en tu trabajo. "
                           "Usá el botón «Copiar resumen» para llevarlo al portapapeles.\n", "info")
        for par in resumen:
            if isinstance(par, tuple):
                txt.insert(tk.END, par[1] + "\n", par[0])
            else:
                txt.insert(tk.END, par + "\n", "resumen")
    txt.configure(state="disabled")
    marca = {"det": "det_ini", "res": "res_ini"}.get(ir_a)
    if marca and marca in txt.mark_names():
        txt.yview(marca)
    else:
        txt.yview_moveto(0)


def crear_texto(parent, detalle=None, resumen=None, leyenda=True):
    cont = ttk.Frame(parent)
    if leyenda:
        fila1 = ttk.Frame(cont)
        fila1.pack(fill="x", pady=(0, 2))
        for etq, clave in (("Significativo / hay relación", "sig"), ("Sin diferencia / independiente", "nosig"),
                           ("Precaución", "warn"), ("No se puede", "bad")):
            bg, fg = COLORES[clave]
            tk.Label(fila1, text=f" {etq} ", bg=bg, fg=fg, font=("Segoe UI", 8)).pack(side="left", padx=2)
        if detalle or resumen:
            fila2 = ttk.Frame(cont)
            fila2.pack(fill="x", pady=(0, 3))
            if resumen:
                ttk.Button(fila2, text="Copiar resumen", command=resumen[2]).pack(side="right", padx=(6, 2))
                ttk.Checkbutton(fila2, text="Resumen para informe", variable=resumen[0], command=resumen[1]).pack(side="right", padx=6)
            if detalle:
                ttk.Checkbutton(fila2, text="Mostrar detalle técnico", variable=detalle[0], command=detalle[1]).pack(side="right", padx=6)
    marco = ttk.Frame(cont)
    marco.pack(fill="both", expand=True)
    t = tk.Text(marco, wrap="word", font=("Segoe UI", 10), padx=10, pady=8, relief="flat", bg="#fbfbfb")
    sb = ttk.Scrollbar(marco, command=t.yview)
    sbx = ttk.Scrollbar(marco, orient="horizontal", command=t.xview)
    t.configure(yscrollcommand=sb.set, xscrollcommand=sbx.set, state="disabled")
    configurar_tags(t)
    sb.pack(side="right", fill="y")
    sbx.pack(side="bottom", fill="x")
    t.pack(side="left", fill="both", expand=True)
    return cont, t


OPC_GRUPOS = ["Kruskal-Wallis (no paramétrica)", "ANOVA (paramétrica)", "Automática (ANOVA si los datos son normales)"]

AYUDA_DIM = [
    ("paso", "Dimensión mayor, media y menor"),
    ("h", "¿Qué estás eligiendo?"),
    ("p", "En estos tres desplegables indicás cuál de tus columnas guarda cada dimensión del objeto: la dimensión mayor es la más larga, la dimensión menor "
          "es la más corta (por ejemplo el espesor) y la dimensión media es la intermedia (por ejemplo el ancho)."),
    ("h", "¿Para qué sirve?"),
    ("p", "Con esas tres columnas el programa calcula dos índices de forma que no dependen del tamaño: Elongación = media ÷ mayor (cerca de 1: forma "
          "equidimensional; cerca de 0: alargada) y Aplanamiento = menor ÷ media (cerca de 1: gruesa; cerca de 0: plana). Esos índices se usan en el PCA cuando "
          "elegís «Variables + índices de forma» o «Solo índices de forma»."),
    ("h", "¿Cómo impacta la elección?"),
    ("li", "• Si asignás bien las columnas, el PCA puede separar la forma del tamaño: el eje 1 suele reflejar el tamaño y el eje 2 la forma."),
    ("li", "• Si las intercambiás (por ejemplo, poner la dimensión media en el lugar de la mayor), los índices pierden sentido y el resultado engaña. Por eso el "
           "programa avisa cuando hay muestras donde no se cumple mayor ≥ media ≥ menor."),
    ("li", "• Si dejás «(ninguna)», no se pueden calcular los índices y solo funciona la opción «Variables seleccionadas»."),
    ("h", "¿Por qué importa?"),
    ("p", "El tamaño suele dominar cualquier análisis: las muestras grandes tienen valores altos en todas las variables. Los índices permiten comparar formas "
          "independientemente de lo grandes que sean las muestras, que muchas veces es la pregunta de fondo."),
    ("info", "Autodetección: el programa intenta asignar las columnas según su nombre (si contiene «mayor», «media» o «menor»). Revisá que la asignación sea la correcta."),
    ("info", "Si tus muestras no se miden en tres dimensiones (por ejemplo, microrestos vegetales o ácidos grasos), no necesitás esta opción: dejá las tres en «(ninguna)» "
             "y usá «Variables seleccionadas»."),
]

AYUDA_GRUPOS = [
    ("paso", "Comparación entre grupos: Kruskal-Wallis o ANOVA"),
    ("h", "¿Qué se compara?"),
    ("p", "Una variable cuantitativa (por ejemplo el peso o la concentración de un compuesto) entre los grupos de una categoría (por ejemplo el tipo de material o el sitio). "
          "La pregunta es si la variable cambia según el grupo."),
    ("h", "Kruskal-Wallis (opción por defecto)"),
    ("p", "No exige que los datos sean normales: trabaja con el orden de los valores y compara posiciones (algo parecido a las medianas). Es válida siempre y es la opción "
          "más segura cuando hay asimetría, valores atípicos o pocas muestras."),
    ("h", "ANOVA"),
    ("p", "Compara promedios. Es algo más potente que Kruskal-Wallis, pero solo es confiable si la variable tiene distribución normal en cada grupo (con al menos 8 muestras "
          "por grupo) y, en su versión clásica, varianzas similares entre grupos. Si las varianzas son desiguales, el programa usa ANOVA de Welch. Para saber qué grupos "
          "difieren se usa Tukey (clásico) o Games-Howell (Welch)."),
    ("h", "Automática"),
    ("p", "Aplica ANOVA en las comparaciones cuyos datos cumplen los supuestos y Kruskal-Wallis en todas las demás."),
    ("h", "Recomendación"),
    ("p", "Cuando los datos son normales, el informe te lo avisa y te sugiere ANOVA; vos decidís cuál usar."),
    ("info", "Si elegís ANOVA y los supuestos no se cumplen, el programa corre el análisis igual pero te advierte que conviene Kruskal-Wallis."),
]


class ArchaeoStat:
    def __init__(self, root):
        self.root = root
        root.title("ArchaeoStat — Análisis estadístico para arqueología")
        # La ventana se ajusta a la pantalla: si es más alta que el monitor, la parte inferior
        # (incluido el final de la lista de columnas) quedaría fuera de la vista.
        try:
            sw, sh = root.winfo_screenwidth(), root.winfo_screenheight()
        except tk.TclError:
            sw, sh = 1366, 768
        ancho, alto = min(1280, max(800, sw - 40)), min(840, max(560, sh - 90))
        root.geometry(f"{ancho}x{alto}+10+10")
        root.minsize(min(1000, ancho), min(600, alto))
        st = ttk.Style()
        try:
            st.theme_use("vista" if "vista" in st.theme_names() else "clam")
        except tk.TclError:
            pass
        st.configure("Accent.TButton", font=("Segoe UI", 10, "bold"))

        self.df = None
        self.ruta = None
        self.hoja = None          # pestaña de Excel cargada
        self.hojas = []           # [(nombre, (filas, columnas) o None), ...]
        self.rng = np.random.default_rng(12345)
        self.fila_cols = {}
        self.data = None
        self.tipos = {}
        self.cuant, self.cual = [], []
        self.ultimo_informe = ""
        self.ultimo_scores = None
        self.rep = {}
        self.det = {}
        self.resv = {}

        self.nb = ttk.Notebook(root)
        self.nb.pack(fill="both", expand=True, padx=6, pady=6)
        self.tab1, self.tab2, self.tab3, self.tab4 = (ttk.Frame(self.nb) for _ in range(4))
        self.nb.add(self.tab1, text="  1. Carga y análisis univariado  ")
        self.nb.add(self.tab2, text="  2. Asociaciones y viabilidad  ")
        self.nb.add(self.tab3, text="  3. PCA / MCA  ")
        self.nb.add(self.tab4, text="  4. Tutorial  ")
        self._tab1()
        self._tab2()
        self._tab3()
        self._tab4()
        self._mostrar("uni", [
            ("paso", "Cómo empezar"),
            ("p", "1) Pulsá «Abrir archivo…» y elegí tu CSV o Excel (si el Excel tiene varias pestañas, vas a poder elegir cuál cargar).\n"
                  "2) Marcá las columnas que querés analizar.\n"
                  "3) Pulsá «Ejecutar análisis univariado»."),
            ("info", "El programa te va a ir guiando: en cada pestaña verás un informe escrito en lenguaje común, con colores que indican "
                     "qué es importante. Si querés ver los números técnicos (para citar en un trabajo), activá «Mostrar detalle técnico». "
                     "En la pestaña 4 hay un tutorial completo.")])
        self._mostrar("asoc", [("paso", "PASO 2"), ("info", "Aquí aparecerá el análisis de relaciones entre tus variables, una vez ejecutado el paso 1.")])
        self._mostrar("multi", [("paso", "PASO 3"), ("info", "Aquí aparecerá el resumen con PCA o MCA, una vez ejecutados los pasos anteriores.")])

    # ---- manejo de informes
    def _var_detalle(self, clave):
        v = tk.BooleanVar(value=False)
        self.det[clave] = v
        return v, (lambda c=clave: self._repintar(c, "det"))

    def _var_resumen(self, clave):
        v = tk.BooleanVar(value=False)
        self.resv[clave] = v
        return v, (lambda c=clave: self._repintar(c, "res")), (lambda c=clave: self._copiar_resumen(c))

    def _mostrar(self, clave, items, tecnico="", resumen=None):
        self.rep[clave] = (items, tecnico, resumen)
        self._repintar(clave)

    def _repintar(self, clave, ir_a=None):
        if clave not in self.rep:
            return
        items, tec, res = self.rep[clave]
        txt = {"uni": self.txt_uni, "asoc": self.txt_asoc, "multi": self.txt_multi}[clave]
        pintar(txt, items, tec, self.det[clave].get(), res, self.resv[clave].get() if clave in self.resv else False, ir_a)

    def _copiar_resumen(self, clave):
        res = self.rep.get(clave, (None, None, None))[2]
        if not res:
            messagebox.showinfo("Resumen", "Todavía no hay un resumen: ejecutá primero el análisis.")
            return
        self.root.clipboard_clear()
        self.root.clipboard_append("\n\n".join((p[2] if (isinstance(p, tuple) and len(p) > 2) else p[1]) if isinstance(p, tuple) else p for p in res))
        self.resv[clave].set(True)
        self._repintar(clave, "res")
        messagebox.showinfo("Resumen", "Resumen copiado al portapapeles. Ya podés pegarlo en tu documento (Ctrl+V).")

    # ----------------------------------------------------------------- TAB 1
    def _tab1(self):
        izq = ttk.Frame(self.tab1, width=360)
        izq.pack(side="left", fill="y", padx=(8, 4), pady=8)
        izq.pack_propagate(False)
        der = ttk.Frame(self.tab1)
        der.pack(side="left", fill="both", expand=True, padx=(4, 8), pady=8)

        # --- 1. Archivo (arriba)
        f1 = ttk.LabelFrame(izq, text=" 1. Archivo ")
        f1.pack(side="top", fill="x", pady=(0, 6))
        fila = ttk.Frame(f1)
        fila.pack(fill="x", padx=8, pady=(8, 2))
        ttk.Label(fila, text="Filas a omitir arriba del título:").pack(side="left")
        self.skip = tk.IntVar(value=0)
        ttk.Spinbox(fila, from_=0, to=200, width=4, textvariable=self.skip).pack(side="left", padx=6)
        fila2 = ttk.Frame(f1)
        fila2.pack(fill="x", padx=8, pady=4)
        ttk.Button(fila2, text="Abrir archivo…", command=self.abrir).pack(side="left")
        ttk.Button(fila2, text="Recargar", command=self.recargar).pack(side="left", padx=4)
        ttk.Button(fila2, text="Ver datos", command=self.ver_datos).pack(side="left")
        self.lbl_archivo = ttk.Label(f1, text="Ningún archivo seleccionado", foreground="#666", wraplength=330)
        self.lbl_archivo.pack(fill="x", padx=8, pady=(2, 2))
        fila3 = ttk.Frame(f1)
        fila3.pack(fill="x", padx=8, pady=(0, 8))
        self.lbl_hoja = ttk.Label(fila3, text="", foreground="#0b4f7a", wraplength=210, justify="left")
        self.lbl_hoja.pack(side="left", fill="x", expand=True)
        self.btn_hoja = ttk.Button(fila3, text="Cambiar pestaña…", command=self.cambiar_hoja, state="disabled")
        self.btn_hoja.pack(side="right")

        # --- botón Ejecutar y Opciones: se fijan ABAJO para que siempre estén visibles;
        #     la lista de columnas ocupa todo el espacio que queda en el medio.
        ttk.Button(izq, text="▶  Ejecutar análisis univariado", style="Accent.TButton",
                   command=self.ejecutar_univariado).pack(side="bottom", fill="x", ipady=6)

        f3 = ttk.LabelFrame(izq, text=" Opciones ")
        f3.pack(side="bottom", fill="x", pady=(0, 6))
        self.unificar = tk.BooleanVar(value=True)
        ttk.Checkbutton(f3, text="Unificar mayúsculas/acentos en categorías\n(ej.: Bloque / bloque, Nódulo / Nodulo)",
                        variable=self.unificar, command=self._reset_valores_filtro).pack(anchor="w", padx=8, pady=(6, 2))
        r = ttk.Frame(f3)
        r.pack(fill="x", padx=8, pady=4)
        ttk.Label(r, text="Filtrar por columna:").grid(row=0, column=0, sticky="w")
        self.filtro_col = tk.StringVar(value="(no filtrar)")
        self.cb_fcol = ttk.Combobox(r, textvariable=self.filtro_col, state="readonly", width=20, height=20, values=["(no filtrar)"])
        self.cb_fcol.grid(row=0, column=1, padx=4, pady=1, sticky="w")
        self.cb_fcol.bind("<<ComboboxSelected>>", lambda e: self._elegir_columna_filtro())
        bf = ttk.Frame(r)
        bf.grid(row=1, column=0, columnspan=2, sticky="w", pady=3)
        self.btn_fval = ttk.Button(bf, text="Elegir valores a conservar…", command=self._dialogo_filtro, state="disabled")
        self.btn_fval.pack(side="left")
        ttk.Button(bf, text="Quitar todos los filtros", command=self._quitar_filtros).pack(side="left", padx=4)
        self.lbl_filtro = ttk.Label(f3, foreground="#666", font=("Segoe UI", 8), wraplength=320, justify="left")
        self.lbl_filtro.pack(anchor="w", padx=8, pady=(0, 6))
        self.filtros = {}
        self._texto_filtro()

        # --- 2. Variables (en el medio, se estira y tiene barra de desplazamiento)
        f2 = ttk.LabelFrame(izq, text=" 2. Variables a analizar  (marcá y definí el tipo) ")
        f2.pack(side="top", fill="both", expand=True, pady=(0, 6))
        bar = ttk.Frame(f2)
        bar.pack(fill="x", padx=6, pady=(6, 0))
        ttk.Button(bar, text="Marcar todas", command=lambda: self._marcar(True)).pack(side="left")
        ttk.Button(bar, text="Ninguna", command=lambda: self._marcar(False)).pack(side="left", padx=4)
        self.lbl_ncols = ttk.Label(f2, text="", foreground="#666", font=("Segoe UI", 8), wraplength=320, justify="left")
        self.lbl_ncols.pack(fill="x", padx=8, pady=(4, 0))
        self.scroll_cols = ScrollFrame(f2, height=120, horizontal=True)
        self.scroll_cols.pack(fill="both", expand=True, padx=6, pady=6)

        # derecha: informe (arriba) y gráfico (abajo) con barra divisoria ajustable
        self.pan_uni = ttk.PanedWindow(der, orient="vertical")
        self.pan_uni.pack(fill="both", expand=True)
        cont, self.txt_uni = crear_texto(self.pan_uni, detalle=self._var_detalle("uni"))
        graf = ttk.LabelFrame(self.pan_uni, text=" Gráfico de la variable  (arrastrá la barra divisoria para cambiar los tamaños) ")
        self.pan_uni.add(cont, weight=1)
        self.pan_uni.add(graf, weight=2)
        sel = ttk.Frame(graf)
        sel.pack(fill="x", padx=6, pady=4)
        ttk.Label(sel, text="Variable:").pack(side="left")
        self.var_graf = tk.StringVar()
        self.cb_graf = ttk.Combobox(sel, textvariable=self.var_graf, state="readonly", width=28, height=20)
        self.cb_graf.pack(side="left", padx=6)
        self.cb_graf.bind("<<ComboboxSelected>>", lambda e: self._graf_uni())
        self.log_graf = tk.BooleanVar(value=False)
        ttk.Checkbutton(sel, text="Ver en log10 (solo variables cuantitativas)", variable=self.log_graf, command=self._graf_uni).pack(side="left", padx=8)
        self.frame_graf = ttk.Frame(graf)
        self.frame_graf.pack(fill="both", expand=True)
        self._intentos_pan = 0
        self.root.after(300, self._ajustar_pan_uni)

    def _fijar_sash(self, pan, frac, intento=0):
        w = pan.winfo_width()
        if w > 400:
            pan.sashpos(0, int(w * frac))
        elif intento < 40:
            self.root.after(300, lambda: self._fijar_sash(pan, frac, intento + 1))

    def _ajustar_pan_uni(self):
        h = self.pan_uni.winfo_height()
        if h > 150:
            self.pan_uni.sashpos(0, int(h * 0.36))
        elif self._intentos_pan < 40:
            self._intentos_pan += 1
            self.root.after(300, self._ajustar_pan_uni)

    # ---- selección de pestaña (hoja) de Excel
    def _elegir_hoja(self, hojas, actual=None):
        """Muestra «Este archivo contiene X pestañas…» y devuelve el nombre elegido (o None si se cancela)."""
        nombres = [h for h, _ in hojas]
        top = tk.Toplevel(self.root)
        top.title("Elegir pestaña del archivo Excel")
        top.transient(self.root)
        ttk.Label(top, text=f"Este archivo contiene {len(hojas)} pestañas.\nElegí cuál deseás cargar:",
                  font=("Segoe UI", 10, "bold"), justify="left").pack(anchor="w", padx=14, pady=(12, 6))
        var = tk.StringVar(value=actual if actual in nombres else nombres[0])
        sf = ScrollFrame(top, height=min(320, 30 * len(hojas) + 10), horizontal=True)
        sf.pack(fill="both", expand=True, padx=14)
        for i, (nom, dim) in enumerate(hojas):
            extra = ""
            if dim and dim[0] and dim[1]:
                extra = f"     (≈ {dim[0]} filas × {dim[1]} columnas)" if dim[0] > 1 or dim[1] > 1 else "     (parece vacía)"
            ttk.Radiobutton(sf.inner, text=f"{nom}{extra}", value=nom, variable=var).grid(row=i, column=0, sticky="w", pady=3, padx=2)
        ttk.Label(top, text="Podés cambiar de pestaña más tarde con el botón «Cambiar pestaña…».",
                  foreground="#666", font=("Segoe UI", 8)).pack(anchor="w", padx=14, pady=(6, 0))
        res = {"hoja": None}

        def aceptar(_e=None):
            res["hoja"] = var.get()
            top.destroy()

        fila = ttk.Frame(top)
        fila.pack(pady=10)
        ttk.Button(fila, text="Cargar esta pestaña", style="Accent.TButton", command=aceptar).pack(side="left", padx=6)
        ttk.Button(fila, text="Cancelar", command=top.destroy).pack(side="left", padx=6)
        top.bind("<Return>", aceptar)
        top.update_idletasks()
        sf.refrescar()
        try:
            top.geometry(f"480x{min(520, top.winfo_reqheight() + 10)}+{self.root.winfo_rootx() + 80}+{self.root.winfo_rooty() + 80}")
        except tk.TclError:
            pass
        top.grab_set()
        top.wait_window()
        return res["hoja"]

    def _texto_hoja(self):
        if self.hoja is None or not self.hojas:
            self.lbl_hoja.configure(text="")
            self.btn_hoja.configure(state="disabled")
            return
        n = len(self.hojas)
        self.lbl_hoja.configure(text=f"Pestaña cargada: «{self.hoja}»" + (f" (de {n})" if n > 1 else " (única pestaña)"))
        self.btn_hoja.configure(state="normal" if n > 1 else "disabled")

    def cambiar_hoja(self):
        if not self.ruta or len(self.hojas) < 2:
            messagebox.showinfo("Pestañas", "El archivo cargado no tiene otras pestañas.")
            return
        h = self._elegir_hoja(self.hojas, self.hoja)
        if h is not None and h != self.hoja:
            self.hoja = h
            self.recargar()

    def abrir(self):
        ruta = filedialog.askopenfilename(title="Seleccionar archivo de datos",
                                          filetypes=[("Datos CSV o Excel", "*.csv *.xlsx *.xlsm *.xls"), ("Todos", "*.*")])
        if not ruta:
            return
        hoja, hojas = None, []
        if os.path.splitext(ruta)[1].lower() in EXT_EXCEL:
            try:
                hojas = listar_hojas(ruta)
            except Exception as e:
                ayuda = ("\n\nSugerencia: guardá la planilla como CSV (delimitado por comas) y abrila de nuevo."
                         if "openpyxl" in str(e) or "xlrd" in str(e) else "")
                messagebox.showerror("Error de lectura", f"No se pudo abrir el archivo Excel:\n{e}{ayuda}")
                return
            if not hojas:
                messagebox.showerror("Error de lectura", "El archivo Excel no tiene pestañas con datos.")
                return
            if len(hojas) > 1:
                hoja = self._elegir_hoja(hojas)
                if hoja is None:
                    return
            else:
                hoja = hojas[0][0]
        self.ruta, self.hoja, self.hojas = ruta, hoja, hojas
        self.fila_cols.clear()          # archivo nuevo: no se conservan marcas anteriores
        self.recargar()

    def recargar(self):
        if not self.ruta:
            messagebox.showinfo("Archivo", "Primero elegí un archivo con «Abrir archivo…».")
            return
        previo = {c: (v.get(), t.get()) for c, (v, t) in self.fila_cols.items()}
        try:
            self.df = cargar_archivo(self.ruta, int(self.skip.get()), self.hoja)
        except Exception as e:
            ayuda = ("\n\nSugerencia: guardá la planilla como CSV (delimitado por comas) y abrila de nuevo."
                     if "openpyxl" in str(e) or "xlrd" in str(e) else "")
            messagebox.showerror("Error de lectura", f"No se pudo leer el archivo:\n{e}{ayuda}")
            return
        ncol = len(self.df.columns)
        self.lbl_archivo.config(text=f"{os.path.basename(self.ruta)}  —  {len(self.df)} filas, {ncol} columnas")
        self._texto_hoja()

        # --- lista de columnas: se listan TODAS; si no entran, se usa la barra de desplazamiento
        for w in self.scroll_cols.inner.winfo_children():
            w.destroy()
        self.fila_cols.clear()
        ttk.Label(self.scroll_cols.inner, text="Columna", foreground="#666").grid(row=0, column=0, sticky="w")
        ttk.Label(self.scroll_cols.inner, text="Tipo:", foreground="#666").grid(row=0, column=1, sticky="w", padx=4)

        def rueda_lista(e, sf=self.scroll_cols):
            sf._rueda(e)
            return "break"          # evita que la rueda cambie el «Tipo» sin querer

        for i, c in enumerate(self.df.columns, start=1):
            marc, tipo = previo.get(c, (False, "Auto"))
            v = tk.BooleanVar(value=marc)
            t = tk.StringVar(value=tipo)
            ttk.Checkbutton(self.scroll_cols.inner, text=c, variable=v).grid(row=i, column=0, sticky="w", pady=1)
            cb = ttk.Combobox(self.scroll_cols.inner, textvariable=t, state="readonly", width=12,
                              values=["Auto", "Cuantitativa", "Cualitativa"])
            cb.grid(row=i, column=1, padx=4, pady=1)
            for ev in ("<MouseWheel>", "<Button-4>", "<Button-5>"):
                cb.bind(ev, rueda_lista)
            self.fila_cols[c] = (v, t)
        self.scroll_cols.inner.columnconfigure(0, weight=1)
        self.lbl_ncols.configure(text=f"{ncol} columnas en total." +
                                 (" Si no entran todas, desplazá la lista con la barra o con la rueda del mouse." if ncol > 8 else ""))
        self.scroll_cols.refrescar()
        self.root.after(200, self.scroll_cols.refrescar)

        self.cb_fcol.configure(values=["(no filtrar)"] + list(self.df.columns))
        self._reset_filtro()
        items = [("paso", "Archivo cargado"),
                 ("p", f"Se leyeron {len(self.df)} filas y {ncol} columnas" +
                       (f" de la pestaña «{self.hoja}»" if self.hoja is not None else "") + ". Todas aparecen en la lista de la izquierda.")]
        if len(self.hojas) > 1:
            otras = [h for h, _ in self.hojas if h != self.hoja]
            items.append(("info", f"El archivo tiene {len(self.hojas)} pestañas. Las otras son: {lista_y(['«' + h + '»' for h in otras])}. "
                                  "Para analizar otra, usá «Cambiar pestaña…»."))
        vacias = [c for c in self.df.columns if self.df[c].isna().all()]
        if vacias:
            items.append(("warn", f"⚠ Estas columnas no tienen ningún dato: {lista_y(vacias)}. Aparecen en la lista, pero no aportan al análisis."))
        sin_tit = [c for c in self.df.columns if c.startswith("(sin título)")]
        if sin_tit:
            items.append(("warn", f"⚠ Hay columnas con datos pero sin título: {lista_y(sin_tit)}. Conviene ponerles un nombre en la planilla."))
        items += [
            ("info", "Ahora marcá las columnas que querés analizar (a la izquierda). «Auto» detecta si cada una es una variable cuantitativa o una "
                     "categoría; si un código numérico (1, 2, 3) en realidad es una categoría, cambialo a «Cualitativa»."),
            ("warn", "⚠ Si la primera fila del archivo no son los títulos de columna, indicá cuántas filas omitir y pulsá «Recargar»."),
            ("p", "Luego pulsá «Ejecutar análisis univariado».")]
        self._mostrar("uni", items)

    def ver_datos(self):
        if self.df is None:
            return
        top = tk.Toplevel(self.root)
        top.title("Vista previa de los datos (primeras 300 filas)" + (f" — pestaña «{self.hoja}»" if self.hoja is not None else ""))
        top.geometry("900x450")
        tv = ttk.Treeview(top, columns=list(self.df.columns), show="headings")
        for c in self.df.columns:
            tv.heading(c, text=c)
            tv.column(c, width=110, anchor="w")
        for _, fila in self.df.head(300).iterrows():
            tv.insert("", "end", values=["" if pd.isna(v) else v for v in fila])
        sy = ttk.Scrollbar(top, command=tv.yview)
        sx = ttk.Scrollbar(top, orient="horizontal", command=tv.xview)
        tv.configure(yscrollcommand=sy.set, xscrollcommand=sx.set)
        sy.pack(side="right", fill="y")
        sx.pack(side="bottom", fill="x")
        tv.pack(fill="both", expand=True)

    def _marcar(self, estado):
        for v, _ in self.fila_cols.values():
            v.set(estado)

    # ---- filtros por valores (con checks); se pueden combinar varias columnas
    def _serie_filtro(self, col):
        sr = a_texto(self.df[col])
        if self.unificar.get():
            sr, _ = unificar_categorias(sr)
        return sr.fillna("(sin dato)")

    def _valores_columna(self, col):
        cnt = self._serie_filtro(col).value_counts()
        return list(cnt.index), {k: int(v) for k, v in cnt.items()}

    def _reset_filtro(self):
        self.filtro_col.set("(no filtrar)")
        self.filtros = {}
        self.btn_fval.configure(state="disabled")
        self._texto_filtro()

    def _quitar_filtros(self):
        self.filtros = {}
        self._texto_filtro()

    def _elegir_columna_filtro(self):
        c = self.filtro_col.get()
        if self.df is None or c == "(no filtrar)":
            self.btn_fval.configure(state="disabled")
            return
        self.btn_fval.configure(state="normal")
        self.root.after(50, self._dialogo_filtro)

    def _reset_valores_filtro(self):
        if self.df is not None and self.filtros:
            self.filtros = {}
            self._texto_filtro("Se quitaron los filtros porque cambió la opción de unificar categorías: volvé a elegirlos.")

    def _texto_filtro(self, aviso=""):
        if not self.filtros:
            txt = ("Sin filtros: se usan todas las muestras. Elegí una columna (ej.: integridad, sitio) para conservar solo ciertos valores o "
                   "para excluir alguno. Podés filtrar por varias columnas a la vez.")
        else:
            lineas = ["Filtros activos (se aplican todos a la vez):"]
            for col, f in self.filtros.items():
                sel = [v for v in f["todos"] if v in f["sel"]]
                exc = [v for v in f["todos"] if v not in f["sel"]]
                n = sum(f["conteo"][v] for v in sel)
                tot = sum(f["conteo"].values())
                que = f"se conservan {lista_y(sel)}" if len(sel) <= len(exc) else f"se excluyen {lista_y(exc)}"
                lineas.append(f"• «{col}»: {que} ({n} de {tot} muestras)")
            txt = "\n".join(lineas)
        self.lbl_filtro.configure(text=(aviso + "\n" if aviso else "") + txt)

    def _dialogo_filtro(self):
        c = self.filtro_col.get()
        if self.df is None or c == "(no filtrar)":
            return
        todos, conteo = self._valores_columna(c)
        previo = self.filtros.get(c)
        inicial = (set(previo["sel"]) & set(todos)) if previo else set(todos)
        top = tk.Toplevel(self.root)
        top.title(f"Valores a conservar — {c}")
        top.geometry("440x500")
        top.transient(self.root)
        ttk.Label(top, text=f"Marcá los valores de «{c}» que querés CONSERVAR.\nLos valores sin marcar se excluyen del análisis.",
                  justify="left").pack(anchor="w", padx=12, pady=(10, 4))
        vars_ = {v: tk.BooleanVar(value=(v in inicial)) for v in todos}
        barra = ttk.Frame(top)
        barra.pack(fill="x", padx=12)
        ttk.Button(barra, text="Marcar todos", command=lambda: [x.set(True) for x in vars_.values()]).pack(side="left")
        ttk.Button(barra, text="Desmarcar todos", command=lambda: [x.set(False) for x in vars_.values()]).pack(side="left", padx=4)
        ttk.Button(barra, text="Invertir selección", command=lambda: [x.set(not x.get()) for x in vars_.values()]).pack(side="left")
        sf = ScrollFrame(top, height=300)
        sf.pack(fill="both", expand=True, padx=12, pady=8)
        for i, v in enumerate(todos):
            ttk.Checkbutton(sf.inner, text=f"{v}    ({conteo[v]} muestras)", variable=vars_[v]).grid(row=i, column=0, sticky="w", pady=1)
        sf.refrescar()
        ttk.Label(top, text="Si dejás todos los valores marcados, no se filtra por esta columna. Los filtros de otras columnas se mantienen.",
                  foreground="#666", font=("Segoe UI", 8), wraplength=400, justify="left").pack(anchor="w", padx=12)

        def aceptar():
            sel = {v for v, x in vars_.items() if x.get()}
            if not sel:
                messagebox.showwarning("Filtro", "Tenés que conservar al menos un valor.", parent=top)
                return
            if sel == set(todos):
                self.filtros.pop(c, None)
            else:
                self.filtros[c] = dict(todos=todos, conteo=conteo, sel=sel)
            self._texto_filtro()
            top.destroy()

        fila = ttk.Frame(top)
        fila.pack(pady=8)
        ttk.Button(fila, text="Aceptar", style="Accent.TButton", command=aceptar).pack(side="left", padx=6)
        ttk.Button(fila, text="Cancelar", command=top.destroy).pack(side="left", padx=6)
        top.grab_set()

    def ejecutar_univariado(self):
        try:
            if self.df is None:
                messagebox.showinfo("Datos", "Primero carga un archivo.")
                return
            cols = [c for c, (v, _) in self.fila_cols.items() if v.get()]
            if not cols:
                messagebox.showwarning("Variables", "Marcá al menos una columna.")
                return
            df = self.df
            filtro_txt = ""
            if self.filtros:
                m = pd.Series(True, index=df.index)
                partes = []
                for col, f in self.filtros.items():
                    m &= self._serie_filtro(col).isin(f["sel"])
                    sel = [v for v in f["todos"] if v in f["sel"]]
                    exc = [v for v in f["todos"] if v not in f["sel"]]
                    partes.append(f"«{col}»: " + (f"se conservan {lista_y(sel)}" if len(sel) <= len(exc) else f"se excluyen {lista_y(exc)}"))
                filtro_txt = "Filtros aplicados — " + "; ".join(partes) + f" → {int(m.sum())} de {len(df)} filas conservadas."
                df = df[m]
                if len(df) == 0:
                    messagebox.showwarning("Filtro", "El filtro dejó 0 filas.")
                    return
            forz = {c: t.get() for c, (_, t) in self.fila_cols.items()}
            self.data, self.tipos, razones, cambios = preparar_datos(df, cols, forz, self.unificar.get())
            self.cuant = [c for c in cols if self.tipos[c] == "cuant"]
            self.cual = [c for c in cols if self.tipos[c] == "cual"]
            tec = ["═" * 62, "REPORTE TÉCNICO UNIVARIADO", "═" * 62,
                   f"Archivo: {os.path.basename(self.ruta)}" + (f"   |   Pestaña: {self.hoja}" if self.hoja is not None else "") +
                   f"   |   Filas analizadas: {len(df)}"]
            if filtro_txt:
                tec.append(filtro_txt)
            tec.append("")
            for c in cols:
                tec += (informe_cuant(c, self.data[c], razones[c]) if self.tipos[c] == "cuant"
                        else informe_cual(c, self.data[c], razones[c]))
                tec.append("")
            items = guia_univariada(self.data, cols, self.tipos)
            extra = []
            if filtro_txt:
                extra.append(("info", filtro_txt))
            for c, lst in cambios.items():
                if lst:
                    extra.append(("info", f"Se unificaron variantes en «{c}»: " +
                                  "; ".join(f"«{a}» → «{b}»" for a, b in lst[:8]) + (" …" if len(lst) > 8 else "") + "."))
            for c in cols:
                if "código de categoría" in razones[c]:
                    extra.append(("warn", f"⚠ «{c}» es numérica pero tiene muy pocos valores distintos: se la trató como CATEGORÍA. "
                                          "Si en realidad es una variable cuantitativa, cambiala a «Cuantitativa» y volvé a ejecutar."))
            items[2:2] = extra
            self._mostrar("uni", items, "\n".join(tec))
            self.cb_graf.configure(values=cols)
            self.var_graf.set(cols[0])
            self._graf_uni()
            self._actualizar_tab2_controles()
            self.calcular_tab2()
            self._actualizar_tab3_controles()
        except Exception as e:
            self._error("análisis univariado", e)

    def _graf_uni(self):
        c = self.var_graf.get()
        if self.data is None or c not in self.data.columns:
            return
        mostrar_figura(self.frame_graf, fig_univariada(self.data[c], c, self.tipos[c], self.log_graf.get()))

    def _error(self, donde, e):
        traceback.print_exc()
        messagebox.showerror("Error", f"Ocurrió un problema en {donde}:\n\n{e}")

    # ----------------------------------------------------------------- TAB 2
    def _tab2(self):
        ajustes = ttk.LabelFrame(self.tab2, text=" Ajustes del análisis multivariado (se usan aquí y en la pestaña 3) ")
        ajustes.pack(fill="x", padx=8, pady=(8, 4))
        f = ttk.Frame(ajustes)
        f.pack(fill="x", padx=8, pady=(6, 0))
        ttk.Label(f, text="Variables del PCA:").pack(side="left")
        self.modo = tk.StringVar(value="Variables seleccionadas")
        cbm = ttk.Combobox(f, textvariable=self.modo, state="readonly", width=30,
                           values=["Variables seleccionadas", "Variables + índices de forma", "Solo índices de forma"])
        cbm.pack(side="left", padx=6)
        cbm.bind("<<ComboboxSelected>>", lambda e: self._cambio_ajustes())
        self.usar_log = tk.BooleanVar(value=True)
        ttk.Checkbutton(f, text="Transformar a log10", variable=self.usar_log, command=self._cambio_ajustes).pack(side="left", padx=12)
        ttk.Button(f, text="Recalcular", command=self.calcular_tab2).pack(side="right")
        g = ttk.Frame(ajustes)
        g.pack(fill="x", padx=8, pady=6)
        self.roles = {k: tk.StringVar(value=NINGUNA) for k in ("mayor", "media", "menor")}
        self.cb_roles = {}
        for k, etq in (("mayor", "Dimensión mayor:"), ("media", "Dimensión media:"), ("menor", "Dimensión menor:")):
            ttk.Label(g, text=etq).pack(side="left", padx=(0, 4))
            cb = ttk.Combobox(g, textvariable=self.roles[k], state="readonly", width=20, height=20, values=[NINGUNA])
            cb.pack(side="left", padx=(0, 16))
            cb.bind("<<ComboboxSelected>>", lambda e: self._cambio_ajustes())
            self.cb_roles[k] = cb
        ttk.Button(g, text="?", width=3, command=self._ayuda_dimensiones).pack(side="left", padx=(4, 0))
        h = ttk.Frame(ajustes)
        h.pack(fill="x", padx=8, pady=(0, 6))
        ttk.Label(h, text="Comparación entre grupos:").pack(side="left")
        self.metodo_grupos = tk.StringVar(value=OPC_GRUPOS[0])
        cbg = ttk.Combobox(h, textvariable=self.metodo_grupos, state="readonly", width=48, values=OPC_GRUPOS)
        cbg.pack(side="left", padx=6)
        cbg.bind("<<ComboboxSelected>>", lambda e: self._cambio_ajustes())
        ttk.Button(h, text="?", width=3, command=self._ayuda_grupos).pack(side="left")
        self.lbl_modo = tk.Label(ajustes, justify="left", anchor="w", bg="#e3f0fa", fg="#0b4f7a", font=("Segoe UI", 9), padx=8, pady=4)
        self.lbl_modo.pack(fill="x", padx=8, pady=(0, 3))
        self.lbl_log = tk.Label(ajustes, justify="left", anchor="w", bg="#eef0f2", fg="#444", font=("Segoe UI", 8), padx=8, pady=2, text=DESC_LOG)
        self.lbl_log.pack(fill="x", padx=8, pady=(0, 6))
        for lbl in (self.lbl_modo, self.lbl_log):
            lbl.bind("<Configure>", lambda e, w=lbl: w.configure(wraplength=max(300, e.width - 20)))
        self._actualizar_desc_modo()

        pan = ttk.PanedWindow(self.tab2, orient="horizontal")
        pan.pack(fill="both", expand=True, padx=8, pady=4)
        cont, self.txt_asoc = crear_texto(pan, self._var_detalle("asoc"), self._var_resumen("asoc"))
        self.frame_heat = ttk.LabelFrame(pan, text=" Matriz de correlación ")
        pan.add(cont, weight=3)
        pan.add(self.frame_heat, weight=2)
        self.root.after(300, lambda: self._fijar_sash(pan, 0.58))
        mostrar_figura(self.frame_heat, fig_mensaje("Ejecutá el análisis univariado\npara ver la matriz."))

    def _metodo_grupos_clave(self):
        return {OPC_GRUPOS[0]: "kw", OPC_GRUPOS[1]: "anova", OPC_GRUPOS[2]: "auto"}.get(self.metodo_grupos.get(), "kw")

    def _ventana_ayuda(self, titulo, items):
        top = tk.Toplevel(self.root)
        top.title(titulo)
        top.geometry("680x560")
        top.transient(self.root)
        cont, t = crear_texto(top, leyenda=False)
        cont.pack(fill="both", expand=True, padx=8, pady=8)
        pintar(t, items)
        ttk.Button(top, text="Cerrar", command=top.destroy).pack(pady=(0, 8))

    def _ayuda_dimensiones(self):
        self._ventana_ayuda("Ayuda — Dimensión mayor, media y menor", AYUDA_DIM)

    def _ayuda_grupos(self):
        self._ventana_ayuda("Ayuda — Comparación entre grupos", AYUDA_GRUPOS)

    def _actualizar_desc_modo(self):
        tit, que, cuando = DESC_MODOS[self._modo_clave()]
        self.lbl_modo.configure(text=f"«{tit}»: {que}\n¿Cuándo elegirla? {cuando}")

    def _cambio_ajustes(self):
        self._actualizar_desc_modo()
        if self.data is not None:
            self.calcular_tab2()

    def _actualizar_tab2_controles(self):
        vals = [NINGUNA] + self.cuant
        for k, cb in self.cb_roles.items():
            cb.configure(values=vals)
            if self.roles[k].get() not in vals:
                self.roles[k].set(NINGUNA)
        for k in ("mayor", "media", "menor"):
            if self.roles[k].get() == NINGUNA:
                for c in self.cuant:
                    if k in sin_acentos(c.lower()) and c not in [self.roles[o].get() for o in self.roles]:
                        self.roles[k].set(c)
                        break

    def _modo_clave(self):
        return {"Variables seleccionadas": "vars", "Variables + índices de forma": "vars+indices",
                "Solo índices de forma": "indices"}[self.modo.get()]

    def calcular_tab2(self):
        if self.data is None:
            return
        try:
            T = ["═" * 62, "REPORTE TÉCNICO — ASOCIACIONES Y VIABILIDAD", "═" * 62, ""]
            G = [("paso", "PASO 2 — ¿Se relacionan tus variables entre sí?")] + list(GLOSARIO)
            ntests = 0
            corr, chis, grps = [], [], []
            # ---- A. variables cuantitativas entre sí
            G.append(("h", "A. ¿Se relacionan las variables cuantitativas entre sí?  (correlación)"))
            T.append("1. CORRELACIONES ENTRE VARIABLES CUANTITATIVAS (Spearman, valores originales)")
            if len(self.cuant) >= 2:
                rho, pv = spearman_matriz(self.data[self.cuant])
                T.append(rho.round(2).to_string())
                T.append("")
                redund = []
                for i, a in enumerate(self.cuant):
                    for j in range(i + 1, len(self.cuant)):
                        b = self.cuant[j]
                        r_, p_ = rho.iloc[i, j], pv.iloc[i, j]
                        G.append(frase_rho(a, b, r_, p_))
                        if np.isfinite(r_):
                            ntests += 1
                            corr.append((a, b, float(r_), float(p_), int(len(self.data[[a, b]].dropna()))))
                            T.append(f"   {a} – {b}: rho={r_:+.2f}, p{fmt_p(p_)}")
                            if abs(r_) >= 0.9 and p_ <= ALFA:
                                redund.append(f"{a} – {b}")
                if redund:
                    G.append(("warn", f"⚠ Pares casi idénticos: {lista_y(redund)}. Aportan la misma información; en el PCA se resumirán juntos en un mismo eje."))
                G.append(("info", "Cuando las variables miden tamaño (por ejemplo peso y dimensiones) es esperable que vayan de la mano: lo informativo suele ser la FORMA (proporciones), no el tamaño."))
                mostrar_figura(self.frame_heat, fig_heatmap(rho))
            else:
                G.append(("bad", "✖ No se puede hacer: se necesitan al menos 2 variables cuantitativas marcadas en el paso 1."))
                T.append("   Se necesitan ≥2 variables cuantitativas seleccionadas.")
                mostrar_figura(self.frame_heat, fig_mensaje("Se necesitan al menos 2 variables cuantitativas\npara la matriz de correlación."))
            T.append("")
            # ---- B. categorías entre sí
            cats_ok = [c for c in self.cual if 2 <= self.data[c].nunique() <= MAX_CAT]
            G.append(("h", "B. ¿Dependen unas categorías de otras?  (independencia, chi-cuadrado)"))
            T.append("2. INDEPENDENCIA ENTRE VARIABLES CUALITATIVAS (chi-cuadrado)")
            for c in self.cual:
                if c not in cats_ok:
                    nu = self.data[c].nunique()
                    G.append(("bad", f"✖ «{c}» no se puede usar: " + ("tiene una sola categoría." if nu < 2 else
                                                                      f"tiene {nu} categorías (más de {MAX_CAT}); parece un identificador.")))
            if len(cats_ok) >= 2:
                for i in range(len(cats_ok)):
                    for j in range(i + 1, len(cats_ok)):
                        ls, res = asociacion_categoricas(self.data[cats_ok[i]], self.data[cats_ok[j]], cats_ok[i], cats_ok[j], self.rng)
                        T += ls
                        G += frase_chi(res)
                        chis.append(res)
                        ntests += 1
            else:
                G.append(("bad", "✖ No se puede hacer: se necesitan al menos 2 categorías (cualitativas) marcadas."))
                T.append("   Se necesitan ≥2 variables cualitativas.")
            T.append("")
            # ---- C. variables cuantitativas según categorías
            G.append(("h", "C. ¿Las variables cuantitativas cambian según la categoría?  (comparación de grupos: Kruskal-Wallis o ANOVA)"))
            T.append("3. VARIABLES CUANTITATIVAS SEGÚN CATEGORÍAS (Kruskal-Wallis o ANOVA)")
            if self.cuant and cats_ok:
                for gcol in cats_ok:
                    for y in self.cuant:
                        ls, res = comparar_grupos(self.data[y], self.data[gcol], y, gcol, self._metodo_grupos_clave())
                        T += ls
                        G += frase_grupos(res)
                        grps.append(res)
                        ntests += 1
            else:
                G.append(("bad", "✖ No se puede hacer: se necesita al menos 1 variable cuantitativa y 1 categoría marcadas."))
                T.append("   Se necesita al menos 1 cuantitativa y 1 cualitativa.")
            if ntests > 1:
                G.append(("warn", f"⚠ Se hicieron {ntests} comparaciones. Con un 5 % de error por comparación, es esperable que alrededor de {max(1, round(ntests * 0.05))} "
                                  f"salgan «significativas» solo por azar. Para estar más seguro, confiá sobre todo en los resultados con p menor a {ALFA / ntests:.4f}."))
            # ---- D. imposibles
            G.append(("h", "D. Combinaciones que NO se pueden hacer con estos datos"))
            if self.cuant and self.cual:
                G.append(("bad", "✖ No se puede correlacionar una VARIABLE CUANTITATIVA con una CATEGORÍA (ej.: peso con tipo de material) ni sacar el promedio de una "
                                 "categoría: son datos de distinta naturaleza. Lo correcto es comparar la variable cuantitativa ENTRE las categorías (sección C)."))
                G.append(("bad", "✖ No se pueden mezclar variables cuantitativas y categorías en un mismo PCA o MCA. El PCA usa solo variables cuantitativas; el MCA, solo categorías. "
                                 "Las categorías se usan en el PCA para colorear los puntos y ver si los grupos se separan."))
            else:
                G.append(("nosig", "● Tu selección no mezcla variables cuantitativas con categorías, así que no hay combinaciones imposibles. Si querés comparar "
                                   "grupos, volvé al paso 1 y marcá también una categoría (por ejemplo, el tipo de material)."))
            # ---- E. viabilidad
            T.append("4. VIABILIDAD DE PCA / MCA")
            lt, est = self._viabilidad(cats_ok)
            T += lt
            G += guia_recomendacion(est, len(self.cuant), len(self.cual), cats_ok, self._modo_clave())
            G.append(("paso", "Siguiente paso: pasá a la pestaña 3 para ejecutar el PCA o el MCA."))
            # ---- resumen para informe
            norm = {}
            for c in self.cuant:
                x = self.data[c].dropna().astype(float)
                if len(x) >= 3:
                    _, p_n, _ = diagnostico_distribucion(x)
                    norm[c] = (float(stats.skew(x, bias=False)), p_n, len(x))
            resumen = resumen_asociaciones(len(self.data), self.cuant, self.cual, norm, corr, chis, grps, ntests)
            self._mostrar("asoc", G, "\n".join(T), resumen)
        except Exception as e:
            self._error("asociaciones", e)

    def _viabilidad(self, cats_ok):
        L = []
        roles = {k: v.get() for k, v in self.roles.items()}
        est = {"pca": dict(nivel="no", razones=[], buenas=[]), "mca": dict(nivel="no", razones=[], buenas=[])}
        L.append("   PCA:")
        pc = est["pca"]
        try:
            X, notas = construir_matriz(self.data, self.cuant, self._modo_clave(), self.usar_log.get(), roles)
            n, p = X.shape
            reservas = []
            if p < 2:
                pc["razones"] = ["se necesitan al menos 2 variables cuantitativas con variación"]
                L.append("     ✗ NO es posible: se necesitan ≥2 variables cuantitativas.")
            else:
                if p >= 3:
                    kmo, msa, chi2, pb = kmo_bartlett(X.values)
                    L.append(f"     KMO global = {kmo:.2f} ({calif_kmo(kmo)}).  Bartlett: p{fmt_p(pb)}.")
                    L.append("     KMO por variable: " + "; ".join(f"{c} {m:.2f}" for c, m in zip(X.columns, msa)))
                    if kmo < 0.6:
                        reservas.append(f"las variables comparten poca información entre sí (KMO = {kmo:.2f}: {kmo_pal(kmo)}); "
                                        "esto es normal si incluiste índices de forma, que son independientes del tamaño")
                    else:
                        pc["buenas"].append(f"las variables cuantitativas comparten información suficiente (KMO = {kmo:.2f}: {kmo_pal(kmo)}), por lo que resumirlas tiene sentido")
                    if pb > ALFA:
                        reservas.append("las correlaciones entre variables cuantitativas no son significativas")
                else:
                    rr = abs(np.corrcoef(X.values.T)[0, 1])
                    L.append(f"     Con 2 variables KMO no es informativo; |r|={rr:.2f}.")
                    if rr < 0.3:
                        reservas.append("las 2 variables casi no se correlacionan")
                    else:
                        pc["buenas"].append("las 2 variables están correlacionadas")
                C = np.corrcoef(X.values, rowvar=False)
                alta = [(X.columns[i], X.columns[j], C[i, j]) for i in range(p) for j in range(i + 1, p) if abs(C[i, j]) > 0.95]
                if alta:
                    L.append("     ⚠ Pares casi colineales (|r|>0.95): " + "; ".join(f"{a}/{b} ({r:+.2f})" for a, b, r in alta))
                    reservas.append("hay variables casi idénticas, así que un solo eje absorberá casi toda la variación")
                if n < 30:
                    reservas.append(f"hay pocas muestras (n={n}; lo recomendable es 30 o más)")
                elif n < 5 * p:
                    reservas.append(f"n={n} es menor a 5 veces el número de variables ({5 * p})")
                else:
                    pc["buenas"].append(f"hay suficientes muestras (n={n})")
                for nt in notas:
                    L.append(f"     ⚠ {nt}")
                if n < 10:
                    pc["nivel"], pc["razones"] = "no", [f"solo hay {n} muestras completas"]
                    L.append(f"     ✗ NO RECOMENDABLE (n={n}).")
                elif reservas:
                    pc["nivel"], pc["razones"] = "res", reservas
                    L.append(f"     ◐ VIABLE CON RESERVAS: {'; '.join(reservas)}.")
                else:
                    pc["nivel"] = "ok"
                    L.append(f"     ✔ VIABLE: n={n}, {p} variables, correlaciones adecuadas.")
        except ValueError as e:
            pc["razones"] = [str(e).split("\n")[0]]
            L.append(f"     ✗ {e}")
        L.append("   MCA:")
        mc = est["mca"]
        if len(cats_ok) >= 2:
            try:
                d, notas = preparar_mca(self.data, self.cual)
                raras = []
                for c in d.columns:
                    vc = d[c].value_counts()
                    raras += [f"{c}={k}(n={v})" for k, v in vc.items() if v < 5]
                res = []
                if len(d) < 30:
                    res.append(f"hay pocas muestras (n={len(d)})")
                if raras:
                    res.append("hay categorías con menos de 5 muestras: " + ", ".join(raras))
                if res:
                    mc["nivel"], mc["razones"] = "res", res
                    L.append(f"     ◐ VIABLE CON RESERVAS: {'; '.join(res)}.")
                else:
                    mc["nivel"] = "ok"
                    mc["buenas"] = [f"hay {len(d.columns)} variables cualitativas y {len(d)} muestras, con categorías bien representadas"]
                    L.append(f"     ✔ VIABLE: {len(d.columns)} variables cualitativas, n={len(d)}.")
                for nt in notas:
                    L.append(f"     ⚠ {nt}")
            except ValueError as e:
                mc["razones"] = [str(e).split("\n")[0]]
                L.append(f"     ✗ {e}")
        else:
            mc["razones"] = [f"se necesitan al menos 2 categorías (cualitativas) con entre 2 y {MAX_CAT} valores distintos"]
            L.append("     ✗ NO es posible: se necesitan ≥2 variables cualitativas.")
        return L, est

    # ----------------------------------------------------------------- TAB 3
    def _tab3(self):
        top = ttk.Frame(self.tab3)
        top.pack(fill="x", padx=8, pady=8)
        ttk.Label(top, text="Método:").pack(side="left")
        self.metodo = tk.StringVar(value="PCA")
        ttk.Combobox(top, textvariable=self.metodo, state="readonly", width=6, values=["PCA", "MCA"]).pack(side="left", padx=6)
        ttk.Label(top, text="Colorear puntos por:").pack(side="left", padx=(12, 0))
        self.colorear = tk.StringVar(value=NINGUNA)
        self.cb_color = ttk.Combobox(top, textvariable=self.colorear, state="readonly", width=20, height=20, values=[NINGUNA])
        self.cb_color.pack(side="left", padx=6)
        ttk.Button(top, text="▶  Ejecutar", style="Accent.TButton", command=self.ejecutar_multivariado).pack(side="left", padx=14, ipady=3)
        ttk.Button(top, text="Guardar informe…", command=self.guardar_informe).pack(side="left", padx=4)
        ttk.Button(top, text="Exportar coordenadas (CSV)…", command=self.exportar_scores).pack(side="left", padx=4)
        pan = ttk.PanedWindow(self.tab3, orient="horizontal")
        pan.pack(fill="both", expand=True, padx=8, pady=(0, 8))
        self.frame_multi = ttk.LabelFrame(pan, text=" Gráficos ")
        cont, self.txt_multi = crear_texto(pan, self._var_detalle("multi"), self._var_resumen("multi"))
        pan.add(self.frame_multi, weight=3)
        pan.add(cont, weight=2)
        self.root.after(300, lambda: self._fijar_sash(pan, 0.52))
        mostrar_figura(self.frame_multi, fig_mensaje("Aquí aparecerán los gráficos del PCA / MCA."))

    def _actualizar_tab3_controles(self):
        cats = [c for c in self.cual if 2 <= self.data[c].nunique() <= MAX_CAT]
        self.cb_color.configure(values=[NINGUNA] + cats)
        self.colorear.set(cats[0] if cats else NINGUNA)
        self.metodo.set("PCA" if len(self.cuant) >= 2 else "MCA")

    def ejecutar_multivariado(self):
        if self.data is None:
            messagebox.showinfo("Datos", "Primero ejecutá el análisis univariado (pestaña 1).")
            return
        try:
            self.ultimo_scores = None
            if self.metodo.get() == "PCA":
                if len(self.cuant) < 2:
                    raise ValueError(
                        "El PCA necesita al menos 2 variables cuantitativas marcadas en el paso 1. "
                        "Las categorías (ej.: material, sitio, forma) no pueden entrar en un PCA porque no se pueden promediar"
                        + (". Con tus categorías podés usar el método MCA." if len(self.cual) >= 2 else "."))
                roles = {k: v.get() for k, v in self.roles.items()}
                modo = self._modo_clave()
                X, notas = construir_matriz(self.data, self.cuant, modo, self.usar_log.get(), roles)
                if X.shape[1] < 2:
                    raise ValueError("El PCA necesita al menos 2 variables que varíen entre las muestras.")
                if len(X) < 5:
                    raise ValueError(f"Solo hay {len(X)} muestras con todos los datos completos: son insuficientes para un PCA.")
                gcol = self.colorear.get()
                grupos, ng = None, None
                if gcol != NINGUNA and gcol in self.data.columns:
                    g = self.data.loc[X.index, gcol]
                    g = g.where(g.notna(), "(sin dato)")
                    grupos, ng = g.values, gcol
                tec, res, grp_res, tipos_pc = informe_pca(X, notas, modo, self.usar_log.get(), grupos, ng)
                items = guia_pca(X, res, notas, modo, self.usar_log.get(), grp_res, ng, tipos_pc, len(self.cual))
                kmo = None
                if X.shape[1] >= 3:
                    k_, _, chi_, pb_ = kmo_bartlett(X.values)
                    kmo = (k_, chi_, pb_)
                resumen = resumen_pca(X, res, modo, self.usar_log.get(), grp_res, ng, tipos_pc, kmo)
                mostrar_figura(self.frame_multi, fig_pca(X, res, grupos, ng))
                sc = pd.DataFrame(res[3], index=X.index, columns=[f"PC{i + 1}" for i in range(res[3].shape[1])])
                self.ultimo_scores = pd.concat([self.data.loc[X.index], sc], axis=1)
            else:
                d, notas = preparar_mca(self.data, self.cual)
                m = calcular_mca(d)
                tec = informe_mca(m, notas, list(d.columns))
                items = guia_mca(m, notas, list(d.columns))
                cols = list(d.columns)
                pares = []
                for i in range(len(cols)):
                    for j in range(i + 1, len(cols)):
                        pares.append(asociacion_categoricas(d[cols[i]], d[cols[j]], cols[i], cols[j], self.rng)[1])
                resumen = resumen_mca(m, notas, cols, pares)
                mostrar_figura(self.frame_multi, fig_mca(m))
                sc = pd.DataFrame(m["F"], index=d.index, columns=[f"Dim{i + 1}" for i in range(m["F"].shape[1])])
                self.ultimo_scores = pd.concat([d, sc], axis=1)
            self.ultimo_informe = items_a_texto(items, tec, resumen)
            self._mostrar("multi", items, tec, resumen)
        except ValueError as e:
            self.ultimo_informe = ""
            self._mostrar("multi", [("paso", "PASO 3 — No se pudo ejecutar el análisis"),
                                    ("bad", "✖ " + str(e)),
                                    ("info", "Revisá las variables marcadas en el paso 1 y los ajustes de la pestaña 2.")])
            mostrar_figura(self.frame_multi, fig_mensaje("Análisis no realizado.\nLee el mensaje de la derecha."))
        except Exception as e:
            self._error("PCA/MCA", e)

    def guardar_informe(self):
        if not self.ultimo_informe:
            messagebox.showinfo("Informe", "Todavía no hay un informe para guardar.")
            return
        ruta = filedialog.asksaveasfilename(defaultextension=".txt", filetypes=[("Texto", "*.txt")],
                                            initialfile="informe_multivariado.txt")
        if ruta:
            with open(ruta, "w", encoding="utf-8") as f:
                f.write(self.ultimo_informe)
            messagebox.showinfo("Guardado", "Informe guardado (incluye la explicación, el detalle técnico y el resumen para informe).")

    def exportar_scores(self):
        if self.ultimo_scores is None:
            messagebox.showinfo("Exportar", "Primero ejecutá un PCA o MCA.")
            return
        ruta = filedialog.asksaveasfilename(defaultextension=".csv", filetypes=[("CSV", "*.csv")],
                                            initialfile="coordenadas_multivariado.csv")
        if ruta:
            self.ultimo_scores.to_csv(ruta, sep=";", decimal=",", encoding="utf-8-sig")
            messagebox.showinfo("Guardado", "Coordenadas guardadas (separador «;», decimal «,»: se abre bien en Excel en español).")

    # ----------------------------------------------------------------- TAB 4
    def _tab4(self):
        izq = ttk.Frame(self.tab4, width=340)
        izq.pack(side="left", fill="y", padx=(8, 4), pady=8)
        izq.pack_propagate(False)
        ttk.Label(izq, text="Contenido del tutorial", font=("Segoe UI", 10, "bold")).pack(anchor="w", pady=(0, 4))
        lst = tk.Listbox(izq, activestyle="none", exportselection=False, font=("Segoe UI", 10), relief="flat",
                         selectbackground="#2b5c8f", selectforeground="white")
        lst.pack(fill="both", expand=True)
        der = ttk.Frame(self.tab4)
        der.pack(side="left", fill="both", expand=True, padx=(4, 8), pady=8)
        cont, self.txt_tut = crear_texto(der, leyenda=False)
        cont.pack(fill="both", expand=True)
        t = self.txt_tut
        t.configure(state="normal", font=("Segoe UI", 10))
        marcas = []
        for i, (titulo, items) in enumerate(TUTORIAL):
            nombre = f"sec{i}"
            t.mark_set(nombre, "end-1c")
            t.mark_gravity(nombre, "left")
            marcas.append(nombre)
            lst.insert(tk.END, titulo)
            t.insert(tk.END, titulo + "\n", "paso")
            for tag, texto in items:
                t.insert(tk.END, texto + "\n", tag)
            t.insert(tk.END, "\n")
        t.configure(state="disabled")
        lst.bind("<<ListboxSelect>>", lambda e: (t.yview(marcas[lst.curselection()[0]]) if lst.curselection() else None))
        lst.selection_set(0)


def main():
    root = tk.Tk()
    ArchaeoStat(root)
    root.mainloop()


if __name__ == "__main__":
    main()
