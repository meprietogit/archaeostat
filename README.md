# ArchaeoStat (versión 1.1)

Programa en Python para el análisis estadístico de datos arqueológicos, con un script complementario de pruebas inferenciales.

**Autores:** M. E. Prieto y N. Scivetti (2026).

Desarrollado en el marco de la tesis doctoral *Prácticas de molienda en la Patagonia central extraandina: una aproximación paleoetnobotánica* (M. E. Prieto, Facultad de Ciencias Naturales y Museo, Universidad Nacional de La Plata).

## Contenido

| Archivo | Descripción |
|---|---|
| `archaeostat.py` | Programa con interfaz gráfica para la descripción univariada, las asociaciones entre variables (Spearman, chi-cuadrado con V de Cramér corregida, Kruskal-Wallis o ANOVA), el análisis de componentes principales (PCA) y el análisis de correspondencias múltiples (MCA). Incluye un tutorial integrado. |
| `molienda_cap6_pruebas.py` | Script complementario que calcula las pruebas informadas en el Capítulo 6 de la tesis (prueba exacta de Fisher, pruebas de permutación, Mann-Whitney, Spearman con intervalos por remuestreo, corrección de Benjamini y Hochberg y V de Cramér con la corrección de Bergsma). |
| `requirements.txt` | Bibliotecas necesarias. |

Los datos de la tesis no forman parte de este repositorio.

## Requisitos

Python 3 con las bibliotecas de `requirements.txt`:

```
pip install -r requirements.txt
```

ArchaeoStat usa además `tkinter`, que viene con la instalación estándar de Python.

## Uso

**ArchaeoStat**

```
python archaeostat.py
```

Se abre la ventana del programa. Desde la pestaña 1 se carga un archivo CSV o Excel (una fila por muestra y una columna por variable) y se eligen las variables. Las pestañas 2 y 3 calculan las asociaciones y el PCA o el MCA. La pestaña 4 contiene un tutorial con la explicación de cada método.

**Script complementario**

```
python molienda_cap6_pruebas.py planilla_costa_norte.xlsx planilla_bajo_de_sarmiento.xlsx > resultados.txt
```

El script lee las hojas SUMARIA y OQUEDADES de las planillas de registro de artefactos de molienda, con los encabezados en la tercera fila. Las semillas aleatorias están fijas, por lo que los resultados de las permutaciones (20.000) y del remuestreo (4000 réplicas) se reproducen exactamente.

## Cambios en la versión 1.1

- Se corrigió el cálculo de la inercia ajustada del MCA. La versión anterior aplicaba la corrección sobre la raíz cuadrada de las inercias de la tabla disyuntiva. Ahora se informa la inercia ajustada según Greenacre (2007) y, como referencia, el porcentaje de Benzécri.
- Se agregó el script complementario `molienda_cap6_pruebas.py`.

## Cómo citar

Prieto, M. E. y Scivetti, N. (2026). *ArchaeoStat* (Versión 1.1) [Software]. Zenodo. https://doi.org/[completar con el DOI]

## Referencias de los métodos

- Benjamini, Y. y Hochberg, Y. (1995). Controlling the false discovery rate: A practical and powerful approach to multiple testing. *Journal of the Royal Statistical Society, Series B, 57*(1), 289–300.
- Bergsma, W. (2013). A bias-correction for Cramér's V and Tschuprow's T. *Journal of the Korean Statistical Society, 42*(3), 323–328.
- Greenacre, M. (2007). *Correspondence analysis in practice* (2.ª ed.). Chapman y Hall/CRC.

El tutorial de ArchaeoStat (pestaña 4) incluye la lista completa de referencias de los métodos.
