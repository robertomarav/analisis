# Análisis Estadístico Completo

Este repositorio contiene un análisis estadístico realizado sobre una base de datos de 180 casos con medidas pretest y postest, comparando un grupo control vs. experimental.

## Archivos

- **`Analisis_Estadistico_Completo.xlsx`** — Hoja de cálculo con todos los análisis y fórmulas manuales.
- **`datos.csv`** — Base de datos original (180 casos).
- **`crear_excel.py`** — Script Python que genera el archivo Excel desde cero usando solo la biblioteca estándar.

## Análisis incluidos

El archivo Excel contiene 9 hojas:

| Hoja | Contenido |
|------|-----------|
| `Datos` | Base de datos completa (180 casos) |
| `Descriptivos` | Media, DE, varianza, mín, máx, mediana por grupo |
| `Shapiro-Wilk` | Prueba de normalidad (Shapiro & Wilk, 1965) |
| `Levene` | Prueba de homogeneidad de varianzas (Levene, 1960) |
| `t_Relacionadas` | Prueba t intragrupo (pretest vs. postest) paso a paso |
| `t_Independientes` | Prueba t intergrupos (control vs. experimental) paso a paso |
| `ANOVA_Mixto_2x2` | ANOVA mixto Condición × Tiempo con η²p |
| `d_Cohen` | Cálculo de la d de Cohen e interpretación |
| `Resumen` | Tabla integrada de todos los resultados |

## Criterios estadísticos

- Nivel de significancia: **α = 0.05**
- Interpretación de la d de Cohen (1988):
  - `d < 0.20` = trivial
  - `0.20 – 0.49` = pequeño
  - `0.50 – 0.79` = mediano
  - `≥ 0.80` = grande
- Interpretación de η²p:
  - `< 0.01` = trivial
  - `0.01 – 0.06` = pequeño
  - `0.06 – 0.14` = mediano
  - `≥ 0.14` = grande

## Resultados principales

| Análisis | Resultado |
|----------|-----------|
| Normalidad (Shapiro-Wilk) | Todas las variables son normales (p > .05) |
| Homogeneidad (Levene) | Varianzas homogéneas en todos los casos |
| t pareada Control (Pre→Post) | t(94)=7.52, p<.001, **d=0.77 (Mediano)** |
| t pareada Experimental (Pre→Post) | t(84)=8.61, p<.001, **d=0.93 (Grande)** |
| t independiente Pretest | t(178)=2.21, p=.014, d=0.33 (Pequeño) |
| t independiente Postest | t(178)=0.36, p=.860, d=0.05 (Trivial) |
| ANOVA — Condición | F(1,178)=3.05, p=.041, η²p=.017 |
| ANOVA — Tiempo | F(1,178)=130.61, p<.001, **η²p=.423 (Grande)** |
| ANOVA — Condición × Tiempo | F(1,178)=3.49, p=.031, η²p=.019 |

## Cómo regenerar el archivo Excel

```bash
python3 crear_excel.py
```

Esto recalcula todos los estadísticos a partir de `datos.csv` y reescribe `Analisis_Estadistico_Completo.xlsx`. El script no requiere dependencias externas (usa solo `csv`, `math`, `zipfile`, `xml` de la biblioteca estándar de Python).

## Referencias

- Cohen, J. (1988). *Statistical Power Analysis for the Behavioral Sciences* (2nd ed.). Lawrence Erlbaum.
- Levene, H. (1960). Robust tests for equality of variances. In *Contributions to Probability and Statistics* (pp. 278–292). Stanford University Press.
- Shapiro, S. S., & Wilk, M. B. (1965). An analysis of variance test for normality (complete samples). *Biometrika, 52*(3/4), 591–611.
