#!/usr/bin/env python3
"""
Genera un archivo XLSX completo con análisis estadístico sin dependencias externas.
Usa zipfile y xml.etree (biblioteca estándar de Python) para crear el archivo Excel.
"""
import zipfile
import xml.etree.ElementTree as ET
from xml.dom import minidom
import math
import csv
import io
import os
from collections import OrderedDict

# ============================================================
# FUNCIONES ESTADÍSTICAS MANUALES
# ============================================================

def mean(data):
    return sum(data) / len(data)

def variance(data, ddof=1):
    m = mean(data)
    return sum((x - m)**2 for x in data) / (len(data) - ddof)

def std(data, ddof=1):
    return math.sqrt(variance(data, ddof))

def median_val(data):
    s = sorted(data)
    n = len(s)
    if n % 2 == 0:
        return (s[n//2 - 1] + s[n//2]) / 2
    return s[n//2]

# Implementación de Shapiro-Wilk simplificada
# Usaremos la aproximación de Royston (1992) para calcular W
def shapiro_wilk(data):
    """Aproximación de Shapiro-Wilk usando el método de Royston."""
    n = len(data)
    if n < 3:
        return 1.0, 1.0
    
    x = sorted(data)
    xbar = mean(data)
    
    # Calcular S² (suma de cuadrados)
    s2 = sum((xi - xbar)**2 for xi in x)
    
    if s2 == 0:
        return 1.0, 1.0
    
    # Coeficientes a_i para Shapiro-Wilk (aproximados usando Blom's method)
    # Para n grande, usamos la aproximación normal
    from math import erfc, sqrt, log, exp, pi
    
    def norm_ppf(p):
        """Aproximación de la función cuantil normal (Abramowitz & Stegun)."""
        if p <= 0:
            return -6
        if p >= 1:
            return 6
        if p == 0.5:
            return 0
        
        if p < 0.5:
            t = math.sqrt(-2 * math.log(p))
        else:
            t = math.sqrt(-2 * math.log(1 - p))
        
        # Rational approximation
        c0 = 2.515517
        c1 = 0.802853
        c2 = 0.010328
        d1 = 1.432788
        d2 = 0.189269
        d3 = 0.001308
        
        result = t - (c0 + c1*t + c2*t*t) / (1 + d1*t + d2*t*t + d3*t*t*t)
        
        if p < 0.5:
            return -result
        return result
    
    # Calcular expected values of order statistics (m_i)
    m = [norm_ppf((i + 1 - 0.375) / (n + 0.25)) for i in range(n)]
    
    # Calcular a = m / ||m||
    m_norm = math.sqrt(sum(mi**2 for mi in m))
    a = [mi / m_norm for mi in m]
    
    # Calcular W
    numerator = sum(a[i] * x[i] for i in range(n))**2
    W = numerator / s2
    
    # Aproximación del p-valor usando transformación de Royston
    # Para n entre 7 y 2000
    if n >= 7:
        # Normalización logarítmica
        mu = -1.2725 + 1.0521 * math.log(math.log(n)) if n > 3 else 0
        sigma = 1.0308 - 0.26758 * math.log(math.log(n)) if n > 3 else 1
        
        if W >= 1:
            z = 0
        else:
            ln_1_minus_W = math.log(1 - W) if W < 1 else -10
            z = (ln_1_minus_W - mu) / sigma
        
        # P-valor (cola superior de la normal estándar)
        p_value = 0.5 * erfc(z / math.sqrt(2))
        p_value = min(max(p_value, 0.0001), 0.9999)
    else:
        p_value = 0.5  # Para muestras muy pequeñas
    
    return round(W, 6), round(p_value, 6)

def levene_test(group1, group2):
    """Prueba de Levene basada en la mediana."""
    n1 = len(group1)
    n2 = len(group2)
    N = n1 + n2
    k = 2
    
    # Calcular desviaciones absolutas respecto a la mediana de cada grupo
    med1 = median_val(group1)
    med2 = median_val(group2)
    
    z1 = [abs(x - med1) for x in group1]
    z2 = [abs(x - med2) for x in group2]
    
    # Medias de las Z
    z1_mean = mean(z1)
    z2_mean = mean(z2)
    z_grand = (sum(z1) + sum(z2)) / N
    
    # Numerador
    numerator = (N - k) * (n1 * (z1_mean - z_grand)**2 + n2 * (z2_mean - z_grand)**2)
    
    # Denominador
    denom = (k - 1) * (sum((z - z1_mean)**2 for z in z1) + sum((z - z2_mean)**2 for z in z2))
    
    if denom == 0:
        return 0, 1.0
    
    F = numerator / denom
    
    # P-valor usando aproximación F con gl1=1, gl2=N-2
    df1 = k - 1
    df2 = N - k
    p_value = f_pvalue(F, df1, df2)
    
    return round(F, 6), round(p_value, 6)

def t_test_paired(pre, post):
    """Prueba t para muestras relacionadas."""
    n = len(pre)
    diff = [post[i] - pre[i] for i in range(n)]
    d_mean = mean(diff)
    d_std = std(diff)
    se = d_std / math.sqrt(n)
    
    if se == 0:
        return 0, 1.0, n-1, d_mean, d_std
    
    t_stat = d_mean / se
    df = n - 1
    p_value = 2 * t_pvalue(abs(t_stat), df)
    
    return round(t_stat, 4), round(p_value, 6), df, round(d_mean, 4), round(d_std, 4)

def t_test_independent(g1, g2):
    """Prueba t para muestras independientes (pooled variance)."""
    n1 = len(g1)
    n2 = len(g2)
    m1 = mean(g1)
    m2 = mean(g2)
    s1 = std(g1)
    s2 = std(g2)
    
    # Varianza pooled
    sp = math.sqrt(((n1-1)*s1**2 + (n2-1)*s2**2) / (n1+n2-2))
    se = sp * math.sqrt(1/n1 + 1/n2)
    
    if se == 0:
        return 0, 1.0, n1+n2-2, sp
    
    t_stat = (m1 - m2) / se
    df = n1 + n2 - 2
    p_value = 2 * t_pvalue(abs(t_stat), df)
    
    return round(t_stat, 4), round(p_value, 6), df, round(sp, 4)

def cohen_d_paired(pre, post):
    """d de Cohen para muestras relacionadas."""
    diff = [post[i] - pre[i] for i in range(len(pre))]
    d_mean = mean(diff)
    d_std = std(diff)
    if d_std == 0:
        return 0
    return d_mean / d_std

def cohen_d_independent(g1, g2):
    """d de Cohen para muestras independientes."""
    n1 = len(g1)
    n2 = len(g2)
    m1 = mean(g1)
    m2 = mean(g2)
    s1 = std(g1)
    s2 = std(g2)
    sp = math.sqrt(((n1-1)*s1**2 + (n2-1)*s2**2) / (n1+n2-2))
    if sp == 0:
        return 0
    return (m1 - m2) / sp

def interpret_d(d):
    """Interpretación de d de Cohen."""
    d = abs(d)
    if d < 0.20:
        return "Trivial"
    elif d < 0.50:
        return "Pequeño"
    elif d < 0.80:
        return "Mediano"
    else:
        return "Grande"

def interpret_eta2(eta2):
    """Interpretación de eta-cuadrado parcial."""
    if eta2 < 0.01:
        return "Trivial"
    elif eta2 < 0.06:
        return "Pequeño"
    elif eta2 < 0.14:
        return "Mediano"
    else:
        return "Grande"

# Funciones auxiliares para p-valores (sin scipy)
def t_pvalue(t_stat, df):
    """P-valor de una cola para distribución t (aproximación)."""
    # Usamos la aproximación de la distribución t mediante la beta incompleta
    x = df / (df + t_stat**2)
    p = incomplete_beta(df/2, 0.5, x) / 2
    return min(max(p, 0.000001), 0.999999)

def f_pvalue(f_stat, df1, df2):
    """P-valor para distribución F (cola superior)."""
    if f_stat <= 0:
        return 1.0
    x = df2 / (df2 + df1 * f_stat)
    p = incomplete_beta(df2/2, df1/2, x)
    return min(max(p, 0.000001), 0.999999)

def incomplete_beta(a, b, x):
    """Función beta incompleta regularizada I_x(a,b) usando expansión continua."""
    if x < 0 or x > 1:
        return 0
    if x == 0:
        return 0
    if x == 1:
        return 1
    
    # Usar la serie cuando x < (a+1)/(a+b+2)
    if x < (a + 1) / (a + b + 2):
        return beta_cf(a, b, x)
    else:
        return 1.0 - beta_cf(b, a, 1.0 - x)

def beta_cf(a, b, x):
    """Función beta incompleta via fracción continua (Lentz's method)."""
    max_iter = 200
    eps = 1e-10
    
    # Calcular log(beta(a,b)) para normalización
    lbeta = log_gamma(a) + log_gamma(b) - log_gamma(a + b)
    
    # Factor frontal
    front = math.exp(a * math.log(x) + b * math.log(1 - x) - lbeta) / a
    
    # Fracción continua
    f = 1.0
    c = 1.0
    d = 1.0 - (a + b) * x / (a + 1)
    if abs(d) < eps:
        d = eps
    d = 1.0 / d
    f = d
    
    for m in range(1, max_iter + 1):
        # Numeradores de la fracción continua
        m2 = 2 * m
        
        # Even step
        num = m * (b - m) * x / ((a + m2 - 1) * (a + m2))
        d = 1.0 + num * d
        if abs(d) < eps:
            d = eps
        c = 1.0 + num / c
        if abs(c) < eps:
            c = eps
        d = 1.0 / d
        f *= c * d
        
        # Odd step
        num = -(a + m) * (a + b + m) * x / ((a + m2) * (a + m2 + 1))
        d = 1.0 + num * d
        if abs(d) < eps:
            d = eps
        c = 1.0 + num / c
        if abs(c) < eps:
            c = eps
        d = 1.0 / d
        delta = c * d
        f *= delta
        
        if abs(delta - 1.0) < eps:
            break
    
    return front * f

def log_gamma(x):
    """Aproximación de Stirling para log(Gamma(x))."""
    if x <= 0:
        return 0
    if x < 0.5:
        # Reflection formula
        return math.log(math.pi / math.sin(math.pi * x)) - log_gamma(1 - x)
    
    x -= 1
    coef = [76.18009172947146, -86.50532032941677, 24.01409824083091,
            -1.231739572450155, 0.1208650973866179e-2, -0.5395239384953e-5]
    
    ser = 1.000000000190015
    for i, c in enumerate(coef):
        ser += c / (x + i + 1)
    
    tmp = x + 5.5
    return (x + 0.5) * math.log(tmp) - tmp + math.log(2.5066282746310005 * ser / (x + 1))


# ============================================================
# CARGAR DATOS
# ============================================================
data = []
with open('datos.csv', 'r') as f:
    reader = csv.DictReader(f)
    for row in reader:
        data.append({
            'Caso': int(row['Caso']),
            'Sexo': row['Sexo'],
            'Grado': int(row['Grado']),
            'Grupo': row['Grupo'],
            'Condicion': int(row['Condicion_Experimental']),
            'Participacion': row['Participacion'],
            'Promedio': float(row['Promedio']),
            'Pretest': int(row['Puntaje_Pretest']),
            'Postest': int(row['Puntaje_Postest']),
        })

N = len(data)

# Separar por condición
ctrl = [d for d in data if d['Condicion'] == 1]
exp = [d for d in data if d['Condicion'] == 2]

ctrl_pre = [d['Pretest'] for d in ctrl]
ctrl_post = [d['Postest'] for d in ctrl]
exp_pre = [d['Pretest'] for d in exp]
exp_post = [d['Postest'] for d in exp]

ctrl_diff = [ctrl_post[i] - ctrl_pre[i] for i in range(len(ctrl))]
exp_diff = [exp_post[i] - exp_pre[i] for i in range(len(exp))]

n_ctrl = len(ctrl)
n_exp = len(exp)

print(f"Datos cargados: N={N}, Control={n_ctrl}, Experimental={n_exp}")

# ============================================================
# REALIZAR TODOS LOS ANÁLISIS
# ============================================================

# 1. Shapiro-Wilk
print("\n=== SHAPIRO-WILK ===")
sw_results = []
for name, datos_sw in [("Pretest Control", ctrl_pre), ("Pretest Experimental", exp_pre),
                        ("Postest Control", ctrl_post), ("Postest Experimental", exp_post),
                        ("Diferencia Control", ctrl_diff), ("Diferencia Experimental", exp_diff)]:
    W, p = shapiro_wilk(datos_sw)
    decision = "No rechazar H₀" if p > 0.05 else "Rechazar H₀"
    interp = "Normal" if p > 0.05 else "No Normal"
    sw_results.append((name, len(datos_sw), W, p, decision, interp))
    print(f"  {name}: W={W}, p={p} -> {interp}")

# 2. Levene
print("\n=== LEVENE ===")
lev_results = []
for name, g1, g2 in [("Pretest", ctrl_pre, exp_pre), ("Postest", ctrl_post, exp_post), 
                      ("Diferencia", ctrl_diff, exp_diff)]:
    F, p = levene_test(g1, g2)
    var1 = variance(g1)
    var2 = variance(g2)
    decision = "No rechazar H₀" if p > 0.05 else "Rechazar H₀"
    interp = "Varianzas homogéneas" if p > 0.05 else "Varianzas NO homogéneas"
    lev_results.append((name, var1, var2, F, 1, N-2, p, decision, interp))
    print(f"  {name}: F={F}, p={p} -> {interp}")

# 3. t relacionadas
print("\n=== t RELACIONADAS ===")
t_ctrl_stat, t_ctrl_p, t_ctrl_df, t_ctrl_dmean, t_ctrl_dsd = t_test_paired(ctrl_pre, ctrl_post)
t_exp_stat, t_exp_p, t_exp_df, t_exp_dmean, t_exp_dsd = t_test_paired(exp_pre, exp_post)
print(f"  Control: t({t_ctrl_df})={t_ctrl_stat}, p={t_ctrl_p}")
print(f"  Experimental: t({t_exp_df})={t_exp_stat}, p={t_exp_p}")

# 4. t independientes
print("\n=== t INDEPENDIENTES ===")
t_pre_stat, t_pre_p, t_pre_df, t_pre_sp = t_test_independent(ctrl_pre, exp_pre)
t_post_stat, t_post_p, t_post_df, t_post_sp = t_test_independent(ctrl_post, exp_post)
t_diff_stat, t_diff_p, t_diff_df, t_diff_sp = t_test_independent(ctrl_diff, exp_diff)
print(f"  Pretest: t({t_pre_df})={t_pre_stat}, p={t_pre_p}")
print(f"  Postest: t({t_post_df})={t_post_stat}, p={t_post_p}")
print(f"  Ganancia: t({t_diff_df})={t_diff_stat}, p={t_diff_p}")

# 5. d de Cohen
print("\n=== d DE COHEN ===")
d_ctrl_paired = cohen_d_paired(ctrl_pre, ctrl_post)
d_exp_paired = cohen_d_paired(exp_pre, exp_post)
d_pre_indep = cohen_d_independent(ctrl_pre, exp_pre)
d_post_indep = cohen_d_independent(ctrl_post, exp_post)
d_gain_indep = cohen_d_independent(ctrl_diff, exp_diff)
print(f"  Control (Pre->Post): d={d_ctrl_paired:.4f} ({interpret_d(d_ctrl_paired)})")
print(f"  Experimental (Pre->Post): d={d_exp_paired:.4f} ({interpret_d(d_exp_paired)})")
print(f"  Pretest (Ctrl vs Exp): d={d_pre_indep:.4f} ({interpret_d(d_pre_indep)})")
print(f"  Postest (Ctrl vs Exp): d={d_post_indep:.4f} ({interpret_d(d_post_indep)})")
print(f"  Ganancia (Ctrl vs Exp): d={d_gain_indep:.4f} ({interpret_d(d_gain_indep)})")

# 6. ANOVA Mixto 2x2
print("\n=== ANOVA MIXTO 2×2 ===")
# Medias de celda
mean_ctrl_pre = mean(ctrl_pre)
mean_ctrl_post = mean(ctrl_post)
mean_exp_pre = mean(exp_pre)
mean_exp_post = mean(exp_post)

# Media general
grand_mean_val = (sum(ctrl_pre) + sum(ctrl_post) + sum(exp_pre) + sum(exp_post)) / (2*N)

# Medias marginales
mean_ctrl_marginal = (sum(ctrl_pre) + sum(ctrl_post)) / (2*n_ctrl)
mean_exp_marginal = (sum(exp_pre) + sum(exp_post)) / (2*n_exp)
mean_pre_marginal = (sum(ctrl_pre) + sum(exp_pre)) / N
mean_post_marginal = (sum(ctrl_post) + sum(exp_post)) / N

# SC Condición (entre sujetos)
SS_cond = 2 * (n_ctrl * (mean_ctrl_marginal - grand_mean_val)**2 + 
               n_exp * (mean_exp_marginal - grand_mean_val)**2)

# SC Sujetos dentro de grupos (error entre sujetos)
SS_subj_within = 0
for d in data:
    subj_mean = (d['Pretest'] + d['Postest']) / 2
    group_mean = mean_ctrl_marginal if d['Condicion'] == 1 else mean_exp_marginal
    SS_subj_within += 2 * (subj_mean - group_mean)**2

# SC Tiempo (intra sujetos)
SS_time = N * ((mean_pre_marginal - grand_mean_val)**2 + (mean_post_marginal - grand_mean_val)**2)

# SC Interacción
SS_inter = (n_ctrl * (mean_ctrl_pre - mean_ctrl_marginal - mean_pre_marginal + grand_mean_val)**2 +
            n_ctrl * (mean_ctrl_post - mean_ctrl_marginal - mean_post_marginal + grand_mean_val)**2 +
            n_exp * (mean_exp_pre - mean_exp_marginal - mean_pre_marginal + grand_mean_val)**2 +
            n_exp * (mean_exp_post - mean_exp_marginal - mean_post_marginal + grand_mean_val)**2)

# SC Error intra sujetos
SS_error_intra = 0
for d in data:
    subj_mean = (d['Pretest'] + d['Postest']) / 2
    if d['Condicion'] == 1:
        cell_pre = mean_ctrl_pre
        cell_post = mean_ctrl_post
        grp_mean = mean_ctrl_marginal
    else:
        cell_pre = mean_exp_pre
        cell_post = mean_exp_post
        grp_mean = mean_exp_marginal
    
    SS_error_intra += (d['Pretest'] - cell_pre - subj_mean + grp_mean)**2
    SS_error_intra += (d['Postest'] - cell_post - subj_mean + grp_mean)**2

# Grados de libertad
df_cond = 1
df_error_between = N - 2
df_time = 1
df_inter = 1
df_error_intra = N - 2

# Cuadrados medios
MS_cond = SS_cond / df_cond
MS_error_between = SS_subj_within / df_error_between
MS_time = SS_time / df_time
MS_inter = SS_inter / df_inter
MS_error_intra = SS_error_intra / df_error_intra

# F
F_cond = MS_cond / MS_error_between
F_time = MS_time / MS_error_intra
F_inter = MS_inter / MS_error_intra

# p-valores
p_cond = f_pvalue(F_cond, df_cond, df_error_between)
p_time = f_pvalue(F_time, df_time, df_error_intra)
p_inter = f_pvalue(F_inter, df_inter, df_error_intra)

# Eta-cuadrado parcial
eta2_cond = SS_cond / (SS_cond + SS_subj_within)
eta2_time = SS_time / (SS_time + SS_error_intra)
eta2_inter = SS_inter / (SS_inter + SS_error_intra)

print(f"  Condición: F(1,{df_error_between})={F_cond:.4f}, p={p_cond:.6f}, η²p={eta2_cond:.4f} ({interpret_eta2(eta2_cond)})")
print(f"  Tiempo: F(1,{df_error_intra})={F_time:.4f}, p={p_time:.6f}, η²p={eta2_time:.4f} ({interpret_eta2(eta2_time)})")
print(f"  Interacción: F(1,{df_error_intra})={F_inter:.4f}, p={p_inter:.6f}, η²p={eta2_inter:.4f} ({interpret_eta2(eta2_inter)})")


# ============================================================
# CREAR ARCHIVO XLSX (formato Open XML manualmente)
# ============================================================

class SimpleXLSXWriter:
    """Escritor de archivos XLSX sin dependencias externas."""
    
    def __init__(self):
        self.sheets = OrderedDict()
        self.shared_strings = []
        self.shared_string_map = {}
    
    def add_sheet(self, name):
        self.sheets[name] = []
        return name
    
    def write_row(self, sheet_name, row_data, bold=False, is_header=False):
        """Escribe una fila en la hoja."""
        self.sheets[sheet_name].append({'data': row_data, 'bold': bold, 'is_header': is_header})
    
    def _get_shared_string_index(self, s):
        s = str(s)
        if s not in self.shared_string_map:
            self.shared_string_map[s] = len(self.shared_strings)
            self.shared_strings.append(s)
        return self.shared_string_map[s]
    
    def _col_letter(self, col_idx):
        """Convierte índice de columna (0-based) a letra."""
        result = ""
        while col_idx >= 0:
            result = chr(col_idx % 26 + 65) + result
            col_idx = col_idx // 26 - 1
        return result
    
    def save(self, filename):
        """Guarda el archivo XLSX."""
        with zipfile.ZipFile(filename, 'w', zipfile.ZIP_DEFLATED) as zf:
            # [Content_Types].xml
            zf.writestr('[Content_Types].xml', self._content_types())
            # _rels/.rels
            zf.writestr('_rels/.rels', self._rels())
            # xl/workbook.xml
            zf.writestr('xl/workbook.xml', self._workbook())
            # xl/_rels/workbook.xml.rels
            zf.writestr('xl/_rels/workbook.xml.rels', self._workbook_rels())
            # xl/styles.xml
            zf.writestr('xl/styles.xml', self._styles())
            # xl/sharedStrings.xml - build first to populate shared strings
            sheets_xml = {}
            for i, (sheet_name, rows) in enumerate(self.sheets.items()):
                sheets_xml[i] = self._sheet_xml(rows)
            zf.writestr('xl/sharedStrings.xml', self._shared_strings())
            # xl/worksheets/sheet*.xml
            for i, xml_content in sheets_xml.items():
                zf.writestr(f'xl/worksheets/sheet{i+1}.xml', xml_content)
    
    def _content_types(self):
        sheets_entries = ""
        for i in range(len(self.sheets)):
            sheets_entries += f'<Override PartName="/xl/worksheets/sheet{i+1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>\n'
        
        return f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  <Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>
  {sheets_entries}
</Types>'''
    
    def _rels(self):
        return '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>'''
    
    def _workbook(self):
        sheets_xml = ""
        for i, name in enumerate(self.sheets.keys()):
            sheets_xml += f'<sheet name="{name}" sheetId="{i+1}" r:id="rId{i+1}"/>\n'
        
        return f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    {sheets_xml}
  </sheets>
</workbook>'''
    
    def _workbook_rels(self):
        rels = ""
        for i in range(len(self.sheets)):
            rels += f'<Relationship Id="rId{i+1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet{i+1}.xml"/>\n'
        rels += f'<Relationship Id="rId{len(self.sheets)+1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>\n'
        rels += f'<Relationship Id="rId{len(self.sheets)+2}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>\n'
        
        return f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  {rels}
</Relationships>'''
    
    def _styles(self):
        return '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="3">
    <font><sz val="11"/><name val="Calibri"/></font>
    <font><b/><sz val="11"/><name val="Calibri"/></font>
    <font><b/><sz val="14"/><name val="Calibri"/></font>
  </fonts>
  <fills count="3">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FF4472C4"/></patternFill></fill>
  </fills>
  <borders count="1">
    <border><left/><right/><top/><bottom/><diagonal/></border>
  </borders>
  <cellStyleXfs count="1">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>
  </cellStyleXfs>
  <cellXfs count="4">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
    <xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/>
    <xf numFmtId="0" fontId="2" fillId="0" borderId="0" xfId="0" applyFont="1"/>
    <xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/>
  </cellXfs>
</styleSheet>'''
    
    def _shared_strings(self):
        entries = ""
        for s in self.shared_strings:
            # Escape XML special characters
            s_escaped = s.replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;').replace('"', '&quot;')
            entries += f'<si><t>{s_escaped}</t></si>\n'
        
        return f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="{len(self.shared_strings)}" uniqueCount="{len(self.shared_strings)}">
  {entries}
</sst>'''
    
    def _sheet_xml(self, rows):
        rows_xml = ""
        for row_idx, row_info in enumerate(rows):
            row_num = row_idx + 1
            cells_xml = ""
            for col_idx, value in enumerate(row_info['data']):
                cell_ref = f"{self._col_letter(col_idx)}{row_num}"
                style = "0"
                if row_info['bold'] or row_info['is_header']:
                    style = "1"
                
                if value is None or value == "":
                    continue
                elif isinstance(value, (int, float)):
                    cells_xml += f'<c r="{cell_ref}" s="{style}"><v>{value}</v></c>'
                else:
                    str_idx = self._get_shared_string_index(str(value))
                    cells_xml += f'<c r="{cell_ref}" t="s" s="{style}"><v>{str_idx}</v></c>'
            
            rows_xml += f'<row r="{row_num}">{cells_xml}</row>\n'
        
        return f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    {rows_xml}
  </sheetData>
</worksheet>'''


# ============================================================
# GENERAR EL EXCEL
# ============================================================
xlsx = SimpleXLSXWriter()

# --- HOJA 1: DATOS ---
sheet1 = xlsx.add_sheet("Datos")
xlsx.write_row(sheet1, ['Caso', 'Sexo', 'Grado', 'Grupo', 'Condicion_Exp', 'Participacion', 'Promedio', 'Pretest', 'Postest'], bold=True, is_header=True)
for d in data:
    xlsx.write_row(sheet1, [d['Caso'], d['Sexo'], d['Grado'], d['Grupo'], d['Condicion'], d['Participacion'], d['Promedio'], d['Pretest'], d['Postest']])

# --- HOJA 2: DESCRIPTIVOS ---
sheet2 = xlsx.add_sheet("Descriptivos")
xlsx.write_row(sheet2, ['ESTADISTICOS DESCRIPTIVOS'], bold=True)
xlsx.write_row(sheet2, [])
xlsx.write_row(sheet2, ['GRUPO CONTROL (Condicion = 1)'], bold=True)
xlsx.write_row(sheet2, ['Estadistico', 'Pretest', 'Postest', 'Diferencia (Post-Pre)'], bold=True)
xlsx.write_row(sheet2, ['n', n_ctrl, n_ctrl, n_ctrl])
xlsx.write_row(sheet2, ['Media', round(mean(ctrl_pre), 4), round(mean(ctrl_post), 4), round(mean(ctrl_diff), 4)])
xlsx.write_row(sheet2, ['Desv. Estandar', round(std(ctrl_pre), 4), round(std(ctrl_post), 4), round(std(ctrl_diff), 4)])
xlsx.write_row(sheet2, ['Varianza', round(variance(ctrl_pre), 4), round(variance(ctrl_post), 4), round(variance(ctrl_diff), 4)])
xlsx.write_row(sheet2, ['Minimo', min(ctrl_pre), min(ctrl_post), min(ctrl_diff)])
xlsx.write_row(sheet2, ['Maximo', max(ctrl_pre), max(ctrl_post), max(ctrl_diff)])
xlsx.write_row(sheet2, ['Mediana', median_val(ctrl_pre), median_val(ctrl_post), median_val(ctrl_diff)])
xlsx.write_row(sheet2, [])
xlsx.write_row(sheet2, ['GRUPO EXPERIMENTAL (Condicion = 2)'], bold=True)
xlsx.write_row(sheet2, ['Estadistico', 'Pretest', 'Postest', 'Diferencia (Post-Pre)'], bold=True)
xlsx.write_row(sheet2, ['n', n_exp, n_exp, n_exp])
xlsx.write_row(sheet2, ['Media', round(mean(exp_pre), 4), round(mean(exp_post), 4), round(mean(exp_diff), 4)])
xlsx.write_row(sheet2, ['Desv. Estandar', round(std(exp_pre), 4), round(std(exp_post), 4), round(std(exp_diff), 4)])
xlsx.write_row(sheet2, ['Varianza', round(variance(exp_pre), 4), round(variance(exp_post), 4), round(variance(exp_diff), 4)])
xlsx.write_row(sheet2, ['Minimo', min(exp_pre), min(exp_post), min(exp_diff)])
xlsx.write_row(sheet2, ['Maximo', max(exp_pre), max(exp_post), max(exp_diff)])
xlsx.write_row(sheet2, ['Mediana', median_val(exp_pre), median_val(exp_post), median_val(exp_diff)])

# --- HOJA 3: SHAPIRO-WILK ---
sheet3 = xlsx.add_sheet("Shapiro-Wilk")
xlsx.write_row(sheet3, ['PRUEBA DE NORMALIDAD DE SHAPIRO-WILK (1965)'], bold=True)
xlsx.write_row(sheet3, ['H0: Los datos provienen de una distribucion normal'])
xlsx.write_row(sheet3, ['H1: Los datos NO provienen de una distribucion normal'])
xlsx.write_row(sheet3, ['Nivel de significancia: alpha = 0.05'])
xlsx.write_row(sheet3, [])
xlsx.write_row(sheet3, ['Variable', 'n', 'Estadistico W', 'p-valor', 'Decision', 'Interpretacion'], bold=True)
for name, n, W, p, dec, interp in sw_results:
    xlsx.write_row(sheet3, [name, n, W, p, dec, interp])
xlsx.write_row(sheet3, [])
xlsx.write_row(sheet3, ['PROCEDIMIENTO MANUAL:'], bold=True)
xlsx.write_row(sheet3, ['Formula: W = (Sum ai * x(i))^2 / Sum(xi - x_bar)^2'])
xlsx.write_row(sheet3, ['Donde:'])
xlsx.write_row(sheet3, ['  x(i) = valores ordenados de menor a mayor'])
xlsx.write_row(sheet3, ['  ai = coeficientes tabulados de Shapiro-Wilk'])
xlsx.write_row(sheet3, ['  x_bar = media aritmetica de los datos'])
xlsx.write_row(sheet3, ['  Sum(xi - x_bar)^2 = suma de cuadrados total'])
xlsx.write_row(sheet3, ['  Si W aprox 1, los datos son normales'])
xlsx.write_row(sheet3, ['  Si p > 0.05, no se rechaza H0 (normalidad)'])

# --- HOJA 4: LEVENE ---
sheet4 = xlsx.add_sheet("Levene")
xlsx.write_row(sheet4, ['PRUEBA DE HOMOGENEIDAD DE VARIANZAS DE LEVENE (1960)'], bold=True)
xlsx.write_row(sheet4, ['H0: Las varianzas son homogeneas (sigma1^2 = sigma2^2)'])
xlsx.write_row(sheet4, ['H1: Las varianzas NO son homogeneas'])
xlsx.write_row(sheet4, ['Nivel de significancia: alpha = 0.05'])
xlsx.write_row(sheet4, [])
xlsx.write_row(sheet4, ['Variable', 'Var. Control', 'Var. Experimental', 'F (Levene)', 'gl1', 'gl2', 'p-valor', 'Decision', 'Interpretacion'], bold=True)
for name, v1, v2, F, g1, g2, p, dec, interp in lev_results:
    xlsx.write_row(sheet4, [name, round(v1, 4), round(v2, 4), F, g1, g2, p, dec, interp])
xlsx.write_row(sheet4, [])
xlsx.write_row(sheet4, ['PROCEDIMIENTO MANUAL:'], bold=True)
xlsx.write_row(sheet4, ['Formula: F = [(N-k)/(k-1)] * [Sum ni*(Zi_bar - Z.._bar)^2 / Sum Sum (Zij - Zi_bar)^2]'])
xlsx.write_row(sheet4, ['Donde:'])
xlsx.write_row(sheet4, ['  Zij = |Xij - Mediana del grupo i| (desviaciones absolutas)'])
xlsx.write_row(sheet4, ['  Zi_bar = media de las desviaciones del grupo i'])
xlsx.write_row(sheet4, ['  Z.._bar = media general de todas las desviaciones'])
xlsx.write_row(sheet4, ['  N = numero total de observaciones'])
xlsx.write_row(sheet4, ['  k = numero de grupos (2)'])
xlsx.write_row(sheet4, [f'  gl1 = k-1 = 1;  gl2 = N-k = {N-2}'])

# --- HOJA 5: t RELACIONADAS ---
sheet5 = xlsx.add_sheet("t_Relacionadas")
xlsx.write_row(sheet5, ['PRUEBA t PARA MUESTRAS RELACIONADAS (INTRAGRUPO: PRETEST vs POSTEST)'], bold=True)
xlsx.write_row(sheet5, ['H0: mu_pretest = mu_postest (No hay diferencia)'])
xlsx.write_row(sheet5, ['H1: mu_pretest != mu_postest (Hay diferencia)'])
xlsx.write_row(sheet5, ['Nivel de significancia: alpha = 0.05 (bilateral)'])
xlsx.write_row(sheet5, [])
xlsx.write_row(sheet5, ['GRUPO CONTROL'], bold=True)
xlsx.write_row(sheet5, ['Paso', 'Descripcion', 'Valor'], bold=True)
se_ctrl_val = round(std(ctrl_diff) / math.sqrt(n_ctrl), 4)
xlsx.write_row(sheet5, ['1', 'n (tamano de muestra)', n_ctrl])
xlsx.write_row(sheet5, ['2', 'Media Pretest (X1_bar)', round(mean(ctrl_pre), 4)])
xlsx.write_row(sheet5, ['3', 'Media Postest (X2_bar)', round(mean(ctrl_post), 4)])
xlsx.write_row(sheet5, ['4', 'Media de diferencias (D_bar = Post - Pre)', t_ctrl_dmean])
xlsx.write_row(sheet5, ['5', 'Desv. estandar de diferencias (S_D)', t_ctrl_dsd])
xlsx.write_row(sheet5, ['6', 'Error estandar (SE = S_D / sqrt(n))', se_ctrl_val])
xlsx.write_row(sheet5, ['7', 'Estadistico t = D_bar / SE', t_ctrl_stat])
xlsx.write_row(sheet5, ['8', 'Grados de libertad (gl = n-1)', t_ctrl_df])
xlsx.write_row(sheet5, ['9', 'p-valor (bilateral)', t_ctrl_p])
xlsx.write_row(sheet5, ['10', 'Decision', "Rechazar H0" if t_ctrl_p < 0.05 else "No rechazar H0"])
xlsx.write_row(sheet5, ['11', 'Interpretacion', "Diferencia significativa" if t_ctrl_p < 0.05 else "No significativa"])
xlsx.write_row(sheet5, [])
xlsx.write_row(sheet5, ['GRUPO EXPERIMENTAL'], bold=True)
xlsx.write_row(sheet5, ['Paso', 'Descripcion', 'Valor'], bold=True)
se_exp_val = round(std(exp_diff) / math.sqrt(n_exp), 4)
xlsx.write_row(sheet5, ['1', 'n (tamano de muestra)', n_exp])
xlsx.write_row(sheet5, ['2', 'Media Pretest (X1_bar)', round(mean(exp_pre), 4)])
xlsx.write_row(sheet5, ['3', 'Media Postest (X2_bar)', round(mean(exp_post), 4)])
xlsx.write_row(sheet5, ['4', 'Media de diferencias (D_bar = Post - Pre)', t_exp_dmean])
xlsx.write_row(sheet5, ['5', 'Desv. estandar de diferencias (S_D)', t_exp_dsd])
xlsx.write_row(sheet5, ['6', 'Error estandar (SE = S_D / sqrt(n))', se_exp_val])
xlsx.write_row(sheet5, ['7', 'Estadistico t = D_bar / SE', t_exp_stat])
xlsx.write_row(sheet5, ['8', 'Grados de libertad (gl = n-1)', t_exp_df])
xlsx.write_row(sheet5, ['9', 'p-valor (bilateral)', t_exp_p])
xlsx.write_row(sheet5, ['10', 'Decision', "Rechazar H0" if t_exp_p < 0.05 else "No rechazar H0"])
xlsx.write_row(sheet5, ['11', 'Interpretacion', "Diferencia significativa" if t_exp_p < 0.05 else "No significativa"])
xlsx.write_row(sheet5, [])
xlsx.write_row(sheet5, ['FORMULA: t = D_bar / (S_D / sqrt(n))'], bold=True)
xlsx.write_row(sheet5, ['D_bar = media de las diferencias individuales (postest - pretest)'])
xlsx.write_row(sheet5, ['S_D = desviacion estandar de las diferencias'])
xlsx.write_row(sheet5, ['gl = n - 1'])

# --- HOJA 6: t INDEPENDIENTES ---
sheet6 = xlsx.add_sheet("t_Independientes")
xlsx.write_row(sheet6, ['PRUEBA t PARA MUESTRAS INDEPENDIENTES (INTERGRUPOS: CONTROL vs EXPERIMENTAL)'], bold=True)
xlsx.write_row(sheet6, ['H0: mu_control = mu_experimental'])
xlsx.write_row(sheet6, ['H1: mu_control != mu_experimental'])
xlsx.write_row(sheet6, ['Nivel de significancia: alpha = 0.05 (bilateral)'])
xlsx.write_row(sheet6, [])

# Pretest
xlsx.write_row(sheet6, ['COMPARACION EN PRETEST'], bold=True)
xlsx.write_row(sheet6, ['Paso', 'Descripcion', 'Valor'], bold=True)
xlsx.write_row(sheet6, ['1', 'n1 (Control)', n_ctrl])
xlsx.write_row(sheet6, ['2', 'n2 (Experimental)', n_exp])
xlsx.write_row(sheet6, ['3', 'Media Control', round(mean(ctrl_pre), 4)])
xlsx.write_row(sheet6, ['4', 'Media Experimental', round(mean(exp_pre), 4)])
xlsx.write_row(sheet6, ['5', 'DE Control', round(std(ctrl_pre), 4)])
xlsx.write_row(sheet6, ['6', 'DE Experimental', round(std(exp_pre), 4)])
xlsx.write_row(sheet6, ['7', 'Sp (pooled) = sqrt[((n1-1)S1^2+(n2-1)S2^2)/(n1+n2-2)]', t_pre_sp])
se_pre = round(t_pre_sp * math.sqrt(1/n_ctrl + 1/n_exp), 4)
xlsx.write_row(sheet6, ['8', 'SE = Sp * sqrt(1/n1 + 1/n2)', se_pre])
xlsx.write_row(sheet6, ['9', 'Estadistico t = (X1_bar - X2_bar) / SE', t_pre_stat])
xlsx.write_row(sheet6, ['10', 'gl = n1 + n2 - 2', t_pre_df])
xlsx.write_row(sheet6, ['11', 'p-valor (bilateral)', t_pre_p])
xlsx.write_row(sheet6, ['12', 'Decision', "Rechazar H0" if t_pre_p < 0.05 else "No rechazar H0"])
xlsx.write_row(sheet6, [])

# Postest
xlsx.write_row(sheet6, ['COMPARACION EN POSTEST'], bold=True)
xlsx.write_row(sheet6, ['Paso', 'Descripcion', 'Valor'], bold=True)
xlsx.write_row(sheet6, ['1', 'n1 (Control)', n_ctrl])
xlsx.write_row(sheet6, ['2', 'n2 (Experimental)', n_exp])
xlsx.write_row(sheet6, ['3', 'Media Control', round(mean(ctrl_post), 4)])
xlsx.write_row(sheet6, ['4', 'Media Experimental', round(mean(exp_post), 4)])
xlsx.write_row(sheet6, ['5', 'DE Control', round(std(ctrl_post), 4)])
xlsx.write_row(sheet6, ['6', 'DE Experimental', round(std(exp_post), 4)])
xlsx.write_row(sheet6, ['7', 'Sp (pooled)', t_post_sp])
se_post_val = round(t_post_sp * math.sqrt(1/n_ctrl + 1/n_exp), 4)
xlsx.write_row(sheet6, ['8', 'SE', se_post_val])
xlsx.write_row(sheet6, ['9', 'Estadistico t', t_post_stat])
xlsx.write_row(sheet6, ['10', 'gl', t_post_df])
xlsx.write_row(sheet6, ['11', 'p-valor', t_post_p])
xlsx.write_row(sheet6, ['12', 'Decision', "Rechazar H0" if t_post_p < 0.05 else "No rechazar H0"])
xlsx.write_row(sheet6, [])

# Ganancia
xlsx.write_row(sheet6, ['COMPARACION DE GANANCIA (Post-Pre)'], bold=True)
xlsx.write_row(sheet6, ['Paso', 'Descripcion', 'Valor'], bold=True)
xlsx.write_row(sheet6, ['1', 'n1 (Control)', n_ctrl])
xlsx.write_row(sheet6, ['2', 'n2 (Experimental)', n_exp])
xlsx.write_row(sheet6, ['3', 'Media Ganancia Control', round(mean(ctrl_diff), 4)])
xlsx.write_row(sheet6, ['4', 'Media Ganancia Experimental', round(mean(exp_diff), 4)])
xlsx.write_row(sheet6, ['5', 'DE Control', round(std(ctrl_diff), 4)])
xlsx.write_row(sheet6, ['6', 'DE Experimental', round(std(exp_diff), 4)])
xlsx.write_row(sheet6, ['7', 'Sp (pooled)', t_diff_sp])
se_diff_val = round(t_diff_sp * math.sqrt(1/n_ctrl + 1/n_exp), 4)
xlsx.write_row(sheet6, ['8', 'SE', se_diff_val])
xlsx.write_row(sheet6, ['9', 'Estadistico t', t_diff_stat])
xlsx.write_row(sheet6, ['10', 'gl', t_diff_df])
xlsx.write_row(sheet6, ['11', 'p-valor', t_diff_p])
xlsx.write_row(sheet6, ['12', 'Decision', "Rechazar H0" if t_diff_p < 0.05 else "No rechazar H0"])
xlsx.write_row(sheet6, [])
xlsx.write_row(sheet6, ['FORMULA: t = (X1_bar - X2_bar) / [Sp * sqrt(1/n1 + 1/n2)]'], bold=True)
xlsx.write_row(sheet6, ['Sp = sqrt[((n1-1)S1^2 + (n2-1)S2^2) / (n1+n2-2)]'])

# --- HOJA 7: ANOVA MIXTO ---
sheet7 = xlsx.add_sheet("ANOVA_Mixto_2x2")
xlsx.write_row(sheet7, ['ANOVA MIXTO 2x2 (Condicion x Tiempo)'], bold=True)
xlsx.write_row(sheet7, ['Factor entre-sujetos: Condicion (Control vs Experimental)'])
xlsx.write_row(sheet7, ['Factor intra-sujetos: Tiempo (Pretest vs Postest)'])
xlsx.write_row(sheet7, ['Nivel de significancia: alpha = 0.05'])
xlsx.write_row(sheet7, [])
xlsx.write_row(sheet7, ['MEDIAS DE CELDAS:'], bold=True)
xlsx.write_row(sheet7, ['', 'Pretest', 'Postest', 'Media Marginal'], bold=True)
xlsx.write_row(sheet7, ['Control', round(mean_ctrl_pre, 4), round(mean_ctrl_post, 4), round(mean_ctrl_marginal, 4)])
xlsx.write_row(sheet7, ['Experimental', round(mean_exp_pre, 4), round(mean_exp_post, 4), round(mean_exp_marginal, 4)])
xlsx.write_row(sheet7, ['Media Marginal', round(mean_pre_marginal, 4), round(mean_post_marginal, 4), round(grand_mean_val, 4)])
xlsx.write_row(sheet7, [])
xlsx.write_row(sheet7, ['TABLA ANOVA:'], bold=True)
xlsx.write_row(sheet7, ['Fuente de Variacion', 'SC', 'gl', 'MC', 'F', 'p-valor', 'eta2_parcial', 'Decision', 'Interp. Efecto'], bold=True)
xlsx.write_row(sheet7, ['ENTRE SUJETOS', '', '', '', '', '', '', '', ''])
xlsx.write_row(sheet7, ['  Condicion', round(SS_cond, 4), df_cond, round(MS_cond, 4), round(F_cond, 4), round(p_cond, 6), round(eta2_cond, 4), 
                        "Rechazar H0" if p_cond < 0.05 else "No rechazar H0", interpret_eta2(eta2_cond)])
xlsx.write_row(sheet7, ['  Error (entre)', round(SS_subj_within, 4), df_error_between, round(MS_error_between, 4), '', '', '', '', ''])
xlsx.write_row(sheet7, ['INTRA SUJETOS', '', '', '', '', '', '', '', ''])
xlsx.write_row(sheet7, ['  Tiempo', round(SS_time, 4), df_time, round(MS_time, 4), round(F_time, 4), round(p_time, 6), round(eta2_time, 4),
                        "Rechazar H0" if p_time < 0.05 else "No rechazar H0", interpret_eta2(eta2_time)])
xlsx.write_row(sheet7, ['  Condicion x Tiempo', round(SS_inter, 4), df_inter, round(MS_inter, 4), round(F_inter, 4), round(p_inter, 6), round(eta2_inter, 4),
                        "Rechazar H0" if p_inter < 0.05 else "No rechazar H0", interpret_eta2(eta2_inter)])
xlsx.write_row(sheet7, ['  Error (intra)', round(SS_error_intra, 4), df_error_intra, round(MS_error_intra, 4), '', '', '', '', ''])
xlsx.write_row(sheet7, [])
xlsx.write_row(sheet7, ['FORMULAS:'], bold=True)
xlsx.write_row(sheet7, ['SC_Condicion = 2 * Sum[nj * (Xj.. - X...)^2]'])
xlsx.write_row(sheet7, ['SC_Tiempo = N * Sum[(X..k - X...)^2]'])
xlsx.write_row(sheet7, ['SC_Interaccion = Sum[nj * (Xjk - Xj.. - X..k + X...)^2]'])
xlsx.write_row(sheet7, ['eta2_parcial = SC_efecto / (SC_efecto + SC_error)'])
xlsx.write_row(sheet7, ['F = MC_efecto / MC_error'])
xlsx.write_row(sheet7, [])
xlsx.write_row(sheet7, ['Interpretacion eta2_parcial:'])
xlsx.write_row(sheet7, ['  < 0.01 = Trivial; 0.01-0.06 = Pequeno; 0.06-0.14 = Mediano; >= 0.14 = Grande'])

# --- HOJA 8: d DE COHEN ---
sheet8 = xlsx.add_sheet("d_Cohen")
xlsx.write_row(sheet8, ['d DE COHEN - TAMANO DEL EFECTO'], bold=True)
xlsx.write_row(sheet8, ['Criterios de Cohen (1988): d<0.20=trivial; 0.20-0.49=pequeno; 0.50-0.79=mediano; >=0.80=grande'])
xlsx.write_row(sheet8, [])
xlsx.write_row(sheet8, ['MUESTRAS RELACIONADAS (Intragrupo: Pre vs Post)'], bold=True)
xlsx.write_row(sheet8, ['Formula: d = D_bar / S_D'])
xlsx.write_row(sheet8, ['Comparacion', 'n', 'Media Diff', 'DE Diff', 'd de Cohen', 'Interpretacion'], bold=True)
xlsx.write_row(sheet8, ['Control: Pre vs Post', n_ctrl, round(mean(ctrl_diff), 4), round(std(ctrl_diff), 4), round(d_ctrl_paired, 4), interpret_d(d_ctrl_paired)])
xlsx.write_row(sheet8, ['Experimental: Pre vs Post', n_exp, round(mean(exp_diff), 4), round(std(exp_diff), 4), round(d_exp_paired, 4), interpret_d(d_exp_paired)])
xlsx.write_row(sheet8, [])
xlsx.write_row(sheet8, ['MUESTRAS INDEPENDIENTES (Intergrupos: Control vs Experimental)'], bold=True)
xlsx.write_row(sheet8, ['Formula: d = (X1_bar - X2_bar) / Sp'])
xlsx.write_row(sheet8, ['Comparacion', 'n1', 'n2', 'Media1', 'Media2', 'Sp', 'd de Cohen', 'Interpretacion'], bold=True)
xlsx.write_row(sheet8, ['Pretest: Ctrl vs Exp', n_ctrl, n_exp, round(mean(ctrl_pre), 4), round(mean(exp_pre), 4), t_pre_sp, round(d_pre_indep, 4), interpret_d(d_pre_indep)])
xlsx.write_row(sheet8, ['Postest: Ctrl vs Exp', n_ctrl, n_exp, round(mean(ctrl_post), 4), round(mean(exp_post), 4), t_post_sp, round(d_post_indep, 4), interpret_d(d_post_indep)])
xlsx.write_row(sheet8, ['Ganancia: Ctrl vs Exp', n_ctrl, n_exp, round(mean(ctrl_diff), 4), round(mean(exp_diff), 4), t_diff_sp, round(d_gain_indep, 4), interpret_d(d_gain_indep)])
xlsx.write_row(sheet8, [])
xlsx.write_row(sheet8, ['TABLA DE INTERPRETACION (Cohen, 1988):'], bold=True)
xlsx.write_row(sheet8, ['Valor de |d|', 'Interpretacion'], bold=True)
xlsx.write_row(sheet8, ['< 0.20', 'Trivial (efecto despreciable)'])
xlsx.write_row(sheet8, ['0.20 - 0.49', 'Pequeno'])
xlsx.write_row(sheet8, ['0.50 - 0.79', 'Mediano'])
xlsx.write_row(sheet8, ['>= 0.80', 'Grande'])

# --- HOJA 9: RESUMEN ---
sheet9 = xlsx.add_sheet("Resumen")
xlsx.write_row(sheet9, ['RESUMEN DE RESULTADOS - ANALISIS ESTADISTICO COMPLETO'], bold=True)
xlsx.write_row(sheet9, ['Nivel de significancia: alpha = 0.05'])
xlsx.write_row(sheet9, [f'N total = {N}; Control n={n_ctrl}; Experimental n={n_exp}'])
xlsx.write_row(sheet9, [])
xlsx.write_row(sheet9, ['Prueba', 'Estadistico', 'p-valor', 'Decision', 'Tamano Efecto', 'Interp. Efecto'], bold=True)

resumen_rows = [
    ['Shapiro-Wilk (Pre Control)', f'W = {sw_results[0][2]}', sw_results[0][3], sw_results[0][5], '-', '-'],
    ['Shapiro-Wilk (Pre Experimental)', f'W = {sw_results[1][2]}', sw_results[1][3], sw_results[1][5], '-', '-'],
    ['Shapiro-Wilk (Post Control)', f'W = {sw_results[2][2]}', sw_results[2][3], sw_results[2][5], '-', '-'],
    ['Shapiro-Wilk (Post Experimental)', f'W = {sw_results[3][2]}', sw_results[3][3], sw_results[3][5], '-', '-'],
    ['Shapiro-Wilk (Diff Control)', f'W = {sw_results[4][2]}', sw_results[4][3], sw_results[4][5], '-', '-'],
    ['Shapiro-Wilk (Diff Experimental)', f'W = {sw_results[5][2]}', sw_results[5][3], sw_results[5][5], '-', '-'],
    ['Levene (Pretest)', f'F = {lev_results[0][3]}', lev_results[0][6], lev_results[0][8], '-', '-'],
    ['Levene (Postest)', f'F = {lev_results[1][3]}', lev_results[1][6], lev_results[1][8], '-', '-'],
    ['Levene (Diferencia)', f'F = {lev_results[2][3]}', lev_results[2][6], lev_results[2][8], '-', '-'],
    ['t relacionadas (Control)', f't({t_ctrl_df}) = {t_ctrl_stat}', t_ctrl_p, "Significativo" if t_ctrl_p < 0.05 else "No significativo", f'd = {round(d_ctrl_paired, 4)}', interpret_d(d_ctrl_paired)],
    ['t relacionadas (Experimental)', f't({t_exp_df}) = {t_exp_stat}', t_exp_p, "Significativo" if t_exp_p < 0.05 else "No significativo", f'd = {round(d_exp_paired, 4)}', interpret_d(d_exp_paired)],
    ['t independientes (Pretest)', f't({t_pre_df}) = {t_pre_stat}', t_pre_p, "Significativo" if t_pre_p < 0.05 else "No significativo", f'd = {round(d_pre_indep, 4)}', interpret_d(d_pre_indep)],
    ['t independientes (Postest)', f't({t_post_df}) = {t_post_stat}', t_post_p, "Significativo" if t_post_p < 0.05 else "No significativo", f'd = {round(d_post_indep, 4)}', interpret_d(d_post_indep)],
    ['t independientes (Ganancia)', f't({t_diff_df}) = {t_diff_stat}', t_diff_p, "Significativo" if t_diff_p < 0.05 else "No significativo", f'd = {round(d_gain_indep, 4)}', interpret_d(d_gain_indep)],
    ['ANOVA: Condicion', f'F(1,{df_error_between}) = {round(F_cond, 4)}', round(p_cond, 6), "Significativo" if p_cond < 0.05 else "No significativo", f'eta2p = {round(eta2_cond, 4)}', interpret_eta2(eta2_cond)],
    ['ANOVA: Tiempo', f'F(1,{df_error_intra}) = {round(F_time, 4)}', round(p_time, 6), "Significativo" if p_time < 0.05 else "No significativo", f'eta2p = {round(eta2_time, 4)}', interpret_eta2(eta2_time)],
    ['ANOVA: Condicion x Tiempo', f'F(1,{df_error_intra}) = {round(F_inter, 4)}', round(p_inter, 6), "Significativo" if p_inter < 0.05 else "No significativo", f'eta2p = {round(eta2_inter, 4)}', interpret_eta2(eta2_inter)],
]

for row in resumen_rows:
    xlsx.write_row(sheet9, row)

xlsx.write_row(sheet9, [])
xlsx.write_row(sheet9, ['NOTA: Los calculos fueron realizados con formulas manuales paso a paso.'], bold=True)
xlsx.write_row(sheet9, ['Cada hoja muestra el procedimiento detallado de calculo.'])

# Guardar
xlsx.save('Analisis_Estadistico_Completo.xlsx')
print("\n" + "="*70)
print("ARCHIVO GENERADO: Analisis_Estadistico_Completo.xlsx")
print("="*70)
print("Hojas incluidas:")
for name in xlsx.sheets.keys():
    print(f"  - {name}")
