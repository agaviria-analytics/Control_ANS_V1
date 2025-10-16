"""
------------------------------------------------------------
CÁLCULOS ANS – Proyecto Control_ANS_FENIX
------------------------------------------------------------
Autor: Héctor + IA (2025)
------------------------------------------------------------
Descripción:
- Lee el archivo limpio (FENIX_CLEAN.xlsx)
- Calcula días pactados, fecha límite ANS, estado y métricas.
- Excluye sábados, domingos y festivos.
- Mantiene hora/minuto del inicio.
- Exporta a FENIX_ANS.xlsx con hoja RESUMEN.
------------------------------------------------------------
"""

import pandas as pd
import numpy as np
from datetime import datetime, timedelta
from pathlib import Path
from openpyxl import load_workbook
from openpyxl.worksheet.table import Table, TableStyleInfo

# ------------------------------------------------------------
# CONFIGURACIÓN DE RUTAS
# ------------------------------------------------------------
base_path = Path(__file__).resolve().parent.parent
ruta_input = base_path / "Control_ANS" / "data_clean" / "FENIX_CLEAN.xlsx"
ruta_output = base_path / "Control_ANS" / "data_clean" / "FENIX_ANS.xlsx"

# ------------------------------------------------------------
# CONFIGURACIÓN DE CALENDARIO
# ------------------------------------------------------------
WEEKMASK = "1111100"  # lunes a viernes

FESTIVOS = np.array([
    "2025-01-01","2025-01-06","2025-03-24","2025-04-17","2025-04-18",
    "2025-05-01","2025-05-26","2025-06-16","2025-06-23","2025-07-07",
    "2025-08-07","2025-08-18","2025-10-13","2025-11-03","2025-11-17",
    "2025-12-08","2025-12-25",
    "2026-01-01","2026-01-12","2026-03-23","2026-04-02","2026-04-03",
    "2026-05-01","2026-05-18","2026-06-08","2026-06-15","2026-06-29",
    "2026-07-20","2026-08-07","2026-08-17","2026-10-12","2026-11-02",
    "2026-11-16","2026-12-08","2026-12-25"
], dtype="datetime64[D]")

# ------------------------------------------------------------
# FUNCIONES AUXILIARES
# ------------------------------------------------------------
# ✅ FUNCIÓN DEFINITIVA (LÓGICA HÍBRIDA FÉNIX)
# - Si el pedido entra en día no hábil → empieza conteo el siguiente hábil.
# - Si el pedido entra en día hábil → empieza conteo al siguiente hábil (no el mismo día).
# ------------------------------------------------------------
# FUNCIÓN AJUSTADA SEGÚN LÓGICA HÍBRIDA DE NEGOCIO FÉNIX
# ------------------------------------------------------------
# Reglas de conteo:
# 1. Si el pedido entra en fin de semana o festivo → el conteo inicia el siguiente hábil.
# 2. Si el pedido entra en día hábil → el conteo inicia el siguiente hábil (no el mismo día).
# 3. Se excluyen sábados, domingos y festivos del conteo.
# Esta lógica fue validada con los usuarios FÉNIX en octubre 2025.

# ✅ FUNCIÓN DEFINITIVA AJUSTADA SEGÚN LÓGICA DE NEGOCIO FÉNIX
# Incluye el primer día hábil como día 1, incluso si la fecha original cae en fin de semana o festivo.
def add_business_days_keep_time(start_dt, n_days):
    if pd.isna(start_dt) or n_days <= 0:
        return pd.NaT

    date_part = np.datetime64(start_dt.date())
    time_part = start_dt.time()

    # Si el inicio no es hábil, se ajusta al siguiente hábil Y se descuenta un día del conteo
    if not np.is_busday(date_part, weekmask=WEEKMASK, holidays=FESTIVOS):
        date_part = np.busday_offset(date_part, 1, roll="forward", weekmask=WEEKMASK, holidays=FESTIVOS)
        n_days = max(n_days - 1, 0)  # ← Descontar el salto del día no hábil

    # Restar 1 adicional para contar el primer hábil como día 1
    new_date = np.busday_offset(date_part, n_days - 1, roll="forward", weekmask=WEEKMASK, holidays=FESTIVOS)

    return datetime.combine(pd.to_datetime(str(new_date)).date(), time_part)




def business_days_between(start_dt, end_dt):
    """Cuenta días hábiles entre dos fechas (sin incluir festivos)."""
    if pd.isna(start_dt) or pd.isna(end_dt):
        return np.nan
    start_date = np.datetime64(start_dt.date() + timedelta(days=1))
    end_date = np.datetime64(end_dt.date())
    dias = np.busday_count(start_date, end_date, weekmask=WEEKMASK, holidays=FESTIVOS)
    if np.is_busday(end_date, weekmask=WEEKMASK, holidays=FESTIVOS) and end_date > start_date:
        dias += 1
    return int(dias)

# ------------------------------------------------------------
# CARGA DE DATOS
# ------------------------------------------------------------
df = pd.read_excel(ruta_input)
print(f"📂 Archivo cargado: {ruta_input.name} ({len(df)} registros)")

# ------------------------------------------------------------
# VALIDACIÓN DE CAMPOS VACÍOS Y LOG DE DIAGNÓSTICO (VERSIÓN DEFINITIVA)
# ------------------------------------------------------------
log_path = ruta_output.parent / "log_validacion.txt"

# Columnas clave que deben tener datos
columnas_clave = ["PEDIDO", "FECHA_INICIO_ANS", "TIPO_DIRECCION", "ACTIVIDAD"]

# 🔹 Convertir columnas clave a tipo string temporalmente (excepto fechas) para normalizar valores vacíos
for col in columnas_clave:
    # Si es fecha (datetime64), convertir explícitamente los NaT a np.nan
    if np.issubdtype(df[col].dtype, np.datetime64):
        df[col] = df[col].apply(lambda x: np.nan if pd.isna(x) else x)
    else:
        df[col] = df[col].apply(lambda x: np.nan if str(x).strip() == "" or str(x).upper() in ["NAN", "NONE", "NULL"] else x)

# 🔹 Detectar filas con al menos un valor vacío
df_nulos = df[df[columnas_clave].isnull().any(axis=1)]

# ------------------------------------------------------------
# CONVERSIÓN DE FECHAS
# ------------------------------------------------------------
df["FECHA_INICIO_ANS"] = pd.to_datetime(df["FECHA_INICIO_ANS"], errors="coerce", dayfirst=True)

# ------------------------------------------------------------
# CÁLCULO DE DIAS PACTADOS (USANDO DICCIONARIO)
# ------------------------------------------------------------
DIAS_PACTADOS_MAP = {
    "ACREV":  {"URBANO": 4,  "RURAL": 4},
    "ALEGN":  {"URBANO": 7,  "RURAL": 10},
    "ALEGA":  {"URBANO": 7,  "RURAL": 10},
    "ACAMN":  {"URBANO": 7,  "RURAL": 10},
    "AMRTR":  {"URBANO": 7,  "RURAL": 10},
    "REEQU":  {"URBANO": 11, "RURAL": 11},
    "INPRE":  {"URBANO": 11, "RURAL": 11},
    "DIPRE":  {"URBANO": 11, "RURAL": 11},
    "ARTER":  {"URBANO": 5,  "RURAL": 8},
    "AEJDO":  {"URBANO": 5,  "RURAL": 8},
}

def dias_pactados(row):
    act = str(row.get("ACTIVIDAD", "")).strip().upper()
    tipo = str(row.get("TIPO_DIRECCION", "")).strip().upper()
    if act in DIAS_PACTADOS_MAP and tipo in DIAS_PACTADOS_MAP[act]:
        return DIAS_PACTADOS_MAP[act][tipo]
    return 0

df["DIAS_PACTADOS"] = df.apply(dias_pactados, axis=1)

actividades_no_config = df.loc[
    ~df["ACTIVIDAD"].astype(str).str.upper().isin(DIAS_PACTADOS_MAP.keys()), "ACTIVIDAD"
].dropna().unique()

print("🧮 Días pactados asignados correctamente.")
if len(actividades_no_config) > 0:
    print(f"⚠️ Actividades sin configuración: {list(actividades_no_config)}")
else:
    print("✅ Todas las actividades están configuradas correctamente.")

# ------------------------------------------------------------
# FECHA LÍMITE ANS (solo días hábiles)
# ------------------------------------------------------------
df["FECHA_LIMITE_ANS"] = df.apply(
    lambda r: add_business_days_keep_time(r["FECHA_INICIO_ANS"], r["DIAS_PACTADOS"]),
    axis=1
)

# ------------------------------------------------------------
# CÁLCULO DE DÍAS TRANSCURRIDOS, RESTANTES Y ESTADO (PRECISIÓN hh:mm)
# ------------------------------------------------------------
hoy = datetime.now()

def ajustar_hora(fecha_inicio):
    if pd.isna(fecha_inicio):
        return hoy
    return hoy.replace(hour=fecha_inicio.hour, minute=fecha_inicio.minute, second=fecha_inicio.second, microsecond=0)

def calcular_dias_transcurridos(row):
    fecha_ini = row["FECHA_INICIO_ANS"]
    if pd.isna(fecha_ini):
        return ""
    hoy_ref = ajustar_hora(fecha_ini)
    dias_habiles = business_days_between(fecha_ini, hoy_ref)
    hora_inicio = fecha_ini.strftime("%H:%M")
    return f"{dias_habiles} días {hora_inicio}"

df["DIAS_TRANSCURRIDOS"] = df.apply(calcular_dias_transcurridos, axis=1)

def calcular_dias_restantes(row):
    fecha_lim = row["FECHA_LIMITE_ANS"]
    fecha_ini = row["FECHA_INICIO_ANS"]
    if pd.isna(fecha_lim) or pd.isna(fecha_ini):
        return ""
    hoy = datetime.now()
    hora_ref = fecha_ini.time()
    hoy_ref = datetime.combine(hoy.date(), hora_ref)
    if hoy > fecha_lim:
        return "VENCIDO"
    dias_habiles = np.busday_count(
        np.datetime64(hoy.date()),
        np.datetime64(fecha_lim.date()),
        weekmask=WEEKMASK,
        holidays=FESTIVOS
    )
    if hoy.time() > hora_ref:
        dias_habiles -= 0
    else:
        dias_habiles += 1
    dias_habiles = max(dias_habiles, 0)
    hora_str = fecha_ini.strftime("%H:%M")
    return f"{dias_habiles} días {hora_str}"

df["DIAS_RESTANTES"] = df.apply(calcular_dias_restantes, axis=1)

def calcular_estado(row):
    valor = row["DIAS_RESTANTES"]
    if valor == "VENCIDO":
        return "VENCIDO"
    if isinstance(valor, str) and "días" in valor:
        try:
            dias = int(valor.split()[0])
            if dias <= 2:
                return "ALERTA"
            return "A TIEMPO"
        except:
            return "SIN FECHA"
    return "SIN FECHA"

df["ESTADO"] = df.apply(calcular_estado, axis=1)

# ------------------------------------------------------------
# EXPORTACIÓN FINAL
# ------------------------------------------------------------
ruta_output.parent.mkdir(exist_ok=True)

with pd.ExcelWriter(ruta_output, engine="openpyxl") as writer:
    df.to_excel(writer, index=False, sheet_name="FENIX_ANS")
    resumen = df["ESTADO"].value_counts().reset_index()
    resumen.columns = ["ESTADO", "CANTIDAD"]
    resumen.to_excel(writer, index=False, sheet_name="RESUMEN")

print("✅ Cálculos ANS completados correctamente.")
print(f"📁 Archivo exportado: {ruta_output}")

# ------------------------------------------------------------
# 🎨 FORMATO CONDICIONAL SEGÚN ESTADO
# ------------------------------------------------------------
from openpyxl.styles import PatternFill
from openpyxl.formatting.rule import FormulaRule

wb = load_workbook(ruta_output)
ws = wb["FENIX_ANS"]
ultima_fila = ws.max_row
col_estado = "V"
rango = f"${col_estado}$2:${col_estado}${ultima_fila}"

ws.conditional_formatting.add(
    rango,
    FormulaRule(formula=[f'${col_estado}2="VENCIDO"'],
    fill=PatternFill(start_color="FF0000", end_color="FF0000", fill_type="solid"))
)
ws.conditional_formatting.add(
    rango,
    FormulaRule(formula=[f'${col_estado}2="ALERTA"'],
    fill=PatternFill(start_color="FFF200", end_color="FFF200", fill_type="solid"))
)
ws.conditional_formatting.add(
    rango,
    FormulaRule(formula=[f'${col_estado}2="A TIEMPO"'],
    fill=PatternFill(start_color="00B050", end_color="00B050", fill_type="solid"))
)

wb.save(ruta_output)
print("🎨 Formato condicional aplicado correctamente en la hoja FENIX_ANS.")

