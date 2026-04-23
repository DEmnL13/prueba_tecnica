"""
Reporte Operativo de Consumo de Maquinaria - Grupo Ortiz

Descrición:
    Script que analiza los registros de consumo de combustible de excavadoras,
    calcula la eficiencia (L/h), detecta anomalías y genera reportes en JSON y Excel.

Proceso:
    1. Carga datos desde CSV y los ordena por máquina y fecha
    2. Calcula el consumo de combustible por hora trabajada
    3. Identifica anomalías (horómetro inconsistente, cargas anormales)
    4. Genera alertas si el consumo supera 35 L/h (umbral crítico)
    5. Exporta un resumen ejecutivo y detalle completo de registros

Archivos generados:
    - reporte_consumo.json: Datos en formato JSON
    - reporte_consumo.xlsx: Reporte formateado con colores
"""

import pandas as pd
import json
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Font, Alignment
from openpyxl.utils import get_column_letter

# 1. CARGA Y LIMPIEZA DE DATOS
# ═══════════════════════════════════════════════════════════════
# Objetivo: Leer el archivo CSV y prepararlo para análisis
#
# Pasos:
#   • Lee el archivo CSV y convierte la columna "Fecha" a formato datetime
#   • Ordena los datos por ID de máquina y fecha (cronológico)
#   • Reinicia el índice para facilitar iteración posterior

df = pd.read_csv("consumo_maquinaria.csv", parse_dates=["Fecha"])
df = df.sort_values(["ID_Maquinaria", "Fecha"]).reset_index(drop=True)

# 2. CÁLCULO DE CONSUMO L/H Y DETECCIÓN DE ANOMALÍAS
# ═══════════════════════════════════════════════════════════════
# Objetivo: Calcular eficiencia (L/h) y detectar problemas en los datos
#
# Lógica:
#   • Para cada máquina, compara registros consecutivos
#   • Calcula horas trabajadas = diferencia de horómetro
#   • Consumo = litros cargados / horas trabajadas
#   • Detecta y documenta 3 tipos de anomalías:
#     1. Horómetro inválido (retrocedió o no avanzó)
#     2. Carga cero (probable omisión de carga)
#     3. Carga anormalmente alta >350L (posible acumulación de días)
#   • Genera alertas si L/h > 35 (consumo ineficiente)

registros = []

for maquina, grupo in df.groupby("ID_Maquinaria"):
    grupo = grupo.reset_index(drop=True)

    for i, fila in grupo.iterrows():
        # Crear registro con información básica de cada carga de combustible
        registro = {
            "ID_Maquinaria": maquina,
            "Fecha": fila["Fecha"].strftime("%Y-%m-%d"),
            "Operador": fila["Operador"],
            "Turno": fila["Turno"],
            "Litros_Cargados": fila["Litros_Cargados"],
            "Horometro_Actual": fila["Horometro_Actual"],
            "Horas_Trabajadas": None,       # Se calcula después si es válido
            "Litros_por_Hora": None,        # Se calcula después si es válido
            "Estado": "OK",                 # Será OK, ALERTA MECÁNICA, o REVISAR
            "Anomalia": None,               # Descripción si hay problema
        }

        # Caso especial: Primer registro de cada máquina
        # No tiene registro anterior para calcular delta de horas
        if i == 0:
            registro["Anomalia"] = "Primer registro — sin delta disponible"
            registros.append(registro)
            continue

        # Obtener el registro anterior para calcular diferencias
        fila_prev = grupo.iloc[i - 1]
        delta_horas = fila["Horometro_Actual"] - fila_prev["Horometro_Actual"]
        litros = fila["Litros_Cargados"]

        # ANOMALÍA 1: Horómetro inválido
        # Si el horómetro no avanzó o retrocedió, hay un problema en los datos
        # Ejemplo: EX-405 en día 3 (1008 → 950 horas)
        if delta_horas <= 0:
            registro["Anomalia"] = (
                f"Horómetro no avanzó o retrocedió "
                f"(anterior={fila_prev['Horometro_Actual']}, "
                f"actual={fila['Horometro_Actual']}). "
                "Registro excluido del cálculo."
            )
            registros.append(registro)
            continue

        # ANOMALÍA 2: Carga de combustible cero
        # Posible omisión de carga o error de registro
        # Ejemplo: EX-512 en día 4 (0 litros)
        if litros == 0:
            registro["Anomalia"] = (
                "Litros cargados = 0. Posible omisión de carga o "
                "registro diferido al día siguiente. Excluido del cálculo."
            )
            registros.append(registro)
            continue

        # ANOMALÍA 3: Carga inusualmente alta
        # Supera el límite normal (>350L), probablemente acumula dos días
        # Se calcula pero se marca como revisión
        # Ejemplo: EX-512 en día 5 (510 litros)
        if litros > 350:
            registro["Anomalia"] = (
                f"Carga inusualmente alta ({litros} L). "
                "Posiblemente acumula dos días. Se calcula pero se marca."
            )

        # Calcular el consumo de combustible (litros por hora trabajada)
        lph = round(litros / delta_horas, 2)
        registro["Horas_Trabajadas"] = delta_horas
        registro["Litros_por_Hora"] = lph

        # Determinar estado final del registro
        # Si L/h > 35: ALERTA MECÁNICA (consumo excesivo e ineficiente)
        if lph > 35:
            registro["Estado"] = "ALERTA MECÁNICA"
        elif registro["Anomalia"]:
            registro["Estado"] = "REVISAR"

        registros.append(registro)

detalle_df = pd.DataFrame(registros)

# 3. RESUMEN EJECUTIVO POR MÁQUINA
# ═══════════════════════════════════════════════════════════════
# Objetivo: Calcular métricas agregadas por cada máquina
#
# Filtrado:
#   • Solo cuenta registros válidos (no anomalías excluidas)
#   • Ignora primer registro de cada máquina (sin delta)
#   • Ignora registros con horómetro inválido

validos = detalle_df[
    (detalle_df["Litros_por_Hora"].notna()) &
    (~detalle_df["Anomalia"].str.contains("Excluido", na=False))
]

# Agrupar por máquina y calcular:
resumen = (
    validos.groupby("ID_Maquinaria")
    .agg(
        Registros_Validos=("Litros_por_Hora", "count"),           # Total de registros sin anomalías
        Promedio_L_por_H=("Litros_por_Hora", lambda x: round(x.mean(), 2)),   # Consumo promedio
        Max_L_por_H=("Litros_por_Hora", lambda x: round(x.max(), 2)),         # Máximo consumo registro
        Min_L_por_H=("Litros_por_Hora", lambda x: round(x.min(), 2)),         # Mínimo consumo registrado
        Alertas_Mecanicas=("Estado", lambda x: (x == "ALERTA MECÁNICA").sum()), # Contador de alertas
    )
    .reset_index()
)

# 4. EXPORTAR REPORTE EN JSON
# ═══════════════════════════════════════════════════════════════
# Objetivo: Guardar datos en formato JSON para integración con otros sistemas
#
# Contenido del archivo:
#   • "resumen_ejecutivo": Métricas por máquina (promedio, máximo, etc.)
#   • "detalle_registros": Cada carga con su L/h, anomalías y estado

salida_json = {
    "resumen_ejecutivo": resumen.to_dict(orient="records"),
    "detalle_registros": detalle_df.to_dict(orient="records"),
}

with open("reporte_consumo.json", "w", encoding="utf-8") as f:
    json.dump(salida_json, f, ensure_ascii=False, indent=2)

print("JSON exportado: reporte_consumo.json")

# 5. EXPORTAR REPORTE EN EXCEL CON FORMATO VISUAL
# ═══════════════════════════════════════════════════════════════
# Objetivo: Crear un reporte profesional con color y formato
#
# Hojas generadas:
#   1. "Resumen Ejecutivo": Tabla con métricas por máquina
#   2. "Detalle Registros": Cada carga de combustible con análisis
#
# Formato visual:
#   Verde: Registros normales (OK)
#   Amarillo: Anomalías o datos para revisar
#   Rojo: ALERTA MECÁNICA (consumo > 35 L/h)

# Crear el archivo Excel con dos hojas
with pd.ExcelWriter("reporte_consumo.xlsx", engine="openpyxl") as writer:
    resumen.to_excel(writer, sheet_name="Resumen Ejecutivo", index=False)
    detalle_df.to_excel(writer, sheet_name="Detalle Registros", index=False)

# Abrir el archivo para aplicar formato
wb = load_workbook("reporte_consumo.xlsx")

# ─ HOJA 1: Detalle de Registros ─
ws = wb["Detalle Registros"]

# Definir colores para el código de estado
rojo   = PatternFill("solid", fgColor="FF4C4C")      # Alerta crítica
amarillo = PatternFill("solid", fgColor="FFD700")    # Revisar/Anomalía
verde  = PatternFill("solid", fgColor="C6EFCE")      # OK/Normal
bold   = Font(bold=True)

# Formatear encabezados (negrita y centrado)
for cell in ws[1]:
    cell.font = bold
    cell.alignment = Alignment(horizontal="center")

# Ajustar ancho de columnas automáticamente (máximo 40 caracteres)
for col in ws.columns:
    max_len = max(len(str(cell.value or "")) for cell in col)
    ws.column_dimensions[get_column_letter(col[0].column)].width = min(max_len + 4, 40)

# Colorear filas según su estado (ALERTA > REVISAR > OK)
estado_col = [c.column for c in ws[1] if c.value == "Estado"][0]
anomalia_col = [c.column for c in ws[1] if c.value == "Anomalia"][0]

for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
    estado_val = row[estado_col - 1].value
    anomalia_val = row[anomalia_col - 1].value
    
    if estado_val == "ALERTA MECÁNICA":
        fill = rojo
    elif anomalia_val and "Excluido" in str(anomalia_val):
        fill = amarillo
    elif estado_val == "REVISAR":
        fill = amarillo
    else:
        fill = verde
    
    for cell in row:
        cell.fill = fill

# ─ HOJA 2: Resumen Ejecutivo ─
ws2 = wb["Resumen Ejecutivo"]

# Formatear encabezados
for cell in ws2[1]:
    cell.font = bold
    cell.alignment = Alignment(horizontal="center")

# Ajustar ancho de columnas
for col in ws2.columns:
    max_len = max(len(str(cell.value or "")) for cell in col)
    ws2.column_dimensions[get_column_letter(col[0].column)].width = max_len + 4

# Resaltar en rojo máquinas que tienen alertas
alertas_col = [c.column for c in ws2[1] if c.value == "Alertas_Mecanicas"][0]
for row in ws2.iter_rows(min_row=2, max_row=ws2.max_row):
    if row[alertas_col - 1].value and int(row[alertas_col - 1].value) > 0:
        for cell in row:
            cell.fill = rojo

# Guardar el archivo con formatos aplicados
wb.save("reporte_consumo.xlsx")
print("Excel exportado: reporte_consumo.xlsx")

# 6. IMPRIMIR RESUMEN EN CONSOLA
# ═══════════════════════════════════════════════════════════════
# Objetivo: Mostrar un resumen ejecutivo visual en la terminal
#
# Muestra:
#   1. Tabla de métricas por máquina
#   2. Listado de todas las anomalías detectadas

print("\n" + "=" * 55)
print("         RESUMEN EJECUTIVO — CONSUMO MAQUINARIA")
print("=" * 55)
print(resumen.to_string(index=False))

print("\nAnomalías detectadas:")
anomalias = detalle_df[detalle_df["Anomalia"].notna()][
    ["ID_Maquinaria", "Fecha", "Anomalia"]
]
for _, r in anomalias.iterrows():
    print(f"  [{r['ID_Maquinaria']} | {r['Fecha']}] {r['Anomalia']}")
