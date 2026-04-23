# Reporte Operativo de Consumo de Maquinaria

## Descripción General

Este script automatiza el análisis del consumo de combustible de excavadoras. Procesa registros de carga de combustible y horómetro (horas de trabajo), calcula la eficiencia (litros/hora), detecta anomalías y genera reportes detallados.

---

## Funcionamiento del Script

El script sigue estos pasos:

### 1. **Carga y Limpieza de Datos**
- Lee el archivo CSV `consumo_maquinaria.csv`
- Ordena los registros por máquina y fecha (orden cronológico)

### 2. **Cálculo de Eficiencia (L/h)**
- Para cada par de registros consecutivos de una máquina, calcula:
  - **Horas trabajadas** = Horómetro actual - Horómetro anterior
  - **Litros/hora** = Litros cargados ÷ Horas trabajadas

### 3. **Detección de Anomalías**
Identifica 3 tipos de problemas en los datos:
-  **Horómetro inválido**: Retrocedió o no avanzó (ej: 1008 → 950)
-  **Carga cero**: Sin combustible cargado o máquina sin operación
-  **Carga anormalmente alta**: >350 litros (posible acumulación de días)

### 4. **Generación de Alertas**
- Si **L/h > 35**: Se marca como **"ALERTA MECÁNICA"**  (consumo excesivo e ineficiente)

### 5. **Creación de Reportes**
- Genera un resumen ejecutivo por máquina (promedios, máximos, mínimos)
- Exporta en **Excel** (con colores) y **JSON** (para integración automática)

---

##  Entender el archivo XLSX

El Excel generado tiene **2 hojas**:

### **Hoja 1: "Resumen Ejecutivo"**
Tabla resumen de cada máquina con:
- **Registros_Validos**: Cuántos registros sin anomalías
- **Promedio_L_por_H**: Consumo medio en litros/hora
- **Max_L_por_H**: Peor consumo registrado
- **Min_L_por_H**: Mejor consumo registrado
- **Alertas_Mecanicas**: Número de eventos con L/h > 35

**Código de colores:**
-  **ROJO**: Máquina con alertas mecánicas (revisar urgente)
-  **Blanco**: Máquina operando normalmente

---

### **Hoja 2: "Detalle Registros"**
Cada carga de combustible con detalles:

| Columna | Significado |
|---------|------------|
| ID_Maquinaria | Código de la excavadora |
| Fecha | Día del registro |
| Operador / Turno | Quién operaba |
| Litros_Cargados | Combustible repostado |
| Horometro_Actual | Horas de máquina al momento |
| Horas_Trabajadas | Horas trabajadas desde registro anterior |
| Litros_por_Hora | **Eficiencia calculada** |
| Estado | OK / ALERTA / REVISAR |
| Anomalia | Descripción si hay problema |

**Código de colores:**
-  **VERDE**: Registro normal (OK) — sin problemas
-  **AMARILLO**: Debe revisarse — anomalía detectada pero incluida
-  **ROJO**: ALERTA MECÁNICA — consumo > 35 L/h (ineficiencia)

---

##  Cómo ejecutar

```bash
pip install pandas openpyxl
python reporte_consumo.py
```

Genera dos archivos de salida:
- `reporte_consumo.xlsx` — Excel con colores y formato
- `reporte_consumo.json` — Mismo contenido en JSON (integración con sistemas)

---

## Anomalías encontradas y cómo se manejaron

### 1. EX-405 | 2024-07-03 — Horómetro retrocede (1008 → 950)
Un horómetro es un odómetro de horas: nunca puede bajar.  
**Decisión:** El registro se **excluye** del cálculo de L/h y se documenta como anomalía. Intentar dividir entre un delta negativo produciría un consumo ficticio que contaminaría el promedio de la máquina.  
**Recomendación operativa:** verificar si fue un error de captura (se invirtieron dígitos: 950 → 1050 sería coherente) y corregirlo en la fuente.

### 2. EX-512 | 2024-07-04 — Carga de 0 litros / horómetro sin avance
El horómetro se repite (3816 → 3816) y se cargaron 0 litros.  
**Decisión:** Registro **excluido**. Sin horas trabajadas ni combustible real no hay nada que calcular. Lo más probable es que la máquina no operó ese día o la carga se pospuso.

### 3. EX-512 | 2024-07-05 — Carga de 510 litros (≈doble del promedio)
Al día siguiente de la omisión, la carga duplica la norma.  
**Decisión:** Se **incluye pero se marca como REVISAR**. El delta de horómetro es normal (8 h), pero 510/8 = 63.75 L/h dispara la **ALERTA MECÁNICA**. Si la carga acumula dos días, el consumo real sería ~31 L/h (dentro del rango). Se deja al supervisor confirmar.

---

## Por qué tomé estas decisiones en lugar de dejar que la IA lo resolviera sola

La IA es muy útil para generar el código repetitivo y el formato del reporte, pero **las decisiones sobre qué hacer con datos corruptos son de negocio, no de programación**:

- Excluir vs. imputar un valor depende de si el error es de captura o de operación real.
- Marcar "REVISAR" en lugar de eliminar el registro de 510 L preserva la trazabilidad; un sistema que silenciosamente descarta datos puede ocultar fallas reales.
- El umbral de 35 L/h lo definió el área técnica; si yo dejo que la IA "adivine" si 510 L en un día es normal, podría aprobar un consumo que señala una avería costosa.

**Yo revisé cada anomalía contra la lógica del dominio (horómetros, cargas típicas) antes de decidir cómo tratarla.** La IA aceleró la escritura del script; el criterio operativo es mío.

---

## Resultados del resumen ejecutivo

| Máquina | Registros válidos | Promedio L/h | Máx L/h | Alertas mecánicas |
|---------|:-----------------:|:------------:|:-------:|:-----------------:|
| EX-301  | 6                 | 23.90        | 25.00   | 0                 |
| EX-405  | 5                 | 22.75        | 23.75   | 0                 |
| EX-512  | 5                 | **37.95**    | 63.75   | **1**           |

**EX-512 requiere atención inmediata.** Incluso ignorando el día anómalo (510 L), su promedio supera el umbral de 35 L/h, lo que indica un posible problema mecánico sostenido.
