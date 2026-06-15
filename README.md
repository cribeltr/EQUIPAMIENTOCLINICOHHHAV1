# Sistema de Gestión MP 2026 · Equipamiento Clínico HHHA

Programa HTML para la **gestión del Programa de Mantenciones Preventivas (MP) 2026**,
con los datos reales ordenados según la estructura del libro **GestiónMP2026** y
los formularios del flujo de trabajo (Pasos 1–13).

👉 **Programa listo para usar:** abre [`SistemaGestionMP2026.html`](SistemaGestionMP2026.html)
en cualquier navegador (doble clic). Es un único archivo autocontenido, funciona sin
internet y **ya viene cargado con los datos**.

---

## 1. Análisis de los archivos entregados

| Archivo | Qué es | Uso en este trabajo |
|---|---|---|
| `Registros_GMP2026_2026-06-15 (1).xlsx` | **Datos reales exportados** del sistema: hojas `Equipos` (966), `Programación` (966), `Mantenciones` (2.390), `Pendientes` (21), `Correctivos` (13). | **Fuente de datos** que se ordenó. |
| `GestionMP2026_Excel.xlsx` | **Plantilla / estructura objetivo**: hojas `Inicio`, `Listas`, `Tablero`, `Equipos`, `MP_Registro`, `Pendientes`, `Correctivos`, `Avances`, `Cumplimiento` con columnas calculadas y KPIs automáticos. | **Estructura** que se replicó. |
| `SistemaGestionMP2026.html` | Programa HTML previo que leía el `.xlsm`. | **Programa revisado**; se conservó su flujo y formularios. |
| `Programación MP 2026.xlsm` | Libro original (Carta Gantt PMP_2026, Registro_MP, Servicio técnico, Bajas por año). | Origen histórico de los datos. |

## 2. Ordenamiento de los datos (Registros → estructura GestiónMP2026)

El script [`scripts/transform.py`](scripts/transform.py) normaliza los registros y los
deja en la estructura limpia de GestiónMP2026:

- **Clave de equipo** (vínculo entre todas las hojas): `S:`+Serie · si no hay serie `I:`+N° Inventario · si es una carpeta disponible `C:`+N° Carpeta.
- **Equipos** (966 = 895 reales + 71 carpetas disponibles): datos + programación Ene–Dic + columnas calculadas (MP realizadas, reprogramadas, pendientes, último estado, vigilancia).
- **MP_Registro** (2.390): una fila por mantención; fecha = fin de mes de la planilla; `Origen` Planilla/App.
- **Pendientes** (21) y **Correctivos** (13): normalizados con sus fechas en ISO.
- **Avances** (22): extraídos automáticamente de la *bitácora de avances* de cada correctivo (`dd-mm-aaaa — Tipo: Detalle`).
- **Listas**: catálogos de los desplegables (ejecutores, resultados, causales, empresas, etc.).

Resultado: [`datos/GestionMP2026_Datos.xlsx`](datos/GestionMP2026_Datos.xlsx) (Excel limpio,
6 hojas) y [`datos/datos.json`](datos/datos.json) (base para el programa).

## 3. El programa

Reúne la **estructura de GestiónMP2026** y los **formularios** del flujo original:

- **📊 Tablero** — KPIs automáticos: parque, cumplimiento (anillo), Vigilancia Paso 6, operatividad y pendientes.
- **🛠 Equipos** — maestra con programación y columnas calculadas; ficha por equipo (historial, pendientes, correctivos, bitácora).
- **🔧 MP · Registro** — una fila por mantención; columna **Vigilancia Paso 6** (VENCIDA / En plazo / Espera reintegro / Resuelta) calculada respecto a la fecha de hoy.
- **📋 Pendientes** — urgencia y días de atraso automáticos.
- **🔩 Correctivos** — eventos OT / Reporte de Servicio por folio SIGEM con días de ciclo.
- **🧾 Avances** — bitácora del expediente.
- **📈 Cumplimiento** — resumen mensual con gráfico.
- **📖 Listas y Reglas** — códigos, causales y catálogos.

**Formularios** (con los mismos campos del programa original): Mantenimiento Preventivo,
Pendiente (con tareas y bitácora de gestión), Mantenimiento Correctivo (con compra/OC e
informe técnico) y Registrar avance.

Otras capacidades:
- Cálculos **en vivo**: al registrar desde un formulario se recalculan KPIs, vigilancia y cumplimiento.
- **Persistencia local** en el navegador (`localStorage`) — los cambios no se pierden al cerrar.
- **Exportar a Excel** (6 hojas, estructura GestiónMP2026) y **respaldo / restauración `.json`**.

## 4. Estructura del repositorio

```
SistemaGestionMP2026.html      ← PROGRAMA FINAL (autocontenido, con datos)
app/_template.html             ← código fuente del programa (sin datos)
datos/GestionMP2026_Datos.xlsx ← datos ordenados (Excel, estructura GestiónMP2026)
datos/datos.json               ← datos normalizados (entrada del build)
fuentes/Registros_GMP2026_*.xlsx ← datos de origen
scripts/transform.py           ← ordena Registros → estructura GestiónMP2026
scripts/build.py               ← inyecta datos.json en la plantilla → HTML final
```

## 5. Reconstruir

```bash
pip install openpyxl
python3 scripts/transform.py   # fuentes/ -> datos/
python3 scripts/build.py       # app/_template.html + datos/datos.json -> SistemaGestionMP2026.html
```

---
*Fecha de referencia del sistema: 15-06-2026.*
