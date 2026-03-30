# Dashboard de Mantenimiento SSI - Plex Integration

Dashboard interactivo para análisis de OEE y gestión de mantenimiento basado en datos de Plex ERP.

## 📁 Estructura del Proyecto

```
Dashboard/
├── app.py                          # Aplicación principal
├── requirements.txt                # Dependencias Python
├── README.md                       # Esta documentación
├── data/                           # Carpeta de datos (CSV de Plex)
│   ├── oee/                        # Reportes OEE mensuales
│   │   ├── OEE-2024-10.csv
│   │   ├── OEE-2024-11.csv
│   │   └── OEE-2024-12.csv
│   ├── equipment_master.csv        # Maestro de equipos
│   ├── equipment_logs_all.csv      # Logs de equipos
│   ├── maintenance_failure_summary_all.csv  # Órdenes de trabajo
│   └── equipment_actions.csv       # Acciones correctivas (generado automáticamente)
└── assets/                         # Recursos (logos, imágenes)
    └── logo.png                    # Logo de la compañía
```

## 🚀 Instalación

### 1. Instalar Python

Descarga e instala Python 3.10 o superior desde: https://www.python.org/downloads/

**Importante:** Durante la instalación, marca la opción "Add Python to PATH"

### 2. Instalar Dependencias

Abre la terminal en la carpeta del proyecto y ejecuta:

```bash
pip install -r requirements.txt
```

### 3. Preparar Estructura de Carpetas

Asegúrate de tener estas carpetas:

```bash
mkdir data
mkdir data\oee
mkdir assets
```

## 📊 Exportar Datos desde Plex

### Archivos Requeridos

#### 1. Equipment Master (`data/equipment_master.csv`)

Consulta SQL sugerida:
```sql
SELECT 
    Equipment_No AS ID,
    Equipment_Desc AS Description,
    Equipment_Group AS [Group],
    Workcenter_Code AS Workcenter,
    Department_Name AS Department,
    Building_Name AS Building,
    Serial_No AS [Serial No],
    Brand,
    Equipment_Type AS Type,
    Model,
    Status,
    Priority AS [Equipment Priority],
    Notes AS Note
FROM Equipment_Master
WHERE Active = 1
```

**Columnas requeridas:**
- ID, Description, Group, Workcenter, Department, Building, Serial No, Brand, Type, Model, Status, Equipment Priority, Note

---

#### 2. OEE Reports (`data/oee/OEE-YYYY-MM.csv`)

Exporta el reporte estándar de OEE de Plex mensualmente.

**Nombre de archivo:** `OEE-2024-11.csv`, `OEE-2024-12.csv`, etc.

**Columnas requeridas:**
- Part, Workcenter, Shift, Good Qty, Rejected Qty, Scrap Qty
- Production Rate, Operating Hrs, Plan Hrs, DT
- Availability, SSI Performance, Quality, SSI OEE
- Downtime Reasons Equipment, Downtime Reasons Setup (opcional)

**Importante:** Cada archivo debe tener una fila "Total" al final con los totales del mes.

---

#### 3. Maintenance Summary (`data/maintenance_failure_summary_all.csv`)

Consulta SQL sugerida:
```sql
SELECT 
    Work_Request_No AS [Work Request No],
    Equipment_No AS [Equipment ID],
    Department_Name AS [Department Name],
    Maintenance_Hours AS [Maintenance Hours],
    Description AS [Work Request Description],
    Failure_Code AS Failure,
    Failure_Type AS [Failure Type],
    Failure_Action AS [Failure Action],
    Assigned_To AS [Assigned To],
    Completed_Date AS [Completed Date],
    Work_Request_Type AS [Work Request Type]
FROM Work_Requests
WHERE Completed_Date >= DATEADD(month, -3, GETDATE())
```

**Columnas requeridas:**
- Work Request No, Equipment ID, Department Name, Maintenance Hours
- Work Request Description, Failure, Failure Type, Failure Action
- Assigned To, Completed Date, Work Request Type

---

#### 4. Equipment Logs (`data/equipment_logs_all.csv`)

Consulta SQL sugerida:
```sql
SELECT 
    Equipment_No AS [Equipment ID],
    Equipment_Desc AS [Equipment Description],
    Log_Date AS Date,
    Equipment_Group AS [Equipment Group],
    Record_Type AS [Record Type],
    Subsystem,
    Description,
    Notes AS [Equipment Log Note],
    Recorded_By AS [Record By],
    Maintenance_Hours AS [Maintenance Hours],
    Parts_Cost AS [Item Usage Cost]
FROM Equipment_Logs
WHERE Log_Date >= DATEADD(month, -3, GETDATE())
```

**Columnas requeridas:**
- Equipment ID, Equipment Description, Date, Equipment Group
- Record Type, Subsystem, Description, Equipment Log Note
- Record By, Maintenance Hours, Item Usage Cost

---

## ▶️ Ejecutar el Dashboard

Una vez que tengas los archivos CSV en la carpeta `data/`, ejecuta:

```bash
streamlit run app.py
```

El dashboard se abrirá automáticamente en tu navegador en: http://localhost:8501

## 🔄 Actualizar Datos

### Opción 1: Manual

1. Exporta nuevos CSV desde Plex
2. Reemplaza archivos en carpeta `data/`
3. En el dashboard, haz clic en "Reload data" en el sidebar

### Opción 2: Automatizada (Recomendado)

Crea un script Python para automatizar la exportación:

```python
# update_data.py
import shutil
import os
from datetime import datetime

SOURCE = "\\\\servidor\\plex_exports\\"  # Carpeta donde Plex guarda reportes
DEST = "data/"

files_to_copy = [
    "equipment_master.csv",
    "equipment_logs_all.csv",
    "maintenance_failure_summary_all.csv"
]

for file in files_to_copy:
    shutil.copy(os.path.join(SOURCE, file), os.path.join(DEST, file))
    print(f"✓ Actualizado: {file}")

# Copiar OEE del mes actual
current_month = datetime.now().strftime("%Y-%m")
oee_file = f"OEE-{current_month}.csv"
shutil.copy(os.path.join(SOURCE, oee_file), os.path.join(DEST, "oee", oee_file))
print(f"✓ Actualizado: {oee_file}")
```

Programa este script con Task Scheduler (Windows) o cron (Linux) para ejecutarse diariamente.

## 📈 Funcionalidades

### Overview
- KPIs principales: Disponibilidad, Calidad, Rendimiento, OEE
- Métricas de producción: Horas operando, downtime, planeadas
- Métricas de mantenimiento: MTTR, MTBF, Work Requests
- Tendencias mensuales de OEE

### Mantenimiento
- Análisis de tipos de falla (Pareto)
- Top equipos por horas de mantenimiento
- Indicadores de acciones correctivas pendientes
- Tendencias diarias de mantenimiento

### Acciones Correctivas
- Sistema completo de seguimiento de acciones
- Estados: Abierta, En Progreso, Cerrada
- Alertas de vencimiento
- Búsqueda y filtrado avanzado

### Detalle por Centro de Trabajo
- OEE por parte/producto
- Métricas específicas (MTTR/MTBF)
- Work requests recientes
- Equipment logs

## 🔧 Troubleshooting

### Error: "Module not found"
```bash
pip install --upgrade -r requirements.txt
```

### Error: "Missing required file"
Verifica que todos los CSV estén en la carpeta `data/` con los nombres correctos.

### Error: "Missing columns"
Verifica que los CSV tengan exactamente las columnas especificadas en la sección "Exportar Datos desde Plex".

### Los datos no se ven
1. Verifica que los archivos CSV no estén vacíos
2. Revisa la pestaña "Data Source & Quality" en Overview
3. Usa el botón "Reload data" en el sidebar

## 📞 Soporte

Para preguntas o problemas, contacta a:
- IT Support: [email]
- Mantenimiento: [email]

## 📝 Changelog

### v1.0 (Template) - 2025-01-13
- Estructura base del dashboard
- Integración lista para Plex
- Sistema de acciones correctivas
- Documentación completa