# setup_project.py
"""
Script de inicialización del proyecto Dashboard SSI
Crea la estructura de carpetas y archivos placeholder necesarios
"""

import os

def create_directory(path):
    """Crea un directorio si no existe"""
    if not os.path.exists(path):
        os.makedirs(path)
        print(f"✓ Creada carpeta: {path}")
    else:
        print(f"  Carpeta ya existe: {path}")

def create_placeholder_file(path, content=""):
    """Crea un archivo placeholder si no existe"""
    if not os.path.exists(path):
        with open(path, 'w') as f:
            f.write(content)
        print(f"✓ Creado archivo: {path}")
    else:
        print(f"  Archivo ya existe: {path}")

def main():
    print("=" * 60)
    print("  INICIALIZANDO PROYECTO DASHBOARD SSI")
    print("=" * 60)
    print()
    
    # Crear estructura de carpetas
    print("📁 Creando estructura de carpetas...")
    create_directory("data")
    create_directory("data/oee")
    create_directory("assets")
    print()
    
    # Crear archivos placeholder
    print("📄 Creando archivos placeholder...")
    
    # CSV headers para referencia
    equipment_master_header = "ID,Description,Building,Serial No,Brand,Type,Group,Model,Status,Equipment Priority,Workcenter,Department,Note\n"
    create_placeholder_file("data/equipment_master.csv", equipment_master_header)
    
    oee_header = "Part,Workcenter,Shift,Good Qty,Rejected Qty,Scrap Qty,Production Rate,Operating Hrs,Plan Hrs,DT,Availability,SSI Performance,Quality,SSI OEE,Downtime Reasons Equipment,Downtime Reasons Setup\n"
    create_placeholder_file("data/oee/OEE-TEMPLATE.csv", oee_header)
    
    maintenance_header = "Work Request No,Equipment ID,Department Name,Maintenance Hours,Work Request Description,Failure,Failure Type,Failure Action,Assigned To,Completed Date,Work Request Type\n"
    create_placeholder_file("data/maintenance_failure_summary_all.csv", maintenance_header)
    
    logs_header = "Equipment ID,Equipment Description,Date,Equipment Group,Record Type,Subsystem,Description,Equipment Log Note,Record By,Maintenance Hours,Item Usage Cost\n"
    create_placeholder_file("data/equipment_logs_all.csv", logs_header)
    
    actions_header = "action_id,equipment_name,action_description,owner,created_by,created_date,due_date,status,priority,notes\n"
    create_placeholder_file("data/equipment_actions.csv", actions_header)
    
    # Placeholder para logo
    create_placeholder_file("assets/COLOCA_TU_LOGO_AQUI.txt", 
                           "Guarda tu logo como: logo.png\n"
                           "Formato recomendado: PNG con fondo transparente\n"
                           "Dimensiones: 300x100 px (aproximado)\n")
    
    print()
    print("=" * 60)
    print("  ✅ PROYECTO INICIALIZADO CORRECTAMENTE")
    print("=" * 60)
    print()
    print("Próximos pasos:")
    print()
    print("1️⃣  Exporta los datos desde Plex y guárdalos en data/")
    print("2️⃣  Coloca tu logo en assets/logo.png")
    print("3️⃣  Ejecuta: streamlit run app.py")
    print()
    print("Consulta README.md para más detalles sobre exportación de datos.")
    print()

if __name__ == "__main__":
    main()