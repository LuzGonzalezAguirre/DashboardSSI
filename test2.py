import streamlit as st
import plotly.graph_objects as go
from datetime import datetime, timedelta
from datetime import datetime, timedelta
from datetime import date as DateType 
import pandas as pd
import os
import calendar
from plex_connector import PlexConnector, get_plex_connector
import importlib
import sys
if 'plex_connector' in sys.modules:
    importlib.reload(sys.modules['plex_connector'])
from plex_config import PLEX_CONFIG
from database import (
    init_database, migrate_from_json,
    load_employees, save_employees, add_employee, delete_employee,
    load_attendance_history, save_attendance_record, get_attendance_for_date,
    load_safety_settings, save_safety_settings, update_days_without_incident,
    get_week_key, load_weekly_targets, get_week_targets, save_week_targets,
    get_target_for_date, get_weekly_total_target,
    load_weekly_wip, get_week_wip, save_week_wip, get_wip_for_date,
    load_incidents, save_incidents, add_incident, update_incident_status
)

import io
from reportlab.lib import colors
from reportlab.lib.pagesizes import letter, A4
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer, PageBreak, Image
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import inch
from reportlab.lib.enums import TA_CENTER, TA_LEFT
import plotly.io as pio

import openpyxl
from openpyxl.cell.cell import MergedCell
from openpyxl.utils import get_column_letter

try:
    from improved_pdf_generator import create_ops_daily_pdf_improved
    USE_IMPROVED_PDF = True
except ImportError:
    USE_IMPROVED_PDF = False
    st.warning("Could not import improved PDF generator. Using basic version.")

@st.cache_data(ttl=3600)  # Cache por 1 hora
def get_cached_production_range(_connector, start_date, end_date):
    return _connector.get_production_by_range(start_date, end_date)

@st.cache_data(ttl=600)  # Cache por 10 minutos
def get_cached_earned_labor_hours(_connector, date_str):
    """Cache de Earned Labor Hours para evitar consultas repetidas"""
    return _connector.get_earned_labor_hours(date_str)

@st.cache_data(ttl=600)  # Cache por 10 minutos
def get_cached_yield_by_client(_connector, date_str):
    """Cache de Yield por cliente para evitar consultas repetidas"""
    return _connector.calculate_yield_by_client(date_str)

@st.cache_data(ttl=600)  # Cache por 10 minutos
def get_cached_daily_production_heater_modules(_connector, date_str):
    """Cache de producción diaria de heater modules"""
    return _connector.get_daily_production_heater_modules(date_str)

@st.cache_data(ttl=600)  # Cache por 10 minutos
def get_cached_scrap_cost_by_client(_connector, date_str):
    """Cache de scrap cost por cliente"""
    return _connector.get_scrap_cost_by_client(date_str)

@st.cache_data(ttl=600)  # Cache por 10 minutos
def get_cached_scrap_cogp_percentage(_connector, date_str):
    """Cache de scrap COGP percentage"""
    return _connector.calculate_scrap_cogp_percentage(date_str)

def safe_date_conversion(date_value):
    """
    Safely convert various date inputs to date object
    
    Args:
        date_value: Can be datetime, date, tuple, or None
    
    Returns:
        date object or current date as fallback
    """
    if isinstance(date_value, datetime):
        return date_value.date()
    elif isinstance(date_value, DateType  ):
        return date_value
    elif isinstance(date_value, tuple) and len(date_value) > 0:
        first_elem = date_value[0]
        if isinstance(first_elem, datetime):
            return first_elem.date()
        elif isinstance(first_elem, DateType  ):
            return first_elem
    
    # Fallback to current date
    return datetime.now().date()

def export_to_excel_with_template(selected_date, business_unit, 
                                  volvo_data, volvo_kpis, volvo_wip_actual, volvo_wip_goal, volvo_weekly_target,
                                  cummins_data, cummins_kpis, cummins_wip_actual, cummins_wip_goal, cummins_weekly_target,
                                  days_without_incident, productivity_pct):
    
    template_path = os.path.join(os.path.dirname(__file__), "assets", "template_reporte.xlsx")
    if not os.path.exists(template_path): 
        return None

    try:
        wb = openpyxl.load_workbook(template_path)
        ws = wb.active
        if ws is None: return None
    except Exception: 
        return None

    # --- DATOS GENERALES ---
    ws['E6'] = selected_date.strftime('%m/%d/%Y')  # FECHA DEL REPORTE
    ws['D8'] = days_without_incident               # Días sin accidentes
    ws['D10'] = f"{productivity_pct:.1f}%"         # % De productividad

    # --- LÓGICA PARA VOLVO ---
    if business_unit in ["All", "Volvo"]:
        prod_hoy_v = volvo_data.get(selected_date, {}).get('produced', 0)
        target_hoy_v = volvo_data.get(selected_date, {}).get('target', 0)
        
        ws['E15'] = "VOLVO"
        ws['F15'] = prod_hoy_v
        ws['G15'] = target_hoy_v
        ws['H15'] = f"{volvo_kpis.get('production_actual', 0):.1f}%"
        ws['J15'] = volvo_wip_goal
        ws['K15'] = volvo_wip_actual
        ws['L15'] = f"{volvo_kpis.get('yield_actual', 0):.1f}%"
        ws['M15'] = f"{volvo_kpis.get('scrap_actual', 0):.2f}%"

        days_since_monday = selected_date.weekday()
        monday = selected_date - timedelta(days=days_since_monday)
        
        cum_prod_v = 0
        cum_targ_v = 0
        
        for i in range(5):
            current_day = monday + timedelta(days=i)
            row_idx = 20 + i
            data = volvo_data.get(current_day, {'produced': 0, 'target': 0})
            prod = data.get('produced', 0)
            targ = data.get('target', 0)
            cum_prod_v += prod
            cum_targ_v += targ
            
            row_map = [
                (4, ["Mon", "Tue", "Wed", "Thu", "Fri"][i]),
                (5, current_day.strftime('%m/%d/%Y')),
                (6, prod), (7, targ),
                (8, f"{(prod/targ*100 if targ>0 else 0):.1f}%"),
                (9, cum_prod_v), (10, cum_targ_v),
                (11, f"{(cum_prod_v/cum_targ_v*100 if cum_targ_v>0 else 0):.1f}%"),
                (12, ""),
                (13, f"{(data.get('scrap_cogp_pct', 0)):.2f}%")
            ]
            for col_idx, value in row_map:
                cell = ws.cell(row=row_idx, column=col_idx)
                if not isinstance(cell, MergedCell): cell.value = value

        ws['D25'] = "Total"
        ws['F25'] = cum_prod_v
        ws['G25'] = volvo_weekly_target

    # --- LÓGICA PARA CUMMINS (Inicia en E31) ---
    if business_unit in ["All", "Cummins"]:
        prod_hoy_c = cummins_data.get(selected_date, {}).get('produced', 0)
        target_hoy_c = cummins_data.get(selected_date, {}).get('target', 0)
        
        ws['E31'] = "CUMMINS"
        ws['F31'] = prod_hoy_c
        ws['G31'] = target_hoy_c
        ws['H31'] = f"{cummins_kpis.get('production_actual', 0):.1f}%"
        ws['J31'] = cummins_wip_goal
        ws['K31'] = cummins_wip_actual
        ws['L31'] = f"{cummins_kpis.get('yield_actual', 0):.1f}%"
        ws['M31'] = f"{cummins_kpis.get('scrap_actual', 0):.2f}%"

        days_since_monday = selected_date.weekday()
        monday = selected_date - timedelta(days=days_since_monday)
        
        cum_prod_c = 0
        cum_targ_c = 0
        
        # Tabla Cummins (Asumiendo que empieza en fila 36 para dejar espacio)
        # Ajusta row_idx = 36 + i según tu diseño de Excel
        for i in range(5):
            current_day = monday + timedelta(days=i)
            row_idx = 36 + i 
            data = cummins_data.get(current_day, {'produced': 0, 'target': 0})
            prod = data.get('produced', 0)
            targ = data.get('target', 0)
            cum_prod_c += prod
            cum_targ_c += targ
            
            row_map = [
                (4, ["Mon", "Tue", "Wed", "Thu", "Fri"][i]),
                (5, current_day.strftime('%m/%d/%Y')),
                (6, prod), (7, targ),
                (8, f"{(prod/targ*100 if targ>0 else 0):.1f}%"),
                (9, cum_prod_c), (10, cum_targ_c),
                (11, f"{(cum_prod_c/cum_targ_c*100 if cum_targ_c>0 else 0):.1f}%"),
                (12, ""),
                (13, f"{(data.get('scrap_cogp_pct', 0)):.2f}%")
            ]
            for col_idx, value in row_map:
                cell = ws.cell(row=row_idx, column=col_idx)
                if not isinstance(cell, MergedCell): cell.value = value

        # Total Cummins (Ajusta la fila según corresponda, ej. 41)
        ws['D41'] = "Total"
        ws['F41'] = cum_prod_c
        ws['G41'] = cummins_weekly_target

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    return output

def get_days_without_incident_for_date(report_date):
    """
    Calculate days without incident from last incident date to report date
    
    Args:
        report_date: date object representing the report date
    
    Returns:
        int: Number of days without incident
    """
    safety_settings = load_safety_settings()
    last_incident_date = safety_settings.get('last_incident_date', None)
    
    if not last_incident_date or last_incident_date == 'N/A':
        return 0
    
    try:
        # Convert last incident date string to date object
        incident_date = datetime.strptime(last_incident_date, '%Y-%m-%d').date()
        
        # Ensure report_date is a date object
        if isinstance(report_date, datetime):
            report_date = report_date.date()
        
        # Calculate difference
        days_diff = (report_date - incident_date).days
        
        # Return 0 if report date is before incident date
        return max(0, days_diff)
    except Exception as e:
        st.warning(f"Error calculating days without incident: {e}")
        return 0

def create_ops_daily_pdf(selected_date, business_unit, view_mode, production_data_volvo, 
                         production_data_cummins, kpi_data_volvo, kpi_data_cummins,
                         volvo_weekly_target, cummins_weekly_target):
   
    buffer = io.BytesIO()
    
    # Create PDF document
    doc = SimpleDocTemplate(buffer, pagesize=letter, 
                           rightMargin=0.5*inch, leftMargin=0.5*inch,
                           topMargin=0.75*inch, bottomMargin=0.75*inch)
    
    # Styles
    styles = getSampleStyleSheet()
    title_style = ParagraphStyle(
        'CustomTitle',
        parent=styles['Heading1'],
        fontSize=24,
        textColor=colors.HexColor('#1465BB'),
        spaceAfter=30,
        alignment=TA_CENTER
    )
    
    heading_style = ParagraphStyle(
        'CustomHeading',
        parent=styles['Heading2'],
        fontSize=16,
        textColor=colors.black,
        spaceAfter=12,
        spaceBefore=12
    )
    
    subheading_style = ParagraphStyle(
        'CustomSubHeading',
        parent=styles['Heading3'],
        fontSize=12,
        textColor=colors.HexColor('#1465BB'),
        spaceAfter=8
    )
    
    # PDF content
    story = []
    
    # Main title
    story.append(Paragraph("Ops Daily Report Out Tijuana", title_style))
    story.append(Paragraph(f"Date: {selected_date.strftime('%B %d, %Y')}", styles['Normal']))
    story.append(Paragraph(f"View Mode: {view_mode}", styles['Normal']))
    story.append(Paragraph(f"Business Unit: {business_unit}", styles['Normal']))
    story.append(Spacer(1, 0.3*inch))
    
    # Helper function to create production tables
    def create_production_table(client_name, production_data, weekly_target, kpi_data, business_unit):
        # Client header
        story.append(Paragraph(client_name, heading_style))
        story.append(Spacer(1, 0.1*inch))
        
        # Client KPIs
        kpi_table_data = [
            ['Metric', 'Value', 'Target'],
            ['Production', f"{kpi_data.get('production_actual', 0)}%", f"{kpi_data.get('production_target', 95)}%"],
            ['WIP (Line)', f"{kpi_data.get('wip_actual', 0)}%", f"{kpi_data.get('wip_target', 95)}%"],
            ['Yield', f"{kpi_data.get('yield_actual', 0)}%", f"{kpi_data.get('yield_target', 95)}%"],
            ['Scrap %COGP', f"{kpi_data.get('scrap_actual', 0)}%", f"{kpi_data.get('scrap_target', 95)}%"],
        ]
        
        kpi_table = Table(kpi_table_data, colWidths=[2*inch, 1.5*inch, 1.5*inch])
        kpi_table.setStyle(TableStyle([
            ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#1465BB')),
            ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
            ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
            ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
            ('FONTSIZE', (0, 0), (-1, 0), 12),
            ('BOTTOMPADDING', (0, 0), (-1, 0), 12),
            ('BACKGROUND', (0, 1), (-1, -1), colors.beige),
            ('GRID', (0, 0), (-1, -1), 1, colors.black),
        ]))
        
        story.append(kpi_table)
        story.append(Spacer(1, 0.2*inch))
        
        # Calculate Monday of the week
        days_since_monday = selected_date.weekday()
        monday_date = selected_date - timedelta(days=days_since_monday)
        
        story.append(Paragraph("Production Week", subheading_style))
        
        # Headers
        headers = ['Day', 'Date', 'Produced', 'Target', '%', 
                  'Produced Cumulative', 'Goal Cumulative', '% Cumulative', 'Scrap COGP%']
        
        table_data = [headers]
        
        # Data
        day_names = ['Mon', 'Tue', 'Wed', 'Thu', 'Fri']
        cumulative_produced = 0
        cumulative_target = 0
        
        for i in range(5):
            day_date = monday_date + timedelta(days=i)
            
            # Get daily target from JSON configuration
            daily_target = get_target_for_date(day_date, business_unit)
            
            if day_date <= selected_date:
                if day_date in production_data:
                    produced = production_data[day_date]['produced']
                    target = production_data[day_date].get('target', daily_target)
                else:
                    produced = 0
                    target = daily_target
                
                pct = (produced / target * 100) if target > 0 else 0
                cumulative_produced += produced
                cumulative_target += target
                pct_cumulative = (cumulative_produced / cumulative_target * 100) if cumulative_target > 0 else 0
                
                scrap_cogp = 1.24 if i == 0 else 1.46 if i == 1 else 0
                
                row = [
                    day_names[i],
                    day_date.strftime('%m/%d/%Y'),
                    str(produced),
                    str(target),
                    f'{pct:.1f}%',
                    str(cumulative_produced),
                    str(cumulative_target),
                    f'{pct_cumulative:.1f}%',
                    f'{scrap_cogp:.2f}%'
                ]
            else:
                row = [day_names[i], day_date.strftime('%m/%d/%Y'), '', str(daily_target), 
                      '', '', '', '', '']
            
            table_data.append(row)
        
        # Total row
        total_pct = (cumulative_produced / weekly_target * 100) if weekly_target > 0 else 0
        table_data.append(['Total', '', str(cumulative_produced), str(weekly_target), 
                          f'{total_pct:.1f}%', '', '', '', ''])
        
        # Create table
        prod_table = Table(table_data, colWidths=[0.6*inch, 0.9*inch, 0.7*inch, 0.6*inch, 
                                                  0.5*inch, 0.8*inch, 0.8*inch, 0.7*inch, 0.7*inch])
        
        prod_table.setStyle(TableStyle([
            ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#d1d5db')),
            ('TEXTCOLOR', (0, 0), (-1, 0), colors.black),
            ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
            ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
            ('FONTSIZE', (0, 0), (-1, 0), 9),
            ('FONTSIZE', (0, 1), (-1, -1), 8),
            ('BOTTOMPADDING', (0, 0), (-1, 0), 8),
            ('BACKGROUND', (0, -1), (-1, -1), colors.HexColor('#f3f4f6')),
            ('FONTNAME', (0, -1), (-1, -1), 'Helvetica-Bold'),
            ('GRID', (0, 0), (-1, -1), 0.5, colors.black),
        ]))
        
        story.append(prod_table)
        story.append(Spacer(1, 0.3*inch))
    
    # Generate sections by Business Unit
    if business_unit == "Volvo":
        create_production_table("VOLVO", production_data_volvo, volvo_weekly_target, kpi_data_volvo, "Volvo")
    elif business_unit == "Cummins":
        create_production_table("CUMMINS", production_data_cummins, cummins_weekly_target, kpi_data_cummins, "Cummins")
    elif business_unit == "All":
        create_production_table("VOLVO", production_data_volvo, volvo_weekly_target, kpi_data_volvo, "Volvo")
        story.append(PageBreak())
        create_production_table("CUMMINS", production_data_cummins, cummins_weekly_target, kpi_data_cummins, "Cummins")
    
    # Build PDF
    doc.build(story)
    
    buffer.seek(0)
    return buffer
# ============================================================================
# PAGE CONFIGURATION - Must be first Streamlit command
# ============================================================================
st.set_page_config(
    page_title="SSI Dashboard",
        layout="wide",
    initial_sidebar_state="expanded"
)


VOLVO_WORKCENTERS = [
    "HM Ensamble Frontal 2",
    "HM Ensamble Final 2"
]

# Migrate JSON data to SQLite on first run (if needed)
if 'db_migrated' not in st.session_state:
    try:
        migrated = migrate_from_json()
        if migrated:
            st.session_state.db_migrated = True
            st.toast(f"Datos migrados a SQLite: {', '.join(migrated)}")
        else:
            st.session_state.db_migrated = True
    except Exception as e:
        st.session_state.db_migrated = False

# ============================================================================
# WORKCENTER FUNCTIONS (PLEX QUERY)
# ============================================================================
def get_workcenters_from_plex():
    """Query workcenters from Plex database"""
    try:
        if st.session_state.get('plex_connected') and st.session_state.get('plex_connector'):
            query = """
                SELECT Workcenter_Code, Workcenter_Key
                FROM Part_v_Workcenter
                WHERE Plexus_Customer_No = 306713
                    AND Active = 1
                ORDER BY Workcenter_Code
            """
            with st.session_state.plex_connector.connect() as conn:
                df = pd.read_sql(query, conn)
            if df is not None and not df.empty:
                return ["All Workcenters"] + df['Workcenter_Code'].tolist()
    except Exception as e:
        st.error(f"Error fetching workcenters: {e}")
    return ["All Workcenters"]

# ============================================================================
# PLEX CONNECTION INITIALIZATION
# ============================================================================
# Get credentials from config
dsn = PLEX_CONFIG["dsn"]
username = PLEX_CONFIG["username"]
password = PLEX_CONFIG["password"]

# Initialize session state for connection
if 'plex_connected' not in st.session_state:
    st.session_state.plex_connected = False
if 'plex_connector' not in st.session_state:
    st.session_state.plex_connector = None
if 'connection_message' not in st.session_state:
    st.session_state.connection_message = ""

# Auto-connect on first load
if not st.session_state.plex_connected:
    try:
        with st.spinner("Connecting to Plex CloudPlex..."):
            st.session_state.plex_connector = get_plex_connector(
                dsn=dsn,
                username=username,
                password=password
            )
            
            success, message = st.session_state.plex_connector.test_connection()
            
            if success:
                st.session_state.plex_connected = True
                st.session_state.connection_message = f" {message}"
            else:
                st.session_state.plex_connected = False
                st.session_state.connection_message = f" Connection failed: {message}"
                
    except Exception as e:
        st.session_state.plex_connected = False
        st.session_state.connection_message = f" Connection error: {str(e)}"

def normalize_date_input(date_value):
    """Normalize st.date_input return value to a single date object"""
    if isinstance(date_value, tuple):
        return date_value[0] if date_value else datetime.now().date()
    return date_value if date_value else datetime.now().date()

# ============================================================================
# CUSTOM CSS - VRS1 Light Industrial Style
# ============================================================================
st.markdown(
    """
<style>

#MainMenu {visibility: hidden;}
header {visibility: hidden;}
footer {visibility: hidden;}

/* Layout tightening */
.block-container { padding-top: 1.0rem; padding-bottom: 1.0rem; }

/* Headings */
h1, h2, h3 { letter-spacing: 0.2px; }
small, .caption { color: #6b7280; }

/* KPI cards */
.kpi-grid { display: grid; grid-template-columns: repeat(auto-fit, minmax(200px, 1fr)); gap: 16px; }
.kpi-card {
  border: 1px solid #e5e7eb;
  border-radius: 14px;
  padding: 16px 18px;
  background: #ffffff;
  transition: all 0.2s ease;
}
.kpi-card:hover { box-shadow: 0 4px 12px rgba(0,0,0,0.08); }
.kpi-card-critical { background: rgba(59, 130, 246, 0.03); border-color: rgba(59, 130, 246, 0.15); }
.kpi-card-maint { background: rgba(59, 130, 246, 0.02); border-color: rgba(59, 130, 246, 0.2); }
.kpi-title { font-size: 14px; color: #6b7280; margin-bottom: 8px; font-weight: 600; }
.kpi-value { font-size: 32px; font-weight: 700; color: #111827; line-height: 1.2; }
.kpi-sub { font-size: 13px; color: #6b7280; margin-top: 6px; }
.kpi-section-header { font-size: 13px; font-weight: 700; color: #374151; text-transform: uppercase; letter-spacing: 0.05em; margin-top: 20px; margin-bottom: 12px; padding-bottom: 8px; border-bottom: 2px solid #f3f4f6; }

/* Section divider */
.section { margin-top: 18px; padding-top: 6px; border-top: 1px solid #f3f4f6; }

/* Dataframes a bit more compact */
div[data-testid="stDataFrame"] { border: 1px solid #e5e7eb; border-radius: 12px; overflow: hidden; }

/* Production block styling */
.production-block {
    border: 1px solid #e5e7eb;
    border-radius: 0.5rem;
    overflow: hidden;
    margin-bottom: 1rem;
}

.production-header {
    background-color: #1465BB;
    color: white;
    padding: 0.75rem 1rem;
    font-weight: 600;
    font-size: 1.125rem;
}

.production-content {
    padding: 1rem;
    background: white;
}

/* Sidebar styling */
section[data-testid="stSidebar"] {
    background-color: #f9fafb;
}

/* Tab styling */
.stTabs [data-baseweb="tab-list"] {
    gap: 0.5rem;
    background-color: white;
    padding: 0.5rem;
    border-bottom: 2px solid #e5e7eb;
}

.stTabs [data-baseweb="tab"] {
    padding: 0.5rem 1.5rem;
    background-color: transparent;
    border-radius: 0.375rem;
    color: #6b7280;
    font-weight: 500;
}

.stTabs [aria-selected="true"] {
    background-color: #1465BB;
    color: white;
}

/* Button styling */
.stButton > button {
    background-color: #1465BB;
    color: white;
    border: none;
    padding: 0.5rem 1rem;
    border-radius: 0.375rem;
    font-weight: 500;
}

/* Hide streamlit branding */
#MainMenu {visibility: hidden;}
footer {visibility: hidden;}
</style>
""",
    unsafe_allow_html=True,
)
st.markdown("""
<style>
/* Personalizar el expander */
.streamlit-expanderHeader {
    background-color: #000000 !important;
    color: white !important;
    font-size: 1.5rem !important;
    font-weight: 700 !important;
    border-radius: 8px;
    padding: 0.75rem !important;
}

.streamlit-expanderHeader:hover {
    background-color: #0f4d96 !important;
}

.streamlit-expanderHeader svg {
    fill: white !important;
}
</style>
""", unsafe_allow_html=True)
# ============================================================================
# KPI CARD FUNCTION - VRS1 Style
# ============================================================================

def kpi_card(title: str, value: str, sub: str = "", style: str = "", target: str = "", actual_val: float | None = None, direction: str = "higher_better"):
    """
    Render a KPI card with optional target indicator and bullet chart.
    
    Parameters:
    - title: KPI name
    - value: displayed value (e.g., "85.3%")
    - sub: subtitle/source (e.g., "Plex-Rollup")
    - style: CSS class (e.g., "kpi-card-critical")
    - target: target specification (e.g., ">89%" or "<7")
    - actual_val: numeric actual value for bullet indicator
    - direction: "higher_better" (default) or "lower_better" for MTTR/MTBF
    """
    style_class = f"kpi-card {style}" if style else "kpi-card"
    bullet_html = ""
    
    if target and actual_val is not None:
        import re
        target_match = re.search(r'([><]=?)\s*(\d+(?:\.\d+)?)', target)
        if target_match:
            operator = target_match.group(1) or ">"
            target_num = float(target_match.group(2))
            
            # Determine if target is met based on operator
            meets_target = False
            if operator == ">" and actual_val > target_num:
                meets_target = True
            elif operator == "<" and actual_val < target_num:
                meets_target = True
            elif operator == ">=" and actual_val >= target_num:
                meets_target = True
            elif operator == "<=" and actual_val <= target_num:
                meets_target = True
            
            # Colors based on performance
            status_icon = " "
            status_color = "#2ca02c" if meets_target else "#ef4444"
            bar_color = "#2ca02c" if meets_target else "#ef4444"
            
            # Determine normalized value for bullet bar (0-100 scale)
            is_percentage = "%" in str(value)
            if is_percentage:
                normalized_actual = min(max(actual_val, 0), 100)
                target_position = min(max(target_num, 0), 100)
            else:
                max_val = max(actual_val, target_num) if target_num > 0 else actual_val
                normalized_actual = (actual_val / max_val * 100) if max_val > 0 else 0
                target_position = (target_num / max_val * 100) if max_val > 0 else 0
            
            # Calculate delta
            delta = actual_val - target_num
            delta_sign = "+" if delta >= 0 else ""
            delta_label = f"{delta_sign}{delta:.1f}" + (" pp" if is_percentage else " hrs")
            
            # Build bullet chart HTML
            bullet_html = f'<div style="margin-top:10px;"><div style="position:relative;height:24px;background:#e5e7eb;border-radius:4px;overflow:hidden;margin-bottom:4px;"><div style="position:absolute;height:100%;background:{bar_color};width:{normalized_actual}%;top:0;left:0;border-radius:4px 0 0 4px;"></div><div style="position:absolute;height:100%;width:3px;background:#374151;left:{target_position}%;top:0;z-index:10;"></div></div><div style="display:flex;justify-content:space-between;align-items:center;font-size:10px;color:#6b7280;margin-top:4px;"><span><b>Actual:</b> {actual_val:.1f}</span><span><b>Target:</b> {target_num:.1f}</span><span style="color:{status_color};font-weight:bold;">{status_icon} {delta_label}</span></div></div>'
    
    html_card = f'<div class="{style_class}"><div class="kpi-title">{title}</div><div class="kpi-value">{value}</div><div class="kpi-sub">{sub}</div>{bullet_html}</div>'
    st.markdown(html_card, unsafe_allow_html=True)

def kpi_section(title: str):
    """Display a section header for KPI grouping."""
    st.markdown(
        f'<div class="kpi-section-header">{title}</div>',
        unsafe_allow_html=True,
    )

# ============================================================================
# DATA FUNCTIONS (Mock data structured for easy replacement)
# ============================================================================

def get_overview_kpis():
    """Get KPIs for Overview tab"""
    return {
        'overall_productivity': {'value': 94.5, 'target': 95, 'unit': '%', 'subtitle': 'of 95%'},
        'production_efficiency': {'value': 98.2, 'target': 95, 'unit': '%', 'subtitle': 'of 95%'},
        'quality_rate': {'value': 96.8, 'target': 97, 'unit': '%', 'subtitle': 'of 97%'},
        'on_time_delivery': {'value': 92.1, 'target': 95, 'unit': '%', 'subtitle': 'of 95%'},
        'units_produced': {'value': 12458, 'target': 13000, 'unit': 'units', 'subtitle': '95.8% of target'},
        'scrap_rate': {'value': 2.4, 'target': 3, 'unit': '%', 'subtitle': '< 3%'},
        'wip_inventory': {'value': 1245, 'target': 1500, 'unit': 'units', 'subtitle': '83% of goal'},
        'safety_days': {'value': 127, 'unit': 'days', 'subtitle': 'Days without incident'},
        'attendance_rate': {'value': 97.5, 'target': 100, 'unit': '%', 'subtitle': 'of 100%'}
    }

def get_ops_daily_kpis():
    """Get KPIs for Ops Daily Report tab"""
    return {
        'overall_productivity': {'value': 94.5, 'target': 95},
        'produced': {'value': 12458, 'target': 13000},
        'cumulative_scrap': {'value': 312, 'target': 12458, 'subtitle': '2.4% COGP'},
        'productivity_pct': {'value': 94.5, 'target': 100},
        'plan_vs_target': {'value': 95.8, 'target': 100},
        'produced_vs_target': {'value': 12458, 'target': 13000},
        'cumulative_produced': {'value': 156240, 'target': 160000},
        'scrap_cogp': {'value': 2.4, 'target': 3},
        'yield_rate': {'value': 97.6, 'target': 100},
        'wip_goal_vs_actual': {'value': 1245, 'target': 1500, 'subtitle': '83% of goal'},
        'wip_yield_rate': {'value': 96.8, 'target': 100}
    }

def get_production_blocks():
    """Get production data by client/line"""
    return [
        {
            'client': 'VOLVO',
            'produced': 5240,
            'target': 5500,
            'wip_goal': 600,
            'wip_actual': 520,
            'yield_rate': 97.2,
            'scrap_cogp': 2.1,
            'comments': 'Production running smoothly. Minor delay in morning shift resolved.'
        },
        {
            'client': 'CUMMINS',
            'produced': 4180,
            'target': 4500,
            'wip_goal': 550,
            'wip_actual': 480,
            'yield_rate': 96.8,
            'scrap_cogp': 2.8,
            'comments': 'Tool change required on Line 3. Back to full capacity.'
        }
    ]

def get_production_history():
    """Get daily production history table data"""
    return pd.DataFrame([
        {'day': 'Monday', 'date': '2024-01-15', 'produced': 12458, 'target': 13000, 'produced_cum': 12458, 'target_cum': 13000},
        {'day': 'Tuesday', 'date': '2024-01-16', 'produced': 13124, 'target': 13000, 'produced_cum': 25582, 'target_cum': 26000},
        {'day': 'Wednesday', 'date': '2024-01-17', 'produced': 12890, 'target': 13000, 'produced_cum': 38472, 'target_cum': 39000},
        {'day': 'Thursday', 'date': '2024-01-18', 'produced': 13256, 'target': 13000, 'produced_cum': 51728, 'target_cum': 52000},
        {'day': 'Friday', 'date': '2024-01-19', 'produced': 12734, 'target': 13000, 'produced_cum': 64462, 'target_cum': 65000}
    ])

def get_safety_incidents():
    """Get safety incident data from JSON"""
    incidents = load_incidents()
    if not incidents:
        return pd.DataFrame(columns=['id', 'date', 'time', 'type', 'description', 'severity', 'status', 'area'])
    return pd.DataFrame(incidents)

def get_employee_attendance(selected_date=None):
    """Get employee attendance data (from JSON or create from employees list)"""
    if selected_date is None:
        selected_date = datetime.now().strftime('%Y-%m-%d')

    employees = load_employees()
    existing_attendance = get_attendance_for_date(selected_date)

    # Create attendance dict for quick lookup
    attendance_dict = {rec['employee_id']: rec for rec in existing_attendance}

    # Build dataframe
    attendance_data = []
    for emp in employees:
        emp_id = emp['id']
        if emp_id in attendance_dict:
            # Use existing record (including hours)
            rec = attendance_dict[emp_id]
            attendance_data.append({
                'id': emp_id,
                'name': emp['name'],
                'department': emp.get('department', ''),
                'turno': emp.get('turno', 'A'),
                'status': rec['status'],
                'shift': rec['shift'],
                'hours': rec.get('hours', 12.0)
            })
        else:
            # Default to Present/Full with 12 hours
            attendance_data.append({
                'id': emp_id,
                'name': emp['name'],
                'department': emp.get('department', ''),
                'turno': emp.get('turno', 'A'),
                'status': 'Present',
                'shift': 'Full',
                'hours': 12.0
            })

    return pd.DataFrame(attendance_data)
# ============================================================================
# TAB CONTENT FUNCTIONS
# ============================================================================

def render_overview_tab():
    """Render the Overview tab content"""
    st.subheader("Overview")
    st.caption("High-level KPI overview of plant performance")
    


def render_client_block(client_name: str, selected_date, monday_date, production_data: dict,
                        kpi_data: dict, weekly_target: int, unique_key: str = "", view_mode: str = "Daily",
                        wip_actual: int = 0, wip_goal: int = 0, date_range=None, business_unit: str = "Volvo"):
    """
    Render a complete client block: Header + KPIs + Table + Charts

    Args:
        client_name: Client name (VOLVO, CUMMINS, etc.)
        selected_date: Selected date
        monday_date: Monday of the week
        production_data: Dictionary with production data by date
        kpi_data: Dictionary with KPI data (production, wip, yield, scrap)
        weekly_target: Total weekly target
        unique_key: Suffix for Streamlit keys (avoids duplicates)
        view_mode: View mode (Daily, Weekly, Month)
        wip_actual: Actual WIP value
        wip_goal: WIP goal value
        date_range: Date range selected by user (for Month mode)
        business_unit: Business unit name for getting daily targets (Volvo, Cummins, etc.)
    """
    def ensure_date_object(date_value):
        """Convert datetime or date to date object"""
        if isinstance(date_value, datetime):
            return date_value.date()
        elif isinstance(date_value, date):
            return date_value
        else:
            return datetime.now().date()  # fallback
    
    # Safety check: ensure weekly_target is not None
    if weekly_target is None:
        weekly_target = 2250  # Default weekly target
    
    # Client header
    st.markdown(f"""
    <div style="margin-bottom: 1.5rem;">
        <div style="border-bottom: 3px solid #000000; padding-bottom: 0.5rem; margin-bottom: 1rem;">
            <span style="font-size: 1.25rem; font-weight: 700; color: #000000;">{client_name}</span>
        </div>
    </div>
    """, unsafe_allow_html=True)

    # Extract KPI data
    production_actual = kpi_data.get('production_actual', 0)
    production_target = kpi_data.get('production_target', 95.0)

    yield_actual = kpi_data.get('yield_actual', 0)
    yield_target = kpi_data.get('yield_target', 95.0)

    scrap_actual = kpi_data.get('scrap_actual', 0)
    scrap_target = kpi_data.get('scrap_target', 95.0)
    
    # Calculate progress percentages for visual bars
    production_pct = min(production_actual, 100)
    wip_pct = min(wip_actual, 100) if wip_actual > 0 else 0
    yield_pct = min(yield_actual, 100)
    scrap_display_pct = min((scrap_target / max(scrap_actual, 0.01) * 100), 100) if scrap_actual > 0 else 100
    
    # Calculate deltas
    production_delta = production_actual - production_target
    yield_delta = yield_actual - yield_target
    scrap_delta = scrap_actual - scrap_target
    
    # Determine colors based on performance (3-color system: green, yellow, red)
    if production_actual >= production_target:
        production_color = '#10b981'
    elif production_actual >= 95:
        production_color = '#fbbf24'
    else:
        production_color = '#ef4444'
    
    production_delta_color = '#10b981' if production_delta >= 0 else '#fbbf24' if production_delta >= -5 else '#ef4444'
    
    if yield_actual >= yield_target:
        yield_color = '#10b981'
    elif yield_actual >= 95:
        yield_color = '#fbbf24'
    else:
        yield_color = '#ef4444'
    
    yield_delta_color = '#10b981' if yield_delta >= 0 else '#fbbf24' if yield_delta >= -3 else '#ef4444'
    
    if scrap_actual <= scrap_target:
        scrap_color = '#10b981'
    elif scrap_actual <= 3.0:
        scrap_color = '#fbbf24'
    else:
        scrap_color = '#ef4444'
    
    scrap_delta_color = '#10b981' if scrap_delta <= 0 else '#fbbf24' if scrap_delta <= 1 else '#ef4444'

    # Grid de 4 KPIs
    col1, col2, col3, col4 = st.columns(4)

    with col1:
        st.markdown(f"""
        <div style="border: 1px solid #d1d5db; border-radius: 8px; padding: 1rem; background-color: white;">
            <div style="font-size: 0.875rem; color: #6b7280; margin-bottom: 0.5rem;">Production</div>
            <div style="font-size: 1.75rem; font-weight: 700; color: #000000; margin-bottom: 0.75rem;">{production_actual:.1f}%</div>
            <div style="width: 100%; height: 20px; background-color: #e5e7eb; border-radius: 4px; overflow: hidden; margin-bottom: 0.5rem; position: relative;">
                <div style="height: 100%; width: {production_pct}%; background-color: {production_color};"></div>
                <div style="position: absolute; height: 100%; width: 3px; background-color: #374151; left: {production_target}%; top: 0;"></div>
            </div>
            <div style="display: flex; justify-content: space-between; font-size: 0.75rem; color: #6b7280;">
                <span>Actual: {production_actual:.1f}%</span>
                <span>Target: {production_target:.0f}%</span>
                <span style="color: {production_delta_color};">{production_delta:+.1f} pp</span>
            </div>
        </div>
        """, unsafe_allow_html=True)

    with col2:
        wip_percentage = (wip_actual / wip_goal * 100) if wip_goal > 0 else 0
        wip_progress_bar = min(wip_percentage, 100)
        
        if wip_actual <= wip_goal * 0.8:
            wip_color = '#10b981'
        elif wip_actual <= wip_goal:
            wip_color = '#fbbf24'
        else:
            wip_color = '#ef4444'
        
        st.markdown(f"""
        <div style="border: 1px solid #d1d5db; border-radius: 8px; padding: 1rem; background-color: white;">
            <div style="font-size: 0.875rem; color: #6b7280; margin-bottom: 0.5rem;">WIP (Line)</div>
            <div style="font-size: 1.75rem; font-weight: 700; color: #000000; margin-bottom: 0.75rem;">{wip_actual}</div>
            <div style="width: 100%; height: 20px; background-color: #e5e7eb; border-radius: 4px; overflow: hidden; margin-bottom: 0.5rem; position: relative;">
                <div style="height: 100%; width: {wip_progress_bar}%; background-color: {wip_color};"></div>
                <div style="position: absolute; height: 100%; width: 3px; background-color: #374151; left: 100%; top: 0;"></div>
            </div>
            <div style="display: flex; justify-content: space-between; font-size: 0.75rem; color: #6b7280;">
                <span>Actual: {wip_actual}</span>
                <span>Goal: {wip_goal}</span>
                <span style="color: {wip_color};">{wip_percentage:.1f}%</span>
            </div>
        </div>
        """, unsafe_allow_html=True)

    with col3:
        st.markdown(f"""
        <div style="border: 1px solid #d1d5db; border-radius: 8px; padding: 1rem; background-color: white;">
            <div style="font-size: 0.875rem; color: #6b7280; margin-bottom: 0.5rem;">Yield</div>
            <div style="font-size: 1.75rem; font-weight: 700; color: #000000; margin-bottom: 0.75rem;">{yield_actual:.1f}%</div>
            <div style="width: 100%; height: 20px; background-color: #e5e7eb; border-radius: 4px; overflow: hidden; margin-bottom: 0.5rem; position: relative;">
                <div style="height: 100%; width: {yield_pct}%; background-color: {yield_color};"></div>
                <div style="position: absolute; height: 100%; width: 3px; background-color: #374151; left: {yield_target}%; top: 0;"></div>
            </div>
            <div style="display: flex; justify-content: space-between; font-size: 0.75rem; color: #6b7280;">
                <span>Actual: {yield_actual:.1f}%</span>
                <span>Target: {yield_target:.0f}%</span>
                <span style="color: {yield_delta_color};">{yield_delta:+.1f} pp</span>
            </div>
        </div>
        """, unsafe_allow_html=True)

    with col4:
        st.markdown(f"""
        <div style="border: 1px solid #d1d5db; border-radius: 8px; padding: 1rem; background-color: white;">
            <div style="font-size: 0.875rem; color: #6b7280; margin-bottom: 0.5rem;">Scrap %COGP</div>
            <div style="font-size: 1.75rem; font-weight: 700; color: #000000; margin-bottom: 0.75rem;">{scrap_actual:.2f}%</div>
            <div style="width: 100%; height: 20px; background-color: #e5e7eb; border-radius: 4px; overflow: hidden; margin-bottom: 0.5rem; position: relative;">
                <div style="height: 100%; width: {scrap_display_pct}%; background-color: {scrap_color};"></div>
                <div style="position: absolute; height: 100%; width: 3px; background-color: #374151; left: 50%; top: 0;"></div>
            </div>
            <div style="display: flex; justify-content: space-between; font-size: 0.75rem; color: #6b7280;">
                <span>Actual: {scrap_actual:.2f}%</span>
                <span>Target: &lt; {scrap_target:.0f}%</span>
                <span style="color: {scrap_delta_color};">{scrap_delta:+.2f} pp</span>
            </div>
        </div>
        """, unsafe_allow_html=True)

    st.markdown('<div class="section"></div>', unsafe_allow_html=True)
    
    # ==================================================================================
    # DYNAMIC DAY DETECTION - Detect which days have data
    # ==================================================================================
    
    # Generate dates based on view mode
    # Generate dates based on view mode
    if view_mode == "Month":
        # Month mode: show data for each month in the selected date range
        # Extract start and end dates from date_range and convert to date objects
        
        # Initialize with selected_date as fallback
        range_start = selected_date
        range_end = selected_date
        
        # Handle date_range conversion
        if date_range is not None:
            if isinstance(date_range, tuple):
                if len(date_range) >= 2:
                    # Extract from tuple
                    temp_start = date_range[0]
                    temp_end = date_range[1]
                    
                    # Convert first element
                    if isinstance(temp_start, datetime):
                        range_start = temp_start.date()
                    elif isinstance(temp_start, DateType ):
                        range_start = temp_start
                    
                    # Convert second element
                    if isinstance(temp_end, datetime):
                        range_end = temp_end.date()
                    elif isinstance(temp_end, DateType ):
                        range_end = temp_end
                elif len(date_range) >= 1:
                    # Single element tuple
                    temp = date_range[0]
                    if isinstance(temp, datetime):
                        range_start = temp.date()
                    elif isinstance(temp, DateType ):
                        range_start = temp
            elif isinstance(date_range, datetime):
                # Single datetime object
                range_start = date_range.date()
            elif isinstance(date_range, DateType ):
                # Single date object
                range_start = date_range
        
        week_dates = []
        
        # Start from the first day of the start month
        current_month_start = range_start.replace(day=1)
        
        # Generate data for each month in the range
        while current_month_start <= range_end:
            # Calculate last day of current month
            _, last_day = calendar.monthrange(current_month_start.year, current_month_start.month)
            month_end = current_month_start.replace(day=last_day)
            
            # Format month name (e.g., "Jan", "Feb", "Mar")
            month_name = current_month_start.strftime('%b')
            
            week_dates.append({
                'day': month_name,
                'date': current_month_start,
                'date_end': month_end,
                'date_str': f"{current_month_start.strftime('%m/%d')} - {month_end.strftime('%m/%d')}"
            })
            
            # Move to next month
            if current_month_start.month == 12:
                current_month_start = current_month_start.replace(year=current_month_start.year + 1, month=1, day=1)
            else:
                current_month_start = current_month_start.replace(month=current_month_start.month + 1, day=1)
        
        day_names = [wd['day'] for wd in week_dates]
        
        # Create title with year range
        start_year = range_start.year
        end_year = range_end.year
        
        if start_year == end_year:
            table_title = f"Production Months - {client_name} ({start_year})"
        else:
            table_title = f"Production Months - {client_name} ({start_year}-{end_year})"

    elif view_mode == "Weekly":
        # Weekly mode logic (unchanged)
        first_day_of_month = selected_date.replace(day=1)
        _, days_in_month = calendar.monthrange(selected_date.year, selected_date.month)
        last_day_of_month = selected_date.replace(day=days_in_month)

        week_dates = []
        current_date = first_day_of_month
        weeks_added = 0

        while current_date <= last_day_of_month and weeks_added < 6:
            days_since_monday = current_date.weekday()
            week_start = current_date - timedelta(days=days_since_monday)
            week_end = week_start + timedelta(days=4)
            week_number = week_start.isocalendar()[1]
            week_name = f"WK{week_number}"

            week_dates.append({
                'day': week_name,
                'date': week_start,
                'date_end': week_end,
                'date_str': f"{week_start.strftime('%m/%d')} - {week_end.strftime('%m/%d')}"
            })

            current_date = week_start + timedelta(days=7)
            weeks_added += 1

        day_names = [wd['day'] for wd in week_dates]
        table_title = f"Production Month - {client_name} ({selected_date.strftime('%B %Y')})"
    else:
        # ==================================================================================
        # DAILY MODE - DYNAMIC DAY DETECTION
        # Always show Mon-Fri, add Sat/Sun only if they have production data
        # ==================================================================================

        week_dates = []
        all_day_names = ['Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat', 'Sun']

        # Check all 7 days of the week
        for i in range(7):
            day_date = monday_date + timedelta(days=i)

            # Check if this date has production data
            has_data = day_date in production_data
            has_production = has_data and production_data[day_date].get('produced', 0) > 0
            is_past_or_today = day_date <= selected_date
            is_weekday = i < 5  # Mon-Fri

            # Include day if:
            # - It's a weekday (Mon-Fri) AND (has data OR is past/today)
            # - OR it's a weekend (Sat/Sun) AND has actual production > 0
            if (is_weekday and (has_data or is_past_or_today)) or (not is_weekday and has_production):
                week_dates.append({
                    'day': all_day_names[i],
                    'date': day_date,
                    'date_str': day_date.strftime('%m/%d/%Y'),
                    'has_data': has_data
                })

        day_names = [wd['day'] for wd in week_dates]
        table_title = f"Production Week - {client_name}"

    # Expander para la tabla de Production
    with st.expander(table_title, expanded=False):
        # Construir tabla HTML
        table_parts = []
        table_parts.append('''
        <div style="margin-bottom: 1.5rem;">
            <table style="width: 100%; border-collapse: collapse; border: 1px solid #000000;">
                <thead>
                    <tr style="background-color: #d1d5db;">
                        <th style="border: 1px solid #000000; padding: 0.75rem; text-align: center; font-weight: 700;" colspan="2">Production</th>
                        <th style="border: 1px solid #000000; padding: 0.75rem; text-align: center; background-color: #c7d2fe;">Produced</th>
                        <th style="border: 1px solid #000000; padding: 0.75rem; text-align: center; background-color: #c7d2fe;">Target</th>
                        <th style="border: 1px solid #000000; padding: 0.75rem; text-align: center; background-color: #c7d2fe;">%</th>
                        <th style="border: 1px solid #000000; padding: 0.75rem; text-align: center; background-color: #c7d2fe;">Produced Cumulative</th>
                        <th style="border: 1px solid #000000; padding: 0.75rem; text-align: center; background-color: #c7d2fe;">Goal Cumulative</th>
                        <th style="border: 1px solid #000000; padding: 0.75rem; text-align: center; background-color: #c7d2fe;">%</th>
                        <th style="border: 1px solid #000000; padding: 0.75rem; text-align: center; background-color: #fef3c7;">Cumulative Scrap COGP%<br><span style="font-size: 0.75rem;">Goal &lt; 2%</span></th>
                    </tr>
                </thead>
                <tbody>
        ''')

        cumulative_produced = 0
        cumulative_target = 0
        cumulative_scrap_cost = 0 
        cumulative_cogp_cost = 0   

        # Rest of the table logic continues as before...
        # (The table generation code remains the same, just using the dynamic week_dates)

        for day_info in week_dates:
            day = day_info['day']
            date = day_info['date']
            date_str = day_info['date_str']

            if view_mode == "Daily":
                # Daily Mode - use daily targets from JSON configuration
                day_target = get_target_for_date(date, business_unit)

                if date <= selected_date:
                    if date in production_data:
                        produced = production_data[date]['produced']
                        target = production_data[date].get('target', day_target)
                    else:
                        produced = 0
                        target = day_target

                    pct = (produced / target * 100) if target > 0 else 0
                    cumulative_produced += produced
                    cumulative_target += target
                    pct_cumulative = (cumulative_produced / cumulative_target * 100) if cumulative_target > 0 else 0

                    if pct >= 100:
                        bg_color = '#86efac'
                    elif pct >= 75:
                        bg_color = '#fde047'
                    else:
                        bg_color = '#fca5a5'

                    if pct_cumulative >= 100:
                        bg_color_cum = '#86efac'
                    elif pct_cumulative >= 95:
                        bg_color_cum = '#fde047'
                    else:
                        bg_color_cum = '#fca5a5'

                    if date in production_data:
                        cumulative_scrap_cost += production_data[date].get('scrap_cost', 0)
                        cumulative_cogp_cost += production_data[date].get('cogp_cost', 0)

                    scrap_cogp_cumulative = (cumulative_scrap_cost / cumulative_cogp_cost * 100) if cumulative_cogp_cost > 0 else 0

                    if scrap_cogp_cumulative < 2:
                        bg_color_scrap = '#86efac'
                    elif scrap_cogp_cumulative < 3:
                        bg_color_scrap = '#fde047'
                    else:
                        bg_color_scrap = '#fca5a5'

                    row = '<tr>'
                    row += '<td style="border: 1px solid #000000; padding: 0.75rem; text-align: center; font-weight: 600;">' + day + '</td>'
                    row += '<td style="border: 1px solid #000000; padding: 0.75rem; text-align: center;">' + date_str + '</td>'
                    row += '<td style="border: 1px solid #000000; padding: 0.75rem; text-align: center; font-weight: 600;">' + str(produced) + '</td>'
                    row += '<td style="border: 1px solid #000000; padding: 0.75rem; text-align: center;">' + str(target) + '</td>'
                    row += '<td style="border: 1px solid #000000; padding: 0.75rem; text-align: center; background-color: ' + bg_color + '; font-weight: 600;">' + f'{pct:.1f}' + '%</td>'
                    row += '<td style="border: 1px solid #000000; padding: 0.75rem; text-align: center; font-weight: 600;">' + str(cumulative_produced) + '</td>'
                    row += '<td style="border: 1px solid #000000; padding: 0.75rem; text-align: center;">' + str(cumulative_target) + '</td>'
                    row += '<td style="border: 1px solid #000000; padding: 0.75rem; text-align: center; background-color: ' + bg_color_cum + '; font-weight: 600;">' + f'{pct_cumulative:.1f}' + '%</td>'
                    row += '<td style="border: 1px solid #000000; padding: 0.75rem; text-align: center; background-color: ' + bg_color_scrap + '; font-weight: 600;">' + f'{scrap_cogp_cumulative:.2f}' + '%</td>'
                    row += '</tr>'
                    table_parts.append(row)
                else:
                    # Future day
                    day_target = get_target_for_date(date, business_unit)
                    row = '<tr>'
                    row += '<td style="border: 1px solid #000000; padding: 0.75rem; text-align: center; font-weight: 600;">' + day + '</td>'
                    row += '<td style="border: 1px solid #000000; padding: 0.75rem; text-align: center;">' + date_str + '</td>'
                    row += '<td style="border: 1px solid #000000; padding: 0.75rem; text-align: center;"></td>'
                    row += '<td style="border: 1px solid #000000; padding: 0.75rem; text-align: center;">' + str(day_target) + '</td>'
                    row += '<td style="border: 1px solid #000000; padding: 0.75rem; text-align: center;"></td>'
                    row += '<td style="border: 1px solid #000000; padding: 0.75rem; text-align: center;"></td>'
                    row += '<td style="border: 1px solid #000000; padding: 0.75rem; text-align: center;"></td>'
                    row += '<td style="border: 1px solid #000000; padding: 0.75rem; text-align: center;"></td>'
                    row += '<td style="border: 1px solid #000000; padding: 0.75rem; text-align: center;"></td>'
                    row += '</tr>'
                    table_parts.append(row)

            elif view_mode == "Weekly":
                # Weekly Mode - sum data for each week (Mon-Fri)
                week_start = day_info['date']
                week_end = day_info.get('date_end', week_start + timedelta(days=4))

                # Sum production data for this week
                produced = 0
                target = 0
                week_scrap_cost = 0
                week_cogp_cost = 0

                current_day = week_start
                while current_day <= week_end:
                    if current_day in production_data:
                        produced += production_data[current_day].get('produced', 0)
                        target += production_data[current_day].get('target', 0)
                        week_scrap_cost += production_data[current_day].get('scrap_cost', 0)
                        week_cogp_cost += production_data[current_day].get('cogp_cost', 0)
                    else:
                        # Add target even if no production data
                        target += get_target_for_date(current_day, business_unit)
                    current_day += timedelta(days=1)

                pct = (produced / target * 100) if target > 0 else 0
                cumulative_produced += produced
                cumulative_target += target
                cumulative_scrap_cost += week_scrap_cost
                cumulative_cogp_cost += week_cogp_cost
                pct_cumulative = (cumulative_produced / cumulative_target * 100) if cumulative_target > 0 else 0
                scrap_cogp_cumulative = (cumulative_scrap_cost / cumulative_cogp_cost * 100) if cumulative_cogp_cost > 0 else 0

                # Color coding
                bg_color = '#86efac' if pct >= 100 else '#fde047' if pct >= 75 else '#fca5a5'
                bg_color_cum = '#86efac' if pct_cumulative >= 100 else '#fde047' if pct_cumulative >= 95 else '#fca5a5'
                bg_color_scrap = '#86efac' if scrap_cogp_cumulative < 2 else '#fde047' if scrap_cogp_cumulative < 3 else '#fca5a5'

                row = '<tr>'
                row += '<td style="border: 1px solid #000000; padding: 0.75rem; text-align: center; font-weight: 600;">' + day + '</td>'
                row += '<td style="border: 1px solid #000000; padding: 0.75rem; text-align: center;">' + date_str + '</td>'
                row += '<td style="border: 1px solid #000000; padding: 0.75rem; text-align: center; font-weight: 600;">' + str(produced) + '</td>'
                row += '<td style="border: 1px solid #000000; padding: 0.75rem; text-align: center;">' + str(target) + '</td>'
                row += '<td style="border: 1px solid #000000; padding: 0.75rem; text-align: center; background-color: ' + bg_color + '; font-weight: 600;">' + f'{pct:.1f}' + '%</td>'
                row += '<td style="border: 1px solid #000000; padding: 0.75rem; text-align: center; font-weight: 600;">' + str(cumulative_produced) + '</td>'
                row += '<td style="border: 1px solid #000000; padding: 0.75rem; text-align: center;">' + str(cumulative_target) + '</td>'
                row += '<td style="border: 1px solid #000000; padding: 0.75rem; text-align: center; background-color: ' + bg_color_cum + '; font-weight: 600;">' + f'{pct_cumulative:.1f}' + '%</td>'
                row += '<td style="border: 1px solid #000000; padding: 0.75rem; text-align: center; background-color: ' + bg_color_scrap + '; font-weight: 600;">' + f'{scrap_cogp_cumulative:.2f}' + '%</td>'
                row += '</tr>'
                table_parts.append(row)

            elif view_mode == "Month":
                # Month Mode - sum data for each month
                month_start = day_info['date']
                month_end = day_info.get('date_end', month_start)

                # Sum production data for this month
                produced = 0
                target = 0
                month_scrap_cost = 0
                month_cogp_cost = 0

                current_day = month_start
                while current_day <= month_end:
                    if current_day in production_data:
                        produced += production_data[current_day].get('produced', 0)
                        target += production_data[current_day].get('target', 0)
                        month_scrap_cost += production_data[current_day].get('scrap_cost', 0)
                        month_cogp_cost += production_data[current_day].get('cogp_cost', 0)
                    else:
                        # Add target for weekdays even if no production data
                        if current_day.weekday() < 5:  # Mon-Fri
                            target += get_target_for_date(current_day, business_unit)
                    current_day += timedelta(days=1)

                pct = (produced / target * 100) if target > 0 else 0
                cumulative_produced += produced
                cumulative_target += target
                cumulative_scrap_cost += month_scrap_cost
                cumulative_cogp_cost += month_cogp_cost
                pct_cumulative = (cumulative_produced / cumulative_target * 100) if cumulative_target > 0 else 0
                scrap_cogp_cumulative = (cumulative_scrap_cost / cumulative_cogp_cost * 100) if cumulative_cogp_cost > 0 else 0

                # Color coding
                bg_color = '#86efac' if pct >= 100 else '#fde047' if pct >= 75 else '#fca5a5'
                bg_color_cum = '#86efac' if pct_cumulative >= 100 else '#fde047' if pct_cumulative >= 95 else '#fca5a5'
                bg_color_scrap = '#86efac' if scrap_cogp_cumulative < 2 else '#fde047' if scrap_cogp_cumulative < 3 else '#fca5a5'

                row = '<tr>'
                row += '<td style="border: 1px solid #000000; padding: 0.75rem; text-align: center; font-weight: 600;">' + day + '</td>'
                row += '<td style="border: 1px solid #000000; padding: 0.75rem; text-align: center;">' + date_str + '</td>'
                row += '<td style="border: 1px solid #000000; padding: 0.75rem; text-align: center; font-weight: 600;">' + str(produced) + '</td>'
                row += '<td style="border: 1px solid #000000; padding: 0.75rem; text-align: center;">' + str(target) + '</td>'
                row += '<td style="border: 1px solid #000000; padding: 0.75rem; text-align: center; background-color: ' + bg_color + '; font-weight: 600;">' + f'{pct:.1f}' + '%</td>'
                row += '<td style="border: 1px solid #000000; padding: 0.75rem; text-align: center; font-weight: 600;">' + str(cumulative_produced) + '</td>'
                row += '<td style="border: 1px solid #000000; padding: 0.75rem; text-align: center;">' + str(cumulative_target) + '</td>'
                row += '<td style="border: 1px solid #000000; padding: 0.75rem; text-align: center; background-color: ' + bg_color_cum + '; font-weight: 600;">' + f'{pct_cumulative:.1f}' + '%</td>'
                row += '<td style="border: 1px solid #000000; padding: 0.75rem; text-align: center; background-color: ' + bg_color_scrap + '; font-weight: 600;">' + f'{scrap_cogp_cumulative:.2f}' + '%</td>'
                row += '</tr>'
                table_parts.append(row)

        # Calculate total target
        total_target = weekly_target

        total_pct = (cumulative_produced / total_target * 100) if total_target > 0 else 0

        total_row = '<tr style="background-color: #f3f4f6; font-weight: 700;">'
        total_row += '<td style="border: 1px solid #000000; padding: 0.75rem; text-align: center;" colspan="2">Total</td>'
        total_row += '<td style="border: 1px solid #000000; padding: 0.75rem; text-align: center;">' + str(cumulative_produced) + '</td>'
        total_row += '<td style="border: 1px solid #000000; padding: 0.75rem; text-align: center;">' + str(total_target) + '</td>'
        total_row += '<td style="border: 1px solid #000000; padding: 0.75rem; text-align: center;">' + f'{total_pct:.1f}' + '%</td>'
        total_row += '<td style="border: 1px solid #000000; padding: 0.75rem; text-align: center;" colspan="4"></td>'
        total_row += '</tr>'
        table_parts.append(total_row)

        table_parts.append('</tbody></table></div>')
        full_table = ''.join(table_parts)
        st.markdown(full_table, unsafe_allow_html=True)

    st.markdown('<div class="section"></div>', unsafe_allow_html=True)

    # ==================================================================================
    # CHARTS SECTION - 4 charts in 2x2 grid
    # ==================================================================================

    # Prepare chart data
    chart_data = []
    chart_cumulative_produced = 0
    chart_cumulative_target = 0
    chart_cumulative_scrap_cost = 0
    chart_cumulative_cogp_cost = 0

    # For Daily mode, use the week_dates we already built
    if view_mode == "Daily":
        for day_info in week_dates:
            day_date = day_info['date']
            day_name = day_info['day']

            if day_date in production_data:
                data = production_data[day_date]
                produced = data.get('produced', 0)
                target = data.get('target', 0)

                chart_cumulative_produced += produced
                chart_cumulative_target += target
                pct_cumulative = (chart_cumulative_produced / chart_cumulative_target * 100) if chart_cumulative_target > 0 else 0

                chart_cumulative_scrap_cost += data.get('scrap_cost', 0)
                chart_cumulative_cogp_cost += data.get('cogp_cost', 0)
                scrap_cogp = (chart_cumulative_scrap_cost / chart_cumulative_cogp_cost * 100) if chart_cumulative_cogp_cost > 0 else 0

                pct = (produced / target * 100) if target > 0 else 0

                chart_data.append({
                    'day': day_name,
                    'produced': produced,
                    'target': target,
                    'pct': pct,
                    'cumulative_produced': chart_cumulative_produced,
                    'cumulative_target': chart_cumulative_target,
                    'pct_cumulative': pct_cumulative,
                    'scrap_cogp': scrap_cogp
                })
    elif view_mode == "Weekly":
        for day_info in week_dates:
            week_start = day_info['date']
            week_end = day_info.get('date_end', week_start + timedelta(days=4))
            week_name = day_info['day']

            # Sum data for the week
            produced = 0
            target = 0
            week_scrap_cost = 0
            week_cogp_cost = 0

            current_day = week_start
            while current_day <= week_end:
                if current_day in production_data:
                    produced += production_data[current_day].get('produced', 0)
                    target += production_data[current_day].get('target', 0)
                    week_scrap_cost += production_data[current_day].get('scrap_cost', 0)
                    week_cogp_cost += production_data[current_day].get('cogp_cost', 0)
                current_day += timedelta(days=1)

            chart_cumulative_produced += produced
            chart_cumulative_target += target
            chart_cumulative_scrap_cost += week_scrap_cost
            chart_cumulative_cogp_cost += week_cogp_cost
            pct_cumulative = (chart_cumulative_produced / chart_cumulative_target * 100) if chart_cumulative_target > 0 else 0
            scrap_cogp = (chart_cumulative_scrap_cost / chart_cumulative_cogp_cost * 100) if chart_cumulative_cogp_cost > 0 else 0

            pct = (produced / target * 100) if target > 0 else 0

            chart_data.append({
                'day': week_name,
                'produced': produced,
                'target': target,
                'pct': pct,
                'cumulative_produced': chart_cumulative_produced,
                'cumulative_target': chart_cumulative_target,
                'pct_cumulative': pct_cumulative,
                'scrap_cogp': scrap_cogp
            })
    elif view_mode == "Month":
        for day_info in week_dates:
            month_start = day_info['date']
            month_end = day_info.get('date_end', month_start)
            month_name = day_info['day']

            # Sum data for the month
            produced = 0
            target = 0
            month_scrap_cost = 0
            month_cogp_cost = 0

            current_day = month_start
            while current_day <= month_end:
                if current_day in production_data:
                    produced += production_data[current_day].get('produced', 0)
                    target += production_data[current_day].get('target', 0)
                    month_scrap_cost += production_data[current_day].get('scrap_cost', 0)
                    month_cogp_cost += production_data[current_day].get('cogp_cost', 0)
                current_day += timedelta(days=1)

            chart_cumulative_produced += produced
            chart_cumulative_target += target
            chart_cumulative_scrap_cost += month_scrap_cost
            chart_cumulative_cogp_cost += month_cogp_cost
            pct_cumulative = (chart_cumulative_produced / chart_cumulative_target * 100) if chart_cumulative_target > 0 else 0
            scrap_cogp = (chart_cumulative_scrap_cost / chart_cumulative_cogp_cost * 100) if chart_cumulative_cogp_cost > 0 else 0

            pct = (produced / target * 100) if target > 0 else 0

            chart_data.append({
                'day': month_name,
                'produced': produced,
                'target': target,
                'pct': pct,
                'cumulative_produced': chart_cumulative_produced,
                'cumulative_target': chart_cumulative_target,
                'pct_cumulative': pct_cumulative,
                'scrap_cogp': scrap_cogp
            })

    # Only show charts if we have data
    if len(chart_data) > 0:
        # Dynamic title based on view mode
        period_label = "Monthly" if view_mode == "Month" else "Weekly" if view_mode == "Weekly" else "Daily"

        # Charts 2x2 grid
        col1, col2 = st.columns(2)

        with col1:
            # Chart 1: Production vs Target (Both Bars)
            fig1 = go.Figure()

            max_prod = max([d['produced'] for d in chart_data]) if chart_data else 0
            max_targ = max([d['target'] for d in chart_data]) if chart_data else 0
            max_val = max(max_prod, max_targ)

            fig1.add_trace(go.Bar(
                x=[d['day'] for d in chart_data],
                y=[d['produced'] for d in chart_data],
                name='Produced',
                marker_color='#3b82f6',
                text=[d['produced'] for d in chart_data],
                textposition='outside',
                textfont=dict(size=14)
            ))
            fig1.add_trace(go.Bar(
                x=[d['day'] for d in chart_data],
                y=[d['target'] for d in chart_data],
                name='Target',
                marker_color='#ef4444',
                text=[d['target'] for d in chart_data],
                textposition='outside',
                textfont=dict(size=14)
            ))
            fig1.update_layout(
                title=f'{period_label} Production vs Target - {client_name}',
                xaxis_title='',
                yaxis_title='Units',
                height=350,
                showlegend=True,
                legend=dict(orientation='h', yanchor='bottom', y=1.02, xanchor='right', x=1),
                margin=dict(l=40, r=20, t=80, b=40),
                barmode='group',
                yaxis=dict(range=[0, max_val * 1.25 if max_val > 0 else 100])
            )
            st.plotly_chart(fig1, use_container_width=True, key=f"fig1_{unique_key}")

        with col2:
            # Chart 2: WIP Actual vs Goal (Bars)
            fig2 = go.Figure()

            max_wip = max(wip_actual, wip_goal)

            fig2.add_trace(go.Bar(
                x=[d['day'] for d in chart_data],
                y=[wip_actual] * len(chart_data),
                name='WIP Actual',
                marker_color='#3b82f6',
                text=[wip_actual] * len(chart_data),
                textposition='outside',
                textfont=dict(size=14)
            ))
            fig2.add_trace(go.Bar(
                x=[d['day'] for d in chart_data],
                y=[wip_goal] * len(chart_data),
                name='WIP Goal',
                marker_color='#f59e0b',
                text=[wip_goal] * len(chart_data),
                textposition='outside',
                textfont=dict(size=14)
            ))
            fig2.update_layout(
                title=f'WIP Actual vs Goal - {client_name}',
                xaxis_title='',
                yaxis_title='Units',
                height=350,
                showlegend=True,
                legend=dict(orientation='h', yanchor='bottom', y=1.02, xanchor='right', x=1),
                margin=dict(l=40, r=20, t=80, b=40),
                barmode='group',
                yaxis=dict(range=[0, max_wip * 1.25 if max_wip > 0 else 100])
            )
            st.plotly_chart(fig2, use_container_width=True, key=f"fig2_{unique_key}")

        col3, col4 = st.columns(2)

        with col3:
            # Chart 3: Cumulative Produced vs Goal (Line with data labels)
            fig3 = go.Figure()

            max_cum_prod = max([d['cumulative_produced'] for d in chart_data]) if chart_data else 0
            max_cum_targ = max([d['cumulative_target'] for d in chart_data]) if chart_data else 0
            max_cum = max(max_cum_prod, max_cum_targ)

            fig3.add_trace(go.Scatter(
                x=[d['day'] for d in chart_data],
                y=[d['cumulative_produced'] for d in chart_data],
                name='Produced',
                mode='lines+markers+text',
                line=dict(color='#3b82f6', width=2),
                marker=dict(size=10),
                text=[d['cumulative_produced'] for d in chart_data],
                textposition='top center',
                textfont=dict(size=14)
            ))
            fig3.add_trace(go.Scatter(
                x=[d['day'] for d in chart_data],
                y=[d['cumulative_target'] for d in chart_data],
                name='Goal',
                mode='lines+markers+text',
                line=dict(color='#f59e0b', width=2),
                marker=dict(size=10),
                text=[d['cumulative_target'] for d in chart_data],
                textposition='bottom center',
                textfont=dict(size=14)
            ))
            fig3.update_layout(
                title=f'Produced Cumulative vs Goal - {client_name}',
                xaxis_title='',
                yaxis_title='Units',
                height=350,
                showlegend=True,
                legend=dict(orientation='h', yanchor='bottom', y=1.02, xanchor='right', x=1),
                margin=dict(l=40, r=20, t=80, b=40),
                yaxis=dict(range=[0, max_cum * 1.25 if max_cum > 0 else 100])
            )
            st.plotly_chart(fig3, use_container_width=True, key=f"fig3_{unique_key}")

        with col4:
            # Chart 4: Cumulative Scrap COGP % (Line with data labels)
            fig4 = go.Figure()
            scrap_vals = [d['scrap_cogp'] for d in chart_data]
            max_scrap = max(scrap_vals) if scrap_vals else 0

            fig4.add_trace(go.Scatter(
                x=[d['day'] for d in chart_data],
                y=scrap_vals,
                name='Scrap COGP%',
                mode='lines+markers+text',
                line=dict(color='#3b82f6', width=2),
                marker=dict(size=10),
                text=[f"{v:.2f}%" for v in scrap_vals],
                textposition='top center',
                textfont=dict(size=14)
            ))
            fig4.add_trace(go.Scatter(
                x=[chart_data[0]['day'], chart_data[-1]['day']],
                y=[2, 2],
                name='Goal < 2%',
                mode='lines',
                line=dict(color='#ef4444', width=2, dash='dash')
            ))
            fig4.update_layout(
                title=f'Cumulative Scrap COGP % - {client_name}',
                xaxis_title='',
                yaxis_title='Scrap %',
                height=350,
                showlegend=True,
                legend=dict(orientation='h', yanchor='bottom', y=1.02, xanchor='right', x=1),
                margin=dict(l=40, r=20, t=80, b=40),
                yaxis=dict(range=[0, max(max_scrap, 2) * 1.4])
            )
            st.plotly_chart(fig4, use_container_width=True, key=f"fig4_{unique_key}")


def render_targets_config_tab():
    """Render the Targets & WIP Configuration tab"""
    
    st.markdown("### Weekly Production Targets & WIP Configuration")
    st.markdown("Configure production targets and WIP goals by week. Set a general value and modify individual days as needed.")
    
    # Week selector
    col1, col2 = st.columns([2, 1])
    with col1:
        selected_date = st.date_input(
            "Select Week (any day in the week)",
            value=datetime.now(),
            key="targets_week_selector"
        )
    
    with col2:
        week_key = get_week_key(selected_date)
        st.info(f"**Week of:** {week_key}")
    
    st.markdown("---")
    
    # Business Unit tabs
    bu_tab1, bu_tab2 = st.tabs(["Volvo", "Cummins"])
    
    # VOLVO Configuration
    with bu_tab1:
        st.markdown("#### Volvo - Production Targets")
        
        # Load current week's targets
        current_targets = get_week_targets(selected_date, "Volvo")
        current_wip = get_week_wip(selected_date, "Volvo")
        
        # Initialize session state for tracking last general values
        if 'volvo_last_general_target' not in st.session_state:
            st.session_state.volvo_last_general_target = current_targets.get('general_target', 400)
        if 'volvo_last_wip_actual' not in st.session_state:
            st.session_state.volvo_last_wip_actual = current_wip.get('general_actual', 0)
        if 'volvo_last_wip_goal' not in st.session_state:
            st.session_state.volvo_last_wip_goal = current_wip.get('general_goal', 500)
        
        # General Target
        col_gen1, col_gen2 = st.columns([1, 3])
        with col_gen1:
            volvo_general = st.number_input(
                "General Daily Target",
                min_value=0,
                value=current_targets.get('general_target', 400),
                step=50,
                key="volvo_general_target",
                help="This value will auto-fill all days below"
            )
            
            # Detect change in general target
            if volvo_general != st.session_state.volvo_last_general_target:
                st.session_state.volvo_last_general_target = volvo_general
                # Update current_targets to reflect the change
                for day in ['monday', 'tuesday', 'wednesday', 'thursday', 'friday', 'saturday', 'sunday']:
                    current_targets[day] = volvo_general
        
        with col_gen2:
            if volvo_general != current_targets.get('general_target', 400):
                if st.button("Apply to All Days", key="volvo_apply_general", type="secondary"):
                    # Update all days to general value
                    for day in ['monday', 'tuesday', 'wednesday', 'thursday', 'friday', 'saturday', 'sunday']:
                        current_targets[day] = volvo_general
                    st.session_state.volvo_last_general_target = volvo_general
                    st.rerun()
        
        st.markdown("**Daily Targets** (edit any day to override)")
        
        # Create table data
        days = ['monday', 'tuesday', 'wednesday', 'thursday', 'friday', 'saturday', 'sunday']
        day_labels = ['Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday', 'Sunday']
        
        # Prepare data for editable table
        volvo_targets_data = []
        for day, label in zip(days, day_labels):
            current_value = current_targets.get(day)
            # Show the stored specific value if it exists, otherwise show general
            display_value = current_value if current_value is not None else volvo_general
            volvo_targets_data.append({
                'Day': label,
                'Target': display_value
            })
        
        # Display editable table
        volvo_df = pd.DataFrame(volvo_targets_data)
        edited_volvo_targets = st.data_editor(
            volvo_df,
            hide_index=True,
            use_container_width=True,
            key="volvo_targets_editor",
            column_config={
                "Day": st.column_config.TextColumn("Day", disabled=True, width="medium"),
                "Target": st.column_config.NumberColumn(
                    "Target (units)",
                    min_value=0,
                    step=10,
                    width="medium"
                )
            }
        )
        
        st.markdown("---")
        st.markdown("#### Volvo - WIP Line Goals")
        
        # General WIP
        col_wip1, col_wip2 = st.columns(2)
        with col_wip1:
            volvo_wip_general_actual = st.number_input(
                "General WIP Actual",
                min_value=0,
                value=current_wip.get('general_actual', 0),
                step=10,
                key="volvo_wip_general_actual"
            )
            
            # Detect change
            if volvo_wip_general_actual != st.session_state.volvo_last_wip_actual:
                st.session_state.volvo_last_wip_actual = volvo_wip_general_actual
                for day in days:
                    current_wip[f'{day}_actual'] = volvo_wip_general_actual
                    
        with col_wip2:
            volvo_wip_general_goal = st.number_input(
                "General WIP Goal",
                min_value=0,
                value=current_wip.get('general_goal', 500),
                step=50,
                key="volvo_wip_general_goal"
            )
            
            # Detect change
            if volvo_wip_general_goal != st.session_state.volvo_last_wip_goal:
                st.session_state.volvo_last_wip_goal = volvo_wip_general_goal
                for day in days:
                    current_wip[f'{day}_goal'] = volvo_wip_general_goal
        
        # Add "Apply to All Days" button for WIP if values changed
        if (volvo_wip_general_actual != current_wip.get('general_actual', 0) or 
            volvo_wip_general_goal != current_wip.get('general_goal', 500)):
            col_wip_apply1, col_wip_apply2 = st.columns([1, 3])
            with col_wip_apply1:
                if st.button("Apply WIP to All Days", key="volvo_apply_wip", type="secondary"):
                    for day in days:
                        current_wip[f'{day}_actual'] = volvo_wip_general_actual
                        current_wip[f'{day}_goal'] = volvo_wip_general_goal
                    st.session_state.volvo_last_wip_actual = volvo_wip_general_actual
                    st.session_state.volvo_last_wip_goal = volvo_wip_general_goal
                    st.rerun()
        
        st.markdown("**Daily WIP** (edit any day to override)")
        
        # WIP table data
        volvo_wip_data = []
        for day, label in zip(days, day_labels):
            current_actual = current_wip.get(f'{day}_actual')
            current_goal = current_wip.get(f'{day}_goal')
            
            display_actual = current_actual if current_actual is not None else volvo_wip_general_actual
            display_goal = current_goal if current_goal is not None else volvo_wip_general_goal
            
            volvo_wip_data.append({
                'Day': label,
                'WIP Actual': display_actual,
                'WIP Goal': display_goal
            })
        
        volvo_wip_df = pd.DataFrame(volvo_wip_data)
        edited_volvo_wip = st.data_editor(
            volvo_wip_df,
            hide_index=True,
            use_container_width=True,
            key="volvo_wip_editor",
            column_config={
                "Day": st.column_config.TextColumn("Day", disabled=True, width="small"),
                "WIP Actual": st.column_config.NumberColumn("WIP Actual", min_value=0, step=10, width="medium"),
                "WIP Goal": st.column_config.NumberColumn("WIP Goal", min_value=0, step=10, width="medium")
            }
        )
        
        st.markdown("---")
        
        # Save button for Volvo
        col_save, col_summary = st.columns([1, 1])
        
        with col_save:
            if st.button("Save Volvo Configuration", type="primary", use_container_width=True, key="save_volvo_config"):
                # Prepare targets to save
                targets_to_save = {'general_target': volvo_general}
                
                # Add daily targets - Save each day's actual value from the table
                for idx, (day, label) in enumerate(zip(days, day_labels)):
                    day_value = int(edited_volvo_targets.iloc[idx]['Target'])
                    targets_to_save[day] = day_value
                
                # Prepare WIP to save
                wip_to_save = {
                    'general_actual': volvo_wip_general_actual,
                    'general_goal': volvo_wip_general_goal
                }
                
                # Add daily WIP - Save each day's actual values from the table
                for idx, (day, label) in enumerate(zip(days, day_labels)):
                    actual_value = int(edited_volvo_wip.iloc[idx]['WIP Actual'])
                    goal_value = int(edited_volvo_wip.iloc[idx]['WIP Goal'])
                    
                    wip_to_save[f'{day}_actual'] = actual_value
                    wip_to_save[f'{day}_goal'] = goal_value
                
                # Save to JSON
                if save_week_targets(selected_date, "Volvo", targets_to_save):
                    if save_week_wip(selected_date, "Volvo", wip_to_save):
                        st.success(f"Volvo configuration saved for week of {week_key}")
                        # Limpiar session state
                        if 'volvo_last_general_target' in st.session_state:
                            del st.session_state.volvo_last_general_target
                        if 'volvo_last_wip_actual' in st.session_state:
                            del st.session_state.volvo_last_wip_actual
                        if 'volvo_last_wip_goal' in st.session_state:
                            del st.session_state.volvo_last_wip_goal
        
        
    
    # CUMMINS Configuration
    with bu_tab2:
        st.markdown("#### Cummins - Production Targets")
        
        # Load current week's targets
        current_targets_cum = get_week_targets(selected_date, "Cummins")
        current_wip_cum = get_week_wip(selected_date, "Cummins")
        
        # Initialize session state
        if 'cummins_last_general_target' not in st.session_state:
            st.session_state.cummins_last_general_target = current_targets_cum.get('general_target', 100)
        if 'cummins_last_wip_actual' not in st.session_state:
            st.session_state.cummins_last_wip_actual = current_wip_cum.get('general_actual', 0)
        if 'cummins_last_wip_goal' not in st.session_state:
            st.session_state.cummins_last_wip_goal = current_wip_cum.get('general_goal', 200)
        
        # General Target
        col_gen1_c, col_gen2_c = st.columns([1, 3])
        with col_gen1_c:
            cummins_general = st.number_input(
                "General Daily Target",
                min_value=0,
                value=current_targets_cum.get('general_target', 100),
                step=50,
                key="cummins_general_target",
                help="This value will auto-fill all days below"
            )
            
            # Detect change
            if cummins_general != st.session_state.cummins_last_general_target:
                st.session_state.cummins_last_general_target = cummins_general
                for day in days:
                    current_targets_cum[day] = cummins_general
        
        with col_gen2_c:
            if cummins_general != current_targets_cum.get('general_target', 100):
                if st.button("Apply to All Days", key="cummins_apply_general", type="secondary"):
                    for day in days:
                        current_targets_cum[day] = cummins_general
                    st.session_state.cummins_last_general_target = cummins_general
                    st.rerun()
        
        st.markdown("**Daily Targets** (edit any day to override)")
        
        # Create table data
        cummins_targets_data = []
        for day, label in zip(days, day_labels):
            current_value = current_targets_cum.get(day)
            display_value = current_value if current_value is not None else cummins_general
            cummins_targets_data.append({
                'Day': label,
                'Target': display_value
            })
        
        # Display editable table
        cummins_df = pd.DataFrame(cummins_targets_data)
        edited_cummins_targets = st.data_editor(
            cummins_df,
            hide_index=True,
            use_container_width=True,
            key="cummins_targets_editor",
            column_config={
                "Day": st.column_config.TextColumn("Day", disabled=True, width="medium"),
                "Target": st.column_config.NumberColumn(
                    "Target (units)",
                    min_value=0,
                    step=10,
                    width="medium"
                )
            }
        )
        
        st.markdown("---")
        st.markdown("#### Cummins - WIP Line Goals")
        
        # General WIP
        col_wip1_c, col_wip2_c = st.columns(2)
        with col_wip1_c:
            cummins_wip_general_actual = st.number_input(
                "General WIP Actual",
                min_value=0,
                value=current_wip_cum.get('general_actual', 0),
                step=10,
                key="cummins_wip_general_actual"
            )
            
            if cummins_wip_general_actual != st.session_state.cummins_last_wip_actual:
                st.session_state.cummins_last_wip_actual = cummins_wip_general_actual
                for day in days:
                    current_wip_cum[f'{day}_actual'] = cummins_wip_general_actual
                    
        with col_wip2_c:
            cummins_wip_general_goal = st.number_input(
                "General WIP Goal",
                min_value=0,
                value=current_wip_cum.get('general_goal', 200),
                step=50,
                key="cummins_wip_general_goal"
            )
            
            if cummins_wip_general_goal != st.session_state.cummins_last_wip_goal:
                st.session_state.cummins_last_wip_goal = cummins_wip_general_goal
                for day in days:
                    current_wip_cum[f'{day}_goal'] = cummins_wip_general_goal
        
        # Add "Apply to All Days" button for WIP
        if (cummins_wip_general_actual != current_wip_cum.get('general_actual', 0) or 
            cummins_wip_general_goal != current_wip_cum.get('general_goal', 200)):
            col_wip_apply1_c, col_wip_apply2_c = st.columns([1, 3])
            with col_wip_apply1_c:
                if st.button("Apply WIP to All Days", key="cummins_apply_wip", type="secondary"):
                    for day in days:
                        current_wip_cum[f'{day}_actual'] = cummins_wip_general_actual
                        current_wip_cum[f'{day}_goal'] = cummins_wip_general_goal
                    st.session_state.cummins_last_wip_actual = cummins_wip_general_actual
                    st.session_state.cummins_last_wip_goal = cummins_wip_general_goal
                    st.rerun()
        
        st.markdown("**Daily WIP** (edit any day to override)")
        
        # WIP table data
        cummins_wip_data = []
        for day, label in zip(days, day_labels):
            current_actual = current_wip_cum.get(f'{day}_actual')
            current_goal = current_wip_cum.get(f'{day}_goal')
            
            display_actual = current_actual if current_actual is not None else cummins_wip_general_actual
            display_goal = current_goal if current_goal is not None else cummins_wip_general_goal
            
            cummins_wip_data.append({
                'Day': label,
                'WIP Actual': display_actual,
                'WIP Goal': display_goal
            })
        
        cummins_wip_df = pd.DataFrame(cummins_wip_data)
        edited_cummins_wip = st.data_editor(
            cummins_wip_df,
            hide_index=True,
            use_container_width=True,
            key="cummins_wip_editor",
            column_config={
                "Day": st.column_config.TextColumn("Day", disabled=True, width="small"),
                "WIP Actual": st.column_config.NumberColumn("WIP Actual", min_value=0, step=10, width="medium"),
                "WIP Goal": st.column_config.NumberColumn("WIP Goal", min_value=0, step=10, width="medium")
            }
        )
        
        st.markdown("---")
        
        # Save button for Cummins
        col_save_c, col_summary_c = st.columns([1, 1])
        
        with col_save_c:
            if st.button("Save Cummins Configuration", type="primary", use_container_width=True, key="save_cummins_config"):
                # Prepare targets to save
                targets_to_save = {'general_target': cummins_general}
                
                for idx, (day, label) in enumerate(zip(days, day_labels)):
                    day_value = int(edited_cummins_targets.iloc[idx]['Target'])
                    targets_to_save[day] = day_value
                
                # Prepare WIP to save
                wip_to_save = {
                    'general_actual': cummins_wip_general_actual,
                    'general_goal': cummins_wip_general_goal
                }
                
                for idx, (day, label) in enumerate(zip(days, day_labels)):
                    actual_value = int(edited_cummins_wip.iloc[idx]['WIP Actual'])
                    goal_value = int(edited_cummins_wip.iloc[idx]['WIP Goal'])
                    
                    wip_to_save[f'{day}_actual'] = actual_value
                    wip_to_save[f'{day}_goal'] = goal_value
                
                # Save to JSON
                if save_week_targets(selected_date, "Cummins", targets_to_save):
                    if save_week_wip(selected_date, "Cummins", wip_to_save):
                        st.success(f"Cummins configuration saved for week of {week_key}")
                        # Clear session state
                        if 'cummins_last_general_target' in st.session_state:
                            del st.session_state.cummins_last_general_target
                        if 'cummins_last_wip_actual' in st.session_state:
                            del st.session_state.cummins_last_wip_actual
                        if 'cummins_last_wip_goal' in st.session_state:
                            del st.session_state.cummins_last_wip_goal
                        
        
       


def render_ops_daily_report_tab():
    """Render the Ops Daily Report tab content"""

    if st.session_state.get('plex_connector'):
        connector = st.session_state.plex_connector
        has_method = hasattr(connector, 'calculate_scrap_cogp_percentage')
        
    
    st.subheader("Ops Daily Report Out Tijuana")
    st.caption("Detailed production and performance metrics")

    

    # Obtener Business Unit seleccionado del sidebar
    selected_business_unit = st.session_state.get('business_unit', 'All')

    # Obtener View Mode del sidebar (Daily o Weekly)
    view_mode = st.session_state.get('view_mode', 'Daily')

    # Obtener la fecha del filtro del sidebar
    if 'sidebar_date_range' in st.session_state:
        date_range = st.session_state.sidebar_date_range
    else:
        date_range = datetime.now()

    if isinstance(date_range, tuple) and len(date_range) > 0:
        selected_date = date_range[-1] if len(date_range) > 1 else date_range[0]
    else:
        selected_date = date_range if date_range else datetime.now()

    if hasattr(selected_date, 'strftime'):
        display_date = selected_date.strftime('%m/%d/%Y')
    else:
        display_date = datetime.now().strftime('%m/%d/%Y')

    # Asegurar que sea un objeto date para calculos
    if hasattr(selected_date, 'date'):
        selected_date = selected_date.date()

    safety_settings = load_safety_settings()
    # Calcular días sin incidente basado en la fecha del reporte
    days_without_incident = get_days_without_incident_for_date(selected_date)

    # Calcular el lunes de esa semana
    days_since_monday = selected_date.weekday()
    monday_date = selected_date - timedelta(days=days_since_monday)

    # Header con fecha y safety
    st.markdown(f"""
    <div style="background-color: #f8f9fa; border: 2px solid #dee2e6; border-radius: 8px; padding: 1rem 1.5rem; margin-bottom: 1.5rem; display: flex; justify-content: space-between; align-items: center;">
        <div style="display: flex; gap: 2rem; align-items: center;">
            <div style="border: 2px solid #000000; border-radius: 4px; padding: 0.5rem 1rem; background-color: white;">
                <div style="font-size: 0.75rem; color: #6c757d; margin-bottom: 0.25rem;">Day</div>
                <div style="font-size: 1.125rem; font-weight: 600; color: #000000;">{display_date}</div>
            </div>
            <div style="flex-grow: 1;">
                <div style="font-size: 0.85rem; color: #6c757d; margin-bottom: 0.25rem;">Safety</div>
                <div style="font-size: 1.25rem; font-weight: 600;">
                    <span style="color: #10b981;">{days_without_incident} Days</span>
                    <span style="color: #000000;">No Incidents/Accidents</span>
                </div>
                <div style="font-size: 0.75rem; color: #000000; margin-top: 0.25rem;">No safety issues</div>
            </div>
        </div>
        <div style="font-size: 0.75rem; color: #6c757d; text-align: right;">
            Only if incident: Any First Aids, Incidents, Recordables, any COVID Positives
        </div>
    </div>
    """, unsafe_allow_html=True)

    # ==================================================================================
    # CALCULATE REAL PRODUCTIVITY
    # %Efficiency = (Total Earned Hours / Total Paid Hours) × 100
    # ==================================================================================
    
    productivity_pct = 0.0
    earned_hours = 0.0
    paid_hours = 0.0
    
    if st.session_state.get('plex_connected') and st.session_state.get('plex_connector'):
        try:
            connector = st.session_state.plex_connector
            date_str = selected_date.strftime('%Y-%m-%d')
            
            # Get Earned Labor Hours from Plex (based on standard times) - CACHED
            earned_hours = get_cached_earned_labor_hours(connector, date_str)
            
            # Get Paid Hours from Attendance data
            attendance_records = get_attendance_for_date(date_str)
            if attendance_records:
                # Sum all hours from attendance (includes all employees regardless of status)
                paid_hours = sum([rec.get('hours', 0) for rec in attendance_records])
            
            # Calculate productivity percentage
            if paid_hours > 0:
                productivity_pct = round((earned_hours / paid_hours) * 100, 1)
            else:
                productivity_pct = 0.0
                
        except Exception as e:
            st.warning(f"Could not calculate productivity: {e}")
            productivity_pct = 0.0
    else:
        # No Plex connection - use example value
        productivity_pct = 47.0

    # Load targets from new weekly targets system
    volvo_weekly_target = get_weekly_total_target(selected_date, "Volvo")
    cummins_weekly_target = get_weekly_total_target(selected_date, "Cummins")

    # Get WIP data for current date
    volvo_wip_actual = get_wip_for_date(selected_date, "Volvo", 'actual')
    volvo_wip_goal = get_wip_for_date(selected_date, "Volvo", 'goal')
    cummins_wip_actual = get_wip_for_date(selected_date, "Cummins", 'actual')
    cummins_wip_goal = get_wip_for_date(selected_date, "Cummins", 'goal')

    # ==================================================================================
    # YIELD DATA - General Yield using 4 workcenters
    # Volvo: HM Ensamble Final 2, HM Ensamble Frontal 2
    # Cummins: HM Ensamble de Servicio, HM Empaque
    # ==================================================================================
    yield_prct = 0.0
    general_yield_production = 0
    general_yield_scrap = 0

    if st.session_state.get('plex_connected') and st.session_state.get('plex_connector'):
        try:
            connector = st.session_state.plex_connector
            day_str = selected_date.strftime('%Y-%m-%d')

            # Check if method exists
            if hasattr(connector, 'calculate_yield_by_client'):
                # Calculate General Yield using all 4 workcenters - CACHED
                yield_data = get_cached_yield_by_client(connector, day_str)

                if yield_data and 'Total' in yield_data:
                    yield_prct = yield_data['Total']['yield_pct']
                    general_yield_production = yield_data['Total']['production']
                    general_yield_scrap = yield_data['Total']['scrap']

                    # DEBUG: General Yield
                    st.write("🔍 **DEBUG - General Yield:**")
                    st.write(f"  - Yield %: {yield_prct:.2f}%")
                    st.write(f"  - Production: {general_yield_production:,}")
                    st.write(f"  - Scrap: {general_yield_scrap:,}")
                    st.write(f"  - Raw yield_data: {yield_data}")
            else:
                st.warning("Yield calculation method not available. Please restart the application.")
        except Exception as e:
            st.warning(f"Error calculating General Yield: {e}")
            yield_prct = 0.0

    # Color based on yield percentage
    if yield_prct >= 98:
        yield_bar_color = "#86efac"  # Green
    elif yield_prct >= 95:
        yield_bar_color = "#fde047"  # Yellow
    else:
        yield_bar_color = "#99D9EA"  # Light blue (default)

    # ==================================================================================
    # OEE DATA
    # ==================================================================================
    oee_prct = 47.0

    # ==================================================================================
    # BARRAS DE PROGRESO EN UNA FILA (Productivity, General Yield, OEE)
    # ==================================================================================
    col_prod, col_yield, col_oee = st.columns(3)

    with col_prod:
        st.markdown(f"""
        <div>
            <div style="display: flex; justify-content: space-between; align-items: center; margin-bottom: 0.3rem;">
                <span style="font-size: 0.9rem; font-weight: 600; color: #000000;">Productivity</span>
                <span style="font-size: 0.9rem; font-weight: 600; color: #000000;">{productivity_pct:.1f} %</span>
            </div>
            <div style="width: 100%; height: 20px; background-color: #e5e7eb; border-radius: 4px; overflow: hidden;">
                <div style="height: 100%; width: {min(productivity_pct, 100)}%; background-color: #99D9EA;"></div>
            </div>
        </div>
        """, unsafe_allow_html=True)

    with col_yield:
        st.markdown(f"""
        <div>
            <div style="display: flex; justify-content: space-between; align-items: center; margin-bottom: 0.3rem;">
                <span style="font-size: 0.9rem; font-weight: 600; color: #000000;">General Yield</span>
                <span style="font-size: 0.9rem; font-weight: 600; color: #000000;">{yield_prct:.1f} %</span>
            </div>
            <div style="width: 100%; height: 20px; background-color: #e5e7eb; border-radius: 4px; overflow: hidden;">
                <div style="height: 100%; width: {min(yield_prct, 100)}%; background-color: {yield_bar_color};"></div>
            </div>
            <div style="font-size: 0.7rem; color: #6b7280; margin-top: 0.2rem;">
                Production: {general_yield_production:,} | Scrap: {general_yield_scrap:,}
            </div>
        </div>
        """, unsafe_allow_html=True)

    with col_oee:
        st.markdown(f"""
        <div>
            <div style="display: flex; justify-content: space-between; align-items: center; margin-bottom: 0.3rem;">
                <span style="font-size: 0.9rem; font-weight: 600; color: #000000;">OEE</span>
                <span style="font-size: 0.9rem; font-weight: 600; color: #000000;">{oee_prct:.1f} %</span>
            </div>
            <div style="width: 100%; height: 20px; background-color: #e5e7eb; border-radius: 4px; overflow: hidden;">
                <div style="height: 100%; width: {min(oee_prct, 100)}%; background-color: #99D9EA;"></div>
            </div>
        </div>
        """, unsafe_allow_html=True)

    st.markdown("<div style='margin-bottom: 1rem;'></div>", unsafe_allow_html=True)

    # ==================================================================================
    # GRAFICAS PASTEL (Availability, SSI Performance, Quality)
    # ==================================================================================
    availability_value = 85
    performance_value = 66.7
    quality_value = 53.3

    # -------- GRÁFICAS --------
    fig1 = go.Figure(
        data=[go.Pie(
            labels=[f"{availability_value}%", f"{100-availability_value}%"],
            values=[availability_value, 100-availability_value],
            hole=0.6,
            marker_colors=["#1e3a5f", "#93c5fd"],
            textinfo='none',
            hoverinfo='label+percent'
        )]
    )
    fig1.update_layout(
        title=dict(text="Availability", x=0.39, y=0.95, font=dict(size=16, color="#000")),
        height=220,
        margin=dict(t=40, b=40, l=20, r=20),
        showlegend=True,
        legend=dict(orientation="h", yanchor="top", y=-0.05, xanchor="center", x=0.5, font=dict(size=11)),
        annotations=[dict(text=f"{availability_value}%", x=0.5, y=0.5, font_size=20, font_color="#1e3a5f", showarrow=False)]
    )

    fig2 = go.Figure(
        data=[go.Pie(
            labels=[f"{performance_value}%", f"{100-performance_value:.1f}%"],
            values=[performance_value, 100-performance_value],
            hole=0.6,
            marker_colors=["#1e3a5f", "#93c5fd"],
            textinfo='none',
            hoverinfo='label+percent'
        )]
    )
    fig2.update_layout(
        title=dict(text="SSI Performance", x=0.36, y=0.95, font=dict(size=16, color="#000")),
        height=220,
        margin=dict(t=40, b=40, l=20, r=20),
        showlegend=True,
        legend=dict(orientation="h", yanchor="top", y=-0.05, xanchor="center", x=0.5, font=dict(size=11)),
        annotations=[dict(text=f"{performance_value}%", x=0.5, y=0.5, font_size=20, font_color="#1e3a5f", showarrow=False)]
    )

    fig3 = go.Figure(
        data=[go.Pie(
            labels=[f"{quality_value}%", f"{100-quality_value:.1f}%"],
            values=[quality_value, 100-quality_value],
            hole=0.6,
            marker_colors=["#1e3a5f", "#93c5fd"],
            textinfo='none',
            hoverinfo='label+percent'
        )]
    )
    fig3.update_layout(
        title=dict(text="Quality", x=0.43, y=0.95, font=dict(size=16, color="#000")),
        height=220,
        margin=dict(t=40, b=40, l=20, r=20),
        showlegend=True,
        legend=dict(orientation="h", yanchor="top", y=-0.05, xanchor="center", x=0.5, font=dict(size=11)),
        annotations=[dict(text=f"{quality_value}%", x=0.5, y=0.5, font_size=20, font_color="#1e3a5f", showarrow=False)]
    )

    # -------- MOSTRAR EN COLUMNAS --------
    col1, col2, col3 = st.columns(3)

    with col1:
        st.plotly_chart(fig1, use_container_width=True)

    with col2:
        st.plotly_chart(fig2, use_container_width=True)

    with col3:
        st.plotly_chart(fig3, use_container_width=True)
        
    # ==================================================================================
    # LOAD PLEX DATA - CORRECTED VERSION
    # ==================================================================================
    
    volvo_production_data = {}
    cummins_production_data = {}
    
    
    volvo_kpi_data = {
        'production_actual': 0.0,
        'production_target': 95.0,
        'wip_actual': 0.0,
        'wip_target': 95.0,
        'yield_actual': 0.0,
        'yield_target': 95.0,
        'scrap_actual': 0.0,
        'scrap_target': 2.0
    }
    
    cummins_kpi_data = {
        'production_actual': 0.0,
        'production_target': 95.0,
        'wip_actual': 0.0,
        'wip_target': 80.0,
        'yield_actual': 0.0,
        'yield_target': 95.0,
        'scrap_actual': 0.0,
        'scrap_target': 2.0
    }
    if st.session_state.get('plex_connected') and st.session_state.get('plex_connector'):
        try:
            connector = st.session_state.plex_connector
            
            # Determine date range to load based on view mode
            if view_mode == "Month":
                # For Month mode, load all days in the date range
                if isinstance(date_range, tuple) and len(date_range) == 2:
                    load_start_date = date_range[0]
                    load_end_date = date_range[1]
                    # Convert to date if datetime
                    if hasattr(load_start_date, 'date'):
                        load_start_date = load_start_date.date()  # type: ignore
                    if hasattr(load_end_date, 'date'):
                        load_end_date = load_end_date.date()  # type: ignore
                else:
                    load_start_date = selected_date
                    load_end_date = selected_date
            elif view_mode == "Weekly":
                # For Weekly mode, load the entire month selected
                if isinstance(date_range, tuple) and len(date_range) == 2:
                    # User selected a date range
                    load_start_date = date_range[0]
                    load_end_date = date_range[1]
                    # Convert to date if datetime
                    if hasattr(load_start_date, 'date'):
                        load_start_date = load_start_date.date()  # type: ignore
                    if hasattr(load_end_date, 'date'):
                        load_end_date = load_end_date.date()  # type: ignore
                else:
                    # Load entire month containing selected_date
                    load_start_date = selected_date.replace(day=1)
                    _, days_in_month = calendar.monthrange(selected_date.year, selected_date.month)
                    load_end_date = selected_date.replace(day=days_in_month)
            else:
                # For Daily mode, load entire week (Mon-Sun) to detect weekend data
                load_start_date = monday_date
                load_end_date = monday_date + timedelta(days=6)  # Sunday
            
            # Expandible para debug - OCULTO por defecto
            if True:  # Data loading (debug output removed)
             
                
                # Load data for each day in the range
                current_date = load_start_date
                day_counter = 0
                
                while current_date <= load_end_date and current_date <= selected_date:
                    # Load all days (including weekends if they have data)
                    if True:  # Load all days, weekend data will be filtered in display if empty
                        try:
                            day_str = current_date.strftime('%Y-%m-%d')
                            day_counter += 1
                            pass  # Debug removed: querying day

                            # Query a Plex - CACHED
                            day_df = get_cached_daily_production_heater_modules(connector, day_str)

                            if not day_df.empty:
                                pass  # Debug removed: records found
                                
                                # Debug removed: data sample display
                            
                                # Separar por cliente
                                volvo_day = day_df[day_df['Client'] == 'Volvo']
                                cummins_day = day_df[day_df['Client'] == 'Cummins']
                            
                                volvo_qty = int(volvo_day['Quantity'].sum()) if not volvo_day.empty else 0
                                cummins_qty = int(cummins_day['Quantity'].sum()) if not cummins_day.empty else 0
                                
                                # Get scrap quantities from the scrap data we're about to calculate
                                try:
                                    # Get scrap DataFrame (same one used for %COGP calculation) - CACHED
                                    scrap_df = get_cached_scrap_cost_by_client(connector, day_str)
                                    
                                    # Sum Scrap_Qty by client
                                    if not scrap_df.empty:
                                        volvo_scrap_qty = int(scrap_df[scrap_df['Client'] == 'Volvo']['Scrap_Qty'].sum())
                                        cummins_scrap_qty = int(scrap_df[scrap_df['Client'] == 'Cummins']['Scrap_Qty'].sum())
                                    else:
                                        volvo_scrap_qty = 0
                                        cummins_scrap_qty = 0
                                except Exception as scrap_error:
                                    st.warning(f"Could not get scrap quantities: {scrap_error}")
                                    volvo_scrap_qty = 0
                                    cummins_scrap_qty = 0
                            
                                pass  # Debug removed: produced quantities
                                pass  # Debug removed: scrap quantities
                                pass  # Debug removed: separator
                            
                                # Get daily targets from configuration
                                volvo_day_target = get_target_for_date(current_date, "Volvo")
                                cummins_day_target = get_target_for_date(current_date, "Cummins")
                                
                                # Save to dictionaries
                                volvo_production_data[current_date] = {
                                    'produced': volvo_qty,
                                    'target': volvo_day_target,
                                    'scrap_qty': volvo_scrap_qty
                                }
                                cummins_production_data[current_date] = {
                                    'produced': cummins_qty,
                                    'target': cummins_day_target,
                                    'scrap_qty': cummins_scrap_qty
                                }
                                
                                try:
                                    scrap_cogp = get_cached_scrap_cogp_percentage(connector, day_str)
                                       
                                    # Actualizar KPI data con valores reales
                                    if scrap_cogp['Volvo']['scrap_cogp_pct'] > 0:
                                        volvo_kpi_data['scrap_actual'] = scrap_cogp['Volvo']['scrap_cogp_pct']
                                    
                                    if scrap_cogp['Cummins']['scrap_cogp_pct'] > 0:
                                        cummins_kpi_data['scrap_actual'] = scrap_cogp['Cummins']['scrap_cogp_pct']
                                    
                                    volvo_production_data[current_date]['scrap_cogp_pct'] = scrap_cogp['Volvo']['scrap_cogp_pct']
                                    volvo_production_data[current_date]['scrap_cost'] = scrap_cogp['Volvo']['scrap_cost']
                                    volvo_production_data[current_date]['cogp_cost'] = scrap_cogp['Volvo']['cogp_cost']
                                    
                                    cummins_production_data[current_date]['scrap_cogp_pct'] = scrap_cogp['Cummins']['scrap_cogp_pct']
                                    cummins_production_data[current_date]['scrap_cost'] = scrap_cogp['Cummins']['scrap_cost']
                                    cummins_production_data[current_date]['cogp_cost'] = scrap_cogp['Cummins']['cogp_cost']
                                        
                                except Exception as scrap_error:
                                    st.warning(f"    No se pudo calcular %COGP para {day_str}: {scrap_error}")
                            else:
                                st.warning(f"  Sin datos para {day_str}")
                                # Get daily targets from configuration
                                volvo_day_target = get_target_for_date(current_date, "Volvo")
                                cummins_day_target = get_target_for_date(current_date, "Cummins")
                                # Save zeros if no data
                                volvo_production_data[current_date] = {'produced': 0, 'target': volvo_day_target}
                                cummins_production_data[current_date] = {'produced': 0, 'target': cummins_day_target}
                                
                        except Exception as e:
                            st.error(f"    Error en {current_date}: {str(e)}")
                            
                            # Get daily targets from configuration
                            volvo_day_target = get_target_for_date(current_date, "Volvo")
                            cummins_day_target = get_target_for_date(current_date, "Cummins")
                            # In case of error, use zeros
                            volvo_production_data[current_date] = {'produced': 0, 'target': volvo_day_target}
                            cummins_production_data[current_date] = {'produced': 0, 'target': cummins_day_target}
                    
                    # Move to next date
                    current_date += timedelta(days=1)
                
                # Debug removed: final summary
        
        except Exception as e:
            st.error(f" Error al conectar con Plex: {e}")
            import traceback
            st.code(traceback.format_exc())
            
            volvo_production_data = {}
            cummins_production_data = {}
    else:
        # No Plex connection - Use example data
        st.info("No conectado a Plex - Mostrando datos de ejemplo")
        # Get daily targets from configuration for example data
        volvo_mon_target = get_target_for_date(monday_date, "Volvo")
        volvo_tue_target = get_target_for_date(monday_date + timedelta(days=1), "Volvo")
        cummins_mon_target = get_target_for_date(monday_date, "Cummins")
        cummins_tue_target = get_target_for_date(monday_date + timedelta(days=1), "Cummins")
        
        volvo_production_data = {
            monday_date: {'produced': 560, 'target': volvo_mon_target, 'scrap_qty': 12},
            monday_date + timedelta(days=1): {'produced': 350, 'target': volvo_tue_target, 'scrap_qty': 8},
        }
        cummins_production_data = {
            monday_date: {'produced': 85, 'target': cummins_mon_target, 'scrap_qty': 3},
            monday_date + timedelta(days=1): {'produced': 92, 'target': cummins_tue_target, 'scrap_qty': 2},
        }
    
    # ==================================================================================
    # KPI DATA - Calculate real values from production_data
    # ==================================================================================
    
    def calculate_kpis_from_production(production_data, weekly_target, view_mode, selected_date):
        """
        Calculate KPIs based on production data
        
        Args:
            production_data: Dict with production data by date
            weekly_target: Weekly production target
            view_mode: "Daily" or "Weekly" - determines calculation scope
            selected_date: Currently selected date
        
        Returns:
            Dict with calculated KPI values
        """
        # Initialize accumulators
        total_produced = 0
        total_target = 0
        total_scrap_cost = 0
        total_cogp_cost = 0
        scrap_days_count = 0
        scrap_pct_sum = 0
        total_scrap_qty = 0
        
        # Determine which dates to include based on view_mode
        if view_mode == "Daily":
            # DAILY MODE: Only include the selected date
            dates_to_include = [selected_date] if selected_date in production_data else []
        else:
            # WEEKLY/MONTH MODE: Include all dates in production_data
            # (data was already loaded for the appropriate date range)
            dates_to_include = list(production_data.keys())
        
        # Calculate totals from production data
        for date in dates_to_include:
            if date in production_data:
                data = production_data[date]
                total_produced += data.get('produced', 0)
                total_target += data.get('target', 0)
                total_scrap_qty += data.get('scrap_qty', 0)
                
                # Accumulate scrap COGP data
                scrap_cost = data.get('scrap_cost', 0)
                cogp_cost = data.get('cogp_cost', 0)
                scrap_pct = data.get('scrap_cogp_pct', 0)
                
                if scrap_cost > 0 or cogp_cost > 0:
                    total_scrap_cost += scrap_cost
                    total_cogp_cost += cogp_cost
                
                if scrap_pct > 0:
                    scrap_pct_sum += scrap_pct
                    scrap_days_count += 1
        
        # Calculate Production KPI (% of target achieved)
        production_actual = (total_produced / total_target * 100) if total_target > 0 else 0
        
        # Calculate average Scrap %COGP
        scrap_actual = (scrap_pct_sum / scrap_days_count) if scrap_days_count > 0 else 0
        
        # Calculate Yield using actual scrap quantities
        # Yield = (Good pieces / Total pieces) * 100
        # Good pieces = Total produced (COGP represents good production)
        # Scrap pieces = Direct sum from Part_v_Scrap
        # Total pieces = Good pieces + Scrap pieces
        
        if total_produced > 0 or total_scrap_qty > 0:
            total_pieces = total_produced + total_scrap_qty
            yield_actual = (total_produced / total_pieces * 100) if total_pieces > 0 else 0
            
            # Debug yield calculation
            yield_debug = {
                'total_produced': total_produced,
                'total_scrap_qty': total_scrap_qty,
                'total_pieces': total_pieces,
                'yield_actual': yield_actual,
                'calculation_method': 'Direct scrap quantity from Part_v_Scrap',
                'view_mode': view_mode,
                'dates_included': len(dates_to_include)
            }
        else:
            yield_actual = 100.0  # No production data, assume 100% yield
            yield_debug = {
                'total_produced': 0,
                'total_scrap_qty': 0,
                'total_pieces': 0,
                'yield_actual': 100.0,
                'note': 'No production or scrap data available',
                'calculation_method': 'Default (no data)',
                'view_mode': view_mode,
                'dates_included': 0
            }
        
        return {
            'production_actual': round(production_actual, 1),
            'production_target': 100.0,  # Target is always 100%
            'wip_actual': 0,  # Pending - to be implemented
            'wip_target': 95.0,  # Pending - to be implemented
            'yield_actual': round(yield_actual, 1),
            'yield_target': 98.0,  # Standard yield target
            'scrap_actual': round(scrap_actual, 2),
            'scrap_target': 2.0,  # Standard scrap target < 2%
            'yield_debug': yield_debug  # Debug information for yield calculation
        }
    
    # Calculate KPIs for both clients
    volvo_kpi_data = calculate_kpis_from_production(volvo_production_data, volvo_weekly_target, view_mode, selected_date)
    cummins_kpi_data = calculate_kpis_from_production(cummins_production_data, cummins_weekly_target, view_mode, selected_date)

    # ==================================================================================
    # YIELD CALCULATION - Using new method with specific workcenters per client
    # Volvo: HM Ensamble Final 2, HM Ensamble Frontal 2
    # Cummins: HM Ensamble de Servicio, HM Empaque
    # ==================================================================================
    if st.session_state.get('plex_connected') and st.session_state.get('plex_connector'):
        try:
            connector = st.session_state.plex_connector
            day_str = selected_date.strftime('%Y-%m-%d')

            # Calculate Yield using the new method - CACHED
            yield_data = get_cached_yield_by_client(connector, day_str)

            # Update KPI data with calculated Yield values
            if yield_data:
                volvo_kpi_data['yield_actual'] = yield_data['Volvo']['yield_pct']
                volvo_kpi_data['yield_production'] = yield_data['Volvo']['production']
                volvo_kpi_data['yield_scrap'] = yield_data['Volvo']['scrap']

                cummins_kpi_data['yield_actual'] = yield_data['Cummins']['yield_pct']
                cummins_kpi_data['yield_production'] = yield_data['Cummins']['production']
                cummins_kpi_data['yield_scrap'] = yield_data['Cummins']['scrap']

                # DEBUG: Yield por Cliente
                st.write("🔍 **DEBUG - Yield por Cliente:**")
                st.write("**VOLVO:**")
                st.write(f"  - Yield %: {yield_data['Volvo']['yield_pct']:.2f}%")
                st.write(f"  - Production: {yield_data['Volvo']['production']:,}")
                st.write(f"  - Scrap: {yield_data['Volvo']['scrap']:,}")
                st.write("**CUMMINS:**")
                st.write(f"  - Yield %: {yield_data['Cummins']['yield_pct']:.2f}%")
                st.write(f"  - Production: {yield_data['Cummins']['production']:,}")
                st.write(f"  - Scrap: {yield_data['Cummins']['scrap']:,}")

        except Exception as yield_error:
            # If Yield calculation fails, keep the values from calculate_kpis_from_production
            pass

   
    # RENDER BY BUSINESS UNIT
    # ==================================================================================
    if selected_business_unit == "Volvo":
        render_client_block(
            client_name="VOLVO",
            selected_date=selected_date,
            monday_date=monday_date,
            production_data=volvo_production_data,
            kpi_data=volvo_kpi_data,
            weekly_target=volvo_weekly_target,
            unique_key="volvo",
            view_mode=view_mode,
            wip_actual=volvo_wip_actual,
            wip_goal=volvo_wip_goal,
            date_range=date_range,
            business_unit="Volvo"
        )

    elif selected_business_unit == "Cummins":
        render_client_block(
            client_name="CUMMINS",
            selected_date=selected_date,
            monday_date=monday_date,
            production_data=cummins_production_data,
            kpi_data=cummins_kpi_data,
            weekly_target=cummins_weekly_target,
            unique_key="cummins",
            view_mode=view_mode,
            wip_actual=cummins_wip_actual,
            wip_goal=cummins_wip_goal,
            date_range=date_range,
            business_unit="Cummins"
        )

    elif selected_business_unit == "John Deere":
        render_john_deere_block(unique_key="jd")

    else:
        # "All" - Show separated blocks
        render_client_block(
            client_name="VOLVO",
            selected_date=selected_date,
            monday_date=monday_date,
            production_data=volvo_production_data,
            kpi_data=volvo_kpi_data,
            weekly_target=volvo_weekly_target,
            unique_key="volvo_all",
            view_mode=view_mode,
            wip_actual=volvo_wip_actual,
            wip_goal=volvo_wip_goal,
            date_range=date_range,
            business_unit="Volvo"
        )

        st.markdown('<hr style="margin: 2rem 0; border: none; border-top: 2px solid #e5e7eb;">', unsafe_allow_html=True)

        render_client_block(
            client_name="CUMMINS",
            selected_date=selected_date,
            monday_date=monday_date,
            production_data=cummins_production_data,
            kpi_data=cummins_kpi_data,
            weekly_target=cummins_weekly_target,
            unique_key="cummins_all",
            view_mode=view_mode,
            wip_actual=cummins_wip_actual,
            wip_goal=cummins_wip_goal,
            date_range=date_range,
            business_unit="Cummins"
        )

        st.markdown('<hr style="margin: 2rem 0; border: none; border-top: 2px solid #e5e7eb;">', unsafe_allow_html=True)

        render_john_deere_block(unique_key="jd_all")

    # ==================================================================================
    # BOTONES DE EXPORTACIONES
    # ==================================================================================
    st.markdown('<hr style="margin: 2rem 0; border: none; border-top: 2px solid #e5e7eb;">', unsafe_allow_html=True)
    st.markdown("### Export Report")

    st.markdown("""
    <style>
    div[data-testid="stDownloadButton"] button {
        background-color: #1465BB !important;
        color: white !important;
        border: none !important;
        padding: 0.5rem 1rem !important;
        border-radius: 0.375rem !important;
        font-weight: 500 !important;
        width: 100% !important;
    }
    div[data-testid="stDownloadButton"] button:hover {
        background-color: #0f4d96 !important;
    }
    </style>
    """, unsafe_allow_html=True)
    
    col_excel, col_pdf = st.columns(2, gap="small") 
    
    with col_excel:
        # Generar el Excel con los datos actuales
        excel_buffer = export_to_excel_with_template(
            selected_date=selected_date,
            business_unit=selected_business_unit,
            # Datos de Volvo
            volvo_data=volvo_production_data,
            volvo_kpis=volvo_kpi_data,
            volvo_wip_actual=volvo_wip_actual,
            volvo_wip_goal=volvo_wip_goal,
            volvo_weekly_target=volvo_weekly_target,
            # Datos de Cummins (Los que faltaban)
            cummins_data=cummins_production_data,
            cummins_kpis=cummins_kpi_data,
            cummins_wip_actual=cummins_wip_actual,
            cummins_wip_goal=cummins_wip_goal,
            cummins_weekly_target=cummins_weekly_target,
            # Datos Generales
            days_without_incident=days_without_incident,
            productivity_pct=productivity_pct
        )
        if excel_buffer:
            st.download_button(
                label=" Export to Excel",
                data=excel_buffer,
                file_name=f"Ops_Daily_Report_Volvo_{selected_date.strftime('%Y%m%d')}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
                use_container_width=True,
                key="export_excel_btn_vrs"
            )
        else:
            # Esto ayuda a debuguear si la ruta está mal
            st.error("Error: No se encontró la plantilla en assets/template_reporte.xlsx")
            
    
    with col_pdf:
        # Generar PDF con los datos reales cargados
        # Reemplazar estas líneas (3004-3014):
        pdf_buffer = create_ops_daily_pdf(
            selected_date=selected_date,
            business_unit=selected_business_unit,
            view_mode=view_mode,
            production_data_volvo=volvo_production_data,
            production_data_cummins=cummins_production_data,
            kpi_data_volvo=volvo_kpi_data,
            kpi_data_cummins=cummins_kpi_data,
            volvo_weekly_target=volvo_weekly_target,
            cummins_weekly_target=cummins_weekly_target
        )

        # Con estas líneas:
        if USE_IMPROVED_PDF:
        # Usar PDF mejorado con gráficas
            pdf_buffer = create_ops_daily_pdf_improved(
                selected_date=selected_date,
                business_unit=selected_business_unit,
                view_mode=view_mode,
                production_data_volvo=volvo_production_data,
                production_data_cummins=cummins_production_data,
                kpi_data_volvo=volvo_kpi_data,
                kpi_data_cummins=cummins_kpi_data,
                volvo_weekly_target=volvo_weekly_target,
                cummins_weekly_target=cummins_weekly_target,
                volvo_wip_actual=volvo_wip_actual,
                volvo_wip_goal=volvo_wip_goal,
                cummins_wip_actual=cummins_wip_actual,
                cummins_wip_goal=cummins_wip_goal,
                days_without_incident=days_without_incident,
                productivity_pct=productivity_pct,
                get_target_for_date_func=get_target_for_date
            )
        else:
            # Usar PDF básico (fallback)
            pdf_buffer = create_ops_daily_pdf(
                selected_date=selected_date,
                business_unit=selected_business_unit,
                view_mode=view_mode,
                production_data_volvo=volvo_production_data,
                production_data_cummins=cummins_production_data,
                kpi_data_volvo=volvo_kpi_data,
                kpi_data_cummins=cummins_kpi_data,
                volvo_weekly_target=volvo_weekly_target,
                cummins_weekly_target=cummins_weekly_target
            )
        
        st.download_button(
            label="Export to PDF",
            data=pdf_buffer,
            file_name=f"Ops_Daily_Report_{selected_date.strftime('%Y%m%d')}_{selected_business_unit}.pdf",
            mime="application/pdf",
            type="primary",
            use_container_width=True,
            key="export_pdf_btn"
        )

def render_john_deere_block(unique_key: str = ""):
    """Renderiza el bloque de John Deere con tabla de Items"""

    # Header
    st.markdown("""
    <div style="margin-bottom: 1.5rem;">
        <div style="border-bottom: 3px solid #000000; padding-bottom: 0.5rem; margin-bottom: 1rem;">
            <span style="font-size: 1.25rem; font-weight: 700; color: #000000;">JOHN DEERE</span>
        </div>
    </div>
    """, unsafe_allow_html=True)

    # Inicializar datos en session_state si no existen
    if f'jd_items_{unique_key}' not in st.session_state:
        st.session_state[f'jd_items_{unique_key}'] = [
            {'item': '43400', 'completed': 44, 'comments': ''},
            {'item': '43422', 'completed': 47, 'comments': ''},
            {'item': '43413', 'completed': 16, 'comments': ''},
        ]

    items = st.session_state[f'jd_items_{unique_key}']

    # Usar columnas de Streamlit
    col_items, col_comments = st.columns([1, 3])

    with col_items:
        # Tabla de Items usando DataFrame
        df_items = pd.DataFrame({
            'ITEM': [item['item'] for item in items],
            'COMPLETED': [item['completed'] for item in items]
        })
        st.dataframe(
            df_items,
            hide_index=True,
            use_container_width=True,
            column_config={
                "ITEM": st.column_config.TextColumn("ITEM"),
                "COMPLETED": st.column_config.NumberColumn("COMPLETED")
            }
        )
   

    with col_comments:
       # st.markdown("**Comments**")
        
        # Mostrar todos los comentarios en un solo text_area
        all_comments = []
        for i, item in enumerate(items):
            if item['comments']:
                all_comments.append(f"Item {item['item']}: {item['comments']}")
        
        comments_text = "\n".join(all_comments) if all_comments else "No comments yet"
        
        st.text_area(
            "All Comments",
            value=comments_text,
            height=150,
            disabled=True,
            label_visibility="collapsed",
            key=f"comments_display_{unique_key}"
        )
        st.markdown("""
        <style>
        textarea[aria-label="All Comments"] {
            color: #000000 !important;
            cursor: default !important;
        }
        textarea[aria-label="All Comments"]:disabled {
            opacity: 1 !important;
            color: #000000 !important;
        }
        </style>
        """, unsafe_allow_html=True)
        
        # Boton para agregar comentario
        if st.button("Add Comment", use_container_width=True, key=f"add_comment_btn_{unique_key}"):
            st.session_state[f'show_comment_form_{unique_key}'] = True

    # Formulario para agregar comentario
    if st.session_state.get(f'show_comment_form_{unique_key}', False):
        st.markdown("---")
        st.markdown("**Add New Comment:**")

        # Labels manuales
        label_col1, label_col2 = st.columns([1, 3])
        with label_col1:
            st.markdown("**Select Item**")
        with label_col2:
            st.markdown("**Comment**")

        # Inputs sin labels
        col_select, col_input = st.columns([1, 3])

        with col_select:
            selected_item = st.selectbox(
                "Select Item",
                options=[item['item'] for item in items],
                key=f"item_selector_{unique_key}",
                label_visibility="collapsed"
            )

        with col_input:
            new_comment = st.text_input(
                "Comment",
                key=f"comment_input_{unique_key}",
                label_visibility="collapsed",
                placeholder="Enter comment..."
            )
        
        col_save, col_cancel = st.columns(2)
        with col_save:
            if st.button("Save", key=f"save_comment_{unique_key}", type="primary", use_container_width=True):
                item_idx = next(i for i, item in enumerate(items) if item['item'] == selected_item)
                st.session_state[f'jd_items_{unique_key}'][item_idx]['comments'] = new_comment
                del st.session_state[f'show_comment_form_{unique_key}']
                st.rerun()
        
        with col_cancel:
            if st.button("Cancel", key=f"cancel_comment_{unique_key}", use_container_width=True):
                del st.session_state[f'show_comment_form_{unique_key}']
                st.rerun()

    st.markdown('<div class="section"></div>', unsafe_allow_html=True)

def render_safety_tab():
    """Render the Safety tab content with sub-tabs"""
    st.subheader("Safety")
    st.caption("Safety KPIs and incident management")

    # Sub-tabs for Safety
    safety_tab1, safety_tab2, safety_tab3 = st.tabs([
        "Safety Metrics",
        "Report Incident",
        "Incident History"
    ])

    # --- Safety Metrics ---
    with safety_tab1:
        # Get real incident data
        incidents = load_incidents()
        safety_settings = load_safety_settings()
        days_without_incident = safety_settings.get('days_without_incident', 0)
        last_incident_date = safety_settings.get('last_incident_date', 'N/A')

        total_incidents = len(incidents)
        year_incidents = len([i for i in incidents if i['date'].startswith(str(datetime.now().year))])
        open_incidents = len([i for i in incidents if i.get('status') == 'Open'])
        near_miss_count = len([i for i in incidents if i['type'] == 'Near Miss' and i['date'].startswith(datetime.now().strftime('%Y-%m'))])

        # Days Without Incident - Calculated from Last Incident Date
        kpi_section("Days Without Incident")

        col_date, col_btn, col_calculated = st.columns([2, 1, 2])

        with col_date:
            if last_incident_date and last_incident_date != 'N/A':
                try:
                    default_date = datetime.strptime(last_incident_date, '%Y-%m-%d').date()
                except:
                    default_date = datetime.now().date()
            else:
                default_date = datetime.now().date()

            new_last_incident = st.date_input(
                "Last Incident Date",
                value=default_date,
                max_value=datetime.now().date(),
                key="last_incident_date_input"
            )
    
            # Auto-save when date changes
            new_last_incident = normalize_date_input(new_last_incident)
            if isinstance(new_last_incident, datetime):
                incident_date = new_last_incident.date()
            else:
                incident_date = new_last_incident
    
            # Check if date changed from stored value
            if incident_date.strftime('%Y-%m-%d') != last_incident_date:
                calculated_days = (datetime.now().date() - incident_date).days
                if update_days_without_incident(calculated_days, incident_date.strftime('%Y-%m-%d')):
                    st.session_state['last_safety_update'] = datetime.now()

        with col_btn:
            # Show current status instead of button
            st.markdown("<br>", unsafe_allow_html=True)
            if last_incident_date and last_incident_date != 'N/A':
                try:
                    stored_incident_date = datetime.strptime(last_incident_date, '%Y-%m-%d').date()
                    auto_calculated_days = (datetime.now().date() - stored_incident_date).days
                except:
                    st.info("Select incident date")
            else:
                st.info("No incident date set")

        with col_calculated:
            # Calculate days automatically from stored last incident date
            if last_incident_date and last_incident_date != 'N/A':
                try:
                    stored_incident_date = datetime.strptime(last_incident_date, '%Y-%m-%d').date()
                    auto_calculated_days = (datetime.now().date() - stored_incident_date).days
                except:
                    auto_calculated_days = days_without_incident
            else:
                auto_calculated_days = 0
    
            #st.markdown("<br>", unsafe_allow_html=True)
            #st.metric(
            #    label="Days Without Incident",
            #    value=f"{auto_calculated_days}",
            #    delta=f"Since {last_incident_date if last_incident_date != 'N/A' else 'N/A'}"
            #)

        # KPI Cards
        st.markdown('<div class="kpi-grid">', unsafe_allow_html=True)
        cols = st.columns(4)
        with cols[0]:
            kpi_card("Days Without Incident", str(days_without_incident), f"Last incident: {last_incident_date}", "", "", None)
        with cols[1]:
            kpi_card("Year-to-Date Incidents", str(year_incidents), "Target: < 5 annually", "", "", None)
        with cols[2]:
            kpi_card("Open Incidents", str(open_incidents), "Require attention", "", "", None)
        with cols[3]:
            kpi_card("Near Miss Reports", str(near_miss_count), "This month", "", "", None)
        st.markdown("</div>", unsafe_allow_html=True)

        st.markdown('<div class="section"></div>', unsafe_allow_html=True)

    # --- Report Incident ---
    with safety_tab2:
        kpi_section("Report New Incident")

        with st.form("incident_form", clear_on_submit=True):
            col1, col2 = st.columns(2)

            with col1:
                incident_date = st.date_input("Incident Date", datetime.now())
                incident_time = st.time_input("Incident Time", datetime.now().time())
                incident_type = st.selectbox("Incident Type", [
                    "Near Miss",
                    "First Aid",
                    "Recordable",
                    "Lost Time",
                    "Property Damage",
                    "Environmental"
                ])
                incident_area = st.selectbox("Area/Department", [
                    "Production Floor",
                    "Warehouse",
                    "Assembly Line 1",
                    "Assembly Line 2",
                    "Quality Lab",
                    "Maintenance Shop",
                    "Office",
                    "Parking Lot",
                    "Other"
                ])
                severity = st.selectbox("Severity", ["Low", "Medium", "High", "Critical"])

            with col2:
                employee_name = st.text_input("Employee Name (if applicable)")
                employee_id = st.text_input("Employee ID")
                supervisor = st.text_input("Supervisor Name")
                witnesses = st.text_input("Witnesses (comma separated)")

            st.markdown("**Incident Details**")
            description = st.text_area("Description of Incident", height=100,
                                      placeholder="Describe what happened, where, and how...")

            immediate_actions = st.text_area("Immediate Actions Taken", height=80,
                                            placeholder="What was done immediately after the incident?")

            root_cause = st.selectbox("Preliminary Root Cause", [
                "Select...",
                "Unsafe Act",
                "Unsafe Condition",
                "Equipment Failure",
                "Lack of Training",
                "PPE Not Used",
                "Procedure Not Followed",
                "Environmental Factor",
                "Other"
            ])

            col_submit, col_empty = st.columns([1, 3])
            with col_submit:
                submitted = st.form_submit_button("Submit Report", type="primary", use_container_width=True)

            if submitted:
                if description and description.strip():
                    incident_data = {
                        'date': normalize_date_input(incident_date).strftime('%Y-%m-%d'),
                        'time': incident_time.strftime('%H:%M:%S'),
                        'type': incident_type,
                        'area': incident_area,
                        'severity': severity,
                        'employee_name': employee_name,
                        'employee_id': employee_id,
                        'supervisor': supervisor,
                        'witnesses': witnesses,
                        'description': description.strip(),
                        'immediate_actions': immediate_actions.strip(),
                        'root_cause': root_cause if root_cause != "Select..." else ""
                    }

                    if add_incident(incident_data):
                        st.success("Incident report submitted successfully!")
                        st.rerun()
                    else:
                        st.error("Error submitting incident report")
                else:
                    st.error("Please fill in the description")


    # --- Incident History ---
    kpi_section("Incident History")

    # Filters
    filter_col1, filter_col2, filter_col3 = st.columns(3)

    with filter_col1:
        filter_type = st.selectbox("Filter by Type", ["All", "Near Miss", "First Aid",
                                                  "Recordable", "Lost Time", "Property Damage"],
                                  key="safety_filter_type")
    with filter_col2:
        filter_status = st.selectbox("Filter by Status", ["All", "Open", "In Progress", "Closed"],
                                key="safety_filter_status")
    with filter_col3:
        filter_area = st.selectbox("Filter by Area", ["All", "Production Floor", "Warehouse",
                                                  "Assembly Line 1", "Assembly Line 2"],
                                  key="safety_filter_area")

    st.markdown('<div class="section"></div>', unsafe_allow_html=True)

    # Get and display incidents
    df = get_safety_incidents()

    if not df.empty:
        # Apply filters
        filtered_df = df.copy()

        if filter_type != "All":
            filtered_df = filtered_df[filtered_df['type'] == filter_type]

        if filter_status != "All":
            filtered_df = filtered_df[filtered_df['status'] == filter_status]

        if filter_area != "All":
            filtered_df = filtered_df[filtered_df['area'] == filter_area]

        # Prepare display dataframe
        display_df = filtered_df[['id', 'date', 'time', 'type', 'area', 'description', 'severity', 'status']].copy()
        display_df = display_df.rename(columns={
            'id': 'ID',
            'date': 'Date',
            'time': 'Time',
            'type': 'Type',
            'area': 'Area',
            'description': 'Description',
            'severity': 'Severity',
            'status': 'Status'
        })

        # Editable table with status dropdown
        edited_df = st.data_editor(
            display_df,
            column_config={
                "ID": st.column_config.NumberColumn("ID", disabled=True, width="small"),
                "Date": st.column_config.TextColumn("Date", disabled=True, width="medium"),
                "Time": st.column_config.TextColumn("Time", disabled=True, width="small"),
                "Type": st.column_config.TextColumn("Type", disabled=True, width="medium"),
                "Area": st.column_config.TextColumn("Area", disabled=True, width="medium"),
                "Description": st.column_config.TextColumn("Description", disabled=True, width="large"),
                "Severity": st.column_config.SelectboxColumn(
                    "Severity",
                    options=["Low", "Medium", "High", "Critical"],
                    disabled=True,
                    width="small"
                ),
                "Status": st.column_config.SelectboxColumn(
                    "Status",
                    options=["Open", "In Progress", "Closed"],
                    required=True,
                    width="medium"
                )
            },
            hide_index=True,
            use_container_width=True,
            key='incident_editor'
        )

        # Detect changes and save
        if not edited_df.equals(display_df):
            st.markdown('<div class="section"></div>', unsafe_allow_html=True)
            
            col_save, col_cancel = st.columns([1, 4])
            with col_save:
                if st.button("Save Changes", use_container_width=True, type="primary", key="save_incident_changes"):
                    success_count = 0
                    for i in range(len(edited_df)):
                        original_status = display_df.iloc[i]['Status']
                        new_status = edited_df.iloc[i]['Status']
                
                        if original_status != new_status:
                            incident_id = int(edited_df.iloc[i]['ID'])
                            if update_incident_status(incident_id, new_status):
                                success_count += 1
            
                    if success_count > 0:
                        st.success(f" Updated {success_count} incident(s)")
                        st.rerun()
                    else:
                        st.info("No changes detected")
  
       


           
        
         
def render_assistance_tab():
    """Render the Assistance tab content with sub-tabs"""
    st.subheader("Assistance")
    st.caption("Employee attendance tracking and management")

    # Sub-tabs for Assistance
    assist_tab1, assist_tab2 = st.tabs([
        "Attendance",
        "Employee"
    ])

    # ==================== ATTENDANCE TAB ====================
    with assist_tab1:
        # Single tab - Daily Attendance with Historical Data

        # Initialize session state for selected date and turno filter
        if 'attendance_date' not in st.session_state:
            st.session_state.attendance_date = datetime.now().date()
        if 'attendance_turno_filter' not in st.session_state:
            st.session_state.attendance_turno_filter = "All"

        # Compact header: Date selector + Turno filter + Quick stats + Actions
        header_col1, header_col1b, header_col2, header_col3 = st.columns([2, 1, 3, 2])

        with header_col1:
            selected_date = st.date_input(
                "Select Date",
                value=st.session_state.attendance_date,
                max_value=datetime.now().date(),
                key='attendance_date_picker'
            )

            # Auto-reload when date changes
            if selected_date != st.session_state.attendance_date:
                st.session_state.attendance_date = selected_date
                st.rerun()

        with header_col1b:
            turno_filter = st.selectbox(
                "Turno",
                ["All", "A", "B"],
                key='attendance_turno_filter',
                help="Filtrar operadores por turno"
            )

        selected_date = normalize_date_input(selected_date)
        date_str = selected_date.strftime('%Y-%m-%d')
        is_today = selected_date == datetime.now().date()

        # Get attendance data for selected date
        df_full = get_employee_attendance(date_str)

        # Apply turno filter
        if turno_filter != "All" and not df_full.empty and 'turno' in df_full.columns:
            df = df_full[df_full['turno'] == turno_filter].copy()
        else:
            df = df_full.copy()

        if df.empty:
            if turno_filter != "All":
                st.warning(f"No employees found for Turno {turno_filter}. Add employees in the 'Employee' tab first.")
            else:
                st.warning("No employees found. Add employees in the 'Employee' tab first.")
            total, present, absent, total_hours = 0, 0, 0, 0
        else:
            total = len(df)
            present = len(df[df['status'] == 'Present'])
            absent = len(df[df['status'] == 'Absent'])
            total_hours = df['hours'].sum() if 'hours' in df.columns else 0

        with header_col2:
            stat_subcol1, stat_subcol2, stat_subcol3 = st.columns(3)
            with stat_subcol1:
                turno_label = f" (Turno {turno_filter})" if turno_filter != "All" else ""
                st.metric(f"Total{turno_label}", total if not df.empty else 0)
            with stat_subcol2:
                if not df.empty:
                    present = len(df[df['status'] == 'Present'])
                    absent = len(df[df['status'] == 'Absent'])
                    st.metric("Present", present, delta=f"-{absent}" if absent > 0 else "All present")
                else:
                    st.metric("Present", 0)
            with stat_subcol3:
                if not df.empty and 'hours' in df.columns:
                    # Ensure hours column is numeric before summing
                    df.loc[:, 'hours'] = pd.to_numeric(df['hours'], errors='coerce').fillna(0)
                    total_hours = df['hours'].sum()
                    st.metric("Hours", f"{total_hours:.1f}")
                else:
                    st.metric("Hours", "0.0")

        with header_col3:
            # Allow saving for dates within last 7 days
            can_save = (datetime.now().date() - selected_date).days <= 7
            st.markdown("<br>", unsafe_allow_html=True)
            if can_save:
                btn_label = "Save Today" if is_today else "Save Changes"
                save_btn_header = st.button(btn_label, use_container_width=True, type="primary", key="save_attendance")
            else:
                save_btn_header = False
                st.caption("Read-only (>7 days)")

            # Show record count for historical dates
            if not is_today:
                existing_records = get_attendance_for_date(date_str)
                if existing_records:
                    st.caption(f"{len(existing_records)} records saved")

        st.markdown('<div class="section"></div>', unsafe_allow_html=True)

        # Main Attendance Table
        if not df.empty:
            # Add hours column if not exists
            if 'hours' not in df.columns:
                df['hours'] = 12

            # Determine if table should be editable (only today or recent dates)
            can_edit = (datetime.now().date() - selected_date).days <= 7  # Allow editing last 7 days

            if can_edit:
                turno_info = f" - Turno {turno_filter}" if turno_filter != "All" else ""
                st.caption(f"Editing mode: {selected_date.strftime('%B %d, %Y')}{turno_info}")
            else:
                st.caption(f"View mode: {selected_date.strftime('%B %d, %Y')} (read-only)")

            # Editable table
            edited_df = st.data_editor(
                df,
                column_config={
                    "id": None,  # Hide ID
                    "department": None,  # Hide department
                    "name": st.column_config.TextColumn(
                        "Employee",
                        width="medium",
                        disabled=True
                    ),
                    "turno": st.column_config.TextColumn(
                        "Turno",
                        width="small",
                        disabled=True
                    ),
                    "status": st.column_config.SelectboxColumn(
                        "Status",
                        options=["Present", "Absent", "Leave", "Sick"],
                        required=True,
                        width="small",
                        disabled=not can_edit
                    ),
                    "shift": st.column_config.SelectboxColumn(
                        "Shift",
                        options=["Full", "Partial", "Overtime", "-"],
                        required=True,
                        width="small",
                        disabled=not can_edit
                    ),
                    "hours": st.column_config.NumberColumn(
                        "Hours",
                        min_value=0,
                        max_value=24,
                        step=0.5,
                        format="%.1f",
                        width="small",
                        disabled=not can_edit
                    )
                },
                hide_index=True,
                use_container_width=True,
                key=f'attendance_editor_{date_str}_{turno_filter}',
                height=400,
                disabled=not can_edit
            )

            # Auto-adjust hours based on shift type (create new df to avoid type issues)
            if can_edit:
                for idx in range(len(edited_df)):
                    shift = str(edited_df.at[idx, 'shift'])
                    status = str(edited_df.at[idx, 'status'])
                    # Safe conversion to float
                    hours_val = edited_df.at[idx, 'hours']
                    try:
                        hours = pd.to_numeric(hours_val, errors='coerce')
                        if pd.isna(hours):
                            hours = 0.0
                        else:
                            hours = float(hours)
                    except Exception:
                        hours = 0.0

                    # Auto-set hours based on shift/status
                    if status == 'Absent':
                        edited_df.at[idx, 'hours'] = 0.0
                    elif shift == 'Full':
                        if hours == 0:
                            edited_df.at[idx, 'hours'] = 12.0
                    elif shift == 'Partial':
                        if hours == 0 or hours > 6:
                            edited_df.at[idx, 'hours'] = 4.0
                    elif shift == 'Overtime':
                        if hours < 9:
                            edited_df.at[idx, 'hours'] = 10.0
                    elif shift == '-':
                        edited_df.at[idx, 'hours'] = 0.0

            # Save functionality (only if editable - last 7 days)
            if can_edit and save_btn_header:
                success_count = 0

                progress_bar = st.progress(0)
                status_text = st.empty()

                for idx in range(len(edited_df)):
                    row = edited_df.iloc[idx]
                    if save_attendance_record(
                        date_str,
                        int(row['id']),
                        row['name'],
                        row['status'],
                        row['shift'],
                        float(row['hours'])
                    ):
                        success_count += 1

                progress_bar.empty()
                status_text.empty()

                if success_count == len(edited_df):
                    st.success(f"Saved attendance for {success_count} employees!")
                    
                else:
                    st.warning(f"Saved {success_count} of {len(edited_df)} records")

            # Detailed stats footer
            st.markdown('<div class="section"></div>', unsafe_allow_html=True)

            detail_col1, detail_col2 = st.columns([3, 2])

            

           
            # Export option
            st.markdown('<div class="section"></div>', unsafe_allow_html=True)
            export_col1, export_col2, export_col3 = st.columns([1, 1, 3])

            

            with export_col2:
                pass  # Save button moved to header
    
    # ==================== EMPLOYEE TAB ====================
    with assist_tab2:
        # Nested sub-tabs for Employee
        emp_sub1, emp_sub2 = st.tabs([
            "Add Employee",
            "Employee List"
        ])

        # --- Add Employee ---
        with emp_sub1:
            kpi_section("Add New Employee")

            with st.form("add_employee_form", clear_on_submit=True):
                col1, col2 = st.columns(2)

                with col1:
                    new_emp_name = st.text_input("Employee Name *", placeholder="Enter full name")
                    new_emp_dept = st.selectbox("Department", [
                        "Assembly",
                        "Machining",
                        "Quality Control",
                        "Packaging",
                        "Maintenance",
                        "Warehouse",
                        "Engineering",
                        "Administration"
                    ])

                with col2:
                    new_emp_turno = st.selectbox("Turno *", ["A", "B"], help="Selecciona el turno del operador")
                    new_emp_position = st.text_input("Position/Title", placeholder="e.g., Machine Operator")

                new_emp_notes = st.text_area("Notes", height=80, placeholder="Additional information...")

                col_submit, col_empty = st.columns([1, 3])
                with col_submit:
                    submit_btn = st.form_submit_button("Add Employee", type="primary", use_container_width=True)

                if submit_btn:
                    if new_emp_name and new_emp_name.strip():
                        if add_employee(new_emp_name, new_emp_dept, new_emp_turno):
                            st.success(f"Employee '{new_emp_name}' (Turno {new_emp_turno}) added successfully!")
                            st.rerun()
                        else:
                            st.error("Error adding employee")
                    else:
                        st.warning("Please enter a valid employee name")

        # --- Employee List ---
        with emp_sub2:
            kpi_section("Employee Directory")

            employees = load_employees()

            # Filters
            filter_col1, filter_col2, filter_col3 = st.columns(3)
            with filter_col1:
                dept_filter = st.selectbox("Filter by Department", ["All"] + [
                    "Assembly", "Machining", "Quality Control", "Packaging",
                    "Maintenance", "Warehouse", "Engineering", "Administration"
                ], key='emp_dept_filter')

            with filter_col2:
                turno_filter_emp = st.selectbox("Filter by Turno", ["All", "A", "B"], key='emp_turno_filter')

            with filter_col3:
                search_term = st.text_input("Search by Name", placeholder="Type to search...", key='emp_search')

            st.markdown('<div class="section"></div>', unsafe_allow_html=True)

            if employees:
                # Apply filters
                filtered_employees = employees.copy()

                if dept_filter != "All":
                    filtered_employees = [e for e in filtered_employees if e.get('department') == dept_filter]

                if turno_filter_emp != "All":
                    filtered_employees = [e for e in filtered_employees if e.get('turno', 'A') == turno_filter_emp]

                if search_term:
                    filtered_employees = [e for e in filtered_employees if search_term.lower() in e['name'].lower()]

                # Summary metrics
                st.markdown('<div class="kpi-grid">', unsafe_allow_html=True)
                metric_cols = st.columns(4)
                with metric_cols[0]:
                    kpi_card("Total Employees", str(len(employees)), "All registered", "", "", None)
                with metric_cols[1]:
                    kpi_card("Filtered Results", str(len(filtered_employees)), "Matching criteria", "", "", None)
                with metric_cols[2]:
                    turno_a_count = len([e for e in employees if e.get('turno', 'A') == 'A'])
                    kpi_card("Turno A", str(turno_a_count), "Operators", "", "", None)
                with metric_cols[3]:
                    turno_b_count = len([e for e in employees if e.get('turno', 'A') == 'B'])
                    kpi_card("Turno B", str(turno_b_count), "Operators", "", "", None)
                st.markdown("</div>", unsafe_allow_html=True)

                st.markdown('<div class="section"></div>', unsafe_allow_html=True)

                if filtered_employees:
                    # Display as table with delete option
                    for emp in filtered_employees:
                        col1, col2, col3, col4, col5 = st.columns([3, 1, 2, 2, 1])
                        with col1:
                            st.markdown(f"**{emp['name']}**")
                        with col2:
                            turno_badge = emp.get('turno', 'A')
                            badge_color = "#3b82f6" if turno_badge == "A" else "#f59e0b"
                            st.markdown(f"<span style='background-color: {badge_color}; color: white; padding: 2px 8px; border-radius: 4px; font-weight: bold;'>Turno {turno_badge}</span>", unsafe_allow_html=True)
                        with col3:
                            st.caption(emp.get('department', 'N/A'))
                        with col4:
                            st.caption(f"Added: {emp.get('created_date', 'N/A')}")
                        with col5:
                            if st.button("Delete", key=f"del_{emp['id']}", help="Delete employee"):
                                if delete_employee(emp['id']):
                                    st.success(f"Employee deleted")
                                    st.rerun()

                    st.markdown('<div class="section"></div>', unsafe_allow_html=True)

                    # Export option
                    col_export, col_empty = st.columns([1, 3])
                    with col_export:
                        emp_df = pd.DataFrame(filtered_employees)
                        csv = emp_df.to_csv(index=False)
                        st.download_button(
                            label="Export to CSV",
                            data=csv,
                            file_name=f"employees_{datetime.now().strftime('%Y%m%d')}.csv",
                            mime="text/csv"
                        )
                else:
                    st.info("No employees match the selected filters")
            else:
                st.info("No employees registered yet. Use the 'Add Employee' tab to add new employees.")
# ============================================================================
# MAIN APP
# ============================================================================

def filter_workcenters_by_business_unit(workcenters, business_unit):
    if business_unit == "All":
        return workcenters

    if business_unit == "Volvo":
        return ["All Workcenters"] + [
            wc for wc in workcenters
            if wc in VOLVO_WORKCENTERS
        ]

    if business_unit == "Cummins":
        return ["All Workcenters"] + [
            wc for wc in workcenters
            if wc not in VOLVO_WORKCENTERS
            and wc != "All Workcenters"
        ]

    return workcenters

def main():

    if 'last_config_change' in st.session_state:
        last_change = st.session_state.last_config_change
        time_since_change = (datetime.now() - last_change).seconds
        
        # Si pasaron más de 5 segundos, invalidar caché de Plex
        if time_since_change > 5:
            st.cache_data.clear()
            del st.session_state.last_config_change

    # Header
    st.markdown("""
    <div style="background-color: #EBEBEB; padding: 1rem 2rem; margin: -1rem -2rem 1rem -2rem; color: white;">
        <h1 style="margin: 0; font-size: 1.5rem; font-weight: 600; color: #000000;">
    Manufacturing Operations Dashboard
</h1>
    </div>
    """, unsafe_allow_html=True)
    
    if 'show_history' not in st.session_state:
        st.session_state.show_history = False
    LOGO_PATH = os.path.join(os.path.dirname(__file__), "assets", "Primary_Logo_-_Amphenol_Blue.png")
    if os.path.exists(LOGO_PATH):
        st.sidebar.image(LOGO_PATH, use_column_width=True)
    else:
        st.sidebar.warning(f"Logo not found: {LOGO_PATH}")

    # Sidebar - Filters
    with st.sidebar:
        st.markdown("### Filters")
        
        view_mode = st.radio("View Mode", ["Daily", "Weekly", "Month"], index=0, key="view_mode")
        
        if view_mode == "Daily":
        # Daily mode: single date
            date_range = st.date_input(
                "Select Date",
                value=datetime.now(),
                max_value=datetime.now(),
                key='sidebar_date_range'
            )
        elif view_mode == "Weekly":
            # Weekly mode: date range
            date_range = st.date_input(
                "Date Range",
                value=(datetime.now() - timedelta(days=7), datetime.now()),
                max_value=datetime.now(),
               key='sidebar_date_range'
            )
        else:
            # Month mode: date range for selecting months
            # Default to last 3 months
            default_end = datetime.now()
            default_start = datetime.now() - timedelta(days=90)
            date_range = st.date_input(
                "Date Range (Month View)",
                value=(default_start, default_end),
                max_value=datetime.now(),
                key='sidebar_date_range'
            )
        
        business_unit = st.selectbox(
            "Business Unit",
            ["All", "Volvo", "Cummins","John Deere"],
            key="business_unit"
)


        # Get workcenters from Plex
        all_workcenters = get_workcenters_from_plex()

        filtered_workcenters = filter_workcenters_by_business_unit(
            all_workcenters,
            st.session_state.business_unit)

        selected_workcenter = st.selectbox(
            "Workcenter",
            filtered_workcenters,
            key="selected_workcenter"
        )

       
        
        st.markdown("<br>", unsafe_allow_html=True)

        

        
    
    
    
    
    
    # Navigation Tabs
    tab1, tab2, tab3, tab4 = st.tabs(["Ops Daily Report", "Targets Configuration", "Safety", "Assistance"])
    
   
    
    with tab1:
        render_ops_daily_report_tab()
    
    with tab2:
        render_targets_config_tab()
    
    with tab3:
        render_safety_tab()
    
    with tab4:
        render_assistance_tab()

if __name__ == "__main__":
    main()