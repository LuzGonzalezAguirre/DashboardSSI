"""
OEE Calculations Module
Calcula métricas OEE agrupadas por Workcenter con ingeniería inversa cuando sea necesario
"""

import pandas as pd
import numpy as np
from typing import Dict, Any


def calculate_oee_metrics(df: pd.DataFrame) -> pd.DataFrame:
    """
    Calcula métricas OEE agrupadas por Workcenter
    
    Fórmulas base:
    - Performance = (Ideal Cycle Time × Total Count Produced) / Run Time
    - Quality = Good Count / Total Count
    - Run Time = Planned Production Time - Stop Time
    - Availability = Run Time / Planned Production Time
    - OEE = Availability × Performance × Quality
    
    Args:
        df: DataFrame del reporte OEE de Plex
        
    Returns:
        DataFrame con subtotales por Workcenter y métricas calculadas
    """
    
    # Verificar columnas necesarias
    required_cols = ['Workcenter']
    missing = [col for col in required_cols if col not in df.columns]
    if missing:
        raise ValueError(f"Faltan columnas requeridas: {missing}")
    
    # Hacer copia para no modificar original
    df_work = df.copy()
    
    # ==========================================
    # PASO 1: Limpiar y preparar datos
    # ==========================================
    
    # Convertir columnas numéricas (manejar strings y valores nulos)
    numeric_cols = [
        'Good Qty', 'Rejected Qty', 'Scrap Qty',
        'Production Rate', 'Operating Hrs', 'Plan Hrs', 'DT',
        'Availability', 'SSI Performance', 'Quality', 'SSI OEE'
    ]
    
    for col in numeric_cols:
        if col in df_work.columns:
            df_work[col] = pd.to_numeric(df_work[col], errors='coerce').fillna(0)
    
    # ==========================================
    # PASO 2: Calcular columnas derivadas
    # ==========================================
    
    # Total Count = Good + Rejected + Scrap
    df_work['Total_Count'] = (
        df_work.get('Good Qty', 0) + 
        df_work.get('Rejected Qty', 0) + 
        df_work.get('Scrap Qty', 0)
    )
    
    # Run Time = Operating Hrs (ya está en el reporte)
    # O también: Plan Hrs - DT (Downtime)
    if 'Operating Hrs' in df_work.columns:
        df_work['Run_Time'] = df_work['Operating Hrs']
    elif 'Plan Hrs' in df_work.columns and 'DT' in df_work.columns:
        df_work['Run_Time'] = df_work['Plan Hrs'] - df_work['DT']
    else:
        df_work['Run_Time'] = 0
    
    # ==========================================
    # PASO 3: Agrupar por Workcenter
    # ==========================================
    
    agg_dict = {
        'Good Qty': 'sum',
        'Rejected Qty': 'sum',
        'Scrap Qty': 'sum',
        'Total_Count': 'sum',
        'Operating Hrs': 'sum',
        'Plan Hrs': 'sum',
        'DT': 'sum',
        'Run_Time': 'sum'
    }
    
    # Agregar Production Rate si existe (promedio ponderado)
    if 'Production Rate' in df_work.columns:
        agg_dict['Production Rate'] = 'mean'
    
    grouped = df_work.groupby('Workcenter', as_index=False).agg(agg_dict)
    
    # ==========================================
    # PASO 4: Calcular métricas OEE
    # ==========================================
    
    # Quality = Good Count / Total Count
    grouped['Quality_Calc'] = np.where(
        grouped['Total_Count'] > 0,
        (grouped['Good Qty'] / grouped['Total_Count']) * 100,
        0
    )
    
    # Availability = Run Time / Planned Production Time
    grouped['Availability_Calc'] = np.where(
        grouped['Plan Hrs'] > 0,
        (grouped['Run_Time'] / grouped['Plan Hrs']) * 100,
        0
    )
    
    # Performance - Ingeniería Inversa
    # Si tenemos Production Rate y Total Count:
    # Performance = (Ideal Cycle Time × Total Count) / Run Time
    # Ideal Cycle Time = 1 / Production Rate (parts per hour)
    
    if 'Production Rate' in grouped.columns:
        # Ideal Cycle Time en horas por parte
        grouped['Ideal_Cycle_Time'] = np.where(
            grouped['Production Rate'] > 0,
            1 / grouped['Production Rate'],
            0
        )
        
        # Performance
        grouped['Performance_Calc'] = np.where(
            grouped['Run_Time'] > 0,
            ((grouped['Ideal_Cycle_Time'] * grouped['Total_Count']) / grouped['Run_Time']) * 100,
            0
        )
    else:
        # Método alternativo: usar Total Count vs Planned Count
        # Performance = Actual Output / Expected Output
        # Si no tenemos Production Rate, usar relación de cantidades
        grouped['Performance_Calc'] = np.where(
            grouped['Run_Time'] > 0,
            (grouped['Total_Count'] / grouped['Run_Time']) / 
            (grouped['Total_Count'] / grouped['Plan Hrs']) * 100
            if grouped['Plan Hrs'].sum() > 0 else 0,
            0
        )
    
    # OEE = Availability × Performance × Quality
    grouped['OEE_Calc'] = (
        (grouped['Availability_Calc'] / 100) *
        (grouped['Performance_Calc'] / 100) *
        (grouped['Quality_Calc'] / 100)
    ) * 100
    
    # ==========================================
    # PASO 5: Formatear resultados
    # ==========================================
    
    # Redondear a 2 decimales
    for col in ['Quality_Calc', 'Availability_Calc', 'Performance_Calc', 'OEE_Calc']:
        if col in grouped.columns:
            grouped[col] = grouped[col].round(2)
    
    # Renombrar columnas para claridad
    grouped = grouped.rename(columns={
        'Good Qty': 'Good_Qty',
        'Rejected Qty': 'Rejected_Qty',
        'Scrap Qty': 'Scrap_Qty',
        'Production Rate': 'Production_Rate_Avg',
        'Operating Hrs': 'Operating_Hrs_Total',
        'Plan Hrs': 'Plan_Hrs_Total',
        'DT': 'Downtime_Total',
        'Quality_Calc': 'Quality_%',
        'Availability_Calc': 'Availability_%',
        'Performance_Calc': 'Performance_%',
        'OEE_Calc': 'OEE_%'
    })
    
    # Ordenar por Workcenter
    grouped = grouped.sort_values('Workcenter')
    
    # ==========================================
    # PASO 6: Agregar fila de TOTAL GENERAL
    # ==========================================
    
    # Calcular totales generales
    total_row = {
        'Workcenter': 'TOTAL GENERAL',
        'Good_Qty': grouped['Good_Qty'].sum(),
        'Rejected_Qty': grouped['Rejected_Qty'].sum(),
        'Scrap_Qty': grouped['Scrap_Qty'].sum(),
        'Total_Count': grouped['Total_Count'].sum(),
        'Operating_Hrs_Total': grouped['Operating_Hrs_Total'].sum(),
        'Plan_Hrs_Total': grouped['Plan_Hrs_Total'].sum(),
        'Downtime_Total': grouped['Downtime_Total'].sum(),
        'Run_Time': grouped['Run_Time'].sum()
    }
    
    # Calcular Production Rate promedio ponderado si existe
    if 'Production_Rate_Avg' in grouped.columns:
        # Promedio ponderado por cantidades producidas
        total_prod_rate = (
            (grouped['Production_Rate_Avg'] * grouped['Total_Count']).sum() / 
            grouped['Total_Count'].sum()
            if grouped['Total_Count'].sum() > 0 else 0
        )
        total_row['Production_Rate_Avg'] = total_prod_rate
    
    # Recalcular métricas para el total
    total_row['Quality_%'] = (
        (total_row['Good_Qty'] / total_row['Total_Count'] * 100)
        if total_row['Total_Count'] > 0 else 0
    )
    
    total_row['Availability_%'] = (
        (total_row['Operating_Hrs_Total'] / total_row['Plan_Hrs_Total'] * 100)
        if total_row['Plan_Hrs_Total'] > 0 else 0
    )
    
    # Performance para el total
    if 'Production_Rate_Avg' in total_row:
        ideal_ct_total = 1 / total_row['Production_Rate_Avg'] if total_row['Production_Rate_Avg'] > 0 else 0
        total_row['Performance_%'] = (
            ((ideal_ct_total * total_row['Total_Count']) / total_row['Operating_Hrs_Total'] * 100)
            if total_row['Operating_Hrs_Total'] > 0 else 0
        )
    else:
        total_row['Performance_%'] = 0
    
    # OEE total
    total_row['OEE_%'] = (
        (total_row['Availability_%'] / 100) *
        (total_row['Performance_%'] / 100) *
        (total_row['Quality_%'] / 100)
    ) * 100
    
    # Redondear
    for col in ['Quality_%', 'Availability_%', 'Performance_%', 'OEE_%']:
        if col in total_row:
            total_row[col] = round(total_row[col], 2)
    
    if 'Production_Rate_Avg' in total_row:
        total_row['Production_Rate_Avg'] = round(total_row['Production_Rate_Avg'], 2)
    
    # Agregar fila de total al DataFrame
    total_df = pd.DataFrame([total_row])
    grouped = pd.concat([grouped, total_df], ignore_index=True)
    
    return grouped


def calculate_oee_with_reverse_engineering(df: pd.DataFrame) -> pd.DataFrame:
    """
    Versión avanzada con ingeniería inversa para datos faltantes
    
    Intenta calcular valores faltantes usando relaciones conocidas:
    - Si falta Performance pero tenemos OEE, Availability y Quality → calcular Performance
    - Si falta Production Rate pero tenemos cantidades y tiempo → estimar
    """
    
    df_calc = calculate_oee_metrics(df)
    
    # Si ya tenemos SSI Performance en los datos originales, comparar
    if 'SSI Performance' in df.columns:
        df_original = df.copy()
        for col in ['SSI Performance', 'Availability', 'Quality', 'SSI OEE']:
            if col in df_original.columns:
                df_original[col] = pd.to_numeric(df_original[col], errors='coerce').fillna(0)
        
        # Agrupar datos originales
        original_grouped = df_original.groupby('Workcenter', as_index=False).agg({
            'SSI Performance': 'mean',
            'Availability': 'mean',
            'Quality': 'mean',
            'SSI OEE': 'mean'
        })
        
        # Agregar columnas de comparación
        df_calc = df_calc.merge(
            original_grouped, 
            on='Workcenter', 
            how='left',
            suffixes=('', '_Original')
        )
        
        # Calcular diferencias
        if 'SSI Performance' in df_calc.columns:
            df_calc['Performance_Diff'] = (
                df_calc['Performance_%'] - df_calc['SSI Performance']
            ).round(2)
        
        if 'Availability' in df_calc.columns:
            df_calc['Availability_Diff'] = (
                df_calc['Availability_%'] - df_calc['Availability']
            ).round(2)
        
        if 'Quality' in df_calc.columns:
            df_calc['Quality_Diff'] = (
                df_calc['Quality_%'] - df_calc['Quality']
            ).round(2)
    
    return df_calc


def create_oee_summary_report(df: pd.DataFrame) -> Dict[str, Any]:
    """
    Crea un reporte resumen con todas las métricas OEE
    
    Returns:
        Dict con:
        - summary_by_workcenter: DataFrame con métricas por workcenter
        - plant_total: Dict con totales de planta
        - top_performers: Dict con mejores workcenters
        - areas_of_concern: Dict con workcenters que necesitan atención
    """
    
    # Calcular métricas por workcenter
    wc_metrics = calculate_oee_with_reverse_engineering(df)
    
    # Extraer fila de TOTAL GENERAL
    total_general = wc_metrics[wc_metrics['Workcenter'] == 'TOTAL GENERAL']
    
    # Totales de planta desde TOTAL GENERAL
    if len(total_general) > 0:
        total_row = total_general.iloc[0]
        plant_total = {
            'Total_Good_Qty': total_row['Good_Qty'],
            'Total_Rejected_Qty': total_row['Rejected_Qty'],
            'Total_Scrap_Qty': total_row['Scrap_Qty'],
            'Total_Count': total_row['Total_Count'],
            'Total_Operating_Hrs': total_row['Operating_Hrs_Total'],
            'Total_Plan_Hrs': total_row['Plan_Hrs_Total'],
            'Total_Downtime': total_row['Downtime_Total'],
            'Plant_Quality_%': total_row['Quality_%'],
            'Plant_Availability_%': total_row['Availability_%'],
            'Plant_Performance_%': total_row['Performance_%'],
            'Plant_OEE_%': total_row['OEE_%']
        }
    else:
        # Fallback: calcular manualmente
        plant_total = {
            'Total_Good_Qty': wc_metrics['Good_Qty'].sum(),
            'Total_Rejected_Qty': wc_metrics['Rejected_Qty'].sum(),
            'Total_Scrap_Qty': wc_metrics['Scrap_Qty'].sum(),
            'Total_Count': wc_metrics['Total_Count'].sum(),
            'Total_Operating_Hrs': wc_metrics['Operating_Hrs_Total'].sum(),
            'Total_Plan_Hrs': wc_metrics['Plan_Hrs_Total'].sum(),
            'Total_Downtime': wc_metrics['Downtime_Total'].sum(),
            'Plant_Quality_%': (
                (wc_metrics['Good_Qty'].sum() / wc_metrics['Total_Count'].sum() * 100)
                if wc_metrics['Total_Count'].sum() > 0 else 0
            ),
            'Plant_Availability_%': (
                (wc_metrics['Operating_Hrs_Total'].sum() / wc_metrics['Plan_Hrs_Total'].sum() * 100)
                if wc_metrics['Plan_Hrs_Total'].sum() > 0 else 0
            ),
            'Plant_OEE_%': wc_metrics['OEE_%'].mean()
        }
    
    # Top performers (OEE > 85%) - excluir TOTAL GENERAL
    top_performers = wc_metrics[
        (wc_metrics['OEE_%'] >= 85) & 
        (wc_metrics['Workcenter'] != 'TOTAL GENERAL')
    ].to_dict('records')
    
    # Areas de preocupación (OEE < 70% o Quality < 95%) - excluir TOTAL GENERAL
    areas_of_concern = wc_metrics[
        ((wc_metrics['OEE_%'] < 70) | (wc_metrics['Quality_%'] < 95)) &
        (wc_metrics['Workcenter'] != 'TOTAL GENERAL')
    ].to_dict('records')
    
    return {
        'summary_by_workcenter': wc_metrics,
        'plant_total': plant_total,
        'top_performers': top_performers,
        'areas_of_concern': areas_of_concern
    }


def validate_oee_calculations(df_calculated: pd.DataFrame, tolerance: float = 5.0) -> pd.DataFrame:
    """
    Valida que los cálculos OEE estén dentro de tolerancia aceptable
    vs valores originales de Plex
    
    Args:
        df_calculated: DataFrame con cálculos
        tolerance: % de diferencia aceptable (default 5%)
    
    Returns:
        DataFrame con banderas de validación
    """
    
    validation = df_calculated.copy()
    
    # Validar cada métrica
    if 'Performance_Diff' in validation.columns:
        validation['Performance_Valid'] = abs(validation['Performance_Diff']) <= tolerance
    
    if 'Availability_Diff' in validation.columns:
        validation['Availability_Valid'] = abs(validation['Availability_Diff']) <= tolerance
    
    if 'Quality_Diff' in validation.columns:
        validation['Quality_Valid'] = abs(validation['Quality_Diff']) <= tolerance
    
    # Bandera general de validación
    valid_cols = [col for col in validation.columns if col.endswith('_Valid')]
    if valid_cols:
        validation['All_Metrics_Valid'] = validation[valid_cols].all(axis=1)
    
    return validation