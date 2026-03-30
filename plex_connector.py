"""
Plex ERP Database Connector
Conecta directamente a CloudPlex (PCN 306713) via ODBC para extraer datos de manufactura
"""

import pyodbc
import pandas as pd
from datetime import datetime, timedelta
from typing import Optional, Tuple,Dict
import streamlit as st


class PlexConnector:
    """
    Conector ODBC a Plex CloudPlex Database
    Implementa los queries validados para Production History, COGP, Scrap y Daily Shifts
    """
    
    def __init__(
        self,
        dsn: str,
        username: str,
        password: str,
        custom_properties: Optional[Dict[str, str]] = None
    ):
        self.conn_str = (
            f"DSN={dsn};"
            f"UID={username};"
            f"PWD={password};"
            "TrustServerCertificate=yes;"
        )

        if custom_properties:
            for key, value in custom_properties.items():
                self.conn_str += f"{key}={value};"

        self.pcn = 306713

    def connect(self):
        return pyodbc.connect(self.conn_str)
        
    def test_connection(self) -> Tuple[bool, str]:
        """
        Prueba la conexiÃƒÂ³n a Plex

        Returns:
            Tuple[bool, str]: (ÃƒÂ©xito, mensaje)
        """
        try:
            with pyodbc.connect(self.conn_str, timeout=10) as conn:
                cursor = conn.cursor()
                cursor.execute("SELECT 1")
                result = cursor.fetchone()
                if result:
                    return True, " Connected to Plex CloudPlex (PCN 306713)"
                else:
                    return True, " Connected to Plex CloudPlex"
        except Exception as e:
            return False, f" Connection failed: {str(e)}"
   
    def get_daily_production_heater_modules(self, report_date: str) -> pd.DataFrame:
        query = f"""
        SELECT 
            p.Part_No AS [Part No],
            SUM(pe.Quantity) AS Quantity,
            ROUND(SUM(pe.Quantity * ISNULL(pc.Cost, 0)), 2) AS [Extended Cost],
            pg.Part_Group AS [Part Group]
        FROM Part_v_Production_e AS pe
            LEFT JOIN Part_v_Part_e AS p 
                ON pe.Part_Key = p.Part_Key
            LEFT JOIN Part_v_Workcenter AS wc 
                ON pe.Workcenter_Key = wc.Workcenter_Key
            LEFT JOIN Part_v_Part_Cost AS pc 
                ON pe.Part_Key = pc.Part_Key
                AND pc.PCN = {self.pcn}
                AND pc.Cost_Model_Key = 5689
            LEFT JOIN Part_v_Part_Group AS pg 
                ON p.Part_Group_Key = pg.Part_Group_Key
        WHERE CAST(pe.Report_Date AS DATE) = '{report_date}'
          AND pe.Plexus_Customer_No = {self.pcn}
          AND wc.Name LIKE '%Final%'
          AND pg.Part_Group = 'Heater Modules'
        GROUP BY 
            p.Part_No,
            pg.Part_Group

        UNION ALL

        SELECT 
            '*** TOTAL ***' AS [Part No],
            SUM(pe.Quantity) AS Quantity,
            ROUND(SUM(pe.Quantity * ISNULL(pc.Cost, 0)), 2) AS [Extended Cost],
            NULL AS [Part Group]
        FROM Part_v_Production_e AS pe
            LEFT JOIN Part_v_Part_e AS p 
                ON pe.Part_Key = p.Part_Key
            LEFT JOIN Part_v_Workcenter AS wc 
                ON pe.Workcenter_Key = wc.Workcenter_Key
            LEFT JOIN Part_v_Part_Cost AS pc 
                ON pe.Part_Key = pc.Part_Key
                AND pc.PCN = {self.pcn}
                AND pc.Cost_Model_Key = 5689
            LEFT JOIN Part_v_Part_Group AS pg 
                ON p.Part_Group_Key = pg.Part_Group_Key
        WHERE CAST(pe.Report_Date AS DATE) = '{report_date}'
          AND pe.Plexus_Customer_No = {self.pcn}
          AND wc.Name LIKE '%Final%'
          AND pg.Part_Group = 'Heater Modules'

        ORDER BY 
            [Part Group],
            [Part No]
       """

        # Ejecutar query
        with pyodbc.connect(self.conn_str) as conn:
            df = pd.read_sql(query, conn)

    # -----------------------------
    # ClasificaciÃ³n por Cliente
    # -----------------------------

        # Normalizar Part No
        df['Part No'] = (
            df['Part No']
            .astype(str)
            .str.strip()
            .str.split('.')
            .str[0]
        )

        # Lista de partes Volvo
        VOLVO_PARTS = {
            '43301','43302','43303','43304',
            '43305','43306','43291','45294'
        }

        # Asignar cliente
        df['Client'] = df['Part No'].apply(
            lambda part: 'Volvo' if part in VOLVO_PARTS else 'Cummins'
        )

        # Corregir fila TOTAL
        df.loc[df['Part No'] == '*** TOTAL ***', 'Client'] = 'TOTAL'

        return df

    def get_daily_production_by_client(self, report_date: str) -> pd.DataFrame:
        """
        Obtiene la producciÃƒÂ³n diaria separada por cliente (Volvo/Cummins)
    
        Args:
            report_date: Fecha en formato 'YYYY-MM-DD'
        
    Returns:
        DataFrame con columnas: Part_No, Quantity, Extended_Cost, Part_Group, Client
    """
    
        query = f"""
        SELECT 
            p.Part_No AS [Part No],
            SUM(pe.Quantity) AS Quantity,
            ROUND(SUM(pe.Quantity * ISNULL(pc.Cost, 0)), 2) AS [Extended Cost],
            pg.Part_Group AS [Part Group]
        FROM Part_v_Production_e AS pe
            LEFT JOIN Part_v_Part_e AS p 
                ON pe.Part_Key = p.Part_Key
        
            LEFT JOIN Part_v_Workcenter AS wc 
                ON pe.Workcenter_Key = wc.Workcenter_Key

            LEFT JOIN Part_v_Part_Cost AS pc 
                ON pe.Part_Key = pc.Part_Key
                AND pc.PCN = {self.pcn}
                AND pc.Cost_Model_Key = 5689
        
            LEFT JOIN Part_v_Part_Group AS pg 
                ON p.Part_Group_Key = pg.Part_Group_Key
        WHERE CAST(pe.Report_Date AS DATE) = '{report_date}'
          AND pe.Plexus_Customer_No = {self.pcn}
         AND wc.Name LIKE '%Final%'
        GROUP BY 
            p.Part_No,
            pg.Part_Group
        ORDER BY 
            pg.Part_Group,
           p.Part_No
        """
    
        with pyodbc.connect(self.conn_str) as conn:
            df = pd.read_sql(query, conn)
    
        # Lista Volvo como SET (mÃƒÂ¡s rÃƒÂ¡pido y seguro)
        VOLVO_PARTS = {
            '43301','43302','43303','43304',
            '43305','43306','43291','45294'
        }

        # Normalizar Part No
        df['Part No'] = (
            df['Part No']
            .astype(str)
            .str.strip()
            .str.split('.')
            .str[0]
        )

        # ClasificaciÃƒÂ³n estricta
        df['Client'] = df['Part No'].apply(
            lambda part: 'Volvo' if part in VOLVO_PARTS else 'Cummins'
        )
    
        return df

    def get_production_totals_by_client(self, start_date: str, end_date: str) -> dict:
        """
        Obtiene totales de producciÃƒÂ³n por cliente en un rango de fechas
    
    Args:
        start_date: Fecha inicio 'YYYY-MM-DD'
        end_date: Fecha fin 'YYYY-MM-DD'
        
    Returns:
        Dict con totales por cliente: {'Volvo': {'total_qty': X, 'total_cost': Y}, ...}
    """
    
        # Generar lista de fechas
        from datetime import datetime, timedelta
        start = datetime.strptime(start_date, '%Y-%m-%d')
        end = datetime.strptime(end_date, '%Y-%m-%d')
    
        all_data = []
        current = start
    
        while current <= end:
            date_str = current.strftime('%Y-%m-%d')
            try:
                daily_df = self.get_daily_production_by_client(date_str)
                daily_df['Report_Date'] = date_str
                all_data.append(daily_df)
            except Exception as e:
                print(f"Error getting data for {date_str}: {e}")

            current += timedelta(days=1)
    
        if not all_data:
            return {'Volvo': {'total_qty': 0, 'total_cost': 0}, 
                    'Cummins': {'total_qty': 0, 'total_cost': 0}}
    
        # Combinar todos los datos
        combined_df = pd.concat(all_data, ignore_index=True)
    
        # Calcular totales por cliente
        totals = {}
        for client in ['Volvo', 'Cummins']:
            client_data = combined_df[combined_df['Client'] == client]
            totals[client] = {
                'total_qty': int(client_data['Quantity'].sum()),
                'total_cost': float(client_data['Extended Cost'].sum()),
                'part_count': len(client_data['Part No'].unique())
            }
    
        return totals


    def get_scrap_cost_by_client(self, report_date: str) -> pd.DataFrame:
        """
        Obtiene el costo total de Scrap separado por cliente (Volvo/Cummins)
        basado en Workcenter
        
        Args:
            report_date: Fecha en formato 'YYYY-MM-DD'
        
        Returns:
            DataFrame con columnas: Workcenter_Code, Workcenter_Name, Scrap_Qty, Extended_Cost, Client
        """
        
        query = f"""
        SELECT 
            wc.Workcenter_Code,
            wc.Name AS Workcenter_Name,
            ROUND(SUM(s.Quantity), 0) AS Scrap_Qty,
            ROUND(SUM(s.Extended_Cost), 2) AS Extended_Cost
        FROM Part_v_Scrap s
        INNER JOIN Part_v_Workcenter wc 
            ON s.Workcenter_Key = wc.Workcenter_Key
            AND s.Plexus_Customer_No = wc.Plexus_Customer_No
        WHERE s.Plexus_Customer_No = {self.pcn}
            AND s.Scrap_Date >= '{report_date}' 
            AND s.Scrap_Date < DATEADD(day, 1, '{report_date}')
        GROUP BY 
            wc.Workcenter_Code, 
            wc.Name
        """
        
        with pyodbc.connect(self.conn_str) as conn:
            df = pd.read_sql(query, conn)
        
        # Workcenters de Volvo
        VOLVO_WORKCENTERS = {
            'HM Ensamble Frontal 2',
            'HM Ensamble Final 2'
        }
        
        # Clasificar por cliente
        df['Client'] = df['Workcenter_Name'].apply(
            lambda wc: 'Volvo' if wc in VOLVO_WORKCENTERS else 'Cummins'
        )
        
        return df

    def get_cogp_cost_by_client(self, report_date: str) -> pd.DataFrame:
        """
        Obtiene el costo total de COGP (producciÃ³n) separado por cliente
        
        Args:
            report_date: Fecha en formato 'YYYY-MM-DD'
        
        Returns:
            DataFrame con columnas: Part_No, Quantity, Extended_Cost, Part_Group, Client
        """
        
        query = f"""
        SELECT 
            p.Part_No AS [Part No],
            SUM(pe.Quantity) AS Quantity,
            ROUND(SUM(pe.Quantity * ISNULL(pc.Cost, 0)), 2) AS [Extended Cost],
            pg.Part_Group AS [Part Group]
        FROM Part_v_Production_e AS pe
            LEFT JOIN Part_v_Part_e AS p 
                ON pe.Part_Key = p.Part_Key
            
            LEFT JOIN Part_v_Workcenter AS wc 
                ON pe.Workcenter_Key = wc.Workcenter_Key
            
            LEFT JOIN Part_v_Part_Cost AS pc 
                ON pe.Part_Key = pc.Part_Key
                AND pc.PCN = {self.pcn}
                AND pc.Cost_Model_Key = 5689
            
            LEFT JOIN Part_v_Part_Group AS pg 
                ON p.Part_Group_Key = pg.Part_Group_Key
        WHERE CAST(pe.Report_Date AS DATE) = '{report_date}'
          AND pe.Plexus_Customer_No = {self.pcn}
          AND wc.Name LIKE '%Final%'
        GROUP BY 
            p.Part_No,
            pg.Part_Group
        """
        
        with pyodbc.connect(self.conn_str) as conn:
            df = pd.read_sql(query, conn)
        
        # Partes de Volvo (misma lista que en get_daily_production_by_client)
        VOLVO_PARTS = {
            '43301', '43302', '43303', '43304',
            '43305', '43306', '43291', '45294'
        }
        
        # Normalizar Part No
        df['Part No'] = (
            df['Part No']
            .astype(str)
            .str.strip()
            .str.split('.')
            .str[0]
        )
        
        # Clasificar por cliente
        df['Client'] = df['Part No'].apply(
            lambda part: 'Volvo' if part in VOLVO_PARTS else 'Cummins'
        )
        
        return df

    def calculate_scrap_cogp_percentage(self, report_date: str) -> dict:
        """
        Calcula el %COGP de Scrap para cada cliente
        
        FÃ³rmula: %COGP = (Total Extended Cost Scrap / Total Extended Cost COGP) Ã— 100
        
        Args:
            report_date: Fecha en formato 'YYYY-MM-DD'
        
        Returns:
            Dict con: {'Volvo': {'scrap_cost': X, 'cogp_cost': Y, 'scrap_cogp_pct': Z}, 
                       'Cummins': {...}}
        """
        
        # Obtener costos de Scrap por cliente
        scrap_df = self.get_scrap_cost_by_client(report_date)
        
        # Obtener costos de COGP por cliente
        cogp_df = self.get_cogp_cost_by_client(report_date)
        
        results = {}
        
        for client in ['Volvo', 'Cummins']:
            # Sumar costos de Scrap
            scrap_cost = scrap_df[scrap_df['Client'] == client]['Extended_Cost'].sum()
            
            # Sumar costos de COGP
            cogp_cost = cogp_df[cogp_df['Client'] == client]['Extended Cost'].sum()
            
            # Calcular porcentaje
            scrap_cogp_pct = (scrap_cost / cogp_cost * 100) if cogp_cost > 0 else 0
            
            results[client] = {
                'scrap_cost': round(scrap_cost, 2),
                'cogp_cost': round(cogp_cost, 2),
                'scrap_cogp_pct': round(scrap_cogp_pct, 2)
            }
        
        return results

    def get_production_history(self, start_date: str, end_date: str) -> pd.DataFrame:
        """
        Production History Report - ReplicaciÃƒÂ³n exacta del reporte Plex
        
        Query validado que coincide 100% con Plex Production History incluyendo:
        - Filtrado por PCN 306713
        - ConversiÃƒÂ³n de fecha UTC a Pacific Time
        - Joins a tablas dimensionales (Part, Operation, Workcenter)
        - Fila Total al final
        
        Args:
            start_date: Fecha inicio formato 'YYYY-MM-DD'
            end_date: Fecha fin formato 'YYYY-MM-DD'
            
        Returns:
            DataFrame con columnas: Production_Date, Part_No, Part_Name, Operation_Code,
                                   Operation_Description, Workcenter_Code, Quantity_Good,
                                   Quantity_Rejected, Quantity_Scrap, Gross_Earned_Labor_Hours
        """
        
        query = f"""
        -- Production History Report (Validated)
        SELECT 
            p.Plexus_Customer_No,
            CONVERT(DATE, p.Production_Date AT TIME ZONE 'UTC' AT TIME ZONE 'Pacific Standard Time') AS Production_Date,
            p.Part_Key,
            pt.Part_No,
            pt.Part_Name,
            p.Part_Operation_Key,
            po.Operation_Code,
            po.Operation_Description,
            p.Workcenter_Key,
            wc.Workcenter_Code,
            SUM(p.Quantity_Good) AS Quantity_Good,
            SUM(p.Quantity_Rejected) AS Quantity_Rejected,
            SUM(p.Quantity_Scrap) AS Quantity_Scrap,
            SUM(p.Gross_Earned_Labor_Hours) AS Gross_Earned_Labor_Hours
        FROM Part_v_Production_e p WITH (NOLOCK)
        LEFT JOIN Part_v_Part pt WITH (NOLOCK) 
            ON p.Part_Key = pt.Part_Key 
            AND p.Plexus_Customer_No = pt.Plexus_Customer_No
        LEFT JOIN Part_v_Part_Operation po WITH (NOLOCK)
            ON p.Part_Operation_Key = po.Part_Operation_Key 
            AND p.Plexus_Customer_No = po.Plexus_Customer_No
        LEFT JOIN Part_v_Workcenter wc WITH (NOLOCK)
            ON p.Workcenter_Key = wc.Workcenter_Key 
            AND p.Plexus_Customer_No = wc.Plexus_Customer_No
        WHERE p.Plexus_Customer_No = {self.pcn}
            AND p.Production_Date >= '{start_date}'
            AND p.Production_Date < '{end_date}'
        GROUP BY 
            p.Plexus_Customer_No,
            CONVERT(DATE, p.Production_Date AT TIME ZONE 'UTC' AT TIME ZONE 'Pacific Standard Time'),
            p.Part_Key,
            pt.Part_No,
            pt.Part_Name,
            p.Part_Operation_Key,
            po.Operation_Code,
            po.Operation_Description,
            p.Workcenter_Key,
            wc.Workcenter_Code
        
        UNION ALL
        
        -- Total Row
        SELECT 
            {self.pcn} AS Plexus_Customer_No,
            NULL AS Production_Date,
            NULL AS Part_Key,
            'Total' AS Part_No,
            NULL AS Part_Name,
            NULL AS Part_Operation_Key,
            NULL AS Operation_Code,
            NULL AS Operation_Description,
            NULL AS Workcenter_Key,
            NULL AS Workcenter_Code,
            SUM(p.Quantity_Good) AS Quantity_Good,
            SUM(p.Quantity_Rejected) AS Quantity_Rejected,
            SUM(p.Quantity_Scrap) AS Quantity_Scrap,
            SUM(p.Gross_Earned_Labor_Hours) AS Gross_Earned_Labor_Hours
        FROM Part_v_Production_e p WITH (NOLOCK)
        WHERE p.Plexus_Customer_No = {self.pcn}
            AND p.Production_Date >= '{start_date}'
            AND p.Production_Date < '{end_date}'
        
        ORDER BY Production_Date, Part_No
        """
        
        with pyodbc.connect(self.conn_str) as conn:
            df = pd.read_sql(query, conn)
            
        # Convertir Production_Date a datetime (serÃƒÂ¡ None en fila Total)
        df['Production_Date'] = pd.to_datetime(df['Production_Date'], errors='coerce')
        
        return df
    
    def get_scrap_report(self, start_date: str, end_date: str) -> pd.DataFrame:
        """
        Scrap Report - ReplicaciÃƒÂ³n exacta del reporte Plex de scrap
        
        Query validado que incluye:
        - Scrap quantities por fecha, parte, operaciÃƒÂ³n y workcenter
        - Razones de scrap (Scrap_Reason_Code y descripciÃƒÂ³n)
        - ConversiÃƒÂ³n de fecha UTC a Pacific Time
        - Fila Total
        
        Args:
            start_date: Fecha inicio formato 'YYYY-MM-DD'
            end_date: Fecha fin formato 'YYYY-MM-DD'
            
        Returns:
            DataFrame con scrap detallado y razones
        """
        
        query = f"""
        -- Scrap Report (Validated)
        SELECT 
            s.Plexus_Customer_No,
            CONVERT(DATE, s.Scrap_Date AT TIME ZONE 'UTC' AT TIME ZONE 'Pacific Standard Time') AS Scrap_Date,
            s.Part_Key,
            pt.Part_No,
            pt.Part_Name,
            s.Part_Operation_Key,
            po.Operation_Code,
            po.Operation_Description,
            s.Workcenter_Key,
            wc.Workcenter_Code,
            SUM(s.Quantity) AS Scrap_Quantity,
            s.Scrap_Reason_Key,
            sr.Scrap_Reason_Code,
            sr.Scrap_Reason
        FROM Part_v_Scrap s WITH (NOLOCK)
        LEFT JOIN Part_v_Part pt WITH (NOLOCK)
            ON s.Part_Key = pt.Part_Key 
            AND s.Plexus_Customer_No = pt.Plexus_Customer_No
        LEFT JOIN Part_v_Part_Operation po WITH (NOLOCK)
            ON s.Part_Operation_Key = po.Part_Operation_Key 
            AND s.Plexus_Customer_No = po.Plexus_Customer_No
        LEFT JOIN Part_v_Workcenter wc WITH (NOLOCK)
            ON s.Workcenter_Key = wc.Workcenter_Key 
            AND s.Plexus_Customer_No = wc.Plexus_Customer_No
        LEFT JOIN Part_v_Scrap_Reason sr WITH (NOLOCK)
            ON s.Scrap_Reason_Key = sr.Scrap_Reason_Key 
            AND s.Plexus_Customer_No = sr.Plexus_Customer_No
        WHERE s.Plexus_Customer_No = {self.pcn}
            AND s.Scrap_Date >= '{start_date}'
            AND s.Scrap_Date < '{end_date}'
        GROUP BY 
            s.Plexus_Customer_No,
            CONVERT(DATE, s.Scrap_Date AT TIME ZONE 'UTC' AT TIME ZONE 'Pacific Standard Time'),
            s.Part_Key,
            pt.Part_No,
            pt.Part_Name,
            s.Part_Operation_Key,
            po.Operation_Code,
            po.Operation_Description,
            s.Workcenter_Key,
            wc.Workcenter_Code,
            s.Scrap_Reason_Key,
            sr.Scrap_Reason_Code,
            sr.Scrap_Reason
        
        UNION ALL
        
        -- Total Row
        SELECT 
            {self.pcn} AS Plexus_Customer_No,
            NULL AS Scrap_Date,
            NULL AS Part_Key,
            'Total' AS Part_No,
            NULL AS Part_Name,
            NULL AS Part_Operation_Key,
            NULL AS Operation_Code,
            NULL AS Operation_Description,
            NULL AS Workcenter_Key,
            NULL AS Workcenter_Code,
            SUM(s.Quantity) AS Scrap_Quantity,
            NULL AS Scrap_Reason_Key,
            NULL AS Scrap_Reason_Code,
            NULL AS Scrap_Reason
        FROM Part_v_Scrap s WITH (NOLOCK)
        WHERE s.Plexus_Customer_No = {self.pcn}
            AND s.Scrap_Date >= '{start_date}'
            AND s.Scrap_Date < '{end_date}'
        
        ORDER BY Scrap_Date, Part_No
        """
        
        with pyodbc.connect(self.conn_str) as conn:
            df = pd.read_sql(query, conn)
            
        df['Scrap_Date'] = pd.to_datetime(df['Scrap_Date'], errors='coerce')
        
        return df
    
    def get_cogp_report(self, start_date: str, end_date: str) -> pd.DataFrame:
        """
        Cost of Goods Produced (COGP) Report - ReplicaciÃƒÂ³n exacta de Plex
        
        Query validado usando Part_v_Part_Cost con Cost_Model_Key = 18893
        Incluye Material, Labor, Burden, Outside Service costs
        
        Args:
            start_date: Fecha inicio formato 'YYYY-MM-DD'
            end_date: Fecha fin formato 'YYYY-MM-DD'
            
        Returns:
            DataFrame con costos por parte y operaciÃƒÂ³n
        """
        
        query = f"""
        -- COGP Report (Validated)
        SELECT 
            p.Plexus_Customer_No,
            CONVERT(DATE, p.Production_Date AT TIME ZONE 'UTC' AT TIME ZONE 'Pacific Standard Time') AS Production_Date,
            p.Part_Key,
            pt.Part_No,
            pt.Part_Name,
            p.Part_Operation_Key,
            po.Operation_Code,
            po.Operation_Description,
            p.Workcenter_Key,
            wc.Workcenter_Code,
            SUM(p.Quantity_Good) AS Quantity_Good,
            pc.Material_Cost,
            pc.Labor_Cost,
            pc.Burden_Cost,
            pc.Outside_Service_Cost,
            (pc.Material_Cost + pc.Labor_Cost + pc.Burden_Cost + pc.Outside_Service_Cost) AS Total_Unit_Cost,
            SUM(p.Quantity_Good) * (pc.Material_Cost + pc.Labor_Cost + pc.Burden_Cost + pc.Outside_Service_Cost) AS Total_COGP
        FROM Part_v_Production_e p WITH (NOLOCK)
        LEFT JOIN Part_v_Part pt WITH (NOLOCK) 
            ON p.Part_Key = pt.Part_Key 
            AND p.Plexus_Customer_No = pt.Plexus_Customer_No
        LEFT JOIN Part_v_Part_Operation po WITH (NOLOCK)
            ON p.Part_Operation_Key = po.Part_Operation_Key 
            AND p.Plexus_Customer_No = po.Plexus_Customer_No
        LEFT JOIN Part_v_Workcenter wc WITH (NOLOCK)
            ON p.Workcenter_Key = wc.Workcenter_Key 
            AND p.Plexus_Customer_No = wc.Plexus_Customer_No
        LEFT JOIN Part_v_Part_Cost pc WITH (NOLOCK)
            ON p.Part_Key = pc.Part_Key
            AND p.Plexus_Customer_No = pc.Plexus_Customer_No
            AND pc.Cost_Model_Key = 18893
        WHERE p.Plexus_Customer_No = {self.pcn}
            AND p.Production_Date >= '{start_date}'
            AND p.Production_Date < '{end_date}'
        GROUP BY 
            p.Plexus_Customer_No,
            CONVERT(DATE, p.Production_Date AT TIME ZONE 'UTC' AT TIME ZONE 'Pacific Standard Time'),
            p.Part_Key,
            pt.Part_No,
            pt.Part_Name,
            p.Part_Operation_Key,
            po.Operation_Code,
            po.Operation_Description,
            p.Workcenter_Key,
            wc.Workcenter_Code,
            pc.Material_Cost,
            pc.Labor_Cost,
            pc.Burden_Cost,
            pc.Outside_Service_Cost
        
        UNION ALL
        
        -- Total Row
        SELECT 
            {self.pcn} AS Plexus_Customer_No,
            NULL AS Production_Date,
            NULL AS Part_Key,
            'Total' AS Part_No,
            NULL AS Part_Name,
            NULL AS Part_Operation_Key,
            NULL AS Operation_Code,
            NULL AS Operation_Description,
            NULL AS Workcenter_Key,
            NULL AS Workcenter_Code,
            SUM(p.Quantity_Good) AS Quantity_Good,
            NULL AS Material_Cost,
            NULL AS Labor_Cost,
            NULL AS Burden_Cost,
            NULL AS Outside_Service_Cost,
            NULL AS Total_Unit_Cost,
            SUM(p.Quantity_Good * (pc.Material_Cost + pc.Labor_Cost + pc.Burden_Cost + pc.Outside_Service_Cost)) AS Total_COGP
        FROM Part_v_Production_e p WITH (NOLOCK)
        LEFT JOIN Part_v_Part_Cost pc WITH (NOLOCK)
            ON p.Part_Key = pc.Part_Key
            AND p.Plexus_Customer_No = pc.Plexus_Customer_No
            AND pc.Cost_Model_Key = 18893
        WHERE p.Plexus_Customer_No = {self.pcn}
            AND p.Production_Date >= '{start_date}'
            AND p.Production_Date < '{end_date}'
        
        ORDER BY Production_Date, Part_No
        """
        
        with pyodbc.connect(self.conn_str) as conn:
            df = pd.read_sql(query, conn)
            
        df['Production_Date'] = pd.to_datetime(df['Production_Date'], errors='coerce')
        
        return df
    
    def get_maintenance_data(self, start_date: str, end_date: str) -> pd.DataFrame:
        """
        Equipment Maintenance Work Requests
        
        Args:
            start_date: Fecha inicio formato 'YYYY-MM-DD'
            end_date: Fecha fin formato 'YYYY-MM-DD'
            
        Returns:
            DataFrame con work requests de mantenimiento
        """
        
        query = f"""
        SELECT 
            wr.Work_Request_No,
            wr.Equipment_No,
            eq.Equipment_Desc,
            eq.Equipment_Group,
            eq.Workcenter_Code,
            dept.Department_Name,
            wr.Maintenance_Hours,
            wr.Description AS Work_Request_Description,
            wr.Failure_Code,
            wr.Failure_Type,
            wr.Failure_Action,
            wr.Assigned_To,
            CONVERT(DATE, wr.Completed_Date AT TIME ZONE 'UTC' AT TIME ZONE 'Pacific Standard Time') AS Completed_Date,
            wr.Work_Request_Type
        FROM Part_v_Work_Request wr WITH (NOLOCK)
        LEFT JOIN Part_v_Equipment eq WITH (NOLOCK)
            ON wr.Equipment_Key = eq.Equipment_Key
            AND wr.Plexus_Customer_No = eq.Plexus_Customer_No
        LEFT JOIN Part_v_Department dept WITH (NOLOCK)
            ON eq.Department_Key = dept.Department_Key
            AND eq.Plexus_Customer_No = dept.Plexus_Customer_No
        WHERE wr.Plexus_Customer_No = {self.pcn}
            AND wr.Completed_Date >= '{start_date}'
            AND wr.Completed_Date < '{end_date}'
            AND wr.Work_Request_Status = 'Completed'
        ORDER BY wr.Completed_Date DESC
        """
        
        with pyodbc.connect(self.conn_str) as conn:
            df = pd.read_sql(query, conn)
            
        df.loc[:,'Completed_Date'] = pd.to_datetime(df['Completed_Date'], errors='coerce')
        
        return df
    
    def get_equipment_logs(self, start_date: str, end_date: str) -> pd.DataFrame:
        """
        Equipment Logs - eventos y registros de equipos
        
        Args:
            start_date: Fecha inicio formato 'YYYY-MM-DD'
            end_date: Fecha fin formato 'YYYY-MM-DD'
            
        Returns:
            DataFrame con logs de equipos
        """
        
        query = f"""
        SELECT 
            el.Equipment_No,
            eq.Equipment_Desc,
            CONVERT(DATE, el.Log_Date AT TIME ZONE 'UTC' AT TIME ZONE 'Pacific Standard Time') AS Log_Date,
            eq.Equipment_Group,
            el.Record_Type,
            el.Subsystem,
            el.Description,
            el.Notes AS Equipment_Log_Note,
            el.Recorded_By,
            el.Maintenance_Hours,
            el.Parts_Cost AS Item_Usage_Cost
        FROM Part_v_Equipment_Log el WITH (NOLOCK)
        LEFT JOIN Part_v_Equipment eq WITH (NOLOCK)
            ON el.Equipment_Key = eq.Equipment_Key
            AND el.Plexus_Customer_No = eq.Plexus_Customer_No
        WHERE el.Plexus_Customer_No = {self.pcn}
            AND el.Log_Date >= '{start_date}'
            AND el.Log_Date < '{end_date}'
        ORDER BY el.Log_Date DESC
        """
        
        with pyodbc.connect(self.conn_str) as conn:
            df = pd.read_sql(query, conn)
            
        df['Log_Date'] = pd.to_datetime(df['Log_Date'], errors='coerce')
        
        return df
    
    def get_equipment_master(self) -> pd.DataFrame:
        """
        Equipment Master - catÃƒÂ¡logo de equipos activos
        
        Returns:
            DataFrame con maestro de equipos
        """
        
        query = f"""
        SELECT 
            eq.Equipment_No AS ID,
            eq.Equipment_Desc AS Description,
            eq.Equipment_Group AS [Group],
            eq.Workcenter_Code AS Workcenter,
            dept.Department_Name AS Department,
            bldg.Building_Name AS Building,
            eq.Serial_No AS [Serial No],
            eq.Brand,
            eq.Equipment_Type AS Type,
            eq.Model,
            eq.Status,
            eq.Priority AS [Equipment Priority],
            eq.Notes AS Note
        FROM Part_v_Equipment eq WITH (NOLOCK)
        LEFT JOIN Part_v_Department dept WITH (NOLOCK)
            ON eq.Department_Key = dept.Department_Key
            AND eq.Plexus_Customer_No = dept.Plexus_Customer_No
        LEFT JOIN Part_v_Building bldg WITH (NOLOCK)
            ON eq.Building_Key = bldg.Building_Key
            AND eq.Plexus_Customer_No = bldg.Plexus_Customer_No
        WHERE eq.Plexus_Customer_No = {self.pcn}
            AND eq.Active = 1
        ORDER BY eq.Equipment_No
        """
        
        with pyodbc.connect(self.conn_str) as conn:
            df = pd.read_sql(query, conn)
            
        return df


    
    def get_earned_labor_hours(self, report_date: str) -> float:
        """
        Calcula las Earned Labor Hours usando tiempos estándar
        
        Fórmula: Quantity × Machine_Time_Per_Piece × Crew_Factor
        
        Args:
            report_date: Fecha en formato 'YYYY-MM-DD'
        
        Returns:
            Total Earned Labor Hours para el día
        """
        
        query = f"""
        SELECT 
            ROUND(SUM(
                pe.Quantity * 
                CASE 
                    WHEN wc.Name = 'Velocidad Corte y Formado de IC' AND pop.Operation_No = '25' THEN 0.006167 * 1.243
                    WHEN wc.Name = 'Velocidad Ensamble de Copa' AND pop.Operation_No = '90' THEN 0.005667 * 1.235
                    WHEN wc.Name = 'Velocidad Ensamble de Transportador' AND pop.Operation_No = '60' THEN 0.004333 * 5.154
                    WHEN wc.Name = 'Velocidad QC Inspección' AND pop.Operation_No = '63' THEN 0.004333 * 0.00
                    WHEN wc.Name = 'TULC Encapsulado Final' AND pop.Operation_No = '337' THEN 0.009125 * 2.26
                    WHEN wc.Name = 'TULC Ensamble de Sensor' AND pop.Operation_No = '312' THEN 0.009125 * 3.3836
                    WHEN wc.Name = 'TULC Ensamble Final' AND pop.Operation_No = '420' THEN 0.012636 * 13.185
                    WHEN wc.Name = 'TULC Soldadura de Sensores' AND pop.Operation_No = '342' THEN 0.007240 * 1.0884
                    WHEN wc.Name = 'HM Ensamble Bobina' AND pop.Operation_No = '885' THEN 0.013890 * 1.3846
                    WHEN wc.Name = 'HM Ensamble de Servicio' AND pop.Operation_No = '30' THEN 0.029000 * 1.31
                    WHEN wc.Name = 'HM Ensamble Final 2' AND pop.Operation_No = '905' THEN 0.020000 * 13.75
                    WHEN wc.Name = 'HM Ensamble Final 3' AND pop.Operation_No = '980' THEN 0.020000 * 5.00
                    WHEN wc.Name = 'HM Ensamble Frontal 2' AND pop.Operation_No = '715' THEN 0.020000 * 2.50
                    WHEN wc.Name = 'HM Ensamble Frontal 3' AND pop.Operation_No = '765' THEN 0.013890 * 1.3846
                    WHEN wc.Name = 'HM Ensamble Frontal 3' AND pop.Operation_No = '905' THEN 0.020000 * 2.50
                    WHEN wc.Name = 'HM Proto 1' AND pop.Operation_No = '505' THEN 0.005702 * 1.279
                    ELSE 0
                END
            ), 2) AS Earned_Labor_Hours
        FROM Part_v_Production_e AS pe
            LEFT JOIN Part_v_Workcenter AS wc 
                ON pe.Workcenter_Key = wc.Workcenter_Key
                AND pe.Plexus_Customer_No = wc.Plexus_Customer_No
            LEFT JOIN Part_v_Part_Operation AS pop 
                ON pe.Part_Operation_Key = pop.Part_Operation_Key
                AND pe.Plexus_Customer_No = pop.Plexus_Customer_No
        WHERE CAST(pe.Report_Date AS DATE) = '{report_date}'
          AND pe.Plexus_Customer_No = {self.pcn}
        """
        
        with pyodbc.connect(self.conn_str) as conn:
            result = pd.read_sql(query, conn)
            
        if not result.empty and result.iloc[0]['Earned_Labor_Hours'] is not None:
            return float(result.iloc[0]['Earned_Labor_Hours'])
        else:
            return 0.0
        
    def get_production_by_range(self, start_date_str, end_date_str):
        """
        Versión Definitiva: Usa CAST(AS DATE) exactamente igual que 
        tu función diaria que sí funciona.
        """
        query = f"""
        SELECT 
            CAST(pe.Report_Date AS DATE) as Record_Date,
            p.Part_No AS [Part No],
            SUM(pe.Quantity) AS Quantity
        FROM Part_v_Production_e AS pe
        LEFT JOIN Part_v_Part_e AS p 
            ON pe.Part_Key = p.Part_Key
        LEFT JOIN Part_v_Workcenter AS wc 
            ON pe.Workcenter_Key = wc.Workcenter_Key
        -- Filtros idénticos a get_daily_production_heater_modules
        WHERE CAST(pe.Report_Date AS DATE) >= '{start_date_str}' 
          AND CAST(pe.Report_Date AS DATE) <= '{end_date_str}'
          AND pe.Plexus_Customer_No = {self.pcn}
          AND wc.Name LIKE '%Final%'
        GROUP BY 
            CAST(pe.Report_Date AS DATE),
            p.Part_No
        """
        
        # Debug en consola para verificar fechas
        print(f"DEBUG SQL: Consultando desde {start_date_str} hasta {end_date_str}")
        
        try:
            with self.connect() as conn:
                df = pd.read_sql(query, conn)
            
            if df.empty:
                print("DEBUG: 0 filas encontradas.")
                return pd.DataFrame(columns=['Record_Date', 'Client', 'Quantity'])

            # --- Lógica de Clasificación (Volvo vs Cummins) ---
            # Limpiar Part No
            df['Part No'] = df['Part No'].astype(str).str.strip().str.split('.').str[0]

            # Lista Oficial de Volvo
            VOLVO_PARTS = {
                '43301','43302','43303','43304',
                '43305','43306','43291','45294'
            }

            # Asignar Cliente
            df['Client'] = df['Part No'].apply(
                lambda part: 'Volvo' if part in VOLVO_PARTS else 'Cummins'
            )
            
            # Asegurar que la fecha sea string para que Python la pueda filtrar
            df['Record_Date'] = pd.to_datetime(df['Record_Date']).dt.strftime('%Y-%m-%d')
            
            print(f"DEBUG: {len(df)} registros encontrados. Ejemplo: {df.iloc[0]['Part No']}")
            return df

        except Exception as e:
            print(f"ERROR SQL: {e}")
            return pd.DataFrame(columns=['Record_Date', 'Client', 'Quantity'])


    def calculate_yield_by_client(self, report_date: str) -> dict:
        """
        Calcula el Yield por cliente basado en workcenters específicos

        Yield = (Production / (Production + Scrap)) × 100

        Workcenters:
        - Volvo: HM Ensamble Final 2, HM Ensamble Frontal 2
        - Cummins: HM Ensamble de Servicio, HM Empaque

        Args:
            report_date: Fecha en formato 'YYYY-MM-DD'

        Returns:
            Dict con: {'Volvo': {'production': X, 'scrap': Y, 'yield_pct': Z},
                       'Cummins': {...},
                       'Total': {...}}
        """

        # Query 1: Obtener producción por workcenter
        production_query = f"""
        SELECT
            wc.Name AS Workcenter,
            SUM(pe.Quantity) AS Quantity
        FROM Part_v_Production_e pe
        INNER JOIN Part_v_Workcenter wc
            ON pe.Workcenter_Key = wc.Workcenter_Key
            AND pe.Plexus_Customer_No = wc.Plexus_Customer_No
        WHERE pe.Plexus_Customer_No = {self.pcn}
          AND CAST(pe.Report_Date AS DATE) = '{report_date}'
          AND wc.Name IN ('HM Ensamble Frontal 2', 'HM Ensamble Final 2', 'HM Ensamble de Servicio', 'HM Empaque')
        GROUP BY wc.Name
        """

        # Query 2: Obtener scrap por workcenter (solo para partes que tuvieron producción ese día)
        scrap_query = f"""
        SELECT
            wc.Name AS Workcenter,
            SUM(s.Quantity) AS Scrap_Qty
        FROM Part_v_Scrap s
        INNER JOIN Part_v_Workcenter wc
            ON s.Workcenter_Key = wc.Workcenter_Key
            AND s.Plexus_Customer_No = wc.Plexus_Customer_No
        WHERE s.Plexus_Customer_No = {self.pcn}
          AND CAST(s.Scrap_Date AS DATE) = '{report_date}'
          AND wc.Name IN ('HM Ensamble Frontal 2', 'HM Ensamble Final 2', 'HM Ensamble de Servicio', 'HM Empaque')
          AND s.Part_Key IN (
              SELECT DISTINCT pe.Part_Key
              FROM Part_v_Production_e pe
              WHERE pe.Plexus_Customer_No = {self.pcn}
                AND CAST(pe.Report_Date AS DATE) = '{report_date}'
          )
        GROUP BY wc.Name
        """

        # Workcenters por cliente
        VOLVO_WORKCENTERS = {'HM Ensamble Final 2', 'HM Ensamble Frontal 2'}
        CUMMINS_WORKCENTERS = {'HM Ensamble de Servicio', 'HM Empaque'}

        # Inicializar resultados
        results = {
            'Volvo': {'production': 0, 'scrap': 0, 'yield_pct': 0.0},
            'Cummins': {'production': 0, 'scrap': 0, 'yield_pct': 0.0},
            'Total': {'production': 0, 'scrap': 0, 'yield_pct': 0.0}
        }

        try:
            with pyodbc.connect(self.conn_str) as conn:
                # Ejecutar query de producción
                prod_df = pd.read_sql(production_query, conn)

                # Ejecutar query de scrap
                scrap_df = pd.read_sql(scrap_query, conn)

            # Procesar producción
            for _, row in prod_df.iterrows():
                workcenter = row['Workcenter']
                quantity = int(row['Quantity'])

                if workcenter in VOLVO_WORKCENTERS:
                    results['Volvo']['production'] += quantity
                elif workcenter in CUMMINS_WORKCENTERS:
                    results['Cummins']['production'] += quantity

                results['Total']['production'] += quantity

            # Procesar scrap
            for _, row in scrap_df.iterrows():
                workcenter = row['Workcenter']
                scrap_qty = int(row['Scrap_Qty'])

                if workcenter in VOLVO_WORKCENTERS:
                    results['Volvo']['scrap'] += scrap_qty
                elif workcenter in CUMMINS_WORKCENTERS:
                    results['Cummins']['scrap'] += scrap_qty

                results['Total']['scrap'] += scrap_qty

            # Calcular Yield para cada cliente
            for client in ['Volvo', 'Cummins', 'Total']:
                prod = results[client]['production']
                scrap = results[client]['scrap']
                total_pieces = prod + scrap

                if total_pieces > 0:
                    results[client]['yield_pct'] = round((prod / total_pieces) * 100, 2)
                else:
                    results[client]['yield_pct'] = 100.0  # No hay datos, asumir 100%

        except Exception as e:
            print(f"Error calculating yield: {e}")

        return results


# Streamlit cache decorator para conexiones
@st.cache_resource
def get_plex_connector(dsn: str, username: str, password: str, custom_properties: Optional[dict] = None):
    return PlexConnector(dsn, username, password, custom_properties)