"""
Improved PDF Generator for Ops Daily Report
Creates PDFs that closely match the screen view including charts
"""

import io
from datetime import datetime, timedelta
import pandas as pd
import plotly.graph_objects as go
import plotly.io as pio
from reportlab.lib import colors
from reportlab.lib.pagesizes import letter, landscape
from reportlab.platypus import (SimpleDocTemplate, Table, TableStyle, Paragraph, 
                                Spacer, PageBreak, Image, KeepTogether)
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import inch
from reportlab.lib.enums import TA_CENTER, TA_LEFT, TA_RIGHT


def create_ops_daily_pdf_improved(selected_date, business_unit, view_mode, 
                                   production_data_volvo, production_data_cummins, 
                                   kpi_data_volvo, kpi_data_cummins,
                                   volvo_weekly_target, cummins_weekly_target,
                                   volvo_wip_actual=0, volvo_wip_goal=500,
                                   cummins_wip_actual=0, cummins_wip_goal=200,
                                   days_without_incident=0, productivity_pct=0.0,
                                   get_target_for_date_func=None):
    """
    Create a comprehensive PDF report that matches the screen layout
    
    Args:
        selected_date: Selected report date
        business_unit: Business unit filter ("All", "Volvo", "Cummins")
        view_mode: View mode ("Daily", "Weekly", "Month")
        production_data_volvo: Production data dictionary for Volvo
        production_data_cummins: Production data dictionary for Cummins
        kpi_data_volvo: KPI metrics for Volvo
        kpi_data_cummins: KPI metrics for Cummins
        volvo_weekly_target: Weekly target for Volvo
        cummins_weekly_target: Weekly target for Cummins
        volvo_wip_actual: WIP actual for Volvo (default: 0)
        volvo_wip_goal: WIP goal for Volvo (default: 500)
        cummins_wip_actual: WIP actual for Cummins (default: 0)
        cummins_wip_goal: WIP goal for Cummins (default: 200)
        days_without_incident: Safety days counter (default: 0)
        productivity_pct: Overall productivity percentage (default: 0.0)
        get_target_for_date_func: Function to get daily target for a date (optional)
    
    Returns:
        BytesIO buffer with PDF content
    """
    
    buffer = io.BytesIO()
    
    # Use landscape for better chart visibility
    doc = SimpleDocTemplate(
        buffer, 
        pagesize=landscape(letter),
        rightMargin=0.5*inch, 
        leftMargin=0.5*inch,
        topMargin=0.5*inch, 
        bottomMargin=0.5*inch
    )
    
    # Styles
    styles = getSampleStyleSheet()
    
    title_style = ParagraphStyle(
        'CustomTitle',
        parent=styles['Heading1'],
        fontSize=20,
        textColor=colors.HexColor('#000000'),
        spaceAfter=12,
        alignment=TA_CENTER,
        fontName='Helvetica-Bold'
    )
    
    heading_style = ParagraphStyle(
        'CustomHeading',
        parent=styles['Heading2'],
        fontSize=14,
        textColor=colors.HexColor('#000000'),
        spaceAfter=8,
        spaceBefore=12,
        fontName='Helvetica-Bold',
        borderWidth=0,
        borderColor=colors.HexColor('#000000'),
        borderPadding=4,
        backColor=colors.HexColor('#EBEBEB')
    )
    
    subheading_style = ParagraphStyle(
        'CustomSubHeading',
        parent=styles['Heading3'],
        fontSize=11,
        textColor=colors.HexColor('#000000'),
        spaceAfter=6,
        fontName='Helvetica-Bold'
    )
    
    normal_style = ParagraphStyle(
        'CustomNormal',
        parent=styles['Normal'],
        fontSize=9,
        textColor=colors.black
    )
    
    # PDF content
    story = []
    
    # ==================================================================================
    # HEADER SECTION
    # ==================================================================================
    
    # Main title
    story.append(Paragraph("Ops Daily Report Out Tijuana", title_style))
    
    # Date and info header
    header_data = [
        ['Report Date:', selected_date.strftime('%B %d, %Y')],
        ['View Mode:', view_mode],
        ['Business Unit:', business_unit],
        ['Safety:', f'{days_without_incident} Days No Incidents/Accidents']
    ]
    
    header_table = Table(header_data, colWidths=[1.5*inch, 3*inch])
    header_table.setStyle(TableStyle([
        ('FONTNAME', (0, 0), (0, -1), 'Helvetica-Bold'),
        ('FONTSIZE', (0, 0), (-1, -1), 9),
        ('TEXTCOLOR', (0, 0), (0, -1), colors.HexColor('#6b7280')),
        ('ALIGN', (0, 0), (-1, -1), 'LEFT'),
        ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
    ]))
    
    story.append(header_table)
    story.append(Spacer(1, 0.2*inch))
    
    # Productivity Bar
    productivity_bar_data = [[
        Paragraph(f'<b>Productivity: {productivity_pct:.1f}%</b>', normal_style)
    ]]
    
    productivity_table = Table(productivity_bar_data, colWidths=[9*inch])
    productivity_table.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (-1, -1), colors.HexColor('#99D9EA')),
        ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
        ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
        ('TOPPADDING', (0, 0), (-1, -1), 8),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 8),
    ]))
    
    story.append(productivity_table)
    story.append(Spacer(1, 0.3*inch))
    
    # ==================================================================================
    # HELPER FUNCTIONS
    # ==================================================================================
    
    def create_kpi_cards_table(kpi_data, wip_actual, wip_goal):
        """Create KPI cards as a table"""
        
        production_actual = kpi_data.get('production_actual', 0)
        production_target = kpi_data.get('production_target', 100)
        yield_actual = kpi_data.get('yield_actual', 0)
        yield_target = kpi_data.get('yield_target', 98)
        scrap_actual = kpi_data.get('scrap_actual', 0)
        scrap_target = kpi_data.get('scrap_target', 2)
        
        # Calculate WIP percentage
        wip_pct = (wip_actual / wip_goal * 100) if wip_goal > 0 else 0
        
        kpi_headers = ['Production', 'WIP (Line)', 'Yield', 'Scrap %COGP']
        kpi_values = [
            f'{production_actual:.1f}%',
            f'{wip_actual}',
            f'{yield_actual:.1f}%',
            f'{scrap_actual:.2f}%'
        ]
        kpi_targets = [
            f'Target: {production_target:.0f}%',
            f'Goal: {wip_goal}',
            f'Target: {yield_target:.0f}%',
            f'Target: < {scrap_target:.0f}%'
        ]
        kpi_deltas = [
            f'{production_actual - production_target:+.1f} pp',
            f'{wip_pct:.1f}%',
            f'{yield_actual - yield_target:+.1f} pp',
            f'{scrap_actual - scrap_target:+.2f} pp'
        ]
        
        kpi_data_table = [
            kpi_headers,
            kpi_values,
            kpi_targets,
            kpi_deltas
        ]
        
        kpi_table = Table(kpi_data_table, colWidths=[2.2*inch] * 4)
        kpi_table.setStyle(TableStyle([
            # Headers
            ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#d1d5db')),
            ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
            ('FONTSIZE', (0, 0), (-1, 0), 9),
            ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
            ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
            
            # Values
            ('FONTNAME', (0, 1), (-1, 1), 'Helvetica-Bold'),
            ('FONTSIZE', (0, 1), (-1, 1), 14),
            
            # Targets and Deltas
            ('FONTSIZE', (0, 2), (-1, 3), 8),
            ('TEXTCOLOR', (0, 2), (-1, 2), colors.HexColor('#6b7280')),
            
            # Grid
            ('GRID', (0, 0), (-1, -1), 0.5, colors.black),
            ('TOPPADDING', (0, 0), (-1, -1), 6),
            ('BOTTOMPADDING', (0, 0), (-1, -1), 6),
        ]))
        
        return kpi_table
    
    def create_production_table(production_data, weekly_target, monday_date, view_mode, business_unit, get_target_for_date_func=None):
        """Create production table with daily/weekly/monthly data - DYNAMIC VERSION
       Args:
            production_data: Dictionary with production data by date
                weekly_target: Weekly production target
            monday_date: Monday of the week
            view_mode: View mode (Daily, Weekly, Month)
            business_unit: Business unit name
            get_target_for_date_func: Function to get daily targets
        """
    
        from datetime import datetime, timedelta, date
    
    # Get selected_date from production data (last date with data)
        if production_data:
            selected_date = max(production_data.keys())
        else:
            selected_date = datetime.now().date()
    
        # ==================================================================================
        # DYNAMIC DAY DETECTION - Same logic as screen version
        # ==================================================================================
    
        if view_mode == "Month":
            # Month mode - not implementing dynamic detection for now
            # Use existing logic
            day_names = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 
                        'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec']
        elif view_mode == "Weekly":
            # Weekly mode - not implementing dynamic detection for now
            day_names = ['WK1', 'WK2', 'WK3', 'WK4', 'WK5']
        else:
            # DAILY MODE - DYNAMIC DETECTION (Mon-Sun)
            week_dates = []
            all_day_names = ['Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat', 'Sun']
        
            for i in range(7):
                day_date = monday_date + timedelta(days=i)
            
            # Check if this date has data OR if it's before/equal to selected_date
                has_data = day_date in production_data
                is_past_or_today = day_date <= selected_date
            
            # Only include days that have data OR days that have passed
                if has_data or is_past_or_today:
                    week_dates.append({
                        'day': all_day_names[i],
                        'date': day_date,
                        'has_data': has_data
                    })
        
            day_names = [wd['day'] for wd in week_dates]
    
        # Headers
        headers = ['Day', 'Date', 'Produced', 'Target', '%', 
                    'Produced Cum.', 'Goal Cum.', '% Cum.', 'Scrap COGP%']
    
        table_data = [headers]
    
        cumulative_produced = 0 
        cumulative_target = 0
        cumulative_scrap_cost = 0
        cumulative_cogp_cost = 0
    
    # Build rows based on view mode
        if view_mode == "Daily":
            # Use dynamic week_dates
            for day_info in week_dates:
                day_date = day_info['date']
                day_name = day_info['day']
            
            # Get daily target
                if get_target_for_date_func:
                    daily_target = get_target_for_date_func(day_date, business_unit)
                else:
                    daily_target = 450  # Default
            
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
                
                # Calculate cumulative scrap
                    if day_date in production_data:
                        cumulative_scrap_cost += production_data[day_date].get('scrap_cost', 0)
                        cumulative_cogp_cost += production_data[day_date].get('cogp_cost', 0)
                
                    scrap_cogp_cumulative = (cumulative_scrap_cost / cumulative_cogp_cost * 100) if cumulative_cogp_cost > 0 else 0
                
                    row = [
                        day_name,
                        day_date.strftime('%m/%d/%Y'),
                        str(produced),
                        str(target),
                        f'{pct:.1f}%',
                        str(cumulative_produced),
                        str(cumulative_target),
                        f'{pct_cumulative:.1f}%',
                        f'{scrap_cogp_cumulative:.2f}%'
                    ]
                else:
                    # Future day
                    row = [
                        day_name, 
                        day_date.strftime('%m/%d/%Y'), 
                        '', 
                        str(daily_target), 
                        '', '', '', '', ''
                    ]
            
                table_data.append(row)
        else:
            # Weekly/Monthly mode - use original logic
            for i in range(len(day_names)):
                if view_mode == "Weekly":
                    day_date = monday_date + timedelta(weeks=i)
                else:
                    day_date = monday_date + timedelta(days=i)
            
                if day_date <= selected_date:
                    if day_date in production_data:
                        produced = production_data[day_date]['produced']
                        target = production_data[day_date].get('target', 0)
                    else:
                        produced = 0
                        target = 0
                
                    pct = (produced / target * 100) if target > 0 else 0
                    cumulative_produced += produced
                    cumulative_target += target
                    pct_cumulative = (cumulative_produced / cumulative_target * 100) if cumulative_target > 0 else 0
                
                    scrap_cogp = 0  # Simplified for weekly/monthly
                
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
                    row = [day_names[i], '', '', '', '', '', '', '', '']
            
                table_data.append(row)
    
        # Total row
        total_pct = (cumulative_produced / weekly_target * 100) if weekly_target > 0 else 0
        table_data.append(['Total', '', str(cumulative_produced), str(weekly_target), 
                      f'{total_pct:.1f}%', '', '', '', ''])
    
        # Create table
        prod_table = Table(table_data, colWidths=[0.6*inch, 1*inch, 0.8*inch, 0.7*inch, 
                                              0.6*inch, 0.9*inch, 0.9*inch, 0.8*inch, 0.9*inch])
    
        # Style with color coding
        style_list = [
            ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#d1d5db')),
            ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
            ('FONTSIZE', (0, 0), (-1, 0), 8),
            ('FONTSIZE', (0, 1), (-1, -1), 8),
            ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
            ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
            ('GRID', (0, 0), (-1, -1), 0.5, colors.black),
            ('TOPPADDING', (0, 0), (-1, -1), 4),
            ('BOTTOMPADDING', (0, 0), (-1, -1), 4),
            ('BACKGROUND', (0, -1), (-1, -1), colors.HexColor('#f3f4f6')),
            ('FONTNAME', (0, -1), (-1, -1), 'Helvetica-Bold'),
        ]
    
    # Color code percentage cells
        for i in range(1, len(table_data) - 1):
            # Daily %
            if table_data[i][4]:
                try:
                    pct_val = float(table_data[i][4].replace('%', ''))
                    if pct_val >= 100:
                        bg_color = colors.HexColor('#86efac')
                    elif pct_val >= 75:
                        bg_color = colors.HexColor('#fde047')
                    else:
                        bg_color = colors.HexColor('#fca5a5')
                    style_list.append(('BACKGROUND', (4, i), (4, i), bg_color))
                except:
                    pass
        
            # Cumulative %
            if table_data[i][7]:
                try:
                    pct_val = float(table_data[i][7].replace('%', ''))
                    if pct_val >= 100:
                        bg_color = colors.HexColor('#86efac')
                    elif pct_val >= 95:
                        bg_color = colors.HexColor('#fde047')
                    else:
                        bg_color = colors.HexColor('#fca5a5')
                    style_list.append(('BACKGROUND', (7, i), (7, i), bg_color))
                except:
                    pass
        
        # Scrap COGP %
            if table_data[i][8]:
                try:
                    scrap_val = float(table_data[i][8].replace('%', ''))
                    if scrap_val < 2:
                        bg_color = colors.HexColor('#86efac')
                    elif scrap_val < 3:
                        bg_color = colors.HexColor('#fde047')
                    else:
                        bg_color = colors.HexColor('#fca5a5')
                    style_list.append(('BACKGROUND', (8, i), (8, i), bg_color))
                except:
                    pass
    
        prod_table.setStyle(TableStyle(style_list))
    
        return prod_table

    def create_chart_images(production_data, monday_date, client_name, wip_actual, wip_goal, business_unit="Volvo", get_wip_for_date_func=None):
        """Generate chart images from production data"""
    
        # Prepare data for charts
        chart_data = []
        cumulative_produced = 0
        cumulative_target = 0
        cumulative_scrap_cost = 0
        cumulative_cogp_cost = 0
    
        day_names = ['Mon', 'Tue', 'Wed', 'Thu', 'Fri']
    
        for i in range(5):
            day_date = monday_date + timedelta(days=i)
        
            if day_date in production_data:
                data = production_data[day_date]
                produced = data.get('produced', 0)
                target = data.get('target', 0)
            
                cumulative_produced += produced
                cumulative_target += target
                pct_cumulative = (cumulative_produced / cumulative_target * 100) if cumulative_target > 0 else 0
            
                cumulative_scrap_cost += data.get('scrap_cost', 0)
                cumulative_cogp_cost += data.get('cogp_cost', 0)
                scrap_cogp = (cumulative_scrap_cost / cumulative_cogp_cost * 100) if cumulative_cogp_cost > 0 else 0
            
                chart_data.append({
                    'day': day_names[i],
                    'produced': produced,
                    'target': target,
                    'cumulative_produced': cumulative_produced,
                    'cumulative_target': cumulative_target,
                    'pct_cumulative': pct_cumulative,
                    'scrap_cogp': scrap_cogp
                })
    
        chart_images = []
    
        if len(chart_data) > 0:
            # Chart 1: Production vs Target WITH DATA LABELS
            fig1 = go.Figure()
        
            # Get max value for y-axis range
            max_produced = max([d['produced'] for d in chart_data]) if chart_data else 0
            max_target = max([d['target'] for d in chart_data]) if chart_data else 0
            max_val = max(max_produced, max_target)
        
            fig1.add_trace(go.Bar(
                x=[d['day'] for d in chart_data],
                y=[d['produced'] for d in chart_data],
                name='Produced',
                marker_color='#3b82f6',
                text=[d['produced'] for d in chart_data],
                textposition='outside',
                textfont=dict(size=11, color='#000000')
            ))
            fig1.add_trace(go.Bar(
                x=[d['day'] for d in chart_data],
                y=[d['target'] for d in chart_data],
                name='Target',
                marker_color='#ef4444',
                text=[d['target'] for d in chart_data],
                textposition='outside',
                textfont=dict(size=11, color='#000000')
            ))
            fig1.update_layout(
                title=f'Daily Production vs Target - {client_name}',
                xaxis_title='',
                yaxis_title='Units',
                height=250,
                width=400,
                showlegend=True,
                legend=dict(orientation='h', yanchor='bottom', y=1.02, xanchor='right', x=1),
                margin=dict(l=40, r=20, t=60, b=40),
                barmode='group',
                font=dict(size=10),
                yaxis=dict(range=[0, max_val * 1.15])
            )
        
            img1_bytes = pio.to_image(fig1, format='png', width=400, height=250)
            img1 = Image(io.BytesIO(img1_bytes), width=3.5*inch, height=2.2*inch)
            chart_images.append(img1)
        
            # Chart 2: WIP Actual vs Goal WITH DATA LABELS
            fig2 = go.Figure()
        
            wip_actual_data = [wip_actual] * len(chart_data)
            wip_goal_data = [wip_goal] * len(chart_data)
            max_wip_val = max(wip_actual, wip_goal)
        
            fig2.add_trace(go.Bar(
                x=[d['day'] for d in chart_data],
                y=wip_actual_data,
                name='Actual',
                marker_color='#3b82f6',
                text=wip_actual_data,
                textposition='outside',
                textfont=dict(size=11, color='#000000')
            ))
            fig2.add_trace(go.Bar(
                x=[d['day'] for d in chart_data],
                y=wip_goal_data,
                name='Goal',
                marker_color='#f59e0b',
                text=wip_goal_data,
                textposition='outside',
                textfont=dict(size=11, color='#000000')
            ))
            fig2.update_layout(
                title=f'WIP Actual vs Goal - {client_name}',
                xaxis_title='',
                yaxis_title='Units',
                height=250,
                width=400,
                showlegend=True,
                legend=dict(orientation='h', yanchor='bottom', y=1.02, xanchor='right', x=1),
                margin=dict(l=40, r=20, t=60, b=40),
                barmode='group',
                font=dict(size=10),
                yaxis=dict(range=[0, max_wip_val * 1.15])
            )
        
            img2_bytes = pio.to_image(fig2, format='png', width=400, height=250)
            img2 = Image(io.BytesIO(img2_bytes), width=3.5*inch, height=2.2*inch)
            chart_images.append(img2)
        
            # Chart 3: Cumulative Produced vs Goal WITH DATA LABELS
            fig3 = go.Figure()
        
            max_cum_produced = max([d['cumulative_produced'] for d in chart_data]) if chart_data else 0
            max_cum_target = max([d['cumulative_target'] for d in chart_data]) if chart_data else 0
            max_cum_val = max(max_cum_produced, max_cum_target)
        
            fig3.add_trace(go.Scatter(
                x=[d['day'] for d in chart_data],
                y=[d['cumulative_produced'] for d in chart_data],
                name='Produced',
                mode='lines+markers+text',
                line=dict(color='#3b82f6', width=2),
                marker=dict(size=8),
                text=[d['cumulative_produced'] for d in chart_data],
                textposition='top center',
                textfont=dict(size=11, color='#3b82f6')
            ))
            fig3.add_trace(go.Scatter(
                x=[d['day'] for d in chart_data],
                y=[d['cumulative_target'] for d in chart_data],
                name='Goal',
                mode='lines+markers+text',
                line=dict(color='#f59e0b', width=2),
                marker=dict(size=8),
                text=[d['cumulative_target'] for d in chart_data],
                textposition='bottom center',
                textfont=dict(size=11, color='#f59e0b')
            ))
            fig3.update_layout(
                title=f'Produced Cumulative vs Goal - {client_name}',
                xaxis_title='',
                yaxis_title='Units',
                height=250,
                width=400,
                showlegend=True,
                legend=dict(orientation='h', yanchor='bottom', y=1.02, xanchor='right', x=1),
                margin=dict(l=40, r=20, t=60, b=40),
                font=dict(size=10),
                yaxis=dict(range=[0, max_cum_val * 1.15])
            )
        
            img3_bytes = pio.to_image(fig3, format='png', width=400, height=250)
            img3 = Image(io.BytesIO(img3_bytes), width=3.5*inch, height=2.2*inch)
            chart_images.append(img3)
        
            # Chart 4: Cumulative Scrap COGP % WITH DATA LABELS
            fig4 = go.Figure()
            x_vals = list(range(len(chart_data)))
            scrap_vals = [d['scrap_cogp'] for d in chart_data]
        
            # Format scrap values for display (2 decimal places)
            scrap_text = [f"{val:.2f}%" for val in scrap_vals]
        
            max_scrap = max(scrap_vals) if scrap_vals else 0
            y_max = max(max_scrap, 2) * 1.2
        
            fig4.add_trace(go.Scatter(
                x=x_vals,
                y=scrap_vals,
                name='Scrap COGP%',
                mode='lines+markers+text',
                line=dict(color='#3b82f6', width=2),
                marker=dict(size=8),
                text=scrap_text,
                textposition='top center',
                textfont=dict(size=11, color='#3b82f6')
            ))
            fig4.add_trace(go.Scatter(
                x=[0, len(chart_data)-1],
                y=[2, 2],
                name='Goal < 2%',
                mode='lines',
                line=dict(color='#ef4444', width=2, dash='solid')
            ))
            fig4.update_layout(
                title=f'Cumulative Scrap COGP % - {client_name}',
                xaxis_title='',
                yaxis_title='Scrap %',
                height=250,
                width=400,
                showlegend=True,
                legend=dict(orientation='h', yanchor='bottom', y=1.02, xanchor='right', x=1),
                margin=dict(l=40, r=20, t=60, b=40),
                xaxis=dict(ticktext=[d['day'] for d in chart_data], tickvals=x_vals),
                yaxis=dict(range=[0, y_max]),
                font=dict(size=10)
            )
        
            img4_bytes = pio.to_image(fig4, format='png', width=400, height=250)
            img4 = Image(io.BytesIO(img4_bytes), width=3.5*inch, height=2.2*inch)
            chart_images.append(img4)
    
        return chart_images
    # ==================================================================================
    # CLIENT SECTIONS
    # ==================================================================================
    
    def create_client_section(client_name, production_data, kpi_data, weekly_target, 
                         monday_date, wip_actual, wip_goal, business_unit="Volvo", 
                         get_wip_for_date_func=None, get_target_for_date_func=None):
        """Create complete section for a client"""
        
        client_elements = []
        
        # Client header
        client_elements.append(Paragraph(client_name, heading_style))
        client_elements.append(Spacer(1, 0.1*inch))
        
        # KPI Cards
        kpi_table = create_kpi_cards_table(kpi_data, wip_actual, wip_goal)
        client_elements.append(kpi_table)
        client_elements.append(Spacer(1, 0.2*inch))
        
        # Production Table
        client_elements.append(Paragraph("Production Week", subheading_style))
        prod_table = create_production_table(
            production_data, 
            weekly_target, 
            monday_date, 
            "Daily",  # view_mode 
            business_unit,
            get_target_for_date_func=get_target_for_date_func
        )
        client_elements.append(prod_table)
        client_elements.append(Spacer(1, 0.2*inch))
        
        # Charts (2x2 grid)
        chart_images = create_chart_images(
            production_data, 
            monday_date, 
            client_name, 
            wip_actual, 
            wip_goal,
            business_unit=business_unit,
            get_wip_for_date_func=get_wip_for_date_func
        )
        
        if len(chart_images) >= 4:
            # Create 2x2 chart grid
            chart_row1 = Table([[chart_images[0], chart_images[1]]], colWidths=[3.8*inch, 3.8*inch])
            chart_row1.setStyle(TableStyle([
                ('VALIGN', (0, 0), (-1, -1), 'TOP'),
                ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
            ]))
            
            chart_row2 = Table([[chart_images[2], chart_images[3]]], colWidths=[3.8*inch, 3.8*inch])
            chart_row2.setStyle(TableStyle([
                ('VALIGN', (0, 0), (-1, -1), 'TOP'),
                ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
            ]))
            
            client_elements.append(chart_row1)
            client_elements.append(Spacer(1, 0.1*inch))
            client_elements.append(chart_row2)
        
        return client_elements
    
    # ==================================================================================
    # BUILD PDF BASED ON BUSINESS UNIT
    # ==================================================================================
    
    # Calculate Monday of the week
    days_since_monday = selected_date.weekday()
    monday_date = selected_date - timedelta(days=days_since_monday)
    
    if business_unit == "Volvo":
        volvo_section = create_client_section(
            "VOLVO", 
            production_data_volvo, 
            kpi_data_volvo, 
            volvo_weekly_target,
            monday_date,
            volvo_wip_actual,
            volvo_wip_goal,
            business_unit="Volvo",
            get_wip_for_date_func=get_target_for_date_func
        )
        story.extend(volvo_section)
    
    elif business_unit == "Cummins":
        cummins_section = create_client_section(
            "CUMMINS", 
            production_data_cummins, 
            kpi_data_cummins, 
            cummins_weekly_target,
            monday_date,
            cummins_wip_actual,
            cummins_wip_goal
        )
        story.extend(cummins_section)
    
    elif business_unit == "All":
        # VOLVO Section
        volvo_section = create_client_section(
            "VOLVO", 
            production_data_volvo, 
            kpi_data_volvo, 
            volvo_weekly_target,
            monday_date,
            volvo_wip_actual,
            volvo_wip_goal
        )
        story.extend(volvo_section)
        
        # Page break between clients
        story.append(PageBreak())
        
        # CUMMINS Section
        cummins_section = create_client_section(
            "CUMMINS", 
            production_data_cummins, 
            kpi_data_cummins, 
            cummins_weekly_target,
            monday_date,
            cummins_wip_actual,
            cummins_wip_goal
        )
        story.extend(cummins_section)
    
    # Build PDF
    doc.build(story)
    
    buffer.seek(0)
    return buffer

