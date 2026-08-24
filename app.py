import streamlit as st
import pandas as pd
import io
import calendar
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment
from openpyxl.utils import get_column_letter

st.set_page_config(page_title="Generador: Reporte de Conteo", page_icon="📊", layout="wide")

st.title("📊 Generador Automático: Reporte de Conteo")
st.markdown("Sube la **Dinámica de Conteo** y el **Reporte de Agencias Resumen** para generar tu Excel cuadrado por Marcas y Agencias.")

col1, col2 = st.columns(2)
with col1:
    file_dinamica = st.file_uploader("1️⃣ Sube la DINÁMICA DE CONTEO", type=["xlsx", "xls"])
with col2:
    file_resumen = st.file_uploader("2️⃣ Sube el RESUMEN DE AGENCIAS", type=["xlsx", "xls"])

if file_dinamica and file_resumen:
    with st.spinner("Cuadrando devoluciones, inyectando fórmulas y aplicando estilos..."):
        try:
            # --- 1. LECTURA Y LIMPIEZA ---
            df_ventas = pd.read_excel(file_dinamica, sheet_name='Reporte resumen de ventas')
            df_devs = pd.read_excel(file_dinamica, sheet_name='Reporte resumen de cancelacione')
            df_res = pd.read_excel(file_resumen, skiprows=1)
            
            df_res = df_res.rename(columns={
                'Unnamed: 0': 'Agencia',
                'Unnamed: 3': 'Dev_Nacional',
                'Unnamed: 9': 'Dev_Inter',
                'Unnamed: 15': 'Dev_Fenix'
            })
            
            df_ventas['Fecha_dt'] = pd.to_datetime(df_ventas['Fecha de venta'], dayfirst=True, errors='coerce')
            df_devs['Fecha_dt'] = pd.to_datetime(df_devs['Fecha de devolucion'], dayfirst=True, errors='coerce')
            
            fecha_min = df_ventas['Fecha_dt'].min()
            if pd.isna(fecha_min):
                fecha_min = df_devs['Fecha_dt'].min()
                
            mes_inicio = fecha_min.replace(day=1)
            ultimo_dia = calendar.monthrange(fecha_min.year, fecha_min.month)[1]
            mes_fin = fecha_min.replace(day=ultimo_dia)
            rango_fechas = pd.date_range(start=mes_inicio, end=mes_fin)

            # --- 2. ALGORITMO DE CUADRATURA DE MARCAS EN DEVOLUCIONES ---
            cruce_ventas = df_ventas[['Código pasaje', 'Marca']].dropna().drop_duplicates(subset=['Código pasaje'])
            df_devs = df_devs.merge(cruce_ventas, on='Código pasaje', how='left')
            
            for agencia in df_devs['Agencia de devolución'].dropna().unique():
                res_agencia = df_res[df_res['Agencia'] == agencia]
                if res_agencia.empty: continue
                
                # Leemos las metas de las 3 marcas para evitar sobrecargar a Nacional
                meta_nac = abs(pd.to_numeric(res_agencia['Dev_Nacional'].iloc[0], errors='coerce')) if pd.notna(res_agencia['Dev_Nacional'].iloc[0]) else 0
                meta_inter = abs(pd.to_numeric(res_agencia['Dev_Inter'].iloc[0], errors='coerce')) if pd.notna(res_agencia['Dev_Inter'].iloc[0]) else 0
                meta_fenix = abs(pd.to_numeric(res_agencia['Dev_Fenix'].iloc[0], errors='coerce')) if pd.notna(res_agencia['Dev_Fenix'].iloc[0]) else 0
                
                devs_agencia = df_devs[df_devs['Agencia de devolución'] == agencia]
                ya_nac = devs_agencia[devs_agencia['Marca'] == 'Buses Ahumada']['Valor devolución/anulación'].sum()
                ya_inter = devs_agencia[devs_agencia['Marca'] == 'Ahumada Inter']['Valor devolución/anulación'].sum()
                ya_fenix = devs_agencia[devs_agencia['Marca'] == 'Fenix Internacional']['Valor devolución/anulación'].sum()
                
                falta_nac = max(0, meta_nac - ya_nac)
                falta_inter = max(0, meta_inter - ya_inter)
                falta_fenix = max(0, meta_fenix - ya_fenix)
                
                idx_huerfanas = devs_agencia[devs_agencia['Marca'].isna()].index
                for idx in idx_huerfanas:
                    monto = df_devs.at[idx, 'Valor devolución/anulación']
                    if falta_fenix >= monto and monto > 0:
                        df_devs.at[idx, 'Marca'] = 'Fenix Internacional'
                        falta_fenix -= monto
                    elif falta_inter >= monto and monto > 0:
                        df_devs.at[idx, 'Marca'] = 'Ahumada Inter'
                        falta_inter -= monto
                    elif falta_nac >= monto and monto > 0:
                        df_devs.at[idx, 'Marca'] = 'Buses Ahumada'
                        falta_nac -= monto
                    else:
                        df_devs.at[idx, 'Marca'] = 'Buses Ahumada' 
            
            df_devs['Marca'] = df_devs['Marca'].fillna('Buses Ahumada')
            
            mapping_marcas = {'Buses Ahumada': 'Ahumada Nacional', 'Ahumada Inter': 'AHUMADA INTERNACIONAL', 'Fenix Internacional': 'FENIX INTERNACIONAL'}
            df_ventas['Marca'] = df_ventas['Marca'].replace(mapping_marcas)
            df_devs['Marca'] = df_devs['Marca'].replace(mapping_marcas)

            # --- 3. CONSTRUCCIÓN DEL EXCEL ---
            output = io.BytesIO()
            wb = openpyxl.Workbook()
            wb.remove(wb.active)
            
            # --- NUEVOS ESTILOS DE COLOR ---
            light_cyan_fill = PatternFill(start_color="CCFFFF", end_color="CCFFFF", fill_type="solid") # Cyan claro (verticales y cabeceras)
            dark_cyan_fill = PatternFill(start_color="33CCCC", end_color="33CCCC", fill_type="solid")  # Cyan oscuro (Suma total)
            
            header_font = Font(bold=True)
            center_align = Alignment(horizontal="center", vertical="center")
            
            orden_marcas = ['Ahumada Nacional', 'AHUMADA INTERNACIONAL', 'FENIX INTERNACIONAL']
            agencias = [a for a in df_ventas['Agencia'].dropna().unique()]
            
            for agencia in agencias:
                ws = wb.create_sheet(title=str(agencia)[:31])
                v_agencia = df_ventas[df_ventas['Agencia'] == agencia]
                d_agencia = df_devs[df_devs['Agencia de devolución'] == agencia]
                
                col_offset = 1
                
                for marca in orden_marcas:
                    v_marca = v_agencia[v_agencia['Marca'] == marca]
                    d_marca = d_agencia[d_agencia['Marca'] == marca]
                    
                    if v_marca.empty and d_marca.empty:
                        continue 
                    
                    precios_ventas = sorted([p for p in v_marca['Valor de venta'].dropna().unique() if p > 0])
                    precios_devs = sorted([p for p in d_marca['Valor devolución/anulación'].dropna().unique()])
                    
                    # Definición de índices de columnas
                    col_v_fecha = col_offset
                    col_v_qty_start = col_v_fecha + 1
                    col_v_qty_end = col_v_fecha + len(precios_ventas)
                    col_v_suma = col_v_qty_end + 1
                    col_v_total = col_v_suma + 1
                    
                    col_d_fecha = col_v_total + 1
                    col_d_qty_start = col_d_fecha + 1
                    col_d_qty_end = col_d_fecha + len(precios_devs)
                    col_d_suma = col_d_qty_end + 1
                    col_d_total = col_d_suma + 1
                    col_egresos = col_d_total + 1
                    col_neto = col_egresos + 1

                    # --- ENCABEZADOS ---
                    # 1. Título Marca
                    ws.merge_cells(start_row=1, start_column=col_v_fecha, end_row=1, end_column=col_neto)
                    c_marca = ws.cell(row=1, column=col_v_fecha, value=marca)
                    c_marca.font, c_marca.fill, c_marca.alignment = header_font, light_cyan_fill, center_align
                    
                    # 2. Subtítulos
                    ws.merge_cells(start_row=2, start_column=col_v_fecha, end_row=2, end_column=col_v_total)
                    c_ventas = ws.cell(row=2, column=col_v_fecha, value="VENTAS")
                    c_ventas.font, c_ventas.fill, c_ventas.alignment = header_font, light_cyan_fill, center_align
                    
                    ws.merge_cells(start_row=2, start_column=col_d_fecha, end_row=2, end_column=col_neto)
                    c_devs = ws.cell(row=2, column=col_d_fecha, value="DEVOLUCIONES")
                    c_devs.font, c_devs.fill, c_devs.alignment = header_font, light_cyan_fill, center_align
                    
                    # 3. Columnas
                    headers_v = ["Fecha de venta"] + precios_ventas + ["Suma total", "Total Venta CLP"]
                    for i, val in enumerate(headers_v):
                        c = ws.cell(row=3, column=col_v_fecha + i, value=val)
                        c.font, c.fill = header_font, light_cyan_fill
                        ws.column_dimensions[get_column_letter(col_v_fecha + i)].width = 15 if "Fecha" in str(val) or "Total" in str(val) else 8
                        
                    headers_d = ["Fecha de devolucion"] + precios_devs + ["Suma total", "Devolucion total", "Egresos/ingresos", "Total Neto"]
                    for i, val in enumerate(headers_d):
                        c = ws.cell(row=3, column=col_d_fecha + i, value=val)
                        c.font, c.fill = header_font, light_cyan_fill
                        ws.column_dimensions[get_column_letter(col_d_fecha + i)].width = 16 if "Fecha" in str(val) or "Total" in str(val) or "Egreso" in str(val) else 8
                    
                    # --- DATOS DIARIOS CON FÓRMULAS AUTOMÁTICAS ---
                    r_idx = 4
                    for fecha in rango_fechas:
                        v_dia = v_marca[v_marca['Fecha_dt'] == fecha]
                        d_dia = d_marca[d_marca['Fecha_dt'] == fecha]
                        
                        # --- Ventas ---
                        c = ws.cell(row=r_idx, column=col_v_fecha, value=fecha.strftime('%d-%m-%Y'))
                        c.fill = light_cyan_fill # Color vertical
                        
                        for i, p in enumerate(precios_ventas):
                            qty = len(v_dia[v_dia['Valor de venta'] == p])
                            if qty > 0: ws.cell(row=r_idx, column=col_v_qty_start + i, value=qty)
                                
                        if precios_ventas:
                            ws.cell(row=r_idx, column=col_v_suma, value=f"=SUM({get_column_letter(col_v_qty_start)}{r_idx}:{get_column_letter(col_v_qty_end)}{r_idx})")
                            f_parts = [f"({get_column_letter(col_v_qty_start + i)}{r_idx}*{p})" for i, p in enumerate(precios_ventas)]
                            ws.cell(row=r_idx, column=col_v_total, value="=" + "+".join(f_parts))
                        else:
                            ws.cell(row=r_idx, column=col_v_suma, value=0)
                            ws.cell(row=r_idx, column=col_v_total, value=0)
                        
                        # --- Devoluciones ---
                        c = ws.cell(row=r_idx, column=col_d_fecha, value=fecha.strftime('%d-%m-%Y'))
                        c.fill = light_cyan_fill # Color vertical
                        
                        for i, p in enumerate(precios_devs):
                            qty = len(d_dia[d_dia['Valor devolución/anulación'] == p])
                            if qty > 0: ws.cell(row=r_idx, column=col_d_qty_start + i, value=qty)
                                
                        if precios_devs:
                            ws.cell(row=r_idx, column=col_d_suma, value=f"=SUM({get_column_letter(col_d_qty_start)}{r_idx}:{get_column_letter(col_d_qty_end)}{r_idx})")
                            f_parts = [f"({get_column_letter(col_d_qty_start + i)}{r_idx}*{p})" for i, p in enumerate(precios_devs)]
                            ws.cell(row=r_idx, column=col_d_total, value="=" + "+".join(f_parts))
                        else:
                            ws.cell(row=r_idx, column=col_d_suma, value=0)
                            ws.cell(row=r_idx, column=col_d_total, value=0)
                        
                        # Egresos/Ingresos (Queda nulo de base para no romper cálculos, llenable manual)
                        ws.cell(row=r_idx, column=col_egresos, value=None) 
                        
                        # Total Neto
                        f_neto = f"={get_column_letter(col_v_total)}{r_idx}-{get_column_letter(col_d_total)}{r_idx}+{get_column_letter(col_egresos)}{r_idx}"
                        c_neto = ws.cell(row=r_idx, column=col_neto, value=f_neto)
                        c_neto.fill = light_cyan_fill # Color vertical
                        
                        r_idx += 1
                        
                    # --- FILA DE SUMAS TOTALES PIE DE PÁGINA ---
                    last_row = r_idx - 1
                    
                    # Bloque Ventas
                    c = ws.cell(row=r_idx, column=col_v_fecha, value="Suma total")
                    c.font, c.fill = header_font, dark_cyan_fill
                    
                    for col in range(col_v_qty_start, col_v_total + 1):
                        col_l = get_column_letter(col)
                        c = ws.cell(row=r_idx, column=col, value=f"=SUM({col_l}4:{col_l}{last_row})")
                        c.font, c.fill = header_font, dark_cyan_fill
                        
                    # Bloque Devoluciones, Egresos y Netos
                    c = ws.cell(row=r_idx, column=col_d_fecha, value="Suma total")
                    c.font, c.fill = header_font, dark_cyan_fill
                    
                    for col in range(col_d_qty_start, col_neto + 1):
                        col_l = get_column_letter(col)
                        c = ws.cell(row=r_idx, column=col, value=f"=SUM({col_l}4:{col_l}{last_row})")
                        c.font, c.fill = header_font, dark_cyan_fill
                    
                    col_offset = col_neto + 2 # Margen para la siguiente marca

            wb.save(output)
            st.success("✅ ¡Reporte de Conteo generado exitosamente! Ahora con las fórmulas y los colores idénticos a la plantilla.")
            
            st.download_button(
                label="📥 Descargar Reporte Cuadrado (Excel)",
                data=output.getvalue(),
                file_name="Reporte_Conteo_Ahumada.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True
            )

        except Exception as e:
            st.error(f"❌ Ocurrió un error inesperado. Detalle: {e}")
