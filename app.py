import streamlit as st
import pandas as pd
import io
import calendar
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
    with st.spinner("Cuadrando devoluciones y construyendo el Excel idéntico al manual..."):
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
            
            # Normalizar fechas
            df_ventas['Fecha_dt'] = pd.to_datetime(df_ventas['Fecha de venta'], dayfirst=True, errors='coerce')
            df_devs['Fecha_dt'] = pd.to_datetime(df_devs['Fecha de devolucion'], dayfirst=True, errors='coerce')
            
            # Determinar el mes a partir de los datos
            fecha_min = df_ventas['Fecha_dt'].min()
            if pd.isna(fecha_min):
                fecha_min = df_devs['Fecha_dt'].min()
                
            mes_inicio = fecha_min.replace(day=1)
            ultimo_dia = calendar.monthrange(fecha_min.year, fecha_min.month)[1]
            mes_fin = fecha_min.replace(day=ultimo_dia)
            rango_fechas = pd.date_range(start=mes_inicio, end=mes_fin)

            # --- 2. ALGORITMO DE CUADRATURA DE MARCAS EN DEVOLUCIONES ---
            # A) Cruce directo con ventas
            cruce_ventas = df_ventas[['Código pasaje', 'Marca']].dropna().drop_duplicates(subset=['Código pasaje'])
            df_devs = df_devs.merge(cruce_ventas, on='Código pasaje', how='left')
            
            # B) Calce de devoluciones huérfanas usando el Resumen
            for agencia in df_devs['Agencia de devolución'].dropna().unique():
                res_agencia = df_res[df_res['Agencia'] == agencia]
                if res_agencia.empty: continue
                
                meta_inter = abs(pd.to_numeric(res_agencia['Dev_Inter'].iloc[0], errors='coerce')) if pd.notna(res_agencia['Dev_Inter'].iloc[0]) else 0
                meta_fenix = abs(pd.to_numeric(res_agencia['Dev_Fenix'].iloc[0], errors='coerce')) if pd.notna(res_agencia['Dev_Fenix'].iloc[0]) else 0
                
                devs_agencia = df_devs[df_devs['Agencia de devolución'] == agencia]
                ya_inter = devs_agencia[devs_agencia['Marca'] == 'Ahumada Inter']['Valor devolución/anulación'].sum()
                ya_fenix = devs_agencia[devs_agencia['Marca'] == 'Fenix Internacional']['Valor devolución/anulación'].sum()
                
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
                    else:
                        df_devs.at[idx, 'Marca'] = 'Buses Ahumada' 
            
            df_devs['Marca'] = df_devs['Marca'].fillna('Buses Ahumada')
            
            # Renombrar marcas para que calcen con los títulos de tu Excel
            df_ventas['Marca'] = df_ventas['Marca'].replace({'Buses Ahumada': 'Ahumada Nacional', 'Ahumada Inter': 'AHUMADA INTERNACIONAL', 'Fenix Internacional': 'FENIX INTERNACIONAL'})
            df_devs['Marca'] = df_devs['Marca'].replace({'Buses Ahumada': 'Ahumada Nacional', 'Ahumada Inter': 'AHUMADA INTERNACIONAL', 'Fenix Internacional': 'FENIX INTERNACIONAL'})

            # --- 3. CONSTRUCCIÓN DEL EXCEL ---
            output = io.BytesIO()
            import openpyxl
            wb = openpyxl.Workbook()
            wb.remove(wb.active)
            
            # Estilos idénticos a tu reporte
            cyan_fill = PatternFill(start_color="00FFFF", end_color="00FFFF", fill_type="solid")
            brand_fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid") # Celeste claro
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
                    
                    # Precios usando 'Valor de venta' para ventas y 'Valor devolución/anulación' para cancelaciones
                    precios_ventas = sorted([p for p in v_marca['Valor de venta'].dropna().unique() if p > 0])
                    precios_devs = sorted([p for p in d_marca['Valor devolución/anulación'].dropna().unique()])
                    
                    # --- ENCABEZADOS ---
                    len_v = len(precios_ventas) + 3 # Fecha, precios, Suma total, Total CLP
                    len_d = len(precios_devs) + 5   # Fecha, precios, Suma, Dev total, Egresos, Neto
                    
                    # 1. Título Marca
                    ws.merge_cells(start_row=1, start_column=col_offset, end_row=1, end_column=col_offset + len_v + len_d - 1)
                    c_marca = ws.cell(row=1, column=col_offset, value=marca)
                    c_marca.font = header_font
                    c_marca.fill = brand_fill
                    c_marca.alignment = center_align
                    
                    # 2. Subtítulos (VENTAS y DEVOLUCIONES)
                    ws.merge_cells(start_row=2, start_column=col_offset, end_row=2, end_column=col_offset + len_v - 1)
                    c_ventas = ws.cell(row=2, column=col_offset, value="VENTAS")
                    c_ventas.font = header_font
                    c_ventas.fill = cyan_fill
                    c_ventas.alignment = center_align
                    
                    col_dev_start = col_offset + len_v
                    ws.merge_cells(start_row=2, start_column=col_dev_start, end_row=2, end_column=col_dev_start + len_d - 1)
                    c_devs = ws.cell(row=2, column=col_dev_start, value="DEVOLUCIONES")
                    c_devs.font = header_font
                    c_devs.fill = cyan_fill
                    c_devs.alignment = center_align
                    
                    # 3. Columnas
                    c_idx = col_offset
                    # -- Ventas --
                    for val in ["Fecha de venta"] + precios_ventas + ["Suma total", "Total Venta CLP"]:
                        c = ws.cell(row=3, column=c_idx, value=val)
                        c.font = header_font
                        c.fill = cyan_fill
                        ws.column_dimensions[get_column_letter(c_idx)].width = 15 if "Fecha" in str(val) or "Total" in str(val) else 8
                        c_idx += 1
                        
                    # -- Devoluciones --
                    for val in ["Fecha de devolucion"] + precios_devs + ["Suma total", "Devolucion total", "Egresos/ingresos", "Total Neto"]:
                        c = ws.cell(row=3, column=c_idx, value=val)
                        c.font = header_font
                        c.fill = cyan_fill
                        ws.column_dimensions[get_column_letter(c_idx)].width = 16 if "Fecha" in str(val) or "Total" in str(val) or "Egreso" in str(val) else 8
                        c_idx += 1
                    
                    # --- DATOS DIARIOS (1 al 31) ---
                    r_idx = 4
                    suma_qty_v_tot = {p: 0 for p in precios_ventas}
                    suma_qty_d_tot = {p: 0 for p in precios_devs}
                    gran_total_v_clp = 0
                    gran_total_d_clp = 0
                    gran_suma_v = 0
                    gran_suma_d = 0
                    
                    for fecha in rango_fechas:
                        v_dia = v_marca[v_marca['Fecha_dt'] == fecha]
                        d_dia = d_marca[d_marca['Fecha_dt'] == fecha]
                        
                        c_idx = col_offset
                        
                        # Ventas
                        ws.cell(row=r_idx, column=c_idx, value=fecha.strftime('%d-%m-%Y'))
                        c_idx += 1
                        
                        suma_v = 0
                        total_v_clp = 0
                        for p in precios_ventas:
                            qty = len(v_dia[v_dia['Valor de venta'] == p])
                            if qty > 0: ws.cell(row=r_idx, column=c_idx, value=qty)
                            suma_qty_v_tot[p] += qty
                            suma_v += qty
                            total_v_clp += (qty * p)
                            c_idx += 1
                            
                        ws.cell(row=r_idx, column=c_idx, value=suma_v if suma_v > 0 else "")
                        gran_suma_v += suma_v
                        c_idx += 1
                        ws.cell(row=r_idx, column=c_idx, value=total_v_clp if total_v_clp > 0 else "")
                        gran_total_v_clp += total_v_clp
                        c_idx += 1
                        
                        # Devoluciones
                        ws.cell(row=r_idx, column=c_idx, value=fecha.strftime('%d-%m-%Y'))
                        c_idx += 1
                        
                        suma_d = 0
                        total_d_clp = 0
                        for p in precios_devs:
                            qty = len(d_dia[d_dia['Valor devolución/anulación'] == p])
                            if qty > 0: ws.cell(row=r_idx, column=c_idx, value=qty)
                            suma_qty_d_tot[p] += qty
                            suma_d += qty
                            total_d_clp += (qty * p)
                            c_idx += 1
                            
                        ws.cell(row=r_idx, column=c_idx, value=suma_d if suma_d > 0 else "")
                        gran_suma_d += suma_d
                        c_idx += 1
                        ws.cell(row=r_idx, column=c_idx, value=total_d_clp if total_d_clp > 0 else "")
                        gran_total_d_clp += total_d_clp
                        c_idx += 1
                        
                        # Egresos/Ingresos (Se deja vacío como en la plantilla)
                        c_idx += 1
                        
                        # Total Neto
                        neto = total_v_clp - total_d_clp
                        if neto != 0: ws.cell(row=r_idx, column=c_idx, value=neto)
                        
                        r_idx += 1
                        
                    # --- FILA DE SUMAS TOTALES ---
                    c_idx = col_offset
                    c_suma_v = ws.cell(row=r_idx, column=c_idx, value="Suma total")
                    c_suma_v.font = header_font
                    c_suma_v.fill = cyan_fill
                    c_idx += 1
                    
                    for p in precios_ventas:
                        c = ws.cell(row=r_idx, column=c_idx, value=suma_qty_v_tot[p])
                        c.font, c.fill = header_font, cyan_fill
                        c_idx += 1
                        
                    c = ws.cell(row=r_idx, column=c_idx, value=gran_suma_v)
                    c.font, c.fill = header_font, cyan_fill
                    c_idx += 1
                    c = ws.cell(row=r_idx, column=c_idx, value=gran_total_v_clp)
                    c.font, c.fill = header_font, cyan_fill
                    c_idx += 1
                    
                    c_suma_d = ws.cell(row=r_idx, column=c_idx, value="Suma total")
                    c_suma_d.font, c_suma_d.fill = header_font, cyan_fill
                    c_idx += 1
                    
                    for p in precios_devs:
                        c = ws.cell(row=r_idx, column=c_idx, value=suma_qty_d_tot[p])
                        c.font, c.fill = header_font, cyan_fill
                        c_idx += 1
                        
                    c = ws.cell(row=r_idx, column=c_idx, value=gran_suma_d)
                    c.font, c.fill = header_font, cyan_fill
                    c_idx += 1
                    c = ws.cell(row=r_idx, column=c_idx, value=gran_total_d_clp)
                    c.font, c.fill = header_font, cyan_fill
                    c_idx += 1
                    
                    c_idx += 1 # Salta Egresos
                    c = ws.cell(row=r_idx, column=c_idx, value=gran_total_v_clp - gran_total_d_clp)
                    c.font, c.fill = header_font, cyan_fill
                    
                    col_offset = c_idx + 2 # Espacio en blanco antes de la siguiente marca

            wb.save(output)
            st.success("✅ ¡Reporte de Conteo generado exitosamente!")
            
            st.download_button(
                label="📥 Descargar Reporte Cuadrado (Excel)",
                data=output.getvalue(),
                file_name="Reporte_Conteo_Ahumada.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True
            )

        except Exception as e:
            st.error(f"❌ Ocurrió un error inesperado. Detalle: {e}")
