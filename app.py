import streamlit as st
import pandas as pd
import io
from openpyxl.styles import PatternFill, Font, Alignment
from openpyxl.utils import get_column_letter

st.set_page_config(page_title="Generador: Reporte de Conteo", page_icon="📊", layout="wide")

st.title("📊 Generador Automático: Reporte de Conteo (Dinámica + Resumen)")
st.markdown("Sube la **Dinámica de Conteo** y el **Reporte de Agencias Resumen** para generar el Excel final cuadriculado por Marcas y Agencias.")

col1, col2 = st.columns(2)
with col1:
    file_dinamica = st.file_uploader("1️⃣ Sube la DINÁMICA DE CONTEO (Ventas y Cancelaciones)", type=["xlsx", "xls"])
with col2:
    file_resumen = st.file_uploader("2️⃣ Sube el RESUMEN DE AGENCIAS (Para cuadrar devoluciones)", type=["xlsx", "xls"])

if file_dinamica and file_resumen:
    with st.spinner("Ejecutando algoritmo de calce y construyendo el Excel... esto puede tomar unos segundos."):
        try:
            # --- 1. LEER ARCHIVOS ---
            df_ventas = pd.read_excel(file_dinamica, sheet_name='Reporte resumen de ventas')
            df_devs = pd.read_excel(file_dinamica, sheet_name='Reporte resumen de cancelacione')
            df_res = pd.read_excel(file_resumen, skiprows=1) # El resumen trae doble encabezado
            
            # Limpiar nombres de columnas del resumen para mapeo
            df_res = df_res.rename(columns={
                'Unnamed: 0': 'Agencia',
                'Unnamed: 3': 'Dev_Nacional',
                'Unnamed: 9': 'Dev_Inter',
                'Unnamed: 15': 'Dev_Fenix'
            })
            
            # Limpieza de fechas
            df_ventas['Fecha_dt'] = pd.to_datetime(df_ventas['Fecha de venta'], dayfirst=True, errors='coerce')
            df_devs['Fecha_dt'] = pd.to_datetime(df_devs['Fecha de devolucion'], dayfirst=True, errors='coerce')
            
            # --- 2. ALGORITMO DE ASIGNACIÓN DE MARCAS A DEVOLUCIONES ---
            # A) Cruce directo con ventas del mismo mes
            df_devs = df_devs.merge(df_ventas[['Código pasaje', 'Marca']].drop_duplicates(), on='Código pasaje', how='left')
            
            # B) Algoritmo de Calce Goloso para devoluciones huérfanas (meses anteriores)
            for agencia in df_devs['Agencia de devolución'].unique():
                if pd.isna(agencia): continue
                
                # Obtener metas del resumen para esta agencia
                res_agencia = df_res[df_res['Agencia'] == agencia]
                if res_agencia.empty: continue
                
                meta_inter = abs(pd.to_numeric(res_agencia['Dev_Inter'].iloc[0], errors='coerce')) if pd.notna(res_agencia['Dev_Inter'].iloc[0]) else 0
                meta_fenix = abs(pd.to_numeric(res_agencia['Dev_Fenix'].iloc[0], errors='coerce')) if pd.notna(res_agencia['Dev_Fenix'].iloc[0]) else 0
                
                # Devoluciones ya mapeadas en la agencia
                devs_agencia = df_devs[df_devs['Agencia de devolución'] == agencia]
                ya_inter = devs_agencia[devs_agencia['Marca'] == 'Ahumada Inter']['Valor devolución/anulación'].sum()
                ya_fenix = devs_agencia[devs_agencia['Marca'] == 'Fenix Internacional']['Valor devolución/anulación'].sum()
                
                falta_inter = max(0, meta_inter - ya_inter)
                falta_fenix = max(0, meta_fenix - ya_fenix)
                
                # Iterar sobre las huérfanas de esta agencia y asignar según lo que falte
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
                        df_devs.at[idx, 'Marca'] = 'Buses Ahumada' # Default a nacional
            
            # Rellenar cualquier remanente con Buses Ahumada
            df_devs['Marca'] = df_devs['Marca'].fillna('Buses Ahumada')
            
            # --- 3. CONSTRUCCIÓN DEL EXCEL (OPENPYXL) ---
            output = io.BytesIO()
            import openpyxl
            wb = openpyxl.Workbook()
            wb.remove(wb.active) # Quitar hoja por defecto
            
            # Diccionario de marcas y sus nombres en el Excel
            marcas_map = {
                'Buses Ahumada': 'Ahumada Nacional',
                'Ahumada Inter': 'AHUMADA INTERNACIONAL',
                'Fenix Internacional': 'FENIX INTERNACIONAL'
            }
            
            # Estilos
            cyan_fill = PatternFill(start_color="00FFFF", end_color="00FFFF", fill_type="solid")
            header_font = Font(bold=True)
            center_align = Alignment(horizontal="center", vertical="center")
            
            agencias_unicas = [a for a in df_ventas['Agencia'].dropna().unique()]
            
            for agencia in agencias_unicas:
                ws = wb.create_sheet(title=str(agencia)[:31]) # Max 31 chars por pestaña
                
                v_agencia = df_ventas[df_ventas['Agencia'] == agencia]
                d_agencia = df_devs[df_devs['Agencia de devolución'] == agencia]
                
                # Fechas únicas del mes
                fechas_unicas = sorted(list(set(v_agencia['Fecha_dt'].dropna().unique()).union(set(d_agencia['Fecha_dt'].dropna().unique()))))
                
                current_col = 1
                
                for marca_original, marca_titulo in marcas_map.items():
                    v_marca = v_agencia[v_agencia['Marca'] == marca_original]
                    d_marca = d_agencia[d_agencia['Marca'] == marca_original]
                    
                    if v_marca.empty and d_marca.empty:
                        continue # Saltar marca si no hay movimientos
                    
                    # Precios únicos (Columnas)
                    precios_ventas = sorted(v_marca['Valor pagado'].dropna().unique())
                    precios_devs = sorted(d_marca['Valor devolución/anulación'].dropna().unique())
                    
                    # --- DIBUJAR ENCABEZADOS ---
                    # 1. Título de la Marca
                    ws.merge_cells(start_row=1, start_column=current_col, end_row=1, end_column=current_col + len(precios_ventas) + len(precios_devs) + 6)
                    cell_marca = ws.cell(row=1, column=current_col, value=marca_titulo)
                    cell_marca.font = header_font
                    cell_marca.alignment = center_align
                    cell_marca.fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
                    
                    # 2. Subtítulos (VENTAS / DEVOLUCIONES)
                    len_v = len(precios_ventas) + 2 # Precios + Fecha + Suma + Total CLP
                    ws.merge_cells(start_row=2, start_column=current_col, end_row=2, end_column=current_col + len_v)
                    cell_ventas = ws.cell(row=2, column=current_col, value="VENTAS")
                    cell_ventas.fill = cyan_fill
                    cell_ventas.font = header_font
                    cell_ventas.alignment = center_align
                    
                    col_dev_start = current_col + len_v + 1
                    len_d = len(precios_devs) + 2
                    ws.merge_cells(start_row=2, start_column=col_dev_start, end_row=2, end_column=col_dev_start + len_d)
                    cell_devs = ws.cell(row=2, column=col_dev_start, value="DEVOLUCIONES")
                    cell_devs.fill = cyan_fill
                    cell_devs.font = header_font
                    cell_devs.alignment = center_align
                    
                    # 3. Encabezados de Columnas (Fila 3)
                    col_idx = current_col
                    ws.cell(row=3, column=col_idx, value="Fecha de venta").font = header_font
                    ws.cell(row=3, column=col_idx).fill = cyan_fill
                    col_idx += 1
                    
                    for p in precios_ventas:
                        ws.cell(row=3, column=col_idx, value=p).font = header_font
                        ws.cell(row=3, column=col_idx).fill = cyan_fill
                        col_idx += 1
                        
                    ws.cell(row=3, column=col_idx, value="Suma total").font = header_font
                    ws.cell(row=3, column=col_idx).fill = cyan_fill
                    col_idx += 1
                    ws.cell(row=3, column=col_idx, value="Total Venta CLP").font = header_font
                    ws.cell(row=3, column=col_idx).fill = cyan_fill
                    
                    col_idx += 1 # Salto a devoluciones
                    ws.cell(row=3, column=col_idx, value="Fecha de devolucion").font = header_font
                    ws.cell(row=3, column=col_idx).fill = cyan_fill
                    col_idx += 1
                    
                    for p in precios_devs:
                        ws.cell(row=3, column=col_idx, value=p).font = header_font
                        ws.cell(row=3, column=col_idx).fill = cyan_fill
                        col_idx += 1
                        
                    ws.cell(row=3, column=col_idx, value="Suma total").font = header_font
                    ws.cell(row=3, column=col_idx).fill = cyan_fill
                    col_idx += 1
                    ws.cell(row=3, column=col_idx, value="Devolucion total").font = header_font
                    ws.cell(row=3, column=col_idx).fill = cyan_fill
                    col_idx += 1
                    
                    ws.cell(row=2, column=col_idx, value="Egresos/ingresos").fill = cyan_fill
                    ws.cell(row=2, column=col_idx).font = header_font
                    col_idx += 1
                    ws.cell(row=2, column=col_idx, value="Total Neto").fill = cyan_fill
                    ws.cell(row=2, column=col_idx).font = header_font
                    
                    # --- INSERTAR DATOS POR DÍA ---
                    row_idx = 4
                    suma_ventas_clp = 0
                    suma_devs_clp = 0
                    
                    for fecha in fechas_unicas:
                        v_dia = v_marca[v_marca['Fecha_dt'] == fecha]
                        d_dia = d_marca[d_marca['Fecha_dt'] == fecha]
                        
                        if v_dia.empty and d_dia.empty: continue
                        
                        c_idx = current_col
                        # Fecha Venta
                        ws.cell(row=row_idx, column=c_idx, value=fecha.strftime('%d-%m-%Y') if pd.notna(fecha) else "")
                        c_idx += 1
                        
                        # Precios Ventas
                        suma_qty_v = 0
                        for p in precios_ventas:
                            qty = len(v_dia[v_dia['Valor pagado'] == p])
                            if qty > 0: ws.cell(row=row_idx, column=c_idx, value=qty)
                            suma_qty_v += qty
                            c_idx += 1
                            
                        # Totales Ventas
                        total_v_clp = v_dia['Valor pagado'].sum()
                        suma_ventas_clp += total_v_clp
                        ws.cell(row=row_idx, column=c_idx, value=suma_qty_v)
                        c_idx += 1
                        ws.cell(row=row_idx, column=c_idx, value=total_v_clp)
                        c_idx += 1
                        
                        # Fecha Devolucion
                        ws.cell(row=row_idx, column=c_idx, value=fecha.strftime('%d-%m-%Y') if pd.notna(fecha) else "")
                        c_idx += 1
                        
                        # Precios Devs
                        suma_qty_d = 0
                        for p in precios_devs:
                            qty = len(d_dia[d_dia['Valor devolución/anulación'] == p])
                            if qty > 0: ws.cell(row=row_idx, column=c_idx, value=qty)
                            suma_qty_d += qty
                            c_idx += 1
                            
                        # Totales Devs
                        total_d_clp = d_dia['Valor devolución/anulación'].sum()
                        suma_devs_clp += total_d_clp
                        ws.cell(row=row_idx, column=c_idx, value=suma_qty_d)
                        c_idx += 1
                        ws.cell(row=row_idx, column=c_idx, value=total_d_clp)
                        c_idx += 1
                        
                        # Egresos (Por defecto 0, o dejar vacío)
                        c_idx += 1
                        
                        # Total Neto
                        ws.cell(row=row_idx, column=c_idx, value=total_v_clp - total_d_clp)
                        
                        row_idx += 1
                        
                    # --- FILA DE SUMA TOTAL ---
                    ws.cell(row=row_idx, column=current_col, value="Suma total").fill = cyan_fill
                    ws.cell(row=row_idx, column=current_col).font = header_font
                    
                    # Suma Venta CLP
                    col_v_clp = current_col + len(precios_ventas) + 2
                    ws.cell(row=row_idx, column=col_v_clp, value=suma_ventas_clp).fill = cyan_fill
                    ws.cell(row=row_idx, column=col_v_clp).font = header_font
                    
                    ws.cell(row=row_idx, column=col_v_clp + 1, value="Suma total").fill = cyan_fill
                    ws.cell(row=row_idx, column=col_v_clp + 1).font = header_font
                    
                    # Suma Dev CLP
                    col_d_clp = col_v_clp + len(precios_devs) + 3
                    ws.cell(row=row_idx, column=col_d_clp, value=suma_devs_clp).fill = cyan_fill
                    ws.cell(row=row_idx, column=col_d_clp).font = header_font
                    
                    # Suma Total Neto
                    ws.cell(row=row_idx, column=col_d_clp + 2, value=suma_ventas_clp - suma_devs_clp).fill = cyan_fill
                    ws.cell(row=row_idx, column=col_d_clp + 2).font = header_font
                    
                    # Preparar para la siguiente marca
                    current_col = col_d_clp + 4

            wb.save(output)
            st.success("✅ ¡Reporte de Conteo generado exitosamente!")
            
            st.download_button(
                label="📥 Descargar Reporte de Conteo (Excel)",
                data=output.getvalue(),
                file_name="Reporte_Conteo_Automatizado.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True
            )

        except Exception as e:
            st.error(f"❌ Ocurrió un error inesperado al procesar. Detalle: {e}")
