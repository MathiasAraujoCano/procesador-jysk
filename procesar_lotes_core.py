# Backend: procesamiento principal de lotes JYSK
import pandas as pd
import os
from openpyxl.styles import PatternFill
from datetime import datetime

def procesar_lotes(file_descarga):
    caja_nombre_map = {
        'T00003': '1-CO',
        'T00004': '2-CO',
        'T00005': '3-CO',
        'T00006': '4-CO',
        'T00007': '5-CO',
        'T00001': '6-CO Manual',
        'T00002': '7-CO Manual',
        'T00008': '1-PC',
        'T00009': '2-PC',
        'T00010': '3-PC',
        'T00011': '5-PC',
        'T00012': '4-PC',
        'T00013': 'PC-BKP',
        'T00014': 'PC-MANUAL',
        'T00015': 'PC-MANUAL',
        'T00026': '1-TC',
        'T00024': '2-TC',
        'T00025': '3-TC',
        'T00021': 'TC-MANUAL',
        'T00022': 'TC-MANUAL',
        'T00023': 'TC-MANUAL',
        'T00027': '1-PDE',
        'T00028': '2-PDE',
        'T00029': '3-PDE',
        'T00030': '4-PDE',
        'T00031': '5-PDE'
    }
    colores_caja = {
        '1-CO': 'FFB7B2',      # Rosa pastel
        '2-CO': 'B2C7FF',      # Azul pastel
        '3-CO': 'B2FFD6',      # Verde menta
        '4-CO': 'FFF7B2',      # Amarillo suave
        '5-CO': 'D6B2FF',      # Lila pastel
        '6-CO Manual': 'FFE6B2', # Naranja claro
        '7-CO Manual': 'B2FFF7', # Turquesa pastel
        '1-PC': 'FFD6F5',      # Rosa lavanda
        '2-PC': 'B2FFF7',      # Turquesa pastel
        '3-PC': 'FFB2E6',      # Rosa fuerte
        '4-PC': 'B2FFD6',      # Verde menta
        '5-PC': 'B2C7FF',      # Azul pastel
        'PC-BKP': 'FFF7B2',    # Amarillo suave
        'PC-MANUAL': 'D6B2FF', # Lila pastel
        '1-TC': 'C9F2B2',      # Verde lima
        '2-TC': 'B2E0FF',      # Celeste
        '3-TC': 'F2C9B2',      # Durazno
        'TC-MANUAL': 'E0E0E0', # Gris claro
        '1-PDE': 'FFCCE5',     # Rosa chicle
        '2-PDE': 'CCE5FF',     # Azul cielo
        '3-PDE': 'E5FFCC',     # Verde pistacho
        '4-PDE': 'FFE5CC',     # Melocotón
        '5-PDE': 'E5CCFF'      # Lavanda
    }
    # Orden de las cajas dentro del Excel: primero sucursal CO, luego PC, luego TC, luego PDE
    orden_cajas = [
        '1-CO', '2-CO', '3-CO', '4-CO', '5-CO', '6-CO Manual', '7-CO Manual',
        '1-PC', '2-PC', '3-PC', '4-PC', '5-PC', 'PC-BKP', 'PC-MANUAL',
        '1-TC', '2-TC', '3-TC', 'TC-MANUAL',
        '1-PDE', '2-PDE', '3-PDE', '4-PDE', '5-PDE'
    ]
    df = pd.read_excel(file_descarga)
    df = df[~df['Estado'].isin(['Denegada', 'Reversada', 'Error'])]
    # Detectar anulaciones sin match (autorización sin par) - PROCESANDO POR LOTE
    anulaciones_sin_match = []
    indices_a_eliminar = []
    
    if "Autorización" in df.columns and "Operación" in df.columns and "Lote" in df.columns:
        # Procesar cada lote de cada caja independientemente (cada terminal numera sus propios lotes)
        for caja_lote, lote in df[['Caja', 'Lote']].drop_duplicates().itertuples(index=False):
            df_lote = df[(df['Caja'] == caja_lote) & (df['Lote'] == lote)]
            # Anulación con tarjeta ("Anulación") y con QR ("Anulacion QR", sin tilde)
            es_anulacion = df_lote['Operación'].astype(str).str.strip().str.lower().str.startswith('anul')
            ventas_disponibles = df_lote[~es_anulacion & df_lote['Operación'].astype(str).str.startswith('Venta')]
            usadas = set()

            for idx_anul, anul in df_lote[es_anulacion].iterrows():
                # 1) Par por autorización (anulaciones con tarjeta)
                candidatas = ventas_disponibles[
                    (ventas_disponibles['Autorización'] == anul['Autorización'])
                    & ~ventas_disponibles.index.isin(usadas)
                ]
                # 2) Par por nro de documento (Factura) y monto: las anulaciones QR
                #    traen otra autorización pero la misma factura que la venta
                if candidatas.empty and 'Factura' in df_lote.columns:
                    candidatas = ventas_disponibles[
                        (ventas_disponibles['Factura'] == anul['Factura'])
                        & (ventas_disponibles['Monto'] == anul['Monto'])
                        & ~ventas_disponibles.index.isin(usadas)
                    ]

                if not candidatas.empty:
                    # Hay par (venta + anulación en el mismo lote) - eliminar ambas
                    idx_venta = candidatas.index[0]
                    usadas.add(idx_venta)
                    indices_a_eliminar.extend([idx_venta, idx_anul])
                else:
                    # Anulación sin par en este lote - marcar para ajuste de monto
                    anulaciones_sin_match.append(idx_anul)
        
        # Eliminar las transacciones que se cancelan entre sí (dentro del mismo lote)
        if indices_a_eliminar:
            df = df.drop(indices_a_eliminar)
    df['Tarjeta'] = df['Tarjeta'].replace({'Maestro': 'Mastercard'})
    def mapear_nombre_caja(codigo_caja):
        codigo_str = str(codigo_caja).strip()
        return caja_nombre_map.get(codigo_str, f"Sin mapear: {codigo_str}")
    df['Caja_Nombre'] = df['Caja'].apply(mapear_nombre_caja)
    cajas_con_datos = df[df['Caja_Nombre'].str.contains('Sin mapear') == False]
    cajas_con_datos['Tarjeta'] = cajas_con_datos['Tarjeta'].replace({'MAESTRO': 'MASTERCARD'})
    def calcular_monto_ajustado(row):
        if row.name in anulaciones_sin_match:
            return -abs(row['Monto'])
        if row['Operación'] == 'Devolución':
            return -abs(row['Monto'])
        else:
            return row['Monto']
    color_anulacion_sin_match = 'FFB3B3'  # Rojo suave
    cajas_con_datos = cajas_con_datos.copy()
    cajas_con_datos['Monto_Ajustado'] = cajas_con_datos.apply(calcular_monto_ajustado, axis=1)
    resumen = cajas_con_datos.groupby(['Fecha', 'Lote', 'Caja_Nombre', 'Tarjeta']).agg({
        'Monto_Ajustado': ['sum', 'count'],
        'Operación': lambda x: ', '.join(x.unique()),
        'Estado': lambda x: ', '.join(x.unique()),
        'Caja': 'first'
    }).round(2)
    resumen.columns = ['Monto_Total', 'Cantidad_Transacciones', 'Operaciones', 'Estados', 'Codigo_Caja']
    resumen = resumen.reset_index()
    # No mostrar las filas que suman 0 (ventas canceladas por anulaciones/devoluciones)
    resumen = resumen[resumen['Monto_Total'] != 0]
    resumen = resumen.sort_values(['Fecha', 'Lote', 'Caja_Nombre', 'Tarjeta'])
    ahora = datetime.now()
    timestamp = ahora.strftime("%d%m%Y_%H%M")
    output_dir = os.path.dirname(file_descarga)
    output_file = os.path.join(output_dir, f"resumen_{timestamp}.xlsx")
    if os.name == 'nt':
        try:
            os.makedirs(output_dir, exist_ok=True)
        except:
            output_dir = os.path.join(os.path.expanduser("~"), "Desktop")
            output_file = os.path.join(output_dir, f"resumen_{timestamp}.xlsx")
    with pd.ExcelWriter(output_file, engine="openpyxl") as writer:
        fechas_unicas = resumen['Fecha'].unique()
        for fecha in sorted(fechas_unicas):
            datos_fecha = resumen[resumen['Fecha'] == fecha].copy()
            datos_fecha['Orden_Caja'] = datos_fecha['Caja_Nombre'].apply(lambda nombre: orden_cajas.index(nombre) if nombre in orden_cajas else len(orden_cajas))
            datos_fecha = datos_fecha.sort_values(['Orden_Caja', 'Lote', 'Tarjeta'])
            columnas_mantener = ['Lote', 'Caja_Nombre', 'Tarjeta', 'Monto_Total', 'Cantidad_Transacciones', 'Codigo_Caja']
            datos_finales = datos_fecha[columnas_mantener].reset_index(drop=True)
            try:
                if hasattr(fecha, 'strftime'):
                    fecha_str = fecha.strftime("%d-%m-%Y")
                else:
                    if isinstance(fecha, str):
                        for fmt in ["%Y-%m-%d", "%d/%m/%Y", "%m/%d/%Y", "%Y/%m/%d"]:
                            try:
                                fecha_obj = datetime.strptime(fecha, fmt)
                                fecha_str = fecha_obj.strftime("%d-%m-%Y")
                                break
                            except:
                                continue
                        else:
                            fecha_str = str(fecha).replace('/', '-').replace(' 00:00:00', '')[:10]
                    else:
                        fecha_str = str(fecha).replace('/', '-').replace(' 00:00:00', '')[:10]
                sheet_name = f"Fecha {fecha_str}"
            except Exception:
                fecha_str = str(fecha).replace('/', '-').replace(' 00:00:00', '').replace(' ', '')[:10]
                sheet_name = f"Fecha {fecha_str}"
            if not datos_finales.empty:
                datos_finales.to_excel(writer, sheet_name=sheet_name, index=False)
                worksheet = writer.sheets[sheet_name]
                for row_idx, (_, row) in enumerate(datos_finales.iterrows(), start=2):
                    caja_nombre = row['Caja_Nombre']
                    # Detectar si es una anulación sin match
                    es_anulacion_sin_match = False
                    # Usamos el index original guardado en anulaciones_sin_match
                    if row_idx-2 < len(datos_finales) and datos_finales.index[row_idx-2] in anulaciones_sin_match:
                        es_anulacion_sin_match = True
                    if es_anulacion_sin_match:
                        fill = PatternFill(start_color=color_anulacion_sin_match, end_color=color_anulacion_sin_match, fill_type="solid")
                        for col_idx in range(1, len(datos_finales.columns) + 1):
                            cell = worksheet.cell(row=row_idx, column=col_idx)
                            cell.fill = fill
                    elif caja_nombre in colores_caja:
                        color_hex = colores_caja[caja_nombre]
                        fill = PatternFill(start_color=color_hex, end_color=color_hex, fill_type="solid")
                        for col_idx in range(1, len(datos_finales.columns) + 1):
                            cell = worksheet.cell(row=row_idx, column=col_idx)
                            cell.fill = fill
                for column in worksheet.columns:
                    max_length = 0
                    column_letter = column[0].column_letter
                    for cell in column:
                        try:
                            if len(str(cell.value)) > max_length:
                                max_length = len(str(cell.value))
                        except:
                            pass
                    adjusted_width = min(max_length + 2, 30)
                    worksheet.column_dimensions[column_letter].width = adjusted_width
        if not writer.sheets:
            # Todas las filas sumaron 0: dejar una hoja avisando en vez de fallar
            pd.DataFrame({'Resultado': ['Sin movimientos: todas las transacciones se cancelaron (total 0)']}).to_excel(writer, sheet_name='Sin movimientos', index=False)
            writer.sheets['Sin movimientos'].column_dimensions['A'].width = 70
    return {
        'output_file': output_file,
        'resumen': resumen
    }
