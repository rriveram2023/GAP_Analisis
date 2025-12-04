import matplotlib.pyplot as plt
import pandas as pd 
import xlsxwriter
import pyodbc
import numpy as np
import tkinter as tk
import flet as ft
import datetime
import threading
import time
import sys
import os
from tkinter import ttk
from tkinter.constants import N, W, E, S 

def safe_divide2(a, b):
    return np.round(np.nan_to_num(np.divide(a, b), nan=0), 2)


def safe_divide(a, b):
    result = round(np.nan_to_num(np.divide(a, b), nan=0), 2)
    # Validando si el resultado es inf para sustituirlo por NaN
    if np.isinf(result):
        result = np.nan
    return result


def editar_exportar_excel(df_exportar, ubicacion_excel):
    try:
        # Creando un objeto de escritura de Excel
        writer = pd.ExcelWriter(ubicacion_excel, engine='xlsxwriter')

        # Escribiendo el DataFrame en el archivo Excel
        df_exportar.to_excel(writer, sheet_name='resumen_gap', index=False)

        # Obteniendo los objetos de la hoja de trabajo
        workbook = writer.book
        worksheet = writer.sheets['resumen_gap']

        # Obteniendo las filas y columnas
        (max_row, max_col) = df_exportar.shape

        # Agregando los filtros a todas las columnas
        worksheet.autofilter(0, 0, max_row, max_col - 1)

        # Definiendo rangos de columnas para la agrupación
        grupos_columnas = [
            ("EnsSTCotRate", "CapHrsKV2HH"),  
            ("PromedioRateTotal", "MinimoPersTop75-100"),  
        ]

        # Iterando a través de los grupos de columnas definidos
        for columna_inicio, columna_fin in grupos_columnas:
            try:
                # Encontrando los índices de las columnas
                index_ini_col = df_exportar.columns.get_loc(columna_inicio)
                index_fin_col = df_exportar.columns.get_loc(columna_fin)

                # Agrupando las columnas correctamente
                worksheet.set_column(index_ini_col, index_fin_col, None, None, {'hidden': True, 'level': 1})
            except KeyError as e:
                print(f"Warning: Could not find one or both columns for grouping: {e}. Skipping this group.")
                
        # Pintando de color rojo las filas donde la columna OprSeq_Count es 0
        
        # Formato de fondo rojo
        formato_rojo = workbook.add_format({'bg_color': '#FF9999'})

        # Cantidad de columnas en el DataFrame
        num_columnas = len(df_exportar.columns)

        # Índice de la columna FechaTurno
        col_fecha_turno = df_exportar.columns.get_loc('FechaTurno')

        # Función auxiliar para manejar NaN y tipos
        def escribir_celda_segura(worksheet, fila, col, valor, formato):
            if pd.isna(valor) or (isinstance(valor, float) and not np.isfinite(valor)):
                worksheet.write(fila, col, "", formato)  # Convertimos NaN o inf a texto vacío
            elif isinstance(valor, (int, float, np.number)):
                worksheet.write_number(fila, col, valor, formato)
            elif isinstance(valor, pd.Timestamp):
                worksheet.write_datetime(fila, col, valor, formato)
            else:
                worksheet.write(fila, col, str(valor), formato)

        # Iterar por filas para aplicar formato
        for idx, row in df_exportar.iterrows():
            if row['OprSeq_Count'] == 0:
                fila_excel = idx + 1  # +1 por el encabezado
                for col_idx in range(num_columnas):
                    valor = row.iloc[col_idx]
                    escribir_celda_segura(worksheet, fila_excel, col_idx, valor, formato_rojo)

        # Guardando y cerrando el archivo Excel
        writer.close()
        print(f"Successfully converted '{ubicacion_excel}' with filters and column groups.")

    except FileNotFoundError:
        print(f"Error: File not found at '{ubicacion_excel}'.")

    except Exception as e:
        print(f"An unexpected error occurred: {e}")



# Definiendo la función para consultar los datos
def consultar(fecha_ini, fecha_fin, page: ft.Page):
    
    def handle_close(e):
        page.close(snack)
        page.add(ft.Text(f"Modal dialog closed with action: {e.control.text}"))
    
    # Obtener la fecha inicial y la fecha final
    fecha_inicio = fecha_ini
    fecha_fin = fecha_fin

    # Validar que la fecha inicial sea anterior a la fecha final
    if fecha_inicio > fecha_fin:
       # # print("La fecha inicial no puede ser posterior a la fecha final.")
        # Mandando un AlertDialog modal con un boton de cierre
        
        snack = ft.AlertDialog(
        modal=True,
        title=ft.Text("Error"),
        content=ft.Text("La fecha inicial no puede ser posterior a la fecha final."),
        actions=[
            ft.TextButton("OK", on_click=handle_close),
        ],
        actions_alignment=ft.MainAxisAlignment.END, 
        )
                
        snack.open = True
        page.open(snack)
        page.update()
        return
    
    # Confirmando al usuario las fechas que se han introducido
    fecha_inicio_str = fecha_inicio.strftime("%d/%m/%Y")
    fecha_fin_str = fecha_fin.strftime("%d/%m/%Y")

    # print(f"La fecha inicial es: {fecha_inicio}")
    # print(f"La fecha final es: {fecha_fin}")
        
    
    conexion_string = f'DRIVER={{ODBC Driver 17 for SQL Server}};SERVER=Epicbase;DATABASE=epicor905;UID=sa;PWD=P4ssw0rd'
    conn = pyodbc.connect(conexion_string)
    cursor = conn.cursor()

    # query = f"""SET DATEFORMAT dmy; 
    #             SELECT S.IDStatusProyectos, H.ProjectID, S.PRTResponsable, S.Cantidad, D.JobNum, O.EstSetHours, O.EstProdHours, O.ProdStandard, CP.CodigoPOP, H.PartNum, H.ShortChar05 AS ParteGenerica, D.AssemblySeq, O.OpDesc, D.OprSeq, D.ResourceGrpID, D.OpCode, O.QtyPer, D.LaborQty,
    #                 (D.ClockInDate + ' ' + D.DSPClockinTime) AS ClockInDate2,
    #                 D.ResourceID, D.LaborHrs, D.Number01 AS NoRecursos, (D.LaborHrs * D.Number01) AS HHT, 
    #                 D.Date01 AS FechaTurno,
    #                 -- S.EnsPRTRate, S.EnsPRTPers, S.EnsCdCPRTRate, S.EnsCdCPRTPers, 
    #                 S.EnsSTCotRate, S.EnsSTCotPers,
    #                 S.EnsOPRate, S.EnsOPPers, S.ENSMinSetup, S.ENSCantSetup, S.EnsReqPersonas, S.EnsReqRate, S.EnscADPPErs, S.EnscADPRate, S.EnscADPMin, S.AdPINGSetupHrs,
    #                 S.GRNPersonas, S.GRMin, S.GRMinSetup, S.GRCantSetup, S.KVNPersonas, S.KVMin, S.KV1MinSetup, S.KV1CantSetup, S.KV2NPersonas, S.KV2Min, S.KV2MinSetup, S.KV2CantSetup,
    #                 S.GLNPersonas, S.GLMin, S.GLMinSetup, S.GLCantSetup, S.GJNPersonas, S.GJMin, S.GJMinSetup, S.GJCantSetup,
    #                 S.CapHrsGJHH, S.CapHrsGLHH, S.CapHrsGRHH, S.CapHrsKV1HH, S.CapHrsKV2HH, S.CapHrsENSHH, S.CapHrsGJHHReq, S.CapHrsGLHHReq
    #                 -- S.CapHrsGRHHReq, S.CapHrsKV1HHReq, S.CapHrsKV2HHReq, S.CapHrsENSHHReq
                                                           
    #             FROM LaborDtl D WITH(NOLOCK) 
    #             LEFT OUTER JOIN JobHead H WITH(NOLOCK) ON (D.Company = H.Company AND D.JobNum = H.JobNum )
    #             LEFT OUTER JOIN JobOper O WITH(NOLOCK) ON (D.Company = O.Company AND D.JobNum = O.JobNum AND D.AssemblySeq = O.AssemblySeq AND D.OprSeq = O.OprSeq)
    #             LEFT JOIN [CABE].[Proyectos].[dbo].[TabStatusProyectos] S WITH(NOLOCK)
    #             ON H.Character01 = S.IDStatusProyectos
    #             LEFT JOIN [CABE].[Proyectos].[dbo].[TabCatCodigoPOP] CP WITH(NOLOCK)
    #             ON CP.IdCodigoPOP = S.IdCodigoPOP
                

    #             WHERE D.Company = 'E3' AND D.Date01 BETWEEN '{fecha_inicio_str}' AND '{fecha_fin_str}' AND D.LaborType = 'P';
    #           """
                
    query = f"""              
                SET DATEFORMAT dmy; 
                SELECT S.IDStatusProyectos, H.ProjectID, U.Usuario, S.Cantidad, D.JobNum, O.EstSetHours, O.EstProdHours, O.ProdStandard, OD.Number01 AS PersonasOdT, CP.CodigoPOP, H.PartNum, H.ShortChar05 AS ParteGenerica, D.AssemblySeq, O.OpDesc, D.OprSeq, D.ResourceGrpID, D.OpCode, O.QtyPer, D.LaborQty,
                    (D.ClockInDate + ' ' + D.DSPClockinTime) AS ClockInDate2,
                    D.ResourceID, D.LaborHrs, D.Number01 AS NoRecursos, (D.LaborHrs * D.Number01) AS HHT, 
                    D.Date01 AS FechaTurno, -- D.ShortChar09 AS Turno,
                    -- S.EnsPRTRate, S.EnsPRTPers, S.EnsCdCPRTRate, S.EnsCdCPRTPers, 
                    S.EnsSTCotRate, S.EnsSTCotPers, S.PersSTCotADP,
                    S.EnsOPRate, S.EnsOPPers, S.ENSMinSetup, S.ENSCantSetup, S.EnsReqPersonas, S.EnsReqRate, S.EnscADPPErs, S.EnscADPRate, S.EnscADPMin, S.AdPINGSetupHrs,
                    S.GRNPersonas, S.GRMin, S.GRMinSetup, S.GRCantSetup, S.KVNPersonas, S.KVMin, S.KV1MinSetup, S.KV1CantSetup, S.KV2NPersonas, S.KV2Min, S.KV2MinSetup, S.KV2CantSetup,
                    S.GLNPersonas, S.GLMin, S.GLMinSetup, S.GLCantSetup, S.GJNPersonas, S.GJMin, S.GJMinSetup, S.GJCantSetup,
                    S.CapHrsGJHH, S.CapHrsGLHH, S.CapHrsGRHH, S.CapHrsKV1HH, S.CapHrsKV2HH, S.CapHrsENSHH, S.CapHrsGJHHReq, S.CapHrsGLHHReq,
                    S.CapHrsGRHHReq, S.CapHrsKV1HHReq, S.CapHrsKV2HHReq, S.CapHrsENSHHReq,
                    S.CapHrsGJHC, S.CapHrsGLHC, S.CapHrsGRHC, S.CapHrsKV1HC, S.CapHrsKV2HC, S.CapHrsENSHC
                    
                FROM LaborDtl D WITH(NOLOCK) 
                LEFT OUTER JOIN JobHead H WITH(NOLOCK) ON (D.Company = H.Company AND D.JobNum = H.JobNum )
                LEFT OUTER JOIN JobOper O WITH(NOLOCK) ON (D.Company = O.Company AND D.JobNum = O.JobNum AND D.AssemblySeq = O.AssemblySeq AND D.OprSeq = O.OprSeq)
				LEFT OUTER JOIN JobOpDtl OD WITH(NOLOCK) ON (D.Company = OD.Company AND OD.JobNum = O.JobNum AND OD.AssemblySeq = OD.AssemblySeq AND OD.OprSeq = O.OprSeq)
                LEFT JOIN [CABE].[Proyectos].[dbo].[TabStatusProyectos] S WITH(NOLOCK)
                ON H.Character01 = S.IDStatusProyectos
                LEFT JOIN [CABE].[Proyectos].[dbo].[TabCatCodigoPOP] CP WITH(NOLOCK)
                ON CP.IdCodigoPOP = S.IdCodigoPOP
				LEFT JOIN [CABE].[Proyectos].[dbo].[TabCatUsuario] AS U WITH(NOLOCK) 
				ON S.IdPRTResponsable = U.IdUsuario
                

                WHERE D.Company = 'E3' AND D.Date01 BETWEEN '{fecha_inicio_str}' AND '{fecha_fin_str}' AND D.LaborType = 'P'
                
                
                
                """
    ## print("Consulta SQL ejecutada")
    
    # Creando un AlertDialog en lo que se ejecuta la consulta SQL
    snack = ft.AlertDialog(
    modal=True,
    title=ft.Text("Consulta SQL"),
    content=ft.Text("Ejecutando la consulta SQL"),
    actions_alignment=ft.MainAxisAlignment.END, 
    )
    
    # Abrir el AlertDialog
    snack.open = True
    page.open(snack)
    page.update()
    time.sleep(1) # Esperando 1 segundo para mostrar el AlertDialog
    page.update()
        
    # Ejecutando la consulta SQL
    resultado_query = pd.read_sql(query, conn)

    cursor.close()
    conn.close()
    
    # Creando la consulta para obtener las operaciones y recursos dentro de OdT:
    
    conn = pyodbc.connect(conexion_string)
    cursor = conn.cursor()

    query2 = f"""
    
                SET DATEFORMAT dmy; 

                SELECT
                    OpDtl.JobNum, 
                    OpDtl.ResourceID, 
                    OpDtl.ResourceGrpID, 
                    OpDtl.AssemblySeq,
                    O.OpCode,
                    OpDtl.OprSeq
                    --OpDtl.Number01 AS PersonasOdT
                    
                FROM JobOpDtl OpDtl WITH(NOLOCK) 
                LEFT OUTER JOIN (
                    SELECT DISTINCT JobNum, Company
                    FROM LaborDtl WITH(NOLOCK) 
                    WHERE Date01 BETWEEN '{fecha_inicio_str}' AND '{fecha_fin_str}'
                ) D ON (OpDtl.Company = D.Company AND OpDtl.JobNum = D.JobNum)
                
                
                                
                LEFT OUTER JOIN JobOper O WITH(NOLOCK) ON (Opdtl.Company = O.Company AND OpDtl.JobNum = O.JobNum AND OpDtl.AssemblySeq = O.AssemblySeq AND OpDtl.OprSeq = O.OprSeq)
                WHERE OpDtl.Company = 'E3' AND OpDtl.ResourceGrpID IN ('Ens','AdP-GR','AdP-GL','AdP-GJ','AdP-KV')
    
    """    
    # Ejecutando la consulta SQL
    resultado_query_op_odt = pd.read_sql(query2, conn)

    cursor.close()
    conn.close()
    
    # Creando df df_ENS_op_odt donde ResourceGrpID es "ENS" y OpCode "Ensamble"
    df_ENS_op_odt = resultado_query_op_odt[(resultado_query_op_odt['ResourceGrpID'] == 'Ens')]
    
    # ResourceGrpID IN ('Ens','AdP-GR','AdP-GL','AdP-GJ','AdP-KV')

    # Creando df df_AdP donde ResourceGrpID inicia con "AdP" 
    df_AdP_op_odt = resultado_query_op_odt[(resultado_query_op_odt['ResourceGrpID'].str.startswith('AdP'))]

    # Uilizar pd.concat() para concatenar los dataframes en un nuevo df_ENS_AdP con los df_ENS_op_odt y df_AdP_op_odt
    df_ENS_AdP_op_odt = pd.concat([df_ENS_op_odt, df_AdP_op_odt], ignore_index=True)
    
    # Inicializa la columna con NaN
    df_ENS_AdP_op_odt['ResourceID_filtrado'] = np.nan
       
    # Apply condition only to the rows that meet the criteria, now, we are selecting only rows where ResourceGrpID starts with 'AdP', and apply the np.where over these
    mask = df_ENS_AdP_op_odt['ResourceGrpID'].str.startswith('AdP')
    df_ENS_AdP_op_odt.loc[mask, 'ResourceID_filtrado'] = np.where(
        df_ENS_AdP_op_odt.loc[mask, 'ResourceID'].str.startswith('AdP'),
        df_ENS_AdP_op_odt.loc[mask, 'ResourceID'].str[-4:],  # Extract last 4 characters if ResourceID starts with AdP
        df_ENS_AdP_op_odt.loc[mask, 'ResourceID'].str[:4]   # Otherwise, extract first 4 characters
    )
     
    
    # Sustituyendo los valores NaN por de la columna ResourceID_filtrado por "Ens"
    df_ENS_AdP_op_odt.loc[df_ENS_AdP_op_odt['ResourceID_filtrado'].isna(), 'ResourceID_filtrado'] = "Ens"
    
    # Filtrando el df_ENS_AdP_op_odt para solo incluir las operaciones de Ensamble, AdP0001 y AdC0001
    df_ENS_AdP_op_odt = df_ENS_AdP_op_odt[(df_ENS_AdP_op_odt['OpCode'] == 'Ensamble') | (df_ENS_AdP_op_odt['OpCode'] == 'AdP0001') | (df_ENS_AdP_op_odt['OpCode'] == 'AdC0001')]
    
    # Exportando df_ENS_AdP_op_odt a CSV
    df_ENS_AdP_op_odt.to_csv('df_ENS_AdP_op_odt.csv', index=False)
    
    # Creando df df_resumen_op_odt con el conteo de operaciones con respecto a la columna OprSeq para cada OdT que es representada por la columna JobNum, asegurando que el resultado incluya las columnas de ResourceID_filtrado, JobNum y OprSeq
    #df_resumen_op_odt = df_ENS_AdP_op_odt.groupby(['ResourceID_filtrado', 'JobNum', 'OprSeq', 'OpCode']).agg({'OprSeq': 'count'}).rename(columns={'OprSeq': 'OprSeq_Count'}).reset_index()
    df_resumen_op_odt = df_ENS_AdP_op_odt.groupby(['ResourceID_filtrado', 'JobNum', 'OpCode']).agg({'OprSeq': 'count'}).rename(columns={'OprSeq': 'OprSeq_Count'}).reset_index()

    # Reemplazando los NaN por cero en la columna OprSeq_Count
    df_resumen_op_odt['OprSeq_Count'] = df_resumen_op_odt['OprSeq_Count'].fillna(0)
    # Reemplazando los valores vacíos por cero en la columna OprSeq_Count
    df_resumen_op_odt['OprSeq_Count'] = df_resumen_op_odt['OprSeq_Count'].replace('', 0)
    
    # Imprimiendo las columnas de df_resumen_op_odt
    print(f"Las columnas de df_resumen_op_odt son: {df_resumen_op_odt.columns}")
    
    # Exportando df df_resumen_op_odt a CSV incluyendo las columnas ResourceID_filtrado, JobNum y OprSeq
    df_resumen_op_odt.to_csv('df_resumen_op_odt.csv', index=False)
    
    
    # Creando columna de Rate por Hora Real con la cantidad de horas realizadas dividida por la cantidad de horas laboradas
    resultado_query['RatexHoraReal'] = resultado_query['LaborQty'] / resultado_query['LaborHrs']
        
    # Creando df df_ENS donde ResourceGrpID es "ENS" y OpCode "Ensamble"
    df_ENS = resultado_query[(resultado_query['ResourceGrpID'] == 'Ens') & (resultado_query['OpCode'] == 'Ensamble')]

    # Creando df df_AdP donde ResourceGrpID inicia con "AdP" 
    df_AdP = resultado_query[(resultado_query['ResourceGrpID'].str.startswith('AdP'))]

    # Uilizar pd.concat() para concatenar los dataframes en un nuevo df_ENS_AdP con los df_ENS y df_AdP
    df_ENS_AdP = pd.concat([df_ENS, df_AdP], ignore_index=True)

    
    
    #df_ENS_AdP['ResourceID_filtrado'] = np.where(df_ENS_AdP['ResourceGrpID'].str.startswith('AdP'), df_ENS_AdP['ResourceID'].str[:4], np.nan)
    # df_ENS_AdP['ResourceID_filtrado'] = np.where(df_ENS_AdP['ResourceGrpID'].str.startswith('AdP'), df_ENS_AdP['ResourceID'].str[:4], np.nan)
    
    # Inicializa la columna con NaN and set the correct type
    df_ENS_AdP['ResourceID_filtrado'] = pd.Series(dtype='string')
    
    # Exportando df df_ENS_AdP a CSV
    # df_ENS_AdP.to_csv('df_ENS_AdP.csv', index=False)
    # print("Archivo 'df_ENS_AdP.csv' generado correctamente.")

    # Aplica la condición solo a las filas que cumplen el criterio
    df_ENS_AdP.loc[df_ENS_AdP['ResourceGrpID'].str.startswith('AdP'), 'ResourceID_filtrado'] = df_ENS_AdP['ResourceID'].str[:4]
    
    # Sustituyendo los valores NaN por de la columna ResourceID_filtrado por "Ens"
    df_ENS_AdP.loc[df_ENS_AdP['ResourceID_filtrado'].isna(), 'ResourceID_filtrado'] = "Ens"


    # Creando df df_resumen con la suma de LaborQty, LaborHrs y RatexHoraReal para cada combinación de ProjectID, JobNum, OpCode y OprSeq

    df_resumen = df_ENS_AdP.groupby(['IDStatusProyectos','ProjectID', 'Usuario', 'Cantidad', 'CodigoPOP', 'JobNum', 'PartNum', 'ResourceID_filtrado', 'ResourceGrpID', 'ParteGenerica', 'OprSeq', 'OpCode', 'OpDesc', 'EstSetHours', 'EstProdHours', 'ProdStandard', 'PersonasOdT']).agg({
        'FechaTurno': 'first',
        'QtyPer': 'first',
        'LaborQty': 'sum', 
        'LaborHrs': 'sum', 
        'RatexHoraReal': 'mean',
        # 'EnsPRTRate': 'mean',
        # 'EnsPRTPers': 'mean',
        # 'EnsCdCPRTRate': 'mean',
        # 'EnsCdCPRTPers': 'mean',
        'EnsSTCotRate': 'mean',
        'PersSTCotADP': 'mean',
        'EnsSTCotPers': 'mean',     
        'EnsOPRate': 'mean',
        'EnsOPPers': 'mean',
        'ENSMinSetup': 'mean',
        'EnsReqPersonas': 'mean',
        'EnsReqRate': 'mean',
        'CapHrsGJHHReq': 'mean',
        'CapHrsGLHHReq': 'mean',
        'CapHrsGRHHReq': 'mean',
        'CapHrsKV1HHReq': 'mean',
        'CapHrsKV2HHReq': 'mean',
        'CapHrsENSHHReq': 'mean',
        'EnscADPPErs': 'mean',
        'EnscADPRate': 'mean',
        'EnscADPMin': 'mean',
        'AdPINGSetupHrs': 'mean',
        'GRNPersonas': 'mean',
        'GRMin': 'mean',
        'GRMinSetup': 'mean',
        'GRCantSetup': 'mean',
        'KVNPersonas': 'mean',
        'KVMin': 'mean',
        'KV1MinSetup': 'mean',
        'KV1CantSetup': 'mean',
        'KV2NPersonas': 'mean',
        'KV2Min': 'mean',
        'KV2MinSetup': 'mean',
        'KV2CantSetup': 'mean',
        'GLNPersonas': 'mean',
        'GLMin': 'mean',
        'GLMinSetup': 'mean',
        'GLCantSetup': 'mean',
        'GJNPersonas': 'mean',
        'GJMin': 'mean',
        'GJMinSetup': 'mean',
        'GJCantSetup': 'mean',
        'CapHrsGJHH': 'mean',
        'CapHrsGLHH': 'mean',
        'CapHrsGRHH': 'mean',
        'CapHrsKV1HH': 'mean',
        'CapHrsKV2HH': 'mean',
        'CapHrsENSHH': 'mean',
        'CapHrsGJHC': 'mean',
        'CapHrsGLHC': 'mean',
        'CapHrsGRHC': 'mean',
        'CapHrsKV1HC': 'mean',
        'CapHrsKV2HC': 'mean',
        'CapHrsENSHC': 'mean'
    })
    
    # Modificando el nombre de FechaTurno a 'PrimeraFecha' dentro del df_resumen
    df_resumen_op_odt.rename(columns={'FechaTurno': 'PrimeraFecha'}, inplace=True)     
    # Redondeando al entero hacia abajo la columna de QtyPer
    df_resumen['QtyPer'] = np.where(
        df_resumen['QtyPer'] < 1,
        df_resumen['QtyPer'].round(1),      # Si es menor a 1, redondear a 1 decimal
        np.floor(df_resumen['QtyPer'])      # Si es mayor o igual a 1, redondear hacia abajo
    )
    

    # # print(f"El df_resumen es: {df_resumen}")
    # # print(f"Las columnas de df_resumen son: {df_resumen.columns}")

    # Asegurar que df_resumen ya tiene las columnas definidas antes del bucle
    columnas_estadisticas = [
        "Cantidad_Datos","PromedioRateTotal", "DesviacionRateTotal", "MaximoRateTotal", "MinimoRateTotal",
        "PromedioRateTop25", "DesviacionRateTop25", "MaximoRateTop25", "MinimoRateTop25",
        "PromedioRateTop25-50", "DesviacionRateTop25-50", "MaximoRateTop25-50", "MinimoRateTop25-50",
        "PromedioRateTop50-75", "DesviacionRateTop50-75", "MaximoRateTop50-75", "MinimoRateTop50-75",
        "PromedioRateTop75-100", "DesviacionRateTop75-100", "MaximoRateTop75-100", "MinimoRateTop75-100",
        "PromedioPersTotal", "DesviacionPersTotal", "MaximoPersTotal", "MinimoPersTotal",
        "PromedioPersTop25", "DesviacionPersTop25", "MaximoPersTop25", "MinimoPersTop25",
        "PromedioPersTop25-50", "DesviacionPersTop25-50", "MaximoPersTop25-50", "MinimoPersTop25-50",
        "PromedioPersTop50-75", "DesviacionPersTop50-75", "MaximoPersTop50-75", "MinimoPersTop50-75",
        "PromedioPersTop75-100", "DesviacionPersTop75-100", "MaximoPersTop75-100", "MinimoPersTop75-100"
    ]


    for col in columnas_estadisticas:
        if col not in df_resumen.columns:
            df_resumen[col] = np.nan  # Inicializa con NaN para evitar errores.
            
    # Convierte los niveles del índice a columnas
    df_resumen = df_resumen.reset_index()
    
    df_resumen['TotalPersonasADP'] = np.nan # O puedes usar np.nan si prefieres valores NaN numéricos
    
    # Uniendo el df_resumen con el df_ENS_AdP_op_odt a través de JobNum y ResourceID_filtrado
    #df_resumen = df_resumen.merge(df_resumen_op_odt, on=['JobNum', 'ResourceID_filtrado', 'OprSeq'], how='left', suffixes=('_df_res', 'df_op_odt'))
    df_resumen = df_resumen.merge(df_resumen_op_odt, on=['JobNum', 'ResourceID_filtrado'], how='left', suffixes=('_df_res', 'df_op_odt'))
    
    # if 'JobNum' in df_resumen.columns and 'ResourceID_filtrado' in df_resumen.columns and 'JobNum' in df_ENS_AdP_op_odt.columns and 'ResourceID_filtrado' in df_ENS_AdP_op_odt.columns:
    #     df_resumen = df_resumen.merge(df_ENS_AdP_op_odt[['JobNum', 'ResourceID_filtrado']], on=['JobNum', 'ResourceID_filtrado'], how='left')
    # else:
    #     print("Warning: One or both of the merge columns ('JobNum', 'ResourceID_filtrado') are missing in one or both DataFrames.")    

    
    # if 'JobNum' in df_resumen.columns and 'ResourceID_filtrado' in df_resumen.columns and 'JobNum' in df_ENS_AdP_op_odt_unique.columns and 'ResourceID_filtrado' in df_ENS_AdP_op_odt_unique.columns:
    #     df_resumen = df_resumen.merge(df_ENS_AdP_op_odt_unique, on=['JobNum', 'ResourceID_filtrado'], how='left', suffixes=('_df_res', 'df_op_odt'))
    #     # Imprimiendo las columnas dentro de df_resumen
    #     print(f"Las columnas dentro de df_resumen y merge son: {df_resumen.columns}")
    #     # Exportar csv df_resumen
    #     df_resumen.to_csv("df_resumen_merged.csv", index=False)
    # else:
    #     print("Warning: One or both of the merge columns ('JobNum', 'ResourceID_filtrado') are missing in one or both DataFrames.")
        
    # Renommbrando la columna ResourceGrpID_df_res a ResourceGrpID
    df_resumen = df_resumen.rename(columns={'ResourceGrpID_df_res': 'ResourceGrpID'})
    
    # Renombrando la columna OpCode_df_res a OpCode
    df_resumen = df_resumen.rename(columns={'OpCode_df_res': 'OpCode'})
    
    # Exportando el df_resumen a CSV
    df_resumen.to_csv("df_resumen_merged.csv", index=False)

    # Iterar sobre cada fila de df_resumen
    for index, row in df_resumen.iterrows():
        proyecto = row['ProjectID']
        OdT = row['JobNum']
        Maquina = row['ResourceID_filtrado']
        # ResourceGrpID = row['ResourceGrpID']
                # Check if 'ResourceGrpID' exists in the row before accessing it
        if 'ResourceGrpID' in row:
            ResourceGrpID = row['ResourceGrpID']
        else:
            print(f"Warning: 'ResourceGrpID' not found in row {index}. Skipping this row.")
            continue  # Skip to the next row

        ParteGenerica = row['ParteGenerica']
        OprSeq = row['OprSeq']
        OpCode = row['OpCode']
        OpDesc = row['OpDesc']
        
        
        # Asegurar que df_temp sea un DataFrame
        df_temp = df_ENS_AdP[
            (df_ENS_AdP['ProjectID'] == proyecto) &
            (df_ENS_AdP['JobNum'] == OdT) &
            (df_ENS_AdP['ParteGenerica'] == ParteGenerica) &
            (df_ENS_AdP['OprSeq'] == OprSeq) &
            (df_ENS_AdP['OpCode'] == OpCode) &
            (df_ENS_AdP['OpDesc'] == OpDesc) &
            (df_ENS_AdP['ResourceGrpID'] == ResourceGrpID)
        ]
        
        if not isinstance(df_temp, pd.DataFrame):
            df_temp = pd.DataFrame(df_temp)  # Convertir a DataFrame si es una lista

        if df_temp.empty:
            continue  # Saltamos si está vacío

        # Ordenar por RatexHoraReal y calcular estadísticos
        ordenados = df_temp.sort_values('RatexHoraReal', ascending=False).reset_index(drop=True)
        
        #exportando ordenados a csv si el proyecto es PS1666 y la OdT PS1666V01
        if proyecto == 'PS1666' and OdT == 'PS1666V01':
            ordenados.to_csv(f'ordenados_{proyecto}_{OdT}.csv', index=True)
        
        # Calcular valores del boxplot para la columna RatexHoraReal
        boxplot_dict = ordenados.boxplot(column=['RatexHoraReal'], return_type='dict')
        cap_abajo = boxplot_dict['whiskers'][0].get_ydata()[1]
        cap_arriba = boxplot_dict['whiskers'][1].get_ydata()[1]
        
        # Filtrar datos sin outliers en la columna RatexHoraReal
        df_filtrado = ordenados[(ordenados['RatexHoraReal'] <= cap_arriba) & (ordenados['RatexHoraReal'] >= cap_abajo)]

        # Dividir en cuartiles con respecto a la columna RatexHoraReal e incluir en el resultado la columna de NoRecursos
        cuarto = round(len(df_filtrado) / 4)
        datos_todo = df_filtrado[['RatexHoraReal', 'NoRecursos']].reset_index(drop=True)
        datos_top_25 = df_filtrado.iloc[:cuarto][['RatexHoraReal', 'NoRecursos']].reset_index(drop=True)
        datos_top_25_50 = df_filtrado.iloc[cuarto:2*cuarto][['RatexHoraReal', 'NoRecursos']].reset_index(drop=True)
        datos_top_50_75 = df_filtrado.iloc[2*cuarto:3*cuarto][['RatexHoraReal', 'NoRecursos']].reset_index(drop=True)
        datos_top_75_100 = df_filtrado.iloc[3*cuarto:][['RatexHoraReal', 'NoRecursos']].reset_index(drop=True)
        
        cant_datos_total = len(datos_todo)
        # Si el proyecto es 'EDW375' imprimir los datos y la cantidad de datos
        # if proyecto == 'EDW375':
            # print(f"El proyecto es: {proyecto}")
            # print(f" La OdT es: {OdT}")
            # print(f"La cantidad de datos total es: {cant_datos_total}")
            # print(f"Los datos son: {datos_todo}")

        # Calcular métricas de cada segmento ESTO DEBERIA SACARLO EN UN MÉTODO DE FUNCIÓN
        def calcular_metricas(proyecto, OdT, OpCode, Devolver_Cant_Datos, diccionario_tipos, tipodata):
            
            # Obtenemos data_Rate y data_Pers de diccionario_tipos a través de sus columnas dependiendo del tipodata, además si la variable Devolver_Cant_Datos es True,
            # devolverá la cantidad de datos además del promedio, desviación, máximo y mínimo. Además si la Cantidad_Datos
            # es 1, entonces asigna el mismo valor al promedio, minimo y máximo, la desviación 0 tanto para rate como para pers,
            # cuando es 2 y el tipodata es Top25-50%, entonces asigna los mismos valores estadísticas para rate y pers del Top25%,
            # cuando es 2 y el tipodata es Top50-75%, entonces asigna los mismos valores estadísticas para rate y pers del Top75-100%,
            # cuando es 3, asigna al Top25-50%  y al Top50-75% los datos estadísticos considerando el 100% de los datos y al Top25% con la estadística del Top25% y los datos del Top75-100% con la estadística del Top75-100%,
            # cuando es 5, aigna al Top25% los datos estadísticos del Top25% y al Top75-100% con la estadística del Top75-100% y los datos del Top25-50%  y el Top50-75% con el promedio de los 3 datos restantes que no son ni el top ni el bottom,
            # cuando es 6, asigna al Top75-100% los datos estadísticos del Top50-75%,
            # cuandoe es 7, asigna al Top75-100% los datos estadísticos del Top75-100%, es decir del único dato existente, por lo tanto desviacion = 0,
            # en cualquier otro caso, calcula los datos estadísticos tal cual los recibes
            
            # Obteniendo los datos del diccionario de tipos según el tipodata
            datos = diccionario_tipos[f'{tipodata}']
            # Definiendo cantidad de datos
            cant_datos = len(datos)
                        
            # Si el proyecto es 'EDW375' imprimir los datos y la cantidad de datos
            #if proyecto == 'EDW375':
                # print(f"El proyecto es: {proyecto}")
                # print(f" La OdT es: {OdT}")
                # print(f"El tipodata en esta ocasión es: {tipodata}")
                # print(f"La cantidad de datos es: {cant_datos}")
                # print(f"La cantidad de datos total es: {cant_datos_total}")
                # print(f"Los datos son: {datos}")
                
            # Calculando las métricas para cada caso de cantidad de datos
            if cant_datos_total == 1:
                # # Imprimir el tipodata cuando el proyecto sea 'EDW375'
                # if proyecto == 'EDW375':
                #     # print(f"El proyecto es: {proyecto}")
                #     # print(f"El tipodata en esta ocasión es: {tipodata}")
                #     # Datos estadísticos de rate
                #     promedio_rate =datos['RatexHoraReal'][0]
                #     desviacion_rate = 0
                #     maximo_rate = datos['RatexHoraReal'][0]
                #     minimo_rate = datos['RatexHoraReal'][0]
                #     # print(f"El promedio de los datos es: {promedio_rate}")
                #     # print(f"La desviación de los datos es: {desviacion_rate}")
                #     # print(f"El máximo de los datos es: {maximo_rate}")
                #     # print(f"El mínimo de los datos es: {minimo_rate}")
                
                # print(f"Dentro de cant_datos_total = 1 el tipo de datos es: {tipodata}")
                # print(f"Dentro de cant_datos_total = 1 el datos son: {datos}")
                
                datos = diccionario_tipos["Total"]

                # Datos estadísticos de rate
                promedio_rate =datos['RatexHoraReal'][0]
                desviacion_rate = 0
                maximo_rate = datos['RatexHoraReal'][0]
                minimo_rate = datos['RatexHoraReal'][0]
                
                # Datos estadísticos de pers
                promedio_pers = datos['NoRecursos'][0]
                desviacion_pers = 0
                maximo_pers = datos['NoRecursos'][0]
                minimo_pers = datos['NoRecursos'][0]
            elif cant_datos_total == 2 and (tipodata == "Top25%" or tipodata == "Top25-50%" or tipodata == "Top50-75%"):
                # Datos estadísticos de rate
                # # print(f"Los datos son: {datos}")
                # Si el tipodata es "Top25-50%" reasignamos los datos de la variable datos por los datos del Top25%
                if tipodata == "Top25-50%":
                    # # print(f"Dentro del tipodata es Top25-50%")
                    datos = diccionario_tipos["Total"]
                    # # print(f"Los datos dentro de tipodata Top25-50% son: {datos}")
                    # # print(f"El diccionario de tipos es: {diccionario_tipos}")
                elif tipodata == "Top50-75%":
                    # # print(f"Dentro del tipodata es Top50-75%")
                    datos = diccionario_tipos["Top75-100%"]
                    # # print(f"Los datos dentrro de tipodata Top50-75% son: {datos}")
                elif tipodata == "Top25%":
                    # # print(f"Dentro del tipodata es Top25%")
                    datos = diccionario_tipos["Total"]
                    # # print(f"Los datos dentrro de tipodata Top25% son: {datos}")
                # # print(f"Los datos después de los if son {datos}")
                promedio_rate = (datos['RatexHoraReal'][0] + datos['RatexHoraReal'][1]) / 2
                desviacion_rate = datos['RatexHoraReal'][1] - datos['RatexHoraReal'][0]
                maximo_rate = max(datos['RatexHoraReal'][0], datos['RatexHoraReal'][1])
                minimo_rate = min(datos['RatexHoraReal'][0], datos['RatexHoraReal'][1])
                
                # Datos estadísticos de pers
                promedio_pers = (datos['NoRecursos'][0] + datos['NoRecursos'][1]) / 2
                desviacion_pers = datos['NoRecursos'][1] - datos['NoRecursos'][0]
                maximo_pers = max(datos['NoRecursos'][0], datos['NoRecursos'][1])
                minimo_pers = min(datos['NoRecursos'][0], datos['NoRecursos'][1])
            elif cant_datos_total == 3 and (tipodata == "Top25-50%" or tipodata == "Top50-75%"):
                # # print(f"Los datos son: {datos}")
                if tipodata == "Top25-50%":
                    # # print(f"Dentro del tipodata es Top25-50%")
                    datos = diccionario_tipos["Total"]
                    # # print(f"Los datos dentro de tipodata Top25-50% son: {datos}")
                elif tipodata == "Top50-75%":
                    # # print(f"Dentro del tipodata es Top50-75%")
                    datos = diccionario_tipos["Total"]
                    # # print(f"Los datos dentrro de tipodata Top50-75% son: {datos}")
                # Datos estadísticos de rate
                promedio_rate = (datos['RatexHoraReal'][0] + datos['RatexHoraReal'][1] + datos['RatexHoraReal'][2]) / 3
                desviacion_rate = datos['RatexHoraReal'][2] - datos['RatexHoraReal'][0]
                maximo_rate = max(datos['RatexHoraReal'][0], datos['RatexHoraReal'][1], datos['RatexHoraReal'][2])
                minimo_rate = min(datos['RatexHoraReal'][0], datos['RatexHoraReal'][1], datos['RatexHoraReal'][2])
                
                # Datos estadísticos de pers
                promedio_pers = (datos['NoRecursos'][0] + datos['NoRecursos'][1] + datos['NoRecursos'][2]) / 3
                desviacion_pers = datos['NoRecursos'][2] - datos['NoRecursos'][0]
                maximo_pers = max(datos['NoRecursos'][0], datos['NoRecursos'][1], datos['NoRecursos'][2])
                minimo_pers = min(datos['NoRecursos'][0], datos['NoRecursos'][1], datos['NoRecursos'][2])
            elif cant_datos_total == 3 and tipodata == "Top25%":
                # Datos estadísticos de rate
                promedio_rate = datos['RatexHoraReal'][0]
                desviacion_rate = 0
                maximo_rate = datos['RatexHoraReal'][0]
                minimo_rate = datos['RatexHoraReal'][0]
                
                # Datos estadísticos de pers
                promedio_pers = datos['NoRecursos'][0]
                desviacion_pers = 0
                maximo_pers = datos['NoRecursos'][0]
                minimo_pers = datos['NoRecursos'][0]
            elif cant_datos_total == 3 and tipodata == "Top75-100%":
                # # print(f"Los datos son: {datos}")
                if tipodata == "Top75-100%":
                    # # print(f"Dentro del tipodata es Top75-100%")
                    datos = diccionario_tipos["Total"]
                    # # print(f"Los datos dentro de tipodata Top75-100% son: {datos}")
                
                # Datos estadísticos de rate
                promedio_rate = datos['RatexHoraReal'][2]
                desviacion_rate = 0
                maximo_rate = datos['RatexHoraReal'][2]
                minimo_rate = datos['RatexHoraReal'][2]
                
                # Datos estadísticos de pers
                promedio_pers = datos['NoRecursos'][2]
                desviacion_pers = 0
                maximo_pers = datos['NoRecursos'][2]
                minimo_pers = datos['NoRecursos'][2]
            elif cant_datos_total == 5 and tipodata == "Top25%":
                # print(f"Los datos dentro de cant_datos_total = 5 y tipodata = 'Top25%' son: \n {datos}")
                # Datos estadísticos de rate
                promedio_rate = datos['RatexHoraReal'][0]
                desviacion_rate = 0
                maximo_rate = datos['RatexHoraReal'][0]
                minimo_rate = datos['RatexHoraReal'][0]
                
                # Datos estadísticos de pers
                promedio_pers = datos['NoRecursos'][0]
                desviacion_pers = 0
                maximo_pers = datos['NoRecursos'][0]
                minimo_pers = datos['NoRecursos'][0]
            elif cant_datos_total == 5 and tipodata == "Top25-50%":
                # print(f"Los datos dentro de cant_datos_total = 5 y tipodata = 'Top25-50%' son: \n {datos}")
                if tipodata == "Top25-50%":
                    # # print(f"Dentro del tipodata es Top25-50%")
                    datos = diccionario_tipos["Total"]
                    # # print(f"Los datos dentro de tipodata Top25-50% son: {datos}")
                    
                # Datos estadísticos de rate
                promedio_rate = datos['RatexHoraReal'][1]
                desviacion_rate = 0  
                maximo_rate = datos['RatexHoraReal'][1]
                minimo_rate = datos['RatexHoraReal'][1]
                
                # Datos estadísticos de pers
                promedio_pers = datos['NoRecursos'][1]
                desviacion_pers = 0  
                maximo_pers = datos['NoRecursos'][1]                
                minimo_pers = datos['NoRecursos'][1]
            elif cant_datos_total == 5 and tipodata == "Top50-75%":
                # print(f"Los datos dentro de cant_datos_total = 5 y tipodata = 'Top50-75%' son: \n {datos}")
                if tipodata == "Top50-75%":
                    # # print(f"Dentro del tipodata es Top50-75%")
                    datos = diccionario_tipos["Total"]
                    # # print(f"Los datos dentro de tipodata Top50-75% son: {datos}")
                # Datos estadísticos de rate
                promedio_rate = (datos['RatexHoraReal'][2] + datos['RatexHoraReal'][3] + datos['RatexHoraReal'][4]) / 3 
                desviacion_rate = pd.Series([datos['RatexHoraReal'][2], datos['RatexHoraReal'][3], datos['RatexHoraReal'][4]]).std()
                maximo_rate = max(datos['RatexHoraReal'][2], datos['RatexHoraReal'][3], datos['RatexHoraReal'][4])
                minimo_rate = min(datos['RatexHoraReal'][2], datos['RatexHoraReal'][3], datos['RatexHoraReal'][4])
                
                # Datos estadísticos de pers
                promedio_pers = (datos['NoRecursos'][2] + datos['NoRecursos'][3] + datos['NoRecursos'][4]) / 3 
                desviacion_pers = pd.Series([datos['NoRecursos'][2], datos['NoRecursos'][3], datos['NoRecursos'][4]]).std()
                maximo_pers = max(datos['NoRecursos'][2], datos['NoRecursos'][3], datos['NoRecursos'][4])                
                minimo_pers = min(datos['NoRecursos'][2], datos['NoRecursos'][3], datos['NoRecursos'][4])
            elif cant_datos_total == 5 and tipodata == "Top75-100%":
                # print(f"Los datos dentro de cant_datos_total = 5 y tipodata = 'Top75-100%' son: \n {datos}")
                if tipodata == "Top75-100%":
                    # # print(f"Dentro del tipodata es Top75-100%")
                    datos = diccionario_tipos["Total"]
                    # # print(f"Los datos dentro de tipodata Top75-100% son: {datos}")
                # Datos estadísticos de rate
                promedio_rate = datos['RatexHoraReal'].mean()
                desviacion_rate = 0
                maximo_rate = datos['RatexHoraReal'].max()
                minimo_rate = datos['RatexHoraReal'].min()
                
                # Datos estadísticos de pers
                promedio_pers = datos['NoRecursos'].mean()
                desviacion_pers = 0
                maximo_pers = datos['NoRecursos'].max()                
                minimo_pers = datos['NoRecursos'].min()
            elif cant_datos_total == 6 and tipodata == "Top75-100%":
                # print(f"Datos de {tipodata} para {datos}")
                if tipodata == "Top75-100%":
                    datos = diccionario_tipos["Total"]
                # Datos estadísticos de rate
                promedio_rate = (datos['RatexHoraReal'][0] + datos['RatexHoraReal'][1] + datos['RatexHoraReal'][2] + datos['RatexHoraReal'][3] + datos['RatexHoraReal'][4]) / 5
                desviacion_rate = pd.Series([datos['RatexHoraReal'][0], datos['RatexHoraReal'][1], datos['RatexHoraReal'][2], datos['RatexHoraReal'][3], datos['RatexHoraReal'][4]]).std()
                maximo_rate = max(datos['RatexHoraReal'][0], datos['RatexHoraReal'][1], datos['RatexHoraReal'][2], datos['RatexHoraReal'][3], datos['RatexHoraReal'][4])
                minimo_rate = min(datos['RatexHoraReal'][0], datos['RatexHoraReal'][1], datos['RatexHoraReal'][2], datos['RatexHoraReal'][3], datos['RatexHoraReal'][4])
                
                # Datos estadísticos de pers
                promedio_pers = (datos['NoRecursos'][0] + datos['NoRecursos'][1] + datos['NoRecursos'][2] + datos['NoRecursos'][3] + datos['NoRecursos'][4]) / 5
                desviacion_pers = pd.Series([datos['NoRecursos'][0], datos['NoRecursos'][1], datos['NoRecursos'][2], datos['NoRecursos'][3], datos['NoRecursos'][4]]).std()
                maximo_pers = max(datos['NoRecursos'][0], datos['NoRecursos'][1], datos['NoRecursos'][2], datos['NoRecursos'][3], datos['NoRecursos'][4])                
                minimo_pers = min(datos['NoRecursos'][0], datos['NoRecursos'][1], datos['NoRecursos'][3], datos['NoRecursos'][4])
            elif cant_datos_total == 7:
                # Datos estadísticos de rate
                promedio_rate = datos['RatexHoraReal'].mean()
                desviacion_rate = 0
                maximo_rate = datos['RatexHoraReal'].max()
                minimo_rate = datos['RatexHoraReal'].min()
                
                # Datos estadísticos de pers
                promedio_pers = datos['NoRecursos'].mean()
                desviacion_pers = 0
                maximo_pers = datos['NoRecursos'].max()
                minimo_pers = datos['NoRecursos'].min()
            else:
                # Datos estadísticos de rate
                promedio_rate = datos['RatexHoraReal'].mean()
                desviacion_rate = datos['RatexHoraReal'].std()
                maximo_rate = datos['RatexHoraReal'].max()
                minimo_rate = datos['RatexHoraReal'].min()
                
                # Datos estadísticos de pers
                promedio_pers = datos['NoRecursos'].mean()
                desviacion_pers = datos['NoRecursos'].std()
                maximo_pers = datos['NoRecursos'].max()
                minimo_pers = datos['NoRecursos'].min()
                
            # Validando si es necesario devolver la cantidad de datos            
            if Devolver_Cant_Datos:   
                 return {
                    "Cantidad_Datos": cant_datos,
                    "PromedioRate": promedio_rate,
                    "DesviacionRate": desviacion_rate,
                    "MaximoRate": maximo_rate,
                    "MinimoRate": minimo_rate,
                    "PromedioPers": promedio_pers,
                    "DesviacionPers": desviacion_pers,
                    "MaximoPers": maximo_pers,
                    "MinimoPers": minimo_pers
                    }
            else:
                return {
                    "PromedioRate": promedio_rate,
                    "DesviacionRate": desviacion_rate,
                    "MaximoRate": maximo_rate,
                    "MinimoRate": minimo_rate,
                    "PromedioPers": promedio_pers,
                    "DesviacionPers": desviacion_pers,
                    "MaximoPers": maximo_pers,
                    "MinimoPers": minimo_pers
                }
                    
        # Diccionario de tipos y su variable
        diccionario_tipos = {
            "Total": datos_todo,
            "Top25%": datos_top_25,
            "Top25-50%": datos_top_25_50,
            "Top50-75%": datos_top_50_75,
            "Top75-100%": datos_top_75_100
        }
        
        # Calcular metricas de cada segmento, para que el código funcione de forma correcta, siempre debe iniciarse por el cálculo de metricas de Total
        metricas_total = calcular_metricas(proyecto, OdT, OpCode, True, diccionario_tipos, tipodata="Total")
        metricas_top_25 = calcular_metricas(proyecto, OdT, OpCode, False, diccionario_tipos, tipodata="Top25%")
        metricas_top_25_50 = calcular_metricas(proyecto, OdT, OpCode, False, diccionario_tipos, tipodata="Top25-50%")
        metricas_top_50_75 = calcular_metricas(proyecto, OdT, OpCode, False, diccionario_tipos, tipodata="Top50-75%")
        metricas_top_75_100 = calcular_metricas(proyecto, OdT, OpCode, False, diccionario_tipos, tipodata="Top75-100%")

        # Poblar valores en df_resumen usando .loc[]
        df_resumen.loc[index, 'Cantidad_Datos'] = metricas_total["Cantidad_Datos"]
        df_resumen.loc[index, 'PromedioRateTotal'] = metricas_total["PromedioRate"]
        df_resumen.loc[index, 'DesviacionRateTotal'] = metricas_total["DesviacionRate"]
        df_resumen.loc[index, 'MaximoRateTotal'] = metricas_total["MaximoRate"]
        df_resumen.loc[index, 'MinimoRateTotal'] = metricas_total["MinimoRate"]
        df_resumen.loc[index, 'PromedioPersTotal'] = metricas_total["PromedioPers"]
        df_resumen.loc[index, 'DesviacionPersTotal'] = metricas_total["DesviacionPers"]
        df_resumen.loc[index, 'MaximoPersTotal'] = metricas_total["MaximoPers"]
        df_resumen.loc[index, 'MinimoPersTotal'] = metricas_total["MinimoPers"]

        df_resumen.loc[index, 'PromedioRateTop25'] = metricas_top_25["PromedioRate"]
        df_resumen.loc[index, 'DesviacionRateTop25'] = metricas_top_25["DesviacionRate"]
        df_resumen.loc[index, 'MaximoRateTop25'] = metricas_top_25["MaximoRate"]
        df_resumen.loc[index, 'MinimoRateTop25'] = metricas_top_25["MinimoRate"]
        df_resumen.loc[index, 'PromedioPersTop25'] = metricas_top_25["PromedioPers"]
        df_resumen.loc[index, 'DesviacionPersTop25'] = metricas_top_25["DesviacionPers"]
        df_resumen.loc[index, 'MaximoPersTop25'] = metricas_top_25["MaximoPers"]
        df_resumen.loc[index, 'MinimoPersTop25'] = metricas_top_25["MinimoPers"]

        df_resumen.loc[index, 'PromedioRateTop25-50'] = metricas_top_25_50["PromedioRate"]
        df_resumen.loc[index, 'DesviacionRateTop25-50'] = metricas_top_25_50["DesviacionRate"]
        df_resumen.loc[index, 'MaximoRateTop25-50'] = metricas_top_25_50["MaximoRate"]
        df_resumen.loc[index, 'MinimoRateTop25-50'] = metricas_top_25_50["MinimoRate"]
        df_resumen.loc[index, 'PromedioPersTop25-50'] = metricas_top_25_50["PromedioPers"]
        df_resumen.loc[index, 'DesviacionPersTop25-50'] = metricas_top_25_50["DesviacionPers"]
        df_resumen.loc[index, 'MaximoPersTop25-50'] = metricas_top_25_50["MaximoPers"]
        df_resumen.loc[index, 'MinimoPersTop25-50'] = metricas_top_25_50["MinimoPers"]

        df_resumen.loc[index, 'PromedioRateTop50-75'] = metricas_top_50_75["PromedioRate"]
        df_resumen.loc[index, 'DesviacionRateTop50-75'] = metricas_top_50_75["DesviacionRate"]
        df_resumen.loc[index, 'MaximoRateTop50-75'] = metricas_top_50_75["MaximoRate"]
        df_resumen.loc[index, 'MinimoRateTop50-75'] = metricas_top_50_75["MinimoRate"]
        df_resumen.loc[index, 'PromedioPersTop50-75'] = metricas_top_50_75["PromedioPers"]
        df_resumen.loc[index, 'DesviacionPersTop50-75'] = metricas_top_50_75["DesviacionPers"]
        df_resumen.loc[index, 'MaximoPersTop50-75'] = metricas_top_50_75["MaximoPers"]
        df_resumen.loc[index, 'MinimoPersTop50-75'] = metricas_top_50_75["MinimoPers"]

        df_resumen.loc[index, 'PromedioRateTop75-100'] = metricas_top_75_100["PromedioRate"]        
        df_resumen.loc[index, 'DesviacionRateTop75-100'] = metricas_top_75_100["DesviacionRate"]
        df_resumen.loc[index, 'MaximoRateTop75-100'] = metricas_top_75_100["MaximoRate"]
        df_resumen.loc[index, 'MinimoRateTop75-100'] = metricas_top_75_100["MinimoRate"]
        df_resumen.loc[index, 'PromedioPersTop75-100'] = metricas_top_75_100["PromedioPers"]        
        df_resumen.loc[index, 'DesviacionPersTop75-100'] = metricas_top_75_100["DesviacionPers"]
        df_resumen.loc[index, 'MaximoPersTop75-100'] = metricas_top_75_100["MaximoPers"]
        df_resumen.loc[index, 'MinimoPersTop75-100'] = metricas_top_75_100["MinimoPers"]
        
        
        
        
        # Calculando columna para el total de personas de ADP
        df_resumen.at[index, 'TotalPersonasADP'] = (
            row['GRNPersonas'] +
            row['KVNPersonas'] +
            row['KV2NPersonas'] +
            row['GLNPersonas'] +
            row['GJNPersonas']
        )
        
        minutos_recurso = np.nan  
        # Imprimiendo el total de personas si el proyecto es PS1517
        if proyecto == 'PS1517':
            print(f"En el proyecto: {proyecto}")
            print(f"El row['TotalPersonasADP'] es: {row['TotalPersonasADP']}")
            print(f"El resourceGrpID es: {row['ResourceGrpID']}")
            print(f"row['GRNPersonas'] es: {row['GRNPersonas']}")
            print(f"row['KVNPersonas'] es: {row['KVNPersonas']}")
            print(f"row['KV2NPersonas'] es: {row['KV2NPersonas']}")
            print(f"row['GLNPersonas'] es: {row['GLNPersonas']}")
            print(f"row['GJNPersonas'] es: {row['GJNPersonas']}")
        # Validando si existe información en la columna de personas manual o en la de TotalPersonasADP
        if row['TotalPersonasADP'] == 0 or row['TotalPersonasADP'] == '' or row['TotalPersonasADP'] is None or np.isinf(row['TotalPersonasADP']):
            
            # Validando el ResourceGrpID para determinar el total de personas
            if row['ResourceGrpID'] == 'Ens':  
                # Validando si existe información en las columnas: EnsOPRate EnsOPPers y EnscADPPErs EnscADPRate respectivamente, cuando exista información en ambos pares, dar prioridad a la pareja EnscADPPErs EnscADPRate
                if not(row['EnscADPPErs'] == 0 or row['EnscADPPErs'] == '' or row['EnscADPPErs'] is None or np.isinf(row['EnscADPPErs'])):
                    rate = row['EnscADPRate']
                    total_personas = row['EnscADPPErs']
                    rate_cot = row['EnsSTCotRate']
                    personas_cot = row['EnsSTCotPers']
                    mh_cap = row['CapHrsENSHH']/60
                    
                elif not(row['EnsOPPers'] == 0 or row['EnsOPPers'] == '' or row['EnsOPPers'] is None or np.isinf(row['EnsOPPers'])):
                    rate = row['EnsOPRate']
                    total_personas = row['EnsOPPers']  
                    rate_cot = row['EnsSTCotRate']
                    personas_cot = row['EnsSTCotPers']                              
                    mh_cap = row['CapHrsENSHH']/60   
                else:
                    total_personas = 0
                    rate = 0
                    rate_cot = 0
                    personas_cot = 0
                    mh_cap = 0
            elif row['ResourceGrpID'] == 'AdP-GJ':
                # Validar si realmente existe información para este recurso y si no buscar en otro recurso
                if not(row['GJNPersonas'] == 0 or row['GJNPersonas'] == '' or row['GJNPersonas'] is None or np.isinf(row['GJNPersonas'])):
                    total_personas = row['GJNPersonas']
                    rate = safe_divide(1, row['GJMin'])
                    minutos_recurso = row['GJMin']
                    mh_cap = row['CapHrsGJHH']/60
                    personas_cot = row['PersSTCotADP']
                elif not(row['GLNPersonas'] == 0 or row['GLNPersonas'] == '' or row['GLNPersonas'] is None or np.isinf(row['GLNPersonas'])):
                    total_personas = row['GLNPersonas']
                    rate = safe_divide(1, row['GLMin'])
                    minutos_recurso = row['GLMin']
                    mh_cap = row['CapHrsGLHH']/60
                    personas_cot = row['PersSTCotADP']
                elif not(row['GRNPersonas'] == 0 or row['GRNPersonas'] == '' or row['GRNPersonas'] is None or np.isinf(row['GRNPersonas'])):
                    total_personas = row['GRNPersonas']
                    rate = safe_divide(1, row['GRMin'])
                    minutos_recurso = row['GRMin']
                    mh_cap = row['CapHrsGRHH']/60
                    personas_cot = row['PersSTCotADP']
                elif not(row['KVNPersonas'] == 0 or row['KVNPersonas'] == '' or row['KVNPersonas'] is None or np.isinf(row['KVNPersonas'])):
                    total_personas = row['KVNPersonas']
                    rate = safe_divide(1, row['KVMin'])
                    minutos_recurso = row['KVMin']
                    mh_cap = row['CapHrsKV1HH']/60
                    personas_cot = row['PersSTCotADP']
                elif not(row['KV2NPersonas'] == 0 or row['KV2NPersonas'] == '' or row['KV2NPersonas'] is None or np.isinf(row['KV2NPersonas'])):
                    total_personas = row['KV2NPersonas']
                    rate = safe_divide(1, row['KV2Min'])
                    minutos_recurso = row['KV2Min']
                    mh_cap = row['CapHrsKV2HH']/60
                    personas_cot = row['PersSTCotADP']
                elif not(row['EnsOPRate'] == 0 or row['EnsOPRate'] == '' or row['EnsOPRate'] is None or np.isinf(row['EnsOPRate'])):
                    total_personas = row['EnsOPPers']
                    rate = row['EnsOPRate']
                    minutos_recurso = row['EnsOPPers']
                    rate_cot = row['EnsSTCotRate']
                    personas_cot = row['EnsSTCotPers']  
                    mh_cap = row['CapHrsENSHH']/60
                else:
                    total_personas = 0
                    rate = 0
                    rate_cot = 0
                    minutos_recurso = 0
                    mh_cap = 0
                    personas_cot = 0
                    
            elif row['ResourceGrpID'] == 'AdP-GL':
                # Validar si realmente existe información para este recurso y si no buscar en otro recurso
                if not(row['GLNPersonas'] == 0 or row['GLNPersonas'] == '' or row['GLNPersonas'] is None or np.isinf(row['GLNPersonas'])):
                    total_personas = row['GLNPersonas']
                    rate = safe_divide(1, row['GLMin'])
                    minutos_recurso = row['GLMin']
                    mh_cap = row['CapHrsGLHH']/60
                    personas_cot = row['PersSTCotADP']
                elif not(row['GJNPersonas'] == 0 or row['GJNPersonas'] == '' or row['GJNPersonas'] is None or np.isinf(row['GJNPersonas'])):
                    total_personas = row['GJNPersonas']
                    rate = safe_divide(1, row['GJMin'])
                    minutos_recurso = row['GJMin']
                    mh_cap = row['CapHrsGJHH']/60
                    personas_cot = row['PersSTCotADP']
                elif not(row['GRNPersonas'] == 0 or row['GRNPersonas'] == '' or row['GRNPersonas'] is None or np.isinf(row['GRNPersonas'])):
                    total_personas = row['GRNPersonas']
                    rate = safe_divide(1, row['GRMin'])
                    minutos_recurso = row['GRMin']
                    mh_cap = row['CapHrsGRHH']/60
                    personas_cot = row['PersSTCotADP']  
                elif not(row['KVNPersonas'] == 0 or row['KVNPersonas'] == '' or row['KVNPersonas'] is None or np.isinf(row['KVNPersonas'])):
                    total_personas = row['KVNPersonas']
                    rate = safe_divide(1, row['KVMin'])
                    minutos_recurso = row['KVMin']
                    mh_cap = row['CapHrsKV1HH']/60
                    personas_cot = row['PersSTCotADP']
                elif not(row['KV2NPersonas'] == 0 or row['KV2NPersonas'] == '' or row['KV2NPersonas'] is None or np.isinf(row['KV2NPersonas'])):
                    total_personas = row['KV2NPersonas']
                    rate = safe_divide(1, row['KV2Min'])
                    minutos_recurso = row['KV2Min']
                    mh_cap = row['CapHrsKV2HH']/60
                    personas_cot = row['PersSTCotADP']
                elif not(row['EnsOPRate'] == 0 or row['EnsOPRate'] == '' or row['EnsOPRate'] is None or np.isinf(row['EnsOPRate'])):
                    total_personas = row['EnsOPPers']
                    rate = row['EnsOPRate'] 
                    minutos_recurso = row['EnsOPPers']
                    rate_cot = row['EnsSTCotRate']
                    personas_cot = row['EnsSTCotPers']  
                    mh_cap = row['CapHrsENSHH']/60
                else:
                    total_personas = 0
                    rate = 0
                    minutos_recurso = 0
                    rate_cot = 0
                    personas_cot = 0
                    mh_cap = 0
            elif row['ResourceGrpID'] == 'AdP-GR':
                # Validar si realmente existe información para este recurso y si no buscar en otro recurso
                if not(row['GRNPersonas'] == 0 or row['GRNPersonas'] == '' or row['GRNPersonas'] is None or np.isinf(row['GRNPersonas'])):
                    total_personas = row['GRNPersonas']
                    rate = safe_divide(1, row['GRMin'])
                    minutos_recurso = row['GRMin']
                    mh_cap = row['CapHrsGRHH']/60
                    personas_cot = row['PersSTCotADP']
                elif not(row['KVNPersonas'] == 0 or row['KVNPersonas'] == '' or row['KVNPersonas'] is None or np.isinf(row['KVNPersonas'])):
                    total_personas = row['KVNPersonas']
                    rate = safe_divide(1, row['KVMin'])
                    minutos_recurso = row['KVMin']             
                    mh_cap = row['CapHrsKV1HH']/60  
                    personas_cot = row['PersSTCotADP']
                elif not(row['KV2NPersonas'] == 0 or row['KV2NPersonas'] == '' or row['KV2NPersonas'] is None or np.isinf(row['KV2NPersonas'])):
                    total_personas = row['KV2NPersonas']
                    rate = safe_divide(1, row['KV2Min'])
                    minutos_recurso = row['KV2Min']
                    mh_cap = row['CapHrsKV2HH']/60
                    personas_cot = row['PersSTCotADP']
                elif not(row['GLNPersonas'] == 0 or row['GLNPersonas'] == '' or row['GLNPersonas'] is None or np.isinf(row['GLNPersonas'])):
                    total_personas = row['GLNPersonas']
                    rate = safe_divide(1, row['GLMin'])
                    minutos_recurso = row['GLMin']
                    mh_cap = row['CapHrsGLHH']/60
                    personas_cot = row['PersSTCotADP']
                elif not(row['GJNPersonas'] == 0 or row['GJNPersonas'] == '' or row['GJNPersonas'] is None or np.isinf(row['GJNPersonas'])):
                    total_personas = row['GJNPersonas']
                    rate = safe_divide(1, row['GJMin'])
                    minutos_recurso = row['GJMin']
                    mh_cap = row['CapHrsGJHH']/60
                    personas_cot = row['PersSTCotADP']
                elif not(row['EnsOPRate'] == 0 or row['EnsOPRate'] == '' or row['EnsOPRate'] is None or np.isinf(row['EnsOPRate'])):
                    total_personas = row['EnsOPPers']
                    rate = row['EnsOPRate']
                    minutos_recurso = row['EnsOPPers']
                    rate_cot = row['EnsSTCotRate']
                    personas_cot = row['EnsSTCotPers']  
                    mh_cap = row['CapHrsENSHH']/60
                else:
                    total_personas = 0
                    rate = 0
                    minutos_recurso = 0
                    rate_cot = 0
                    personas_cot = 0
                    mh_cap = 0
            elif row['ResourceGrpID'] == 'AdP-KV':
                # validar si es KV1 o KV2
                if Maquina == 'KV01':
                    
                    if not(row['KVNPersonas'] == 0 or row['KVNPersonas'] == '' or row['KVNPersonas'] is None or np.isinf(row['KVNPersonas'])):
                        total_personas = row['KVNPersonas'] 
                        rate = safe_divide(1, row['KVMin'])
                        minutos_recurso = row['KVMin']
                        mh_cap = row['CapHrsKV1HH']/60
                        personas_cot = row['PersSTCotADP']
                    elif not(row['KV2NPersonas'] == 0 or row['KV2NPersonas'] == '' or row['KV2NPersonas'] is None or np.isinf(row['KV2NPersonas'])):
                        total_personas = row['KV2NPersonas']
                        rate = safe_divide(1, row['KV2Min'])
                        minutos_recurso = row['KV2Min']
                        mh_cap = row['CapHrsKV2HH']/60
                        personas_cot = row['PersSTCotADP']
                    elif not(row['EnsOPRate'] == 0 or row['EnsOPRate'] == '' or row['EnsOPRate'] is None or np.isinf(row['EnsOPRate'])):
                        total_personas = row['EnsOPPers']
                        rate = row['EnsOPRate']
                        minutos_recurso = row['EnsOPPers']
                        rate_cot = row['EnsSTCotRate']
                        personas_cot = row['EnsSTCotPers']  
                        mh_cap = row['CapHrsENSHH']/60
                    else:
                        total_personas = 0
                        rate = 0
                        minutos_recurso = 0
                        rate_cot = 0
                        personas_cot = 0
                        mh_cap = 0
                elif Maquina == 'KV02':
                    if not(row['KV2NPersonas'] == 0 or row['KV2NPersonas'] == '' or row['KV2NPersonas'] is None or np.isinf(row['KV2NPersonas'])):
                        total_personas = row['KV2NPersonas']
                        rate = safe_divide(1, row['KV2Min'])
                        minutos_recurso = row['KV2Min']
                        mh_cap = row['CapHrsKV2HH']/60
                        personas_cot = row['PersSTCotADP']
                    elif not(row['KVNPersonas'] == 0 or row['KVNPersonas'] == '' or row['KVNPersonas'] is None or np.isinf(row['KVNPersonas'])):
                        total_personas = row['KVNPersonas'] 
                        rate = safe_divide(1, row['KVMin'])
                        minutos_recurso = row['KVMin']
                        mh_cap = row['CapHrsKV1HH']/60
                        personas_cot = row['PersSTCotADP']
                    elif not(row['EnsOPRate'] == 0 or row['EnsOPRate'] == '' or row['EnsOPRate'] is None or np.isinf(row['EnsOPRate'])):
                        total_personas = row['EnsOPPers']
                        rate = row['EnsOPRate']
                        minutos_recurso = row['EnsOPPers']
                        rate_cot = row['EnsSTCotRate']
                        personas_cot = row['EnsSTCotPers']  
                        mh_cap = row['CapHrsENSHH']/60
                    else:
                        total_personas = 0
                        rate = 0
                        minutos_recurso = 0
                        rate_cot = 0
                        personas_cot = 0
                        mh_cap = 0
                else:
                    # validar en que columna se tienen capturados minutos de recurso
                    if not(row['KVMin'] == 0 or row['KVMin'] == '' or row['KVMin'] is None or np.isinf(row['KVMin'])):
                        total_personas = row['KVNPersonas'] 
                        rate = safe_divide(1, row['KVMin'])
                        minutos_recurso = row['KVMin']
                        mh_cap = row['CapHrsKV1HH']/60
                        personas_cot = row['PersSTCotADP']
                    elif not(row['KV2Min'] == 0 or row['KV2Min'] == '' or row['KV2Min'] is None or np.isinf(row['KV2Min'])):
                        total_personas = row['KV2NPersonas'] 
                        rate = safe_divide(1, row['KV2Min'])
                        minutos_recurso = row['KV2Min']
                        mh_cap = row['CapHrsKV2HH']/60
                        personas_cot = row['PersSTCotADP']
                    elif not(row['GLMin'] == 0 or row['GLMin'] == '' or row['GLMin'] is None or np.isinf(row['GLMin'])):
                        total_personas = row['GLNPersonas'] 
                        rate = safe_divide(1, row['GLMin'])
                        minutos_recurso = row['GLMin']
                        mh_cap = row['CapHrsGLHH']/60
                        personas_cot = row['PersSTCotADP']
                    elif not(row['GJMin'] == 0 or row['GJMin'] == '' or row['GJMin'] is None or np.isinf(row['GJMin'])):
                        total_personas = row['GJNPersonas'] 
                        rate = safe_divide(1, row['GJMin'])
                        minutos_recurso = row['GJMin']
                        mh_cap = row['CapHrsGJHH']/60
                        personas_cot = row['PersSTCotADP']
                    elif not(row['GRMin'] == 0 or row['GRMin'] == '' or row['GRMin'] is None or np.isinf(row['GRMin'])):
                        total_personas = row['GRNPersonas'] 
                        rate = safe_divide(1, row['GRMin'])
                        minutos_recurso = row['GRMin']
                        mh_cap = row['CapHrsGRHH']/60
                        personas_cot = row['PersSTCotADP']
                    elif not(row['EnsOPRate'] == 0 or row['EnsOPRate'] == '' or row['EnsOPRate'] is None or np.isinf(row['EnsOPRate'])):
                        total_personas = row['EnsOPPers']
                        rate = row['EnsOPRate']
                        minutos_recurso = row['EnsOPPers']
                        rate_cot = row['EnsSTCotRate']
                        personas_cot = row['EnsSTCotPers']  
                        mh_cap = row['CapHrsENSHH']/60
                    else:
                        total_personas = 0
                        rate = 0
                        minutos_recurso = 0     
                        rate_cot = 0
                        personas_cot = 0
                        mh_cap = 0
            else:
                total_personas = 0
                rate = 0
                minutos_recurso = 0
                rate_cot = 0
                personas_cot = 0
                mh_cap = 0
            # Si el proyecto es ADM533 entonces imprimir 
            # if proyecto == 'ADM533':
            #     print(f"Estoy en el if")
            #     print(f"El proyecto es: {proyecto}")
            #     print(f"La OdT es: {OdT}")
            #     print(f"La cantidad de datos total es: {cant_datos_total}")
            #     print(f"El total de personas es: {total_personas}")
            #     print(f"El rate es: {rate}")
            #     print(f"El minutos de recurso es: {minutos_recurso}")
        else:
            # Validar el grupo de recursos y asignar el valor correspondiente a total_personas
            if row['ResourceGrpID'] == 'Ens':
                # Validando si existe información en las columnas: EnsOPRate EnsOPPers y EnscADPPErs EnscADPRate respectivamente, cuando exista información en ambos pares, dar prioridad a la pareja EnscADPPErs EnscADPRate
                if not(row['EnscADPPErs'] == 0 or row['EnscADPPErs'] == '' or row['EnscADPPErs'] is None or pd.isna(row['EnscADPPErs'])):
                    rate = row['EnscADPRate']
                    total_personas = row['EnscADPPErs']
                    rate_cot = row['EnsSTCotRate']
                    personas_cot = row['EnsSTCotPers']
                    mh_cap = row['CapHrsENSHH']/60
                    
                elif not(row['EnsOPRate'] == 0 or row['EnsOPRate'] == '' or row['EnsOPRate'] is None or pd.isna(row['EnsOPRate'])):
                    rate = row['EnsOPRate']
                    total_personas = row['EnsOPPers']
                    rate_cot = row['EnsSTCotRate']
                    personas_cot = row['EnsSTCotPers']  
                    mh_cap = row['CapHrsENSHH']/60
                    
                else:
                    total_personas = 0
                    rate = 0
                    rate_cot = 0
                    personas_cot = 0
                    mh_cap = 0
            elif row['ResourceGrpID'] == 'AdP-GJ':
                # Si el proyecto es ADM533 entonces imprimir
                # if proyecto == 'ADM533':
                #     print(f"Estoy en el if dentro de GJ")
                #     print(f"El proyecto es: {proyecto}")
                #     print(f"La OdT es: {OdT}")
                #     print(f"La cantidad de datos total es: {cant_datos_total}")
                #     print(f"El total de personas es: {total_personas}")
                #     print(f"El rate es: {rate}")
                #     print(f"El minutos de recurso es: {minutos_recurso}")
                # Validar si realmente existe información para este recurso y si no buscar en otro recurso
                if not (row['GJNPersonas'] == 0 or row['GJNPersonas'] == '' or row['GJNPersonas'] is None or pd.isna(row['GJNPersonas'])):
                    total_personas = row['GJNPersonas']
                    rate = safe_divide(1, row['GJMin'])
                    minutos_recurso = row['GJMin']
                    mh_cap = row['CapHrsGJHH']/60
                    personas_cot = row['PersSTCotADP']
                    # if proyecto == 'ADM533':
                    #     print(f"Estoy en el if dentro de GJ donde ocurre el error")
                    #     print(f"El rate es: {rate}")
                    #     print(f"La evaluiación de pd.isna(row['GJNPersonas']) es: {pd.isna(row['GJNPersonas'])}")
                    #     print(f"El minutos de recurso es: {minutos_recurso} y su tipo es: {type(minutos_recurso)}")
                    #     print(f"El total de personas es: {total_personas} y su tipo es: {type(total_personas)}")
                elif not (row['GLNPersonas'] == 0 or row['GLNPersonas'] == '' or row['GLNPersonas'] is None or pd.isna(row['GLNPersonas'])):
                    total_personas = row['GLNPersonas']
                    rate = safe_divide(1, row['GLMin'])
                    minutos_recurso = row['GLMin']
                    mh_cap = row['CapHrsGLHH']/60
                    personas_cot = row['PersSTCotADP']
                    if proyecto == 'ADM533':
                        print(f"Estoy en el if dentro de GL")
                elif not (row['GRNPersonas'] == 0 or row['GRNPersonas'] == '' or row['GRNPersonas'] is None or pd.isna(row['GRNPersonas'])):
                    total_personas = row['GRNPersonas']
                    rate = safe_divide(1, row['GRMin'])
                    minutos_recurso = row['GRMin']
                    mh_cap = row['CapHrsGRHH']/60
                    personas_cot = row['PersSTCotADP']
                    if proyecto == 'ADM533':
                        print(f"Estoy en el if dentro de GR")
                elif not (row['KVNPersonas'] == 0 or row['KVNPersonas'] == '' or row['KVNPersonas'] is None or pd.isna(row['KVNPersonas'])):
                    total_personas = row['KVNPersonas']
                    rate = safe_divide(1, row['KVMin'])
                    minutos_recurso = row['KVMin']
                    mh_cap = row['CapHrsKV1HH']/60
                    personas_cot = row['PersSTCotADP']
                elif not (row['KV2NPersonas'] == 0 or row['KV2NPersonas'] == '' or row['KV2NPersonas'] is None or pd.isna(row['KV2NPersonas'])):    
                    total_personas = row['KV2NPersonas']
                    rate = safe_divide(1, row['KV2Min'])
                    minutos_recurso = row['KV2Min']
                    mh_cap = row['CapHrsKV2HH']/60
                    personas_cot = row['PersSTCotADP']
                elif not (row['EnsOPRate'] == 0 or row['EnsOPRate'] == '' or row['EnsOPRate'] is None or pd.isna(row['EnsOPRate'])):        
                    total_personas = row['EnsOPPers']
                    rate = row['EnsOPRate']
                    minutos_recurso = row['EnsOPPers']
                    rate_cot = row['EnsSTCotRate']
                    personas_cot = row['EnsSTCotPers']  
                    mh_cap = row['CapHrsENSHH']/60
                else:
                    total_personas = 0
                    rate = 0
                    minutos_recurso = 0
                    rate_cot = 0
                    personas_cot = 0
                    mh_cap = 0
            
            elif row['ResourceGrpID'] == 'AdP-GL':
                # Validar si realmente existe información para este recurso y si no buscar en otro recurso
                if not(row['GLNPersonas'] == 0 or row['GLNPersonas'] == '' or row['GLNPersonas'] is None or pd.isna(row['GLNPersonas'])):   
                    total_personas = row['GLNPersonas']
                    rate = safe_divide(1, row['GLMin'])
                    minutos_recurso = row['GLMin']
                    mh_cap = row['CapHrsGLHH']/60
                    personas_cot = row['PersSTCotADP']
                elif not(row['GJNPersonas'] == 0 or row['GJNPersonas'] == '' or row['GJNPersonas'] is None or pd.isna(row['GJNPersonas'])): 
                    total_personas = row['GJNPersonas']
                    rate = safe_divide(1, row['GJMin'])
                    minutos_recurso = row['GJMin']
                    mh_cap = row['CapHrsGJHH']/60
                    personas_cot = row['PersSTCotADP']
                elif not(row['GRNPersonas'] == 0 or row['GRNPersonas'] == '' or row['GRNPersonas'] is None or pd.isna(row['GRNPersonas'])): 
                    total_personas = row['GRNPersonas']
                    rate = safe_divide(1, row['GRMin'])
                    minutos_recurso = row['GRMin']
                    mh_cap = row['CapHrsGRHH']/60
                    personas_cot = row['PersSTCotADP']
                elif not(row['KVNPersonas'] == 0 or row['KVNPersonas'] == '' or row['KVNPersonas'] is None or pd.isna(row['KVNPersonas'])): 
                    total_personas = row['KVNPersonas']
                    rate = safe_divide(1, row['KVMin'])
                    minutos_recurso = row['KVMin']
                    mh_cap = row['CapHrsKV1HH']/60
                    personas_cot = row['PersSTCotADP']
                elif not(row['KV2NPersonas'] == 0 or row['KV2NPersonas'] == '' or row['KV2NPersonas'] is None or pd.isna(row['KV2NPersonas'])): 
                    total_personas = row['KV2NPersonas']
                    rate = safe_divide(1, row['KV2Min'])
                    minutos_recurso = row['KV2Min']
                    mh_cap = row['CapHrsKV2HH']/60
                    personas_cot = row['PersSTCotADP']
                elif not(row['EnsOPRate'] == 0 or row['EnsOPRate'] == '' or row['EnsOPRate'] is None or pd.isna(row['EnsOPRate'])):     
                    total_personas = row['EnsOPPers']
                    rate = row['EnsOPRate']
                    minutos_recurso = row['EnsOPPers']
                    rate_cot = row['EnsSTCotRate']
                    personas_cot = row['EnsSTCotPers']  
                    mh_cap = row['CapHrsENSHH']/60
                else:
                    total_personas = 0
                    rate = 0
                    minutos_recurso = 0
                    rate_cot = 0
                    personas_cot = 0
                    mh_cap = 0
            elif row['ResourceGrpID'] == 'AdP-GR':
                # Validar si realmente existe información para este recurso y si no buscar en otro recurso  
                if not(row['GRNPersonas'] == 0 or row['GRNPersonas'] == '' or row['GRNPersonas'] is None or pd.isna(row['GRNPersonas'])):   
                    total_personas = row['GRNPersonas']
                    rate = safe_divide(1, row['GRMin'])
                    minutos_recurso = row['GRMin']
                    mh_cap = row['CapHrsGRHH']/60
                    personas_cot = row['PersSTCotADP']
                elif not(row['KVNPersonas'] == 0 or row['KVNPersonas'] == '' or row['KVNPersonas'] is None or pd.isna(row['KVNPersonas'])):    
                    total_personas = row['KVNPersonas']
                    rate = safe_divide(1, row['KVMin'])
                    minutos_recurso = row['KVMin']
                    mh_cap = row['CapHrsKV1HH']/60
                    personas_cot = row['PersSTCotADP']
                elif not(row['KV2NPersonas'] == 0 or row['KV2NPersonas'] == '' or row['KV2NPersonas'] is None or pd.isna(row['KV2NPersonas'])):  
                    total_personas = row['KV2NPersonas']
                    rate = safe_divide(1, row['KV2Min'])
                    minutos_recurso = row['KV2Min']
                    mh_cap = row['CapHrsKV2HH']/60
                    personas_cot = row['PersSTCotADP']
                elif not(row['GLNPersonas'] == 0 or row['GLNPersonas'] == '' or row['GLNPersonas'] is None or pd.isna(row['GLNPersonas'])): 
                    total_personas = row['GLNPersonas']
                    rate = safe_divide(1, row['GLMin'])
                    minutos_recurso = row['GLMin']
                    mh_cap = row['CapHrsGLHH']/60
                    personas_cot = row['PersSTCotADP']
                elif not(row['GJNPersonas'] == 0 or row['GJNPersonas'] == '' or row['GJNPersonas'] is None or pd.isna(row['GJNPersonas'])):     
                    total_personas = row['GJNPersonas']
                    rate = safe_divide(1, row['GJMin'])
                    minutos_recurso = row['GJMin']
                    mh_cap = row['CapHrsGJHH']/60
                    personas_cot = row['PersSTCotADP']
                elif not(row['EnsOPRate'] == 0 or row['EnsOPRate'] == '' or row['EnsOPRate'] is None or pd.isna(row['EnsOPRate'])):
                    total_personas = row['EnsOPPers']
                    rate = row['EnsOPRate']
                    minutos_recurso = row['EnsOPPers']
                    rate_cot = row['EnsSTCotRate']
                    personas_cot = row['EnsSTCotPers']  
                    mh_cap = row['CapHrsENSHH']/60
                else:
                    total_personas = 0
                    rate = 0    
                    minutos_recurso = 0
                    rate_cot = 0
                    personas_cot = 0
                    mh_cap = 0
            elif row['ResourceGrpID'] == 'AdP-KV':
                
                if proyecto == 'PS1517':
                    print(f"Estoy en el if KV y la maquina es: {Maquina}")
                
                 # validar si es KV1 o KV2
                if Maquina == 'KV01':
                    
                    if not(row['KVNPersonas'] == 0 or row['KVNPersonas'] == '' or row['KVNPersonas'] is None or np.isinf(row['KVNPersonas'])):
                        total_personas = row['KVNPersonas'] 
                        rate = safe_divide(1, row['KVMin'])
                        minutos_recurso = row['KVMin']
                        mh_cap = row['CapHrsKV1HH']/60
                        personas_cot = row['PersSTCotADP']
                    elif not(row['KV2NPersonas'] == 0 or row['KV2NPersonas'] == '' or row['KV2NPersonas'] is None or np.isinf(row['KV2NPersonas'])):
                        total_personas = row['KV2NPersonas']
                        rate = safe_divide(1, row['KV2Min'])
                        minutos_recurso = row['KV2Min']
                        mh_cap = row['CapHrsKV2HH']/60
                        personas_cot = row['PersSTCotADP']
                    elif not(row['EnsOPRate'] == 0 or row['EnsOPRate'] == '' or row['EnsOPRate'] is None or np.isinf(row['EnsOPRate'])):
                        total_personas = row['EnsOPPers']
                        rate = row['EnsOPRate']
                        minutos_recurso = row['EnsOPPers']
                        rate_cot = row['EnsSTCotRate']
                        personas_cot = row['EnsSTCotPers']  
                        mh_cap = row['CapHrsENSHH']/60
                    else:
                        total_personas = 0
                        rate = 0
                        minutos_recurso = 0
                        rate_cot = 0
                        personas_cot = 0
                        mh_cap = 0
                    # Si el proyecto es PS1517 entonces imprimir
                    if proyecto == 'PS1517':
                        print(f"Estoy en KV1")
                        print(f"El proyecto es: {proyecto}")
                        print(f"La OdT es: {OdT}")
                        print(f"La cantidad de datos total es: {cant_datos_total}")
                        print(f"El total de personas es: {total_personas}")
                        print(f"El rate es: {rate}")
                        print(f"El minutos de recurso es: {minutos_recurso}")
                elif Maquina == 'KV02':
                    if not(row['KV2NPersonas'] == 0 or row['KV2NPersonas'] == '' or row['KV2NPersonas'] is None or np.isinf(row['KV2NPersonas'])):
                        total_personas = row['KV2NPersonas']
                        rate = safe_divide(1, row['KV2Min'])
                        minutos_recurso = row['KV2Min']
                        mh_cap = row['CapHrsKV2HH']/60
                        personas_cot = row['PersSTCotADP']  
                    elif not(row['KVNPersonas'] == 0 or row['KVNPersonas'] == '' or row['KVNPersonas'] is None or np.isinf(row['KVNPersonas'])):
                        total_personas = row['KVNPersonas'] 
                        rate = safe_divide(1, row['KVMin'])
                        minutos_recurso = row['KVMin']
                        mh_cap = row['CapHrsKV1HH']/60
                        personas_cot = row['PersSTCotADP']
                    elif not(row['EnsOPRate'] == 0 or row['EnsOPRate'] == '' or row['EnsOPRate'] is None or np.isinf(row['EnsOPRate'])):
                        total_personas = row['EnsOPPers']
                        rate = row['EnsOPRate']
                        minutos_recurso = row['EnsOPPers']
                        rate_cot = row['EnsSTCotRate']
                        personas_cot = row['EnsSTCotPers']  
                        mh_cap = row['CapHrsENSHH']/60
                    else:
                        total_personas = 0
                        rate = 0
                        minutos_recurso = 0 
                        rate_cot = 0
                        personas_cot = 0
                        mh_cap = 0
                    # Si el proyecto es PS1517 entonces imprimir
                    if proyecto == 'PS1517':
                        print(f"Estoy en KV2")
                        print(f"El proyecto es: {proyecto}")
                        print(f"La OdT es: {OdT}")
                        print(f"La cantidad de datos total es: {cant_datos_total}")
                        print(f"El total de personas es: {total_personas}")
                        print(f"El rate es: {rate}")
                        print(f"El minutos de recurso es: {minutos_recurso}")
                else:
                    # validar en que columna se tienen capturados minutos de recurso
                    if not(row['KVMin'] == 0 or row['KVMin'] == '' or row['KVMin'] is None or pd.isna(row['KVMin'])):
                        total_personas = row['KVNPersonas'] 
                        rate = safe_divide(1, row['KVMin'])
                        minutos_recurso = row['KVMin']
                        mh_cap = row['CapHrsKV1HH']/60
                        personas_cot = row['PersSTCotADP']
                    elif not(row['KV2Min'] == 0 or row['KV2Min'] == '' or row['KV2Min'] is None or pd.isna(row['KV2Min'])): 
                        total_personas = row['KV2NPersonas'] 
                        rate = safe_divide(1, row['KV2Min'])
                        minutos_recurso = row['KV2Min']
                        mh_cap = row['CapHrsKV2HH']/60
                        personas_cot = row['PersSTCotADP']
                    elif not(row['GLMin'] == 0 or row['GLMin'] == '' or row['GLMin'] is None or pd.isna(row['GLMin'])): 
                        total_personas = row['GLNPersonas'] 
                        rate = safe_divide(1, row['GLMin'])
                        minutos_recurso = row['GLMin']
                        mh_cap = row['CapHrsGLHH']/60
                        personas_cot = row['PersSTCotADP']
                    elif not(row['GJMin'] == 0 or row['GJMin'] == '' or row['GJMin'] is None or pd.isna(row['GJMin'])): 
                        total_personas = row['GJNPersonas'] 
                        rate = safe_divide(1, row['GJMin'])
                        minutos_recurso = row['GJMin']
                        mh_cap = row['CapHrsGJHH']/60
                        personas_cot = row['PersSTCotADP']
                    elif not(row['GRMin'] == 0 or row['GRMin'] == '' or row['GRMin'] is None or pd.isna(row['GRMin'])): 
                        total_personas = row['GRNPersonas'] 
                        rate = safe_divide(1, row['GRMin'])
                        minutos_recurso = row['GRMin']
                        mh_cap = row['CapHrsGRHH']/60
                        personas_cot = row['PersSTCotADP']
                    elif not(row['EnsOPRate'] == 0 or row['EnsOPRate'] == '' or row['EnsOPRate'] is None or pd.isna(row['EnsOPRate'])):     
                        total_personas = row['EnsOPPers']
                        rate = row['EnsOPRate'] 
                        minutos_recurso = row['EnsOPPers']
                        rate_cot = row['EnsSTCotRate']
                        personas_cot = row['EnsSTCotPers']  
                        mh_cap = row['CapHrsENSHH']/60
                    else:
                        total_personas = 0
                        rate = 0
                        minutos_recurso = 0
                        rate_cot = 0
                        personas_cot = 0
                        mh_cap = 0
            else:
                total_personas = 0
                rate = 0
                minutos_recurso = 0
                rate_cot = 0
                personas_cot = 0
                mh_cap = 0
            # print(f"El total de personas es: {total_personas}")
            # print(f"El 
                
            # Si el proyecto es ADM533 entonces imprimir 
            if proyecto == 'PS1517':
                print(f"El proyecto es: {proyecto}")
                print(f"row['ResourceGrpID'] es: {row['ResourceGrpID']}")
                print(f"La OdT es: {OdT}")
                print(f"La cantidad de datos total es: {cant_datos_total}")
                print(f"El total de personas es: {total_personas}")
                print(f"El rate es: {rate}")
                print(f"El minutos de recurso es: {minutos_recurso}")
                
        df_resumen.at[index, 'RateST_X_PT'] = round(rate, 2)
        df_resumen.at[index, 'TotalPersonasST'] = total_personas
        df_resumen.at[index, 'MinutosST'] = minutos_recurso
        df_resumen.at[index,'Rate_Cot'] = rate_cot
        df_resumen.at[index, 'Personas_Cot'] = personas_cot
        df_resumen.at[index, 'MH_Cot'] = mh_cap
        df_resumen.at[index, 'HC_Cot'] = df_resumen.at[index, 'CapHrsENSHC']
        # Sustituyendo el valor de RateST_X_PT por 0 cuando la columna OprSeq_Count sea 0 o vacia o NaN
        # df_resumen.at[index, 'RateST_X_PT'] = 0
        # # Sustituyendo el valor de RateST_X_PT por 0 cuando la columna OprSeq_Count sea 0 o vacia o NaN
        # df_resumen.at[index, 'RateST_X_PT'] = 0
        # Sustituyendo el valor de RateST_X_PT por 0 cuando la columna OprSeq_Count
        # Calculando los minutos hombre considerando el rate de ST
        df_resumen.at[index, 'MH_ST_Balanceo_X_PT'] = safe_divide(total_personas*60,rate)
        
        
        # row['MH_ST_Balanceo_X_PT'] = safe_divide(total_personas*60,rate)
        
    # Sustituyendo el valor de RateST_X_PT por 0 cuando la columna OprSeq_Count sea 0 o vacia o NaN
    df_resumen.loc[(df_resumen['OprSeq_Count'] == 0) | (df_resumen['OprSeq_Count'].isna()), 'RateST_X_PT'] = 0
    # Sustituyendo TotalPersonasST por 0 cuando la columna OprSeq_Count sea 0 o vacia o NaN
    df_resumen.loc[(df_resumen['OprSeq_Count'] == 0) | (df_resumen['OprSeq_Count'].isna()), 'TotalPersonasST'] = 0
    # Sustituyendo MH_Cot por 0 cuando la columna OprSeq_Count sea 0 o vacia o NaN
    df_resumen.loc[(df_resumen['OprSeq_Count'] == 0) | (df_resumen['OprSeq_Count'].isna()), 'MH_Cot'] = 0
    # Sustituyendo HC_Cot por 0 cuando la columna OprSeq_Count sea 0 o vacia o NaN
    df_resumen.loc[(df_resumen['OprSeq_Count'] == 0) | (df_resumen['OprSeq_Count'].isna()), 'HC_Cot'] = 0
    # Sustituyendo Rate_Cot por 0 cuando la columna OprSeq_Count sea 0 o vacia o NaN
    df_resumen.loc[(df_resumen['OprSeq_Count'] == 0) | (df_resumen['OprSeq_Count'].isna()), 'Rate_Cot'] = 0
    # Sustituyendo Personas_Cot por 0 cuando la columna OprSeq_Count sea 0 o vacia o NaN
    df_resumen.loc[(df_resumen['OprSeq_Count'] == 0) | (df_resumen['OprSeq_Count'].isna()), 'Personas_Cot'] = 0
    # Sustituyendo EnsReqRate por 0 cuando la columna OprSeq_Count sea 0 o vacia o NaN
    df_resumen.loc[(df_resumen['OprSeq_Count'] == 0) | (df_resumen['OprSeq_Count'].isna()), 'EnsReqRate'] = 0
    # Sustituyendo EnsReqPersonas por 0 cuando la columna OprSeq_Count sea 0 o vacia o NaN
    df_resumen.loc[(df_resumen['OprSeq_Count'] == 0) | (df_resumen['OprSeq_Count'].isna()), 'EnsReqPersonas'] = 0
    # Sustituyendo EstProdHours por 0 cuando la columna OprSeq_Count sea 0 o vacia o NaN
    df_resumen.loc[(df_resumen['OprSeq_Count'] == 0) | (df_resumen['OprSeq_Count'].isna()), 'EstProdHours'] = 0
    # Sustituyendo PersonasOdT por 0 cuando la columna OprSeq_Count sea 0 o vacia o NaN
    df_resumen.loc[(df_resumen['OprSeq_Count'] == 0) | (df_resumen['OprSeq_Count'].isna()), 'PersonasOdT'] = 0
    # Sustituyendo ProdStandard por 0 cuando la columna OprSeq_Count sea 0 o vacia o NaN
    df_resumen.loc[(df_resumen['OprSeq_Count'] == 0) | (df_resumen['OprSeq_Count'].isna()), 'ProdStandard'] = 0
    # Sustituyendo MH_ST_Balanceo_X_OP por 0 cuando la columna OprSeq_Count sea 0 o vacia o NaN
    df_resumen.loc[(df_resumen['OprSeq_Count'] == 0) | (df_resumen['OprSeq_Count'].isna()), 'MH_ST_Balanceo_X_OP'] = 0

    # Exportando df_resumen a CSV
    df_resumen.to_csv('resumen_gap_ult.csv', index=False)
    
    # Dividiendo la columna de RateST_X_PT y MH_ST_Balanceo_X_PT por el QtyPer
    df_resumen['RateST_X_OP'] = round(df_resumen['RateST_X_PT'] * df_resumen['QtyPer'],2)
    df_resumen['MH_ST_Balanceo_X_OP'] = round(df_resumen['MH_ST_Balanceo_X_PT'] / df_resumen['QtyPer'],2)

        
    # Calculando el promedio de las 3 columnas PromedioRateTop25, PromedioRateTop25-50 y PromedioRateTop50-75
    promedio_rate_top_25_50_75 = round((df_resumen['PromedioRateTop25'] + df_resumen['PromedioRateTop25-50'] + df_resumen['PromedioRateTop50-75']) / 3, 0)
    df_resumen['MejorRate'] = promedio_rate_top_25_50_75
    # Calculando el promedio de las 3 columnas PromedioPersTop25, PromedioPersTop25-50 y PromedioPersTop50-75
    promedio_pers_top_25_50_75 = round((df_resumen['PromedioPersTop25'] + df_resumen['PromedioPersTop25-50'] + df_resumen['PromedioPersTop50-75']) / 3, 0)
    df_resumen['MejorPers'] = promedio_pers_top_25_50_75
    
    
            
    # Filtrando el dataframe para el proyecto e 'ADM533' imprimir los datos y como es que se calculo su total_personas y su rate
    df_resumen_ej = df_resumen[(df_resumen['ProjectID'] == 'ADM533')]
    print(f"El df_resumen es: {df_resumen_ej}")
    print(f"El total de personas es: {total_personas} y el rate es: {rate}")
    #print(f"El calculo para la columna de total de personas de ADP es: {df_resumen_ej['TotalPersonasADP']}")
    print(f"El calculo para la columna de rate es: {df_resumen_ej['EnsOPRate']}")
    print(f"El calculo para la columna de personas es: {df_resumen_ej['EnsOPPers']}")
    print(f"Las personas con ADP son: {df_resumen_ej['EnscADPPErs']}")
    print(f"Las personas con GRN son: {df_resumen_ej['GRNPersonas']}")
    print(f"Las personas con KVN son: {df_resumen_ej['KVNPersonas']}")
    print(f"Las personas con KV2 son: {df_resumen_ej['KV2NPersonas']}")
    print(f"Las personas con GLN son: {df_resumen_ej['GLNPersonas']}")
    print(f"Las personas con GJN son: {df_resumen_ej['GJNPersonas']}")
    print(f"El rate con GRN es: {df_resumen_ej['GRMin']}")
    print(f"El rate con KVN es: {df_resumen_ej['KVMin']}")
    print(f"El rate con KV2 es: {df_resumen_ej['KV2Min']}")
    print(f"El rate con GLN es: {df_resumen_ej['GLMin']}")
    print(f"El rate con GJN es: {df_resumen_ej['GJMin']}")
        
   
    # Calculando los minutos hombre del total de los datos para los mejores rates
    df_resumen['MH_MejorRate'] = round(((df_resumen['MejorPers'])*60) / df_resumen['MejorRate'],2)
    # Calculando los minutos hombre del total de los datos
    df_resumen['MH_Ejecutados'] = round((df_resumen['LaborHrs'] * 60 * df_resumen['PromedioPersTotal'])/df_resumen['LaborQty'],2)
    # Calculando los minutos hombre del mejor 25% de los datos
    df_resumen['MH_Mejor25'] = round(((df_resumen['MinimoPersTop25'])*60) / df_resumen['MinimoRateTop25'],2)
    # Calculando los minutos hombre del mejor 50% de los datos
    df_resumen['MH_Mejor50'] = round
    # Imprimiendo las columnas dentro de df_resumen
    print(f'Las columnas dentro de df_resumen son: {df_resumen.columns}')
    # # Exportando las columnas de df_resumen a CSV
    # df_resumen.to_csv('resumen_gap_prev.csv', index=False)
    
    
    # Calculando columnas para semana y año con base en FechaTurno
    df_resumen['Semana'] = df_resumen['FechaTurno'].dt.isocalendar().week
    df_resumen['Ano'] = df_resumen['FechaTurno'].dt.year
    
    # Exportar df_resumen a CSV
    df_resumen.to_csv('resumen_gap_prev.csv', index=False)
    
    # Filtrando el df_resumen en donde OprSeq_Count es mayor a cero en otro dataframe llamado df_resumen_filtrado para no modificar el df original
    df_resumen_filtrado = df_resumen[df_resumen['OprSeq_Count'] > 0]
    
    # Agrupamos por JobNum, ResourceID_filtrado y OprSeq para sumar MH_Ejecutados
    df_agregado = df_resumen_filtrado.groupby(['JobNum','ResourceID_filtrado']).agg(
        MH_Ejecutados_efec=('MH_Ejecutados', 'sum')
    ).reset_index()
    
    # Exportando el DataFrame agregado a CSV
    df_agregado.to_csv('resumen_gap_prev_agregado.csv', index=False)
    
    # Unimos esa información al DataFrame original
    df_resumen = df_resumen.merge(df_agregado, on=['JobNum', 'ResourceID_filtrado'], how='left')
    
    # Sustituimos los valores de la columna MH_Ejecutados_efec donde la columna OprSeq_Count sea 0 o vacia o NaN con el valor de MH_Ejecutados
    df_resumen.loc[(df_resumen['OprSeq_Count'] == 0) | (df_resumen['OprSeq_Count'].isna()), 'MH_Ejecutados_efec'] = df_resumen['MH_Ejecutados']
    
    # Sustituyendo los valores NaN por cero en la columna OprSeq_Count
    df_resumen['OprSeq_Count'] = df_resumen['OprSeq_Count'].fillna(0)
    # Reemplazando los valores vacíos por cero en la columna OprSeq_Count
    df_resumen['OprSeq_Count'] = df_resumen['OprSeq_Count'].replace('', 0)
    
    # Multiplicamos el MH_ST_Balanceo_X_PT y RateST_X_PT por OprSeq_Count
    df_resumen['MH_ST_Balanceo_X_PT'] = df_resumen['MH_ST_Balanceo_X_PT'] / df_resumen['QtyPer']
    #df_resumen['RateST_X_PT'] = df_resumen['RateST_X_PT'] * df_resumen['QtyPer']
    
    # Recalculando MH_ST_Balanceo_X_PT
    df_resumen['MH_ST_Balanceo_X_PT'] = safe_divide2(df_resumen['TotalPersonasST']*60,df_resumen['RateST_X_PT'])
    
    # Sustituyendo MH_ST_Balanceo_X_PT por 0 cuando la columna OprSeq_Count sea 0 o vacia o NaN
    df_resumen.loc[(df_resumen['OprSeq_Count'] == 0) | (df_resumen['OprSeq_Count'].isna()), 'MH_ST_Balanceo_X_PT'] = 0
    
    # Creando un resumen de la cantidad de operaciones en OdT por JobNum y ResourceID_filtrado, asegurando incluir las columnas JobNum y ResourceID_filtrado
    # df_resumen_op_odt_efec = df_resumen.groupby(['ProjectID','ResourceID_filtrado']).agg(
    #     OprSeq_Count_efec=('OprSeq_Count', 'sum')
    # ).reset_index()   
    
    # df_resumen_op_odt_efec = (
    #     df_resumen
    #     .groupby(['ProjectID','ResourceID_filtrado'])
    #     .agg(
    #         OprSeq_Count_efec=('OprSeq_Count', 'sum'),
    #         JobNum=('JobNum', lambda x: x.unique())   # devuelve un array con los únicos
    #     )
    #     .reset_index()
    # )
    
    # Agregar a nivel ProjectID + ResourceID_filtrado y colectar JobNum únicos
    df_resumen_op_odt_efec = (
        df_resumen
        .groupby(['ProjectID', 'ResourceID_filtrado'])
        .agg(
            OprSeq_Count_efec=('OprSeq_Count', 'sum'),
            JobNum=('JobNum', lambda x: x.unique())
        )
        .reset_index()
        .explode('JobNum')  # <-- convierte cada array en múltiples filas
    )


    
    # Exportando df_resumen_op_odt_efec a CSV
    df_resumen_op_odt_efec.to_csv('resumen_op_odt_efec.csv', index=False)
    
    # Uniendo df_resumen_op_odt_efec con df_resumen
    df_resumen = pd.merge(df_resumen, df_resumen_op_odt_efec, on=['JobNum','ResourceID_filtrado'], how='left')
    
    # Sustituyendo por 0 los valores en la columna OprSeq_Count_efec donde en la columna OprSeq_Count se encuentran 0
    df_resumen.loc[(df_resumen['OprSeq_Count'] == 0) | (df_resumen['OprSeq_Count'].isna()), 'OprSeq_Count_efec'] = 0
    
    df_resumen['RateST_X_PT'] = df_resumen['RateST_X_PT'] * df_resumen['OprSeq_Count']  
    df_resumen['TotalPersonasST'] = df_resumen['TotalPersonasST'] / df_resumen['OprSeq_Count']
    df_resumen['TotalPersonasST'] = df_resumen['TotalPersonasST'] / df_resumen['OprSeq_Count_efec']
    
    df_resumen['Horas_X_Recurso'] = df_resumen['Cantidad']/df_resumen['RateST_X_PT']
    print(f"El calculo para la columna de horas es: {df_resumen['Horas_X_Recurso']}")
    
    
    # Paso 1: Verificar existencia de columna de referencia
    if 'OprSeq_Count' not in df_resumen.columns:
        raise ValueError("La columna 'OprSeq_Count' no existe en df_resumen.")

    # Paso 2: Crear columnas vacías
    # df_resumen['Rate_Cot'] = np.nan
    # df_resumen['Personas_Cot'] = np.nan
    # df_resumen['MH_Cot'] = np.nan
    # df_resumen['HC_Cot'] = np.nan
    df_resumen['RateReq'] = df_resumen['EnsReqRate']
    df_resumen['PersonasReq'] = df_resumen['EnsReqPersonas']
    df_resumen['MH_Req'] = round(((df_resumen['PersonasReq'])*60) / df_resumen['RateReq'],2)
    df_resumen['Horas_req'] = df_resumen['Cantidad'] / df_resumen['RateReq']

    # Paso 3: Copiar valores desde otras columnas
    df_resumen['Rate_OdT'] = df_resumen['ProdStandard']
    df_resumen['Personas_OdT_n'] = df_resumen['PersonasOdT']
    df_resumen['Horas_OdT'] = df_resumen['EstProdHours']
    df_resumen['Rate_X_PT_Ejecutado'] = df_resumen['PromedioRateTotal']
    df_resumen['Personas_Ejecutado'] = df_resumen['PromedioPersTotal']
    df_resumen['Horas_Ejecutadas'] = df_resumen['LaborHrs']

    # Paso 4: Calcular MH_OdT con validación de división por cero
   # df_resumen['MH_OdT'] = safe_divide(df_resumen['Personas_OdT_n'], df_resumen['Rate_OdT'])
    
    
    df_resumen['MH_OdT'] = df_resumen.apply(
        lambda row: row['Personas_OdT_n'] * 60 / row['Rate_OdT']
        if pd.notnull(row['Rate_OdT']) and row['Rate_OdT'] != 0
        else np.nan,
        axis=1
    )
    
    # Paso 4.1 Recalculando MH_ST_Balanceo_X_PT
    df_resumen['MH_ST_Balanceo_X_PT'] = safe_divide2(df_resumen['TotalPersonasST']*60,df_resumen['RateST_X_PT'])
    

    # Paso 5: Reordenar columnas después de 'OprSeq_Count'
    columnas_ordenadas = [
        'Rate_Cot', 'Personas_Cot', 'MH_Cot', 'HC_Cot',
        'RateST_X_PT', 'TotalPersonasST', 'MH_ST_Balanceo_X_PT', 'Horas_X_Recurso',
        'MinutosST', 'RateST_X_OP', 'MH_ST_Balanceo_X_OP',
        'RateReq', 'PersonasReq', 'MH_Req', 'Horas_req',
        'Rate_OdT', 'Personas_OdT_n', 'MH_OdT', 'Horas_OdT',
        'Rate_X_PT_Ejecutado', 'Personas_Ejecutado', 'MH_Ejecutados_efec', 'Horas_Ejecutadas',
        'MH_Ejecutados', 'MejorRate', 'MejorPers', 'MH_MejorRate',
        'Semana', 'Ano', 'OprSeq_Count_efec'
    ]

    columna_referencia = 'OprSeq_Count'
    idx_insercion = df_resumen.columns.get_loc(columna_referencia) + 1

    cols_antes = df_resumen.columns[:idx_insercion].tolist()
    cols_despues = [col for col in df_resumen.columns if col not in cols_antes + columnas_ordenadas]
    cols_final = cols_antes + columnas_ordenadas + cols_despues

    df_resumen = df_resumen[cols_final]

    # Crear un AlertDialog no modal que actúe como SnackBar
    snack = ft.AlertDialog(
        modal=False,
        title=ft.Text("Consulta ejecutada exitosamente")
    )
    snack.open = True
    page.open(snack)
    page.update()

    # Programar el cierre del AlertDialog después de 2 segundos en un hilo
    def cerrar_snack():
        time.sleep(2)
        try:
            page.close(snack)
            page.update()
            #os._exit(0)
        except Exception:
            sys.exit()
    threading.Thread(target=cerrar_snack).start()
        
    # Guardar en CSV
    df_resumen.to_csv('resumen_gap.csv', index=False)
    ## print("Archivo 'resumen_gap.csv' generado correctamente.")
    
    # Generando el archivo Excel
    editar_exportar_excel(df_resumen, 'resumen_gap.xlsx')
    
    return fecha_inicio, fecha_fin

# Opción con  FLet

def main(page: ft.Page):
    
    # Agregando un titulo y subtitulo a la pagina
    page.title = "Resumen GAP"
    page.subtitle = "Selecciona un rango de fechas"
    
    # Control de tamaño de ventana
    page.window_width = 100   # Ancho en píxeles
    page.window_height = 50  # Alto en píxeles
    page.window_resizable = False  # Opcional: Evita que el usuario cambie el tamaño

    def on_date_selected(e):
        txt_fecha_ini.value = f"Fecha inicial: {date_picker_ini.value}"
        txt_fecha_fin.value = f"Fecha final: {date_picker_fin.value}"
        # Ajustar el tamaño del texto (por ejemplo, a 16 puntos)
        txt_fecha_ini.size = 16
        txt_fecha_fin.size = 16
        page.update()

    def abrir_calendario(picker):
        picker.open = True  # Abre el DatePicker correspondiente
        page.update()

    # Crear los DatePickers
    date_picker_ini = ft.DatePicker(
        on_change=on_date_selected,
        first_date=datetime.date(2000, 1, 1),
        last_date=datetime.date(2030, 12, 31)
    )

    date_picker_fin = ft.DatePicker(
        on_change=on_date_selected,
        first_date=datetime.date(2000, 1, 1),
        last_date=datetime.date(2030, 12, 31)
    )

    # Etiquetas de fechas seleccionadas
    txt_fecha_ini = ft.Text("Fecha inicial: No seleccionada", size = 16)
    txt_fecha_fin = ft.Text("Fecha final: No seleccionada", size = 16)

    # Botones para abrir los DatePickers
    btn_fecha_ini = ft.ElevatedButton(
        "Seleccionar Fecha Ini",
        on_click=lambda e: abrir_calendario(date_picker_ini)
    )

    btn_fecha_fin = ft.ElevatedButton(
        "Seleccionar Fecha Fin",
        on_click=lambda e: abrir_calendario(date_picker_fin)
    )
    
    # Botón de consultar
    btn_consultar = ft.ElevatedButton(
        "Consultar",
        on_click=lambda e: consultar(date_picker_ini.value, date_picker_fin.value , page)
    )

    # Layout con fechas en la misma línea
    fila_fechas = ft.Row(
        [
            ft.Column([date_picker_ini], alignment=ft.MainAxisAlignment.CENTER),
            ft.Column([date_picker_fin], alignment=ft.MainAxisAlignment.CENTER),
        ],
        alignment=ft.MainAxisAlignment.CENTER
    )

    # Botones centrados en la siguiente línea
    fila_botones = ft.Row(
        [btn_fecha_ini, btn_fecha_fin],
        alignment=ft.MainAxisAlignment.CENTER
    )
    
    fila_fechas_seleccionadas = ft.Row(
        [txt_fecha_ini, txt_fecha_fin],
     
        alignment=ft.MainAxisAlignment.CENTER
    )
    
    # Fila de boton de consultar
    fila_boton_consultar = ft.Row(
        [btn_consultar],
        alignment=ft.MainAxisAlignment.CENTER
    )
    
    # Agregar elementos a la página
    page.add(fila_fechas, fila_botones, fila_fechas_seleccionadas, fila_boton_consultar)

ft.app(target=main)


