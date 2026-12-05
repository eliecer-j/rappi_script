import pandas as pd
import openpyxl
import typer
import pathlib
from tabulate import tabulate
pd.set_option('display.max_rows', None)
pd.set_option('display.max_columns', None)


app = typer.Typer()

@app.command()
def run(total_ventas:str, file_path:str):
    total_ventas = total_ventas.replace(".", "").replace(",", ".")
    total_ventas = float(total_ventas)
    filepath = pathlib.Path(file_path).resolve()
    if filepath.suffix not in ['.xlsx', '.xls']:
        raise typer.BadParameter("El archivo debe ser un archivo de Excel (.xlsx o .xls)")
    df = pd.read_excel(filepath, sheet_name='Detalle', skiprows=1)

    columnas_base = [
        "Fecha de creación orden",
        "ID de la órden",
        "Nombre de la tienda",
        "Tipo de orden",
        "Método de entrega",
        "Método de pago",
        "Estado de la órden",
        "Tiempo de preparación",
        "Pro",
        "Retroactivo",
        "Porcentaje de Cancelación",
        "Porcentaje de Uso y alquiler de plataforma Rappi",
        "Porcentaje de Uso y alquiler de plataforma Rappi para órdenes Pro",
        "Tipo de transacción",
        "Impoconsumo / IVA de la venta (informativo)",
        "Ventas base por Uso y alquiler de plataforma Rappi (informativo)",
        "Venta Bruta",
        "Descuento en créditos",
        "Descuento de Producto asumido por el aliado",
        "Descuentos por inversión de Rappi DAR",
        "Descuento por Domicilio gratis",
        "Compensaciones",
        "Costo Canceladas",
        "Uso y alquiler de plataforma Rappi",
        "Descuento por inversión de Rappi  a aplicar sobre Uso y alquiler de plataforma Rappi DAR",
        "Uso y Alquiler de plataforma Rappi para órdenes Pro",
        "Tarifa de Integration",
        "Contracargos",
        "Tarifa de servicio al usuario",
        "Cuota de RappiAds",
        "Descuento por Service Fee",
        "Servicio de Cargo",
        "Servicios de Entrega y Recolección por cargo [Repartidor Independiente]",
        "Subtotal antes de impuestos",
        "IVA Uso y alquiler de plataforma Rappi",
        "Descuento por inversión de Rappi a aplicar sobre el IVA Uso y alquiler de plataforma Rappi DAR",
        "IVA Campañas",
        "Retefuente Uso y alquiler de plataforma Rappi",
        "Descuento por inversión de Rappi a aplicar sobre el RETE FUENTE Uso y alquiler de plataforma Rappi DAR",
        "Retefuente Tarjetas",
        "Retefuente Campañas",
        "ReteICA Tarjetas",
        "IVA Rappi Ads",
        "Retefuente Rappi Ads",
        "IVA Servicio de Cargo",
        "Retefuente Servicio de Cargo",
        "Valor Ajustes Manuales",
        "Deuda Periodos Anteriores",
        "Valor Neto"
    ]

    columnas_excel = [
    "Fecha de creación orden",
    "ID de la órden",
    "Nombre de la tienda",
    "Tipo de orden",
    "Método de entrega",
    "Método de pago",
    "Estado de la órden",
    "Tiempo de preparación",
    "Pro",
    "Retroactivo",
    "Porcentaje de Cancelación",
    "Porcentaje de Uso y alquiler de plataforma Rappi",
    "Porcentaje de Uso y alquiler de plataforma Rappi para órdenes Pro",
    "Tipo de transacción",
    "Impoconsumo / IVA de la venta (informativo)",
    "Ventas base por Uso y alquiler de plataforma Rappi (informativo)",
    "Venta Bruta",
    "Descuento en créditos",
    "Descuento de Producto asumido por el aliado",
    "Ventas base para la comisión (informativo)",
    "COMPROBACION",
    "Descuentos por inversión de Rappi DAR",
    "Descuento por Domicilio gratis",
    "Compensaciones",
    "Costo Canceladas",
    "COSTO 35% CANCELACIONES",
    "Uso y alquiler de plataforma Rappi",
    "Descuento por inversión de Rappi  a aplicar sobre Uso y alquiler de plataforma Rappi DAR",
    "Uso y Alquiler de plataforma Rappi para órdenes Pro",
    "comision del 23%",
    "Tarifa de Integration",
    "Contracargos",
    "Tarifa de servicio al usuario",
    "Cuota de RappiAds",
    "Descuento por Service Fee",
    "Servicio de Cargo",
    "Servicios de Entrega y Recolección por cargo [Repartidor Independiente]",
    "Subtotal antes de impuestos",
    "IVA Comision",
    "Retefuente Comision",
    "Retefuente Tarjetas*",
    "ReteICA Tarjetas*",
    "IVA Uso y alquiler de plataforma Rappi",
    "Descuento por inversión de Rappi a aplicar sobre el IVA Uso y alquiler de plataforma Rappi DAR",
    "IVA Campañas",
    "Retefuente Uso y alquiler de plataforma Rappi",
    "Descuento por inversión de Rappi a aplicar sobre el RETE FUENTE Uso y alquiler de plataforma Rappi DAR",
    "Retefuente Tarjetas",
    "Retefuente Campañas",
    "ReteICA Tarjetas",
    "IVA Rappi Ads",
    "Retefuente Rappi Ads",
    "IVA Servicio de Cargo",
    "Retefuente Servicio de Cargo",
    "Valor Ajustes Manuales",
    "Deuda Periodos Anteriores",
    "Valor Neto",
    ]

    df.columns = df.columns.str.strip()
    df_columns = df.columns

    if not all(col in df_columns for col in columnas_base):
        missing_cols = [col for col in columnas_base if col not in df_columns]
        raise ValueError(f"Faltan columnas en el archivo de Excel: {missing_cols}")


    ## ordenar por nombre de la tienda
    df = df.sort_values(by=['Nombre de la tienda', 'Fecha de creación orden']).reset_index(drop=True)
    

    location_Descuento_de_Producto_asumido_por_el_aliado = df.columns.get_loc('Descuento de Producto asumido por el aliado') + 1

    ## pasar a positivo el valor de la columna 'Descuento de Producto asumido por el aliado'
    df['Descuento de Producto asumido por el aliado'] = df['Descuento de Producto asumido por el aliado'].abs()
    df['Descuentos por inversión de Rappi DAR'] = df['Descuentos por inversión de Rappi DAR'].abs()
    df['Uso y alquiler de plataforma Rappi'] = df['Uso y alquiler de plataforma Rappi'].abs()
    df['Costo Canceladas'] = df['Costo Canceladas'].abs()
    df['Cuota de RappiAds'] = df['Cuota de RappiAds'].abs()
    df['IVA Rappi Ads'] = df['IVA Rappi Ads'].abs()
    df['Compensaciones'] = df['Compensaciones'].abs()
    df['IVA Servicio de Cargo'] = df['IVA Servicio de Cargo'].abs()
    df['Deuda Periodos Anteriores'] = df['Deuda Periodos Anteriores'].abs()


    num_cols = df.select_dtypes(include="number").columns
    str_cols = df.select_dtypes(include=["object", "string"]).columns
    df[num_cols] = df[num_cols].fillna(0)
    df[str_cols] = df[str_cols].fillna("")



    #ordenes canceladas = 0 
    #ordenes_canceladas = (df['Estado de la órden'] == 'canceled')
    #df.loc[ordenes_canceladas, 'Descuento de Producto asumido por el aliado'] = 0

    #print(location_Descuento_de_Producto_asumido_por_el_aliado)
    df.insert(loc=location_Descuento_de_Producto_asumido_por_el_aliado, column='Ventas base para la comisión (informativo)', value=df['Venta Bruta'] - df['Descuento de Producto asumido por el aliado'])


    ## ventas canceldas == 0

    ventas_canceled = (df['Estado de la órden'].isin(['canceled','canceled_with_charge', 'canceled_for_payment_error']))
    df.loc[ventas_canceled, 'Ventas base para la comisión (informativo)'] = 0

    partner = (df['Estado de la órden'].isin(['canceled_partner_order_refused']))
    df.loc[partner, 'Ventas base para la comisión (informativo)'] = df['Ventas base por Uso y alquiler de plataforma Rappi (informativo)']

   




    location_COMPROBACION = df.columns.get_loc('Ventas base para la comisión (informativo)') + 1

    #print(location_COMPROBACION)
    df.insert(loc=location_COMPROBACION , column='COMPROBACION', value=df['Ventas base por Uso y alquiler de plataforma Rappi (informativo)'] - df['Ventas base para la comisión (informativo)'])

    location_Costo_Canceladas = df.columns.get_loc('Costo Canceladas') + 1
    df.insert(loc=location_Costo_Canceladas , column='COSTO 35% CANCELACIONES', value=df['Costo Canceladas'] * 0.35)


    location_Uso_y_Alquiler_de_plataforma_Rappi_para_órdenes_Pro = df.columns.get_loc('Uso y Alquiler de plataforma Rappi para órdenes Pro') + 1
    df.insert(loc=location_Uso_y_Alquiler_de_plataforma_Rappi_para_órdenes_Pro , column='comision del 23%', value=df['Ventas base para la comisión (informativo)'] * 0.23)


    comision_24 = (df['Nombre de la tienda'].str.contains('Turbo'))
    df.loc[comision_24, 'comision del 23%'] = df['Ventas base para la comisión (informativo)'] * 0.24

    menor_impuesto_23 = (df['comision del 23%'] - df['Uso y alquiler de plataforma Rappi'] != 0)
    #df.loc[menor_impuesto_23, 'comision del 23%'] = df['Uso y alquiler de plataforma Rappi']

    #SUBTOTAL ANTES DE IMPUESTOS
    df['Subtotal antes de impuestos'] = df['Venta Bruta'] - df['Descuento en créditos'] - df['Descuento de Producto asumido por el aliado'] - df['Descuentos por inversión de Rappi DAR'] - df['Descuento por Domicilio gratis'] - df['Compensaciones'] - df['Costo Canceladas'] - df['Uso y alquiler de plataforma Rappi'] + df['Descuento por inversión de Rappi  a aplicar sobre Uso y alquiler de plataforma Rappi DAR'] - df['Cuota de RappiAds'] - df['Servicio de Cargo'] - df['Servicios de Entrega y Recolección por cargo [Repartidor Independiente]']

    ## Calcular IVA de la comisión
    location_subtotal_antes_de_impuestos = df.columns.get_loc('Subtotal antes de impuestos') + 1
    df.insert(loc=location_subtotal_antes_de_impuestos , column='IVA Comision', value=df['comision del 23%'] * 0.19)

    

    ## Calcular Retefuente Comision
    location_IVA_comision = df.columns.get_loc('IVA Comision') + 1
    df.insert(loc=location_IVA_comision , column='Retefuente Comision', value=0)


    ## Calcular Retefuente Tarjetas
    location_Retefuente_comision = df.columns.get_loc('Retefuente Comision') + 1
    df.insert(loc=location_Retefuente_comision , column='Retefuente Tarjetas*', value=df['Ventas base para la comisión (informativo)'] * 0.015)

    ## Calcular ReteICA Tarjetas
    location_Retefuente_Tarjetas = df.columns.get_loc('Retefuente Tarjetas*') + 1
    df.insert(loc=location_Retefuente_Tarjetas , column='ReteICA Tarjetas*', value=df['Ventas base para la comisión (informativo)'] * 0.00414)

    retefuente_targeta_0 = df['Retefuente Tarjetas'] == 0
    df.loc[retefuente_targeta_0, 'Retefuente Tarjetas*'] = 0

    reteICA_0 = df['ReteICA Tarjetas'] == 0
    df.loc[reteICA_0, 'ReteICA Tarjetas*'] = 0

    rete_targeta_min = (df['Retefuente Tarjetas'] < df['Retefuente Tarjetas*'])
    df.loc[rete_targeta_min, 'Retefuente Tarjetas*'] = df['Retefuente Tarjetas']

    reteICA_min = (df['ReteICA Tarjetas'] < df['ReteICA Tarjetas*'])
    df.loc[reteICA_min, 'ReteICA Tarjetas*'] = df['ReteICA Tarjetas']


    # quitar el signo negativo de las columnas 'Retefuente Tarjetas*' y 'ReteICA Tarjetas*'
    df[['Retefuente Tarjetas*', 'ReteICA Tarjetas*']] = df[['Retefuente Tarjetas*', 'ReteICA Tarjetas*']].abs()

    

    df['Valor Neto'] = (df['Venta Bruta'] - df['Descuento en créditos'] - df['Descuento de Producto asumido por el aliado'] 
                        - df['Descuentos por inversión de Rappi DAR'] - df['Descuento por Domicilio gratis']
                        - df['Compensaciones'] - df['Costo Canceladas'] + df['Descuento por inversión de Rappi  a aplicar sobre Uso y alquiler de plataforma Rappi DAR']
                        - df['comision del 23%'] - df['Tarifa de servicio al usuario'] - df['Cuota de RappiAds'] - df['Descuento por Service Fee'] - df['Servicio de Cargo']
                        - df['IVA Comision'] + df['Retefuente Comision'] -  df['Retefuente Tarjetas*'] - df['ReteICA Tarjetas*'] + df['Descuento por inversión de Rappi a aplicar sobre el IVA Uso y alquiler de plataforma Rappi DAR']
                        + df['Descuento por inversión de Rappi a aplicar sobre el RETE FUENTE Uso y alquiler de plataforma Rappi DAR'] - df['IVA Rappi Ads'] + df['Retefuente Rappi Ads'] - df['IVA Servicio de Cargo']
                        + df['Retefuente Servicio de Cargo'] + df['Valor Ajustes Manuales'] - df['Deuda Periodos Anteriores'] )


    

    columnas_resumen = [
    "Valor Neto"
    ]
    
    """
    print('Subtotal antes de impuestos:', f"${df['Subtotal antes de impuestos'].sum().round(2):,.2f}")
    print('Valor Neto:', f"${df['Valor Neto'].sum().round(2):,.2f}")
    print('Descuento por inversión de Rappi a aplicar sobre el IVA Uso y alquiler de plataforma Rappi DAR:', f"${df['Descuento por inversión de Rappi a aplicar sobre el IVA Uso y alquiler de plataforma Rappi DAR'].sum().round(2):,.2f}")
    print('IVA Rappi Ads:', f"${df['IVA Rappi Ads'].sum().round(2):,.2f}")
    print('IVA Uso y alquiler de plataforma Rappi:', f"${df['IVA Uso y alquiler de plataforma Rappi'].sum().round(2):,.2f}")
    print('Retefuente Tarjetas*:', f"${df['Retefuente Tarjetas*'].sum().round(2):,.2f}")
    print('ReteICA Tarjetas*:', f"${df['ReteICA Tarjetas*'].sum().round(2):,.2f}")
    """
    diferencia = total_ventas - df['Valor Neto'].sum()
    
    filas = [(col, f"${df[col].sum().round(2):,.2f}") for col in columnas_resumen]
    filas[0] = ("Valor Neto Calculado", filas[0][1])
    filas.append(("Total Real", f"${total_ventas:,}"))
    filas.append(("Diferencia", f"${diferencia.round(2):,.2f}"))
    print("\nResumen de Totales:\n")
    print(tabulate(filas, headers=["Concepto", "Total"], tablefmt="grid", colalign=("left", "right")))
    print("\n")
    if menor_impuesto_23.any():

        #print('\nFilas con diferencia en comisión del 23% y Uso y alquiler de plataforma Rappi:', len(df[menor_impuesto_23]), "\n")
        detalle = df.loc[menor_impuesto_23, ['ID de la órden', 'comision del 23%', 'Uso y alquiler de plataforma Rappi']].copy()
        detalle['ID de la órden'] = detalle['ID de la órden'].astype('int64').astype(str)
        detalle['Diferencia'] = detalle['Uso y alquiler de plataforma Rappi'] - detalle['comision del 23%']

        print('\n⚠️⚠️ Filas con diferencia en comisión del 23% y Uso y alquiler de plataforma Rappi:', menor_impuesto_23.sum(), "\n")
        print(tabulate(
            detalle,
            headers='keys',
            tablefmt='psql',
            showindex=False,
            floatfmt=',.2f',
        ))
        print('\n')
    
    
    

    from openpyxl.styles import Alignment, PatternFill
    from openpyxl.utils import get_column_letter
    # Encabezados que van en verde claro (sin espacios sobrantes)
    cabeceras_verdes = {
        "Ventas base para la comisión (informativo)",
        "COMPROBACION",
        "COSTO 35% CANCELACIONES",
        "comision del 23%",
        "Subtotal antes de impuestos",
        "IVA Comision",
        "Retefuente Comision",
        "Retefuente Tarjetas*",
        "ReteICA Tarjetas*",
        "Valor Neto",
    }
    verde_claro = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
    modo = "a" if filepath.exists() else "w"
    opciones = {"if_sheet_exists": "new"} if modo == "a" else {}
    import random
    random_alpha = ''.join(random.choices('abcdefghijklmnopqrstuvwxyz3456', k=4))
    name_sheet = f"Resumen_{random_alpha}"
    with pd.ExcelWriter(file_path, engine="openpyxl", mode=modo, **opciones) as writer:
        df[columnas_excel].to_excel(writer, index=False, sheet_name=name_sheet)
        ws = writer.sheets[name_sheet]

                # --- Alias -> nombre real de columna (respeta los dobles espacios) ---
        alias = {
            "tienda": "Nombre de la tienda",
            "estado": "Estado de la órden",
            "base_uso": "Ventas base por Uso y alquiler de plataforma Rappi (informativo)",
            "bruta": "Venta Bruta",
            "desc_cred": "Descuento en créditos",
            "desc_prod": "Descuento de Producto asumido por el aliado",
            "base_com": "Ventas base para la comisión (informativo)",
            "comprob": "COMPROBACION",
            "desc_dar": "Descuentos por inversión de Rappi DAR",
            "dom_gratis": "Descuento por Domicilio gratis",
            "compens": "Compensaciones",
            "canceladas": "Costo Canceladas",
            "costo35": "COSTO 35% CANCELACIONES",
            "uso_alq": "Uso y alquiler de plataforma Rappi",
            "desc_uso_dar": "Descuento por inversión de Rappi  a aplicar sobre Uso y alquiler de plataforma Rappi DAR",
            "comision": "comision del 23%",
            "tarifa_usuario": "Tarifa de servicio al usuario",
            "ads": "Cuota de RappiAds",
            "service_fee": "Descuento por Service Fee",
            "cargo": "Servicio de Cargo",
            "entrega": "Servicios de Entrega y Recolección por cargo [Repartidor Independiente]",
            "subtotal": "Subtotal antes de impuestos",
            "iva_com": "IVA Comision",
            "rf_com": "Retefuente Comision",
            "rf_tarj_n": "Retefuente Tarjetas*",
            "ica_tarj_n": "ReteICA Tarjetas*",
            "desc_iva_dar": "Descuento por inversión de Rappi a aplicar sobre el IVA Uso y alquiler de plataforma Rappi DAR",
            "desc_rf_dar": "Descuento por inversión de Rappi a aplicar sobre el RETE FUENTE Uso y alquiler de plataforma Rappi DAR",
            "rf_tarj": "Retefuente Tarjetas",
            "ica_tarj": "ReteICA Tarjetas",
            "iva_ads": "IVA Rappi Ads",
            "rf_ads": "Retefuente Rappi Ads",
            "iva_cargo": "IVA Servicio de Cargo",
            "rf_cargo": "Retefuente Servicio de Cargo",
            "ajustes": "Valor Ajustes Manuales",
            "deuda": "Deuda Periodos Anteriores",
            "neto": "Valor Neto",
        }
        # Letra de columna de cada alias, calculada según el orden de columnas_excel
        L = {k: get_column_letter(columnas_excel.index(v) + 1) for k, v in alias.items()}

        # --- Escribir fórmulas fila por fila ---
        for r in range(2, len(df) + 2):          # fila 1 = encabezado
            c = lambda k: f"{L[k]}{r}"           # referencia de celda, ej: "Q5"

            #ws[c("base_com")] = (f'=IF(OR({c("estado")}="canceled",{c("estado")}="canceled_with_charge"),0,'f'{c("bruta")}-{c("desc_prod")})')
            #ws[c("base_com")] = f'=IF({c("estado")}="canceled",0,{c("bruta")}-{c("desc_prod")})'
            ws[c("base_com")] = (
                f'=IF(OR({c("estado")}="canceled",{c("estado")}="canceled_with_charge", {c("estado")}="canceled_for_payment_error"),0,'
                f'IF({c("estado")}="canceled_partner_order_refused",{c("base_uso")},'
                f'{c("bruta")}-{c("desc_prod")}))')
            ws[c("comprob")] = f'={c("base_uso")}-{c("base_com")}'
            ws[c("costo35")] = f'={c("canceladas")}*0.35'
            ws[c("comision")] = (
                f'={c("base_com")}*IF(ISNUMBER(SEARCH("Turbo",{c("tienda")})),0.24,0.23)'
            )
            ws[c("subtotal")] = (
                f'={c("bruta")}-{c("desc_cred")}-{c("desc_prod")}-{c("desc_dar")}'
                f'-{c("dom_gratis")}-{c("compens")}-{c("canceladas")}-{c("uso_alq")}'
                f'+{c("desc_uso_dar")}-{c("ads")}-{c("cargo")}-{c("entrega")}'
            )
            ws[c("iva_com")] = f'={c("comision")}*0.19'
            # Retefuente Comision queda como valor 0 (ya viene del DataFrame)
            ws[c("rf_tarj_n")] = (
                f'=IF({c("rf_tarj")}=0,0,ABS(MIN({c("rf_tarj")},{c("base_com")}*0.015)))'
            )
            ws[c("ica_tarj_n")] = (
                f'=IF({c("ica_tarj")}=0,0,ABS(MIN({c("ica_tarj")},{c("base_com")}*0.00414)))'
            )
            ws[c("neto")] = (
                f'={c("bruta")}-{c("desc_cred")}-{c("desc_prod")}-{c("desc_dar")}'
                f'-{c("dom_gratis")}-{c("compens")}-{c("canceladas")}+{c("desc_uso_dar")}'
                f'-{c("comision")}-{c("tarifa_usuario")}-{c("ads")}-{c("service_fee")}-{c("cargo")}'
                f'-{c("iva_com")}+{c("rf_com")}-{c("rf_tarj_n")}-{c("ica_tarj_n")}'
                f'+{c("desc_iva_dar")}+{c("desc_rf_dar")}-{c("iva_ads")}+{c("rf_ads")}'
                f'-{c("iva_cargo")}+{c("rf_cargo")}+{c("ajustes")}-{c("deuda")}'
            )

        # (Opcional) fila de totales al final
        fila_total = len(df) + 2
        for k in ("subtotal", "neto"):
            ws[f"{L[k]}{fila_total}"] = f"=SUM({L[k]}2:{L[k]}{fila_total - 1})"

        for i in range(1, len(columnas_excel) + 1):
            ws.column_dimensions[get_column_letter(i)].width = 18
            ws.cell(row=1, column=i).alignment = Alignment(
                horizontal="center", vertical="center", wrap_text=True
            )

            if " ".join(str(columnas_excel[i - 1]).split()) in cabeceras_verdes:
                ws.cell(row=1, column=i).fill = verde_claro

        ws.row_dimensions[1].height = 80

        print(f"Archivo procesado y guardado en: {filepath}")
    return df

#print(df[df['ID de la órden'] == 2524641800])

#print(df[df['Tipo de transacción'] == 'EXTRA SERVICE'])
#print(df['Subtotal antes de impuestos'].where(df['Tipo de transacción'] == 'EXTRA SERVICE').sum())
#df.to_excel('RELACION.xlsx', sheet_name='D', index=False)


if __name__ == "__main__":
    app()
