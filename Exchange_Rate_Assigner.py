import pandas as pd
from openpyxl import load_workbook
from openpyxl.utils.cell import range_boundaries
from pathlib import Path

base_path = Path(__file__).resolve().parent

path_archivo_tc = base_path / "MyCsvLol.csv"
nombre_archivo_concil = input("Ingresá el nombre del archivo de conciliación con su extensión incluída: ")
path_archivo_concil = base_path / nombre_archivo_concil

def ETL_tc():
    df_tc = pd.read_csv(path_archivo_tc, header=0, delimiter=";")

    df_tc["Fecha cotizacion"] = pd.to_datetime(df_tc["Fecha cotizacion"], dayfirst=True).dt.date

    # Setear índice de fecha
    df_tc = df_tc.set_index("Fecha cotizacion").sort_index()

    # Crear índice diario completo entre min y max
    full_idx = pd.date_range(df_tc.index.min(), df_tc.index.max(), freq="D")

    # Reindexar y forward fill
    df_tc = df_tc.reindex(full_idx).ffill()

    #Resetea index para que "Fecha cotizacion" vuelva a ser columna
    df_tc = df_tc.reset_index().rename(columns={"index": "Fecha cotizacion"})

    # Normalizar fecha cotizacion a datetime sin hora
    df_tc["Fecha cotizacion"] = pd.to_datetime(df_tc["Fecha cotizacion"]).dt.normalize()

    #df_tc.to_excel(base_path / "Dataframe_TC_Completo.xlsx", index_label="Fecha cotizacion")
    return df_tc


def read_excel_table_by_name(path, sheet_name, table_name):
    wb = load_workbook(path, data_only=True)
    ws = wb[sheet_name]

    # openpyxl guarda las tablas en ws.tables
    if table_name not in ws.tables:
        raise KeyError(f"No existe una Excel Table llamada '{table_name}' en la hoja '{sheet_name}'")

    table = ws.tables[table_name]
    # ref tipo "A1:F179"
    min_col, min_row, max_col, max_row = range_boundaries(table.ref)

    # Convertimos cols a letras para usecols
    # usecols acepta por ejemplo "A:F"
    from openpyxl.utils import get_column_letter
    usecols = f"{get_column_letter(min_col)}:{get_column_letter(max_col)}"

    df = pd.read_excel(
        path,
        sheet_name=sheet_name,
        engine="openpyxl",
        header=0,                 # encabezado en la primera fila del rango
        skiprows=min_row - 1,     # saltar filas antes del inicio de la tabla
        nrows=max_row - min_row + 1,  # alto total del rango
        usecols=usecols,
    )

    return df


def ETC_concil():
    df_concil = read_excel_table_by_name(path_archivo_concil, sheet_name="Extracto", table_name="extracto")

    df_concil["Fecha"] = pd.to_datetime(df_concil["Fecha"], dayfirst=True).dt.normalize()

    return df_concil


def asignacion_de_TC():
    df_tc = ETL_tc()
    df_concil = ETC_concil()

    # BUSCARV (merge): trae Venta según la fecha
    df_final = df_concil.merge(
        df_tc[["Fecha cotizacion", "Venta"]],
        left_on="Fecha",
        right_on="Fecha cotizacion",
        how="left"
    )

    # Completar T.C
    df_final["T.C"] = df_final["Venta"]

    # limpiar columnas auxiliares
    df_final = df_final.drop(columns=["Venta", "Fecha cotizacion"])

    nombre_output_file = f"{path_archivo_concil.stem}_TC_asignado.xlsx"
    output_path = path_archivo_concil.parent / nombre_output_file
    df_final = df_final.to_excel(output_path, index=False)

    print(f"Archivo con T.C asignado guardado como: {nombre_output_file}")
    return df_final



asignacion_de_TC()