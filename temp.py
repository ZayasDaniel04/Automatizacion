import pandas as pd

df = pd.read_excel(
    r"C:\Users\B21042\Downloads\Automatizacion\Sanciones_impuestas.xlsm",
    sheet_name="Sanciones Impuestas",
    header=1,
    engine="openpyxl"
)

# Solo las columnas que nos interesan (sin quitar ninguna fila)
columnas = {
    "Institución": "institucion",
    "Nombre corto": "nombre_corto",
    "CASFIM": "casfim",
    "Expediente": "expediente",
    "No. Resolución": "no_res",
    "Fecha autorización de cobro": "f_escrito",
    "Fecha de recepción de autorización de cobro": "f_recep",
    "No. de Memorando": "memo",
    "Fecha de solicitud de cobro": "f_memo",
    "Monto impuesto de la sanción": "monto",
    
}

df = df[list(columnas.keys())].rename(columns=columnas)

# Quitar el ".0" que a veces le pega pandas al CASFIM (solo donde sí tiene valor)
df["casfim"] = df["casfim"].astype(str).str.replace(r"\.0$", "", regex=True)
df["casfim"] = df["casfim"].replace("nan", "")  # deja vacío en vez de la palabra "nan"

print(f"Total de registros (sin filtrar): {len(df)}")

# Para ver TODOS en el Variable Explorer:
#   -> pestaña "Variable Explorer" -> doble clic en "df"
#   -> ahí puedes hacer scroll a las filas completas, incluyendo
#      las que tengan Institución u otras columnas vacías.