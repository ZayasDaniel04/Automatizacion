# ══════════════════════════════════════════════════════════════════════════
# generar_memo.py
# Busca un registro por "No. de Memorando" y genera el Word + Excel
# con las mismas características que ya tenías en HTML/CSS/JS.
#
# Requiere: word_gen.py y excel_gen.py en la MISMA carpeta que este script.
# Córrelo en Spyder con F5 — te va a pedir datos por consola (input()).
#
# VELOCIDAD: el Excel original tiene formato aplicado a más de un millón de
# filas "fantasma" (aunque los datos reales son solo ~1855). pandas con su
# motor por defecto (openpyxl) tarda ~45s procesando todo eso.
#
# Usamos la librería "python_calamine" DIRECTAMENTE (sin pasar por
# pd.read_excel) — es el mismo tipo de parser ligero que usa SheetJS en la
# versión de navegador, y no depende de que tu versión de pandas reconozca
# el engine "calamine" (algunas versiones de Anaconda traen pandas viejito
# que no lo soporta). Resultado: ~2 segundos en vez de ~45.
#
# Requiere una sola vez: pip install --user python-calamine
# ══════════════════════════════════════════════════════════════════════════

import time
import pandas as pd
from python_calamine import CalamineWorkbook
from word_gen import generate_word
from excel_gen import generate_excel, build_filename

# ── 1. Cargar el Excel ──
RUTA_EXCEL = r"C:\Users\B21042\Downloads\Automatizacion\Sanciones_impuestas.xlsm"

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

print("Leyendo el Excel...")
t0 = time.time()
wb = CalamineWorkbook.from_path(RUTA_EXCEL)
hoja = wb.get_sheet_by_name("Sanciones Impuestas")
filas = hoja.to_python()

encabezados = filas[1]   # fila 2 del Excel = encabezados
datos = filas[2:]        # fila 3 en adelante = datos reales

df_full = pd.DataFrame(datos, columns=encabezados)
df = df_full[list(columnas.keys())].rename(columns=columnas)
print(f"  Listo en {time.time()-t0:.2f}s ({len(df)} registros)")

df["casfim"] = df["casfim"].astype(str).str.replace(r"\.0$", "", regex=True).replace("nan", "")

# Normalizamos memo a texto limpio para poder comparar sin errores de tipo
df["memo"] = df["memo"].astype(str).str.strip()


def a_iso(valor):
    """Convierte una fecha de pandas (Timestamp) a 'YYYY-MM-DD'."""
    ts = pd.to_datetime(valor, errors="coerce")
    if pd.isna(ts):
        return None
    return ts.strftime("%Y-%m-%d")


# ── 2. Pedir el No. de Memorando al usuario ──
memo_buscado = input("Escribe el No. de Memorando a buscar (ej. D02-2020-001): ").strip()

fila = df[df["memo"] == memo_buscado]

if fila.empty:
    print(f"\nNo se encontró ningún registro con memo = '{memo_buscado}'")
else:
    r = fila.iloc[0]
    print("\nRegistro encontrado:")
    print(f"   Institución: {r['institucion']}")
    print(f"   CASFIM: {r['casfim']}")
    print(f"   Expediente: {r['expediente']}")
    print(f"   No. Resolución: {r['no_res']}")

    # ── 3. Pedir el importe (no viene confiable en el Excel, se captura a mano) ──
    importe_txt = input("\nIngresa el importe de la sanción (ej. 5432.10): ").strip()
    try:
        importe = float(importe_txt.replace(",", ""))
    except ValueError:
        raise SystemExit("Importe inválido, corre el script de nuevo.")

    # Tipo de operación: Sanción o Devolución (para el layout Excel)
    operacion = ""
    while operacion not in ("S", "D"):
        operacion = input("¿Sanción o Devolución? (S/D): ").strip().upper()[:1]

    # TEXTO se genera automático igual que en la app (No.Resolución/Expediente, máx 42)
    texto = f"{r['no_res']}/{r['expediente']}"[:42]

    data = {
        "inst": str(r["institucion"]).strip(),
        "casfim": str(r["casfim"]).strip(),
        "no_res": str(r["no_res"]).strip(),
        "exp": str(r["expediente"]).strip(),
        "importe": importe,
        "texto": texto,
        "memo": str(r["memo"]).strip(),
        "f_memo": a_iso(r["f_memo"]),
        "f_escrito": a_iso(r["f_escrito"]),
        "f_recep": a_iso(r["f_recep"]),
    }

    # ── 4. Generar el Word (misma lógica exacta que ya validamos) ──
    buf_word = generate_word(data)
    carpeta_salida = r"C:\Users\B21042\Downloads\Automatizacion"

    nombre_word = f"UL_{data['memo'].replace('/', '-')}.docx"
    ruta_word = rf"{carpeta_salida}\{nombre_word}"
    try:
        with open(ruta_word, "wb") as f:
            f.write(buf_word.getvalue())
    except PermissionError:
        import datetime
        sufijo = datetime.datetime.now().strftime("%H%M%S")
        nombre_word = f"UL_{data['memo'].replace('/', '-')}_{sufijo}.docx"
        ruta_word = rf"{carpeta_salida}\{nombre_word}"
        with open(ruta_word, "wb") as f:
            f.write(buf_word.getvalue())
        print(f"\nNo se pudo sobrescribir el Word original (¿está abierto?). "
              f"Se guardó como: {nombre_word}")
    print(f"\nMemorando (Word) generado: {ruta_word}")

    # ── 5. Generar el Excel (Layout de cobro BBVA) ──
    data["operacion"] = operacion
    buf_excel = generate_excel(data)
    nombre_excel = build_filename(data["no_res"], data["casfim"])
    ruta_excel_out = rf"{carpeta_salida}\{nombre_excel}"
    try:
        with open(ruta_excel_out, "wb") as f:
            f.write(buf_excel.getvalue())
    except PermissionError:
        import datetime
        sufijo = datetime.datetime.now().strftime("%H%M%S")
        nombre_excel = nombre_excel.replace(".xlsx", f"_{sufijo}.xlsx")
        ruta_excel_out = rf"{carpeta_salida}\{nombre_excel}"
        with open(ruta_excel_out, "wb") as f:
            f.write(buf_excel.getvalue())
        print(f"\nNo se pudo sobrescribir el Excel original (¿está abierto?). "
              f"Se guardó como: {nombre_excel}")
    print(f"Layout (Excel) generado: {ruta_excel_out}")