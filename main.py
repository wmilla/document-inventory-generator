
"""
Gestor de índices documentales

Descripción:
    Genera un inventario de los archivos contenidos
    en una carpeta y sus subcarpetas.

Versión: 2.0
"""

# ==================================================
# 1. IMPORTACIÓN DE LIBRERÍAS
# ==================================================

from pathlib import Path
from datetime import datetime
from os.path import isreserved

import pandas as pd

from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter


# ==================================================
# 2. CONFIGURACIÓN GENERAL
# ==================================================

CARPETA_SALIDA = Path.home() / "Downloads" / "Indices_Documentales"

COLUMNAS = [
    "Archivo",
    "Nombre",
    "Extensión",
    "Carpeta",
    "Tamaño_MB",
    "Fecha_modificación",
    "Ruta_completa"
]


# ==================================================
# 3. SOLICITAR RUTA DE ORIGEN
# ==================================================

def solicitar_ruta() -> Path:
    """Solicita y devuelve una ruta de carpeta válida."""

    while True:

        entrada = input("Ingrese la ruta de la carpeta: ")
        entrada = entrada.strip().strip('"')

        if not entrada:
            print("Debe ingresar una ruta.")
            continue

        ruta = Path(entrada)

        if ruta.is_dir():
            return ruta.resolve()

        print("La carpeta no existe o no es válida.")


# ==================================================
# 4. EXTRAER INFORMACIÓN DE LOS ARCHIVOS
# ==================================================

def extraer_archivos(ruta: Path) -> list[dict]:
    """Recorre las subcarpetas y extrae los metadatos."""

    registros = []

    for elemento in ruta.rglob("*"):

        try:

            # Ignorar carpetas
            if not elemento.is_file():
                continue

            # Ignorar archivos temporales de Office
            if elemento.name.startswith("~$"):
                continue

            # Obtener metadatos
            datos = elemento.stat()

            # Construir un diccionario por archivo
            registro = {
                "Archivo": elemento.name,
                "Nombre": elemento.stem,
                "Extensión": elemento.suffix.lower(),
                "Carpeta": str(
                    elemento.parent.relative_to(ruta)
                ),
                "Tamaño_MB": round(
                    datos.st_size / 1_000_000, 3
                ),
                "Fecha_modificación": datetime.fromtimestamp(
                    datos.st_mtime
                ),
                "Ruta_completa": str(elemento.resolve())
            }

            registros.append(registro)

        except OSError as error:
            print(f"No se pudo procesar: {elemento}")
            print(f"Motivo: {error}")

    return registros


# ==================================================
# 5. SOLICITAR NOMBRE DEL REPORTE
# ==================================================

def solicitar_nombre_excel() -> Path:
    """Solicita un nombre válido para el reporte Excel."""

    while True:

        nombre = input(
            "Ingrese el nombre del reporte Excel: "
        ).strip()

        if not nombre:
            print("Debe ingresar un nombre.")
            continue

        # Validar el nombre ingresado
        caracteres_invalidos = '<>:"/\\|?*'

        if (
            any(c in nombre for c in caracteres_invalidos)
            or isreserved(nombre)
            or nombre in (".", "..")
        ):
            print("El nombre no es válido en Windows.")
            continue
      
        # Agregar o normalizar la extensión
        if nombre.lower().endswith(".xlsx"):
            nombre = nombre[:-5] + ".xlsx"
        else:
            nombre += ".xlsx"

        if nombre == ".xlsx" or isreserved(nombre):
            print("Ingrese un nombre válido.")
            continue

        ruta_excel = CARPETA_SALIDA / nombre

        # Evitar sobrescribir reportes existentes
        if ruta_excel.exists():
            print("Ya existe un reporte con ese nombre.")
            continue

        return ruta_excel


# ==================================================
# 6. CONSTRUIR EL DATAFRAME
# ==================================================

def construir_dataframe(registros: list[dict]) -> pd.DataFrame:
    """Convierte, ordena y numera los registros."""

    df = pd.DataFrame(registros, columns=COLUMNAS)

    # Ordenar por carpeta y nombre del archivo
    df = df.sort_values(
        by=["Carpeta", "Archivo"]
    ).reset_index(drop=True)

    # Insertar numeración correlativa
    df.insert(0, "N°", range(1, len(df) + 1))

    return df


# ==================================================
# 7. APLICAR FORMATO AL EXCEL
# ==================================================

def aplicar_formato(hoja) -> None:
    """Aplica formato, filtros e hipervínculos."""

    # Formato de encabezados
    for celda in hoja[1]:

        celda.font = Font(
            bold=True,
            color="FFFFFF"
        )

        celda.fill = PatternFill(
            fill_type="solid",
            fgColor="1F4E78"
        )

        celda.alignment = Alignment(
            horizontal="center",
            vertical="center"
        )

    # Altura de encabezados
    hoja.row_dimensions[1].height = 25

    # Congelar la primera fila
    hoja.freeze_panes = "A2"

    # Activar filtros
    hoja.auto_filter.ref = hoja.dimensions

    # Configurar anchos de columnas
    anchos = [8, 55, 50, 15, 50, 15, 23, 80]

    for indice, ancho in enumerate(anchos, start=1):

        letra = get_column_letter(indice)

        hoja.column_dimensions[letra].width = ancho

    # Aplicar formato a cada registro
    for fila in range(2, hoja.max_row + 1):

        # Formato numérico del tamaño
        hoja.cell(fila, 6).number_format = "0.000"

        # Formato de fecha y hora
        hoja.cell(fila, 7).number_format = "dd/mm/yyyy hh:mm"

        # Evitar interpretar nombres como fórmulas
        for columna in (2, 3, 4, 5, 8):

            celda = hoja.cell(fila, columna)

            if isinstance(celda.value, str):
                celda.data_type = "s"

        # Obtener la ruta completa del documento
        ruta_archivo = hoja.cell(fila, 8).value

        # Crear hipervínculo en el nombre del archivo
        celda_archivo = hoja.cell(fila, 2)

        celda_archivo.hyperlink = Path(ruta_archivo).as_uri()

        celda_archivo.font = Font(
            color="0563C1",
            underline="single"
        )


# ==================================================
# 8. GENERAR REPORTE EXCEL
# ==================================================

def generar_excel(df: pd.DataFrame, ruta_excel: Path) -> None:
    """Exporta el DataFrame a un Excel con formato."""

    # El modo xb crea el archivo sin sobrescribir otro
    with ruta_excel.open("xb") as archivo:

        try:

            with pd.ExcelWriter(
                archivo,
                engine="openpyxl"
            ) as writer:

                # Exportar el inventario
                df.to_excel(
                    writer,
                    sheet_name="Inventario",
                    index=False
                )

                # Obtener la hoja generada
                hoja = writer.sheets["Inventario"]

                # Aplicar formato profesional
                aplicar_formato(hoja)

        except Exception:

            # Eliminar el reporte incompleto si ocurre un error
            archivo.close()
            ruta_excel.unlink(missing_ok=True)

            raise


# ==================================================
# 9. FUNCIÓN PRINCIPAL
# ==================================================

def main() -> None:
    """Coordina la ejecución de todo el programa."""

    print("=" * 60)
    print("DOCUMENT INVENTORY GENERATOR")
    print("Versión 2.0")
    print("=" * 60)

    try:

        # Crear la carpeta de salida
        CARPETA_SALIDA.mkdir(
            parents=True,
            exist_ok=True
        )

        # Solicitar carpeta de origen
        ruta_origen = solicitar_ruta()

        print("\nExtrayendo información de los archivos...")

        # Extraer información
        registros = extraer_archivos(ruta_origen)

        if not registros:
            print("No se encontraron archivos para procesar.")
            return

        print(f"Total de archivos encontrados: {len(registros)}")

        # Solicitar nombre del reporte
        ruta_excel = solicitar_nombre_excel()

        # Construir DataFrame
        df = construir_dataframe(registros)

        # Generar Excel
        generar_excel(df, ruta_excel)

        # Mostrar resumen
        print("\n" + "=" * 60)
        print("REPORTE GENERADO CORRECTAMENTE")
        print("=" * 60)

        print(f"Total de archivos: {len(df)}")
        print(f"Nombre del reporte: {ruta_excel.name}")
        print(f"Ubicación: {ruta_excel}")

        print(
            f"Tamaño total inventariado: "
            f"{df['Tamaño_MB'].sum():,.3f} MB"
        )

    except KeyboardInterrupt:
        print("\nOperación cancelada por el usuario.")

    except PermissionError:
        print("\nError: no tiene permisos suficientes.")

    except FileExistsError:
        print("\nError: el reporte ya existe.")

    except Exception as error:
        print(f"\nError inesperado: {error}")


# ==================================================
# 10. PUNTO DE ENTRADA DEL PROGRAMA
# ==================================================

if __name__ == "__main__":
    main()
























