from pathlib import Path
import xml.etree.ElementTree as ET
import pandas as pd
from tkinter import Tk, filedialog


def obtener_nombre_etiqueta(tag):
    """Devuelve el nombre de la etiqueta XML sin su namespace."""
    return tag.rsplit("}", 1)[-1]


def procesar_xml(archivo):
    """Extrae los datos principales de un CFDI de egreso (nota de credito)."""
    root = ET.parse(archivo).getroot()

    # En CFDI, TipoDeComprobante='E' identifica un comprobante de egreso.
    if root.attrib.get("TipoDeComprobante") != "E":
        return None

    folio = root.attrib.get("Folio", "")
    laboratorio = ""
    uuid_nota = ""
    facturas_relacionadas = []

    # Se recorre el XML una sola vez para localizar emisor, timbre y relaciones.
    for elemento in root.iter():
        etiqueta = obtener_nombre_etiqueta(elemento.tag)

        if etiqueta == "Emisor":
            laboratorio = elemento.attrib.get("Nombre", "")
        elif etiqueta == "TimbreFiscalDigital":
            uuid_nota = elemento.attrib.get("UUID", "")
        elif etiqueta == "CfdiRelacionado":
            uuid = elemento.attrib.get("UUID", "")
            if uuid:
                facturas_relacionadas.append(uuid)

    return {
        "Folio": folio,
        "UUID_Nota_Credito": uuid_nota,
        "Laboratorio": laboratorio,
        "Fecha": root.attrib.get("Fecha", ""),
        "Importe": root.attrib.get("Total", ""),
        "Factura_Relacionada": ", ".join(facturas_relacionadas),
    }


def seleccionar_carpeta():
    """Abre un selector para que cada usuario elija dónde están sus XML."""
    ventana = Tk()
    ventana.withdraw()
    ventana.attributes("-topmost", True)
    carpeta = filedialog.askdirectory(title="Selecciona la carpeta que contiene los XML")
    ventana.destroy()
    return Path(carpeta) if carpeta else None


def generar_excel(df, archivo_salida):
    """Genera un Excel con filtros, encabezados fijos y formatos legibles."""
    with pd.ExcelWriter(archivo_salida, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="Notas_Credito", index=False)
        ws = writer.sheets["Notas_Credito"]

        if ws.max_row >= 1:
            ws.auto_filter.ref = ws.dimensions
        ws.freeze_panes = "A2"

        # Los índices corresponden a las columnas Fecha (D) e Importe (E).
        for celda in ws["D"][1:]:
            celda.number_format = "dd/mm/yyyy"
        for celda in ws["E"][1:]:
            celda.number_format = '$#,##0.00'

        # Ajusta el ancho para facilitar la lectura sin hacer columnas enormes.
        anchos = {"A": 16, "B": 40, "C": 32, "D": 14, "E": 16, "F": 48}
        for columna, ancho in anchos.items():
            ws.column_dimensions[columna].width = ancho


def main():
    print("ANALIZADOR DE NOTAS DE CREDITO XML")
    carpeta_xml = seleccionar_carpeta()

    if carpeta_xml is None:
        print("No se seleccionó ninguna carpeta. Proceso cancelado.")
        return

    archivos = sorted(carpeta_xml.rglob("*.xml"))
    print(f"\nCarpeta seleccionada: {carpeta_xml}")
    print(f"XML encontrados: {len(archivos)}")

    filas = []
    errores = []

    for numero, archivo in enumerate(archivos, start=1):
        try:
            resultado = procesar_xml(archivo)
            if resultado is not None:
                filas.append(resultado)
        except (ET.ParseError, OSError, PermissionError) as error:
            errores.append((archivo.name, str(error)))
        except Exception as error:
            errores.append((archivo.name, str(error)))

        if numero % 500 == 0:
            print(f"Revisados: {numero}/{len(archivos)}")

    columnas = [
        "Folio",
        "UUID_Nota_Credito",
        "Laboratorio",
        "Fecha",
        "Importe",
        "Factura_Relacionada",
    ]
    df = pd.DataFrame(filas, columns=columnas)

    if not df.empty:
        df["Fecha"] = pd.to_datetime(df["Fecha"], errors="coerce")
        df["Importe"] = pd.to_numeric(df["Importe"], errors="coerce")
        df = df.sort_values("Fecha", na_position="last")

    # Los resultados se guardan en la carpeta seleccionada.
    archivo_xlsx = carpeta_xml / "notas_credito.xlsx"
    archivo_csv = carpeta_xml / "notas_credito.csv"

    if df.empty:
        print("\nNo se encontraron notas de credito válidas.")
    else:
        generar_excel(df, archivo_xlsx)
        df.to_csv(archivo_csv, index=False, encoding="utf-8-sig")
        print(f"\nNotas de CREdito encontradas: {len(df)}")
        print(f"Excel generado: {archivo_xlsx}")
        print(f"CSV generado: {archivo_csv}")

    print(f"Archivos con errores de lectura: {len(errores)}")
    if errores:
        print("\nPrimeros errores encontrados:")
        for nombre, detalle in errores[:20]:
            print(f"- {nombre}: {detalle}")
        if len(errores) > 20:
            print(f"... y {len(errores) - 20} errores más.")

    print("\nProceso terminado.")


if __name__ == "__main__":
    main()
