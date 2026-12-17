# XML Credit Notes Analyzer

Herramienta local en Python para recorrer una carpeta y sus subcarpetas, identificar CFDI de egreso (`TipoDeComprobante="E"`) y generar una relación de notas de crédito.

## Datos extraídos

- Folio del comprobante.
- UUID de la nota de crédito.
- Nombre del emisor.
- Fecha.
- Importe total.
- UUID de la(s) factura(s) relacionada(s).

## Requisitos

- Windows.
- Python 3.10 o posterior.
- Dependencias indicadas en `requirements.txt`.

## Instalación

Abre PowerShell en la carpeta del proyecto y ejecuta:

```powershell
py -m venv .venv
.\.venv\Scripts\Activate.ps1
py -m pip install -r requirements.txt
```

## Uso

Ejecuta:

```powershell
py .\src\analizador_notas_credito.py
```

Selecciona la carpeta que contiene los XML. El programa también revisa sus subcarpetas.

Los archivos `notas_credito.xlsx` y `notas_credito.csv` se guardan dentro de la carpeta seleccionada. El Excel incluye filtros y encabezados fijos.

## Consideraciones

- El programa procesa localmente los XML; no los carga a internet ni a ningún servidor.
- Los XML que no puedan leerse se reportan en la consola y se omiten.
- El programa identifica comprobantes de egreso por el atributo `TipoDeComprobante="E"`. No determina por sí solo si una nota de crédito está totalmente aplicada o si queda un saldo disponible.
- Conserva los XML originales y trabaja sobre copias cuando sea posible.
- No publiques XML reales, UUID, RFC, nombres de clientes/proveedores ni reportes con información fiscal en este repositorio.

## Licencia

Este proyecto se publica bajo la licencia MIT. Consulta el archivo `LICENSE`.
