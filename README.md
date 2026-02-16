# SatScanner - Procesador de CFDI México

Este proyecto lee archivos XML CFDI (Comprobantes Fiscales Digitales por Internet) de México, extrae los datos a formato JSON y genera un archivo Excel con la información organizada.

## Características

- Lee todos los archivos XML CFDI de la carpeta `source_xml`
- Extrae los datos a formato JSON bruto
- Genera un archivo Excel con 2 pestañas:
  - **Detalle de Factura**: Información general de cada factura
  - **Productos**: Listado detallado de productos/conceptos de cada factura

## Entorno Python (recomendado)

Crea y usa un entorno virtual en la carpeta del proyecto:

**Windows (PowerShell):**
```powershell
cd D:\python\SatScanner
python -m venv .venv
.\.venv\Scripts\Activate.ps1
pip install -r requirements.txt
```

**Windows (CMD):**
```cmd
cd D:\python\SatScanner
python -m venv .venv
.venv\Scripts\activate.bat
pip install -r requirements.txt
```

Luego ejecuta el script con el entorno activado:
```bash
python procesar_cfdi.py
```

## Instalación sin entorno virtual

```bash
pip install -r requirements.txt
```

## Uso

Coloca tus archivos XML CFDI en la carpeta `Dic_2025` (o la que uses) y ejecuta:

```bash
python procesar_cfdi.py
```

El script generará:
- `output.json`: Archivo JSON con todos los datos extraídos
- `output.xlsx`: Archivo Excel con las 2 pestañas mencionadas

## Estructura del Proyecto

```
SatScanner/
├── source_xml/          # Carpeta con archivos XML CFDI
├── procesar_cfdi.py     # Script principal
├── requirements.txt     # Dependencias
└── README.md           # Este archivo
```
