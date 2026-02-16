# Activar entorno virtual y ejecutar el procesador de CFDI
$ErrorActionPreference = "Stop"
$scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
Set-Location $scriptDir

if (-not (Test-Path ".venv")) {
    Write-Host "Creando entorno virtual..."
    python -m venv .venv
}

Write-Host "Activando entorno virtual..."
.\.venv\Scripts\Activate.ps1

# Instalar dependencias si faltan (idempotente)
Write-Host "Comprobando dependencias..."
pip install -q -r requirements.txt

Write-Host "Ejecutando procesar_cfdi.py..."
python procesar_cfdi.py
