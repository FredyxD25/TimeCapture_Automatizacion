<#
  Desinstala Planificador Outlook: quita los accesos directos
  y la carpeta de la aplicación, incluido su Python privado (carpeta python).
  Un Python instalado aparte (por ejemplo, por la versión 1.0.3 o anteriores) no se toca.
  Antes pregunta si guardar tus datos (catálogo, etiquetas aprendidas, respaldos) en Documentos.
#>
$ErrorActionPreference = "Continue"
$Destino = Split-Path -Parent $PSScriptRoot
$Planificador = Join-Path $Destino "planificador"

# Protección: nunca desinstalar desde la carpeta del código fuente (tiene .git o el código de la interfaz)
if ((Test-Path (Join-Path $Destino ".git")) -or (Test-Path (Join-Path $Planificador "web\src"))) {
    Write-Host "Esta es la carpeta del código fuente, no una instalación. No se borra nada." -ForegroundColor Yellow
    Read-Host "Presiona Enter para cerrar"
    exit 1
}

Write-Host "Desinstalar Planificador Outlook (por FredyxD25)" -ForegroundColor White
Write-Host "Carpeta: $Destino"
Write-Host ""
if ((Read-Host "¿Seguro que quieres desinstalarlo? (s/n)") -notmatch "^[sSyY]") { exit 0 }

if ((Read-Host "¿Guardar tus datos (catálogo, etiquetas aprendidas y respaldos) en Documentos? (s/n)") -match "^[sSyY]") {
    $copia = Join-Path ([Environment]::GetFolderPath("MyDocuments")) "Planificador Outlook - datos $(Get-Date -Format yyyyMMdd_HHmmss)"
    New-Item -ItemType Directory -Force $copia | Out-Null
    foreach ($n in @("catalogo.json", "reglas_etiquetas.json", "etiquetas_aprendidas.json", "respaldos")) {
        $ruta = Join-Path $Planificador $n
        if (Test-Path $ruta) { Copy-Item $ruta $copia -Recurse -Force }
    }
    Write-Host "Datos guardados en: $copia" -ForegroundColor Green
}

Remove-Item (Join-Path ([Environment]::GetFolderPath("Desktop")) "Planificador Outlook.lnk") -Force -ErrorAction SilentlyContinue
Remove-Item (Join-Path ([Environment]::GetFolderPath("Programs")) "Planificador Outlook") -Recurse -Force -ErrorAction SilentlyContinue
# Solo limpia la entrada que dejaban las versiones 1.0.0-1.0.2, si existe
$viejo = "HKCU:\Software\Microsoft\Windows\CurrentVersion\Uninstall\PlanificadorOutlook"
if (Test-Path $viejo) { Remove-Item $viejo -Recurse -Force -ErrorAction SilentlyContinue }

Set-Location $env:TEMP
# Solo se borra lo que instaló el paquete; la carpeta se quita únicamente si queda vacía
# (por si se instaló con /destino: en una carpeta que tiene otras cosas)
foreach ($n in @("planificador", "instalador", "python", "time_capture.py", "festivos.py", "__pycache__")) {
    $ruta = Join-Path $Destino $n
    if (Test-Path $ruta) { Remove-Item $ruta -Recurse -Force -ErrorAction SilentlyContinue }
}
if ((Test-Path $Destino) -and -not (Get-ChildItem $Destino -Force -ErrorAction SilentlyContinue)) {
    Remove-Item $Destino -Force -ErrorAction SilentlyContinue
}
if (Test-Path (Join-Path $Destino "planificador")) {
    Write-Host "No se pudo borrar toda la carpeta (¿la aplicación está abierta?). Ciérrala y borra: $Destino" -ForegroundColor Yellow
} else {
    Write-Host "Planificador Outlook se desinstaló." -ForegroundColor Green
}
Read-Host "Presiona Enter para cerrar"
