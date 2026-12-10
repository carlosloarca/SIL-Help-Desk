# Publica SILHD.Api y la instala (o actualiza) como servicio de Windows.
# Ejecutar como administrador desde la raíz del repo:
#   powershell -ExecutionPolicy Bypass -File api\instalar-servicio.ps1
param(
    [string]$Destino = 'C:\SIL\SILHD.Api',
    [string]$Servicio = 'SILHD.Api'
)
$ErrorActionPreference = 'Stop'
$proyecto = Join-Path $PSScriptRoot 'SILHD.Api\SILHD.Api.csproj'

$svc = Get-Service -Name $Servicio -ErrorAction SilentlyContinue
if ($svc -and $svc.Status -eq 'Running') { Stop-Service $Servicio; Start-Sleep -Seconds 2 }

# appsettings.Local.json no se publica (CopyToPublishDirectory=Never): se conserva el que ya esté en $Destino.
dotnet publish $proyecto -c Release -o $Destino --nologo
if ($LASTEXITCODE -ne 0) { throw 'Falló la compilación.' }

if (-not (Test-Path (Join-Path $Destino 'appsettings.Local.json'))) {
    Write-Warning "Falta $Destino\appsettings.Local.json (copiar de appsettings.Local.ejemplo.json y llenar)."
}

$exe = Join-Path $Destino 'SILHD.Api.exe'
if (-not $svc) {
    New-Service -Name $Servicio -BinaryPathName "`"$exe`"" -DisplayName 'SIL Help Desk - API del portal' `
        -Description 'API del portal de soporte SIL (Wix). Solo escucha en 127.0.0.1.' -StartupType Automatic | Out-Null
    sc.exe failure $Servicio reset= 86400 actions= restart/60000/restart/60000/restart/300000 | Out-Null
}
Start-Service $Servicio
Get-Service $Servicio
