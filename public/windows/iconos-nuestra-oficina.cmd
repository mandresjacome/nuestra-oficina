@echo off
title Nuestra Oficina
set "NUESTRA_OFICINA=%~f0"
powershell -NoProfile -Command "& ([scriptblock]::Create(([IO.File]::ReadAllText($env:NUESTRA_OFICINA) -split '(?m)^# PowerShell\r?$')[1])) %*"
pause
exit /b
# PowerShell
# Gives Word, Excel and PowerPoint files the icon of the program that opens them.
# A web page cannot do it: the browser registers its file types without an icon,
# and they show up blank. The icon used is the one the browser itself keeps for
# the installed program. Only this user's registry changes.
#   -Quitar   puts back what the browser wrote.
#   -WhatIf   shows what it would do, changing nothing.
[CmdletBinding(SupportsShouldProcess)]
param([switch]$Quitar)
$ErrorActionPreference = 'Stop'

$pagina = 'https://nuestra-oficina.pages.dev'
$programas = 'Nuestros Textos', 'Nuestras Cuentas', 'Nuestras Láminas'

# Chrome and Edge name the file type differently on every computer.
$tipos = @(Get-ChildItem 'HKCU:\Software\Classes' | Where-Object {
  $_.PSChildName -match '^(Chrome|MSEdge)\.\d+$' -and $_.GetValue('FileExtensions')
} | ForEach-Object {
  $nombre = (Get-ItemProperty "$($_.PSPath)\Application" -ErrorAction SilentlyContinue).ApplicationName
  $programa = $programas | Where-Object { "$nombre" -like "$_*" }
  if ($programa) {
    $orden = (Get-ItemProperty "$($_.PSPath)\shell\open\command" -ErrorAction SilentlyContinue).'(default)'
    $icono = if ($orden -match '^"([^"]+)\.exe"') { "$($Matches[1]).ico" }
    [pscustomobject]@{ Clave = $_.PSPath; Tipo = $_.PSChildName; Programa = $programa; Icono = $icono }
  }
})

Write-Host ''
if ($tipos.Count -eq 0) {
  Write-Host 'Todavía no hay ninguna aplicación de Nuestra Oficina instalada.'
  Write-Host 'Instálalas desde la página, con Chrome o Edge, y vuelve a abrir este archivo.'
  if ($PSCmdlet.ShouldProcess($pagina, 'Abrir la página')) { Start-Process $pagina }
  return
}

foreach ($tipo in $tipos) {
  if ($Quitar) { $valor = ',0' }
  elseif ($tipo.Icono -and (Test-Path -LiteralPath $tipo.Icono)) { $valor = "$($tipo.Icono),0" }
  else {
    Write-Host "  $($tipo.Programa): no se encontró su ícono. Ábrela una vez y repite."
    continue
  }
  if ($PSCmdlet.ShouldProcess("$($tipo.Tipo)\DefaultIcon ($($tipo.Programa))", "Poner $valor")) {
    New-Item "$($tipo.Clave)\DefaultIcon" -Value $valor -Force | Out-Null
    Write-Host "  $($tipo.Programa): $(if ($Quitar) { 'ícono quitado' } else { 'ícono puesto' })"
  }
}
if (-not $Quitar) {
  $programas | Where-Object { $_ -notin $tipos.Programa } | ForEach-Object {
    Write-Host "  ${_}: no está instalada. Si la instalas después, abre este archivo otra vez."
  }
}

# Tells Explorer to draw the icons again.
if ($PSCmdlet.ShouldProcess('Explorador de archivos', 'Actualizar los íconos')) {
  $shell = Add-Type -Name Shell -Namespace NuestraOficina -PassThru -MemberDefinition @'
[DllImport("shell32.dll")]
public static extern void SHChangeNotify(int evento, uint opciones, IntPtr a, IntPtr b);
'@
  $shell::SHChangeNotify(0x08000000, 0, [IntPtr]::Zero, [IntPtr]::Zero)
  Write-Host ''
  Write-Host 'Listo.'
  if (-not $Quitar) {
    Write-Host 'El ícono sale en los archivos que se abren con estas aplicaciones. Para'
    Write-Host 'escogerlas: clic derecho en un archivo, Abrir con, Elegir otra aplicación,'
    Write-Host 'la aplicación, Siempre. Se hace una vez con Word, otra con Excel y otra con'
    Write-Host 'PowerPoint.'
  }
}
