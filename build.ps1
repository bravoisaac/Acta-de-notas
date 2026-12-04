$ErrorActionPreference = 'Stop'
Set-Location -LiteralPath $PSScriptRoot
$taskPython = Join-Path $PSScriptRoot '.venv\Scripts\python.exe'
if (-not (Test-Path -LiteralPath $taskPython)) {
    throw 'Primero crea el entorno Python e instala requirements-build.txt. Consulta LEEME.md.'
}
$taskTcl = Join-Path $PSScriptRoot 'runtime\tcl'
if (Test-Path -LiteralPath (Join-Path $taskTcl 'tcl8.6\init.tcl')) {
    $env:TCL_LIBRARY = Join-Path $taskTcl 'tcl8.6'
    $env:TK_LIBRARY = Join-Path $taskTcl 'tk8.6'
}
& $taskPython -m unittest discover -s tests -v
if ($LASTEXITCODE -ne 0) { throw 'Las pruebas fallaron.' }
& $taskPython -m PyInstaller --noconfirm --clean --onefile --windowed --name 'Actas de notas' app.py
if ($LASTEXITCODE -ne 0) { throw 'No se pudo generar la aplicación.' }
Copy-Item -LiteralPath (Join-Path $PSScriptRoot 'LEEME.md') -Destination (Join-Path $PSScriptRoot 'dist\LEEME.md')
Write-Output 'Aplicación lista en dist\Actas de notas.exe'
