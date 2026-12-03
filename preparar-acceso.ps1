$ErrorActionPreference = 'Stop'
Set-Location -LiteralPath $PSScriptRoot
$taskPython = Join-Path $PSScriptRoot '.venv\Scripts\pythonw.exe'
if (-not (Test-Path -LiteralPath $taskPython)) {
    throw 'No está preparado el entorno de la app. Consulta LEEME.md.'
}
$taskShell = New-Object -ComObject WScript.Shell
$taskShortcut = $taskShell.CreateShortcut((Join-Path $PSScriptRoot 'Actas de notas.lnk'))
$taskShortcut.TargetPath = $taskPython
$taskShortcut.Arguments = '"' + (Join-Path $PSScriptRoot 'app.py') + '"'
$taskShortcut.WorkingDirectory = $PSScriptRoot
$taskShortcut.Description = 'Buscar notas por matricula y completar una copia del acta'
$taskShortcut.Save()
Write-Output 'Acceso directo preparado: Actas de notas.lnk'
