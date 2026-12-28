<#
.SYNOPSIS
Installs all NextSem VBA / LibreOffice Basic lessons (lessons/*.bas) directly
into LibreOffice's "My Macros -> Standard" library so they can be run/edited
inside LibreOffice Writer via Tools -> Macros -> Run Macro / Organize Macros.
#>

param(
    [switch]$Restart
)

$ErrorActionPreference = "Stop"

$repoDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$lessonsDir = Join-Path $repoDir "lessons"
$stdDir = Join-Path $env:APPDATA "LibreOffice\4\user\basic\Standard"
$xlbPath = Join-Path $stdDir "script.xlb"

if (-not (Test-Path $stdDir)) {
    New-Item -ItemType Directory -Path $stdDir -Force | Out-Null
}

function Escape-XmlContent {
    param([string]$Text)
    $t = $Text -replace '&', '&amp;'
    $t = $t -replace '<', '&lt;'
    $t = $t -replace '>', '&gt;'
    $t = $t -replace '"', '&quot;'
    $t = $t -replace "'", '&apos;'
    return $t
}

function ConvertTo-ModuleName {
    param([string]$BaseName)
    # e.g. "01-writer-insert-first-text" -> "Lesson01_WriterInsertFirstText"
    $parts = $BaseName -split '-'
    $num = $parts[0]
    $rest = ($parts[1..($parts.Length - 1)] | ForEach-Object {
        if ($_.Length -gt 0) { $_.Substring(0,1).ToUpper() + $_.Substring(1) }
    }) -join ''
    return "Lesson${num}_${rest}"
}

$existingModules = [System.Collections.Generic.List[string]]::new()
if (Test-Path $xlbPath) {
    [xml]$xlbXml = Get-Content -Raw -Encoding UTF8 $xlbPath
    foreach ($el in $xlbXml.library.element) {
        $name = $el.GetAttribute("name", "http://openoffice.org/2000/library")
        if (-not $name) { $name = $el.name }
        if ($name -and ($name -notlike "Lesson*")) {
            $existingModules.Add($name)
        }
    }
}

$addedModules = [System.Collections.Generic.List[string]]::new()
$basFiles = Get-ChildItem $lessonsDir -Recurse -Filter "*.bas" | Where-Object { $_.BaseName -match '^\d{2}-' } | Sort-Object Name

foreach ($file in $basFiles) {
    $modName = ConvertTo-ModuleName -BaseName $file.BaseName
    $rawCode = (Get-Content -Raw -Encoding UTF8 $file.FullName).TrimEnd()
    $escaped = Escape-XmlContent -Text $rawCode

    $xbaContent = @"
<?xml version="1.0" encoding="UTF-8"?>
<!DOCTYPE script:module PUBLIC "-//OpenOffice.org//DTD OfficeDocument 1.0//EN" "module.dtd">
<script:module xmlns:script="http://openoffice.org/2000/script" script:name="$modName" script:language="StarBasic" script:moduleType="normal">$escaped
</script:module>
"@
    $xbaPath = Join-Path $stdDir "$modName.xba"
    [System.IO.File]::WriteAllText($xbaPath, $xbaContent, [System.Text.UTF8Encoding]::new($false))
    $addedModules.Add($modName)
}

$allModules = @($existingModules) + @($addedModules)
$elementsXml = ($allModules | ForEach-Object { " <library:element library:name=`"$_`"/>" }) -join "`n"

$xlbOut = @"
<?xml version="1.0" encoding="UTF-8"?>
<!DOCTYPE library:library PUBLIC "-//OpenOffice.org//DTD OfficeDocument 1.0//EN" "library.dtd">
<library:library xmlns:library="http://openoffice.org/2000/library" library:name="Standard" library:readonly="false" library:passwordprotected="false">
$elementsXml
</library:library>
"@

[System.IO.File]::WriteAllText($xlbPath, $xlbOut, [System.Text.UTF8Encoding]::new($false))

Write-Host "Installed $($addedModules.Count) LibreOffice Basic modules into: $stdDir" -ForegroundColor Green
if ($Restart) {
    $procs = Get-Process soffice.bin,soffice -ErrorAction SilentlyContinue
    $exe = ($procs | Select-Object -First 1).Path
    if ($exe) { $exe = $exe -replace 'soffice\.bin$', 'soffice.exe' }
    if (-not $exe -or -not (Test-Path $exe)) { $exe = "C:\Program Files\LibreOffice\program\soffice.exe" }
    if ($procs) {
        $procs | ForEach-Object { $_.CloseMainWindow() | Out-Null }
        Start-Sleep -Seconds 3
        Stop-Process -Name soffice,soffice.bin -Force -ErrorAction SilentlyContinue
        Start-Sleep -Seconds 1
    }
    $backupDir = Join-Path $env:APPDATA "LibreOffice\4\user\backup"
    if (Test-Path $backupDir) { Remove-Item (Join-Path $backupDir "*.*") -Force -ErrorAction SilentlyContinue }
    if (Test-Path $exe) {
        Start-Process $exe "--norestore --writer"
        Write-Host "Restarted LibreOffice Writer cleanly (--norestore, window size preserved)!" -ForegroundColor Cyan
    }
} elseif (Get-Process soffice* -ErrorAction SilentlyContinue) {
    Write-Host "NOTE: LibreOffice is running. Close & reopen Writer (or run with -Restart) to reload your edited macros." -ForegroundColor Yellow
}
