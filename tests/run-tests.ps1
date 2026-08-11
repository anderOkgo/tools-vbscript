<#
.SYNOPSIS
    Suite de pruebas de regresion para tools-vbscript.

.DESCRIPTION
    VBScript no tiene un framework de tests. Esta suite usa el enfoque de
    "golden-master / characterization testing": arma carpetas de prueba (fixtures)
    aisladas, corre la logica de cada script contra ellas de forma NO interactiva,
    y compara el resultado contra lo esperado.

    Donde el script real acepta argumentos (ChangeExt.vbs), se lo llama
    directamente. Donde no (RenamerDinamico.vbs, InventarioPC.vbs), se usa una
    copia espejo en tests/mirrors/ que aisla solo la parte relevante — ver
    README.md para el motivo puntual de cada caso.

    Ver README.md en esta misma carpeta para el detalle de la metodologia y como
    extenderla cuando se toque un script nuevo.

.EXAMPLE
    powershell -File tests\run-tests.ps1
#>

$ErrorActionPreference = "Stop"
$repoRoot  = Split-Path -Parent $PSScriptRoot
$testsDir  = $PSScriptRoot
$work      = Join-Path $env:TEMP ("vbs-tests-" + [guid]::NewGuid().ToString("N"))
New-Item -ItemType Directory -Force -Path $work | Out-Null

$results = New-Object System.Collections.Generic.List[object]

function Add-Result($name, $ok, $detail) {
    $results.Add([pscustomobject]@{ Test = $name; Ok = $ok; Detail = $detail })
}

Write-Output "Carpeta de trabajo temporal: $work"
Write-Output ""

# ---------------------------------------------------------------------------
# Test 1: predicado de exclusion Windows / Program Files
# (ChangeExt.vbs, CopyScanFiles.vbs, CSFAviJpg.vbs)
# ---------------------------------------------------------------------------
Write-Output "=== Test 1: predicado de exclusion (ChangeExt/CopyScanFiles/CSFAviJpg) ==="
$out1 = cscript //nologo "$testsDir\predicate_test.vbs" 2>&1
$out1 | ForEach-Object { Write-Output $_ }
$failCount = -1
$failLine = $out1 | Select-String 'FAIL=(\d+)' | Select-Object -Last 1
if ($failLine) { $failCount = [int]$failLine.Matches[0].Groups[1].Value }
Add-Result "Predicado exclusion Windows/ProgramFiles" ($failCount -eq 0) "FAIL=$failCount"
Write-Output ""

# ---------------------------------------------------------------------------
# Test 2: ChangeExt.vbs - solo debe tocar archivos con la extension pedida
# ---------------------------------------------------------------------------
Write-Output "=== Test 2a: ChangeExt.vbs no debe tocar archivos de otra extension ==="
$fixA = Join-Path $work "ChangeExt_mixed"
New-Item -ItemType Directory -Force -Path $fixA, "$fixA\sub" | Out-Null
"x" | Out-File "$fixA\photo1.jpg" -Encoding ascii -NoNewline
"x" | Out-File "$fixA\photo2.JPG" -Encoding ascii -NoNewline
"x" | Out-File "$fixA\notes.txt" -Encoding ascii -NoNewline
"x" | Out-File "$fixA\readme.md" -Encoding ascii -NoNewline
"x" | Out-File "$fixA\sub\photo3.jpg" -Encoding ascii -NoNewline
"x" | Out-File "$fixA\sub\data.csv" -Encoding ascii -NoNewline

cscript //nologo "$repoRoot\ChangeExt.vbs" jpg png "$fixA" | Out-Null
$after = Get-ChildItem -Recurse $fixA -File | Select-Object -ExpandProperty Name | Sort-Object
$expected = @("data.csv", "notes.txt", "photo1.png", "photo2.png", "photo3.png", "readme.md") | Sort-Object
$ok2a = -not (Compare-Object $after $expected)
Write-Output "Resultado: $($after -join ', ')"
Write-Output "Esperado : $($expected -join ', ')"
Add-Result "ChangeExt.vbs - filtra por extension" $ok2a ($after -join ',')
Write-Output ""

Write-Output "=== Test 2b: ChangeExt.vbs, caso tipico (todo ya es .jpg) ==="
$fixB = Join-Path $work "ChangeExt_pure"
New-Item -ItemType Directory -Force -Path $fixB, "$fixB\sub" | Out-Null
"x" | Out-File "$fixB\photo1.jpg" -Encoding ascii -NoNewline
"x" | Out-File "$fixB\photo2.jpg" -Encoding ascii -NoNewline
"x" | Out-File "$fixB\sub\photo3.jpg" -Encoding ascii -NoNewline

cscript //nologo "$repoRoot\ChangeExt.vbs" jpg png "$fixB" | Out-Null
$afterB = Get-ChildItem -Recurse $fixB -File | Select-Object -ExpandProperty Name | Sort-Object
$expectedB = @("photo1.png", "photo2.png", "photo3.png") | Sort-Object
$ok2b = -not (Compare-Object $afterB $expectedB)
Write-Output "Resultado: $($afterB -join ', ')"
Add-Result "ChangeExt.vbs - caso tipico sin cambios de comportamiento" $ok2b ($afterB -join ',')
Write-Output ""

# ---------------------------------------------------------------------------
# Test 3: InventarioPC.vbs - fallback de video
# ---------------------------------------------------------------------------
Write-Output "=== Test 3: InventarioPC.vbs, fallback Win32_VideoController ==="
$out3 = cscript //nologo "$testsDir\mirrors\video_fallback_test.vbs" 2>&1
Write-Output $out3
Add-Result "InventarioPC.vbs - fallback de video" ($out3 -match 'PASS') "$out3"
Write-Output ""

# ---------------------------------------------------------------------------
# Test 4: RenamerDinamico.vbs - rename sincronico (wait=True)
# ---------------------------------------------------------------------------
Write-Output "=== Test 4: RenamerDinamico.vbs, rename sincronico ==="
$fix4 = Join-Path $work "RenamerWait"
New-Item -ItemType Directory -Force -Path $fix4 | Out-Null
"x" | Out-File "$fix4\So.txt" -Encoding ascii -NoNewline
Push-Location $fix4
$out4 = cscript //nologo "$testsDir\mirrors\wait_rename_test.vbs" 2>&1
Pop-Location
Write-Output $out4
Add-Result "RenamerDinamico.vbs - rename sincronico" ($out4 -match 'PASS') "$out4"
Write-Output ""

# ---------------------------------------------------------------------------
# Test 5: CambiarIcono.vbs - el comando ya no usa pipe entre "label" y "attrib"
# ---------------------------------------------------------------------------
Write-Output "=== Test 5: CambiarIcono.vbs, comando encadenado con & (no con pipe) ==="
$comandoLine = Select-String -Path "$repoRoot\CambiarIcono.vbs" -Pattern '^comando='
$ok5 = $comandoLine -and ($comandoLine.Line -match '&\s*attrib') -and ($comandoLine.Line -notmatch '\|\s*attrib')
Write-Output $comandoLine.Line
Add-Result "CambiarIcono.vbs - comando sin pipe" $ok5 $comandoLine.Line
Write-Output ""

# ---------------------------------------------------------------------------
# Resumen
# ---------------------------------------------------------------------------
Write-Output "================= RESUMEN ================="
$results | ForEach-Object {
    $mark = if ($_.Ok) { "PASS" } else { "FAIL" }
    Write-Output ("{0,-6} {1}" -f $mark, $_.Test)
}
$failed = $results | Where-Object { -not $_.Ok }
Write-Output "=============================================="

Remove-Item $work -Recurse -Force -ErrorAction SilentlyContinue

if ($failed) {
    Write-Output "$($failed.Count) prueba(s) fallaron."
    exit 1
} else {
    Write-Output "Todas las pruebas pasaron ($($results.Count))."
    exit 0
}
