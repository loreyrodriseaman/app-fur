# Rellena la plantilla FUR original (.doc) con Microsoft Word, para conservar el formato exacto.
# Uso: powershell -File llenar_doc_word.ps1 <plantilla.doc> <valores.json> <salida.doc>
param([string]$Plantilla, [string]$Valores, [string]$Salida)
$ErrorActionPreference = 'Stop'
$datos = Get-Content -Raw -Encoding UTF8 $Valores | ConvertFrom-Json
$w = New-Object -ComObject Word.Application
$w.Visible = $false
$w.DisplayAlerts = 0
try {
    $d = $w.Documents.Open($Plantilla, $false, $false, $false)
    $prot = $d.ProtectionType
    if ($prot -ne -1) { try { $d.Unprotect() } catch {} }
    $n = $d.FormFields.Count
    if ($n -ne [int]$datos.total) { throw "CAMPOS_DISTINTOS: Word ve $n campos y la app esperaba $($datos.total)" }
    foreach ($c in $datos.campos) {
        $ff = $d.FormFields.Item([int]$c.i + 1)
        if ($c.tipo -eq 'casilla') {
            if ($ff.Type -ne 71) { throw "TIPO_DISTINTO en campo $($c.i)" }
            $ff.CheckBox.Value = [bool]$c.v
        } else {
            if ($ff.Type -ne 70) { throw "TIPO_DISTINTO en campo $($c.i)" }
            try { $ff.TextInput.Width = 0 } catch {}
            $t = ([string]$c.v) -replace "`r`n", "`n" -replace "`n", [string][char]11
            if ($t.Length -le 255) { $ff.Result = $t }
            else { $ff.Range.Fields.Item(1).Result.Text = $t }
        }
    }
    if ($prot -ne -1) { try { $d.Protect($prot, $true) } catch {} }
    try { $d.SaveAs2($Salida, 0) } catch { $d.SaveAs([ref]$Salida, [ref]0) }
    $d.Close($false)
    Write-Output "OK"
} finally {
    $w.Quit()
}
