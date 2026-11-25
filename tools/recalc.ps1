# Rillogarit nje Excel me Excel (COM) dhe numero qelizat me gabim formulash. Perdorimi: recalc.ps1 -Path <xlsx>
param([string]$Path)
$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false
$xl.DisplayAlerts = $false
try {
    $wb = $xl.Workbooks.Open($Path)
    $xl.CalculateFull()
    $errs = 0
    foreach ($ws in $wb.Worksheets) {
        foreach ($c in $ws.UsedRange.Cells) {
            if ($c.HasFormula -and ($c.Text -like '#*') -and ($c.Text -notmatch '^#+$')) { $errs++; if ($errs -le 10) { "ERR " + $ws.Name + "!" + $c.Address(0,0) + " " + $c.Formula + " -> " + $c.Text } }
        }
    }
    "formula errors: $errs"
    $wb.Save()
    $wb.Close($true)
} finally {
    $xl.Quit()
    [System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl) | Out-Null
}
