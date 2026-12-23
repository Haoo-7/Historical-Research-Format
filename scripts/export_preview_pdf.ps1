param(
    [Parameter(Mandatory=$true)][string]$SrcDocx,
    [Parameter(Mandatory=$true)][string]$OutPdf
)

$ErrorActionPreference = "Stop"
$w = New-Object -ComObject Word.Application
$w.Visible = $false
$w.DisplayAlerts = 0
$w.AutomationSecurity = 3
$w.Options.ConfirmConversions = $false
try {
    if (Test-Path $OutPdf) { Remove-Item $OutPdf -Force }
    $doc = $w.Documents.Open($SrcDocx, $false, $true)
    try {
        $doc.ExportAsFixedFormat($OutPdf, 17)
        Write-Output "EXPORTED $OutPdf"
    }
    finally {
        $doc.Close($false)
    }
}
finally {
    $w.Quit()
}
