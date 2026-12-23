param(
    [Parameter(Mandatory=$true)][string]$InputDir,
    [Parameter(Mandatory=$true)][string]$OutDocx,
    [string]$OrderNote = ([char]0x4E09 + [char]0x3001 + [char]0x8BBA + [char]0x6587 + [char]0x6309 + [char]0x6536 + [char]0x7A3F + [char]0x987A + [char]0x5E8F + [char]0x6392 + [char]0x5217 + [char]0x3002)
)

$ErrorActionPreference = 'Stop'

# Pure-ASCII script with explicit Unicode codepoints avoids PowerShell encoding ambiguity across hosts
$tFanli = ([char]0x51E1 + [char]0x4F8B)
$tItem1 = ([char]0x4E00 + [char]0x3001 + [char]0x672C + [char]0x96C6 + [char]0x6240 + [char]0x8F7D + [char]0x8BBA + [char]0x6587 + [char]0x5747 + [char]0x4E3A + [char]0x672A + [char]0x520A + [char]0x7A3F + [char]0xFF0C + [char]0x8BF7 + [char]0x52FF + [char]0x968F + [char]0x610F + [char]0x5F15 + [char]0x7528 + [char]0x4F20 + [char]0x64AD + [char]0x3002)
$tItem2 = ([char]0x4E8C + [char]0x3001 + [char]0x672C + [char]0x96C6 + [char]0x5BF9 + [char]0x4F5C + [char]0x8005 + [char]0x63D0 + [char]0x4EA4 + [char]0x6587 + [char]0x6863 + [char]0x505A + [char]0x8FC7 + [char]0x683C + [char]0x5F0F + [char]0x4E0A + [char]0x6539 + [char]0x52A8 + [char]0x3002)

$word = New-Object -ComObject Word.Application
$word.Visible = $false
$word.DisplayAlerts = 0
$word.AutomationSecurity = 3
$word.Options.ConfirmConversions = $false

try {
    $files = Get-ChildItem $InputDir -Filter '*.docx' | Sort-Object Name
    if ($files.Count -eq 0) {
        throw "No .docx files found in $InputDir"
    }
    $doc = $word.Documents.Add()
    try {
        $sel = $word.Selection
        $sel.TypeText($tFanli)
        $sel.TypeParagraph()
        $sel.TypeText($tItem1)
        $sel.TypeParagraph()
        $sel.TypeText($tItem2)
        $sel.TypeParagraph()
        $sel.TypeText($OrderNote)
        $sel.TypeParagraph()

        foreach ($f in $files) {
            $sel.EndKey(6) | Out-Null
            $sel.InsertBreak(2)  # wdSectionBreakNextPage
            $sel.InsertFile($f.FullName)
        }

        [string]$p = $OutDocx
        [int]$fmt = 16
        $outDir = Split-Path $p -Parent
        if ($outDir -and -not (Test-Path $outDir)) { New-Item -ItemType Directory -Force -Path $outDir | Out-Null }
        if (Test-Path $p) { Remove-Item $p -Force }
        $doc.SaveAs([ref]$p, [ref]$fmt)

        $sects = $doc.Sections.Count
        $fns = $doc.Footnotes.Count
        $tbls = $doc.Tables.Count
        $shps = $doc.InlineShapes.Count
        Write-Output "MERGED $p -> papers=$($files.Count) sects=$sects fns=$fns tbls=$tbls shapes=$shps"
    }
    finally {
        $doc.Close($false)
    }
}
finally {
    $word.Quit()
}
