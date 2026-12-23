param(
    [Parameter(Mandatory=$true)][string]$Src,
    [Parameter(Mandatory=$true)][string]$Dst,
    [string]$Report = ""
)

$ErrorActionPreference = "Stop"
$sb = New-Object System.Text.StringBuilder
function Add-Log([string]$line) { [void]$sb.AppendLine($line) }

$word = New-Object -ComObject Word.Application
$word.Visible = $false
$word.DisplayAlerts = 0
$word.AutomationSecurity = 3
$word.Options.ConfirmConversions = $false

try {
    Add-Log ("SRC: " + $Src)
    Add-Log ("DST: " + $Dst)
    $doc = $word.Documents.Open($Src)
    try {
        if ($doc.ActiveWindow) { $doc.ActiveWindow.View.Type = 3 }
        $doc.Repaginate()
        $totalPages = $doc.ComputeStatistics(2)
        $rLast = $doc.Range([Math]::Max(0, $doc.Content.End - 1), [Math]::Max(0, $doc.Content.End - 1))
        $null = $rLast.Information(3)
        $secCount = $doc.Sections.Count
        $lastPaperBm = "_Paper1"
        for ($b = $secCount; $b -ge 1; $b--) {
            if ($doc.Bookmarks.Exists("_Paper$b")) { $lastPaperBm = "_Paper$b"; break }
        }
        if ($doc.Bookmarks.Exists($lastPaperBm)) {
            $doc.Bookmarks.Item($lastPaperBm).Range.Select()
            $doc.Range(0, 0).Select()
        }
        $null = $doc.Fields.Update()
        foreach ($sec in $doc.Sections) {
            foreach ($idx in @(1, 2, 3)) {
                $null = $sec.Headers.Item($idx).Range.Fields.Update()
                $null = $sec.Footers.Item($idx).Range.Fields.Update()
            }
        }
        $doc.Repaginate()
        $totalPages = $doc.ComputeStatistics(2)
        if ($doc.Bookmarks.Exists($lastPaperBm)) {
            $doc.Bookmarks.Item($lastPaperBm).Range.Select()
            $doc.Range(0, 0).Select()
        }
        $null = $doc.Fields.Update()

        $fnCount = $doc.Footnotes.Count
        $tblCount = $doc.Tables.Count
        $shapeCount = $doc.InlineShapes.Count
        Add-Log ("TOTAL_PAGES=$totalPages SECTIONS=$secCount FOOTNOTES=$fnCount TABLES=$tblCount INLINESHAPES=$shapeCount")

        Add-Log ("--- TOC PARAGRAPHS ---")
        $tocMax = [Math]::Min(45, $doc.Paragraphs.Count)
        for ($i = 1; $i -le $tocMax; $i++) {
            $p = $doc.Paragraphs.Item($i)
            $r = $p.Range
            $txt = $r.Text -replace "[\r\n\x07]+", ""
            if ($txt -match "\u51E1\u4F8B" -and $i -gt 2) {
                $physF = $r.Information(3)
                Add-Log ("  FANLI at P[$i] phys=$physF")
                break
            }
            if ($txt -eq "" -and $i -gt 2) { continue }
            $phys = $r.Information(3)
            $bStart = $r.Start
            $bEnd = [Math]::Max($bStart, $r.End - 1)
            $rBody = $doc.Range($bStart, $bEnd)
            $lines = $rBody.ComputeStatistics(1)
            $rEnd = $doc.Range($bEnd, $bEnd)
            $xEnd = [Math]::Round([double]$rEnd.Information(5), 2)
            $yEnd = [Math]::Round([double]$rEnd.Information(6), 2)
            $rStart = $doc.Range($bStart, $bStart)
            $yStart = [Math]::Round([double]$rStart.Information(6), 2)
            Add-Log ("  P[$i] phys=$phys lines=$lines yStart=$yStart yEnd=$yEnd xEndPt=$xEnd text=$txt")
        }

        Add-Log ("--- SECTIONS ---")
        for ($s = 1; $s -le $secCount; $s++) {
            $sec = $doc.Sections.Item($s)
            $p1Pos = $sec.Range.Paragraphs.Item(1).Range.Start
            $sr = $doc.Range($p1Pos, $p1Pos)
            $phys = $sr.Information(3)
            $printed = $sr.Information(1)
            $oddEven = $sec.PageSetup.OddAndEvenPagesHeaderFooter
            $hdrOdd = ($sec.Headers.Item(1).Range.Text -replace "[\r\n\x07]+", "").Trim()
            $hdrEven = ($sec.Headers.Item(3).Range.Text -replace "[\r\n\x07]+", "").Trim()
            $ftrOdd = ($sec.Footers.Item(1).Range.Text -replace "[\r\n\x07]+", "").Trim()
            $ftrEven = ($sec.Footers.Item(3).Range.Text -replace "[\r\n\x07]+", "").Trim()
            $firstParaTxt = ($sec.Range.Paragraphs.Item(1).Range.Text -replace "[\r\n\x07]+", "").Trim()
            if ($firstParaTxt.Length -gt 28) { $firstParaTxt = $firstParaTxt.Substring(0, 28) }
            Add-Log ("  SEC[$s] phys=$phys printed=$printed oddEven=$oddEven hdrOdd=[$hdrOdd] hdrEven=[$hdrEven] ftrOdd=[$ftrOdd] ftrEven=[$ftrEven] p1=[$firstParaTxt]")
        }

        Add-Log ("--- OVERFLOW CHECK ---")
        $overShapes = 0
        $si = 0
        foreach ($sh in $doc.InlineShapes) {
            $si++
            $wPt = [Math]::Round([double]$sh.Width, 2)
            if ($wPt -gt 416.0) {
                $overShapes++
                Add-Log ("  OVER_SHAPE #$si widthPt=$wPt")
            }
        }
        $overTbls = 0
        for ($ti = 1; $ti -le $tblCount; $ti++) {
            $tbl = $doc.Tables.Item($ti)
            try {
                $pwt = $tbl.PreferredWidthType
                $prefW = [Math]::Round([double]$tbl.PreferredWidth, 2)
                $r1 = $tbl.Range
                $pg = $r1.Information(3)
                $xCell = 0.0
                foreach ($cell in $tbl.Range.Cells) {
                    $cEnd = $doc.Range($cell.Range.End - 1, $cell.Range.End - 1)
                    $cx = [Math]::Round([double]$cEnd.Information(5), 2)
                    if ($cx -gt $xCell) { $xCell = $cx }
                }
                if (($pwt -eq 3 -and $prefW -lt 999999.0 -and $prefW -gt 416.0) -or $xCell -gt 507.0) {
                    $overTbls++
                    Add-Log ("  OVER_TBL #$ti pg=$pg pwt=$pwt prefW=$prefW xRight=$xCell")
                }
            } catch {
                Add-Log ("  TBL #$ti err: " + $_.Exception.Message)
            }
        }
        Add-Log ("OVER_SHAPES=$overShapes OVER_TBLS=$overTbls")

        [string]$dstRef = $Dst
        [int]$fmtDocx = 16
        $outDir = Split-Path $dstRef -Parent
        if ($outDir -and -not (Test-Path $outDir)) { New-Item -ItemType Directory -Force -Path $outDir | Out-Null }
        if (Test-Path $dstRef) { Remove-Item $dstRef -Force }
        $doc.SaveAs([ref]$dstRef, [ref]$fmtDocx)
        Add-Log ("SAVED OK -> $dstRef")
    }
    finally {
        $doc.Close($false)
    }
}
finally {
    if ($Report) {
        $utf8NoBom = New-Object System.Text.UTF8Encoding($false)
        [System.IO.File]::WriteAllText($Report, $sb.ToString(), $utf8NoBom)
    } else {
        Write-Output $sb.ToString()
    }
    $word.Quit()
}
