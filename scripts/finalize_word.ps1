# This worker only accepts a private copy made by export_nwpu.py.
param(
    [Parameter(Mandatory=$true)][string]$Job,
    [Parameter(Mandatory=$true)][string]$InputSha256,
    [Parameter(Mandatory=$true)][int]$Groups,
    [int]$Passes=1,
    [switch]$CheckBookmarks
)
$ErrorActionPreference = 'Stop'
$dir = (Resolve-Path -LiteralPath $Job).Path
$inputFile = Join-Path $dir 'candidate.docx'
$pdf = Join-Path $dir 'proof.pdf'
$receipt = Join-Path $dir 'word.json'
if ((Test-Path -LiteralPath $pdf) -or (Test-Path -LiteralPath $receipt)) { throw 'Use a fresh Word job folder.' }
if ((Get-FileHash -LiteralPath $inputFile -Algorithm SHA256).Hash -ne $InputSha256) { throw 'Candidate hash changed' }
if ($Passes -notin 1,2 -or $Groups -lt 0) { throw 'Invalid Word run options' }

function Convert-WordPageNumber([string]$Text) {
    $value = $Text.Trim()
    if ($value -match '^\d+$') { return [int]$value }
    if ($value -notmatch '^[IVXLCDM]+$') { throw "Invalid page number $value" }
    $map = @{ I=1; V=5; X=10; L=50; C=100; D=500; M=1000 }
    $sum = 0
    $last = 0
    for ($i=$value.Length-1; $i -ge 0; $i--) {
        $n = $map[[string]$value[$i]]
        if ($n -lt $last) { $sum -= $n } else { $sum += $n; $last=$n }
    }
    return $sum
}
function Read-WordPageRange($Document,$Range,[int]$Index) {
    $lo=[int]$Range.Start
    $hi=[Math]::Max($lo,([int]$Range.End - 1))
    [ordered]@{index=$Index;start=[int]$Document.Range($lo,$lo).Information(3);end=[int]$Document.Range($hi,$hi).Information(3)}
}

$word=$null
$doc=$null
$timing=[ordered]@{}
$watch=[Diagnostics.Stopwatch]::StartNew()
function Measure-StageTime([string]$Name) {
    $timing[$Name]=[Math]::Round($watch.Elapsed.TotalSeconds,3)
    $watch.Restart()
}
try {
    $word=New-Object -ComObject Word.Application
    $word.Visible=$false
    $word.ScreenUpdating=$false
    $word.DisplayAlerts=0
    $word.AutomationSecurity=3
    $doc=$word.Documents.Open($inputFile,$false,$false,$false)
    Measure-StageTime 'init_s'
    if ($doc.ReadOnly) { throw 'Word opened the candidate read-only' }
    if ($doc.TablesOfContents.Count -ne 1) { throw 'Expected a single live TOC' }
    Measure-StageTime 'open_s'
    $results=@()
    for ($pass=1;$pass -le $Passes;$pass++) {
        $results += [int]$doc.Fields.Update()
        $doc.Repaginate()
        Measure-StageTime "fields_$pass"
    }
    foreach ($sec in $doc.Sections) {
        foreach ($item in $sec.Headers) {
            if ($item.Exists -and $item.Range.Fields.Count) { [void]$item.Range.Fields.Update() }
        }
        foreach ($item in $sec.Footers) {
            if ($item.Exists -and $item.Range.Fields.Count) { [void]$item.Range.Fields.Update() }
        }
    }
    $toc=$doc.TablesOfContents.Item(1)
    $toc.UpdatePageNumbers()
    $doc.Repaginate()
    $doc.Save()
    Measure-StageTime 'save_s'
    $doc.ExportAsFixedFormat($pdf,17,$false,1,0,1,1,0,$false,$false,1,$true,$true,$false)
    Measure-StageTime 'pdf_s'
    $tocData=@(if ($CheckBookmarks) { foreach ($field in $toc.Range.Fields) {
        if ($field.Code.Text -match 'PAGEREF\s+([^\s\\]+)') {
            $name=$Matches[1]
            if (-not $doc.Bookmarks.Exists($name)) { throw "Lost TOC target $name" }
            $r=$doc.Bookmarks.Item($name).Range
            [ordered]@{bookmark=$name;shown=(Convert-WordPageNumber $field.Result.Text);actual=[int]$r.Information(1);physical=[int]$r.Information(3)}
        }
    } })
    Measure-StageTime 'toc_s'
    $tables=@(for ($i=5;$i -le $doc.Tables.Count;$i++) {
        Read-WordPageRange $doc $doc.Tables.Item($i).Range ($i-4)
    })
    $ranges=@(for ($i=1;$i -le $Groups;$i++) {
        Read-WordPageRange $doc $doc.Bookmarks.Item("NWPUgroup$i").Range $i
    })
    Measure-StageTime 'ranges_s'
    $out=[ordered]@{version=$word.Version;pages=[int]$doc.ComputeStatistics(2);sections=[int]$doc.Sections.Count
        field_results=$results;toc=$tocData;tables=$tables;groups=$ranges;timings=$timing}
    $out | ConvertTo-Json -Depth 6 | Set-Content -LiteralPath $receipt -Encoding utf8NoBOM
    Write-Output "Word pages $($out.pages), extra COM bookmark checks $($tocData.Count), body tables $($tables.Count), groups $($ranges.Count)"
}
finally {
    try {
        if ($null -ne $doc) {
            $doc.Close($false)
            [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($doc)
        }
    } finally {
        if ($null -ne $word) {
            $word.Quit()
            [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($word)
        }
        [GC]::Collect()
        [GC]::WaitForPendingFinalizers()
    }
}
