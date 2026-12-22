param(
    [Parameter(Mandatory=$true)][string]$Src,
    [Parameter(Mandatory=$true)][string]$Dst
)
# 用本机 Word 把 .doc/.docx 试卷导出为 PDF（保留公式和排版），供答题程序切题显示。
$ErrorActionPreference = 'Stop'
$word = $null
try {
    $word = New-Object -ComObject Word.Application
    $word.Visible = $false
    $word.DisplayAlerts = 0
    $doc = $word.Documents.Open($Src, $false, $true, $false)
    try {
        $doc.ExportAsFixedFormat($Dst, 17)
    } finally {
        $doc.Close($false)
    }
} finally {
    if ($word) {
        try { $word.Quit() } catch {}
        try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($word) } catch {}
    }
}
