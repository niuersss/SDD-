param(
    [Parameter(Mandatory = $true, Position = 0)][string]$Docx
)
# 校验 docx 里的 OLE 对象：Type=1 为 wdInlineShapeEmbeddedOLEObject，ProgID 应为 Visio.Drawing.15
$ErrorActionPreference = 'Stop'
$word = New-Object -ComObject Word.Application
$word.Visible = $false
$word.DisplayAlerts = 0
try {
    $doc = $word.Documents.Open($Docx, $false, $true)
    $i = 0
    foreach ($s in $doc.InlineShapes) {
        $i++
        $progid = ''
        try { $progid = $s.OLEFormat.ProgID } catch { $progid = 'n/a' }
        Write-Output ("shape " + $i + " type=" + $s.Type + " progid=" + $progid + " w=" + [math]::Round($s.Width, 1) + " h=" + [math]::Round($s.Height, 1))
    }
    Write-Output ("inline shapes total: " + $doc.InlineShapes.Count)
    $doc.Close([ref]0)
}
finally {
    $word.Quit()
    [System.Runtime.InteropServices.Marshal]::ReleaseComObject($word) | Out-Null
}
