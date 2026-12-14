param(
    [Parameter(Mandatory = $true)][string]$Docx,
    [Parameter(Mandatory = $true)][string]$Pdf,
    [int]$Retry = 1,
    [switch]$CheckOle
)
# 转 PDF 并更新目录/域；失败自动重试一次（不杀用户已打开的 Word）
$ErrorActionPreference = 'Stop'

function Clear-Target {
    # 旧 PDF 被上一个 Word/阅读器占用会导致 SaveAs COMException，必须先删或改名
    if (-not (Test-Path -LiteralPath $Pdf)) { return }
    try {
        Remove-Item -LiteralPath $Pdf -Force -ErrorAction Stop
        Write-Output "INFO: 已删除旧 PDF"
    }
    catch {
        $dir = [IO.Path]::GetDirectoryName($Pdf)
        $bak = [IO.Path]::Combine($dir, [IO.Path]::GetFileNameWithoutExtension($Pdf) + '.old' + [IO.Path]::GetExtension($Pdf))
        if (Test-Path -LiteralPath $bak) { Remove-Item -LiteralPath $bak -Force -ErrorAction SilentlyContinue }
        Move-Item -LiteralPath $Pdf -Destination $bak -Force
        Write-Output "INFO: 旧 PDF 被占用，已改名为 $bak"
    }
}

function Convert-Once {
    $word = New-Object -ComObject Word.Application
    $word.Visible = $false
    $word.DisplayAlerts = 0
    try {
        $doc = $word.Documents.Open($Docx, $false, $true)
        foreach ($toc in $doc.TablesOfContents) { $toc.Update() }
        $doc.Fields.Update() | Out-Null
        $doc.SaveAs([ref]$Pdf, [ref]17)
        if ($CheckOle) {
            # 复用同一个 Word 实例顺手校验 OLE，省一次 Word 启动
            $i = 0
            foreach ($s in $doc.InlineShapes) {
                $i++
                $progid = 'n/a'
                try { $progid = $s.OLEFormat.ProgID } catch { }
                Write-Output ("OLE shape " + $i + " type=" + $s.Type + " progid=" + $progid +
                    " w=" + [math]::Round($s.Width, 1) + " h=" + [math]::Round($s.Height, 1))
            }
        }
        $doc.Close([ref]0)
    }
    finally {
        $word.Quit()
        [System.Runtime.InteropServices.Marshal]::ReleaseComObject($word) | Out-Null
    }
}

for ($i = 0; $i -le $Retry; $i++) {
    try {
        Clear-Target
        Convert-Once
        Write-Output "OK: $Pdf"
        exit 0
    }
    catch {
        if ($i -eq $Retry) { throw }
        $msg = $_.Exception.Message
        # 只清理“无窗口标题”的 WINWORD 残留（用户已打开的文档有标题，不动）
        $orphans = @(Get-Process WINWORD -ErrorAction SilentlyContinue |
            Where-Object { [string]::IsNullOrWhiteSpace($_.MainWindowTitle) })
        if ($orphans.Count -gt 0) {
            foreach ($p in $orphans) {
                try { Stop-Process -Id $p.Id -Force } catch { }
            }
            Write-Output ("WARN: 第 {0} 次转换失败（{1}），已清理 {2} 个无标题 WINWORD，2 秒后重试" -f ($i + 1), $msg, $orphans.Count)
        }
        else {
            Write-Output ("WARN: 第 {0} 次转换失败（{1}），2 秒后重试" -f ($i + 1), $msg)
        }
        Start-Sleep -Seconds 2
    }
}
