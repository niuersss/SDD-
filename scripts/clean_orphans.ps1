param(
    [switch]$Kill,
    [string[]]$Names = @('VISIO', 'WINWORD')
)
# 查看/清理无窗口标题的 Visio/Word 残留实例。
# 有标题的是用户打开的文档，一律不动；只处理 MainWindowTitle 为空的。
$rows = @()
foreach ($n in $Names) {
    Get-Process $n -ErrorAction SilentlyContinue | ForEach-Object {
        $rows += [pscustomobject]@{ Id = $_.Id; Name = $n; Title = $_.MainWindowTitle }
    }
}

if ($rows.Count -eq 0) {
    Write-Output 'no VISIO/WINWORD process'
    exit 0
}
$rows | Format-Table -AutoSize

$orphans = @($rows | Where-Object { [string]::IsNullOrWhiteSpace($_.Title) })
if ($orphans.Count -eq 0) {
    Write-Output 'all instances have window titles; nothing to clean'
    exit 0
}
if (-not $Kill) {
    Write-Output ("{0} 个无标题实例；加 -Kill 清理" -f $orphans.Count)
    exit 0
}
foreach ($o in $orphans) {
    try {
        Stop-Process -Id $o.Id -Force
        Write-Output ("killed {0} {1}" -f $o.Name, $o.Id)
    }
    catch {
        Write-Output ("failed {0} {1}: {2}" -f $o.Name, $o.Id, $_.Exception.Message)
    }
}
