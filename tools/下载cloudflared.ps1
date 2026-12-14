$ErrorActionPreference = 'Stop'

$root = Split-Path -Parent $PSScriptRoot
$bin = Join-Path $root 'bin'
New-Item -ItemType Directory -Force -Path $bin | Out-Null

$url = 'https://github.com/cloudflare/cloudflared/releases/latest/download/cloudflared-windows-amd64.exe'
$out = Join-Path $bin 'cloudflared.exe'

Write-Host 'Downloading cloudflared from Cloudflare official GitHub release (~20MB)...'
Invoke-WebRequest -UseBasicParsing $url -OutFile $out

$f = Get-Item $out
if ($f.Length -gt 5000000) {
    Write-Host ("Done: " + $f.FullName + "  " + [math]::Round($f.Length / 1MB, 1) + " MB")
} else {
    Write-Host 'Download looks incomplete (file too small).'
    exit 1
}