# Go cai dat Add-in THE THUC VAN BAN
param([switch]$Silent, [switch]$XoaThietDat)
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
Write-Host '=== GỠ CÀI ĐẶT ADD-IN THỂ THỨC VĂN BẢN ===' -ForegroundColor Cyan
if ((-not $Silent) -and (Get-Process -Name WINWORD -ErrorAction SilentlyContinue)) {
    Write-Host 'Hãy đóng tất cả cửa sổ Word rồi nhấn Enter...' -ForegroundColor Yellow
    Read-Host | Out-Null
}
$startups = @((Join-Path $env:APPDATA 'Microsoft\Word\STARTUP'))
try {
    $p = (Get-ItemProperty -Path 'HKCU:\Software\TheThucVB' -Name StartupPath -ErrorAction Stop).StartupPath
    if ($p) { $startups += $p }
} catch {}
foreach ($s in ($startups | Select-Object -Unique)) {
    $f = Join-Path $s 'TheThucVB.dotm'
    if (Test-Path $f) { Remove-Item $f -Force -ErrorAction SilentlyContinue; Write-Host ('Đã xóa ' + $f) }
}
Remove-Item -Path 'HKCU:\Software\VB and VBA Program Settings\TheThucVB' -Recurse -ErrorAction SilentlyContinue
Remove-Item -Path 'HKCU:\Software\TheThucVB' -Recurse -ErrorAction SilentlyContinue
$cfg = Join-Path $env:APPDATA 'TheThucVB'
if ($Silent) { $xoa = [bool]$XoaThietDat }
else { $xoa = ((Read-Host ('Xóa luôn thư mục thiết đặt ' + $cfg + ' ? (c/k)')) -eq 'c') }
if ($xoa) { Remove-Item $cfg -Recurse -Force -ErrorAction SilentlyContinue; Write-Host 'Đã xóa thư mục thiết đặt.' }
if (-not $Silent) { Read-Host 'Xong. Nhấn Enter để đóng' | Out-Null }
