# Go cai dat Add-in THE THUC VAN BAN
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
Write-Host '=== GỠ CÀI ĐẶT ADD-IN THỂ THỨC VĂN BẢN ===' -ForegroundColor Cyan
if (Get-Process -Name WINWORD -ErrorAction SilentlyContinue) {
    Write-Host 'Hãy đóng tất cả cửa sổ Word rồi nhấn Enter...' -ForegroundColor Yellow
    Read-Host | Out-Null
}
$startup = Join-Path $env:APPDATA 'Microsoft\Word\STARTUP'
$f = Join-Path $startup 'TheThucVB.dotm'
if (Test-Path $f) { Remove-Item $f -Force; Write-Host ('Đã xóa ' + $f) } else { Write-Host 'Không thấy TheThucVB.dotm trong thư mục STARTUP mặc định.' }
Remove-Item -Path 'HKCU:\Software\VB and VBA Program Settings\TheThucVB' -Recurse -ErrorAction SilentlyContinue
$cfg = Join-Path $env:APPDATA 'TheThucVB'
$ans = Read-Host ('Xóa luôn thư mục thiết đặt ' + $cfg + ' ? (c/k)')
if ($ans -eq 'c') { Remove-Item $cfg -Recurse -Force -ErrorAction SilentlyContinue; Write-Host 'Đã xóa thư mục thiết đặt.' }
Read-Host 'Xong. Nhấn Enter để đóng' | Out-Null
