# Cai dat Add-in THE THUC VAN BAN cho Microsoft Word (Office 365 / 2016 tro len, Windows)
param([switch]$Silent, [string]$LogFile = '')
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$ErrorActionPreference = 'Stop'
$here = Split-Path -Parent $MyInvocation.MyCommand.Path
if ($LogFile) { try { Start-Transcript -Path $LogFile -Force | Out-Null } catch {} }

function Pause-Exit($code) {
    if ($LogFile) { try { Stop-Transcript | Out-Null } catch {} }
    if (-not $Silent) { Read-Host 'Nhấn Enter để đóng cửa sổ' | Out-Null }
    exit $code
}

Write-Host '=== CÀI ĐẶT ADD-IN THỂ THỨC VĂN BẢN ===' -ForegroundColor Cyan
Get-ChildItem -Path $here -Recurse -File | Unblock-File -ErrorAction SilentlyContinue

if (Get-Process -Name WINWORD -ErrorAction SilentlyContinue) {
    if ($Silent) { Write-Host 'Word đang chạy (xem Task Manager). Dừng cài đặt.'; Pause-Exit 2 }
    Write-Host 'Word đang mở. Hãy LƯU và ĐÓNG tất cả cửa sổ Word, rồi nhấn Enter...' -ForegroundColor Yellow
    Read-Host | Out-Null
    if (Get-Process -Name WINWORD -ErrorAction SilentlyContinue) {
        Write-Host 'Word vẫn đang chạy (xem Task Manager). Dừng cài đặt.' -ForegroundColor Red
        Pause-Exit 1
    }
}

$secKey = 'HKCU:\Software\Microsoft\Office\16.0\Word\Security'
if (-not (Test-Path $secKey)) { New-Item -Path $secKey -Force | Out-Null }
$oldVBOM = (Get-ItemProperty -Path $secKey -Name AccessVBOM -ErrorAction SilentlyContinue).AccessVBOM
Set-ItemProperty -Path $secKey -Name AccessVBOM -Value 1 -Type DWord

$tmp = Join-Path $env:TEMP ('TheThucVB_' + [guid]::NewGuid().ToString('N') + '.dotm')
$word = $null
$startup = $null
try {
    Write-Host '1/4. Tạo file add-in và nạp mã lệnh...'
    $word = New-Object -ComObject Word.Application
    $word.Visible = $false
    $word.DisplayAlerts = 0
    $startup = $word.StartupPath
    $doc = $word.Documents.Add()
    $proj = $doc.VBProject
    try { [void]$proj.References.AddFromGuid('{2DF8D04C-5BFA-101B-BDE5-00AA0044DE52}', 2, 0) } catch {}
    foreach ($f in Get-ChildItem -Path (Join-Path $here 'src') -Filter '*.bas') {
        [void]$proj.VBComponents.Import($f.FullName)
        Write-Host ('   + ' + $f.Name)
    }
    $doc.SaveAs2($tmp, 15)
    $doc.Close(0)
}
catch {
    Write-Host ('LỖI: ' + $_.Exception.Message) -ForegroundColor Red
    Write-Host 'Nếu lỗi liên quan "VBProject": cơ quan có thể đã khóa macro bằng chính sách (Group Policy).' -ForegroundColor Yellow
    if ($word) { try { $word.Quit(0) } catch {} }
    Pause-Exit 1
}
finally {
    if ($word) {
        try { $word.Quit(0) } catch {}
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($word)
    }
    if ($null -eq $oldVBOM) { Remove-ItemProperty -Path $secKey -Name AccessVBOM -ErrorAction SilentlyContinue }
    else { Set-ItemProperty -Path $secKey -Name AccessVBOM -Value $oldVBOM -Type DWord }
}
Start-Sleep -Seconds 2

try {
    Write-Host '2/4. Gắn thẻ THỂ THỨC VB vào thanh công cụ...'
    Add-Type -AssemblyName System.IO.Compression
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $zip = [System.IO.Compression.ZipFile]::Open($tmp, [System.IO.Compression.ZipArchiveMode]::Update)
    try {
        $old = $zip.GetEntry('customUI/customUI14.xml')
        if ($old) { $old.Delete() }
        $e = $zip.CreateEntry('customUI/customUI14.xml')
        $bytes = [System.IO.File]::ReadAllBytes((Join-Path $here 'customUI14.xml'))
        $s = $e.Open(); $s.Write($bytes, 0, $bytes.Length); $s.Close()

        $relE = $zip.GetEntry('_rels/.rels')
        $sr = New-Object System.IO.StreamReader($relE.Open())
        $rels = $sr.ReadToEnd(); $sr.Close()
        if ($rels -notmatch 'customUI14\.xml') {
            $rels = $rels.Replace('</Relationships>', '<Relationship Id="rIdTheThucVB" Type="http://schemas.microsoft.com/office/2007/relationships/ui/extensibility" Target="customUI/customUI14.xml"/></Relationships>')
            $relE.Delete()
            $ne = $zip.CreateEntry('_rels/.rels')
            $sw = New-Object System.IO.StreamWriter($ne.Open(), (New-Object System.Text.UTF8Encoding($false)))
            $sw.Write($rels); $sw.Close()
        }
    }
    finally { $zip.Dispose() }

    Write-Host '3/4. Chép add-in vào thư mục khởi động của Word...'
    if ([string]::IsNullOrEmpty($startup)) { $startup = Join-Path $env:APPDATA 'Microsoft\Word\STARTUP' }
    if (-not (Test-Path $startup)) { New-Item -ItemType Directory -Path $startup -Force | Out-Null }
    $dest = Join-Path $startup 'TheThucVB.dotm'
    Copy-Item -Path $tmp -Destination $dest -Force
    New-Item -Path 'HKCU:\Software\TheThucVB' -Force | Out-Null
    Set-ItemProperty -Path 'HKCU:\Software\TheThucVB' -Name StartupPath -Value $startup
    Remove-Item -Path $tmp -Force -ErrorAction SilentlyContinue
    Write-Host ('   ' + $dest)

    Write-Host '4/4. Chép file thiết đặt và hướng dẫn...'
    $cfg = Join-Path $env:APPDATA 'TheThucVB'
    New-Item -ItemType Directory -Path $cfg -Force | Out-Null
    $td = Join-Path $cfg 'ThietDat.docx'
    if (Test-Path $td) {
        Write-Host '   Đã có file thiết đặt cũ: GIỮ NGUYÊN (không ghi đè).' -ForegroundColor Yellow
        Copy-Item -Path (Join-Path $here 'ThietDat.docx') -Destination (Join-Path $cfg 'ThietDat_mau_moi.docx') -Force
        Write-Host '   Bản mẫu mới được lưu thành ThietDat_mau_moi.docx để tham khảo.'
    }
    else {
        Copy-Item -Path (Join-Path $here 'ThietDat.docx') -Destination $td -Force
    }
    Copy-Item -Path (Join-Path $here 'HuongDan.docx') -Destination (Join-Path $cfg 'HuongDan.docx') -Force
    Write-Host ('   ' + $cfg)
}
catch {
    Write-Host ('LỖI: ' + $_.Exception.Message) -ForegroundColor Red
    Pause-Exit 1
}

Write-Host ''
Write-Host 'CÀI ĐẶT XONG. Mở Word, trên thanh công cụ sẽ có thẻ "THỂ THỨC VB".' -ForegroundColor Green
Pause-Exit 0
