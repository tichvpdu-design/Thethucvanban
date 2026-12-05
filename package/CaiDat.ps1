# Cai dat Add-in THE THUC VAN BAN cho Microsoft Word (Office 365 / 2016 tro len, Windows)
param([switch]$Silent, [string]$LogFile = '')
$ErrorActionPreference = 'Stop'
try { [Console]::OutputEncoding = [System.Text.Encoding]::UTF8 } catch {}
$here = Split-Path -Parent $MyInvocation.MyCommand.Path
if (-not $LogFile) { $LogFile = Join-Path $env:TEMP 'TheThucVB_CaiDat.log' }
$utf8 = New-Object System.Text.UTF8Encoding($true)
[System.IO.File]::WriteAllText($LogFile, '', $utf8)

function Log($text, $color = 'Gray') {
    $line = (Get-Date -Format 'HH:mm:ss') + '  ' + $text
    try { [System.IO.File]::AppendAllText($LogFile, $line + "`r`n", $utf8) } catch {}
    if (-not $Silent) { Write-Host $text -ForegroundColor $color }
}
function Pause-Exit($code) {
    Log ('Kết thúc, mã ' + $code)
    if (-not $Silent) {
        Write-Host ''
        Write-Host ('Nhật ký cài đặt: ' + $LogFile)
        Read-Host 'Nhấn Enter để đóng cửa sổ' | Out-Null
    }
    exit $code
}

Log '=== CÀI ĐẶT ADD-IN THỂ THỨC VĂN BẢN ===' 'Cyan'
Log ('Thư mục bộ cài: ' + $here)
Log ('PowerShell ' + $PSVersionTable.PSVersion + ', 64-bit: ' + [Environment]::Is64BitProcess)
try { Get-ChildItem -Path $here -Recurse -File | Unblock-File -ErrorAction SilentlyContinue } catch {}

foreach ($n in @('customUI14.xml', 'ThietDat.docx', 'HuongDan.docx')) {
    if (-not (Test-Path (Join-Path $here $n))) { Log ('LỖI: thiếu tệp ' + $n + ' trong thư mục bộ cài. Hãy giải nén đầy đủ.') 'Red'; Pause-Exit 1 }
}
$basFiles = @(Get-ChildItem -Path (Join-Path $here 'src') -Filter '*.bas' -ErrorAction SilentlyContinue)
if ($basFiles.Count -lt 4) { Log 'LỖI: thiếu các tệp mã lệnh trong thư mục src. Hãy giải nén đầy đủ.' 'Red'; Pause-Exit 1 }

# ---- 0. Word phai dong; Word chay ngam (khong co cua so) thi tat han ----
function Get-WordVisible { @(Get-Process -Name WINWORD -ErrorAction SilentlyContinue | Where-Object { $_.MainWindowHandle -ne 0 }) }
function Stop-WordHidden {
    $h = @(Get-Process -Name WINWORD -ErrorAction SilentlyContinue | Where-Object { $_.MainWindowHandle -eq 0 })
    foreach ($p in $h) { Log ('   Tắt Word chạy ngầm (PID ' + $p.Id + ')'); try { Stop-Process -Id $p.Id -Force } catch {} }
    if ($h.Count) { Start-Sleep -Seconds 2 }
}
if ((Get-WordVisible).Count) {
    if ($Silent) { Log 'Word đang mở. Dừng cài đặt.'; Pause-Exit 2 }
    Log 'Word đang mở. Hãy LƯU và ĐÓNG tất cả cửa sổ Word, rồi nhấn Enter...' 'Yellow'
    Read-Host | Out-Null
    if ((Get-WordVisible).Count) { Log 'Word vẫn đang mở. Dừng cài đặt.' 'Red'; Pause-Exit 2 }
}
Stop-WordHidden

# ---- Go ban add-in cu truoc (de Word tu dong khong nap ban cu khi tao ban moi) ----
$startups = @((Join-Path $env:APPDATA 'Microsoft\Word\STARTUP'))
try { $sp = (Get-ItemProperty -Path 'HKCU:\Software\TheThucVB' -Name StartupPath -ErrorAction Stop).StartupPath; if ($sp) { $startups += $sp } } catch {}
foreach ($s in ($startups | Select-Object -Unique)) {
    $old = Join-Path $s 'TheThucVB.dotm'
    if (Test-Path $old) {
        try { Remove-Item $old -Force; Log ('Đã gỡ bản cũ: ' + $old) }
        catch { Log ('LỖI: không xóa được bản cũ ' + $old + ' (Word còn đang dùng?). Khởi động lại máy rồi cài lại.') 'Red'; Pause-Exit 1 }
    }
}

$secKey = 'HKCU:\Software\Microsoft\Office\16.0\Word\Security'
if (-not (Test-Path $secKey)) { New-Item -Path $secKey -Force | Out-Null }
$oldVBOM = (Get-ItemProperty -Path $secKey -Name AccessVBOM -ErrorAction SilentlyContinue).AccessVBOM
Set-ItemProperty -Path $secKey -Name AccessVBOM -Value 1 -Type DWord

$tmp = Join-Path $env:TEMP ('TheThucVB_' + [guid]::NewGuid().ToString('N') + '.dotm')
$word = $null
$startup = $null
$t0 = Get-Date
# Hen gio: neu sau 240 giay Word chua xong (thuong do hop thoai an) thi tat Word do bo cai mo
$flag = Join-Path $env:TEMP ('TheThucVB_hetgio_' + $PID + '.txt')
Remove-Item $flag -Force -ErrorAction SilentlyContinue
$wcmd = "Start-Sleep -Seconds 240; `$t0 = [datetime]'" + $t0.ToString('o') + "'; " +
        "`$w = @(Get-Process -Name WINWORD -ErrorAction SilentlyContinue | Where-Object { `$_.StartTime -ge `$t0.AddSeconds(-2) }); " +
        "if (`$w.Count) { `$w | Stop-Process -Force; Set-Content -Path '" + $flag + "' -Value 1 }"
$watch = $null
try { $watch = Start-Process -FilePath 'powershell.exe' -ArgumentList @('-NoProfile', '-WindowStyle', 'Hidden', '-EncodedCommand', [Convert]::ToBase64String([System.Text.Encoding]::Unicode.GetBytes($wcmd))) -WindowStyle Hidden -PassThru } catch { Log ('   Không tạo được hẹn giờ: ' + $_.Exception.Message) }
$ok = $false
try {
    Log '1/4. Mở Word, tạo file add-in và nạp mã lệnh (Word sẽ hiện lên, KHÔNG gõ gì vào Word)...' 'White'
    $word = New-Object -ComObject Word.Application
    Log ('   Word ' + $word.Version + ' (build ' + $word.Build + ')')
    $word.DisplayAlerts = 0
    # Hien Word de neu co hop thoai (dang nhap, nhan bao mat, luu...) thi nguoi dung thay va xu ly duoc
    $word.Visible = $true
    try { $word.ScreenUpdating = $true } catch {}
    $startup = $word.StartupPath
    Log ('   Thư mục khởi động của Word: ' + $startup)
    $doc = $word.Documents.Add()
    Log '   Đã tạo tài liệu tạm.'
    try { $proj = $doc.VBProject; $null = $proj.VBComponents.Count }
    catch { throw ('Word không cho phép truy cập mã VBA (VBProject). Vào File > Options > Trust Center > Trust Center Settings > Macro Settings, tick "Trust access to the VBA project object model", rồi cài lại. Chi tiết: ' + $_.Exception.Message) }
    try { $proj.Name = 'TheThucVB' } catch { Log ('   Không đặt được tên dự án: ' + $_.Exception.Message) }
    try { [void]$proj.References.AddFromGuid('{2DF8D04C-5BFA-101B-BDE5-00AA0044DE52}', 2, 0) } catch {}
    foreach ($f in $basFiles) {
        [void]$proj.VBComponents.Import($f.FullName)
        Log ('   + ' + $f.Name)
    }
    Log ('   Đang lưu file add-in tạm: ' + $tmp + ' (nếu Word hiện hộp thoại, hãy xử lý hoặc chụp màn hình)')
    $doc.SaveAs2($tmp, 15)
    Log '   Đã lưu.'
    if (-not (Test-Path $tmp)) { throw ('Word báo đã lưu nhưng không thấy file ' + $tmp) }
    Log '   Đang đóng tài liệu...'
    try { $doc.Close(0) } catch { Log ('   Không đóng được tài liệu: ' + $_.Exception.Message) }
    Log '   Đã đóng tài liệu.'
    $ok = $true
}
catch {
    $msg = $_.Exception.Message
    $hetGio = (Test-Path $flag)
    if ($hetGio) {
        Log 'LỖI: Word không phản hồi sau 4 phút nên bộ cài đã tắt Word.' 'Red'
        Log 'Thường do Word đang chờ một hộp thoại (đăng nhập, kích hoạt bản quyền, quyền riêng tư, nhãn bảo mật, khôi phục tài liệu).' 'Yellow'
        Log 'Cách xử lý: mở Word bình thường một lần, đóng hết các hộp thoại hiện ra, tắt Word, rồi cài lại.' 'Yellow'
    }
    else {
        Log ('LỖI: ' + $msg) 'Red'
        Log 'Nếu lỗi liên quan "VBProject": cơ quan có thể đã khóa macro bằng chính sách (Group Policy), cần cán bộ CNTT hỗ trợ.' 'Yellow'
    }
}
finally {
    if ($word) {
        Log '   Đang tắt Word...'
        try { $word.Quit(0) } catch { Log ('   Quit: ' + $_.Exception.Message) }
        try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($word) } catch {}
        $word = $null
    }
    if ($watch) { try { Stop-Process -Id $watch.Id -Force -ErrorAction SilentlyContinue } catch {} }
    Remove-Item $flag -Force -ErrorAction SilentlyContinue
    Log '   Đã tắt Word.'
    if ($null -eq $oldVBOM) { Remove-ItemProperty -Path $secKey -Name AccessVBOM -ErrorAction SilentlyContinue }
    else { Set-ItemProperty -Path $secKey -Name AccessVBOM -Value $oldVBOM -Type DWord }
    # Cho Word thoat han; con treo thi tat
    for ($i = 0; $i -lt 10; $i++) {
        $left = @(Get-Process -Name WINWORD -ErrorAction SilentlyContinue | Where-Object { $_.StartTime -ge $t0.AddSeconds(-2) })
        if (-not $left.Count) { break }
        Start-Sleep -Milliseconds 500
    }
    Get-Process -Name WINWORD -ErrorAction SilentlyContinue | Where-Object { $_.StartTime -ge $t0.AddSeconds(-2) } | Stop-Process -Force -ErrorAction SilentlyContinue
}
if (-not $ok) { Pause-Exit 1 }

try {
    Log '2/4. Gắn thẻ THỂ THỨC VB vào thanh công cụ...' 'White'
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

    Log '3/4. Chép add-in vào thư mục khởi động của Word...' 'White'
    if ([string]::IsNullOrEmpty($startup)) { $startup = Join-Path $env:APPDATA 'Microsoft\Word\STARTUP' }
    if (-not (Test-Path $startup)) { New-Item -ItemType Directory -Path $startup -Force | Out-Null }
    $dest = Join-Path $startup 'TheThucVB.dotm'
    Copy-Item -Path $tmp -Destination $dest -Force
    Remove-Item -Path $tmp -Force -ErrorAction SilentlyContinue
    New-Item -Path 'HKCU:\Software\TheThucVB' -Force | Out-Null
    Set-ItemProperty -Path 'HKCU:\Software\TheThucVB' -Name StartupPath -Value $startup
    Log ('   ' + $dest)

    Log '4/4. Chép file thiết đặt và hướng dẫn...' 'White'
    $cfg = Join-Path $env:APPDATA 'TheThucVB'
    New-Item -ItemType Directory -Path $cfg -Force | Out-Null
    $td = Join-Path $cfg 'ThietDat.docx'
    if (Test-Path $td) {
        Log '   Đã có file thiết đặt cũ: GIỮ NGUYÊN (không ghi đè).' 'Yellow'
        Copy-Item -Path (Join-Path $here 'ThietDat.docx') -Destination (Join-Path $cfg 'ThietDat_mau_moi.docx') -Force
        Log '   Bản mẫu mới được lưu thành ThietDat_mau_moi.docx để tham khảo.'
    }
    else {
        Copy-Item -Path (Join-Path $here 'ThietDat.docx') -Destination $td -Force
    }
    Copy-Item -Path (Join-Path $here 'HuongDan.docx') -Destination (Join-Path $cfg 'HuongDan.docx') -Force
    Log ('   ' + $cfg)
}
catch {
    Log ('LỖI: ' + $_.Exception.Message) 'Red'
    Pause-Exit 1
}

Log ''
Log 'CÀI ĐẶT XONG. Mở Word, trên thanh công cụ sẽ có thẻ "THỂ THỨC VB".' 'Green'
Pause-Exit 0
