# ========================================================================
# Công cụ kiểm tra crack & bản quyền Windows/Office và hiển thị phần cứng
# Nhấn 'H' để ẩn/hiện Product Key, 'Q' hoặc 'ESC' để thoát.
# ========================================================================

# Chế độ kiểm thử tự động (mặc định tắt)
$testMode = $false

# Thiết lập bảng mã UTF-8 cho console để hiển thị tiếng Việt có dấu
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$OutputEncoding = [System.Text.Encoding]::UTF8

Clear-Host
Write-Host "========================================================================" -ForegroundColor Gray
    Write-Host "                       CÔNG CỤ KIỂM TRA BẢN QUYỀN WINDOWS/OFFICE" -ForegroundColor White
    Write-Host "                               By Thanh Tâm Vip Pro             " -ForegroundColor White
Write-Host "========================================================================" -ForegroundColor Gray
Write-Host ""
Write-Host "[*] Đang quét hệ thống và thu thập dữ liệu phần cứng/bản quyền. Vui lòng chờ..." -ForegroundColor Yellow

# ========================================================================
# 0. DANH SÁCH GVLK (Generic Volume License Key) DO MICROSOFT CÔNG BỐ CÔNG KHAI
# ========================================================================
# Đây là các key "mẫu" dùng cho kích hoạt Volume/KMS, KHÔNG gắn với bất kỳ
# máy hay khách hàng cụ thể nào. Nếu registry của máy chứa đúng 1 trong các
# key này thì đó KHÔNG phải là bằng chứng cho bản quyền cá nhân/chính hãng
# của máy — dù trạng thái kích hoạt (Licensed) có thể vẫn hợp lệ nhờ digital
# license/OEM khác, bản thân CHUỖI KEY này không có giá trị định danh.
$gvlkList = @{
    "W269N-WFGWX-YVC9B-4J6C9-T83GX" = "Windows 10/11 Enterprise"
    "NW6C2-QMPVW-D7KKK-3GKT6-VCFB2" = "Windows 10/11 Enterprise N"
    "DXG7C-N36C4-C4HTG-X4T3X-2YV77" = "Windows 10/11 Enterprise G"
    "YYVX9-NTFWV-6MDM3-9PT4T-4M68B" = "Windows 10/11 Enterprise LTSC"
    "M7XTQ-FN8P6-TTKYV-9D4CC-J462D" = "Windows 10/11 Enterprise N LTSC"
    "VK7JG-NPHTM-C97JM-9MPGT-3V66T" = "Windows 10/11 Pro"
    "2B87N-8KFHP-DKV6R-Y2C8J-PKCKT" = "Windows 10/11 Pro N"
    "MH37W-N47XK-V7XM9-C7227-GCQG9" = "Windows 10/11 Pro Education"
    "6TP4R-GNPTD-KYYHQ-7B7DP-J447Y" = "Windows 10/11 Pro Education N"
    "YNMGQ-8RYV3-4PGQ3-C8XTP-7CFBY" = "Windows 10/11 Pro for Workstations"
    "9FNHH-K3HBT-3W4TD-6383H-6XYWF" = "Windows 10/11 Pro for Workstations N"
    "3KHY7-WNT83-DGQKR-F7HPR-844BM" = "Windows 10/11 Home"
    "7HNRX-D7KGG-3K4RQ-4WPJ4-YTDFH" = "Windows 10/11 Home N"
    "PVMJN-6DFY6-9CCP6-7BKTT-D3WVR" = "Windows 10/11 Home China"
    "44RPN-FTY23-9VTTB-MP9BX-T84FV" = "Windows 10/11 Education"
    "XGVPP-NMH47-7TTHJ-W3FW7-8HV2C" = "Windows 10/11 Education N"
}

function Test-IsGVLK {
    param([string]$key)
    if (-not $key) { return $false }
    $clean = ($key.Trim().ToUpper())
    return $gvlkList.ContainsKey($clean)
}

# ========================================================================
# 1. THU THẬP THÔNG TIN PHẦN CỨNG (HARDWARE INFO)
# ========================================================================

$boardObj = Get-CimInstance Win32_BaseBoard -ErrorAction SilentlyContinue
$motherboard = if ($boardObj) { "$($boardObj.Manufacturer.Trim()) $($boardObj.Product.Trim())" } else { "Không xác định" }

$cpuObj = Get-CimInstance Win32_Processor -ErrorAction SilentlyContinue
$cpuName = "Không xác định"; $cpuCores = 0; $cpuThreads = 0
if ($cpuObj) {
    $cpuName = ($cpuObj.Name -replace '\s+', ' ').Trim()
    $cpuCores = $cpuObj.NumberOfCores
    $cpuThreads = $cpuObj.NumberOfLogicalProcessors
}

$memDevices = Get-CimInstance Win32_PhysicalMemory -ErrorAction SilentlyContinue
$ramTotalBytes = 0; $ramSpeed = 0; $ramSlots = 0
if ($memDevices) {
    $ramSlots = ($memDevices | Measure-Object).Count
    foreach ($mem in $memDevices) {
        $ramTotalBytes += $mem.Capacity
        if ($mem.Speed -gt $ramSpeed) { $ramSpeed = $mem.Speed }
    }
}
$ramTotalGB = [Math]::Round($ramTotalBytes / 1GB, 1)

$gpuDevices = Get-CimInstance Win32_VideoController -ErrorAction SilentlyContinue
$gpuNames = @()
if ($gpuDevices) { foreach ($gpu in $gpuDevices) { $gpuNames += $gpu.Name.Trim() } }
$gpuStr = if ($gpuNames.Count -gt 0) { $gpuNames -join " / " } else { "Không xác định" }

$disks = @()
$disksObj = Get-CimInstance Win32_DiskDrive -ErrorAction SilentlyContinue
if ($disksObj) {
    foreach ($disk in $disksObj) {
        $sizeGB = [Math]::Round($disk.Size / 1GB, 1)
        $mediaType = "Unknown"
        $pDisk = Get-CimInstance -Namespace ROOT/Microsoft/Windows/Storage -ClassName MSFT_PhysicalDisk -ErrorAction SilentlyContinue | Where-Object { $_.DeviceId -eq $disk.Index -or $_.FriendlyName -eq $disk.Model }
        if ($pDisk) {
            if ($pDisk.MediaType -eq 3) { $mediaType = "HDD" }
            elseif ($pDisk.MediaType -eq 4) { $mediaType = "SSD" }
            else { $mediaType = "SSD/HDD" }
        } else {
            if ($disk.Model -match "SSD|NVMe|Solid State|eMMC") { $mediaType = "SSD" } else { $mediaType = "HDD" }
        }
        $disks += "$($disk.Model.Trim()) ($sizeGB GB - $mediaType)"
    }
}
$diskStr = if ($disks.Count -gt 0) { $disks -join ", " } else { "Không xác định" }

$RunLicenseAndCrackScan = {
# ========================================================================
# 2. THU THẬP THÔNG TIN BẢN QUYỀN (LICENSING INFO)
# ========================================================================

$osObj = Get-CimInstance Win32_OperatingSystem -ErrorAction SilentlyContinue
$winEdition = if ($osObj) { $osObj.Caption.Trim() } else { "Không xác định" }

$oemKeyRaw = (Get-CimInstance SoftwareLicensingService -ErrorAction SilentlyContinue).OA3xOriginalProductKey
$oemKey = if ($oemKeyRaw -and $oemKeyRaw.Trim() -ne "") { $oemKeyRaw.Trim() } else { "Không tìm thấy" }

function Get-DecodedRegistryKey {
    try {
        $regPath = "HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion"
        $digitalProductId = (Get-ItemProperty -Path $regPath -Name "DigitalProductId" -ErrorAction SilentlyContinue).DigitalProductId
        if (-not $digitalProductId -or $digitalProductId.Count -lt 67) { return "Không tìm thấy" }
        $isWin8 = ([System.Math]::Truncate($digitalProductId[66] / 6)) -band 1
        $digitalProductId[66] = ($digitalProductId[66] -band 0xF7) -bor (($isWin8 -band 2) * 4)
        $chars = "BCDFGHJKMPQRTVWXY2346789"; $keyOffset = 52; $productKey = ""; $last = 0
        for ($i = 24; $i -ge 0; $i--) {
            $current = 0
            for ($j = 14; $j -ge 0; $j--) {
                $current = $current * 256
                $current = $digitalProductId[$j + $keyOffset] + $current
                $digitalProductId[$j + $keyOffset] = [System.Math]::Truncate($current / 24)
                $current = $current % 24
            }
            $productKey = $chars[$current] + $productKey
            $last = $current
        }
        if ($isWin8 -eq 1) {
            $productKey = $productKey.Substring(1, $last) + "N" + $productKey.Substring($last + 1, $productKey.Length - ($last + 1))
        }
        $formattedKey = ""
        for ($i = 0; $i -lt 25; $i++) {
            $formattedKey += $productKey[$i]
            if (($i + 1) % 5 -eq 0 -and ($i -ne 24)) { $formattedKey += "-" }
        }
        return $formattedKey
    } catch { return "Không thể giải mã (Registry bị ẩn)" }
}
$registryKey = Get-DecodedRegistryKey

# --- Kiểm tra xem key Registry có phải là GVLK công khai hay không ---
$registryKeyIsGVLK = Test-IsGVLK -key $registryKey
$registryKeyGVLKName = if ($registryKeyIsGVLK) { $gvlkList[$registryKey.Trim().ToUpper()] } else { "" }

# --- Kiểm tra tương tự cho key OEM (hiếm khi là GVLK nhưng vẫn kiểm tra cho chắc) ---
$oemKeyIsGVLK = Test-IsGVLK -key $oemKey
$oemKeyGVLKName = if ($oemKeyIsGVLK) { $gvlkList[$oemKey.Trim().ToUpper()] } else { "" }

$winStatus = "Không xác định"; $winChannel = "Không xác định"
$winIsKMS = $false; $winIsKMS38 = $false; $winKmsServer = ""; $winGraceMinutes = 0

$winLicObj = Get-CimInstance -ClassName SoftwareLicensingProduct -Filter "ApplicationID = '55c92734-d682-4d71-983e-d6ec3f16059f' AND PartialProductKey IS NOT NULL" -ErrorAction SilentlyContinue | Where-Object { $_.LicenseStatus -eq 1 }
if (-not $winLicObj) { $winLicObj = Get-CimInstance -ClassName SoftwareLicensingProduct -Filter "ApplicationID = '55c92734-d682-4d71-983e-d6ec3f16059f' AND PartialProductKey IS NOT NULL" -ErrorAction SilentlyContinue | Select-Object -First 1 }

if ($winLicObj) {
    $statusMap = @{ 0="Chưa kích hoạt"; 1="Đã kích hoạt (Licensed)"; 2="Thời gian ân hạn"; 3="Thời gian gia hạn"; 4="Hết hạn"; 5="Thông báo"; 6="Gia hạn mở rộng" }
    $winStatus = $statusMap[[int]$winLicObj.LicenseStatus]
    if (-not $winStatus) { $winStatus = "Chưa kích hoạt" }

    $desc = $winLicObj.Description
    if ($desc -like "*RETAIL*") { $winChannel = "Retail Channel (Bán lẻ)" }
    elseif ($desc -like "*OEM*") { $winChannel = "OEM Channel (Nhà sản xuất)" }
    elseif ($desc -like "*VOLUME_MAK*") { $winChannel = "Volume:MAK (Khóa kích hoạt nhiều lần)" }
    elseif ($desc -like "*VOLUME_KMS*") { $winChannel = "Volume:GVLK (KMS Client)"; $winIsKMS = $true }
    else { $winChannel = "Volume Channel (Doanh nghiệp)" }

    $winKmsServer = $winLicObj.KeyManagementServiceMachine
    $winGraceMinutes = $winLicObj.GracePeriodRemaining
    if ($winIsKMS -and $winGraceMinutes -gt 1000000) { $winIsKMS38 = $true }
}

# ========================================================================
# THU THẬP THÔNG TIN MS OFFICE
# ========================================================================

$officeProducts = @()

$sysDrive = $env:SystemDrive
if(!$sysDrive){ $sysDrive="C:" }

$osppPaths=@(
"$sysDrive\Program Files\Microsoft Office\root\Office16\OSPP.VBS",
"$sysDrive\Program Files\Microsoft Office\Office16\OSPP.VBS",
"$sysDrive\Program Files (x86)\Microsoft Office\root\Office16\OSPP.VBS",
"$sysDrive\Program Files (x86)\Microsoft Office\Office16\OSPP.VBS"
)

$validOspp=$null

foreach($p in $osppPaths){

    if(Test-Path $p){

        $validOspp=$p
        break
    }

}

$Global:OSPP_PATH = $validOspp

if($validOspp){

    $cscriptExe="$env:windir\System32\cscript.exe"

    if(!(Test-Path $cscriptExe)){
        $cscriptExe="cscript.exe"
    }

    try{

        $output=& $cscriptExe //nologo $validOspp /dstatus 2>&1

        $text=$output -join "`n"

        if($testMode){
            Write-Host $text
        }

        $blocks=$text -split "---------------------------------------"

        foreach($block in $blocks){

            if($block -notmatch "LICENSE NAME"){
                continue
            }

            $name=""
            $status=""
            $desc=""
            $kms=""
            $key=""

            if($block -match "LICENSE NAME:\s*(.+)"){
                $name=$matches[1].Trim()
            }

            if($block -match "LICENSE DESCRIPTION:\s*(.+)"){
                $desc=$matches[1].Trim()
            }

            if($block -match "LICENSE STATUS:\s*(.+)"){
                $raw=$matches[1].ToUpper()

                if($raw -match "LICENSED"){
                    $status="Đã kích hoạt"
                }
                elseif($raw -match "GRACE"){
                    $status="Thời gian ân hạn"
                }
                else{
                    $status=$matches[1].Trim()
                }
            }

            if($block -match "Last 5 characters of installed product key:\s*(.+)"){
                $key="XXXXX-"+$matches[1].Trim()
            }

            if($block -match "KMS machine name.+:\s*(.+)"){
                $kms=$matches[1].Trim()
            }

            if($name){

                $officeProducts += [PSCustomObject]@{

                    Name=$name
                    Status=$status
                    Description=$desc
                    ProductKey=$key
                    KmsServer=$kms

                }

            }

        }

    }
    catch{

        $officeProducts=@()

    }

}


# ========================================================================
# 3. QUÉT VÀ PHÁT HIỆN CÔNG CỤ CRACK (CRACK SCANNING LOGIC)
# ========================================================================

$scanResults = @()
$domainJoined = (Get-CimInstance Win32_ComputerSystem -ErrorAction SilentlyContinue).PartOfDomain

$kmsRegWindows = (Get-ItemProperty -Path "HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion\SoftwareProtectionPlatform" -Name "KeyManagementServiceServer" -ErrorAction SilentlyContinue).KeyManagementServiceServer
$kmsRegOffice = (Get-ItemProperty -Path "HKLM:\SOFTWARE\Microsoft\OfficeSoftwareProtectionPlatform" -Name "KeyManagementServiceServer" -ErrorAction SilentlyContinue).KeyManagementServiceServer
if (-not $kmsRegOffice) { $kmsRegOffice = (Get-ItemProperty -Path "HKLM:\SOFTWARE\WOW6432Node\Microsoft\OfficeSoftwareProtectionPlatform" -Name "KeyManagementServiceServer" -ErrorAction SilentlyContinue).KeyManagementServiceServer }

function Analyze-KmsServer {
    param([string]$server, [string]$source)
    if ($server -and $server.Trim() -ne "") {
        $srv = $server.ToLower().Trim()
        if ($srv -eq "127.0.0.1" -or $srv -eq "localhost" -or $srv -eq "::1") {
            return [PSCustomObject]@{ Name="Máy chủ KMS trong Registry ($source)"; Status="CRACK"; Details="Cấu hình máy chủ KMS nội bộ (loopback: $server) - Dấu hiệu KMS Emulator." }
        }
        if (-not $domainJoined) {
            return [PSCustomObject]@{ Name="Máy chủ KMS trong Registry ($source)"; Status="WARNING"; Details="Cấu hình KMS Server lạ ($server) nhưng máy không thuộc Domain." }
        } else {
            return [PSCustomObject]@{ Name="Máy chủ KMS trong Registry ($source)"; Status="OK"; Details="Sử dụng máy chủ KMS doanh nghiệp ($server)." }
        }
    }
    return [PSCustomObject]@{ Name="Máy chủ KMS trong Registry ($source)"; Status="OK"; Details="Sạch (Không cấu hình máy chủ KMS ngoài)" }
}

$scanResults += Analyze-KmsServer -server $kmsRegWindows -source "Windows"
$scanResults += Analyze-KmsServer -server $kmsRegOffice -source "Office"

if ($winIsKMS38) { $scanResults += [PSCustomObject]@{ Name="Kích hoạt dạng KMS38"; Status="CRACK"; Details="Phát hiện bản quyền bẻ khóa hack KMS38." } }
else { $scanResults += [PSCustomObject]@{ Name="Kích hoạt dạng KMS38"; Status="OK"; Details="Sạch (Không phát hiện hack thời gian KMS38)" } }

# --- MỚI: Cảnh báo nếu Product Key giải mã từ Registry là GVLK công khai ---
if ($registryKeyIsGVLK) {
    $scanResults += [PSCustomObject]@{
        Name="Product Key Registry là GVLK công khai"
        Status="WARNING"
        Details="Key '$registryKey' là Generic Volume License Key công khai của Microsoft cho '$registryKeyGVLKName' - đây là key MẪU dùng chung cho mọi máy trong cơ chế KMS/Volume, KHÔNG phải key bản quyền cá nhân/OEM của riêng máy này. Nếu máy KHÔNG thuộc mạng doanh nghiệp (Domain) có KMS Server nội bộ hợp pháp, sự hiện diện của GVLK kèm trạng thái 'Đã kích hoạt' thường là dấu hiệu của kích hoạt bằng công cụ bẻ khóa (KMS Emulator/Digital License hack) chứ không phải bản quyền mua chính hãng."
    }
}

if ($registryKeyIsGVLK -and $winChannel -notlike "*Volume*" -and -not $domainJoined) {
    $scanResults += [PSCustomObject]@{
        Name="Mâu thuẫn Kênh phân phối vs GVLK"
        Status="CRACK"
        Details="Kênh phân phối báo là '$winChannel' nhưng key Registry lại là GVLK (Volume) và máy không thuộc Domain doanh nghiệp - dấu hiệu kích hoạt giả mạo qua công cụ crack (ví dụ: HWID/Digital License activator)."
    }
}

$kmsHookDetected = $false; $hookDetails = ""
foreach ($file in @("C:\Windows\System32\SppExtComObjHook.dll", "C:\Windows\SppExtComObjHook.dll")) {
    if (Test-Path $file) {
        $sig = Get-AuthenticodeSignature -FilePath $file -ErrorAction SilentlyContinue
        if ($sig.Status -ne "Valid" -or $sig.SignerCertificate.Subject -notlike "*Microsoft*") { $kmsHookDetected = $true; $hookDetails += "Phát hiện tệp hook [$file]. " }
    }
}
if ($kmsHookDetected) { $scanResults += [PSCustomObject]@{ Name="Tệp tin KMS Hook hệ thống"; Status="CRACK"; Details=$hookDetails } }
else { $scanResults += [PSCustomObject]@{ Name="Tệp tin KMS Hook hệ thống"; Status="OK"; Details="Sạch (Không phát hiện file hook SppExtComObjHook.dll)" } }

$ohookDetected = $false; $ohookDetails = ""
foreach ($file in @("$env:ProgramFiles\Microsoft Office\root\vfs\System\sppc.dll", "${env:ProgramFiles(x86)}\Microsoft Office\root\vfs\System\sppc.dll")) {
    if (Test-Path $file) {
        $sig = Get-AuthenticodeSignature -FilePath $file -ErrorAction SilentlyContinue
        if ($sig.Status -ne "Valid" -or $sig.SignerCertificate.Subject -notlike "*Microsoft*") { $ohookDetected = $true; $ohookDetails += "Phát hiện giả mạo sppc.dll (Ohook) tại [$file]." }
    }
}
if ($ohookDetected) { $scanResults += [PSCustomObject]@{ Name="Tệp tin Office Ohook (sppc.dll)"; Status="CRACK"; Details=$ohookDetails } }
else { $scanResults += [PSCustomObject]@{ Name="Tệp tin Office Ohook (sppc.dll)"; Status="OK"; Details="Sạch (Không phát hiện tệp Ohook sppc.dll)" } }

$ifeoDetected = $false; $ifeoDetails = ""
foreach ($path in @("HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion\Image File Execution Options\SppExtComObj.exe", "HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion\Image File Execution Options\osppsvc.exe")) {
    if (Test-Path $path) {
        $props = Get-ItemProperty -Path $path -ErrorAction SilentlyContinue
        if ($props.Debugger -or $props.VerifierDlls -or $props.MonitorProcess) { $ifeoDetected = $true; $ifeoDetails += "Phát hiện cấu hình chuyển hướng tại [$(Split-Path $path -Leaf)]. " }
    }
}
if ($ifeoDetected) { $scanResults += [PSCustomObject]@{ Name="Registry IFEO Hijack"; Status="CRACK"; Details=$ifeoDetails } }
else { $scanResults += [PSCustomObject]@{ Name="Registry IFEO Hijack"; Status="OK"; Details="Sạch (Không phát hiện khóa chuyển hướng tiến trình)" } }

$detectedTasks = @()
$tasksList = Get-ScheduledTask -ErrorAction SilentlyContinue
if ($tasksList) {
    foreach ($task in $tasksList) {
        if ($task.TaskName -match "AutoKMS|KMSAuto|KMSConnectionMonitor|KMS-Activator|MAS_KMS|KMSeldi") { $detectedTasks += "$($task.TaskPath)$($task.TaskName)" }
    }
}
if ($detectedTasks.Count -gt 0) { $scanResults += [PSCustomObject]@{ Name="Tác vụ ẩn gia hạn kích hoạt"; Status="CRACK"; Details="Phát hiện tác vụ: " + ($detectedTasks -join ", ") } }
else { $scanResults += [PSCustomObject]@{ Name="Tác vụ ẩn gia hạn kích hoạt"; Status="OK"; Details="Sạch (Không phát hiện tác vụ tự động gia hạn lậu)" } }

$detectedServices = @()
foreach ($srvName in @("AutoKMS", "KMSpico Service", "KMSeldi")) {
    $srvObj = Get-Service -Name $srvName -ErrorAction SilentlyContinue
    if (-not $srvObj) { $srvObj = Get-Service -DisplayName $srvName -ErrorAction SilentlyContinue }
    if ($srvObj) { $detectedServices += "$($srvObj.Name) ($($srvObj.Status))" }
}
if ($detectedServices.Count -gt 0) { $scanResults += [PSCustomObject]@{ Name="Dịch vụ crack chạy ngầm"; Status="CRACK"; Details="Phát hiện: " + ($detectedServices -join ", ") } }
else { $scanResults += [PSCustomObject]@{ Name="Dịch vụ crack chạy ngầm"; Status="OK"; Details="Sạch (Không phát hiện dịch vụ bẻ khóa)" } }
}

. $RunLicenseAndCrackScan


# ========================================================================
# 4. CÁC HÀM XỬ LÝ: GỠ KEY WINDOWS / GỠ KEY OFFICE / XÓA CẤU HÌNH KMS
# ========================================================================

function Remove-WindowsKey {
    Write-Host ""
    Write-Host "Đã gỡ bỏ Product Key của Windows...." -ForegroundColor Yellow
    cscript.exe //nologo "$env:windir\System32\slmgr.vbs" /upk
    cscript.exe //nologo "$env:windir\System32\slmgr.vbs" /cpky
    Write-Host ""
    Write-Host "Đã gỡ bỏ Product Key của Windows." -ForegroundColor Green
}

function Remove-OfficeKey {
    $ospp = $Global:OSPP_PATH
    if($ospp){
        Write-Host ""
        Write-Host "Nhập 5 ký tự cuối của khóa sản phẩm (Product Key) Office cần gỡ:"
        $last5 = Read-Host
        cscript.exe //nologo $ospp /unpkey:$last5
        Write-Host ""
        Write-Host "Đã gỡ Office Key $last5" -ForegroundColor Green
    }
    else{
        Write-Host "Không tìm thấy Microsoft Office."
    }
}

function Clear-KMS {
    Write-Host ""
    Write-Host "Đã xóa cấu hình KMS..." -ForegroundColor Yellow
    cscript.exe //nologo "$env:windir\System32\slmgr.vbs" /ckms
    $ospp = $Global:OSPP_PATH
    if($ospp){
        cscript.exe //nologo $ospp /remhst
    }
    Write-Host ""
    Write-Host "Đã xóa cấu hình KMS." -ForegroundColor Green
}

function Remove-OfficeOhook {
    Write-Host ""
    Write-Host "Đang kiểm tra tệp OHook giả mạo (sppc.dll)..." -ForegroundColor Yellow

    $ohookPaths = @(
        "$env:ProgramFiles\Microsoft Office\root\vfs\System\sppc.dll",
        "${env:ProgramFiles(x86)}\Microsoft Office\root\vfs\System\sppc.dll"
    )

    $foundAny = $false
    $backupDir = "$env:ProgramData\OfficeOhookBackup_$(Get-Date -Format 'yyyyMMdd_HHmmss')"

    foreach ($file in $ohookPaths) {
        if (Test-Path $file) {
            $sig = Get-AuthenticodeSignature -FilePath $file -ErrorAction SilentlyContinue
            if ($sig.Status -ne "Valid" -or $sig.SignerCertificate.Subject -notlike "*Microsoft*") {
                $foundAny = $true
                Write-Host "  - Phát hiện tệp giả mạo: $file" -ForegroundColor Red

                try {
                    if (-not (Test-Path $backupDir)) { New-Item -ItemType Directory -Path $backupDir -Force | Out-Null }
                    $backupName = (Split-Path $file -Leaf) + "_" + ([guid]::NewGuid().ToString().Substring(0,8)) + ".bak"
                    Copy-Item -Path $file -Destination (Join-Path $backupDir $backupName) -Force -ErrorAction SilentlyContinue

                    # Tắt các ứng dụng Office đang chạy để có thể xóa file bị khóa
                    Get-Process -Name "WINWORD","EXCEL","POWERPNT","OUTLOOK","ONENOTE","MSACCESS","MSPUB" -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue
                    Start-Sleep -Seconds 1

                    Remove-Item -Path $file -Force -ErrorAction Stop
                    Write-Host "  - Đã xóa: $file" -ForegroundColor Green
                    Write-Host "    (Bản sao lưu tại: $backupDir)" -ForegroundColor DarkGray
                }
                catch {
                    Write-Host "  - LOI: Không thể xóa $file" -ForegroundColor Red
                    Write-Host "    $($_.Exception.Message)" -ForegroundColor Red
                    Write-Host "    Hãy đóng tất cả các ứng dụng Office hoặc khởi động lại máy tính, sau đó chạy lại mục kiểm tra này." -ForegroundColor Yellow
                }
            }
        }
    }

    Write-Host ""
    if ($foundAny) {
        Write-Host "Đã gỡ bỏ tệp OHook giả mạo khỏi Office." -ForegroundColor Green
        Write-Host "QUAN TRỌNG: Tệp sppc.dll gốc của Microsoft sẽ không được tự động khôi phục sau khi thực hiện thao tác này." -ForegroundColor Yellow
        Write-Host "Office có thể hiển thị trạng thái "Không có bản quyền" cho đến khi bạn:" -ForegroundColor Cyan
        Write-Host "  Vào Cài đặt (Settings) → Ứng dụng (Apps) → Microsoft 365/Office → Sửa đổi (Modify) → Sửa chữa nhanh (Quick Repair)." -ForegroundColor White
        Write-Host "     Hoặc sử dụng Online Repair (Sửa chữa trực tuyến) nếu Quick Repair (Sửa chữa nhanh) không thể khôi phục được tệp." -ForegroundColor White
        Write-Host "  2) Sau khi sửa chữa hoàn tất, hãy kích hoạt lại Office bằng tài khoản Microsoft đã được cấp phép." -ForegroundColor White
        Write-Host "     Hoặc nhập Product Key Office bản quyền hợp lệ của bạn để kích hoạt lại Office.." -ForegroundColor White

        $doRepair = Read-Host "Bạn có muốn tool tự động chạy Quick Repair cho Office ngay bây giờ? (Y/N)"
        if ($doRepair -eq 'Y' -or $doRepair -eq 'y') {
            $c2rPaths = @(
                "$env:ProgramFiles\Common Files\Microsoft Shared\ClickToRun\OfficeC2RClient.exe",
                "${env:ProgramFiles(x86)}\Common Files\Microsoft Shared\ClickToRun\OfficeC2RClient.exe"
            )
            $c2r = $c2rPaths | Where-Object { Test-Path $_ } | Select-Object -First 1
            if ($c2r) {
                Write-Host "Đang chạy Quick Repair, vui lòng đợi (có thể mất vài phút)..." -ForegroundColor Yellow
                Start-Process -FilePath $c2r -ArgumentList "scenario=Repair platform=x64 culture=vi-vn RepairType=QuickRepair DisplayLevel=False" -Wait
                Write-Host "Đã hoàn tất Quick Repair. Hãy mỡ lại Office va kiểm tra trạng thái kích hoạt." -ForegroundColor Green
            }
            else {
                Write-Host "Không tìm thấy OfficeC2RClient.exe - có thể bạn đang dùng bản MSI (không phải Click-to-Run)." -ForegroundColor Yellow
                Write-Host "Hãy tự sửa chữa qua Control Panel > Programs > Microsoft Office > Change > Quick Repair." -ForegroundColor White
            }
        }
    }
    else {
        Write-Host "Không phát hiện file Ohook giả mạo (sppc.dll) tren may." -ForegroundColor Green
    }
}

# ========================================================================
# 5. GIAO DIỆN HIỂN THỊ TƯƠNG TÁC PHÍM H / 1 / 2 / 3
# ========================================================================

function Mask-Key {
    param([string]$key)
    if ($key -match "Không tìm thấy|Không thể|BBBBB-BBBBB-BBBBB-BBBBB-BBBBB") { return $key }
    if ($key.Length -eq 29) { return "XXXXX-XXXXX-XXXXX-XXXXX-" + $key.Substring(24, 5) }
    return "XXXXX-XXXXX-XXXXX-XXXXX-XXXXX"
}

$showKeys = $false

while ($true) {
    Clear-Host
    Write-Host "========================================================================" -ForegroundColor Gray
    Write-Host "                       CÔNG CỤ KIỂM TRA BẢN QUYỀN WINDOWS/OFFICE" -ForegroundColor White
    Write-Host "                               By Thanh Tâm Vip Pro             " -ForegroundColor White
    Write-Host "========================================================================" -ForegroundColor Gray
    Write-Host ""

    Write-Host "[I. THÔNG TIN PHẦN CỨNG MÁY TÍNH]" -ForegroundColor Cyan
    Write-Host "  • Mainboard   : " -NoNewline; Write-Host $motherboard -ForegroundColor White
    Write-Host "  • Bộ vi xử lý : " -NoNewline; Write-Host "$cpuName ($cpuCores cores, $cpuThreads threads)" -ForegroundColor White
    Write-Host "  • Bộ nhớ RAM  : " -NoNewline; Write-Host "$ramTotalGB GB (Tốc độ tối đa: $ramSpeed MHz, $ramSlots thanh cắm)" -ForegroundColor White
    Write-Host "  • Card đồ họa : " -NoNewline; Write-Host $gpuStr -ForegroundColor White
    Write-Host "  • Ổ lưu trữ   : " -NoNewline; Write-Host $diskStr -ForegroundColor White
    Write-Host ""

    Write-Host "[II. THÔNG TIN BẢN QUYỀN HỆ THỐNG]" -ForegroundColor Cyan
    Write-Host "  • Phiên bản Windows   : " -NoNewline; Write-Host $winEdition -ForegroundColor White
    Write-Host "  • Trạng thái kích hoạt: " -NoNewline
    if ($winStatus -like "*Đã kích hoạt*") { Write-Host $winStatus -ForegroundColor Green } else { Write-Host $winStatus -ForegroundColor Red }
    Write-Host "  • Kênh phân phối bản quyền: " -NoNewline; Write-Host $winChannel -ForegroundColor White

    $displayOemKey = if ($showKeys) { $oemKey } else { Mask-Key $oemKey }
    $displayRegKey = if ($showKeys) { $registryKey } else { Mask-Key $registryKey }

    Write-Host "  • Product Key (BIOS OEM)  : " -NoNewline
    if ($oemKey -eq "Không tìm thấy") { Write-Host $displayOemKey -ForegroundColor DarkGray }
    elseif ($oemKeyIsGVLK) { Write-Host "$displayOemKey  [CẢNH BÁO: GVLK - $oemKeyGVLKName]" -ForegroundColor Red }
    else { Write-Host $displayOemKey -ForegroundColor Yellow }

    Write-Host "  • Product Key (Registry)  : " -NoNewline
    if ($registryKey -like "*Không thể*") { Write-Host $displayRegKey -ForegroundColor DarkGray }
    elseif ($registryKeyIsGVLK) { Write-Host "$displayRegKey  [CẢNH BÁO: GVLK công khai - $registryKeyGVLKName - KHÔNG PHẢI KEY CHÍNH HÃNG]" -ForegroundColor Red }
    else { Write-Host $displayRegKey -ForegroundColor Yellow }

    if ($officeProducts.Count -gt 0) {
        Write-Host "  • Bản quyền MS Office : " -ForegroundColor Cyan
        foreach($off in $officeProducts){

    Write-Host "    - $($off.Name)" -ForegroundColor White

    Write-Host "      Trạng thái : " -NoNewline

    if($off.Status -eq "Đã kích hoạt"){
        Write-Host $off.Status -ForegroundColor Green
    }
    else{
        Write-Host $off.Status -ForegroundColor Yellow
    }

    if($off.Description){
        Write-Host "      Kênh      : $($off.Description)" -ForegroundColor Gray
    }

    if($off.ProductKey){
        Write-Host "      Key       : $($off.ProductKey)" -ForegroundColor Cyan
    }

    if($off.KmsServer){
        Write-Host "      KMS       : $($off.KmsServer)" -ForegroundColor Yellow
    }

    Write-Host ""

}
    } else {
        Write-Host "  • Bản quyền MS Office : " -NoNewline
        if ($validOspp) {
            Write-Host "Đã tìm thấy OSPP.VBS nhưng không đọc được dữ liệu." -ForegroundColor Yellow
        } else {
            Write-Host "Không tìm thấy thông tin kích hoạt hoặc file OSPP.VBS" -ForegroundColor DarkGray
        }
    }
    Write-Host ""

    Write-Host "[III. KẾT QUẢ QUÉT CÔNG CỤ CRACK / HACKTOOL]" -ForegroundColor Cyan
    $crackDetectedList = @(); $warningDetectedList = @()

    foreach ($res in $scanResults) {
        Write-Host "  " -NoNewline
        if ($res.Status -eq "OK") {
            Write-Host "[ SẠCH ] " -ForegroundColor Green -NoNewline; Write-Host "$($res.Name): $($res.Details)" -ForegroundColor White
        } elseif ($res.Status -eq "WARNING") {
            Write-Host "[ CẢNH BÁO ] " -ForegroundColor Yellow -NoNewline; Write-Host "$($res.Name): $($res.Details)" -ForegroundColor Yellow
            $warningDetectedList += $res
        } else {
            Write-Host "[ PHÁT HIỆN ] " -ForegroundColor Red -NoNewline; Write-Host "$($res.Name): $($res.Details)" -ForegroundColor Red
            $crackDetectedList += $res
        }
    }
    Write-Host ""

    Write-Host "[IV. KẾT LUẬN CHUNG]" -ForegroundColor Cyan
    if ($crackDetectedList.Count -gt 0) {
        Write-Host "==========================================================================" -ForegroundColor Red
        Write-Host "  HỆ THỐNG KHÔNG AN TOÀN! PHÁT HIỆN DẤU HIỆU CÀI ĐẶT CRACK." -ForegroundColor Red
        foreach ($crk in $crackDetectedList) { Write-Host "  - $($crk.Name): $($crk.Details)" -ForegroundColor Red }
        Write-Host "==========================================================================" -ForegroundColor Red
    } elseif ($warningDetectedList.Count -gt 0) {
        Write-Host "==========================================================================" -ForegroundColor Yellow
        Write-Host "  CÓ CẢNH BÁO. KHÔNG PHÁT HIỆN TRỰC TIẾP FILE CRACK, NHƯNG CÓ DẤU HIỆU CẦN KIỂM TRA THÊM (VD: KEY GVLK / KẾT NỐI KMS LẠ)." -ForegroundColor Yellow
        foreach ($w in $warningDetectedList) { Write-Host "  - $($w.Name): $($w.Details)" -ForegroundColor Yellow }
        Write-Host "==========================================================================" -ForegroundColor Yellow
    } else {
        Write-Host "==========================================================================" -ForegroundColor Green
        Write-Host "  KẾT LUẬN: HỆ THỐNG SẠCH / BẢN QUYỀN HỢP LỆ." -ForegroundColor Green
        Write-Host "==========================================================================" -ForegroundColor Green
    }
    Write-Host ""

    Write-Host "  [ H ] Ẩn/Hiện Key | [ 1 ] Gỡ Key Win | [ 2 ] Gỡ Key Office | [ 3 ] Xóa KMS | [ 4 ] Xóa Ohook | [ 5 ] Quét lại | [ Q/ESC ] Thoát" -ForegroundColor Cyan
    Write-Host "------------------------------------------------------------------------" -ForegroundColor Gray

    if ($testMode) { if (-not $showKeys) { $showKeys = $true; Start-Sleep -Milliseconds 300; continue } else { break } }

    $key = [Console]::ReadKey($true)
    if ($key.Key -eq 'H') {
        $showKeys = -not $showKeys
    }
    elseif ($key.Key -eq 'D1' -or $key.Key -eq 'NumPad1') {
        Write-Host ""
        $confirm = Read-Host "Bạn có chắc muốn gỡ Product Key Windows khỏi máy này? (Y/N)"
        if ($confirm -eq 'Y' -or $confirm -eq 'y') { Remove-WindowsKey }
        Write-Host ""
        Write-Host "Mẹo: Nhấn [5] ở menu chính để quét lại và kiểm tra kết quả mới nhất." -ForegroundColor DarkCyan
        Write-Host "Nhấn phím bất kỳ để quay lại menu..." -ForegroundColor Gray
        [Console]::ReadKey($true) | Out-Null
    }
    elseif ($key.Key -eq 'D2' -or $key.Key -eq 'NumPad2') {
        Write-Host ""
        $confirm = Read-Host "Bạn có chắc muốn gỡ Product Key Windows khỏi máy này? (Y/N)"
        if ($confirm -eq 'Y' -or $confirm -eq 'y') { Remove-OfficeKey }
        Write-Host ""
        Write-Host "Mẹo: Nhấn [5] ở menu chính để quét lại và kiểm tra kết quả mới nhất." -ForegroundColor DarkCyan
        Write-Host "Nhấn phím bất kỳ để quay lại menu..." -ForegroundColor Gray
        [Console]::ReadKey($true) | Out-Null
    }
    elseif ($key.Key -eq 'D3' -or $key.Key -eq 'NumPad3') {
        Write-Host ""
        $confirm = Read-Host "Bạn có chắc muốn xóa cấu hình KMS (Windows + Office) khỏi máy này? (Y/N)"
        if ($confirm -eq 'Y' -or $confirm -eq 'y') { Clear-KMS }
        Write-Host ""
        Write-Host "Meo: Nhan [5] o menu chinh de quet lai va kiem tra ket qua moi nhat." -ForegroundColor DarkCyan
        Write-Host "Nhan phim bat ky de quay lai menu..." -ForegroundColor Gray
        [Console]::ReadKey($true) | Out-Null
    }
    elseif ($key.Key -eq 'D4' -or $key.Key -eq 'NumPad4') {
        Write-Host ""
        $confirm = Read-Host "Bạn có chắc muốn gỡ bỏ file Ohook giả mạo (sppc.dll) khỏi máy này? (Y/N)"
        if ($confirm -eq 'Y' -or $confirm -eq 'y') { Remove-OfficeOhook }
        Write-Host ""
        Write-Host "Mẹo: Nhấn [5] ở menu chính để quét lại và kiểm tra kết quả mới nhất." -ForegroundColor DarkCyan
        Write-Host "Nhấn phím bất kỳ để quay lại menu..." -ForegroundColor Gray
        [Console]::ReadKey($true) | Out-Null
    }
    elseif ($key.Key -eq 'D5' -or $key.Key -eq 'NumPad5') {
        Write-Host ""
        Write-Host "[*] Đang quét hệ thống và thu thập dữ liệu phần cứng/bản quyền. Vui lòng chờ..." -ForegroundColor Yellow
        . $RunLicenseAndCrackScan
        Write-Host "Đã quét lại xong. Kết quả sẽ được cập nhật." -ForegroundColor Green
        Start-Sleep -Milliseconds 700
    }
    elseif ($key.Key -eq 'Q' -or $key.Key -eq 'Escape') { break }
}

Write-Host "Đã thoát chương trình." -ForegroundColor Green