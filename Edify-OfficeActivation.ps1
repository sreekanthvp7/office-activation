param(
    [string]$ProductKey = ""
)
<#
    Edify Office 2021 Activation Utility
    - Checks Microsoft Office is installed and is Office 2021 Professional Plus Retail
    - Reads activation status (OSPP.VBS /dstatus)
    - Removes Grace licenses (and optionally any other foreign keys)
    - Activates with the customer's product key (or falls back to opening Word)
    - Confirms final status and writes a local log (BIOS serial + last 5 of key)

    Run:
      irm https://msactivate.winuall.com | iex
    or download and run Run-OfficeActivation.cmd
#>

$ErrorActionPreference = "Stop"
$ToolVersion  = "1.2.1"
# Download sources tried in order when relaunching as Administrator
$SelfUrls     = @(
    "https://msactivate.winuall.com",
    "https://sreekanthvp7.github.io/office-activation/",
    "https://raw.githubusercontent.com/sreekanthvp7/office-activation/main/Edify-OfficeActivation.ps1"
)
$TargetPattern = "Office21ProPlus2021.*Retail"
$LogDir  = Join-Path $env:ProgramData "Edify\OfficeActivation"
$LogCsv  = Join-Path $LogDir "activation_log.csv"

# ---------------------------------------------------------------- helpers
function Write-Head($text) {
    Write-Host ""
    Write-Host ("=" * 64) -ForegroundColor DarkCyan
    Write-Host "  $text" -ForegroundColor Cyan
    Write-Host ("=" * 64) -ForegroundColor DarkCyan
}
function Write-Ok($t)   { Write-Host "  [OK]   $t" -ForegroundColor Green }
function Write-Info($t) { Write-Host "  [..]   $t" -ForegroundColor Gray }
function Write-Warn($t) { Write-Host "  [!!]   $t" -ForegroundColor Yellow }
function Write-Fail($t) { Write-Host "  [XX]   $t" -ForegroundColor Red }

function Ask-YesNo($question, [bool]$default = $true) {
    $suffix = if ($default) { "[Y/n]" } else { "[y/N]" }
    $a = Read-Host "  $question $suffix"
    if ([string]::IsNullOrWhiteSpace($a)) { return $default }
    return $a.Trim().ToUpper().StartsWith("Y")
}

function Exit-Tool([int]$code) {
    Write-Host ""
    Read-Host "  Press Enter to close" | Out-Null
    exit $code
}

# Any unexpected error: show it and wait, so the window never just disappears
trap {
    Write-Host ""
    Write-Fail "Unexpected error: $($_.Exception.Message)"
    Write-Info "At line $($_.InvocationInfo.ScriptLineNumber): $($_.InvocationInfo.Line.Trim())"
    Write-Info "Please send a screenshot of this window to Edify support."
    try { Stop-Transcript | Out-Null } catch { }
    Exit-Tool 99
}

# ---------------------------------------------------------------- admin check / self-elevate
$isAdmin = ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()
           ).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)

if (-not $isAdmin) {
    Write-Warn "Administrator rights are required. Opening an Administrator window..."
    if ([string]::IsNullOrEmpty($PSCommandPath)) {
        # Started with: irm <url> | iex  -> download again in the elevated window,
        # trying each source in turn, and pause on failure instead of closing
        $urlList = ($SelfUrls | ForEach-Object { "'$_'" }) -join ","
        $boot = @"
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
`$code = `$null
foreach (`$u in @($urlList)) {
    try { `$code = Invoke-RestMethod -Uri `$u -UseBasicParsing; if (`$code -match 'Edify Office 2021 Activation') { break } else { `$code = `$null } } catch { }
}
if (`$code) { Invoke-Expression `$code }
else { Write-Host 'Could not download the Edify activation tool. Check the internet connection.' -ForegroundColor Red; Read-Host 'Press Enter to close' }
"@
        $enc = [Convert]::ToBase64String([Text.Encoding]::Unicode.GetBytes($boot))
        $argList = "-NoProfile -ExecutionPolicy Bypass -EncodedCommand $enc"
    } else {
        $argList = "-NoProfile -ExecutionPolicy Bypass -File `"$PSCommandPath`""
        if ($ProductKey) { $argList += " -ProductKey `"$ProductKey`"" }
    }
    try {
        Start-Process powershell.exe -Verb RunAs -ArgumentList $argList
        Write-Ok "Continue in the new Administrator window. You can close this one."
    } catch {
        Write-Fail "Administrator permission was not given. Please allow the prompt, or open PowerShell as Administrator and run the command again."
    }
    return
}

Start-Transcript -Path (Join-Path $env:TEMP "Edify-OfficeActivation_transcript.txt") -Force | Out-Null

# ---------------------------------------------------------------- system info
Write-Head "Edify Office 2021 Activation Utility v$ToolVersion"

$bios = Get-CimInstance Win32_BIOS
$cs   = Get-CimInstance Win32_ComputerSystem
$SystemInfo = [pscustomobject]@{
    ComputerName = $env:COMPUTERNAME
    BiosSerial   = ($bios.SerialNumber).Trim()
    Manufacturer = ($cs.Manufacturer).Trim()
    Model        = ($cs.Model).Trim()
}
Write-Info "Computer     : $($SystemInfo.ComputerName)"
Write-Info "BIOS Serial  : $($SystemInfo.BiosSerial)"
Write-Info "Device       : $($SystemInfo.Manufacturer) $($SystemInfo.Model)"

# ---------------------------------------------------------------- step 1: office installed?
Write-Head "Step 1: Checking Microsoft Office installation"

$c2rKey = "HKLM:\SOFTWARE\Microsoft\Office\ClickToRun\Configuration"
$OnlineSetupUrl = "https://c2rsetup.officeapps.live.com/c2r/download.aspx?ProductreleaseID=ProPlus2021Retail&platform=x64&language=en-us&version=O16GA"
$OfflineImgUrl  = "https://officecdn.microsoft.com/db/492350f6-3a01-4f97-b9c0-c7c6ddf67d60/media/en-us/ProPlus2021Retail.img"

function Get-C2RConfig {
    if (Test-Path $c2rKey) { return Get-ItemProperty $c2rKey }
    return $null
}

function Save-Download([string]$url, [string]$dest) {
    [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
    Write-Info "Downloading to $dest ..."
    try {
        Start-BitsTransfer -Source $url -Destination $dest -DisplayName "Edify Office Download" -ErrorAction Stop
    } catch {
        Write-Warn "BITS download failed, retrying with direct download (no progress bar)..."
        $old = $ProgressPreference
        $ProgressPreference = "SilentlyContinue"
        Invoke-WebRequest -Uri $url -OutFile $dest -UseBasicParsing
        $ProgressPreference = $old
    }
    if (-not (Test-Path $dest) -or (Get-Item $dest).Length -lt 1MB) {
        throw "Download failed or file is incomplete: $dest"
    }
    Write-Ok ("Downloaded {0:N0} MB" -f ((Get-Item $dest).Length / 1MB))
}

function Wait-OfficeInstalled([int]$timeoutMin = 45) {
    Write-Info "Waiting for Office installation to finish (up to $timeoutMin minutes)..."
    $deadline = (Get-Date).AddMinutes($timeoutMin)
    while ((Get-Date) -lt $deadline) {
        $cfg = Get-C2RConfig
        $busy = Get-Process -Name "OfficeC2RClient", "setup", "OfficeSetup" -ErrorAction SilentlyContinue
        if ($cfg -and ($cfg.ProductReleaseIds -split ",") -contains "ProPlus2021Retail" -and -not $busy) {
            Write-Ok "Office installation detected."
            return $true
        }
        Start-Sleep -Seconds 15
    }
    return $false
}

function Install-Office {
    Write-Host ""
    Write-Host "  How would you like to install Office Professional Plus 2021?" -ForegroundColor Cyan
    Write-Host "    1. Online installer  (small download, installs over internet)"
    Write-Host "    2. Offline image     (about 4 GB download, then installs from it)"
    Write-Host "    3. Cancel"
    $choice = Read-Host "  Choose 1, 2 or 3"

    switch ($choice.Trim()) {
        "1" {
            $exe = Join-Path $env:TEMP "OfficeSetup_ProPlus2021Retail.exe"
            Save-Download $OnlineSetupUrl $exe
            Write-Info "Starting Office installer. Do not close the Office window."
            Start-Process -FilePath $exe -Wait
            return (Wait-OfficeInstalled 45)
        }
        "2" {
            $drive = (Get-Item $env:ProgramData).PSDrive
            $freeGB = [math]::Round((Get-PSDrive $drive.Name).Free / 1GB, 1)
            if ($freeGB -lt 6) {
                Write-Fail "Only $freeGB GB free on $($drive.Name): drive. At least 6 GB is needed. Use the online installer instead."
                return $false
            }
            if (-not (Test-Path $LogDir)) { New-Item -ItemType Directory -Path $LogDir -Force | Out-Null }
            $img = Join-Path $LogDir "ProPlus2021Retail.img"
            if ((Test-Path $img) -and (Get-Item $img).Length -gt 3GB) {
                Write-Info "Using previously downloaded image: $img"
            } else {
                Save-Download $OfflineImgUrl $img
            }
            Write-Info "Mounting image..."
            $mount = Mount-DiskImage -ImagePath $img -PassThru
            $letter = ($mount | Get-Volume).DriveLetter
            try {
                $setup = "$($letter):\Setup.exe"
                if (-not (Test-Path $setup)) { throw "Setup.exe not found in mounted image." }
                Write-Info "Starting Office setup from image. Do not close the Office window."
                Start-Process -FilePath $setup -Wait
                $ok = Wait-OfficeInstalled 45
            } finally {
                Dismount-DiskImage -ImagePath $img | Out-Null
                Write-Info "Image unmounted."
            }
            if ($ok -and (Ask-YesNo "Delete the downloaded image to free space?" $true)) {
                Remove-Item $img -Force
                Write-Ok "Image deleted."
            }
            return $ok
        }
        default { return $false }
    }
}

$c2r = Get-C2RConfig

if (-not $c2r -or [string]::IsNullOrEmpty($c2r.ProductReleaseIds)) {
    Write-Warn "Microsoft Office is not installed on this PC."
    $installed = $false
    if (Ask-YesNo "Download and install Office Professional Plus 2021 now?" $true) {
        try { $installed = Install-Office } catch { Write-Fail $_.Exception.Message }
    }
    if (-not $installed) {
        Write-Fail "Office is not installed. Please install it and run this tool again."
        Stop-Transcript | Out-Null
        Exit-Tool 1
    }
    $c2r = Get-C2RConfig
}

$products = $c2r.ProductReleaseIds -split ","
Write-Info "Installed products : $($c2r.ProductReleaseIds)"
Write-Info "Version            : $($c2r.VersionToReport) ($($c2r.Platform))"

if ($products -notcontains "ProPlus2021Retail") {
    Write-Fail "Office Professional Plus 2021 Retail is NOT the installed product."
    Write-Info "Expected : ProPlus2021Retail"
    Write-Info "Found    : $($c2r.ProductReleaseIds)"
    Write-Info "Please contact Edify support."
    Stop-Transcript | Out-Null
    Exit-Tool 2
}
Write-Ok "Office Professional Plus 2021 Retail is installed."

# ---------------------------------------------------------------- locate OSPP.VBS
$ospp = @(
    "$env:ProgramFiles\Microsoft Office\root\Office16\OSPP.VBS",
    "$env:ProgramFiles\Microsoft Office\Office16\OSPP.VBS",
    "${env:ProgramFiles(x86)}\Microsoft Office\root\Office16\OSPP.VBS",
    "${env:ProgramFiles(x86)}\Microsoft Office\Office16\OSPP.VBS"
) | Where-Object { $_ -and (Test-Path $_) } | Select-Object -First 1

if (-not $ospp) {
    Write-Fail "OSPP.VBS not found. Office installation may be damaged."
    Stop-Transcript | Out-Null
    Exit-Tool 3
}
Write-Info "OSPP.VBS : $ospp"

function Invoke-Ospp([string]$arg) {
    $out = & cscript.exe //Nologo "$ospp" $arg 2>&1 | Out-String
    return $out
}

function Get-OfficeLicenses {
    $raw = Invoke-Ospp "/dstatus"
    $blocks = $raw -split "-{20,}"
    $list = @()
    foreach ($b in $blocks) {
        if ($b -notmatch "LICENSE NAME:") { continue }
        $name   = if ($b -match "LICENSE NAME:\s*(.+)")   { $Matches[1].Trim() } else { "" }
        $status = if ($b -match "LICENSE STATUS:\s*(.+)") { $Matches[1].Trim().Trim("-") } else { "" }
        $last5  = if ($b -match "Last 5 characters of installed product key:\s*(\S+)") { $Matches[1].Trim() } else { "" }
        $grace  = if ($b -match "REMAINING GRACE:\s*(.+)") { $Matches[1].Trim() } else { "" }
        $list += [pscustomobject]@{
            Name     = $name
            Status   = $status
            Last5    = $last5
            Grace    = $grace
            IsGrace  = ($name -match "_Grace")
            IsTarget = ($name -match $TargetPattern -and $name -notmatch "_Grace")
        }
    }
    return ,$list
}

function Show-Licenses($list) {
    if ($list.Count -eq 0) { Write-Info "No product keys installed."; return }
    $list | Select-Object @{n="Last5";e={$_.Last5}},
                          @{n="Status";e={$_.Status}},
                          @{n="Type";e={ if ($_.IsGrace) {"GRACE"} elseif ($_.IsTarget) {"TARGET"} else {"OTHER"} }},
                          @{n="License";e={$_.Name -replace "^Office 21,\s*",""}} |
            Format-Table -AutoSize | Out-String | Write-Host
}

function Remove-Key([string]$last5, [string]$label) {
    Write-Info "Removing $label key ending $last5 ..."
    $r = Invoke-Ospp "/unpkey:$last5"
    if ($r -match "successful") { Write-Ok "Removed key ending $last5." ; return $true }
    Write-Fail "Could not remove key ending $last5."
    Write-Host $r
    return $false
}

function Write-ActivationLog($result, $lic) {
    if (-not (Test-Path $LogDir)) { New-Item -ItemType Directory -Path $LogDir -Force | Out-Null }
    $row = [pscustomobject]@{
        Timestamp    = (Get-Date).ToString("yyyy-MM-dd HH:mm:ss")
        ComputerName = $SystemInfo.ComputerName
        BiosSerial   = $SystemInfo.BiosSerial
        Manufacturer = $SystemInfo.Manufacturer
        Model        = $SystemInfo.Model
        OfficeVer    = $c2r.VersionToReport
        LicenseName  = if ($lic) { $lic.Name } else { "" }
        KeyLast5     = if ($lic) { $lic.Last5 } else { "" }
        Status       = if ($lic) { $lic.Status } else { "" }
        Result       = $result
        ToolVersion  = $ToolVersion
    }
    $row | Export-Csv -Path $LogCsv -Append -NoTypeInformation -Encoding UTF8
    return $row
}

# ---------------------------------------------------------------- step 2: current status
Write-Head "Step 2: Current activation status"
$lics = Get-OfficeLicenses
Show-Licenses $lics

# ---------------------------------------------------------------- step 3: cleanup
Write-Head "Step 3: Cleaning up Grace / unwanted licenses"

$graceList = @($lics | Where-Object { $_.IsGrace -and $_.Last5 })
$otherList = @($lics | Where-Object { -not $_.IsGrace -and -not $_.IsTarget -and $_.Last5 })

if ($graceList.Count -eq 0) { Write-Ok "No Grace licenses found." }
foreach ($g in $graceList) { Remove-Key $g.Last5 "Grace" | Out-Null }

if ($otherList.Count -gt 0) {
    Write-Warn "Found other Office product keys that are not Office 2021 Pro Plus Retail:"
    foreach ($o in $otherList) { Write-Info "  $($o.Last5)  $($o.Status)  $($o.Name)" }
    if (Ask-YesNo "Remove these other keys?" $true) {
        foreach ($o in $otherList) { Remove-Key $o.Last5 "other" | Out-Null }
    }
}

$lics = Get-OfficeLicenses
$active = $lics | Where-Object { $_.IsTarget -and $_.Status -eq "LICENSED" } | Select-Object -First 1

# ---------------------------------------------------------------- step 4: activate if needed
if ($active) {
    Write-Head "Step 4: Activation"
    Write-Ok "Office is already activated (key ending $($active.Last5)). Nothing to do."
} else {
    Write-Head "Step 4: Activating Office"

    # A target key may already be installed but not activated: try /act first
    $pending = $lics | Where-Object { $_.IsTarget -and $_.Last5 } | Select-Object -First 1
    if ($pending) {
        Write-Info "Key ending $($pending.Last5) is installed but status is $($pending.Status). Trying online activation..."
        $r = Invoke-Ospp "/act"
        $lics = Get-OfficeLicenses
        $active = $lics | Where-Object { $_.IsTarget -and $_.Status -eq "LICENSED" } | Select-Object -First 1
        if (-not $active) {
            Write-Warn "Activation of the existing key did not succeed."
            if (Ask-YesNo "Remove key ending $($pending.Last5) and enter a new key?" $true) {
                Remove-Key $pending.Last5 "unactivated" | Out-Null
            }
        }
    }

    $tries = 0
    while (-not $active -and $tries -lt 3) {
        $tries++
        $key = $ProductKey
        $ProductKey = ""   # use the parameter only on the first try
        if (-not $key) {
            $key = Read-Host "  Enter your Office 2021 product key (XXXXX-XXXXX-XXXXX-XXXXX-XXXXX)"
        }
        $key = ($key -replace "\s", "").ToUpper()
        if ($key -notmatch "^[A-Z0-9]{5}(-[A-Z0-9]{5}){4}$") {
            Write-Fail "Invalid key format. Please check and try again."
            continue
        }

        Write-Info "Installing product key..."
        $r = Invoke-Ospp "/inpkey:$key"
        if ($r -notmatch "successful") {
            Write-Fail "Key could not be installed. It may be wrong or not valid for Office 2021 Pro Plus."
            Write-Host $r
            continue
        }
        Write-Ok "Product key installed."

        Write-Info "Activating online (needs internet)..."
        $r = Invoke-Ospp "/act"
        $lics = Get-OfficeLicenses
        $keyLast5 = $key.Substring($key.Length - 5)
        $active = $lics | Where-Object { $_.Last5 -eq $keyLast5 -and $_.Status -eq "LICENSED" } | Select-Object -First 1

        if (-not $active) {
            Write-Warn "Online activation did not complete."
            Write-Host $r
            if (Ask-YesNo "Open Microsoft Word to finish activation there?" $true) {
                $word = @(
                    "$env:ProgramFiles\Microsoft Office\root\Office16\WINWORD.EXE",
                    "${env:ProgramFiles(x86)}\Microsoft Office\root\Office16\WINWORD.EXE"
                ) | Where-Object { Test-Path $_ } | Select-Object -First 1
                if ($word) {
                    Start-Process $word
                    Write-Info "Complete the activation steps in Word (File > Account), then close Word."
                    Read-Host "  Press Enter here once done" | Out-Null
                    $lics = Get-OfficeLicenses
                    $active = $lics | Where-Object { $_.IsTarget -and $_.Status -eq "LICENSED" } | Select-Object -First 1
                } else {
                    Write-Fail "Word not found."
                }
            }
            break
        }
    }
}

# ---------------------------------------------------------------- step 5: final validation
Write-Head "Step 5: Final validation"
$lics = Get-OfficeLicenses
Show-Licenses $lics
$active    = $lics | Where-Object { $_.IsTarget -and $_.Status -eq "LICENSED" } | Select-Object -First 1
$graceLeft = @($lics | Where-Object { $_.IsGrace })

if ($active -and $graceLeft.Count -eq 0) {
    $log = Write-ActivationLog "ACTIVATED" $active
    Write-Ok "Office Professional Plus 2021 is ACTIVATED."
    Write-Ok "Key ending : $($active.Last5)"
    Write-Ok "BIOS Serial: $($SystemInfo.BiosSerial)"
    Write-Info "Log saved  : $LogCsv"
    $code = 0
} elseif ($active) {
    $log = Write-ActivationLog "ACTIVATED_GRACE_LEFT" $active
    Write-Warn "Office is activated, but a Grace entry could not be removed. Please contact Edify support."
    $code = 4
} else {
    $log = Write-ActivationLog "NOT_ACTIVATED" ($lics | Where-Object { $_.IsTarget } | Select-Object -First 1)
    Write-Fail "Office is NOT activated. Please contact Edify support with a screenshot of this window."
    $code = 5
}

Stop-Transcript | Out-Null
Exit-Tool $code
