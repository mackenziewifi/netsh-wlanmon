#Requires -Version 5.1
<#
.SYNOPSIS
    WLANMon - live Wi-Fi monitor with roaming log and configurable multi-target ping graph.

.DESCRIPTION
    Polls 'netsh wlan show interfaces' once a second and shows signal, channel, rates and
    security in a resizable dark UI. Records roaming events, and pings any number of
    user-defined targets, graphing latency and loss (with roam markers and an optional
    RSSI overlay). Optional CSV logging of WLAN state and ping results.

    No admin rights are needed. Run with:
        powershell -ExecutionPolicy Bypass -File .\WLANMon.ps1

    An improved version of https://github.com/mackenziewifi/netsh-wlanmon (this repo's upstream),
    which was inspired by Nigel Bowden's script:
    http://wifinigel.blogspot.com/2016/09/getting-data-out-of-windows-netsh-wlan.html
    which was inspired by Matt Frederick's post:
    https://finesine.com/2016/09/17/using-netsh-wlan-show-interfaces-to-monitor-associationroaming/

.PARAMETER LibraryOnly
    Define the functions and return without showing the UI (used for testing).

.PARAMETER Headless
    Run with no window: ping the saved targets, poll the Wi-Fi adapter, sample airtime of the
    connected AP and write all three CSV logs until Ctrl+C (or -Minutes elapses). Uses the saved
    settings (targets, interval, log folder and prefix) but always logs and never changes them.

.PARAMETER Minutes
    With -Headless: stop after this many minutes. 0 (default) runs until stopped.

.PARAMETER LogFolder
    With -Headless: write the logs here instead of the saved log folder.

.PARAMETER Interface
    With -Headless: name of the Wi-Fi interface to watch (default: the first one).

.NOTES
    Version history
    BETA v0.01  Original
    BETA v0.02  Log output changed to ASCII so the CSV opens correctly in Excel
    v1.0.0-beta Rewrite: timer-based (no UI freeze), structured netsh parsing, multi-interface,
                configurable multi-target ping with live graph, redesigned resizable UI,
                persisted settings, safer CSV logging.
#>
[CmdletBinding()]
param(
    [switch]$LibraryOnly,
    [switch]$Headless,
    [ValidateRange(0, 100000)][int]$Minutes = 0,
    [string]$LogFolder = '',
    [string]$Interface = ''
)

$script:AppVersion = '1.0.0-beta'

# --------------------------------------------------------------------------------------
# Native helpers (DPI awareness, dark scrollbars/headers on list views)
# --------------------------------------------------------------------------------------
if (-not ('WlanMon.Native' -as [type])) {
    Add-Type -Namespace WlanMon -Name Native -MemberDefinition @'
[System.Runtime.InteropServices.DllImport("user32.dll")] public static extern bool SetProcessDPIAware();
[System.Runtime.InteropServices.DllImport("uxtheme.dll", CharSet = System.Runtime.InteropServices.CharSet.Unicode)]
public static extern int SetWindowTheme(System.IntPtr hWnd, string pszSubAppName, string pszSubIdList);
[System.Runtime.InteropServices.DllImport("wlanapi.dll")]
public static extern uint WlanOpenHandle(uint dwClientVersion, System.IntPtr pReserved, out uint pdwNegotiatedVersion, out System.IntPtr phClientHandle);
[System.Runtime.InteropServices.DllImport("wlanapi.dll")]
public static extern uint WlanCloseHandle(System.IntPtr hClientHandle, System.IntPtr pReserved);
[System.Runtime.InteropServices.DllImport("wlanapi.dll")]
public static extern uint WlanScan(System.IntPtr hClientHandle, ref System.Guid pInterfaceGuid, System.IntPtr pDot11Ssid, System.IntPtr pIeData, System.IntPtr pReserved);
[System.Runtime.InteropServices.DllImport("wlanapi.dll")]
public static extern uint WlanGetNetworkBssList(System.IntPtr hClientHandle, ref System.Guid pInterfaceGuid, System.IntPtr pDot11Ssid, int dot11BssType, bool bSecurityEnabled, System.IntPtr pReserved, out System.IntPtr ppWlanBssList);
[System.Runtime.InteropServices.DllImport("wlanapi.dll")]
public static extern void WlanFreeMemory(System.IntPtr pMemory);
[System.Runtime.InteropServices.DllImport("wlanapi.dll")]
public static extern uint WlanQueryInterface(System.IntPtr hClientHandle, ref System.Guid pInterfaceGuid, int OpCode, System.IntPtr pReserved, out uint pdwDataSize, out System.IntPtr ppData, System.IntPtr pWlanOpcodeValueType);
'@
}
try { [void][WlanMon.Native]::SetProcessDPIAware() } catch { }

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
[System.Windows.Forms.Application]::EnableVisualStyles()

$script:Inv = [System.Globalization.CultureInfo]::InvariantCulture

function Get-Color { param([string]$Hex) [System.Drawing.ColorTranslator]::FromHtml($Hex) }

$script:C = @{
    Bg     = Get-Color '#0F1115'
    Panel  = Get-Color '#171A21'
    Panel2 = Get-Color '#1F2430'
    Border = Get-Color '#2A2F3A'
    Text   = Get-Color '#E6E8EB'
    Muted  = Get-Color '#9AA3AF'
    Good   = Get-Color '#4ADE80'
    Bad    = Get-Color '#F87171'
    Warn   = Get-Color '#FBBF24'
    Accent = Get-Color '#60A5FA'
    Roam   = Get-Color '#C084FC'
    Rssi   = Get-Color '#8B93A1'
}

# Colour-blind-friendly palette (Okabe-Ito) for ping targets
$script:Palette = @('#56B4E9', '#E69F00', '#009E73', '#F0E442', '#CC79A7', '#D55E00', '#0072B2', '#FFFFFF')

# --------------------------------------------------------------------------------------
# Settings
# --------------------------------------------------------------------------------------
$script:SettingsPath = Join-Path ([Environment]::GetFolderPath('ApplicationData')) 'WLANMon\settings.json'
$script:MaxTargets = 16

function Get-DefaultSettings {
    [ordered]@{
        SignalThreshold  = -65
        RateThreshold    = 24
        LatencyThreshold = 100
        LogEnabled       = $true
        LogFolder        = (Join-Path ([Environment]::GetFolderPath('MyDocuments')) 'WLANMon')
        LogName          = 'WLANMonLog'
        PingIntervalMs   = 1000
        PingTimeoutMs    = 1000
        PingSize         = 32
        WindowMinutes    = 5
        ShowRssi         = $true
        AirScan          = $false
        DnsAuto          = $true
        WindowWidth    = 1100
        WindowHeight     = 760
        Targets          = @(
            @{ Name = 'Default gateway'; Host = 'gateway'; Enabled = $true },
            @{ Name = 'Google DNS'; Host = '8.8.8.8'; Enabled = $true }
        )
    }
}

function Test-PingHost {
    param([string]$HostName)
    if ([string]::IsNullOrWhiteSpace($HostName)) { return $false }
    $h = $HostName.Trim()
    if ($h -ieq 'gateway' -or $h -ieq 'dns') { return $true }
    $ip = $null
    if ([System.Net.IPAddress]::TryParse($h, [ref]$ip)) {
        return ($h.Contains(':') -or ($h -split '\.').Count -eq 4)
    }
    if ($h -match '^\d+$') { return $false }
    return ($h -match '^(?=.{1,253}$)[a-zA-Z0-9]([a-zA-Z0-9-]{0,61}[a-zA-Z0-9])?(\.[a-zA-Z0-9]([a-zA-Z0-9-]{0,61}[a-zA-Z0-9])?)*$')
}

function Limit-Value {
    param($Value, $Min, $Max, $Default)
    $n = 0
    if (-not [double]::TryParse([string]$Value, [System.Globalization.NumberStyles]::Float, $script:Inv, [ref]$n)) { return $Default }
    [int][math]::Min($Max, [math]::Max($Min, $n))
}

function Import-Settings {
    $s = Get-DefaultSettings
    if (-not (Test-Path -LiteralPath $script:SettingsPath)) { return $s }
    try {
        $j = Get-Content -LiteralPath $script:SettingsPath -Raw -ErrorAction Stop | ConvertFrom-Json -ErrorAction Stop
    } catch { return $s }

    if ($null -ne $j.SignalThreshold)  { $s.SignalThreshold  = Limit-Value $j.SignalThreshold -100 -30 $s.SignalThreshold }
    if ($null -ne $j.RateThreshold)    { $s.RateThreshold    = Limit-Value $j.RateThreshold 0 10000 $s.RateThreshold }
    if ($null -ne $j.LatencyThreshold) { $s.LatencyThreshold = Limit-Value $j.LatencyThreshold 1 10000 $s.LatencyThreshold }
    if ($null -ne $j.PingIntervalMs)   { $s.PingIntervalMs   = Limit-Value $j.PingIntervalMs 200 60000 $s.PingIntervalMs }
    if ($null -ne $j.PingTimeoutMs)    { $s.PingTimeoutMs    = Limit-Value $j.PingTimeoutMs 100 30000 $s.PingTimeoutMs }
    if ($null -ne $j.PingSize)         { $s.PingSize         = Limit-Value $j.PingSize 1 1472 $s.PingSize }
    if ($null -ne $j.WindowMinutes -and @(1, 5, 15, 30) -contains [int]$j.WindowMinutes) { $s.WindowMinutes = [int]$j.WindowMinutes }
    if ($null -ne $j.WindowWidth)      { $s.WindowWidth      = Limit-Value $j.WindowWidth 900 5000 $s.WindowWidth }
    if ($null -ne $j.WindowHeight)     { $s.WindowHeight     = Limit-Value $j.WindowHeight 620 5000 $s.WindowHeight }
    if ($null -ne $j.LogEnabled)       { $s.LogEnabled = [bool]$j.LogEnabled }
    if ($null -ne $j.ShowRssi)         { $s.ShowRssi = [bool]$j.ShowRssi }
    if ($null -ne $j.AirScan)          { $s.AirScan = [bool]$j.AirScan }
    if ($j.LogFolder -is [string] -and $j.LogFolder.Trim()) { $s.LogFolder = $j.LogFolder.Trim() }
    if ($j.LogName -is [string] -and $j.LogName.Trim())     { $s.LogName = $j.LogName.Trim() }

    if ($null -ne $j.Targets) {
        $list = New-Object System.Collections.Generic.List[object]
        foreach ($t in @($j.Targets)) {
            if ($t.Host -is [string] -and (Test-PingHost $t.Host) -and $t.Name -is [string] -and $t.Name.Trim() -and $list.Count -lt $script:MaxTargets) {
                $list.Add(@{ Name = $t.Name.Trim(); Host = $t.Host.Trim(); Enabled = ($t.Enabled -ne $false) })
            }
        }
        if ($list.Count -gt 0) { $s.Targets = $list.ToArray() }
    }

    # DNS servers are now added automatically (one target per server the adapter actually has), so drop the
    # fixed 'dns1' / 'dns2' entries that earlier builds saved. DnsAuto defaults to on.
    $s.Targets = @($s.Targets | Where-Object { $_.Host -notmatch '^(?i)dns[12]?$' })
    $s.DnsAuto = $(if ($null -ne $j.DnsAuto) { [bool]$j.DnsAuto } else { $true })
    $s
}

function Export-Settings {
    try {
        $out = [ordered]@{}
        foreach ($k in $script:S.Keys) { if ($k -ne 'Targets') { $out[$k] = $script:S[$k] } }
        $out['Targets'] = @($script:Targets | Where-Object { -not $_.Auto } | ForEach-Object { [ordered]@{ Name = $_.Name; Host = $_.Host; Enabled = [bool]$_.Enabled } })
        $dir = Split-Path -Parent $script:SettingsPath
        if (-not (Test-Path -LiteralPath $dir)) { [void](New-Item -ItemType Directory -Path $dir -Force) }
        $out | ConvertTo-Json -Depth 4 | Set-Content -LiteralPath $script:SettingsPath -Encoding UTF8
    } catch { }
}

# --------------------------------------------------------------------------------------
# WLAN parsing
# --------------------------------------------------------------------------------------
function Get-WlanInterfaces {
    # Parse 'netsh wlan show interfaces' into one key/value table per interface.
    # A new interface block starts whenever the first key (the interface "Name") repeats.
    $raw = & netsh.exe wlan show interfaces 2>&1
    $list = New-Object System.Collections.Generic.List[hashtable]
    $cur = $null
    $firstKey = $null
    foreach ($line in $raw) {
        if ("$line" -match '^\s+(.+?)\s+:\s?(.*)$') {
            $k = $Matches[1].Trim()
            $v = $Matches[2].Trim()
            if (-not $firstKey) { $firstKey = $k }
            if ($k -eq $firstKey) { $cur = @{}; $list.Add($cur) }
            if ($cur -and -not $cur.ContainsKey($k)) { $cur[$k] = $v }
        }
    }
    , $list
}

function Get-Field {
    param([hashtable]$Table, [string[]]$Keys)
    foreach ($k in $Keys) { if ($Table.ContainsKey($k) -and $Table[$k]) { return $Table[$k] } }
    ''
}

function ConvertTo-Number {
    param([string]$Text)
    if ($Text -match '(\d+(\.\d+)?)') { return [double]::Parse($Matches[1], $script:Inv) }
    $null
}

function ConvertTo-WlanState {
    param([hashtable]$H)
    $sigPct = $null
    if ((Get-Field $H @('Signal')) -match '(\d+)') { $sigPct = [int]$Matches[1] }
    $ssid = Get-Field $H @('SSID')
    $state = Get-Field $H @('State')
    [pscustomobject]@{
        Name        = Get-Field $H @('Name')
        Description = Get-Field $H @('Description')
        Guid        = Get-Field $H @('GUID')
        Mac         = Get-Field $H @('Physical address')
        State       = $state
        Connected   = ($state -ieq 'connected' -or ($ssid -and $null -ne $sigPct))
        Ssid        = $ssid
        Bssid       = Get-Field $H @('BSSID', 'AP BSSID')
        NetworkType = Get-Field $H @('Network type')
        RadioType   = Get-Field $H @('Radio type')
        Auth        = Get-Field $H @('Authentication')
        Cipher      = Get-Field $H @('Cipher')
        Mode        = Get-Field $H @('Connection mode')
        Band        = Get-Field $H @('Band')
        Channel     = Get-Field $H @('Channel')
        RxMbps      = ConvertTo-Number (Get-Field $H @('Receive rate (Mbps)'))
        TxMbps      = ConvertTo-Number (Get-Field $H @('Transmit rate (Mbps)'))
        SignalPct   = $sigPct
        # Windows reports only a percentage; dBm is the usual linear estimate.
        EstDbm      = $(if ($null -ne $sigPct) { [int][math]::Round($sigPct / 2 - 100) } else { $null })
        Profile     = Get-Field $H @('Profile')
    }
}

# --------------------------------------------------------------------------------------
# CSV logging
# --------------------------------------------------------------------------------------
function ConvertTo-CsvField {
    param($Value)
    if ($null -eq $Value) { return '' }
    if ($Value -is [datetime]) { return $Value.ToUniversalTime().ToString('yyyy-MM-dd HH:mm:ss', $script:Inv) }
    if ($Value -is [double] -or $Value -is [single]) { return ([double]$Value).ToString('0.###', $script:Inv) }
    $s = [string]$Value
    # Neutralise spreadsheet formula injection from attacker-controlled text (e.g. an SSID of "=...")
    if ($Value -is [string] -and $s -match '^[=+\-@]') { $s = "'" + $s }
    if ($s -match '[",\r\n]') { $s = '"' + $s.Replace('"', '""') + '"' }
    $s
}

function Join-Csv { param([object[]]$Values) ($Values | ForEach-Object { ConvertTo-CsvField $_ }) -join ',' }

function Open-Logs {
    $folder = $script:S.LogFolder
    if (-not (Test-Path -LiteralPath $folder)) { [void](New-Item -ItemType Directory -Path $folder -Force) }
    $bad = [System.IO.Path]::GetInvalidFileNameChars()
    $prefix = (($script:S.LogName.ToCharArray() | ForEach-Object { if ($bad -contains $_) { '_' } else { $_ } }) -join '')
    if (-not $prefix) { $prefix = 'WLANMonLog' }
    $ts = (Get-Date).ToUniversalTime().ToString('yyyyMMdd-HHmmss', $script:Inv) + 'Z'
    $enc = New-Object System.Text.UTF8Encoding($true)   # BOM so Excel reads it correctly
    $script:WlanLogPath = Join-Path $folder "$prefix-$ts.csv"
    $script:PingLogPath = Join-Path $folder "$prefix-ping-$ts.csv"
    $script:WlanLog = New-Object System.IO.StreamWriter($script:WlanLogPath, $false, $enc)
    $script:PingLog = New-Object System.IO.StreamWriter($script:PingLogPath, $false, $enc)
    $script:AirLogPath = Join-Path $folder "$prefix-airtime-$ts.csv"
    $script:AirLog = New-Object System.IO.StreamWriter($script:AirLogPath, $false, $enc)
    $script:WlanLog.AutoFlush = $true
    $script:PingLog.AutoFlush = $true
    $script:AirLog.AutoFlush = $true
    $script:AirLog.WriteLine('TimeUtc,SSID,BSSID,Band,Channel,ChannelUtilizationPercent,ClientCount,RssiDbm')
    $script:WlanLog.WriteLine('TimeUtc,Interface,Description,GUID,MAC,State,SSID,BSSID,NetworkType,RadioType,Authentication,Cipher,Mode,Band,Channel,RxMbps,TxMbps,SignalPercent,SignalDbm,SignalDbmSource,Profile')
    $script:PingLog.WriteLine('TimeUtc,Target,Host,RttMs,Status')
}

function Close-Logs {
    foreach ($n in 'WlanLog', 'PingLog', 'AirLog') {
        $w = Get-Variable -Name $n -Scope Script -ValueOnly -ErrorAction SilentlyContinue
        if ($w) { try { $w.Dispose() } catch { } ; Set-Variable -Name $n -Scope Script -Value $null }
    }
}

# --------------------------------------------------------------------------------------
# Ping engine (async, non-blocking, any number of targets)
# --------------------------------------------------------------------------------------
$script:Targets = New-Object System.Collections.Generic.List[object]
$script:GwCache = @{ At = [datetime]::MinValue; Addr = $null; Guid = '' }
$script:CurrentGuid = ''

function Get-GatewayAddress {
    param([string]$Guid)
    $now = [datetime]::Now
    if (($now - $script:GwCache.At).TotalSeconds -lt 5 -and $script:GwCache.Guid -eq $Guid) { return $script:GwCache.Addr }
    $addr = $null
    try {
        $nics = @([System.Net.NetworkInformation.NetworkInterface]::GetAllNetworkInterfaces() |
                Where-Object { $_.OperationalStatus -eq 'Up' -and $_.NetworkInterfaceType -ne 'Loopback' })
        $pick = $null
        if ($Guid) { $pick = $nics | Where-Object { $_.Id.Trim('{', '}') -ieq $Guid } | Select-Object -First 1 }
        $ordered = @()
        if ($pick) { $ordered += $pick }
        $ordered += @($nics | Where-Object { $_.NetworkInterfaceType -eq 'Wireless80211' })
        $ordered += $nics
        foreach ($n in $ordered) {
            $gw = $n.GetIPProperties().GatewayAddresses |
                Where-Object { $_.Address.AddressFamily -eq 'InterNetwork' -and $_.Address.ToString() -ne '0.0.0.0' } |
                Select-Object -First 1
            if ($gw) { $addr = $gw.Address.ToString(); break }
        }
    } catch { }
    $script:GwCache = @{ At = $now; Addr = $addr; Guid = $Guid }
    $addr
}

# IPv4 address, gateway and DNS servers of the selected Wi-Fi adapter (cached for 5 s)
$script:IpCache = @{ At = [datetime]::MinValue; Guid = ''; Info = $null }
function Get-IpInfo {
    param([string]$Guid)
    $now = [datetime]::Now
    if (($now - $script:IpCache.At).TotalSeconds -lt 5 -and $script:IpCache.Guid -eq $Guid) { return $script:IpCache.Info }
    $info = $null
    try {
        $nic = [System.Net.NetworkInformation.NetworkInterface]::GetAllNetworkInterfaces() |
            Where-Object { $_.Id.Trim('{', '}') -ieq $Guid } | Select-Object -First 1
        if ($nic) {
            $p = $nic.GetIPProperties()
            $ua = $p.UnicastAddresses | Where-Object { $_.Address.AddressFamily -eq 'InterNetwork' } | Select-Object -First 1
            $gw = @($p.GatewayAddresses | Where-Object { $_.Address.AddressFamily -eq 'InterNetwork' -and $_.Address.ToString() -ne '0.0.0.0' } | ForEach-Object { $_.Address.ToString() })
            $dns = @($p.DnsAddresses | Where-Object { $_.AddressFamily -eq 'InterNetwork' } | ForEach-Object { $_.ToString() })
            $info = [pscustomobject]@{
                Ip      = $(if ($ua) { $ua.Address.ToString() } else { '' })
                Prefix  = $(if ($ua) { [int]$ua.PrefixLength } else { 0 })
                Mask    = $(if ($ua -and $ua.IPv4Mask) { $ua.IPv4Mask.ToString() } else { '' })
                Gateway = ($gw -join ', ')
                Dns     = ($dns -join ', ')
                DnsList = $dns
            }
        }
    } catch { }
    $script:IpCache = @{ At = $now; Guid = $Guid; Info = $info }
    $info
}

# Resolve the special host 'gateway' to the Wi-Fi adapter's current default gateway.
# Returns the host unchanged if it is not a keyword, or $null when there is no gateway right now.
function Resolve-PingHost {
    param([string]$HostName)
    if ($HostName -ieq 'gateway') { return (Get-GatewayAddress $script:CurrentGuid) }
    $HostName
}

function New-Target {
    param([string]$Name, [string]$HostName, [bool]$Enabled = $true, [switch]$Auto)
    $used = @($script:Targets | ForEach-Object { $_.ColorHex })
    $hex = $script:Palette | Where-Object { $used -notcontains $_ } | Select-Object -First 1
    if (-not $hex) { $hex = $script:Palette[$script:Targets.Count % $script:Palette.Count] }
    $pen = New-Object System.Drawing.Pen((Get-Color $hex), 2)
    $pen.LineJoin = 'Round'
    [pscustomobject]@{
        Name     = $Name
        Host     = $HostName
        Enabled  = $Enabled
        Auto     = [bool]$Auto
        ColorHex = $hex
        Color    = (Get-Color $hex)
        Pen      = $pen
        Brush    = (New-Object System.Drawing.SolidBrush((Get-Color $hex)))
        Ping     = New-Object System.Net.NetworkInformation.Ping
        Pending  = $null
        SentAt   = [datetime]::MinValue
        LastSent = [datetime]::MinValue
        Samples  = New-Object System.Collections.Generic.List[object]
        LastText = ''
    }
}

function Remove-TargetObject {
    param($Target)
    try { $Target.Ping.Dispose() } catch { }
    try { $Target.Pen.Dispose(); $Target.Brush.Dispose() } catch { }
    [void]$script:Targets.Remove($Target)
}

function Add-PingTarget {
    # Returns $null on success or an error message.
    param([string]$Name, [string]$HostName)
    $Name = $Name.Trim(); $HostName = $HostName.Trim()
    if (-not (Test-PingHost $HostName)) { return 'Enter a valid IPv4/IPv6 address or host name (or "gateway" or "dns").' }
    if ($HostName -ieq 'dns') {   # turn automatic DNS-server targets back on
        $script:S.DnsAuto = $true
        [void](Sync-DnsTargets)
        return $null
    }
    if (-not $Name) { $Name = $HostName }
    if ($script:Targets.Count -ge $script:MaxTargets) { return "Maximum of $($script:MaxTargets) targets reached." }
    if (@($script:Targets | Where-Object { $_.Host -ieq $HostName }).Count -gt 0) { return 'That host is already in the list.' }
    if (@($script:Targets | Where-Object { $_.Name -ieq $Name }).Count -gt 0) { return 'That name is already used; pick a unique name.' }
    $script:Targets.Add((New-Target -Name $Name -HostName $HostName))
    $null
}

# Keep one automatic ping target per DNS server the Wi-Fi adapter actually has (so a single-DNS
# network gets one target, not a failing second one). Servers that disappear (e.g. after a DHCP change
# or roam) have their target removed; new ones get a target. Returns $true if the target list changed.
function Sync-DnsTargets {
    $auto = @($script:Targets | Where-Object { $_.Auto })
    $want = @()
    if ($script:S.DnsAuto) {
        $ip = Get-IpInfo $script:CurrentGuid
        if (-not $ip -or -not $ip.Ip) { return $false }   # not connected / no address yet: leave things as they are
        $want = @($ip.DnsList | Where-Object { $_ } | Select-Object -First 4)
    }
    $changed = $false
    foreach ($t in $auto) {
        if ($want -notcontains $t.Host) { Remove-TargetObject $t; $changed = $true }
    }
    foreach ($addr in $want) {
        if (@($script:Targets | Where-Object { $_.Host -ieq $addr }).Count -gt 0) { continue }   # already pinged (e.g. typed in by hand)
        if ($script:Targets.Count -ge $script:MaxTargets) { break }
        $script:Targets.Add((New-Target -Name "DNS $addr" -HostName $addr -Auto))
        $changed = $true
    }
    $changed
}

function Add-PingSample {
    param($Target, [datetime]$At, $Rtt, [string]$Status)
    $Target.Samples.Add([pscustomobject]@{ T = $At; Rtt = $Rtt; Status = $Status })
    $cut = [datetime]::Now.AddMinutes(-31)   # keep a little more than the longest graph window (30 min)
    while ($Target.Samples.Count -gt 0 -and $Target.Samples[0].T -lt $cut) { $Target.Samples.RemoveAt(0) }
    $Target.LastText = $(if ($null -ne $Rtt) { ('{0:0} ms' -f $Rtt) } else { $Status })
    if ($script:PingLog) {
        $script:PingLog.WriteLine((Join-Csv @($At, $Target.Name, $Target.Host, $Rtt, $Status)))
    }
    $script:GraphDirty = $true
    # Surface real failures (not ordinary timeouts) so they are visible without digging
    if ($null -eq $Rtt -and $Status -ne 'Timed out' -and $Status -notlike 'No *' -and $script:ui) {   # 'No gateway' / 'No DNS server' show in the table instead
        Set-StatusText "Ping '$($Target.Name)': $Status" $true
    }
}

function Invoke-PingTick {
    $now = [datetime]::Now
    $interval = $script:S.PingIntervalMs
    foreach ($t in $script:Targets.ToArray()) {
        if ($t.Pending -and $t.Pending.IsCompleted) {
            $rtt = $null
            $status = 'Error'
            if ($t.Pending.IsFaulted -or $t.Pending.IsCanceled) {
                $ex = $t.Pending.Exception
                $status = 'Failed'
                if ($ex) { $status = 'Failed: ' + $ex.GetBaseException().Message }
            } else {
                $r = $t.Pending.Result
                $status = switch ($r.Status.ToString()) { 'Success' { 'OK' } 'TimedOut' { 'Timed out' } default { $r.Status.ToString() } }
                if ($r.Status -eq 'Success') { $rtt = [double]$r.RoundtripTime }
            }
            Add-PingSample $t $t.SentAt $rtt $status
            $t.Pending = $null
        }
        if (-not $t.Pending -and $t.Enabled -and ($now - $t.LastSent).TotalMilliseconds -ge $interval) {
            $t.LastSent = $now
            $target = Resolve-PingHost $t.Host
            if (-not $target) { Add-PingSample $t $now $null $(if ($t.Host -ieq 'gateway') { 'No gateway' } else { 'No address' }); continue }
            try {
                $t.SentAt = $now
                $buf = New-Object byte[] $script:S.PingSize
                $t.Pending = $t.Ping.SendPingAsync($target, $script:S.PingTimeoutMs, $buf)
            } catch {
                $t.Pending = $null
                Add-PingSample $t $now $null ('Error: ' + $_.Exception.Message)
            }
        }
    }
}

function Get-TargetStats {
    param($Target, [datetime]$Since)
    $sent = 0; $lost = 0; $sum = 0.0; $min = [double]::MaxValue; $max = 0.0
    $prev = $null; $jsum = 0.0; $jn = 0
    foreach ($s in $Target.Samples) {
        if ($s.T -lt $Since) { continue }
        $sent++
        if ($null -eq $s.Rtt) { $lost++; continue }
        $sum += $s.Rtt
        if ($s.Rtt -lt $min) { $min = $s.Rtt }
        if ($s.Rtt -gt $max) { $max = $s.Rtt }
        if ($null -ne $prev) { $jsum += [math]::Abs($s.Rtt - $prev); $jn++ }
        $prev = $s.Rtt
    }
    $ok = $sent - $lost
    [pscustomobject]@{
        Sent   = $sent
        Lost   = $lost
        LossPc = $(if ($sent -gt 0) { 100.0 * $lost / $sent } else { $null })
        Min    = $(if ($ok -gt 0) { $min } else { $null })
        Avg    = $(if ($ok -gt 0) { $sum / $ok } else { $null })
        Max    = $(if ($ok -gt 0) { $max } else { $null })
        Jitter = $(if ($jn -gt 0) { $jsum / $jn } else { $null })
    }
}

# --------------------------------------------------------------------------------------
# Monitor state
# --------------------------------------------------------------------------------------
$script:Running = $false
$script:FrozenAt = $null   # time the graphs froze at (set when Stop is pressed)
$script:Rebuilding = $false
$script:GraphDirty = $true
$script:LastStatsAt = [datetime]::MinValue
$script:HoverX = $null
$script:Wlan = $null
$script:LastBssid = ''
$script:LastDbm = $null
$script:DisconnectedAt = $null
$script:RoamTimes = New-Object System.Collections.Generic.List[datetime]
$script:RssiHist = New-Object System.Collections.Generic.List[object]
$script:WlanLog = $null
$script:PingLog = $null
$script:AirLog = $null
# Airtime history of the connected AP (channel utilization %, client count, RSSI)
$script:AirHist = New-Object System.Collections.Generic.List[object]
$script:AirNext = [datetime]::MinValue
$script:AirScanNext = [datetime]::MinValue
$script:AirLast = $null
$script:AirStatus = ''
$script:AirHoverX = $null

# --------------------------------------------------------------------------------------
# Spectrum: neighbouring APs from 'netsh wlan show networks mode=bssid'
# --------------------------------------------------------------------------------------
$script:Spectrum = New-Object System.Collections.Generic.List[object]
$script:SpectrumAt = $null
$script:SpectrumMsg = ''
$script:SpectrumNext = [datetime]::MinValue
$script:SpecSortKey = 'Dbm'
$script:SpecSortDesc = $true
$script:SpecHover = $null
$script:SpecCache = @{}
$script:SpecSelected = ''        # BSSID selected in the table (highlighted on the charts)
$script:SpecTipAp = $null        # AP under the mouse on the last paint (used for click-to-select)
$script:SpecRebuilding = $false  # true while the table is being repopulated
$script:LiveSel = $null       # name of the target highlighted on the Live graph (selected in the table below it)
$script:SpecSeen = @{}       # BSSID -> last time it was heard + its last details
$script:SpecHoldSec = 120     # keep an AP in the list this long after it last appeared in a scan
$script:SpecScanNext = [datetime]::MinValue   # next automatic scan request while the Spectrum page is open
$script:SpecBurst = 0 # extra quick refreshes left after pressing Scan now
$script:SpecBandOn = @{ '2.4 GHz' = $true; '5 GHz' = $true; '6 GHz' = $true }   # which band charts are shown
$script:SpecFilter = ''          # text filter for the Spectrum table and charts (see Test-SpecFilter)
$script:SpecColKeys = @('Connected', 'Ssid', 'Bssid', 'BandNum', 'Channel', 'Width', 'Dbm', 'SignalPct', 'Util', 'Stations', 'Radio', 'Auth')
$script:SpecColBase = @('●', 'SSID', 'BSSID', 'Band', 'Channel', 'Width', 'Signal (dBm)', 'Signal %', 'Util %', 'Clients', 'Radio', 'Security')

# Frequency axes in MHz. Every AP is drawn 20 MHz wide (netsh does not report channel width).
$script:SpecBands = @(
    @{ Name = '2.4 GHz'; Num = 2.4; Min = 2397.0; Max = 2495.0; Base = 2407.0; Labels = @(1..13) },
    @{ Name = '5 GHz'; Num = 5.0; Min = 5165.0; Max = 5895.0; Base = 5000.0
        Labels = @(36, 40, 44, 48, 52, 56, 60, 64, 100, 104, 108, 112, 116, 120, 124, 128, 132, 136, 140, 144, 149, 153, 157, 161, 165, 169, 173, 177) },
    @{ Name = '6 GHz'; Num = 6.0; Min = 5925.0; Max = 7125.0; Base = 5950.0
        Labels = @(1..233 | Where-Object { ($_ - 1) % 16 -eq 0 }) }
)

function Get-ChannelFreq {
    param([double]$Band, [int]$Channel)
    if ($Band -eq 2.4) { if ($Channel -eq 14) { return 2484.0 }; return 2407.0 + 5 * $Channel }
    if ($Band -eq 5) { return 5000.0 + 5 * $Channel }
    5950.0 + 5 * $Channel
}

function ConvertFrom-NetshNetworks {
    param([string[]]$Lines)
    $tmp = New-Object System.Collections.Generic.List[hashtable]
    $ssid = ''; $auth = ''; $enc = ''; $ap = $null
    foreach ($line in $Lines) {
        # BSS Load lines (printed by some Windows builds when the AP advertises them)
        if ($ap -and "$line" -match 'Channel Utilization\s*:\s*(\d+)(?:\s*\((\d+)\s*%\))?') {
            if ($Matches[2]) { $ap.Util = [int]$Matches[2] } else { $ap.Util = [int][math]::Round([int]$Matches[1] * 100.0 / 255.0) }
            continue
        }
        if ($ap -and "$line" -match 'Connected Stations\s*:\s*(\d+)') { $ap.Stations = [int]$Matches[1]; continue }
        if ("$line" -notmatch '^\s*(.+?)\s+:\s?(.*)$') { continue }
        $key = $Matches[1].Trim(); $val = $Matches[2].Trim()
        if ($key -match '^SSID \d+$') { $ssid = $val; $auth = ''; $enc = ''; $ap = $null; continue }
        if ($key -match '^BSSID \d+$') {
            $ap = @{ Bssid = $val.ToLowerInvariant(); Ssid = $ssid; Auth = $auth; Enc = $enc; Signal = $null; Radio = ''; Band = ''; Channel = $null; Util = $null; Stations = $null }
            $tmp.Add($ap)
            continue
        }
        if ($ap) {
            if ($key -ieq 'Signal') { if ($val -match '(\d+)') { $ap.Signal = [int]$Matches[1] } }
            elseif ($key -ieq 'Radio type') { $ap.Radio = $val }
            elseif ($key -ieq 'Band') { $ap.Band = $val }
            elseif ($key -ieq 'Channel') { if ($val -match '(\d+)') { $ap.Channel = [int]$Matches[1] } }
        } else {
            if ($key -ieq 'Authentication') { $auth = $val }
            elseif ($key -ieq 'Encryption') { $enc = $val }
        }
    }
    $byBssid = @{}
    foreach ($a in $tmp) {
        if ($null -eq $a.Signal -or $null -eq $a.Channel) { continue }
        $ch = [int]$a.Channel
        $bn = 0.0
        if ($a.Band -match '2\.4') { $bn = 2.4 }
        elseif ($a.Band -match '^\s*5') { $bn = 5.0 }
        elseif ($a.Band -match '^\s*6') { $bn = 6.0 }
        elseif ($ch -le 14) { $bn = 2.4 }       # band not reported: infer from channel number
        elseif ($ch -le 177) { $bn = 5.0 }
        else { $bn = 6.0 }
        $obj = [pscustomobject]@{
            Ssid      = $(if ($a.Ssid) { $a.Ssid } else { '(hidden)' })
            Bssid     = $a.Bssid
            Auth      = $a.Auth
            Enc       = $a.Enc
            Radio     = $a.Radio
            BandNum   = $bn
            BandText  = ($bn.ToString('0.#', $script:Inv) + ' GHz')
            Channel   = $ch
            SignalPct = [int]$a.Signal
            Dbm       = [int][math]::Round($a.Signal / 2 - 100)
            Freq      = (Get-ChannelFreq $bn $ch)
            Center    = $null      # MHz, centre of the whole (possibly bonded) channel; set from beacon IEs
            Width     = $null      # MHz; set from beacon IEs
            Util      = $a.Util    # % channel utilization (BSS Load)
            Stations  = $a.Stations
        }
        if (-not $byBssid.ContainsKey($obj.Bssid) -or $byBssid[$obj.Bssid].Dbm -lt $obj.Dbm) { $byBssid[$obj.Bssid] = $obj }
    }
    $list = New-Object System.Collections.Generic.List[object]
    foreach ($o in $byBssid.Values) { $list.Add($o) }
    , $list
}

function Invoke-WlanScan {
    # Ask the driver for a fresh scan. Returns '' on success or an error message.
    # Windows may throttle this; results show up in the cache a few seconds later.
    $guidText = $script:CurrentGuid
    if (-not $guidText) { return 'No Wi-Fi adapter selected.' }
    $handle = [System.IntPtr]::Zero
    [uint32]$ver = 0
    try {
        $rc = [WlanMon.Native]::WlanOpenHandle(2, [System.IntPtr]::Zero, [ref]$ver, [ref]$handle)
        if ($rc -ne 0) { return "Could not open the WLAN API (error $rc)." }
        try {
            $guid = [System.Guid]::Parse($guidText)
            $rc = [WlanMon.Native]::WlanScan($handle, [ref]$guid, [System.IntPtr]::Zero, [System.IntPtr]::Zero, [System.IntPtr]::Zero)
            if ($rc -ne 0) { return "Scan request refused (error $rc); Windows may be throttling scans." }
        } finally { [void][WlanMon.Native]::WlanCloseHandle($handle, [System.IntPtr]::Zero) }
    } catch { return "Scan request failed: $($_.Exception.Message)" }
    ''
}

# Live RSSI (dBm) of the current connection straight from the driver (wlan_intf_opcode_rssi = 0x10000102).
# Much more accurate than the percentage-based estimate. Returns $null if unavailable.
function Get-LiveRssi {
    param([string]$GuidText)
    if (-not $GuidText) { return $null }
    $handle = [System.IntPtr]::Zero
    [uint32]$ver = 0
    try {
        if ([WlanMon.Native]::WlanOpenHandle(2, [System.IntPtr]::Zero, [ref]$ver, [ref]$handle) -ne 0) { return $null }
        try {
            $guid = [System.Guid]::Parse($GuidText)
            [uint32]$size = 0
            $data = [System.IntPtr]::Zero
            $rc = [WlanMon.Native]::WlanQueryInterface($handle, [ref]$guid, 0x10000102, [System.IntPtr]::Zero, [ref]$size, [ref]$data, [System.IntPtr]::Zero)
            if ($rc -ne 0 -or $data -eq [System.IntPtr]::Zero) { return $null }
            try {
                if ($size -lt 4) { return $null }
                $v = [System.Runtime.InteropServices.Marshal]::ReadInt32($data, 0)
                if ($v -lt 0 -and $v -gt -120) { return [int]$v }
            } finally { [WlanMon.Native]::WlanFreeMemory($data) }
        } finally { [void][WlanMon.Native]::WlanCloseHandle($handle, [System.IntPtr]::Zero) }
    } catch { }
    $null
}

# Live interface state straight from the WLAN service (wlan_intf_opcode_interface_state = 6).
# Returns the wlan_interface_state number (1 = connected, 4 = disconnecting, 5 = disconnected, ...) or $null.
function Get-LiveInterfaceState {
    param([string]$GuidText)
    if (-not $GuidText) { return $null }
    $handle = [System.IntPtr]::Zero
    [uint32]$ver = 0
    try {
        if ([WlanMon.Native]::WlanOpenHandle(2, [System.IntPtr]::Zero, [ref]$ver, [ref]$handle) -ne 0) { return $null }
        try {
            $guid = [System.Guid]::Parse($GuidText)
            [uint32]$size = 0
            $data = [System.IntPtr]::Zero
            $rc = [WlanMon.Native]::WlanQueryInterface($handle, [ref]$guid, 6, [System.IntPtr]::Zero, [ref]$size, [ref]$data, [System.IntPtr]::Zero)
            if ($rc -ne 0 -or $data -eq [System.IntPtr]::Zero) { return $null }
            try {
                if ($size -lt 4) { return $null }
                return [int][System.Runtime.InteropServices.Marshal]::ReadInt32($data, 0)
            } finally { [WlanMon.Native]::WlanFreeMemory($data) }
        } finally { [void][WlanMon.Native]::WlanCloseHandle($handle, [System.IntPtr]::Zero) }
    } catch { }
    $null
}

# Replace the percentage-based dBm estimate in a WLAN state with the live RSSI when the driver provides it.
# Also corrects Connected from the WLAN service's live state, so a disconnect shows up immediately even if
# the netsh text still carries the last SSID/signal.
function Set-LiveSignal {
    param($State)
    $State | Add-Member -NotePropertyName DbmReal -NotePropertyValue $false -Force
    $ls = Get-LiveInterfaceState ($State.Guid.Trim('{', '}'))
    if ($null -ne $ls) {
        $State.Connected = ($ls -eq 1)
        if (-not $State.Connected) {
            $State.SignalPct = $null; $State.EstDbm = $null
            $State.Ssid = ''; $State.Bssid = ''; $State.Channel = ''; $State.Band = ''; $State.RxMbps = $null; $State.TxMbps = $null
            if ($State.State -ieq 'connected') { $State.State = 'disconnected' }
        }
    }
    if (-not $State.Connected) { return }
    $r = Get-LiveRssi ($State.Guid.Trim('{', '}'))
    if ($null -ne $r) { $State.EstDbm = $r; $State.DbmReal = $true }
}

function Get-IeInfo {
    # Decode channel width / centre frequency / BSS Load from an AP's raw information elements.
    param([byte[]]$Ie, [double]$FreqMHz)
    $best = @{ W = 20; C = $FreqMHz }
    $util = $null; $sta = $null
    $apply = { param($w, $c) if ($w -gt $best.W) { $best.W = $w; $best.C = $c } }
    # VHT Operation info: width field, centre-frequency segment 0 and 1 (5 GHz channel numbers)
    $vht = {
        param($vw, $s0, $s1)
        if ($vw -eq 1) {
            if ($s1 -ne 0 -and [math]::Abs($s1 - $s0) -eq 8) { & $apply 160 (5000.0 + 5 * $s1) }
            else { & $apply 80 (5000.0 + 5 * $s0) }
        }
        elseif ($vw -eq 2) { & $apply 160 (5000.0 + 5 * $s0) }
        elseif ($vw -eq 3) { & $apply 80 (5000.0 + 5 * $s0) }
    }
    $pos = 0; $n = $Ie.Length
    while (($pos + 2) -le $n) {
        $id = [int]$Ie[$pos]; $len = [int]$Ie[$pos + 1]
        $d = $pos + 2
        if (($d + $len) -gt $n) { break }
        if ($id -eq 11 -and $len -ge 3) {
            # BSS Load: station count (2 bytes), channel utilization (0-255)
            $sta = [int]$Ie[$d] + 256 * [int]$Ie[$d + 1]
            $util = [int][math]::Round([int]$Ie[$d + 2] * 100.0 / 255.0)
        }
        elseif ($id -eq 61 -and $len -ge 2) {
            # HT Operation: 40 MHz when the width bit is set and a secondary channel exists
            $b1 = [int]$Ie[$d + 1]; $off = $b1 -band 3
            if (($b1 -band 4) -ne 0 -and ($off -eq 1 -or $off -eq 3)) { & $apply 40 ($FreqMHz + $(if ($off -eq 1) { 10 } else { -10 })) }
        }
        elseif ($id -eq 192 -and $len -ge 3) {
            & $vht ([int]$Ie[$d]) ([int]$Ie[$d + 1]) ([int]$Ie[$d + 2])
        }
        elseif ($id -eq 255 -and $len -ge 7 -and [int]$Ie[$d] -eq 36) {
            # HE Operation
            $p = [int]$Ie[$d + 1] + 256 * [int]$Ie[$d + 2] + 65536 * [int]$Ie[$d + 3]
            $idx = $d + 7; $end = $d + $len
            if (($p -band 0x4000) -ne 0 -and ($idx + 3) -le $end) { & $vht ([int]$Ie[$idx]) ([int]$Ie[$idx + 1]) ([int]$Ie[$idx + 2]); $idx += 3 }
            if (($p -band 0x8000) -ne 0) { $idx += 1 }
            if (($p -band 0x20000) -ne 0 -and ($idx + 4) -le $end) {
                # 6 GHz operation info
                $cw = [int]$Ie[$idx + 1] -band 3; $s0 = [int]$Ie[$idx + 2]; $s1 = [int]$Ie[$idx + 3]
                if ($cw -eq 1) { & $apply 40 (5950.0 + 5 * $s0) }
                elseif ($cw -eq 2) { & $apply 80 (5950.0 + 5 * $s0) }
                elseif ($cw -eq 3) { $c160 = $(if ($s1 -ne 0) { $s1 } else { $s0 }); & $apply 160 (5950.0 + 5 * $c160) }
            }
        }
        $pos = $d + $len
    }
    [pscustomobject]@{ Width = [int]$best.W; Center = [double]$best.C; Util = $util; Stations = $sta; Rssi = $null; Primary = $FreqMHz }
}

function Get-BssEnrichment {
    # Read the driver's BSS list (WlanGetNetworkBssList) and return per-BSSID width, centre,
    # utilization, clients and real RSSI. Never throws; on failure Map is empty and Error says why.
    # -OnlyBssid (lower-case aa:bb:...) decodes just that AP, which is much cheaper for polling.
    param([string]$OnlyBssid = '')
    $map = @{}
    $guidText = $script:CurrentGuid
    if (-not $guidText) { return [pscustomobject]@{ Map = $map; Error = 'no adapter selected' } }
    $mar = [System.Runtime.InteropServices.Marshal]
    $handle = [System.IntPtr]::Zero
    [uint32]$ver = 0
    $listPtr = [System.IntPtr]::Zero
    try {
        $rc = [WlanMon.Native]::WlanOpenHandle(2, [System.IntPtr]::Zero, [ref]$ver, [ref]$handle)
        if ($rc -ne 0) { return [pscustomobject]@{ Map = $map; Error = "WLAN API error $rc" } }
        try {
            $guid = [System.Guid]::Parse($guidText)
            $rc = [WlanMon.Native]::WlanGetNetworkBssList($handle, [ref]$guid, [System.IntPtr]::Zero, 3, $false, [System.IntPtr]::Zero, [ref]$listPtr)
            if ($rc -ne 0) { return [pscustomobject]@{ Map = $map; Error = "BSS list error $rc" } }
            try {
                # WLAN_BSS_LIST: DWORD totalSize, DWORD count, then 360-byte WLAN_BSS_ENTRY records
                $total = $mar::ReadInt32($listPtr, 0)
                $count = $mar::ReadInt32($listPtr, 4)
                $base0 = $listPtr.ToInt64()
                if ($count -lt 0 -or $count -gt 1000 -or (8 + 360 * $count) -gt $total) {
                    return [pscustomobject]@{ Map = $map; Error = 'unexpected BSS list layout' }
                }
                for ($i = 0; $i -lt $count; $i++) {
                    $eb = $base0 + 8 + 360 * $i
                    $ep = [System.IntPtr]$eb
                    $ieOff = $mar::ReadInt32($ep, 352); $ieSize = $mar::ReadInt32($ep, 356)
                    if ($ieOff -lt 0 -or $ieSize -lt 0 -or ($eb - $base0 + $ieOff + $ieSize) -gt $total) { continue }
                    $mac = New-Object 'string[]' 6
                    for ($j = 0; $j -lt 6; $j++) { $mac[$j] = '{0:x2}' -f $mar::ReadByte($ep, 40 + $j) }
                    $bssid = $mac -join ':'
                    if ($OnlyBssid -and $bssid -ne $OnlyBssid) { continue }
                    $rssi = $mar::ReadInt32($ep, 56)
                    $freq = $mar::ReadInt32($ep, 92) / 1000.0
                    $ie = New-Object byte[] $ieSize
                    if ($ieSize -gt 0) { $mar::Copy([System.IntPtr]($eb + $ieOff), $ie, 0, $ieSize) }
                    $info = Get-IeInfo $ie $freq
                    if ($rssi -lt 0 -and $rssi -gt -120) { $info.Rssi = $rssi }
                    # SSID (length + up to 32 bytes at offset 0) and link quality (0-100) let us list APs that netsh left out
                    $sl = $mar::ReadInt32($ep, 0)
                    $ssidTxt = ''
                    if ($sl -gt 0 -and $sl -le 32) {
                        $sb = New-Object byte[] $sl
                        for ($j = 0; $j -lt $sl; $j++) { $sb[$j] = $mar::ReadByte($ep, 4 + $j) }
                        $ssidTxt = [System.Text.Encoding]::UTF8.GetString($sb)
                    }
                    $info | Add-Member -NotePropertyName Ssid -NotePropertyValue $ssidTxt -Force
                    $info | Add-Member -NotePropertyName Quality -NotePropertyValue ([int]$mar::ReadInt32($ep, 60)) -Force
                    $map[$bssid] = $info
                }
            } finally { [WlanMon.Native]::WlanFreeMemory($listPtr) }
        } finally { [void][WlanMon.Native]::WlanCloseHandle($handle, [System.IntPtr]::Zero) }
    } catch { return [pscustomobject]@{ Map = $map; Error = $_.Exception.Message } }
    [pscustomobject]@{ Map = $map; Error = $(if ($map.Count -eq 0) { 'driver returned no BSS data' } else { '' }) }
}

function Get-SpecBrush {
    param([string]$Hex, [int]$Alpha)
    $key = "b|$Hex|$Alpha"
    if (-not $script:SpecCache.ContainsKey($key)) {
        $script:SpecCache[$key] = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb($Alpha, (Get-Color $Hex)))
    }
    $script:SpecCache[$key]
}

function Get-SpecPen {
    param([string]$Hex, [int]$Alpha, [double]$Width)
    $key = "p|$Hex|$Alpha|$Width"
    if (-not $script:SpecCache.ContainsKey($key)) {
        $script:SpecCache[$key] = New-Object System.Drawing.Pen([System.Drawing.Color]::FromArgb($Alpha, (Get-Color $Hex)), [single]$Width)
    }
    $script:SpecCache[$key]
}

function Get-ApColor {
    # Stable colour per SSID so all BSSIDs of one network match.
    param([string]$Ssid)
    if (-not $Ssid -or $Ssid -eq '(hidden)') { return '#8B93A1' }
    $sum = 0
    foreach ($ch in $Ssid.ToCharArray()) { $sum += [int]$ch }
    $script:Palette[$sum % 7]
}

if ($LibraryOnly) { return }

# --------------------------------------------------------------------------------------
# UI construction
# --------------------------------------------------------------------------------------
function New-Ctl {
    param([string]$Type, [hashtable]$Props = @{})
    $c = New-Object "System.Windows.Forms.$Type"
    foreach ($k in $Props.Keys) { $c.$k = $Props[$k] }
    $c
}

function New-Pad { param([int]$L, [int]$T = $L, [int]$R = $L, [int]$B = $T) New-Object System.Windows.Forms.Padding($L, $T, $R, $B) }

function New-Lbl {
    param([string]$Text, $Font, $Color, [hashtable]$Props = @{})
    $p = @{ Text = $Text; Font = $Font; ForeColor = $Color; AutoSize = $false; UseMnemonic = $false; AutoEllipsis = $true; BackColor = [System.Drawing.Color]::Transparent }
    foreach ($k in $Props.Keys) { $p[$k] = $Props[$k] }
    New-Ctl Label $p
}

function New-FlatButton {
    param([string]$Text, [int]$Width = 100, [bool]$Primary = $false)
    $C = $script:C
    $b = New-Ctl Button @{
        Text = $Text; Width = $Width; Height = 30; FlatStyle = 'Flat'; Cursor = 'Hand'
        BackColor = $(if ($Primary) { $C.Accent } else { $C.Panel2 })
        ForeColor = $(if ($Primary) { (Get-Color '#0B1220') } else { $C.Text })
        Font = $script:Fonts.Body; UseVisualStyleBackColor = $false
    }
    $b.FlatAppearance.BorderSize = 1
    $b.FlatAppearance.BorderColor = $C.Border
    $b
}

function Set-DarkListView {
    param($Lv)
    $C = $script:C
    $Lv.BackColor = $C.Panel; $Lv.ForeColor = $C.Text; $Lv.BorderStyle = 'None'
    $Lv.View = 'Details'; $Lv.FullRowSelect = $true; $Lv.HideSelection = $false; $Lv.Font = $script:Fonts.Body
    $Lv.Add_HandleCreated({ param($s, $e) try { [void][WlanMon.Native]::SetWindowTheme($s.Handle, 'DarkMode_Explorer', $null) } catch { } })
}

function Set-DarkInput {
    param($Ctl)
    $Ctl.BackColor = $script:C.Panel2; $Ctl.ForeColor = $script:C.Text; $Ctl.Font = $script:Fonts.Body
    if ($Ctl -is [System.Windows.Forms.TextBox] -or $Ctl -is [System.Windows.Forms.NumericUpDown]) { $Ctl.BorderStyle = 'FixedSingle' }
}

# A status card. Full text is always available by hovering over it or clicking it (tooltip),
# so nothing is lost when a narrow window truncates the text with "…".
# -Compact makes a one-line card (title on the left, text on the right) for the second row.
function New-Card {
    param([string]$Title, [switch]$Compact)
    $C = $script:C
    if (-not $script:CardTip) {
        $script:CardTip = New-Object System.Windows.Forms.ToolTip
        $script:CardTip.AutoPopDelay = 30000; $script:CardTip.InitialDelay = 350; $script:CardTip.ReshowDelay = 100; $script:CardTip.ShowAlways = $true
    }
    $s = $null
    if ($Compact) {
        $p = New-Ctl Panel @{ Dock = 'Fill'; BackColor = $C.Panel; Margin = (New-Pad 4); Padding = (New-Pad 12 2 8 2) }
        $t = New-Lbl $Title $script:Fonts.Small $C.Muted @{ Dock = 'Left'; Width = 120; TextAlign = 'MiddleLeft' }
        $v = New-Lbl '–' $script:Fonts.Body $C.Text @{ Dock = 'Fill'; TextAlign = 'MiddleLeft' }
        $p.Controls.AddRange(@($v, $t))   # Fill first, then the Left-docked title
        $s = New-Lbl '' $script:Fonts.Small $C.Muted @{ Visible = $false }   # unused in compact cards; keeps callers simple
    } else {
        $p = New-Ctl Panel @{ Dock = 'Fill'; BackColor = $C.Panel; Margin = (New-Pad 4); Padding = (New-Pad 12 6 8 6) }
        $t = New-Lbl $Title $script:Fonts.Small $C.Muted @{ Dock = 'Top'; Height = 18 }
        $v = New-Lbl '–' $script:Fonts.Big $C.Text @{ Dock = 'Top'; Height = 38 }
        $s = New-Lbl '' $script:Fonts.Small $C.Muted @{ Dock = 'Top'; Height = 20 }
        $p.Controls.AddRange(@($s, $v, $t))
    }
    $card = @{ Panel = $p; Value = $v; Sub = $s; Title = $Title; Compact = [bool]$Compact; LastTip = ''; Controls = @($p, $t, $v) }
    # Hover tooltips only. A click-triggered Show() fought with the hover tooltip (it flickered and
    # vanished), so there is no click handler.
    if (-not $Compact) { $card.Controls += $s }
    $card
}

function Show-Page {
    param([string]$Name)
    $ui = $script:ui
    foreach ($k in 'Live', 'Spectrum', 'Airtime', 'Roam', 'Targets', 'Settings') {
        $ui.Pages[$k].Visible = ($k -eq $Name)
        $ui.Nav[$k].BackColor = $(if ($k -eq $Name) { $script:C.Panel2 } else { $script:C.Bg })
        $ui.Nav[$k].ForeColor = $(if ($k -eq $Name) { $script:C.Accent } else { $script:C.Muted })
    }
    $script:GraphDirty = $true
    if ($Name -eq 'Spectrum') { $script:SpectrumNext = [datetime]::MinValue }   # refresh as soon as the page is shown
}

function Build-UI {
    $C = $script:C
    $script:S = Import-Settings
    foreach ($t in $script:S.Targets) { [void](Add-PingTarget -Name $t.Name -HostName $t.Host) }
    # restore enabled flags (Add-PingTarget always enables)
    for ($i = 0; $i -lt $script:S.Targets.Count -and $i -lt $script:Targets.Count; $i++) { $script:Targets[$i].Enabled = [bool]$script:S.Targets[$i].Enabled }

    $script:Fonts = @{
        Body  = New-Object System.Drawing.Font('Segoe UI', 9)
        Small = New-Object System.Drawing.Font('Segoe UI', 8.25)
        Big   = New-Object System.Drawing.Font('Segoe UI Semibold', 17)
        Bold  = New-Object System.Drawing.Font('Segoe UI Semibold', 9.5)
        Mono  = New-Object System.Drawing.Font('Consolas', 9)
    }
    $script:Gdi = @{
        Grid   = New-Object System.Drawing.Pen($C.Border, 1)
        Muted  = New-Object System.Drawing.SolidBrush($C.Muted)
        Text   = New-Object System.Drawing.SolidBrush($C.Text)
        Thresh = New-Object System.Drawing.Pen($C.Warn, 1)
        Roam   = New-Object System.Drawing.Pen($C.Roam, 1)
        Rssi   = New-Object System.Drawing.Pen($C.Rssi, 1.5)
        SigMin = New-Object System.Drawing.Pen($C.Bad, 1)
        AirUtil = New-Object System.Drawing.Pen($C.Warn, 2)
        AirSta = New-Object System.Drawing.Pen($C.Accent, 2)
        AccentB = New-Object System.Drawing.SolidBrush($C.Accent)
        Loss   = New-Object System.Drawing.Pen([System.Drawing.Color]::FromArgb(90, $C.Bad), 1)
        LossB  = New-Object System.Drawing.SolidBrush($C.Bad)
        TipBg  = New-Object System.Drawing.SolidBrush((Get-Color '#1F2430'))
        TipPen = New-Object System.Drawing.Pen($C.Border, 1)
        Hover  = New-Object System.Drawing.Pen([System.Drawing.Color]::FromArgb(140, $C.Muted), 1)
        WarnB  = New-Object System.Drawing.SolidBrush($C.Warn)
        RoamB  = New-Object System.Drawing.SolidBrush($C.Roam)
        PanelB = New-Object System.Drawing.SolidBrush($C.Panel)
    }
    $script:Gdi.Thresh.DashStyle = 'Dash'; $script:Gdi.Roam.DashStyle = 'Dash'; $script:Gdi.Hover.DashStyle = 'Dot'

    $ui = @{ Pages = @{}; Nav = @{} }
    $script:ui = $ui

    # ---- Form ----
    $f = New-Ctl Form @{
        Text = "WLANMon $($script:AppVersion)"; BackColor = $C.Bg; ForeColor = $C.Text; Font = $script:Fonts.Body
        StartPosition = 'CenterScreen'; MinimumSize = (New-Object System.Drawing.Size(900, 620))
        AutoScaleMode = 'Dpi'
    }
    $f.AutoScaleDimensions = New-Object System.Drawing.SizeF(96, 96)
    $f.ClientSize = New-Object System.Drawing.Size($script:S.WindowWidth, $script:S.WindowHeight)
    $ui.Form = $f

    # ---- Header ----
    $hdr = New-Ctl Panel @{ Dock = 'Top'; Height = 54; BackColor = $C.Panel; Padding = (New-Pad 12 10 12 10) }
    $ui.IfLabel = New-Lbl 'Wi-Fi adapter' $script:Fonts.Small $C.Muted @{ Location = (New-Object System.Drawing.Point(14, 6)); Size = (New-Object System.Drawing.Size(120, 14)) }
    $ui.IfCombo = New-Ctl ComboBox @{ DropDownStyle = 'DropDownList'; FlatStyle = 'Flat'; Location = (New-Object System.Drawing.Point(14, 22)); Width = 300 }
    Set-DarkInput $ui.IfCombo
    $ui.Start = New-FlatButton 'Start' 100 $true
    $ui.Start.Location = New-Object System.Drawing.Point(330, 18)
    $ui.Pill = New-Lbl '● No adapter' $script:Fonts.Bold $C.Muted @{ Location = (New-Object System.Drawing.Point(446, 22)); Size = (New-Object System.Drawing.Size(140, 22)); TextAlign = 'MiddleLeft' }
    # Quick logging switch (mirrors the one on the Settings page)
    $ui.ChkLogTop = New-Ctl CheckBox @{ Text = 'Log to CSV'; Checked = [bool]$script:S.LogEnabled; ForeColor = $C.Text; AutoSize = $true; Location = (New-Object System.Drawing.Point(596, 20)); Cursor = 'Hand' }
    $ui.Status = New-Lbl '' $script:Fonts.Small $C.Muted @{ Anchor = 'Top,Right'; Location = (New-Object System.Drawing.Point(710, 22)); Size = (New-Object System.Drawing.Size(290, 22)); TextAlign = 'MiddleRight' }
    $hdr.Controls.AddRange(@($ui.IfLabel, $ui.IfCombo, $ui.Start, $ui.Pill, $ui.ChkLogTop, $ui.Status))

    # ---- Cards ----
    $cards = New-Ctl TableLayoutPanel @{ Dock = 'Top'; Height = 92; ColumnCount = 6; RowCount = 1; Padding = (New-Pad 8 6 8 0); BackColor = $C.Bg }
    foreach ($w in 26, 16, 16, 14, 14, 14) { [void]$cards.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle('Percent', $w))) }
    $ui.CardNet = New-Card 'NETWORK'
    $ui.CardSig = New-Card 'SIGNAL'
    $ui.CardChan = New-Card 'CHANNEL'
    $ui.CardTx = New-Card 'TX RATE'
    $ui.CardRx = New-Card 'RX RATE'
    $ui.CardSec = New-Card 'SECURITY'
    $i = 0
    foreach ($cd in $ui.CardNet, $ui.CardSig, $ui.CardChan, $ui.CardTx, $ui.CardRx, $ui.CardSec) { $cards.Controls.Add($cd.Panel, $i, 0); $i++ }

    # Second, compact row: adapter and addressing details
    $cards2 = New-Ctl TableLayoutPanel @{ Dock = 'Top'; Height = 44; ColumnCount = 2; RowCount = 1; Padding = (New-Pad 8 0 8 2); BackColor = $C.Bg }
    foreach ($w in 42, 58) { [void]$cards2.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle('Percent', $w))) }
    # Fixed 100% row so the cards fill the strip instead of collapsing to their (tiny) preferred height
    [void]$cards2.RowStyles.Add((New-Object System.Windows.Forms.RowStyle('Percent', 100)))
    [void]$cards.RowStyles.Add((New-Object System.Windows.Forms.RowStyle('Percent', 100)))
    $ui.CardAdp = New-Card 'WI-FI ADAPTER' -Compact
    $ui.CardIp = New-Card 'IP · GW · DNS' -Compact
    $cards2.Controls.Add($ui.CardAdp.Panel, 0, 0); $cards2.Controls.Add($ui.CardIp.Panel, 1, 0)
    $ui.CardNet.Value.Font = $script:Fonts.Bold
    $ui.CardNet.Value.Font = New-Object System.Drawing.Font('Segoe UI Semibold', 13)

    # ---- Nav ----
    $nav = New-Ctl FlowLayoutPanel @{ Dock = 'Top'; Height = 38; BackColor = $C.Bg; Padding = (New-Pad 8 4 8 0) }
    foreach ($n in @(@('Live', 'Live graph'), @('Airtime', 'Airtime'), @('Spectrum', 'Spectrum'), @('Roam', 'Roaming log'), @('Targets', 'Ping targets'), @('Settings', 'Settings'))) {
        $b = New-Ctl Button @{ Text = $n[1]; Width = 120; Height = 32; FlatStyle = 'Flat'; Cursor = 'Hand'; Font = $script:Fonts.Bold; BackColor = $C.Bg; ForeColor = $C.Muted; Tag = $n[0]; UseVisualStyleBackColor = $false }
        $b.FlatAppearance.BorderSize = 0
        $b.Add_Click({ param($s, $e) Show-Page $s.Tag })
        $nav.Controls.Add($b)
        $ui.Nav[$n[0]] = $b
    }

    # ---- Pages ----
    $content = New-Ctl Panel @{ Dock = 'Fill'; BackColor = $C.Bg; Padding = (New-Pad 12 4 12 12) }
    foreach ($k in 'Live', 'Spectrum', 'Airtime', 'Roam', 'Targets', 'Settings') {
        $pg = New-Ctl Panel @{ Dock = 'Fill'; BackColor = $C.Panel; Visible = $false }
        $ui.Pages[$k] = $pg
        $content.Controls.Add($pg)
    }

    # Live page: graph (fill), toolbar (top), stats list (bottom)
    $graph = New-Ctl Panel @{ Dock = 'Fill'; BackColor = $C.Bg }
    [System.Windows.Forms.Control].GetProperty('DoubleBuffered', [System.Reflection.BindingFlags]'Instance,NonPublic').SetValue($graph, $true)
    $ui.Graph = $graph
    $graph.Add_Paint({ param($s, $e) try { Draw-Graph $e.Graphics $s.ClientSize.Width $s.ClientSize.Height } catch { Set-StatusText "Graph error: $($_.Exception.Message)" $true } })
    $graph.Add_Resize({ param($s, $e) $s.Invalidate() })
    $graph.Add_MouseMove({ param($s, $e) $script:HoverX = $e.X; $s.Invalidate() })
    $graph.Add_MouseLeave({ param($s, $e) $script:HoverX = $null; $s.Invalidate() })

    $tool = New-Ctl Panel @{ Dock = 'Top'; Height = 38; BackColor = $C.Panel; Padding = (New-Pad 10 6 10 4) }
    $tool.Controls.Add((New-Lbl 'Time window' $script:Fonts.Body $C.Muted @{ Location = (New-Object System.Drawing.Point(12, 11)); Size = (New-Object System.Drawing.Size(80, 20)) }))
    $ui.WinCombo = New-Ctl ComboBox @{ DropDownStyle = 'DropDownList'; FlatStyle = 'Flat'; Location = (New-Object System.Drawing.Point(95, 7)); Width = 90 }
    Set-DarkInput $ui.WinCombo
    [void]$ui.WinCombo.Items.AddRange(@('1 minute', '5 minutes', '15 minutes', '30 minutes'))
    $ui.WinCombo.SelectedIndex = @(1, 5, 15, 30).IndexOf([int]$script:S.WindowMinutes)
    $ui.WinCombo.Add_SelectedIndexChanged({
            $script:S.WindowMinutes = @(1, 5, 15, 30)[$script:ui.WinCombo.SelectedIndex]
            if ($script:ui.AirWin -and $script:ui.AirWin.SelectedIndex -ne $script:ui.WinCombo.SelectedIndex) { $script:ui.AirWin.SelectedIndex = $script:ui.WinCombo.SelectedIndex }
            $script:GraphDirty = $true; $script:ui.Graph.Invalidate()
        })
    $ui.ChkRssi = New-Ctl CheckBox @{ Text = 'Show signal (RSSI)'; Checked = [bool]$script:S.ShowRssi; ForeColor = $C.Text; Location = (New-Object System.Drawing.Point(205, 10)); AutoSize = $true }
    $ui.ChkRssi.Add_CheckedChanged({ $script:S.ShowRssi = $script:ui.ChkRssi.Checked; $script:ui.Graph.Invalidate() })
    $ui.ClearData = New-FlatButton 'Clear data' 90
    $ui.ClearData.Height = 26
    $ui.ClearData.Location = New-Object System.Drawing.Point(360, 6)
    $ui.ClearData.Add_Click({
            foreach ($t in $script:Targets) { $t.Samples.Clear(); $t.LastText = '' }
            $script:RssiHist.Clear(); $script:RoamTimes.Clear()
            $script:AirHist.Clear(); $script:AirLast = $null; $script:ui.AirGraph.Invalidate()
            $script:ui.Graph.Invalidate()
        })
    # Highlight a target: click its row in the table below (the graph emphasises it and dims the rest)
    $ui.ChkOnlySel = New-Ctl CheckBox @{ Text = 'Show only the selected target'; Checked = $false; ForeColor = $C.Text; AutoSize = $true; Cursor = 'Hand'; Location = (New-Object System.Drawing.Point(470, 10)) }
    $ui.ChkOnlySel.Add_CheckedChanged({ $script:ui.Graph.Invalidate() })
    $ui.ClearSel = New-FlatButton 'Clear highlight' 110
    $ui.ClearSel.Height = 26
    $ui.ClearSel.Location = New-Object System.Drawing.Point(700, 6)
    $ui.ClearSel.Add_Click({ $script:LiveSel = $null; $script:ui.Stats.SelectedItems.Clear(); $script:ui.Graph.Invalidate() })
    $tool.Controls.AddRange(@($ui.WinCombo, $ui.ChkRssi, $ui.ClearData, $ui.ChkOnlySel, $ui.ClearSel))

    $ui.Stats = New-Ctl ListView @{ Dock = 'Bottom'; Height = 130 }
    Set-DarkListView $ui.Stats
    $ui.Stats.MultiSelect = $false; $ui.Stats.FullRowSelect = $true; $ui.Stats.HideSelection = $false
    $ui.Stats.Add_SelectedIndexChanged({
            try {
                $lv = $script:ui.Stats
                if ($lv.SelectedItems.Count -gt 0) { $script:LiveSel = [string]$lv.SelectedItems[0].Tag.Name }
                else { $script:LiveSel = $null }
                $script:ui.Graph.Invalidate()
            } catch { }
        })
    foreach ($col in @(@('Target', 150), @('Host', 150), @('Last', 80), @('Min', 70), @('Avg', 70), @('Max', 70), @('Jitter', 70), @('Loss', 70), @('Samples', 70))) {
        [void]$ui.Stats.Columns.Add($col[0], $col[1])
    }
    $ui.Pages.Live.Controls.AddRange(@($graph, $tool, $ui.Stats))

    # Spectrum page: band charts (fill), toolbar (top), AP table (bottom)
    $spec = New-Ctl Panel @{ Dock = 'Fill'; BackColor = $C.Bg }
    [System.Windows.Forms.Control].GetProperty('DoubleBuffered', [System.Reflection.BindingFlags]'Instance,NonPublic').SetValue($spec, $true)
    $ui.SpecGraph = $spec
    $spec.Add_Paint({ param($s, $e) try { Draw-Spectrum $e.Graphics $s.ClientSize.Width $s.ClientSize.Height } catch { Set-StatusText "Spectrum error: $($_.Exception.Message) (line $($_.InvocationInfo.ScriptLineNumber))" $true } })
    $spec.Add_Resize({ param($s, $e) $s.Invalidate() })
    $spec.Add_MouseMove({ param($s, $e) $script:SpecHover = $e.Location; $s.Invalidate() })
    $spec.Add_MouseLeave({ param($s, $e) $script:SpecHover = $null; $s.Invalidate() })
    # Click a shape to select its row in the table; click empty space to clear the selection
    $spec.Add_MouseClick({
            param($s, $e)
            $lv = $script:ui.SpecList
            if ($script:SpecTipAp) {
                foreach ($row in $lv.Items) {
                    if ("$($row.Tag)" -eq $script:SpecTipAp.Bssid) { $row.Selected = $true; $row.EnsureVisible(); break }
                }
            } else {
                $lv.SelectedItems.Clear()
            }
        })

    $stool = New-Ctl Panel @{ Dock = 'Top'; Height = 66; BackColor = $C.Panel }
    $ui.SpecScan = New-FlatButton 'Scan now' 90
    $ui.SpecScan.Height = 26
    $ui.SpecScan.Location = New-Object System.Drawing.Point(10, 6)
    $ui.SpecInfo = New-Lbl '' $script:Fonts.Body $C.Muted @{ Location = (New-Object System.Drawing.Point(112, 10)); Size = (New-Object System.Drawing.Size(560, 20)) }
    $ui.SpecNote = New-Lbl 'Width, utilization and dBm come from AP beacons  ·  "–" = not advertised' $script:Fonts.Small $C.Muted @{ Anchor = 'Top,Right'; Location = (New-Object System.Drawing.Point(690, 11)); Size = (New-Object System.Drawing.Size(420, 18)); TextAlign = 'MiddleRight' }
    $stool.Controls.AddRange(@($ui.SpecScan, $ui.SpecInfo, $ui.SpecNote))
    # Band toggles: untick a band to hide it so the remaining ones share (or fill) the chart area
    $stool.Controls.Add((New-Lbl 'Show bands:' $script:Fonts.Body $C.Muted @{ Location = (New-Object System.Drawing.Point(12, 40)); Size = (New-Object System.Drawing.Size(86, 20)) }))
    $bx = 100
    foreach ($bn in '2.4 GHz', '5 GHz', '6 GHz') {
        $cb = New-Ctl CheckBox @{ Text = $bn; Checked = [bool]$script:SpecBandOn[$bn]; ForeColor = $C.Text; AutoSize = $true; Cursor = 'Hand'; Tag = $bn; Location = (New-Object System.Drawing.Point($bx, 38)) }
        $cb.Add_CheckedChanged({ param($s, $e) $script:SpecBandOn["$($s.Tag)"] = $s.Checked; Update-SpectrumTable; $script:ui.SpecGraph.Invalidate() })
        $stool.Controls.Add($cb)
        $bx += 80
    }
    # Windows' own scan cache loses APs between scans (DFS 5 GHz channels especially), so ask for a scan every 10 s while this page is open
    $ui.ChkSpecAuto = New-Ctl CheckBox @{ Text = 'Auto-scan every 10 s while this page is open'; Checked = $false; ForeColor = $C.Text; AutoSize = $true; Cursor = 'Hand'; Location = (New-Object System.Drawing.Point(($bx + 20), 38)) }
    $stool.Controls.Add($ui.ChkSpecAuto)
    # Filter: space-separated terms (all must match). Plain term = substring of any field; field:value limits it to one field
    $stool.Controls.Add((New-Lbl 'Filter:' $script:Fonts.Body $C.Muted @{ Location = (New-Object System.Drawing.Point(680, 40)); Size = (New-Object System.Drawing.Size(46, 20)) }))
    $ui.SpecFilter = New-Ctl TextBox @{ Location = (New-Object System.Drawing.Point(728, 37)); Width = 240 }
    Set-DarkInput $ui.SpecFilter
    $ui.SpecFilter.Add_TextChanged({
            $script:SpecFilter = $script:ui.SpecFilter.Text
            Update-SpectrumTable
            $script:ui.SpecGraph.Invalidate()
        })
    $ui.SpecFilterClear = New-FlatButton 'Clear' 56
    $ui.SpecFilterClear.Height = 24
    $ui.SpecFilterClear.Location = New-Object System.Drawing.Point(974, 36)
    $ui.SpecFilterClear.Add_Click({ $script:ui.SpecFilter.Text = '' })
    $stool.Controls.AddRange(@($ui.SpecFilter, $ui.SpecFilterClear))
    (New-Object System.Windows.Forms.ToolTip).SetToolTip($ui.SpecFilter, "Space-separated terms, all must match. Plain text searches SSID, BSSID, band, channel, width, radio and auth.`nField search: ssid:  bssid:  band:  ch:  width:  radio:  auth:  dbm:>-70  (e.g. 'ssid:corp band:5 ch:36')")
    # Warning strip: its own docked panel under the toolbar, so it never depends on pixel positions or display scaling
    $ui.SpecWarn = New-Lbl '⚠ Active scanning (Scan now or auto-scan) takes the radio off your channel for a moment, so you may see latency spikes or lost pings on the Live graph while a scan is running.' $script:Fonts.Body $C.Warn @{ Dock = 'Fill'; AutoEllipsis = $false; TextAlign = 'MiddleLeft'; BackColor = $C.Panel }
    $swarn = New-Ctl Panel @{ Dock = 'Top'; Height = 44; BackColor = $C.Panel; Padding = (New-Object System.Windows.Forms.Padding(12, 0, 12, 0)) }
    $swarn.Controls.Add($ui.SpecWarn)

    $ui.SpecList = New-Ctl ListView @{ Dock = 'Bottom'; Height = 170 }
    Set-DarkListView $ui.SpecList
    $specW = @(28, 170, 130, 60, 65, 75, 90, 75, 60, 60, 85, 130)
    for ($ci = 0; $ci -lt $script:SpecColBase.Count; $ci++) { [void]$ui.SpecList.Columns.Add($script:SpecColBase[$ci], $specW[$ci]) }
    $ui.SpecList.Add_ColumnClick({
            param($s, $e)
            $key = $script:SpecColKeys[$e.Column]
            if ($script:SpecSortKey -eq $key) { $script:SpecSortDesc = -not $script:SpecSortDesc }
            else { $script:SpecSortKey = $key; $script:SpecSortDesc = ($key -eq 'Dbm' -or $key -eq 'SignalPct' -or $key -eq 'Connected') }
            Update-SpectrumTable
        })
    $ui.SpecList.MultiSelect = $false
    $ui.SpecList.Add_SelectedIndexChanged({
            if ($script:SpecRebuilding) { return }
            $lv = $script:ui.SpecList
            $script:SpecSelected = $(if ($lv.SelectedItems.Count -gt 0) { "$($lv.SelectedItems[0].Tag)" } else { '' })
            $script:ui.SpecGraph.Invalidate()
        })
    $ui.SpecScan.Add_Click({
            $m = Invoke-WlanScan
            if ($m) { Set-SpecInfo $m $true }
            else {
                Set-SpecInfo 'Scan requested - the list refreshes a few times over the next ~12 seconds…' $false
                $script:SpecBurst = 3   # re-read the list at 4 s intervals while Windows finishes scanning
                $script:SpectrumNext = [datetime]::Now.AddSeconds(4)
            }
        })
    # Draggable divider between the charts and the table (added after the fill control, before the list it resizes)
    $specSplit = New-Ctl Splitter @{ Dock = 'Bottom'; Height = 6; BackColor = $C.Border; MinExtra = 150; MinSize = 60 }
    $ui.Pages.Spectrum.Controls.AddRange(@($spec, $swarn, $stool, $specSplit, $ui.SpecList))

    # Airtime page: channel utilization and client count of the connected AP over time
    $air = New-Ctl Panel @{ Dock = 'Fill'; BackColor = $C.Bg }
    [System.Windows.Forms.Control].GetProperty('DoubleBuffered', [System.Reflection.BindingFlags]'Instance,NonPublic').SetValue($air, $true)
    $ui.AirGraph = $air
    $air.Add_Paint({ param($s, $e) try { Draw-Airtime $e.Graphics $s.ClientSize.Width $s.ClientSize.Height } catch { Set-StatusText "Airtime error: $($_.Exception.Message) (line $($_.InvocationInfo.ScriptLineNumber))" $true } })
    $air.Add_Resize({ param($s, $e) $s.Invalidate() })
    $air.Add_MouseMove({ param($s, $e) $script:AirHoverX = $e.X; $s.Invalidate() })
    $air.Add_MouseLeave({ param($s, $e) $script:AirHoverX = $null; $s.Invalidate() })

    $atool = New-Ctl Panel @{ Dock = 'Top'; Height = 38; BackColor = $C.Panel; Padding = (New-Pad 10 6 10 4) }
    $atool.Controls.Add((New-Lbl 'Time window' $script:Fonts.Body $C.Muted @{ Location = (New-Object System.Drawing.Point(12, 11)); Size = (New-Object System.Drawing.Size(80, 20)) }))
    $ui.AirWin = New-Ctl ComboBox @{ DropDownStyle = 'DropDownList'; FlatStyle = 'Flat'; Location = (New-Object System.Drawing.Point(95, 7)); Width = 90 }
    Set-DarkInput $ui.AirWin
    [void]$ui.AirWin.Items.AddRange(@('1 minute', '5 minutes', '15 minutes', '30 minutes'))
    $ui.AirWin.SelectedIndex = @(1, 5, 15, 30).IndexOf([int]$script:S.WindowMinutes)
    $ui.AirWin.Add_SelectedIndexChanged({
            $script:S.WindowMinutes = @(1, 5, 15, 30)[$script:ui.AirWin.SelectedIndex]
            if ($script:ui.WinCombo.SelectedIndex -ne $script:ui.AirWin.SelectedIndex) { $script:ui.WinCombo.SelectedIndex = $script:ui.AirWin.SelectedIndex }
            $script:ui.AirGraph.Invalidate()
        })
    $ui.ChkAirScan = New-Ctl CheckBox @{ Text = 'Ask Windows for a fresh scan every 30 s'; Checked = [bool]$script:S.AirScan; ForeColor = $C.Text; Location = (New-Object System.Drawing.Point(205, 10)); AutoSize = $true }
    $ui.ChkAirScan.Add_CheckedChanged({ $script:S.AirScan = $script:ui.ChkAirScan.Checked; $script:AirScanNext = [datetime]::MinValue })
    $ui.AirClear = New-FlatButton 'Clear data' 90
    $ui.AirClear.Height = 26
    $ui.AirClear.Location = New-Object System.Drawing.Point(500, 6)
    $ui.AirClear.Add_Click({ $script:AirHist.Clear(); $script:AirLast = $null; $script:ui.AirGraph.Invalidate() })
    $atool.Controls.AddRange(@($ui.AirWin, $ui.ChkAirScan, $ui.AirClear))
    $ui.Pages.Airtime.Controls.AddRange(@($air, $atool))

    # Roaming page
    $ui.RoamList =New-Ctl ListView @{ Dock = 'Fill' }
    Set-DarkListView $ui.RoamList
    foreach ($col in @(@('#', 40), @('Time (UTC)', 150), @('From BSSID', 150), @('To BSSID', 150), @('Channel', 70), @('Signal before → after', 150), @('Disconnected', 100))) {
        [void]$ui.RoamList.Columns.Add($col[0], $col[1])
    }
    $rtool = New-Ctl Panel @{ Dock = 'Top'; Height = 44; BackColor = $C.Panel; Padding = (New-Pad 10 7 10 4) }
    $ui.RoamCopy = New-FlatButton 'Copy selected' 110; $ui.RoamCopy.Location = New-Object System.Drawing.Point(10, 7)
    $ui.RoamExport = New-FlatButton 'Export CSV…' 110;  $ui.RoamExport.Location = New-Object System.Drawing.Point(128, 7)
    $ui.RoamClear = New-FlatButton 'Clear' 80;          $ui.RoamClear.Location = New-Object System.Drawing.Point(246, 7)
    $ui.RoamCount = New-Lbl '0 roams' $script:Fonts.Bold $C.Text @{ Location = (New-Object System.Drawing.Point(340, 12)); Size = (New-Object System.Drawing.Size(200, 22)) }
    $rtool.Controls.AddRange(@($ui.RoamCopy, $ui.RoamExport, $ui.RoamClear, $ui.RoamCount))
    $ui.Pages.Roam.Controls.AddRange(@($ui.RoamList, $rtool))
    $ui.RoamCopy.Add_Click({
            $rows = foreach ($it in $script:ui.RoamList.SelectedItems) { ($it.SubItems | ForEach-Object { $_.Text }) -join "`t" }
            if ($rows) { [System.Windows.Forms.Clipboard]::SetText(($rows -join "`r`n")) }
        })
    $ui.RoamClear.Add_Click({ $script:ui.RoamList.Items.Clear(); $script:ui.RoamCount.Text = '0 roams'; $script:RoamTimes.Clear(); $script:RoamNum = 0 })
    $ui.RoamExport.Add_Click({
            $dlg = New-Object System.Windows.Forms.SaveFileDialog
            $dlg.Filter = 'CSV (*.csv)|*.csv'; $dlg.FileName = 'WLANMon-roams.csv'
            if ($dlg.ShowDialog() -eq 'OK') {
                $lines = New-Object System.Collections.Generic.List[string]
                $lines.Add('Num,Time,FromBSSID,ToBSSID,Channel,Signal,Disconnected')
                foreach ($it in $script:ui.RoamList.Items) { $lines.Add((Join-Csv @($it.SubItems | ForEach-Object { $_.Text }))) }
                [System.IO.File]::WriteAllLines($dlg.FileName, $lines, (New-Object System.Text.UTF8Encoding($true)))
            }
        })

    # Targets page
    $ui.TargetList = New-Ctl ListView @{ Dock = 'Fill'; CheckBoxes = $true }
    Set-DarkListView $ui.TargetList
    foreach ($col in @(@('Name', 180), @('Host', 200), @('Latest', 120))) { [void]$ui.TargetList.Columns.Add($col[0], $col[1]) }
    $ttool = New-Ctl Panel @{ Dock = 'Top'; Height = 150; BackColor = $C.Panel }
    $mk = {
        param($text, $x, $y)
        $ttool.Controls.Add((New-Lbl $text $script:Fonts.Body $script:C.Muted @{ Location = (New-Object System.Drawing.Point($x, $y)); Size = (New-Object System.Drawing.Size(120, 20)) }))
    }
    & $mk 'Name (optional)' 12 10
    & $mk 'Host / IP' 192 10
    $ui.AddName = New-Ctl TextBox @{ Location = (New-Object System.Drawing.Point(12, 32)); Width = 170 }
    $ui.AddHost = New-Ctl TextBox @{ Location = (New-Object System.Drawing.Point(192, 32)); Width = 200 }
    Set-DarkInput $ui.AddName; Set-DarkInput $ui.AddHost
    # Hover helpers for each field
    $addTip = New-Object System.Windows.Forms.ToolTip
    $addTip.AutoPopDelay = 15000; $addTip.InitialDelay = 300
    $addTip.SetToolTip($ui.AddName, "Friendly label shown on the graph and in the logs, e.g. 'Cloudflare' or 'Core switch'.`nLeave blank to use the host/IP as the name. Must be unique.")
    $addTip.SetToolTip($ui.AddHost, "What to ping: an IPv4/IPv6 address (1.1.1.1), a host name (www.microsoft.com),`n'gateway' for the current default gateway, or 'dns' to turn the automatic DNS-server targets back on.")
    $ui.AddBtn = New-FlatButton 'Add' 70 $true; $ui.AddBtn.Location = New-Object System.Drawing.Point(402, 29)
    $ui.RemBtn = New-FlatButton 'Remove selected' 130; $ui.RemBtn.Location = New-Object System.Drawing.Point(482, 29)
    $ui.AddMsg = New-Lbl 'Examples:  Cloudflare / 1.1.1.1   ·   (blank) / www.microsoft.com   ·   Gateway / gateway   ·   "dns" re-enables automatic DNS targets.  Hover a box for details.' $script:Fonts.Small $C.Muted @{ Location = (New-Object System.Drawing.Point(12, 60)); Size = (New-Object System.Drawing.Size(700, 18)) }
    $ttool.Controls.AddRange(@($ui.AddName, $ui.AddHost, $ui.AddBtn, $ui.RemBtn, $ui.AddMsg))
    $numSpec = @(
        @('Interval (ms)', 'NumInterval', 200, 60000, 'PingIntervalMs', 12),
        @('Timeout (ms)', 'NumTimeout', 100, 30000, 'PingTimeoutMs', 142),
        @('Packet size (bytes)', 'NumSize', 1, 1472, 'PingSize', 272),
        @('Latency limit (ms)', 'NumLimit', 1, 10000, 'LatencyThreshold', 402)
    )
    foreach ($sp in $numSpec) {
        & $mk $sp[0] $sp[5] 86
        $n = New-Ctl NumericUpDown @{ Location = (New-Object System.Drawing.Point($sp[5], 108)); Width = 110; Tag = $sp[4] }
        # Set range before value (hashtable property order is not guaranteed)
        $n.Minimum = $sp[2]; $n.Maximum = $sp[3]
        $n.Value = [math]::Min($sp[3], [math]::Max($sp[2], [int]$script:S[$sp[4]]))
        Set-DarkInput $n
        $n.Add_ValueChanged({ param($s, $e) $script:S[$s.Tag] = [int]$s.Value; $script:GraphDirty = $true })
        $ui[$sp[1]] = $n
        $ttool.Controls.Add($n)
    }
    $ui.Pages.Targets.Controls.AddRange(@($ui.TargetList, $ttool))

    $addAction = {
        $err = Add-PingTarget -Name $script:ui.AddName.Text -HostName $script:ui.AddHost.Text
        if ($err) { $script:ui.AddMsg.ForeColor = $script:C.Bad; $script:ui.AddMsg.Text = $err }
        else {
            $script:ui.AddName.Clear(); $script:ui.AddHost.Clear()
            $script:ui.AddMsg.ForeColor = $script:C.Good; $script:ui.AddMsg.Text = 'Target added.'
            Update-TargetList -Rebuild; Export-Settings
        }
    }
    $ui.AddBtn.Add_Click($addAction)
    $ui.AddHost.Add_KeyDown({ param($s, $e) if ($e.KeyCode -eq 'Return') { $e.SuppressKeyPress = $true; $script:ui.AddBtn.PerformClick() } })
    $ui.AddName.Add_KeyDown({ param($s, $e) if ($e.KeyCode -eq 'Return') { $e.SuppressKeyPress = $true; $script:ui.AddHost.Focus() } })
    $ui.RemBtn.Add_Click({
            $sel = @($script:ui.TargetList.SelectedItems | ForEach-Object { $_.Tag })
            $hadAuto = $false
            foreach ($t in $sel) { if ($t.Auto) { $hadAuto = $true }; Remove-TargetObject $t }
            if ($hadAuto) {
                # Removing an automatic DNS target turns the automatic DNS targets off (type "dns" + Add to get them back)
                $script:S.DnsAuto = $false
                [void](Sync-DnsTargets)
                $script:ui.AddMsg.ForeColor = $script:C.Warn
                $script:ui.AddMsg.Text = 'Automatic DNS targets turned off. Type dns in the Host box and press Add to turn them back on.'
            }
            Update-TargetList -Rebuild; $script:ui.Stats.Items.Clear(); Export-Settings; $script:ui.Graph.Invalidate()
        })
    $ui.TargetList.Add_ItemChecked({
            param($s, $e)
            if (-not $script:Rebuilding) { $e.Item.Tag.Enabled = $e.Item.Checked; $script:GraphDirty = $true }
        })

    # Settings page
    $sp = $ui.Pages.Settings
    $sp.Padding = New-Pad 16
    $y = 16
    $addRow = {
        param($label, $ctl, $x2 = 220)
        # An empty label would sit on top of the control (first added = top of z-order) and hide it
        if ($label) { $sp.Controls.Add((New-Lbl $label $script:Fonts.Body $script:C.Muted @{ Location = (New-Object System.Drawing.Point(16, ($y + 3))); Size = (New-Object System.Drawing.Size(190, 20)) })) }
        $ctl.Location = New-Object System.Drawing.Point($x2, $y)
        $sp.Controls.Add($ctl)
    }
    $ui.NumSignal = New-Ctl NumericUpDown @{ Width = 90 }
    $ui.NumSignal.Minimum = -100; $ui.NumSignal.Maximum = -30
    $ui.NumSignal.Value = [math]::Min(-30, [math]::Max(-100, [int]$script:S.SignalThreshold))
    Set-DarkInput $ui.NumSignal
    $ui.NumSignal.Add_ValueChanged({
            $script:S.SignalThreshold = [int]$script:ui.NumSignal.Value
            try { Update-ThresholdCards } catch { }
            $script:ui.Graph.Invalidate()
        })
    & $addRow 'Minimum signal (dBm)' $ui.NumSignal; $y += 36
    $ui.NumRate = New-Ctl NumericUpDown @{ Width = 90 }
    $ui.NumRate.Minimum = 0; $ui.NumRate.Maximum = 10000
    $ui.NumRate.Value = [math]::Min(10000, [math]::Max(0, [int]$script:S.RateThreshold))
    Set-DarkInput $ui.NumRate
    $ui.NumRate.Add_ValueChanged({
            $script:S.RateThreshold = [int]$script:ui.NumRate.Value
            try { Update-ThresholdCards } catch { }
        })
    & $addRow 'Minimum data rate (Mbps)' $ui.NumRate; $y += 36
    $sp.Controls.Add((New-Lbl 'Logging' $script:Fonts.Bold $C.Text @{ Location = (New-Object System.Drawing.Point(16, ($y + 8))); Size = (New-Object System.Drawing.Size(200, 20)) })); $y += 36
    $ui.ChkLog = New-Ctl CheckBox @{ Text = 'Write WLAN, ping and airtime results to CSV while monitoring'; Checked = [bool]$script:S.LogEnabled; ForeColor = $C.Text; AutoSize = $true }
    & $addRow '' $ui.ChkLog 16; $y += 32
    $ui.LogFolder = New-Ctl TextBox @{ Text = $script:S.LogFolder; Width = 420 }
    Set-DarkInput $ui.LogFolder
    & $addRow 'Log folder' $ui.LogFolder
    $ui.Browse = New-FlatButton 'Browse…' 80; $ui.Browse.Location = New-Object System.Drawing.Point(650, ($y - 2)); $sp.Controls.Add($ui.Browse); $y += 36
    $ui.LogName = New-Ctl TextBox @{ Text = $script:S.LogName; Width = 220 }
    Set-DarkInput $ui.LogName
    & $addRow 'File name prefix' $ui.LogName; $y += 36
    $ui.OpenLogs = New-FlatButton 'Open log folder' 130; $ui.OpenLogs.Location = New-Object System.Drawing.Point(220, $y); $sp.Controls.Add($ui.OpenLogs); $y += 40
    $ui.LogInfo = New-Lbl 'Logging off' $script:Fonts.Small $C.Muted @{ Location = (New-Object System.Drawing.Point(16, $y)); Size = (New-Object System.Drawing.Size(760, 36)); AutoEllipsis = $false }
    $sp.Controls.Add($ui.LogInfo); $y += 44
    $sp.Controls.Add((New-Lbl ("Settings are saved to $($script:SettingsPath)`nLogs contain SSIDs, BSSIDs and MAC addresses; handle them as Internal data and do not commit them to source control.`ndBm is the live RSSI from the driver; if the driver does not provide it, an estimate from Windows' signal percentage is used (shown as est.).") $script:Fonts.Small $C.Muted @{ Location = (New-Object System.Drawing.Point(16, $y)); Size = (New-Object System.Drawing.Size(760, 56)); AutoEllipsis = $false }))

    $ui.ChkLogTop.Add_CheckedChanged({
            if ($script:ui.ChkLog.Checked -ne $script:ui.ChkLogTop.Checked) { $script:ui.ChkLog.Checked = $script:ui.ChkLogTop.Checked }
        })
    $ui.ChkLog.Add_CheckedChanged({
            if ($script:ui.ChkLogTop.Checked -ne $script:ui.ChkLog.Checked) { $script:ui.ChkLogTop.Checked = $script:ui.ChkLog.Checked }
            $script:S.LogEnabled = $script:ui.ChkLog.Checked
            if ($script:Running) {
                if ($script:S.LogEnabled) {
                    try { Open-Logs; Set-StatusText "Logging to $($script:WlanLogPath)" }
                    catch { $script:ui.ChkLog.Checked = $false; Set-StatusText "Cannot open log: $($_.Exception.Message)" $true }
                }
                else { Close-Logs; Set-StatusText 'Logging stopped' }
            } else {
                Set-StatusText $(if ($script:S.LogEnabled) { 'Logging is on; files are created when monitoring is running.' } else { 'Logging off' })
            }
            Update-LogInfo
        })
    $ui.LogFolder.Add_TextChanged({ $script:S.LogFolder = $script:ui.LogFolder.Text.Trim() })
    $ui.LogName.Add_TextChanged({ $script:S.LogName = $script:ui.LogName.Text.Trim() })
    $ui.Browse.Add_Click({
            $d = New-Object System.Windows.Forms.FolderBrowserDialog
            $d.SelectedPath = $script:S.LogFolder
            if ($d.ShowDialog() -eq 'OK') { $script:ui.LogFolder.Text = $d.SelectedPath }
        })
    $ui.OpenLogs.Add_Click({
            $p = $script:S.LogFolder
            if (-not (Test-Path -LiteralPath $p)) { [void](New-Item -ItemType Directory -Path $p -Force) }
            Start-Process -FilePath explorer.exe -ArgumentList "`"$p`""
        })

    # Dock order: Fill control first, then edge controls (last added is outermost)
    $f.Controls.AddRange(@($content, $nav, $cards2, $cards, $hdr))

    # ---- Timers ----
    $script:WlanTimer = New-Object System.Windows.Forms.Timer; $script:WlanTimer.Interval = 1000
    $script:WlanTimer.Add_Tick({ Update-Wlan })
    $script:PingTimer = New-Object System.Windows.Forms.Timer; $script:PingTimer.Interval = 250
    $script:PingTimer.Add_Tick({
            try { Invoke-PingTick } catch { Set-StatusText "Ping error: $($_.Exception.Message)" $true }
            if (([datetime]::Now - $script:LastStatsAt).TotalMilliseconds -ge 1000) {
                $script:LastStatsAt = [datetime]::Now
                try { Update-StatsList; Update-TargetList } catch { Set-StatusText "Stats error: $($_.Exception.Message) (line $($_.InvocationInfo.ScriptLineNumber))" $true }
            }
            if ($script:GraphDirty) { $script:GraphDirty = $false; $script:ui.Graph.Invalidate() }
        })

    # Ctrl+C in the host console: with TreatControlCAsInput set (see bottom), Ctrl+C arrives as a
    # key press instead of stopping the pipeline under the running timers. Close the form cleanly.
    $script:KeyTimer = New-Object System.Windows.Forms.Timer; $script:KeyTimer.Interval = 200
    $script:KeyTimer.Add_Tick({
            try {
                while ([Console]::KeyAvailable) {
                    $key = [Console]::ReadKey($true)
                    if ($key.Key -eq 'C' -and ($key.Modifiers -band [ConsoleModifiers]::Control)) { $script:ui.Form.Close(); return }
                }
            } catch { $script:KeyTimer.Stop() }   # no console / input redirected
        })

    # Spectrum refresh: only does work while the Spectrum page is visible
    $script:SpecTimer = New-Object System.Windows.Forms.Timer; $script:SpecTimer.Interval = 1000
    $script:SpecTimer.Add_Tick({
            try {
                if ($script:ui.Pages.Spectrum.Visible -and $script:ui.ChkSpecAuto.Checked -and [datetime]::Now -ge $script:SpecScanNext) {
                    $script:SpecScanNext = [datetime]::Now.AddSeconds(10)
                    [void](Invoke-WlanScan)   # best effort; Windows may throttle it
                }
                if ($script:ui.Pages.Spectrum.Visible -and [datetime]::Now -ge $script:SpectrumNext) { Update-Spectrum }
            } catch { Set-SpecInfo "Spectrum error: $($_.Exception.Message) (line $($_.InvocationInfo.ScriptLineNumber))" $true }
        })

    # ---- Events ----
    $ui.Start.Add_Click({ Switch-Monitor })
    $ui.IfCombo.Add_SelectedIndexChanged({
            if (-not $script:Rebuilding) { $script:LastBssid = ''; $script:DisconnectedAt = $null; Update-Wlan }
        })
    # Start monitoring (WLAN polling + pings) as soon as the window is up; Stop/Start toggles it.
    $f.Add_Shown({
            $script:KeyTimer.Start(); $script:SpecTimer.Start()
            Update-TargetList -Rebuild
            try { Switch-Monitor } catch { Set-StatusText "Start error: $($_.Exception.Message) (line $($_.InvocationInfo.ScriptLineNumber))" $true }
            $script:ui.Graph.Invalidate()
        })
    $f.Add_FormClosing({
            $script:WlanTimer.Stop(); $script:PingTimer.Stop(); $script:KeyTimer.Stop(); $script:SpecTimer.Stop()
            $script:S.WindowWidth = [math]::Max(900, $script:ui.Form.ClientSize.Width)
            $script:S.WindowHeight = [math]::Max(620, $script:ui.Form.ClientSize.Height)
            Export-Settings
            Close-Logs
            foreach ($t in $script:Targets.ToArray()) { try { $t.Ping.Dispose() } catch { } }
        })

    Show-Page 'Live'
    Update-TargetList -Rebuild
}

function Set-StatusText {
    param([string]$Text, [bool]$IsError = $false)
    if (-not $script:ui) {   # headless: no window, so print instead
        Write-Host ("[{0:HH:mm:ss} UTC] {1}" -f [datetime]::UtcNow, $Text) -ForegroundColor $(if ($IsError) { 'Red' } else { 'Gray' })
        return
    }
    $script:ui.Status.Text = $Text
    $script:ui.Status.ForeColor = $(if ($IsError) { $script:C.Bad } else { $script:C.Muted })
}

function Update-TargetList {
    param([switch]$Rebuild)
    $lv = $script:ui.TargetList
    $script:Rebuilding = $true
    try {
        if ($Rebuild -or $lv.Items.Count -ne $script:Targets.Count) {
            $lv.Items.Clear()
            foreach ($t in $script:Targets) {
                $it = New-Object System.Windows.Forms.ListViewItem($t.Name)
                [void]$it.SubItems.Add($t.Host); [void]$it.SubItems.Add($t.LastText)
                $it.Checked = [bool]$t.Enabled; $it.Tag = $t; $it.ForeColor = $t.Color
                [void]$lv.Items.Add($it)
            }
        } else {
            foreach ($it in $lv.Items) { $it.SubItems[2].Text = $it.Tag.LastText }
        }
    } finally { $script:Rebuilding = $false }
}

function Format-Ms { param($V) if ($null -eq $V) { '–' } else { '{0:0.#} ms' -f $V } }

function Update-StatsList {
    $lv = $script:ui.Stats
    $since = [datetime]::Now.AddMinutes(-$script:S.WindowMinutes)
    if ($lv.Items.Count -ne $script:Targets.Count) {
        $lv.Items.Clear()
        foreach ($t in $script:Targets) {
            $it = New-Object System.Windows.Forms.ListViewItem($t.Name)
            1..8 | ForEach-Object { [void]$it.SubItems.Add('') }
            $it.Tag = $t
            [void]$lv.Items.Add($it)
        }
    }
    foreach ($it in $lv.Items) {
        $t = $it.Tag
        $st = Get-TargetStats $t $since
        $hostText = $t.Host
        if ($t.Host -match '^(?i)(gateway|dns[12])$') { $res = Resolve-PingHost $t.Host; if ($res) { $hostText = "$($t.Host) ($res)" } }
        $it.Text = $t.Name; $it.ForeColor = $t.Color
        $it.SubItems[1].Text = $hostText
        $it.SubItems[2].Text = $(if ($t.LastText) { $t.LastText } else { '–' })
        $it.SubItems[3].Text = Format-Ms $st.Min
        $it.SubItems[4].Text = Format-Ms $st.Avg
        $it.SubItems[5].Text = Format-Ms $st.Max
        $it.SubItems[6].Text = Format-Ms $st.Jitter
        $it.SubItems[7].Text = $(if ($null -ne $st.LossPc) { '{0:0.#}%' -f $st.LossPc } else { '–' })
        $it.SubItems[8].Text = "$($st.Sent)"
    }
}

# --------------------------------------------------------------------------------------
# WLAN update
# --------------------------------------------------------------------------------------
function Set-Card {
    param($Card, [string]$Value, [string]$Sub, $Color = $null, [string]$Tip = '')
    $joined = (@($Value, $Sub) | Where-Object { $_ }) -join '   ·   '
    if ($Card.Compact) { $Card.Value.Text = $joined }
    else { $Card.Value.Text = $Value; $Card.Sub.Text = $Sub }
    $Card.Value.ForeColor = $(if ($Color) { $Color } else { $script:C.Text })
    # Hover / click text: the full, untruncated content (or the caller's detailed text)
    $body = $(if ($Tip) { $Tip } else { (@($Value, $Sub) | Where-Object { $_ }) -join "`n" })
    $text = "$($Card.Title)`n$body"
    if ($text -ne $Card.LastTip) {
        $Card.LastTip = $text
        foreach ($c in $Card.Controls) { $script:CardTip.SetToolTip($c, $text) }
    }
}

function Set-Pill {
    param([string]$Text, $Color)
    $script:ui.Pill.Text = $Text; $script:ui.Pill.ForeColor = $Color
}

function Update-Wlan {
    # Safe wrapper: timer/event handlers swallow exceptions, so report them in the header instead.
    try { Update-WlanCore }
    catch { Set-StatusText "WLAN update error: $($_.Exception.Message) (line $($_.InvocationInfo.ScriptLineNumber))" $true }
}

function Update-WlanCore {
    $ui = $script:ui; $C = $script:C
    try {
        $ifs = Get-WlanInterfaces
    } catch {
        Set-StatusText "netsh failed: $($_.Exception.Message)" $true
        return
    }

    # Keep adapter list in sync
    $names = @($ifs | ForEach-Object { Get-Field $_ @('Name') })
    $current = @($ui.IfCombo.Items | ForEach-Object { "$_" })
    if (($names -join '|') -ne ($current -join '|')) {
        $keep = $ui.IfCombo.SelectedItem
        $script:Rebuilding = $true
        try {
            $ui.IfCombo.Items.Clear()
            foreach ($n in $names) { [void]$ui.IfCombo.Items.Add($n) }
            if ($keep -and $names -contains $keep) { $ui.IfCombo.SelectedItem = $keep }
            elseif ($names.Count -gt 0) { $ui.IfCombo.SelectedIndex = 0 }
        } finally { $script:Rebuilding = $false }
    }

    $h = $null
    if ($ifs.Count -gt 0) {
        $sel = $ui.IfCombo.SelectedItem
        $h = $ifs | Where-Object { (Get-Field $_ @('Name')) -eq $sel } | Select-Object -First 1
        if (-not $h) { $h = $ifs[0] }
    }

    $now = [datetime]::Now
    if (-not $h) {
        $script:Wlan = $null
        Set-Pill '● No Wi-Fi adapter' $C.Muted
        foreach ($cd in $ui.CardNet, $ui.CardSig, $ui.CardChan, $ui.CardTx, $ui.CardRx, $ui.CardSec, $ui.CardAdp, $ui.CardIp) { Set-Card $cd '–' '' }
        $ui.CardNet.Sub.Text = 'WLAN service not running or no adapter'
        Update-StatsList; Update-TargetList
        return
    }

    $st = ConvertTo-WlanState $h
    Set-LiveSignal $st
    $script:Wlan = $st
    $script:CurrentGuid = $st.Guid.Trim('{', '}')

    # One ping target per DNS server the adapter has right now
    if (Sync-DnsTargets) { Update-TargetList -Rebuild; $ui.Stats.Items.Clear(); $script:GraphDirty = $true }

    if ($st.Connected) {
        Set-Pill '● Connected' $C.Good
        Set-Card $ui.CardNet $st.Ssid $st.Bssid
        $band = @($st.Band, $st.RadioType) | Where-Object { $_ }
        Set-Card $ui.CardChan "Ch $($st.Channel)" ($band -join '  ·  ')
        Update-ThresholdCards
        Set-Card $ui.CardSec $st.Auth ((@($st.Cipher, $st.Mode) | Where-Object { $_ }) -join '  ·  ')

        # Roaming
        if ($st.Bssid) {
            if ($script:LastBssid -and ($script:LastBssid -ine $st.Bssid)) {
                $down = '–'
                if ($script:DisconnectedAt) { $down = ('{0:0.0} s' -f ($now - $script:DisconnectedAt).TotalSeconds) }
                $before = $(if ($null -ne $script:LastDbm) { "$($script:LastDbm)" } else { '?' })
                $n = $ui.RoamList.Items.Count + 1
                $it = New-Object System.Windows.Forms.ListViewItem("$n")
                foreach ($txt in @($now.ToUniversalTime().ToString('yyyy-MM-dd HH:mm:ss', $script:Inv), $script:LastBssid, $st.Bssid, "$($st.Channel)", "$before → $($st.EstDbm) dBm", $down)) { [void]$it.SubItems.Add($txt) }
                [void]$ui.RoamList.Items.Add($it)
                $it.EnsureVisible()
                $ui.RoamCount.Text = "$n roam$(if ($n -ne 1) { 's' })"
                $script:RoamTimes.Add($now)
                $script:GraphDirty = $true
            }
            $script:LastBssid = $st.Bssid
            $script:LastDbm = $st.EstDbm
            $script:DisconnectedAt = $null
        }
        if ($null -ne $st.EstDbm) {
            $script:RssiHist.Add([pscustomobject]@{ T = $now; Dbm = $st.EstDbm })
            $cut = $now.AddMinutes(-31)
            while ($script:RssiHist.Count -gt 0 -and $script:RssiHist[0].T -lt $cut) { $script:RssiHist.RemoveAt(0) }
        }
    } else {
        Set-Pill '● Disconnected' $C.Bad
        foreach ($cd in $ui.CardNet, $ui.CardSig, $ui.CardChan, $ui.CardTx, $ui.CardRx, $ui.CardSec, $ui.CardAdp, $ui.CardIp) { Set-Card $cd '–' '' }
        $ui.CardNet.Sub.Text = $st.State
        if (-not $script:DisconnectedAt) { $script:DisconnectedAt = $now }
    }

    # Adapter card is shown whether or not we are connected
    $adpTop = $(if ($st.Description) { $st.Description } else { $st.Name })
    $adpSub = ((@($st.Name, $st.Mac) | Where-Object { $_ }) -join '  ·  ')
    Set-Card $ui.CardAdp $adpTop $adpSub $null "Description: $($st.Description)`nInterface: $($st.Name)`nMAC: $($st.Mac)`nGUID: $($st.Guid)"

    # IP / gateway / DNS of this adapter (full detail on hover or click)
    $ip = Get-IpInfo $script:CurrentGuid
    if ($ip -and $ip.Ip) {
        $gwT = $(if ($ip.Gateway) { $ip.Gateway } else { 'none' }); $dnsT = $(if ($ip.Dns) { $ip.Dns } else { 'none' })
        Set-Card $ui.CardIp "$($ip.Ip)/$($ip.Prefix)" "GW $gwT   ·   DNS $dnsT" $null "IP: $($ip.Ip)`nMask: $($ip.Mask) (/$($ip.Prefix))`nGateway: $gwT`nDNS: $dnsT"
    } else {
        Set-Card $ui.CardIp 'No IPv4 address' ''
    }

    if ($script:Running -and $script:WlanLog) {
        try {
            $script:WlanLog.WriteLine((Join-Csv @($now, $st.Name, $st.Description, $st.Guid, $st.Mac, $st.State, $st.Ssid, $st.Bssid, $st.NetworkType, $st.RadioType, $st.Auth, $st.Cipher, $st.Mode, $st.Band, $st.Channel, $st.RxMbps, $st.TxMbps, $st.SignalPct, $st.EstDbm, $(if ($st.DbmReal) { 'measured' } else { 'estimated' }), $st.Profile)))
            $script:LogRows++
            if (($script:LogRows % 5) -eq 1) { Update-LogInfo }
        } catch { Set-StatusText "Log write failed: $($_.Exception.Message)" $true }
    }

    try { Update-Airtime } catch { Set-StatusText "Airtime error: $($_.Exception.Message) (line $($_.InvocationInfo.ScriptLineNumber))" $true }

    Update-StatsList
    Update-TargetList
    $script:GraphDirty = $true
}

# --------------------------------------------------------------------------------------
# Spectrum page
# --------------------------------------------------------------------------------------
function Set-SpecInfo {
    param([string]$Text, [bool]$IsWarn = $false)
    $script:ui.SpecInfo.Text = $Text
    $script:ui.SpecInfo.ForeColor = $(if ($IsWarn) { $script:C.Warn } else { $script:C.Muted })
}

function Update-Spectrum {
    if ($script:SpecBurst -gt 0) { $script:SpecBurst--; $script:SpectrumNext = [datetime]::Now.AddSeconds(4) }
    else { $script:SpectrumNext = [datetime]::Now.AddSeconds(5) }
    $list = $null
    $msg = ''
    try {
        $raw = @(& netsh.exe wlan show networks mode=bssid 2>&1 | ForEach-Object { "$_" })
        $list = ConvertFrom-NetshNetworks $raw
        if ($list.Count -eq 0) {
            $txt = $raw -join ' '
            if ($txt -match 'location|elevation|permission') { $msg = 'Windows is hiding the Wi-Fi scan list. Turn on Location services (Settings > Privacy & security > Location) and try again.' }
            elseif ($txt -match 'not running|wlansvc') { $msg = 'The WLAN AutoConfig service is not running, or there is no Wi-Fi adapter.' }
            else { $msg = 'No networks found. The adapter may be off or still scanning; try Scan now.' }
        }
    } catch { $msg = "Could not read the network list: $($_.Exception.Message)" }
    if ($null -eq $list) { $list = New-Object System.Collections.Generic.List[object] }
    $script:Spectrum = $list
    $script:SpectrumMsg = $msg

    # Enrich with real channel width / centre / utilization / RSSI from the driver's BSS list
    $enrichMsg = ''
    $enrichNote = ''
    if ($script:CurrentGuid) {   # also runs when netsh returned nothing: the driver list may still have APs
        try {
            $en = Get-BssEnrichment
            $enrichMsg = $(if ($list.Count -gt 0) { $en.Error } else { '' })
            foreach ($ap in $list) {
                $inf = $en.Map[$ap.Bssid]
                if (-not $inf) { continue }
                # The driver's real frequency is authoritative for the band (channel numbers repeat across bands)
                if ($inf.Primary -gt 1000) {
                    $nb = $(if ($inf.Primary -ge 5925) { 6.0 } elseif ($inf.Primary -ge 4900) { 5.0 } else { 2.4 })
                    if ($nb -ne $ap.BandNum) {
                        $ap.BandNum = $nb
                        $ap.BandText = $nb.ToString('0.#', $script:Inv) + ' GHz'
                        $ap.Freq = $inf.Primary
                    }
                }
                $ap.Width = $inf.Width
                if ($inf.Center -gt 1000) { $ap.Center = $inf.Center }
                if ($null -ne $inf.Util) { $ap.Util = $inf.Util }
                if ($null -ne $inf.Stations) { $ap.Stations = $inf.Stations }
                if ($null -ne $inf.Rssi) { $ap.Dbm = $inf.Rssi }
            }
            # Add APs the driver knows about but netsh left out of its list
            $have = @{}
            foreach ($ap in $list) { $have[$ap.Bssid] = $true }
            $added = 0
            foreach ($kv in $en.Map.GetEnumerator()) {
                if ($have.ContainsKey($kv.Key)) { continue }
                $inf = $kv.Value
                if (-not ($inf.Primary -gt 1000)) { continue }
                $f = [double]$inf.Primary
                if ($f -ge 5925) { $bn = 6.0; $ch = [int][math]::Round(($f - 5950.0) / 5) }
                elseif ($f -ge 4900) { $bn = 5.0; $ch = [int][math]::Round(($f - 5000.0) / 5) }
                elseif ($f -eq 2484) { $bn = 2.4; $ch = 14 }
                else { $bn = 2.4; $ch = [int][math]::Round(($f - 2407.0) / 5) }
                $q = [int]$inf.Quality
                $dbm = $(if ($null -ne $inf.Rssi) { [int]$inf.Rssi } else { [int][math]::Round($q / 2 - 100) })
                $list.Add([pscustomobject]@{
                        Ssid      = $(if ($inf.Ssid) { $inf.Ssid } else { '(hidden)' })
                        Bssid     = $kv.Key
                        Auth      = ''
                        Enc       = ''
                        Radio     = ''
                        BandNum   = $bn
                        BandText  = ($bn.ToString('0.#', $script:Inv) + ' GHz')
                        Channel   = $ch
                        SignalPct = $q
                        Dbm       = $dbm
                        Freq      = $f
                        Center    = $(if ($inf.Center -gt 1000) { $inf.Center } else { $null })
                        Width     = $inf.Width
                        Util      = $inf.Util
                        Stations  = $inf.Stations
                    })
                $added++
            }
            if ($added -gt 0) { $enrichNote = "  ·  +$added from driver list" }
        } catch { $enrichMsg = $_.Exception.Message }
    }
    # Hold APs that dropped out of a scan for a while (shown dimmed with their age) instead of letting them flicker away
    $nowT = [datetime]::Now
    $fresh = @{}
    foreach ($ap in $list) {
        $ap | Add-Member -NotePropertyName AgeSec -NotePropertyValue 0 -Force
        $fresh[$ap.Bssid] = $true
        $script:SpecSeen[$ap.Bssid] = @{ Ap = $ap; Seen = $nowT }
    }
    $held = 0
    foreach ($bk in @($script:SpecSeen.Keys)) {
        if ($fresh.ContainsKey($bk)) { continue }
        $age = ($nowT - $script:SpecSeen[$bk].Seen).TotalSeconds
        if ($age -gt $script:SpecHoldSec) { $script:SpecSeen.Remove($bk); continue }
        $old = $script:SpecSeen[$bk].Ap
        $old.AgeSec = [int][math]::Round($age)
        $list.Add($old)
        $held++
    }
    if ($held -gt 0) { $enrichNote += "  ·  $held held (not heard in latest scan)" }
    if ($list.Count -gt 0) {
        $script:SpectrumAt = [datetime]::Now
        $n24 = @($list | Where-Object { $_.BandNum -eq 2.4 }).Count
        $n5 = @($list | Where-Object { $_.BandNum -eq 5.0 }).Count
        $n6 = @($list | Where-Object { $_.BandNum -eq 6.0 }).Count
        $suffix = $enrichNote
        if ($enrichMsg) { $suffix = "  ·  width/utilization unavailable ($enrichMsg)" }
        Set-SpecInfo (("Updated {0:HH:mm:ss} UTC  ·  {1} APs  (2.4 GHz: {2}  ·  5 GHz: {3}  ·  6 GHz: {4})" -f $script:SpectrumAt.ToUniversalTime(), $list.Count, $n24, $n5, $n6) + $suffix) ($enrichMsg -ne '')
    } else {
        Set-SpecInfo $msg $true
    }
    Update-SpectrumTable
    $script:ui.SpecGraph.Invalidate()
}

function Test-SpecFilter {
    # True when the AP matches every term of the filter box (blank filter matches everything)
    param($Ap)
    $f = "$($script:SpecFilter)".Trim()
    if (-not $f) { return $true }
    foreach ($term in ($f -split '\s+')) {
        if (-not $term) { continue }
        if ($term -match '^(ssid|bssid|band|ch|channel|width|radio|auth|dbm):(.*)$') {
            $field = $Matches[1]; $val = $Matches[2]
            if (-not $val) { continue }
            switch ($field) {
                'ssid'    { if ("$($Ap.Ssid)" -notlike "*$val*") { return $false } }
                'bssid'   { if ("$($Ap.Bssid)" -notlike "*$val*") { return $false } }
                'band'    { if ("$($Ap.BandText)" -notlike "*$val*") { return $false } }
                { $_ -in 'ch', 'channel' } { if ("$($Ap.Channel)" -ne $val) { return $false } }
                'width'   { if ("$($Ap.Width)" -ne ($val -replace '(?i)mhz$', '')) { return $false } }
                'radio'   { if ("$($Ap.Radio)" -notlike "*$val*") { return $false } }
                'auth'    { if ("$($Ap.Auth)" -notlike "*$val*") { return $false } }
                'dbm'     {
                    if ($val -match '^([<>]=?)?(-?\d+)$') {
                        $n = [int]$Matches[2]; $d = [int]$Ap.Dbm
                        $ok = switch ($Matches[1]) { '>' { $d -gt $n } '>=' { $d -ge $n } '<' { $d -lt $n } '<=' { $d -le $n } default { $d -eq $n } }
                        if (-not $ok) { return $false }
                    }
                }
            }
            continue
        }
        $hay = "$($Ap.Ssid) $($Ap.Bssid) $($Ap.BandText) ch$($Ap.Channel) $($Ap.Channel) $($Ap.Width) $($Ap.Radio) $($Ap.Auth)"
        if ($hay -notlike "*$term*") { return $false }
    }
    return $true
}

function Update-SpectrumTable {
    $lv = $script:ui.SpecList
    $C = $script:C
    $conn = ''
    if ($script:Wlan -and $script:Wlan.Connected) { $conn = "$($script:Wlan.Bssid)".ToLowerInvariant() }
    $rows = foreach ($a in $script:Spectrum) {
        if ($script:SpecBandOn.ContainsKey($a.BandText) -and -not $script:SpecBandOn[$a.BandText]) { continue }   # band hidden by its checkbox
        if (-not (Test-SpecFilter $a)) { continue }
        [pscustomobject]@{
            Connected = ($a.Bssid -eq $conn); Ssid = $a.Ssid; Bssid = $a.Bssid; BandNum = $a.BandNum; BandText = $a.BandText
            Channel = $a.Channel; Dbm = $a.Dbm; SignalPct = $a.SignalPct; Radio = $a.Radio; Auth = $a.Auth
            Width = $a.Width; Util = $a.Util; Stations = $a.Stations; AgeSec = [int]$a.AgeSec
        }
    }
    $sorted = @($rows | Sort-Object -Property $script:SpecSortKey -Descending:$script:SpecSortDesc)

    $selected = "$($script:SpecSelected)"
    $found = $false
    $script:SpecRebuilding = $true
    $lv.BeginUpdate()
    try {
        $lv.Items.Clear()
        foreach ($r in $sorted) {
            $it = New-Object System.Windows.Forms.ListViewItem($(if ($r.Connected) { '●' } else { '' }))
            $wTxt = $(if ($r.Width) { "$($r.Width) MHz" } else { '–' })
            $uTxt = $(if ($null -ne $r.Util) { "$($r.Util)%" } else { '–' })
            $cTxt = $(if ($null -ne $r.Stations) { "$($r.Stations)" } else { '–' })
            $ssidTxt = $(if ($r.AgeSec -gt 0) { "$($r.Ssid)  (last heard $($r.AgeSec)s ago)" } else { $r.Ssid })
            foreach ($txt in @($ssidTxt, $r.Bssid, $r.BandText, "$($r.Channel)", $wTxt, "$($r.Dbm) dBm", "$($r.SignalPct)%", $uTxt, $cTxt, $r.Radio, $r.Auth)) { [void]$it.SubItems.Add($txt) }
            $it.Tag = $r.Bssid
            $it.ForeColor = $(if ($r.Connected) { $C.Accent } elseif ($r.AgeSec -gt 0) { $C.Muted } else { $C.Text })
            [void]$lv.Items.Add($it)
            if ($selected -and $r.Bssid -eq $selected) { $it.Selected = $true; $found = $true }
        }
    } finally { $lv.EndUpdate(); $script:SpecRebuilding = $false }
    if (-not $found) { $script:SpecSelected = '' }   # the selected AP is no longer visible

    for ($ci = 0; $ci -lt $script:SpecColKeys.Count; $ci++) {
        $arrow = ''
        if ($script:SpecColKeys[$ci] -eq $script:SpecSortKey) { $arrow = $(if ($script:SpecSortDesc) { ' ▼' } else { ' ▲' }) }
        $lv.Columns[$ci].Text = $script:SpecColBase[$ci] + $arrow
    }
}

function Draw-Spectrum {
    param([System.Drawing.Graphics]$g, [int]$w, [int]$h)
    $C = $script:C; $gd = $script:Gdi; $fn = $script:Fonts
    $k = $g.DpiX / 96.0
    $g.SmoothingMode = 'AntiAlias'
    $g.TextRenderingHint = 'ClearTypeGridFit'
    $g.Clear($C.Bg)

    $aps = $script:Spectrum
    if ($null -eq $aps -or $aps.Count -eq 0) {
        $msg = $(if ($script:SpectrumMsg) { $script:SpectrumMsg } else { 'Scanning for networks…' })
        $rect = [System.Drawing.RectangleF]::new([single]20, [single]20, [single]($w - 40), [single]($h - 40))
        $sf = New-Object System.Drawing.StringFormat
        $sf.Alignment = 'Center'; $sf.LineAlignment = 'Center'
        $g.DrawString($msg, $fn.Body, $gd.Muted, $rect, $sf)
        $sf.Dispose()
        return
    }

    $conn = ''
    if ($script:Wlan -and $script:Wlan.Connected) { $conn = "$($script:Wlan.Bssid)".ToLowerInvariant() }
    $bands = @($script:SpecBands | Where-Object { $script:SpecBandOn[$_.Name] })
    if ($bands.Count -eq 0) {
        $g.DrawString('All bands are hidden. Tick a band above to show it.', $fn.Body, $gd.Muted, [single]20, [single]20)
        return
    }
    $gap = 10 * $k
    $secH = ($h - $gap * ($bands.Count - 1)) / $bands.Count
    $ml = 44 * $k; $mr = 14 * $k
    $pw = $w - $ml - $mr
    if ($pw -lt 120 -or $secH -lt 70) { return }
    $hov = $script:SpecHover
    $tip = $null
    $script:SpecTipAp = $null
    # Selection from the table: the chosen BSSID is highlighted, same-SSID BSSIDs are medium, the rest dim
    $selB = "$($script:SpecSelected)"
    $selS = ''
    if ($selB) { foreach ($q in $aps) { if ($q.Bssid -eq $selB) { $selS = $q.Ssid; break } } }
    $dbmFloor = -100.0; $dbmCeil = -30.0; $span = 70.0

    for ($bi = 0; $bi -lt $bands.Count; $bi++) {
        $b = $bands[$bi]
        $y0 = $bi * ($secH + $gap)
        $top = $y0 + 20 * $k
        $ph = $secH - 20 * $k - 28 * $k
        $bottom = $top + $ph
        $fmin = $b.Min; $frng = $b.Max - $b.Min
        $bandAps = @($aps | Where-Object { $_.BandNum -eq $b.Num -and (Test-SpecFilter $_) })

        $g.FillRectangle($gd.PanelB, [single]0, [single]$y0, [single]$w, [single]$secH)
        $plural = $(if ($bandAps.Count -ne 1) { 's' } else { '' })
        $g.DrawString(("{0}  ·  {1} AP{2}" -f $b.Name, $bandAps.Count, $plural), $fn.Bold, $gd.Text, [single]$ml, [single]($y0 + 3 * $k))

        # utilization legend (first section only, right-aligned in the title row)
        if ($bi -eq 0) {
            $legend = @(@('<30%', '#4ADE80'), @('30-60%', '#FBBF24'), @('>60%', '#F87171'), @('n/a', '#4B5563'))
            $legTitle = 'Channel utilization'
            $legW = $g.MeasureString($legTitle, $fn.Small).Width + 8 * $k
            foreach ($lg in $legend) { $legW += 12 * $k + $g.MeasureString($lg[0], $fn.Small).Width + 10 * $k }
            $lx = $w - $mr - $legW
            $g.DrawString($legTitle, $fn.Small, $gd.Muted, [single]$lx, [single]($y0 + 4 * $k))
            $lx += $g.MeasureString($legTitle, $fn.Small).Width + 8 * $k
            foreach ($lg in $legend) {
                $g.FillRectangle((Get-SpecBrush $lg[1] 230), [single]$lx, [single]($y0 + 7 * $k), [single](9 * $k), [single](9 * $k))
                $g.DrawString($lg[0], $fn.Small, $gd.Muted, [single]($lx + 12 * $k), [single]($y0 + 4 * $k))
                $lx += 12 * $k + $g.MeasureString($lg[0], $fn.Small).Width + 10 * $k
            }
        }

        # dBm grid + labels
        foreach ($d in -90, -70, -50, -30) {
            $yy = $bottom - (($d - $dbmFloor) / $span) * $ph
            $g.DrawLine($gd.Grid, [single]$ml, [single]$yy, [single]($ml + $pw), [single]$yy)
            $sz = $g.MeasureString("$d", $fn.Small)
            $g.DrawString("$d", $fn.Small, $gd.Muted, [single]($ml - $sz.Width - 2), [single]($yy - $sz.Height / 2))
        }
        # channel labels (skip any that would overlap)
        $lastR = -1000.0
        foreach ($ch in $b.Labels) {
            $fq = Get-ChannelFreq $b.Num $ch
            $xx = $ml + (($fq - $fmin) / $frng) * $pw
            $sz = $g.MeasureString("$ch", $fn.Small)
            if (($xx - $sz.Width / 2) -lt ($lastR + 3)) { continue }
            $g.DrawLine($gd.Grid, [single]$xx, [single]($bottom + 9 * $k), [single]$xx, [single]($bottom + 12 * $k))
            $g.DrawString("$ch", $fn.Small, $gd.Muted, [single]($xx - $sz.Width / 2), [single]($bottom + 12 * $k))
            $lastR = $xx + $sz.Width / 2
        }
        $g.DrawRectangle($gd.Grid, [single]$ml, [single]$top, [single]$pw, [single]$ph)

        # utilization strip under the plot: for each 5 MHz slice, the busiest known AP covering it
        $stripY = $bottom + 2 * $k; $stripH = 6 * $k
        $g.DrawString('util', $fn.Small, $gd.Muted, [single]($ml - $g.MeasureString('util', $fn.Small).Width - 2), [single]($stripY - 4 * $k))
        for ($fs = $b.Min; $fs -lt $b.Max; $fs += 5) {
            $mx = -1; $any = $false
            foreach ($ap in $bandAps) {
                $cf = $(if ($ap.Center) { [double]$ap.Center } else { [double]$ap.Freq })
                $half = $(if ($ap.Width) { [double]$ap.Width / 2.0 } else { 10.0 })
                if (($fs + 2.5) -ge ($cf - $half) -and ($fs + 2.5) -le ($cf + $half)) {
                    $any = $true
                    if ($null -ne $ap.Util -and $ap.Util -gt $mx) { $mx = $ap.Util }
                }
            }
            if (-not $any) { continue }
            $uhex = $(if ($mx -lt 0) { '#4B5563' } elseif ($mx -lt 30) { '#4ADE80' } elseif ($mx -lt 60) { '#FBBF24' } else { '#F87171' })
            $sx = $ml + (($fs - $fmin) / $frng) * $pw
            $g.FillRectangle((Get-SpecBrush $uhex 230), [single]$sx, [single]$stripY, [single]((5 / $frng) * $pw + 0.6), [single]$stripH)
        }

        if ($bandAps.Count -eq 0) {
            $note = $(if ($b.Num -eq 6.0) { 'No 6 GHz networks seen (the adapter may not support 6 GHz)' } else { 'No networks seen on this band' })
            $sz = $g.MeasureString($note, $fn.Body)
            $g.DrawString($note, $fn.Body, $gd.Muted, [single]($ml + ($pw - $sz.Width) / 2), [single]($top + ($ph - $sz.Height) / 2))
            continue
        }

        # curves (weakest first, connected AP on top)
        $g.SetClip([System.Drawing.RectangleF]::new([single]$ml, [single]($top - 1), [single]$pw, [single]($ph + 2)))
        $ordered = @($bandAps | Sort-Object @{ Expression = { 2 * [int]($selB -ne '' -and $_.Bssid -eq $selB) + [int]($_.Bssid -eq $conn) } }, Dbm)
        foreach ($ap in $ordered) {
            $isConn = ($ap.Bssid -eq $conn)
            $isSel = ($selB -ne '' -and $ap.Bssid -eq $selB)
            $isDim = ($selB -ne '' -and -not $isSel)   # only the selected BSSID stays lit; everything else dims
            $hex = Get-ApColor $ap.Ssid
            $dbm = [math]::Max($dbmFloor, [math]::Min($dbmCeil, [double]$ap.Dbm))
            $frac = ($dbm - $dbmFloor) / $span
            # real centre/width from the AP's beacon when known; otherwise assume 20 MHz on the primary channel
            $cf = $(if ($ap.Center) { [double]$ap.Center } else { [double]$ap.Freq })
            $half = $(if ($ap.Width) { [double]$ap.Width / 2.0 } else { 10.0 })
            $pts = New-Object System.Collections.Generic.List[System.Drawing.PointF]
            # trapezoid: flat top, short sloped sides (about 2 MHz, less on very narrow channels)
            $skirt = [math]::Min(2.0, $half * 0.2)
            $yTop = $bottom - $frac * $ph
            foreach ($pt in @(@(($cf - $half), $bottom), @(($cf - $half + $skirt), $yTop), @(($cf + $half - $skirt), $yTop), @(($cf + $half), $bottom))) {
                $xx = $ml + (($pt[0] - $fmin) / $frng) * $pw
                $pts.Add([System.Drawing.PointF]::new([single]$xx, [single]$pt[1]))
            }
            $arr = $pts.ToArray()
            $isOld = ([int]$ap.AgeSec -gt 0 -and -not $isSel)   # not heard in the latest scan: drawn faint
            $fillA = $(if ($isSel) { 150 } elseif ($isDim) { 15 } elseif ($isOld) { 22 } elseif ($isConn) { 110 } else { 55 })
            $lineA = $(if ($isDim) { 70 } elseif ($isOld) { 110 } else { 235 })
            $lineW = $(if ($isSel) { 2.5 } elseif ($isConn) { 3 } else { 1.5 })
            $g.FillPolygon((Get-SpecBrush $hex $fillA), $arr)
            if ($isSel) { $g.DrawPolygon((Get-SpecPen '#FFFFFF' 255 5), $arr) }   # white halo under the coloured outline
            $g.DrawPolygon((Get-SpecPen $hex $lineA $lineW), $arr)

            if ($hov) {
                $hx = $hov.X; $hy = $hov.Y
                if ($hx -ge $ml -and $hx -le ($ml + $pw) -and $hy -ge $top -and $hy -le $bottom) {
                    $hf = $fmin + (($hx - $ml) / $pw) * $frng
                    $dist = [math]::Abs($hf - $cf)
                    if ($dist -lt $half) {
                        $shape = $(if ($dist -le ($half - $skirt)) { 1.0 } else { ($half - $dist) / $skirt })
                        $yc = $bottom - $frac * $ph * $shape
                        if ($hy -ge $yc -and ($null -eq $tip -or $ap.Dbm -gt $tip.Dbm)) { $tip = $ap }
                    }
                }
            }
        }
        $g.ResetClip()

        # SSID labels (strongest first; skip any that would overlap an earlier label)
        $placed = New-Object System.Collections.Generic.List[System.Drawing.RectangleF]
        $labelOrder = @($bandAps | Sort-Object @{ Expression = { 2 * [int]($selB -ne '' -and $_.Bssid -eq $selB) + [int]($_.Bssid -eq $conn) }; Descending = $true }, @{ Expression = 'Dbm'; Descending = $true })
        foreach ($ap in $labelOrder) {
            $isConn = ($ap.Bssid -eq $conn)
            $isSel = ($selB -ne '' -and $ap.Bssid -eq $selB)
            $isDim = ($selB -ne '' -and -not $isSel)
            $dbm = [math]::Max($dbmFloor, [math]::Min($dbmCeil, [double]$ap.Dbm))
            $ytop = $bottom - (($dbm - $dbmFloor) / $span) * $ph
            $font = $(if ($isConn -or $isSel) { $fn.Bold } else { $fn.Small })
            $sz = $g.MeasureString($ap.Ssid, $font)
            $cf = $(if ($ap.Center) { [double]$ap.Center } else { [double]$ap.Freq })
            $xx = $ml + (($cf - $fmin) / $frng) * $pw
            $rx = $xx - $sz.Width / 2
            if ($rx -lt $ml) { $rx = $ml }
            if (($rx + $sz.Width) -gt ($ml + $pw)) { $rx = $ml + $pw - $sz.Width }
            $ry = $ytop - $sz.Height - 1
            if ($ry -lt ($y0 + 18 * $k)) { $ry = $y0 + 18 * $k }
            $rect = [System.Drawing.RectangleF]::new([single]$rx, [single]$ry, [single]$sz.Width, [single]$sz.Height)
            $hit = $false
            foreach ($pr in $placed) { if ($pr.IntersectsWith($rect)) { $hit = $true; break } }
            if ($hit) { continue }
            $placed.Add($rect)
            $g.DrawString($ap.Ssid, $font, $(if ($isDim) { $gd.Muted } else { $gd.Text }), [single]$rx, [single]$ry)
        }
    }

    $script:SpecTipAp = $tip   # remembered so a click can select this AP's table row

    # Hover readout for the AP under the cursor
    if ($tip -and $hov) {
        $wTxt = $(if ($tip.Width) { "$($tip.Width) MHz wide" } else { 'width n/a' })
        $lines = @($tip.Ssid, "BSSID  $($tip.Bssid)", ("Ch {0}  ·  {1}  ·  {2}" -f $tip.Channel, $tip.BandText, $wTxt), ("Signal {0} dBm  ({1}%)" -f $tip.Dbm, $tip.SignalPct))
        if ($null -ne $tip.Util) {
            $uTxt = "Utilization $($tip.Util)%"
            if ($null -ne $tip.Stations) { $uTxt += "  ·  $($tip.Stations) clients" }
            $lines += $uTxt
        }
        $extra = (@($tip.Radio, $tip.Auth) | Where-Object { $_ }) -join '  ·  '
        if ($extra) { $lines += $extra }
        $tw = 0.0; $th = 0.0
        foreach ($ln in $lines) { $sz = $g.MeasureString($ln, $fn.Body); $tw = [math]::Max($tw, $sz.Width); $th += $sz.Height }
        $bx = $hov.X + 14 * $k
        if (($bx + $tw + 14) -gt $w) { $bx = $hov.X - $tw - 22 * $k }
        $by = $hov.Y + 14 * $k
        if (($by + $th + 10) -gt $h) { $by = $h - $th - 10 }
        $g.FillRectangle($gd.TipBg, [single]$bx, [single]$by, [single]($tw + 12), [single]($th + 8))
        $g.DrawRectangle($gd.TipPen, [single]$bx, [single]$by, [single]($tw + 12), [single]($th + 8))
        $yy = $by + 4
        foreach ($ln in $lines) { $g.DrawString($ln, $fn.Body, $gd.Text, [single]($bx + 6), [single]$yy); $yy += $g.MeasureString($ln, $fn.Body).Height }
    }
}

# Signal / TX / RX cards use the thresholds from Settings; called on every poll and when a threshold changes.
function Update-ThresholdCards {
    $ui = $script:ui; $C = $script:C; $st = $script:Wlan
    if (-not $st -or -not $st.Connected) { return }
    $okSig = ($null -ne $st.EstDbm -and $st.EstDbm -ge $script:S.SignalThreshold)
    $sigSub = $(if ($okSig) { "$($st.SignalPct)%  ·  $(if ($st.DbmReal) { 'live' } else { 'est.' })  ·  OK (min $($script:S.SignalThreshold) dBm)" } else { "$($st.SignalPct)%  ·  $(if ($st.DbmReal) { 'live' } else { 'est.' })  ·  below $($script:S.SignalThreshold) dBm" })
    Set-Card $ui.CardSig "$($st.EstDbm) dBm" $sigSub $(if ($okSig) { $C.Good } else { $C.Bad })
    foreach ($pair in @(@($ui.CardTx, $st.TxMbps), @($ui.CardRx, $st.RxMbps))) {
        $v = $pair[1]
        if ($null -eq $v) { Set-Card $pair[0] '–' '' }
        else {
            $ok = ($v -ge $script:S.RateThreshold)
            Set-Card $pair[0] ('{0:0.#} Mbps' -f $v) $(if ($ok) { "OK (min $($script:S.RateThreshold) Mbps)" } else { "below $($script:S.RateThreshold) Mbps" }) $(if ($ok) { $C.Good } else { $C.Bad })
        }
    }
}

# Sample channel utilization / client count / RSSI of the CONNECTED AP every 5 s (runs from the WLAN timer
# while monitoring, whichever page is showing). Reads the driver's cached BSS list for just that BSSID,
# so it is cheap. The values only change when Windows refreshes its scan data; see the option on the
# Airtime page to request a fresh scan every 30 s.
function Update-Airtime {
    $now = [datetime]::Now
    $st = $script:Wlan
    # Sample right away after a roam instead of waiting for the next 5 s tick
    $roamed = ($st -and $st.Connected -and $script:AirLast -and ("$($st.Bssid)".ToLowerInvariant() -ne $script:AirLast.Bssid))
    if ($now -lt $script:AirNext -and -not $roamed) { return }
    $script:AirNext = $now.AddSeconds(5)
    if (-not $st -or -not $st.Connected -or -not $st.Bssid) {
        $script:AirStatus = 'Not connected to a Wi-Fi network.'
        if ($script:ui) { $script:ui.AirGraph.Invalidate() }
        return
    }
    $bssid = "$($st.Bssid)".ToLowerInvariant()
    if ($script:S.AirScan -and $now -ge $script:AirScanNext) {
        $script:AirScanNext = $now.AddSeconds(30)
        [void](Invoke-WlanScan)   # best effort; Windows may throttle it
    }
    $en = Get-BssEnrichment -OnlyBssid $bssid
    $inf = $en.Map[$bssid]
    if (-not $inf) {
        $script:AirStatus = $(if ($en.Error -and $en.Map.Count -eq 0) { "Could not read AP data from the driver ($($en.Error))." } else { 'The connected AP is not in the driver''s BSS list yet.' })
        if ($script:ui) { $script:ui.AirGraph.Invalidate() }
        return
    }
    $s = [pscustomobject]@{ T = $now; Bssid = $bssid; Ssid = $st.Ssid; Channel = $st.Channel; Util = $inf.Util; Stations = $inf.Stations; Rssi = $inf.Rssi }
    $script:AirHist.Add($s)
    $script:AirLast = $s
    $script:AirStatus = ''
    $cut = $now.AddMinutes(-31)
    while ($script:AirHist.Count -gt 0 -and $script:AirHist[0].T -lt $cut) { $script:AirHist.RemoveAt(0) }
    if ($script:Running -and $script:AirLog) {
        try { $script:AirLog.WriteLine((Join-Csv @($now, $st.Ssid, $bssid, $st.Band, $st.Channel, $inf.Util, $inf.Stations, $inf.Rssi))) }
        catch { Set-StatusText "Airtime log write failed: $($_.Exception.Message)" $true }
    }
    if ($script:ui) { $script:ui.AirGraph.Invalidate() }
}

$script:LogRows = 0
function Update-LogInfo {
    $ui = $script:ui
    if (-not $ui.LogInfo) { return }
    if ($script:WlanLog) {
        $ui.LogInfo.Text = "● Logging: $($script:LogRows) WLAN rows written`n$($script:WlanLogPath)`n$($script:PingLogPath)`n$($script:AirLogPath)"
        $ui.LogInfo.ForeColor = $script:C.Good
    } elseif ($script:S.LogEnabled) {
        $ui.LogInfo.Text = 'Logging is on but monitoring is stopped; press Start to begin writing.'
        $ui.LogInfo.ForeColor = $script:C.Warn
    } else {
        $ui.LogInfo.Text = 'Logging off. Tick the box above to write CSV files.'
        $ui.LogInfo.ForeColor = $script:C.Muted
    }
}

function Switch-Monitor {
    $ui = $script:ui; $C = $script:C
    if (-not $script:Running) {
        if ($script:S.LogEnabled) {
            try { Open-Logs } catch { Set-StatusText "Cannot open log: $($_.Exception.Message)" $true; return }
        }
        $script:Running = $true
        $ui.Start.Text = 'Stop'; $ui.Start.BackColor = $C.Bad
        $script:PingTimer.Start(); $script:WlanTimer.Start()
        Set-StatusText ("Monitoring since {0:HH:mm:ss} UTC{1}" -f [datetime]::UtcNow, $(if ($script:WlanLog) { "  ·  logging to $($script:WlanLogPath)" } else { '' }))
        $script:LogRows = 0
        $script:AirNext = [datetime]::MinValue
        Update-Wlan
        Export-Settings
        Update-LogInfo
    } else {
        $script:Running = $false
        $script:FrozenAt = [datetime]::Now   # freeze the graphs' time axis
        $script:WlanTimer.Stop(); $script:PingTimer.Stop()
        $ui.Graph.Invalidate(); $ui.AirGraph.Invalidate()
        Close-Logs
        Update-LogInfo
        $ui.Start.Text = 'Start'; $ui.Start.BackColor = $C.Accent
        Set-StatusText 'Stopped'
    }
}

# --------------------------------------------------------------------------------------
# Graph
# --------------------------------------------------------------------------------------
function Draw-Graph {
    param([System.Drawing.Graphics]$g, [int]$w, [int]$h)
    $C = $script:C; $cfg = $script:S; $gd = $script:Gdi; $fn = $script:Fonts
    $k = $g.DpiX / 96.0
    $g.SmoothingMode = 'AntiAlias'
    $g.TextRenderingHint = 'ClearTypeGridFit'
    $g.Clear($C.Bg)

    $showRssi = [bool]$cfg.ShowRssi
    $ml = [int](56 * $k); $mr = $(if ($showRssi) { [int](50 * $k) } else { [int](16 * $k) })
    $mt = [int](16 * $k); $mb = [int](28 * $k)
    $pw = $w - $ml - $mr; $ph = $h - $mt - $mb
    if ($pw -lt 80 -or $ph -lt 60) { return }

    # While stopped the time axis is frozen at the moment Stop was pressed, so the graph stays put
    $now = $(if (-not $script:Running -and $script:FrozenAt) { $script:FrozenAt } else { [datetime]::Now })
    $win = [double]($cfg.WindowMinutes * 60)
    $t0 = $now.AddSeconds(-$win)
    $xs = $pw / $win

    # Y scale
    $vmax = 20.0
    foreach ($t in $script:Targets) {
        foreach ($s in $t.Samples) { if ($s.T -ge $t0 -and $null -ne $s.Rtt -and $s.Rtt -gt $vmax) { $vmax = $s.Rtt } }
    }
    if ($cfg.LatencyThreshold -gt 0) { $vmax = [math]::Max($vmax, $cfg.LatencyThreshold * 1.15) }
    $ymax = (20, 50, 100, 200, 300, 500, 1000, 2000, 5000, 10000 | Where-Object { $_ -ge $vmax } | Select-Object -First 1)
    if (-not $ymax) { $ymax = [math]::Ceiling($vmax / 1000) * 1000 }

    # Grid + axes
    for ($i = 0; $i -le 4; $i++) {
        $y = $mt + $ph - ($ph * $i / 4.0)
        $g.DrawLine($gd.Grid, $ml, [single]$y, $ml + $pw, [single]$y)
        $lbl = '{0:0.#} ms' -f ($ymax * $i / 4.0)
        $sz = $g.MeasureString($lbl, $fn.Small)
        $g.DrawString($lbl, $fn.Small, $gd.Muted, [single]($ml - $sz.Width - 4), [single]($y - $sz.Height / 2))
        if ($showRssi) {
            $d = -100 + 70 * $i / 4.0
            $g.DrawString(('{0:0.#} dBm' -f $d), $fn.Small, $gd.Muted, [single]($ml + $pw + 4), [single]($y - $sz.Height / 2))
        }
    }
    for ($i = 0; $i -le 4; $i++) {
        $x = $ml + $pw * $i / 4.0
        $tm = $t0.AddSeconds($win * $i / 4.0)
        $lbl = $tm.ToUniversalTime().ToString('HH:mm:ss', $script:Inv) + 'Z'
        $sz = $g.MeasureString($lbl, $fn.Small)
        $g.DrawString($lbl, $fn.Small, $gd.Muted, [single]([math]::Min($w - $sz.Width, [math]::Max(0, $x - $sz.Width / 2))), [single]($mt + $ph + 6))
    }

    $hasData = $false
    foreach ($t in $script:Targets) { if ($t.Samples.Count -gt 0) { $hasData = $true; break } }
    if (-not $hasData -and $script:RssiHist.Count -eq 0) {
        $msg = $(if ($script:Running) { 'Waiting for data…' } else { 'Press Start to begin monitoring' })
        $sz = $g.MeasureString($msg, $fn.Big)
        $g.DrawString($msg, $fn.Big, $gd.Muted, [single]($ml + ($pw - $sz.Width) / 2), [single]($mt + ($ph - $sz.Height) / 2))
        return
    }

    $g.SetClip([System.Drawing.RectangleF]::new($ml, $mt, $pw, $ph))

    # Roam markers
    foreach ($rt in $script:RoamTimes) {
        if ($rt -lt $t0) { continue }
        $x = [single]($ml + ($rt - $t0).TotalSeconds * $xs)
        $g.DrawLine($gd.Roam, $x, $mt, $x, $mt + $ph)
    }

    # RSSI trace (right axis, -100..-30 dBm)
    if ($showRssi -and $script:RssiHist.Count -gt 1) {
        $seg = New-Object System.Collections.Generic.List[System.Drawing.PointF]
        $prevT = $null
        foreach ($r in $script:RssiHist) {
            if ($r.T -lt $t0) { continue }
            if ($null -ne $prevT -and ($r.T - $prevT).TotalSeconds -gt 5) {
                if ($seg.Count -gt 1) { $g.DrawLines($gd.Rssi, $seg.ToArray()) }
                $seg.Clear()
            }
            $yy = $mt + $ph - (($r.Dbm + 100) / 70.0) * $ph
            $seg.Add([System.Drawing.PointF]::new([single]($ml + ($r.T - $t0).TotalSeconds * $xs), [single]$yy))
            $prevT = $r.T
        }
        if ($seg.Count -gt 1) { $g.DrawLines($gd.Rssi, $seg.ToArray()) }
    }

    # Minimum signal threshold (right axis): dashed red line; the signal trace dipping below it is a problem
    if ($showRssi -and $cfg.SignalThreshold -ge -100 -and $cfg.SignalThreshold -le -30) {
        $gd.SigMin.DashStyle = [System.Drawing.Drawing2D.DashStyle]::Dash
        $y = [single]($mt + $ph - (($cfg.SignalThreshold + 100) / 70.0) * $ph)
        $g.DrawLine($gd.SigMin, $ml, $y, $ml + $pw, $y)
        $g.DrawString("min $($cfg.SignalThreshold) dBm", $fn.Small, $gd.Muted, [single]($ml + 6), [single]($y - 16))
    }

    # Latency threshold
    if ($cfg.LatencyThreshold -gt 0 -and $cfg.LatencyThreshold -le $ymax) {
        $y = [single]($mt + $ph - ($cfg.LatencyThreshold / $ymax) * $ph)
        $g.DrawLine($gd.Thresh, $ml, $y, $ml + $pw, $y)
    }

    # Targets
    $baseY = $mt + $ph
    # "Show only the selected target": name of the one to keep (nothing is filtered unless it matches a real target)
    $onlyName = $null
    try {
        if ($script:LiveSel -and $script:ui.ChkOnlySel.Checked) {
            foreach ($tx in $script:Targets) { if ($tx.Name -eq $script:LiveSel) { $onlyName = $script:LiveSel; break } }
        }
    } catch { $onlyName = $null }
    foreach ($t in $script:Targets) {
        if ($onlyName -and $t.Name -ne $onlyName) { continue }
        $seg = New-Object System.Collections.Generic.List[System.Drawing.PointF]
        $flush = {
            if ($seg.Count -gt 1) { $g.DrawLines($t.Pen, $seg.ToArray()) }
            elseif ($seg.Count -eq 1) { $g.FillEllipse($t.Brush, $seg[0].X - 2, $seg[0].Y - 2, 4, 4) }
            $seg.Clear()
        }
        foreach ($s in $t.Samples) {
            if ($s.T -lt $t0) { continue }
            $x = [single]($ml + ($s.T - $t0).TotalSeconds * $xs)
            if ($null -eq $s.Rtt) {
                & $flush
                $g.DrawLine($gd.Loss, $x, $mt, $x, $baseY)
                $g.FillPolygon($gd.LossB, @([System.Drawing.PointF]::new($x, $baseY - 7 * $k), [System.Drawing.PointF]::new($x - 4 * $k, $baseY), [System.Drawing.PointF]::new($x + 4 * $k, $baseY)))
            } else {
                $yy = [single]($baseY - ([math]::Min($s.Rtt, $ymax) / $ymax) * $ph)
                $seg.Add([System.Drawing.PointF]::new($x, $yy))
            }
        }
        & $flush
    }

    # Highlight pass (separate from the normal drawing above, and it can never stop it): dim everything,
    # then redraw only the selected target thick and on top.
    try {
        $hlTarget = $null
        if ($script:LiveSel) { foreach ($tx in $script:Targets) { if ($tx.Name -eq $script:LiveSel) { $hlTarget = $tx; break } } }
        if ($hlTarget -and -not $onlyName) {
            $dimBrush = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(165, $C.Bg))
            $g.FillRectangle($dimBrush, [single]$ml, [single]$mt, [single]$pw, [single]$ph)
            $dimBrush.Dispose()
            $hlPen = New-Object System.Drawing.Pen($hlTarget.Color, [single](3.5 * $k))
            $hlPen.LineJoin = 'Round'
            $hlSeg = New-Object System.Collections.Generic.List[System.Drawing.PointF]
            foreach ($hs in $hlTarget.Samples) {
                if ($hs.T -lt $t0) { continue }
                $hx2 = [single]($ml + ($hs.T - $t0).TotalSeconds * $xs)
                if ($null -eq $hs.Rtt) {
                    if ($hlSeg.Count -gt 1) { $g.DrawLines($hlPen, $hlSeg.ToArray()) }
                    elseif ($hlSeg.Count -eq 1) { $g.FillEllipse($hlTarget.Brush, $hlSeg[0].X - 3, $hlSeg[0].Y - 3, 6, 6) }
                    $hlSeg.Clear()
                    $g.DrawLine($gd.Loss, $hx2, $mt, $hx2, $baseY)
                    $g.FillPolygon($gd.LossB, @([System.Drawing.PointF]::new($hx2, $baseY - 7 * $k), [System.Drawing.PointF]::new($hx2 - 4 * $k, $baseY), [System.Drawing.PointF]::new($hx2 + 4 * $k, $baseY)))
                } else {
                    $hy2 = [single]($baseY - ([math]::Min($hs.Rtt, $ymax) / $ymax) * $ph)
                    $hlSeg.Add([System.Drawing.PointF]::new($hx2, $hy2))
                }
            }
            if ($hlSeg.Count -gt 1) { $g.DrawLines($hlPen, $hlSeg.ToArray()) }
            elseif ($hlSeg.Count -eq 1) { $g.FillEllipse($hlTarget.Brush, $hlSeg[0].X - 3, $hlSeg[0].Y - 3, 6, 6) }
            $hlPen.Dispose()
        }
    } catch { }
    $g.ResetClip()

    # Legend
    $lx = $ml + 8 * $k; $ly = $mt + 6 * $k
    $items = New-Object System.Collections.Generic.List[object]
    foreach ($t in $script:Targets) { if ($t.Enabled) { $items.Add(@($t.Name, $t.Brush)) } }
    if ($script:RoamTimes.Count -gt 0) { $items.Add(@('Roam', $gd.RoamB)) }
    if ($showRssi) { $items.Add(@('Signal (right axis)', $gd.Muted)) }
    $items.Add(@('Lost ping', $gd.LossB))
    foreach ($it in $items) {
        $sz = $g.MeasureString($it[0], $fn.Small)
        if ($lx + 16 * $k + $sz.Width -gt $ml + $pw) { $lx = $ml + 8 * $k; $ly += 16 * $k }
        $g.FillRectangle($it[1], [single]$lx, [single]($ly + 4 * $k), [single](9 * $k), [single](9 * $k))
        $g.DrawString($it[0], $fn.Small, $gd.Text, [single]($lx + 13 * $k), [single]$ly)
        $lx += 13 * $k + $sz.Width + 12 * $k
    }

    # Hover readout
    if ($null -ne $script:HoverX -and $script:HoverX -ge $ml -and $script:HoverX -le ($ml + $pw)) {
        $hx = [single]$script:HoverX
        $g.DrawLine($gd.Hover, $hx, $mt, $hx, $mt + $ph)
        $at = $t0.AddSeconds(($hx - $ml) / $xs)
        $lines = New-Object System.Collections.Generic.List[object]
        $lines.Add(@(($at.ToUniversalTime().ToString('HH:mm:ss', $script:Inv) + ' UTC'), $gd.Text))
        $tol = [math]::Max(2.0, $cfg.PingIntervalMs * 1.5 / 1000.0)
        foreach ($t in $script:Targets) {
            $best = $null; $bd = [double]::MaxValue
            foreach ($s in $t.Samples) {
                $d = [math]::Abs(($s.T - $at).TotalSeconds)
                if ($d -lt $bd) { $bd = $d; $best = $s }
            }
            if ($best -and $bd -le $tol) {
                $txt = $(if ($null -ne $best.Rtt) { '{0}: {1:0.#} ms' -f $t.Name, $best.Rtt } else { '{0}: {1}' -f $t.Name, $best.Status })
                $lines.Add(@($txt, $t.Brush))
            }
        }
        if ($showRssi) {
            $bestR = $null; $bd = [double]::MaxValue
            foreach ($r in $script:RssiHist) { $d = [math]::Abs(($r.T - $at).TotalSeconds); if ($d -lt $bd) { $bd = $d; $bestR = $r } }
            if ($bestR -and $bd -le 3) { $lines.Add(@("Signal: ~$($bestR.Dbm) dBm", $gd.Muted)) }
        }
        $tw = 0; $th = 0
        foreach ($l in $lines) { $sz = $g.MeasureString($l[0], $fn.Body); $tw = [math]::Max($tw, $sz.Width); $th += $sz.Height }
        $bx = $hx + 12 * $k; if ($bx + $tw + 12 -gt $w) { $bx = $hx - $tw - 20 * $k }
        $by = $mt + 24 * $k
        $g.FillRectangle($gd.TipBg, [single]$bx, [single]$by, [single]($tw + 12), [single]($th + 8))
        $g.DrawRectangle($gd.TipPen, [single]$bx, [single]$by, [single]($tw + 12), [single]($th + 8))
        $yy = $by + 4
        foreach ($l in $lines) { $g.DrawString($l[0], $fn.Body, $l[1], [single]($bx + 6), [single]$yy); $yy += $g.MeasureString($l[0], $fn.Body).Height }
    }
}

# --------------------------------------------------------------------------------------
# Airtime graph: channel utilization (left, %) and client count (right) of the connected AP
# --------------------------------------------------------------------------------------
function Draw-Airtime {
    param([System.Drawing.Graphics]$g, [int]$w, [int]$h)
    $C = $script:C; $cfg = $script:S; $gd = $script:Gdi; $fn = $script:Fonts
    $k = $g.DpiX / 96.0
    $g.SmoothingMode = 'AntiAlias'
    $g.TextRenderingHint = 'ClearTypeGridFit'
    $g.Clear($C.Bg)

    $ml = [int](52 * $k); $mr = [int](52 * $k)
    $mt = [int](48 * $k); $mb = [int](28 * $k)
    $pw = $w - $ml - $mr; $ph = $h - $mt - $mb
    if ($pw -lt 80 -or $ph -lt 60) { return }

    $now = $(if (-not $script:Running -and $script:FrozenAt) { $script:FrozenAt } else { [datetime]::Now })
    $win = [double]($cfg.WindowMinutes * 60)
    $t0 = $now.AddSeconds(-$win)
    $xs = $pw / $win

    # Clients axis: smallest "nice" maximum that fits the data in the window
    $cmax = 5
    $anyUtil = $false; $anySta = $false; $inWin = 0
    foreach ($r in $script:AirHist) {
        if ($r.T -lt $t0) { continue }
        $inWin++
        if ($null -ne $r.Util) { $anyUtil = $true }
        if ($null -ne $r.Stations) { $anySta = $true; if ($r.Stations -gt $cmax) { $cmax = $r.Stations } }
    }
    $cmax = (5, 10, 20, 50, 100, 200, 500, 1000, 5000 | Where-Object { $_ -ge $cmax } | Select-Object -First 1)
    if (-not $cmax) { $cmax = 5000 }

    # Grid and axis labels
    for ($i = 0; $i -le 4; $i++) {
        $y = $mt + $ph - ($ph * $i / 4.0)
        $g.DrawLine($gd.Grid, $ml, [single]$y, $ml + $pw, [single]$y)
        $lbl = '{0}%' -f (25 * $i)
        $sz = $g.MeasureString($lbl, $fn.Small)
        $g.DrawString($lbl, $fn.Small, $gd.Muted, [single]($ml - $sz.Width - 4), [single]($y - $sz.Height / 2))
        $g.DrawString(('{0:0.#}' -f ($cmax * $i / 4.0)), $fn.Small, $gd.Muted, [single]($ml + $pw + 4), [single]($y - $sz.Height / 2))
    }
    for ($i = 0; $i -le 4; $i++) {
        $x = $ml + $pw * $i / 4.0
        $lbl = $t0.AddSeconds($win * $i / 4.0).ToUniversalTime().ToString('HH:mm:ss', $script:Inv) + 'Z'
        $sz = $g.MeasureString($lbl, $fn.Small)
        $g.DrawString($lbl, $fn.Small, $gd.Muted, [single]([math]::Min($w - $sz.Width, [math]::Max(0, $x - $sz.Width / 2))), [single]($mt + $ph + 6))
    }

    # Header: which AP, and the latest values
    $last = $script:AirLast
    if ($last) {
        $apTxt = '{0}  ·  {1}  ·  Ch {2}' -f $last.Ssid, $last.Bssid, $last.Channel
        $g.DrawString($apTxt, $fn.Bold, $gd.Text, [single](4 * $k), [single](2 * $k))
        $uTxt = $(if ($null -ne $last.Util) { "Channel utilization $($last.Util)%" } else { 'Channel utilization: not advertised' })
        $cTxt = $(if ($null -ne $last.Stations) { "Clients $($last.Stations)" } else { 'Clients: not advertised' })
        $age = [int]($now - $last.T).TotalSeconds
        $lx = 4 * $k; $ly = 24 * $k
        $g.FillRectangle($gd.WarnB, [single]$lx, [single]($ly + 4 * $k), [single](9 * $k), [single](9 * $k))
        $g.DrawString("$uTxt (left axis)", $fn.Small, $gd.Text, [single]($lx + 13 * $k), [single]$ly)
        $lx += 13 * $k + $g.MeasureString("$uTxt (left axis)", $fn.Small).Width + 16 * $k
        $g.FillRectangle($gd.AccentB, [single]$lx, [single]($ly + 4 * $k), [single](9 * $k), [single](9 * $k))
        $g.DrawString("$cTxt (right axis)", $fn.Small, $gd.Text, [single]($lx + 13 * $k), [single]$ly)
        $lx += 13 * $k + $g.MeasureString("$cTxt (right axis)", $fn.Small).Width + 16 * $k
        $g.DrawString("updated ${age}s ago", $fn.Small, $gd.Muted, [single]$lx, [single]$ly)
    }

    # Empty / error states
    $msg = ''
    if ($inWin -eq 0) {
        if ($script:AirStatus) { $msg = $script:AirStatus }
        elseif ($script:Running) { $msg = 'Waiting for data…' }
        else { $msg = 'Press Start to begin monitoring' }
    } elseif (-not $anyUtil -and -not $anySta) {
        $msg = 'The connected AP does not advertise channel utilization or client count.'
    }
    if ($msg) {
        $sz = $g.MeasureString($msg, $fn.Big)
        $g.DrawString($msg, $fn.Big, $gd.Muted, [single]([math]::Max(0, $ml + ($pw - $sz.Width) / 2)), [single]($mt + ($ph - $sz.Height) / 2))
        if ($inWin -eq 0) { return }
    }

    $g.SetClip([System.Drawing.RectangleF]::new($ml, $mt, $pw, $ph))

    # Mark where the connected BSSID changed (roam)
    $prevB = $null
    foreach ($r in $script:AirHist) {
        if ($r.T -lt $t0) { continue }
        if ($null -ne $prevB -and $r.Bssid -ne $prevB) {
            $x = [single]($ml + ($r.T - $t0).TotalSeconds * $xs)
            $g.DrawLine($gd.Roam, $x, $mt, $x, $mt + $ph)
        }
        $prevB = $r.Bssid
    }

    # One line per series; a gap of more than 20 s (or a missing value) breaks the line
    foreach ($series in @(@('Util', 100.0, $gd.AirUtil, $gd.WarnB), @('Stations', [double]$cmax, $gd.AirSta, $gd.AccentB))) {
        $prop = $series[0]; $smax = $series[1]; $pen = $series[2]; $brush = $series[3]
        $seg = New-Object System.Collections.Generic.List[System.Drawing.PointF]
        $prevT = $null
        foreach ($r in $script:AirHist) {
            if ($r.T -lt $t0) { continue }
            $v = $r.$prop
            if ($null -eq $v -or ($null -ne $prevT -and ($r.T - $prevT).TotalSeconds -gt 20)) {
                if ($seg.Count -gt 1) { $g.DrawLines($pen, $seg.ToArray()) }
                elseif ($seg.Count -eq 1) { $g.FillEllipse($brush, $seg[0].X - 2, $seg[0].Y - 2, 4, 4) }
                $seg.Clear()
                if ($null -eq $v) { $prevT = $null; continue }
            }
            $px = [single]($ml + ($r.T - $t0).TotalSeconds * $xs)
            $py = [single]($mt + $ph - ([math]::Min([double]$v, $smax) / $smax) * $ph)
            $seg.Add([System.Drawing.PointF]::new($px, $py))
            $prevT = $r.T
        }
        if ($seg.Count -gt 1) { $g.DrawLines($pen, $seg.ToArray()) }
        elseif ($seg.Count -eq 1) { $g.FillEllipse($brush, $seg[0].X - 2, $seg[0].Y - 2, 4, 4) }
    }
    $g.ResetClip()

    # Hover readout: nearest sample to the mouse
    if ($null -ne $script:AirHoverX -and $script:AirHoverX -ge $ml -and $script:AirHoverX -le ($ml + $pw)) {
        $hx = [single]$script:AirHoverX
        $g.DrawLine($gd.Hover, $hx, $mt, $hx, $mt + $ph)
        $at = $t0.AddSeconds(($hx - $ml) / $xs)
        $best = $null; $bd = [double]::MaxValue
        foreach ($r in $script:AirHist) { $d = [math]::Abs(($r.T - $at).TotalSeconds); if ($d -lt $bd) { $bd = $d; $best = $r } }
        $lines = New-Object System.Collections.Generic.List[string]
        $lines.Add(($at.ToUniversalTime().ToString('HH:mm:ss', $script:Inv) + ' UTC'))
        if ($best -and $bd -le 10) {
            $lines.Add($(if ($null -ne $best.Util) { "Channel utilization: $($best.Util)%" } else { 'Channel utilization: –' }))
            $lines.Add($(if ($null -ne $best.Stations) { "Clients: $($best.Stations)" } else { 'Clients: –' }))
            if ($null -ne $best.Rssi) { $lines.Add("Signal: $($best.Rssi) dBm") }
            $lines.Add("$($best.Ssid)  ·  $($best.Bssid)  ·  Ch $($best.Channel)")
        }
        $tw = 0.0; $th = 0.0
        foreach ($ln in $lines) { $sz = $g.MeasureString($ln, $fn.Body); $tw = [math]::Max($tw, $sz.Width); $th += $sz.Height }
        $bx = $hx + 12 * $k; if (($bx + $tw + 12) -gt $w) { $bx = $hx - $tw - 20 * $k }
        $by = $mt + 8 * $k
        $g.FillRectangle($gd.TipBg, [single]$bx, [single]$by, [single]($tw + 12), [single]($th + 8))
        $g.DrawRectangle($gd.TipPen, [single]$bx, [single]$by, [single]($tw + 12), [single]($th + 8))
        $yy = $by + 4
        foreach ($ln in $lines) { $g.DrawString($ln, $fn.Body, $gd.Text, [single]($bx + 6), [single]$yy); $yy += $g.MeasureString($ln, $fn.Body).Height }
    }
}

# --------------------------------------------------------------------------------------
# Headless mode (-Headless): same monitoring and logging, no window
# --------------------------------------------------------------------------------------
function Update-WlanHeadless {
    param([string]$IfName)
    $now = [datetime]::Now
    # Get-WlanInterfaces returns a List; do not wrap it in @() (that nests the list)
    try { $ifs = Get-WlanInterfaces } catch { Set-StatusText "netsh failed: $($_.Exception.Message)" $true; return }
    $h = $null
    if ($ifs.Count -gt 0) {
        if ($IfName) { $h = $ifs | Where-Object { (Get-Field $_ @('Name')) -eq $IfName } | Select-Object -First 1 }
        if (-not $h) { $h = $ifs[0] }
    }
    if (-not $h) { $script:Wlan = $null; return }
    $st = ConvertTo-WlanState $h
    Set-LiveSignal $st
    $script:Wlan = $st
    $script:CurrentGuid = $st.Guid.Trim('{', '}')
    if (Sync-DnsTargets) { Set-StatusText ("Ping targets: " + ((@($script:Targets | Where-Object { $_.Enabled } | ForEach-Object { "$($_.Name)" })) -join ', ')) }

    if ($st.Connected -and $st.Bssid) {
        if ($script:LastBssid -and ($script:LastBssid -ine $st.Bssid)) {
            Set-StatusText "Roam: $($script:LastBssid) -> $($st.Bssid)  (Ch $($st.Channel))"
        }
        $script:LastBssid = $st.Bssid
    }
    if ($script:WlanLog) {
        try {
            $script:WlanLog.WriteLine((Join-Csv @($now, $st.Name, $st.Description, $st.Guid, $st.Mac, $st.State, $st.Ssid, $st.Bssid, $st.NetworkType, $st.RadioType, $st.Auth, $st.Cipher, $st.Mode, $st.Band, $st.Channel, $st.RxMbps, $st.TxMbps, $st.SignalPct, $st.EstDbm, $(if ($st.DbmReal) { 'measured' } else { 'estimated' }), $st.Profile)))
            $script:LogRows++
        } catch { Set-StatusText "Log write failed: $($_.Exception.Message)" $true }
    }
    try { Update-Airtime } catch { Set-StatusText "Airtime error: $($_.Exception.Message)" $true }
}

function Start-Headless {
    param([int]$Minutes, [string]$Folder, [string]$IfName)
    $script:ui = $null
    $script:S = Import-Settings
    if ($Folder) { $script:S.LogFolder = $Folder }
    foreach ($t in $script:S.Targets) { [void](Add-PingTarget -Name $t.Name -HostName $t.Host) }
    for ($i = 0; $i -lt $script:S.Targets.Count -and $i -lt $script:Targets.Count; $i++) { $script:Targets[$i].Enabled = [bool]$script:S.Targets[$i].Enabled }

    try { Open-Logs } catch { Write-Error "Cannot open log files in '$($script:S.LogFolder)': $($_.Exception.Message)"; return }
    $script:Running = $true
    $script:LogRows = 0
    $started = [datetime]::Now
    $end = $(if ($Minutes -gt 0) { $started.AddMinutes($Minutes) } else { [datetime]::MaxValue })
    # Read the adapter once up front so the automatic DNS targets exist before we print the target list
    try { Update-WlanHeadless -IfName $IfName } catch { Set-StatusText "WLAN update error: $($_.Exception.Message)" $true }
    Write-Host "WLANMon $($script:AppVersion) running headless. Press Ctrl+C to stop$(if ($Minutes -gt 0) { " (or wait $Minutes min)" })."
    Write-Host "  WLAN log:    $($script:WlanLogPath)"
    Write-Host "  Ping log:    $($script:PingLogPath)"
    Write-Host "  Airtime log: $($script:AirLogPath)"
    Write-Host "  Targets:     $((@($script:Targets | Where-Object { $_.Enabled } | ForEach-Object { $_.Name })) -join ', ')"

    $nextWlan = [datetime]::Now.AddSeconds(1)
    $nextSummary = $started.AddSeconds(60)
    try {
        while ([datetime]::Now -lt $end) {
            $now = [datetime]::Now
            try { Invoke-PingTick } catch { Set-StatusText "Ping error: $($_.Exception.Message)" $true }
            if ($now -ge $nextWlan) {
                $nextWlan = $now.AddSeconds(1)
                try { Update-WlanHeadless -IfName $IfName } catch { Set-StatusText "WLAN update error: $($_.Exception.Message) (line $($_.InvocationInfo.ScriptLineNumber))" $true }
            }
            if ($now -ge $nextSummary) {
                $nextSummary = $now.AddSeconds(60)
                $parts = foreach ($t in $script:Targets) {
                    if (-not $t.Enabled) { continue }
                    $s = Get-TargetStats $t $now.AddMinutes(-1)
                    $avg = $(if ($null -ne $s.Avg) { '{0:0.#} ms' -f $s.Avg } else { '-' })
                    '{0} {1}, {2:0.#}% loss' -f $t.Name, $avg, $(if ($null -ne $s.LossPc) { $s.LossPc } else { 0 })
                }
                $air = $(if ($script:AirLast) { "  |  airtime: util $(if ($null -ne $script:AirLast.Util) { "$($script:AirLast.Util)%" } else { '-' }), clients $(if ($null -ne $script:AirLast.Stations) { $script:AirLast.Stations } else { '-' })" } else { '' })
                Set-StatusText ("last 1 min: " + ($parts -join '  |  ') + $air + "  |  $($script:LogRows) WLAN rows")
            }
            Start-Sleep -Milliseconds 250
        }
    } finally {
        $script:Running = $false
        Close-Logs
        foreach ($t in $script:Targets.ToArray()) { Remove-TargetObject $t }
        Write-Host "Stopped after $([int]([datetime]::Now - $started).TotalMinutes) min; logs closed."
    }
}

# --------------------------------------------------------------------------------------
# Go
# --------------------------------------------------------------------------------------
if ($Headless) {
    Start-Headless -Minutes $Minutes -Folder $LogFolder -IfName $Interface
    return
}
Build-UI
$prevCtrlC = $null
try { $prevCtrlC = [Console]::TreatControlCAsInput; [Console]::TreatControlCAsInput = $true } catch { }
try {
    [void]$script:ui.Form.ShowDialog()
} finally {
    try { if ($null -ne $prevCtrlC) { [Console]::TreatControlCAsInput = $prevCtrlC } } catch { }
}
