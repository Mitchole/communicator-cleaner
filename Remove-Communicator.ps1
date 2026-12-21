#Requires -Version 5.1
<#
.SYNOPSIS
    Fully removes Communicator so it can be reinstalled cleanly.

.DESCRIPTION
    1. Closes Communicator if it is running.
    2. Runs the official Communicator uninstaller (if Communicator is installed).
    3. Scans the machine and every user profile for what the uninstaller leaves behind:
         - profile data (contacts, chat history, call/SMS databases, logs, caches)
         - shortcuts and leftover program folders
         - registry settings and saved logins
         - link handlers (tel:, sip:, callto:, glocom:, commsware:) and app registration
         - the "Communicator Fax" printer, its port, print monitor, DLL and driver
         - Windows Firewall rules for Communicator.exe
         - Windows usage traces (permission prompts, tray icon, app history)
    4. Shows what it found, grouped by category, and asks before removing each category.

NOTE: Does not clean  Communicator NEXT

.PARAMETER Force
    Remove every category without asking.

.PARAMETER DryRun
    Only scan and report. Nothing is closed, uninstalled or removed.
    Can run without admin rights (then only the current user is scanned).

.PARAMETER SkipUninstaller
    Do not run the official uninstaller; only clean up leftovers.

.PARAMETER SilentUninstall
    Pass /S to the official uninstaller (experimental - not yet verified).

.PARAMETER CurrentUserOnly
    Only clean the profile of the user running the script.

.PARAMETER LogDir
    Folder for the log file. Default: %ProgramData%\CommunicatorCleaner\Logs

.EXAMPLE
    .\Remove-Communicator.ps1
    Uninstall, scan, and ask per category.

.EXAMPLE
    .\Remove-Communicator.ps1 -DryRun
    Show what would be removed without changing anything.

.EXAMPLE
    .\Remove-Communicator.ps1 -Force
    Uninstall and remove everything without prompts.
#>
[CmdletBinding()]
param(
    [switch] $Force,
    [switch] $DryRun,
    [switch] $SkipUninstaller,
    [switch] $SilentUninstall,
    [switch] $CurrentUserOnly,
    [string] $LogDir = (Join-Path $env:ProgramData 'CommunicatorCleaner\Logs'),
    [Parameter(DontShow)] [switch] $Relaunched
)

# ============================================================================
#  Environment checks: 64-bit process and admin rights
# ============================================================================

$ScriptArgs = $PSBoundParameters

function Get-RelaunchArgs {
    $a = @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', "`"$PSCommandPath`"")
    foreach ($k in $ScriptArgs.Keys) {
        if ($k -eq 'Relaunched') { continue }
        $v = $ScriptArgs[$k]
        if ($v -is [System.Management.Automation.SwitchParameter]) { if ($v.IsPresent) { $a += "-$k" } }
        else { $a += "-$k"; $a += "`"$v`"" }
    }
    return $a + '-Relaunched'
}

# A 32-bit PowerShell would see redirected System32 and registry paths.
if ([Environment]::Is64BitOperatingSystem -and -not [Environment]::Is64BitProcess) {
    $ps64 = Join-Path $env:windir 'sysnative\WindowsPowerShell\v1.0\powershell.exe'
    & $ps64 @(Get-RelaunchArgs)
    exit $LASTEXITCODE
}

$isAdmin = ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole(
    [Security.Principal.WindowsBuiltInRole]::Administrator)

if (-not $isAdmin -and -not $DryRun) {
    Write-Host 'Administrator rights are needed. Relaunching elevated...' -ForegroundColor Yellow
    try {
        Start-Process -FilePath (Get-Process -Id $PID).Path -Verb RunAs -ArgumentList (Get-RelaunchArgs) | Out-Null
    } catch {
        Write-Host "Elevation was cancelled or failed: $($_.Exception.Message)" -ForegroundColor Red
        exit 1
    }
    exit 0
}

$currentSid = [Security.Principal.WindowsIdentity]::GetCurrent().User.Value

# Matches the Communicator install folder executables, but not "Communicator Next".
$ExeRx = '\\Communicator\\Communicator\.exe'

# ============================================================================
#  Output helpers (plain ASCII only - safe for cmd.exe consoles)
# ============================================================================

function Write-Section([string]$Text) {
    Write-Host ''
    Write-Host ('=' * 72) -ForegroundColor DarkCyan
    Write-Host " $Text" -ForegroundColor Cyan
    Write-Host ('=' * 72) -ForegroundColor DarkCyan
}
function Write-Info([string]$Text) { Write-Host "  $Text" }
function Write-Ok([string]$Text)   { Write-Host "  [OK]   $Text" -ForegroundColor Green }
function Write-Wrn([string]$Text)  { Write-Host "  [WARN] $Text" -ForegroundColor Yellow }
function Write-Bad([string]$Text)  { Write-Host "  [FAIL] $Text" -ForegroundColor Red }

function Confirm-Yes([string]$Question) {
    if ($Force) { return $true }
    while ($true) {
        $a = Read-Host "  $Question [y/N]"
        if ($a -match '^\s*(y|yes)\s*$') { return $true }
        if ($a -match '^\s*(n|no)?\s*$') { return $false }
    }
}

# ============================================================================
#  Registry helpers (.NET, always the 64-bit view; paths like HKLM\... / HKU\...)
# ============================================================================

function Open-RegKey([string]$Path, [bool]$Writable = $false) {
    $i = $Path.IndexOf('\')
    if ($i -lt 0) { return $null }
    $hive = switch ($Path.Substring(0, $i)) {
        'HKLM'  { [Microsoft.Win32.RegistryHive]::LocalMachine }
        'HKU'   { [Microsoft.Win32.RegistryHive]::Users }
        default { throw "Unsupported registry hive in '$Path'" }
    }
    $base = [Microsoft.Win32.RegistryKey]::OpenBaseKey($hive, [Microsoft.Win32.RegistryView]::Registry64)
    try { return $base.OpenSubKey($Path.Substring($i + 1), $Writable) } catch { return $null }
}

function Test-RegKey([string]$Path) {
    $k = Open-RegKey $Path
    if ($k) { $k.Close(); return $true }
    return $false
}

function Get-RegValue([string]$Path, [string]$Name) {
    $k = Open-RegKey $Path
    if (-not $k) { return $null }
    try { return $k.GetValue($Name, $null, [Microsoft.Win32.RegistryValueOptions]::DoNotExpandEnvironmentNames) }
    finally { $k.Close() }
}

function Get-RegValueNames([string]$Path) {
    $k = Open-RegKey $Path
    if (-not $k) { return @() }
    try { return $k.GetValueNames() } finally { $k.Close() }
}

function Get-RegSubKeyNames([string]$Path) {
    $k = Open-RegKey $Path
    if (-not $k) { return @() }
    try { return $k.GetSubKeyNames() } finally { $k.Close() }
}

function Test-RegValue([string]$Path, [string]$Name) {
    return (@(Get-RegValueNames $Path) -contains $Name)
}

function Remove-RegKey([string]$Path) {
    $i = $Path.LastIndexOf('\')
    $parent = Open-RegKey $Path.Substring(0, $i) $true
    if (-not $parent) { return }
    try { $parent.DeleteSubKeyTree($Path.Substring($i + 1), $false) } finally { $parent.Close() }
}

function Remove-RegValue([string]$Path, [string]$Name) {
    $k = Open-RegKey $Path $true
    if (-not $k) { return }
    try { $k.DeleteValue($Name, $false) } finally { $k.Close() }
}

function Test-RegKeyEmpty([string]$Path) {
    $k = Open-RegKey $Path
    if (-not $k) { return $false }
    try { return ($k.SubKeyCount -eq 0 -and $k.ValueCount -eq 0) } finally { $k.Close() }
}

# ============================================================================
#  User profiles and registry hives
# ============================================================================

$script:MountedHives = New-Object System.Collections.Generic.List[string]

function Mount-Hive([string]$Name, [string]$File) {
    if (-not (Test-Path -LiteralPath $File)) { return $false }
    $null = & reg.exe load "HKU\$Name" "$File" 2>&1
    if ($LASTEXITCODE -eq 0) { $script:MountedHives.Add($Name); return $true }
    return $false
}

function Dismount-Hives {
    if ($script:MountedHives.Count -eq 0) { return }
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    foreach ($n in $script:MountedHives) {
        $null = & reg.exe unload "HKU\$n" 2>&1
        if ($LASTEXITCODE -ne 0) {
            Start-Sleep -Seconds 2; [GC]::Collect(); [GC]::WaitForPendingFinalizers()
            $null = & reg.exe unload "HKU\$n" 2>&1
        }
        if ($LASTEXITCODE -ne 0) { Write-Wrn "Could not unload registry hive HKU\$n (it is released at the next restart)." }
    }
    $script:MountedHives.Clear()
}

function Resolve-UserFolder($User, [string]$ValueName, [string]$Default) {
    $p = $null
    if ($User.Hive) {
        $p = Get-RegValue "$($User.Hive)\Software\Microsoft\Windows\CurrentVersion\Explorer\User Shell Folders" $ValueName
    }
    if ($p) {
        $p = [regex]::Replace($p, '%USERPROFILE%', $User.Path.Replace('$', '$$'), 'IgnoreCase')
        if ($User.Sid -eq $currentSid) { $p = [Environment]::ExpandEnvironmentVariables($p) }
        if ($p -match '%') { $p = $null }
    }
    if (-not $p) { $p = Join-Path $User.Path $Default }
    return $p
}

function Get-TargetUsers {
    $plist = 'HKLM\SOFTWARE\Microsoft\Windows NT\CurrentVersion\ProfileList'
    foreach ($sid in Get-RegSubKeyNames $plist) {
        if ($sid -notmatch '^S-1-(5-21|12-1)-[\d-]+$') { continue }   # local/domain and Entra ID users
        if (($CurrentUserOnly -or -not $isAdmin) -and $sid -ne $currentSid) { continue }
        $path = Get-RegValue "$plist\$sid" 'ProfileImagePath'
        if (-not $path) { continue }
        $path = [Environment]::ExpandEnvironmentVariables($path)
        if (-not (Test-Path -LiteralPath $path)) { continue }
        [pscustomobject]@{
            Sid = $sid; Name = (Split-Path $path -Leaf); Path = $path
            Hive = $null; Classes = $null; Docs = $null; Desktop = $null; ConfigPaths = @()
        }
    }
}

function Connect-UserHives($User) {
    if (Test-RegKey "HKU\$($User.Sid)") { $User.Hive = "HKU\$($User.Sid)" }
    elseif ($isAdmin -and (Mount-Hive "CommClean_$($User.Sid)" (Join-Path $User.Path 'NTUSER.DAT'))) {
        $User.Hive = "HKU\CommClean_$($User.Sid)"
    }
    if (Test-RegKey "HKU\$($User.Sid)_Classes") { $User.Classes = "HKU\$($User.Sid)_Classes" }
    elseif ($isAdmin -and (Mount-Hive "CommClean_$($User.Sid)_Classes" (Join-Path $User.Path 'AppData\Local\Microsoft\Windows\UsrClass.dat'))) {
        $User.Classes = "HKU\CommClean_$($User.Sid)_Classes"
    }
    if (-not $User.Hive) { Write-Wrn "Could not open the registry of user '$($User.Name)' - their registry items are skipped." }
    $User.Docs    = Resolve-UserFolder $User 'Personal' 'Documents'
    $User.Desktop = Resolve-UserFolder $User 'Desktop'  'Desktop'

    # Communicator can be told to keep its data elsewhere; read it before the uninstaller deletes the setting.
    if ($User.Hive) {
        $cfg = Get-RegValue "$($User.Hive)\Software\Bicom Systems\gloCOM" 'glocom_config_path'
        if ($cfg) { $User.ConfigPaths += ($cfg -replace '/', '\') }
    }
}

# ============================================================================
#  Findings
# ============================================================================

$Categories = [ordered]@{
    Program     = 'Leftover program files, shortcuts and uninstall entries'
    UserData    = 'User data: contacts, chat history, call/SMS databases, logs and caches'
    Settings    = 'Registry settings and saved logins'
    Integration = 'Link handlers and app registration (tel:, sip:, callto:, glocom:)'
    FaxPrinter  = 'Communicator Fax printer (printer, port, print monitor, DLL, driver)'
    Firewall    = 'Windows Firewall rules for Communicator.exe'
    Traces      = 'Windows usage traces (harmless: permission prompts, tray icon, app history)'
}

$Findings = New-Object System.Collections.Generic.List[object]

function Add-Finding([string]$Category, [string]$Kind, [string]$Target, [string]$Name, [string]$Detail) {
    foreach ($f in $Findings) {
        if ($f.Kind -eq $Kind -and $f.Target -eq $Target -and $f.Name -eq $Name) { return }
    }
    $Findings.Add([pscustomobject]@{
        Category = $Category; Kind = $Kind; Target = $Target; Name = $Name; Detail = $Detail; Result = $null
    })
}

function Test-SafeToDelete([string]$Path) {
    try { $full = [IO.Path]::GetFullPath($Path).TrimEnd('\') } catch { return $false }
    $protected = @("$env:SystemDrive\", $env:windir, $env:ProgramFiles, ${env:ProgramFiles(x86)}, $env:ProgramData,
                   "$env:SystemDrive\Users", $env:PUBLIC, "$env:PUBLIC\Desktop")
    foreach ($u in $users) {
        $protected += @($u.Path, $u.Docs, $u.Desktop, "$($u.Path)\AppData", "$($u.Path)\AppData\Local", "$($u.Path)\AppData\Roaming")
    }
    foreach ($p in $protected) {
        if (-not $p) { continue }
        try { if ($full -ieq [IO.Path]::GetFullPath($p).TrimEnd('\')) { return $false } } catch {}
    }
    return ($full.Split('\').Count -ge 3)
}

function Add-PathFinding([string]$Category, [string]$Path, [string]$Note) {
    if (-not $Path -or -not (Test-Path -LiteralPath $Path)) { return }
    if (-not (Test-SafeToDelete $Path)) { Write-Wrn "Not touching protected folder: $Path"; return }
    $detail = $Path
    if ((Get-Item -LiteralPath $Path -Force).PSIsContainer) {
        $files = @(Get-ChildItem -LiteralPath $Path -Recurse -Force -File -ErrorAction SilentlyContinue)
        $size  = ($files | Measure-Object -Property Length -Sum).Sum
        if (-not $size) { $size = 0 }
        $detail = '{0}  ({1} files, {2:N1} MB)' -f $Path, $files.Count, ($size / 1MB)
    }
    if ($Note) { $detail += "  - $Note" }
    Add-Finding $Category 'Path' $Path $null $detail
}

$script:WShell = $null
function Test-CommunicatorShortcut([string]$Lnk) {
    try {
        if (-not $script:WShell) { $script:WShell = New-Object -ComObject WScript.Shell }
        $t = $script:WShell.CreateShortcut($Lnk).TargetPath
    } catch { return $true }
    if (-not $t) { return $true }
    return ($t -match '\\Communicator\\[^\\]+\.exe$')
}

function Add-ShortcutFinding([string]$Lnk) {
    if ((Test-Path -LiteralPath $Lnk) -and (Test-CommunicatorShortcut $Lnk)) { Add-PathFinding 'Program' $Lnk }
}

function Test-CommunicatorProgramDir([string]$Dir) {
    if (-not (Test-Path -LiteralPath $Dir)) { return $false }
    foreach ($m in 'Communicator.exe', 'uninstall.exe', 'Uninstall\uninstall.xml', 'glocom3_fax.dll', 'installer\glocom.log') {
        if (Test-Path -LiteralPath (Join-Path $Dir $m)) { return $true }
    }
    return (@(Get-ChildItem -LiteralPath $Dir -Force -ErrorAction SilentlyContinue).Count -eq 0)
}

function Test-CommunicatorStartMenuDir([string]$Dir) {
    if (-not (Test-Path -LiteralPath $Dir)) { return $false }
    $items = @(Get-ChildItem -LiteralPath $Dir -Force -ErrorAction SilentlyContinue)
    if ($items.Count -eq 0) { return $true }
    return [bool]($items | Where-Object { $_.Name -in 'Communicator.lnk', 'Uninstall Communicator.lnk' })
}

function Add-ProtocolFinding([string]$ClassesRoot, [string]$Proto, [bool]$AppSpecific, [string]$Where) {
    $key = "$ClassesRoot\$Proto"
    if (-not (Test-RegKey $key)) { return }
    $cmd  = Get-RegValue "$key\shell\open\command" ''
    $ours = [bool]($cmd -and ($cmd -match $ExeRx))
    if ($AppSpecific) {
        if ($cmd -and -not $ours) { return }   # now handled by a different app - leave it
        Add-Finding 'Integration' 'RegKey' $key $null "${Where}: ${Proto}: link handler"
    } elseif ($ours) {
        Add-Finding 'Integration' 'Protocol' $key $null "${Where}: ${Proto}: link handler points to Communicator"
    }
}

# ============================================================================
#  Removal helpers
# ============================================================================

if (-not ('CommClean.Native' -as [type])) {
    Add-Type -Namespace CommClean -Name Native -MemberDefinition @'
[DllImport("winspool.drv", CharSet = CharSet.Unicode, SetLastError = true)]
public static extern bool DeleteMonitor(string pName, string pEnvironment, string pMonitorName);
[DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
public static extern bool MoveFileEx(string lpExistingFileName, string lpNewFileName, int dwFlags);
'@
}

function Invoke-WithSpoolerStopped([scriptblock]$Action) {
    $sp   = Get-Service -Name Spooler
    $deps = @($sp.DependentServices | Where-Object { $_.Status -eq 'Running' })
    Stop-Service -Name Spooler -Force -ErrorAction Stop
    try { & $Action }
    finally {
        Start-Service -Name Spooler -ErrorAction SilentlyContinue
        foreach ($d in $deps) { Start-Service -Name $d.Name -ErrorAction SilentlyContinue }
    }
}

function Remove-PrintMonitor([string]$Name) {
    if ([CommClean.Native]::DeleteMonitor($null, $null, $Name)) { return }
    # Fallback: remove its registration while the spooler is stopped.
    $key = "HKLM\SYSTEM\CurrentControlSet\Control\Print\Monitors\$Name"
    Invoke-WithSpoolerStopped { Remove-RegKey $key }
}

function Remove-SpoolerFile([string]$Path) {
    try {
        Invoke-WithSpoolerStopped { Remove-Item -LiteralPath $Path -Force -ErrorAction Stop }
        return 'Removed'
    } catch {
        # 4 = MOVEFILE_DELAY_UNTIL_REBOOT
        if ([CommClean.Native]::MoveFileEx($Path, $null, 4)) { return 'Removed at next restart' }
        throw
    }
}

function Remove-ProtocolHandler([string]$Key) {
    $icon = Get-RegValue "$Key\DefaultIcon" ''
    if ($icon -and $icon -match $ExeRx) { Remove-RegKey "$Key\DefaultIcon" }
    $cmd = Get-RegValue "$Key\shell\open\command" ''
    if ($cmd -and $cmd -match $ExeRx) { Remove-RegKey "$Key\shell\open\command" }
    foreach ($sub in "$Key\shell\open", "$Key\shell") {
        if ((Test-RegKey $sub) -and @(Get-RegSubKeyNames $sub).Count -eq 0) { Remove-RegKey $sub }
    }
    # A protocol key with no handler left is broken; removing it lets Windows fall back to other apps.
    if ((Test-RegKey $Key) -and @(Get-RegSubKeyNames $Key).Count -eq 0) { Remove-RegKey $Key }
}

function Test-FindingPresent($F) {
    switch ($F.Kind) {
        'Path'          { return (Test-Path -LiteralPath $F.Target) }
        'Dll'           { return (Test-Path -LiteralPath $F.Target) }
        'RegKey'        { return (Test-RegKey $F.Target) }
        'RegKeyIfEmpty' { return (Test-RegKeyEmpty $F.Target) }
        'RegValue'      { return (Test-RegValue $F.Target $F.Name) }
        'Protocol'      { $c = Get-RegValue "$($F.Target)\shell\open\command" ''; return [bool]($c -and $c -match $ExeRx) }
        'Firewall'      { return [bool](Get-NetFirewallRule -Name $F.Target -ErrorAction SilentlyContinue) }
        'Printer'       { return [bool](Get-Printer -Name $F.Target -ErrorAction SilentlyContinue) }
        'Port'          { return [bool](Get-PrinterPort -Name $F.Target -ErrorAction SilentlyContinue) }
        'Monitor'       { return (Test-RegKey "HKLM\SYSTEM\CurrentControlSet\Control\Print\Monitors\$($F.Target)") }
        'Driver'        { return [bool](Get-PrinterDriver -Name $F.Target -ErrorAction SilentlyContinue) }
    }
    return $false
}

function Invoke-Removal($F) {
    try {
        $result = 'Removed'
        switch ($F.Kind) {
            'Path'          { Remove-Item -LiteralPath $F.Target -Recurse -Force -ErrorAction Stop }
            'Dll'           { $result = Remove-SpoolerFile $F.Target }
            'RegKey'        { Remove-RegKey $F.Target }
            'RegKeyIfEmpty' { if (Test-RegKeyEmpty $F.Target) { Remove-RegKey $F.Target } }
            'RegValue'      { Remove-RegValue $F.Target $F.Name }
            'Protocol'      { Remove-ProtocolHandler $F.Target }
            'Firewall'      { Remove-NetFirewallRule -Name $F.Target -ErrorAction Stop }
            'Printer'       { Remove-Printer -Name $F.Target -ErrorAction Stop }
            'Port'          { Remove-PrinterPort -Name $F.Target -ErrorAction Stop }
            'Monitor'       { Remove-PrintMonitor $F.Target }
            'Driver'        {
                $users_ = @(Get-Printer -ErrorAction SilentlyContinue | Where-Object { $_.DriverName -eq $F.Target })
                if ($users_.Count -gt 0) { $result = 'Kept (now used by another printer)' }
                else { Remove-PrinterDriver -Name $F.Target -ErrorAction Stop }
            }
        }
        $F.Result = $result
    } catch {
        $F.Result = "FAILED: $($_.Exception.Message)"
    }
}

# ============================================================================
#  Official uninstaller
# ============================================================================

function Get-UninstallEntries {
    $roots = @('HKLM\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall',
               'HKLM\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall')
    foreach ($u in $users) { if ($u.Hive) { $roots += "$($u.Hive)\Software\Microsoft\Windows\CurrentVersion\Uninstall" } }
    foreach ($r in $roots) {
        foreach ($n in Get-RegSubKeyNames $r) {
            $k  = "$r\$n"
            $us = Get-RegValue $k 'UninstallString'
            if ((Get-RegValue $k 'DisplayName') -eq 'Communicator' -and $us -match '\\Communicator\\uninstall\.exe') {
                $exe = $null; $arg = ''
                if ($us -match '^\s*"([^"]+)"\s*(.*)$') { $exe = $Matches[1]; $arg = $Matches[2] }
                elseif ($us -match '^\s*(.+?\.exe)\s*(.*)$') { $exe = $Matches[1]; $arg = $Matches[2] }
                [pscustomobject]@{ Key = $k; Version = (Get-RegValue $k 'DisplayVersion'); Exe = $exe; Args = $arg }
            }
        }
    }
}

function Stop-CommunicatorProcesses {
    $procs = @(Get-Process -ErrorAction SilentlyContinue | Where-Object {
        $_.ProcessName -eq 'Communicator' -or ($_.Path -and $_.Path -match '\\Communicator\\[^\\]+\.exe$')
    })
    if ($procs.Count -eq 0) { Write-Info 'Communicator is not running.'; return }
    foreach ($p in $procs) {
        try { Stop-Process -Id $p.Id -Force -ErrorAction Stop; Write-Ok "Closed $($p.ProcessName) (PID $($p.Id))" }
        catch { Write-Wrn "Could not close $($p.ProcessName) (PID $($p.Id)): $($_.Exception.Message)" }
    }
    Start-Sleep -Seconds 2
}

function Invoke-OfficialUninstaller($Entry) {
    if (-not $Entry.Exe -or -not (Test-Path -LiteralPath $Entry.Exe)) {
        Write-Wrn "Uninstaller not found ($($Entry.Exe)). Its leftover entry is cleaned up below."
        return $true
    }
    $arg = $Entry.Args
    if ($SilentUninstall) { $arg = "$arg /S" }
    Write-Info "Running: `"$($Entry.Exe)`" $arg"
    Write-Info 'Complete the uninstaller window if one appears...'
    $p = Start-Process -FilePath $Entry.Exe -ArgumentList $arg -PassThru
    $p.WaitForExit()

    # Setup Factory hands over to a temporary copy of itself; wait for that as well.
    $deadline = (Get-Date).AddMinutes(30)
    while ((Get-Date) -lt $deadline) {
        $busy = @(Get-Process -ErrorAction SilentlyContinue | Where-Object {
            $_.ProcessName -eq 'irsetup' -or ($_.ProcessName -eq 'uninstall' -and $_.Path -match '\\Communicator\\')
        })
        if ($busy.Count -eq 0) { break }
        Start-Sleep -Seconds 2
    }
    if (Test-RegKey $Entry.Key) {
        Write-Wrn 'The uninstaller has closed but Communicator is still registered as installed (was it cancelled?).'
        return $false
    }
    Write-Ok 'Official uninstaller finished.'
    return $true
}

# ============================================================================
#  Scan
# ============================================================================

function Invoke-Scan {
    $pfGuids = '6D809377-6AF0-444B-8957-A3773F02200E|7C5A40EF-A0FB-4BFC-874A-C0F2E0B9FA8E'   # Program Files / (x86)

    # ---------------- Machine-wide ----------------
    foreach ($d in @("$env:ProgramFiles\Communicator", "${env:ProgramFiles(x86)}\Communicator")) {
        if (Test-CommunicatorProgramDir $d) { Add-PathFinding 'Program' $d }
    }
    $sm = "$env:ProgramData\Microsoft\Windows\Start Menu\Programs\Communicator"
    if (Test-CommunicatorStartMenuDir $sm) { Add-PathFinding 'Program' $sm 'Start Menu (all users)' }
    Add-ShortcutFinding "$env:PUBLIC\Desktop\Communicator.lnk"

    foreach ($root in 'HKLM\SOFTWARE', 'HKLM\SOFTWARE\WOW6432Node') {
        $bicom = "$root\Bicom Systems"
        if (Test-RegKey "$bicom\gloCOM") { Add-Finding 'Settings' 'RegKey' "$bicom\gloCOM" $null "$bicom\gloCOM" }
        if (Test-RegKey $bicom) { Add-Finding 'Settings' 'RegKeyIfEmpty' $bicom $null "$bicom (only if empty)" }

        $cls = "$root\Classes"
        foreach ($p in 'glocom', 'commsware') { Add-ProtocolFinding $cls $p $true $cls }
        foreach ($p in 'tel', 'sip', 'callto') { Add-ProtocolFinding $cls $p $false $cls }

        $client = "$root\Clients\Internet Call\Communicator"
        if (Test-RegKey $client) { Add-Finding 'Integration' 'RegKey' $client $null $client }
        $ra = Get-RegValue "$root\RegisteredApplications" 'Communicator'
        if ($ra -and $ra -like '*Internet Call\Communicator\Capabilities') {
            Add-Finding 'Integration' 'RegValue' "$root\RegisteredApplications" 'Communicator' "$root\RegisteredApplications -> Communicator"
        }
    }

    # Orphaned "Programs and Features" entries (uninstaller gone or failed)
    foreach ($e in @(Get-UninstallEntries)) {
        if (-not $e.Exe -or -not (Test-Path -LiteralPath $e.Exe)) {
            Add-Finding 'Program' 'RegKey' $e.Key $null "$($e.Key)  (orphaned Programs and Features entry)"
        }
    }

    # Permission prompts recorded machine-wide
    $cs = 'HKLM\SOFTWARE\Microsoft\Windows\CurrentVersion\CapabilityAccessManager\ConsentStore'
    foreach ($cap in Get-RegSubKeyNames $cs) {
        foreach ($k in Get-RegSubKeyNames "$cs\$cap\NonPackaged") {
            if ($k -match '#Communicator#Communicator\.exe$') {
                Add-Finding 'Traces' 'RegKey' "$cs\$cap\NonPackaged\$k" $null "Permission record ($cap), machine"
            }
        }
    }

    # ---------------- Fax printer ----------------
    $faxPrinters = @(Get-Printer -ErrorAction SilentlyContinue | Where-Object { $_.Name -eq 'Communicator Fax' -or $_.PortName -like 'CommunicatorFax*' })
    foreach ($p in $faxPrinters) {
        Add-Finding 'FaxPrinter' 'Printer' $p.Name $null "Printer '$($p.Name)' (port $($p.PortName), driver $($p.DriverName))"
    }
    foreach ($p in @(Get-PrinterPort -ErrorAction SilentlyContinue | Where-Object { $_.PortMonitor -eq 'glocom3' -or $_.Name -like 'CommunicatorFax*' })) {
        Add-Finding 'FaxPrinter' 'Port' $p.Name $null "Printer port '$($p.Name)'"
    }
    $monKey = 'HKLM\SYSTEM\CurrentControlSet\Control\Print\Monitors\glocom3'
    $monDll = Get-RegValue $monKey 'Driver'
    if (Test-RegKey $monKey) { Add-Finding 'FaxPrinter' 'Monitor' 'glocom3' $null "Print monitor 'glocom3' ($monDll)" }
    $dllNames = @('glocom3_fax.dll', 'glocom3_fax_x64.dll')
    if ($monDll) { $dllNames += (Split-Path $monDll -Leaf) }
    foreach ($dir in "$env:windir\System32", "$env:windir\SysWOW64") {
        foreach ($n in ($dllNames | Select-Object -Unique)) {
            $f = Join-Path $dir $n
            if (Test-Path -LiteralPath $f) { Add-Finding 'FaxPrinter' 'Dll' $f $null "$f (print spooler is restarted briefly)" }
        }
    }
    foreach ($drv in @($faxPrinters | Select-Object -ExpandProperty DriverName -Unique)) {
        $others = @(Get-Printer -ErrorAction SilentlyContinue | Where-Object { $_.DriverName -eq $drv -and $faxPrinters.Name -notcontains $_.Name })
        if ($others.Count -eq 0) { Add-Finding 'FaxPrinter' 'Driver' $drv $null "Printer driver '$drv' (no other printer uses it)" }
        else { Write-Info "Keeping printer driver '$drv' - used by: $(($others.Name) -join ', ')" }
    }

    # ---------------- Firewall ----------------
    try {
        $rules = @(Get-NetFirewallApplicationFilter -ErrorAction Stop | Where-Object { $_.Program -match "$ExeRx$" } |
                   Get-NetFirewallRule -ErrorAction SilentlyContinue)
        foreach ($r in $rules) {
            Add-Finding 'Firewall' 'Firewall' $r.Name $null ('{0}  [{1} {2}, {3}]' -f $r.DisplayName, $r.Direction, $r.Action, $r.Profile)
        }
    } catch { Write-Wrn "Could not read firewall rules: $($_.Exception.Message)" }

    # ---------------- Per user ----------------
    foreach ($u in $users) {
        $tag = "[$($u.Name)]"
        $roam = Join-Path $u.Path 'AppData\Roaming'
        $local = Join-Path $u.Path 'AppData\Local'

        # Program: shortcuts
        Add-ShortcutFinding (Join-Path $u.Desktop 'Communicator.lnk')
        Add-ShortcutFinding "$roam\Microsoft\Internet Explorer\Quick Launch\Communicator.lnk"
        Add-ShortcutFinding "$roam\Microsoft\Internet Explorer\Quick Launch\User Pinned\TaskBar\Communicator.lnk"
        $usm = "$roam\Microsoft\Windows\Start Menu\Programs\Communicator"
        if (Test-CommunicatorStartMenuDir $usm) { Add-PathFinding 'Program' $usm "Start Menu $tag" }

        # User data
        Add-PathFinding 'UserData' (Join-Path $u.Path 'gloCOM3') "profile data $tag"
        foreach ($c in $u.ConfigPaths) { Add-PathFinding 'UserData' $c "profile data (custom location) $tag" }
        Add-PathFinding 'UserData' "$local\gloCOM" "cache $tag"
        Add-PathFinding 'UserData' "$roam\gloCOM"  "cache $tag"
        Add-PathFinding 'UserData' (Join-Path $u.Docs 'Communicator-Downloads') "may contain files downloaded in Communicator $tag"
        Add-PathFinding 'UserData' "$roam\JabraSDK\JabraSDK_communicator.log" "headset log $tag"
        foreach ($dmp in @(Get-ChildItem -LiteralPath "$local\CrashDumps" -Filter 'Communicator.exe.*.dmp' -Force -ErrorAction SilentlyContinue)) {
            Add-PathFinding 'UserData' $dmp.FullName "crash dump $tag"
        }

        if ($u.Hive) {
            $sw = "$($u.Hive)\Software"

            # Settings (includes saved login)
            $g = "$sw\Bicom Systems\gloCOM"
            if (Test-RegKey $g) {
                $note = if (Test-RegValue $g 'login_password') { '  - includes SAVED LOGIN' } else { '' }
                Add-Finding 'Settings' 'RegKey' $g $null "HKCU\Software\Bicom Systems\gloCOM $tag$note"
            }
            if (Test-RegKey "$sw\Bicom Systems") {
                Add-Finding 'Settings' 'RegKeyIfEmpty' "$sw\Bicom Systems" $null "HKCU\Software\Bicom Systems $tag (only if empty)"
            }

            # Integration
            $client = "$sw\Clients\Internet Call\Communicator"
            if (Test-RegKey $client) { Add-Finding 'Integration' 'RegKey' $client $null "HKCU\Software\Clients\Internet Call\Communicator $tag" }
            $ra = Get-RegValue "$sw\RegisteredApplications" 'Communicator'
            if ($ra -and $ra -like '*Internet Call\Communicator\Capabilities') {
                Add-Finding 'Integration' 'RegValue' "$sw\RegisteredApplications" 'Communicator' "HKCU\Software\RegisteredApplications -> Communicator $tag"
            }
            foreach ($p in 'tel', 'sip', 'callto', 'glocom', 'commsware') {
                $uc = "$sw\Microsoft\Windows\Shell\Associations\UrlAssociations\$p\UserChoice"
                if ((Get-RegValue $uc 'ProgId') -in 'glocom', 'commsware') {
                    Add-Finding 'Integration' 'RegKey' $uc $null "Default app choice for ${p}: links $tag"
                }
            }

            # Traces
            foreach ($store in "$sw\Microsoft\Windows NT\CurrentVersion\AppCompatFlags\Compatibility Assistant\Store",
                               "$sw\Microsoft\Windows NT\CurrentVersion\AppCompatFlags\Layers") {
                foreach ($v in Get-RegValueNames $store) {
                    if ($v -match '\\Communicator\\[^\\]+\.exe$' -or $v -match '\\Communicator-[\d.]+\.exe$') {
                        Add-Finding 'Traces' 'RegValue' $store $v "Compatibility record: $v $tag"
                    }
                }
            }
            $cs = "$sw\Microsoft\Windows\CurrentVersion\CapabilityAccessManager\ConsentStore"
            foreach ($cap in Get-RegSubKeyNames $cs) {
                foreach ($k in Get-RegSubKeyNames "$cs\$cap\NonPackaged") {
                    if ($k -match '#Communicator#Communicator\.exe$') {
                        Add-Finding 'Traces' 'RegKey' "$cs\$cap\NonPackaged\$k" $null "Permission record ($cap) $tag"
                    }
                }
                $ek = "$cs\$cap\NonPackaged\Executables\Communicator.exe"
                if (Test-RegKey $ek) { Add-Finding 'Traces' 'RegKey' $ek $null "Permission record ($cap) $tag" }
            }
            $ni = "$($u.Hive)\Control Panel\NotifyIconSettings"
            foreach ($k in Get-RegSubKeyNames $ni) {
                $ep = Get-RegValue "$ni\$k" 'ExecutablePath'
                if ($ep -and $ep -match '\\Communicator\\Communicator\.exe$') {
                    Add-Finding 'Traces' 'RegKey' "$ni\$k" $null "Tray icon settings $tag"
                }
            }
            $fu = "$sw\Microsoft\Windows\CurrentVersion\Explorer\FeatureUsage"
            foreach ($k in Get-RegSubKeyNames $fu) {
                foreach ($v in Get-RegValueNames "$fu\$k") {
                    if ($v -match '\\Communicator\\Communicator\.exe$') {
                        Add-Finding 'Traces' 'RegValue' "$fu\$k" $v "Taskbar usage ($k) $tag"
                    }
                }
            }
            $tp = "$sw\Microsoft\Windows\CurrentVersion\Start\TileProperties"
            foreach ($k in Get-RegSubKeyNames $tp) {
                if ($k -match $pfGuids -and (Test-RegKey "$tp\$k\Communicator")) {
                    Add-Finding 'Traces' 'RegKey' "$tp\$k\Communicator" $null "Start menu tile properties $tag"
                }
            }
        }

        if ($u.Classes) {
            foreach ($p in 'glocom', 'commsware') { Add-ProtocolFinding $u.Classes $p $true "HKCU\Software\Classes $tag" }
            foreach ($p in 'tel', 'sip', 'callto') { Add-ProtocolFinding $u.Classes $p $false "HKCU\Software\Classes $tag" }
            $mui = "$($u.Classes)\Local Settings\Software\Microsoft\Windows\Shell\MuiCache"
            foreach ($v in Get-RegValueNames $mui) {
                if ($v -match '\\Communicator\\(Communicator|uninstall)\.exe\.') {
                    Add-Finding 'Traces' 'RegValue' $mui $v "App name cache: $v $tag"
                }
            }
        }
    }
}

# ============================================================================
#  Main
# ============================================================================

$logFile = $null
try {
    New-Item -ItemType Directory -Force -Path $LogDir -ErrorAction Stop | Out-Null
} catch { $LogDir = $env:TEMP }
$logFile = Join-Path $LogDir ('CommunicatorCleaner_{0:yyyyMMdd_HHmmss}{1}.log' -f (Get-Date), $(if ($DryRun) { '_dryrun' } else { '' }))
try { Start-Transcript -Path $logFile -ErrorAction Stop | Out-Null } catch { $logFile = $null }

$users = @()
try {
    Write-Section 'Communicator full removal'
    Write-Info "Computer : $env:COMPUTERNAME"
    Write-Info ("Mode     : {0}{1}" -f $(if ($DryRun) { 'DRY RUN - nothing will be changed' } else { 'Remove' }),
                                       $(if ($Force -and -not $DryRun) { ' (no prompts: -Force)' } else { '' }))
    if (-not $isAdmin) { Write-Wrn 'Not running as administrator: only the current user is scanned.' }

    $users = @(Get-TargetUsers)
    foreach ($u in $users) { Connect-UserHives $u }
    Write-Info ("Users    : {0}" -f (($users | ForEach-Object { $_.Name }) -join ', '))

    # ---- Step 1: close and uninstall ----
    Write-Section 'Step 1 of 3: Official uninstaller'
    $entries = @(Get-UninstallEntries | Where-Object { $_.Exe -and (Test-Path -LiteralPath $_.Exe) })
    if ($entries.Count -eq 0) {
        Write-Info 'Communicator is not installed (no uninstaller found). Moving on to the clean-up.'
    } elseif ($SkipUninstaller) {
        Write-Info "Communicator $($entries[0].Version) is installed, but -SkipUninstaller was given."
    } elseif ($DryRun) {
        foreach ($e in $entries) { Write-Info "Would close Communicator and run: `"$($e.Exe)`" $($e.Args)" }
    } else {
        Stop-CommunicatorProcesses
        $ok = $true
        foreach ($e in $entries) {
            Write-Info "Uninstalling Communicator $($e.Version)..."
            if (-not (Invoke-OfficialUninstaller $e)) { $ok = $false }
        }
        if (-not $ok -and -not (Confirm-Yes 'Continue cleaning up anyway?')) {
            Write-Info 'Stopped. Nothing else was changed.'
            return
        }
    }
    if (-not $DryRun) { Stop-CommunicatorProcesses }

    # ---- Step 2: scan ----
    Write-Section 'Step 2 of 3: Scanning for leftovers'
    Invoke-Scan
    Write-Info "Found $($Findings.Count) leftover item(s)."
    if ($Findings.Count -eq 0) { Write-Ok 'Nothing left behind - Communicator is fully removed.'; return }

    # ---- Step 3: review and remove ----
    Write-Section ('Step 3 of 3: ' + $(if ($DryRun) { 'What would be removed' } else { 'Review and remove' }))
    foreach ($cat in $Categories.Keys) {
        $items = @($Findings | Where-Object { $_.Category -eq $cat })
        if ($items.Count -eq 0) { continue }
        Write-Host ''
        Write-Host ("  {0} ({1})" -f $Categories[$cat], $items.Count) -ForegroundColor White
        foreach ($f in $items) { Write-Host "    - $($f.Detail)" -ForegroundColor Gray }
        if ($cat -eq 'UserData') { Write-Wrn 'User data cannot be recovered once removed.' }
        if ($DryRun) { continue }

        if (-not (Confirm-Yes 'Remove these?')) {
            foreach ($f in $items) { $f.Result = 'Kept' }
            Write-Info 'Kept.'
            continue
        }
        foreach ($f in $items) { Invoke-Removal $f }
        # Re-check failures: some go away as a side effect of other steps (e.g. a port removed with its monitor).
        foreach ($f in $items) {
            if ($f.Result -like 'FAILED*' -and -not (Test-FindingPresent $f)) { $f.Result = 'Removed' }
            if ($f.Result -like 'FAILED*') { Write-Bad "$($f.Detail) -> $($f.Result)" }
        }
        $done = @($items | Where-Object { $_.Result -notlike 'FAILED*' }).Count
        Write-Ok "$done of $($items.Count) handled."
    }

    # ---- Summary ----
    Write-Section 'Summary'
    if ($DryRun) {
        Write-Info 'Dry run: nothing was changed. Run without -DryRun to remove.'
    } else {
        $removed = @($Findings | Where-Object { $_.Result -like 'Removed*' })
        $kept    = @($Findings | Where-Object { $_.Result -like 'Kept*' })
        $failed  = @($Findings | Where-Object { $_.Result -like 'FAILED*' })
        $reboot  = @($Findings | Where-Object { $_.Result -like '*restart*' })
        Write-Info "Removed : $($removed.Count)"
        Write-Info "Kept    : $($kept.Count)"
        if ($failed.Count) {
            Write-Bad "Failed  : $($failed.Count)"
            foreach ($f in $failed) { Write-Info "  - $($f.Detail)" }
        } else { Write-Ok 'No failures.' }
        if ($reboot.Count -or $failed.Count) { Write-Wrn 'Restart the PC, then run this script again to check nothing is left.' }
        else { Write-Ok 'Communicator has been removed. You can reinstall it now.' }
    }
}
finally {
    Dismount-Hives
    if ($logFile) { Write-Host ''; Write-Info "Log saved to: $logFile"; try { Stop-Transcript | Out-Null } catch {} }
    if ($Relaunched) { Write-Host ''; Read-Host '  Press Enter to close' | Out-Null }
}
