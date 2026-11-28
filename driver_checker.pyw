"""
Driver Checker for Windows
A small, ad-free driver updater with a Windows 3.11-style window.

How it finds updates:
  It asks Windows Update (Microsoft's own service) which driver updates exist
  for your exact hardware, then matches each update to your devices by
  hardware ID. That is the same check Device Manager uses, so you only see
  updates made for your hardware.

For graphics cards it also asks NVIDIA, AMD and Intel directly for their
newest driver, since they release faster than Windows Update.

Uses only built-in Python (Tkinter) and built-in Windows tools.

Run:        pythonw driver_checker.pyw
Try it out: python driver_checker.pyw --demo   (fake data, runs on any OS)
"""

import ctypes
import json
import os
import queue
import re
import subprocess
import sys
import threading
import time
import tkinter as tk
import urllib.error
import urllib.request
import webbrowser
import xml.etree.ElementTree as ET
from datetime import datetime, timedelta
from urllib.parse import quote, unquote, urlparse
from tkinter import messagebox, ttk

APP_NAME = "Driver Checker"

GPU_VENDORS = {
    "VEN_10DE": ("NVIDIA", "https://www.nvidia.com/en-us/software/nvidia-app/"),
    "VEN_1002": ("AMD", "https://www.amd.com/en/support/download/drivers.html"),
    "VEN_8086": ("Intel", "https://www.intel.com/content/www/us/en/support/detect.html"),
}

# Windows Update result codes
RESULT_TEXT = {
    2: "Installed",
    3: "Installed with errors",
    4: "Failed",
    5: "Cancelled",
}

# Device Manager error codes, in plain words
DEVICE_ERRORS = {
    1: "Windows can't set up this device.",
    3: "The driver is damaged or Windows is low on memory.",
    10: "The device can't start.",
    12: "The device can't find enough free resources.",
    14: "The device needs a restart to work.",
    18: "The driver needs reinstalling.",
    19: "Windows settings for this device are damaged.",
    21: "Windows is removing this device.",
    22: "The device is turned off (disabled).",
    24: "The device is missing or not set up correctly.",
    28: "No driver is installed.",
    29: "The device is turned off in the PC's firmware.",
    31: "The device isn't working properly.",
    32: "The driver's service is turned off.",
    37: "Windows can't start the driver.",
    39: "The driver is damaged or missing.",
    43: "Windows stopped this device because it reported problems.",
    45: "The device isn't connected.",
    48: "Windows blocked this driver because it causes known problems.",
    52: "Windows can't verify the driver's signature.",
}

# Status labels, in the order they sort
ST_UPDATE = "Update ready"
ST_MAKER = "Maker update"
ST_NODRIVER = "No driver"
ST_PROBLEM = "Problem"
ST_DISABLED = "Turned off"
ST_OK = "Up to date"
ST_UNKNOWN = "Not checked"
STATUS_ORDER = [ST_UPDATE, ST_MAKER, ST_NODRIVER, ST_PROBLEM, ST_DISABLED, ST_OK, ST_UNKNOWN]
NEEDS_ATTENTION = {ST_UPDATE, ST_MAKER, ST_NODRIVER, ST_PROBLEM}


# --------------------------------------------------------------------------
# Windows backend: talks to PowerShell, Windows Update, and WMI
# --------------------------------------------------------------------------

PS_PREFIX = "[Console]::OutputEncoding = [Text.Encoding]::UTF8\n$ErrorActionPreference = 'Stop'\n"

DEVICES_SCRIPT = r"""
$entities = @{}
Get-CimInstance Win32_PnPEntity | ForEach-Object { $entities[$_.DeviceID] = $_ }
$seen = @{}
$rows = foreach ($d in (Get-CimInstance Win32_PnPSignedDriver | Where-Object { $_.DeviceName -and $_.DeviceID })) {
  $e = $entities[$d.DeviceID]
  $seen[$d.DeviceID] = $true
  [pscustomobject]@{
    Name = $d.DeviceName
    Class = $d.DeviceClass
    Maker = $d.Manufacturer
    Provider = $d.DriverProviderName
    Version = $d.DriverVersion
    Date = $(if ($d.DriverDate) { $d.DriverDate.ToString('yyyy-MM-dd') } else { $null })
    DeviceID = $d.DeviceID
    HardwareIDs = [string[]]@($(if ($e) { $e.HardwareID }))
    CompatibleIDs = [string[]]@($(if ($e) { $e.CompatibleID }))
    ErrorCode = $(if ($e) { [int]$e.ConfigManagerErrorCode } else { 0 })
  }
}
# Devices with a problem that have no driver at all
$extra = foreach ($e in $entities.Values) {
  if ($e.ConfigManagerErrorCode -ne 0 -and -not $seen[$e.DeviceID]) {
    [pscustomobject]@{
      Name = $(if ($e.Name) { $e.Name } else { $e.DeviceID })
      Class = $e.PNPClass
      Maker = $e.Manufacturer
      Provider = $null
      Version = $null
      Date = $null
      DeviceID = $e.DeviceID
      HardwareIDs = [string[]]@($e.HardwareID)
      CompatibleIDs = [string[]]@($e.CompatibleID)
      ErrorCode = [int]$e.ConfigManagerErrorCode
    }
  }
}
ConvertTo-Json -InputObject @(@($rows) + @($extra)) -Depth 4 -Compress
"""

SEARCH_SCRIPT = r"""
$session = New-Object -ComObject Microsoft.Update.Session
$session.ClientApplicationID = 'Driver Checker'
$result = $session.CreateUpdateSearcher().Search("IsInstalled=0 and Type='Driver' and IsHidden=0")
$rows = foreach ($u in $result.Updates) {
  [pscustomobject]@{
    ID = $u.Identity.UpdateID
    Title = $u.Title
    HardwareID = $u.DriverHardwareID
    Model = $u.DriverModel
    Provider = $u.DriverProvider
    Class = $u.DriverClass
    Date = $(if ($u.DriverVerDate) { ([datetime]$u.DriverVerDate).ToString('yyyy-MM-dd') } else { $null })
    SizeMB = [math]::Round($u.MaxDownloadSize / 1MB, 1)
  }
}
ConvertTo-Json -InputObject @($rows) -Depth 3 -Compress
"""

INSTALL_SCRIPT = r"""
function Say($o) { [Console]::Out.WriteLine((ConvertTo-Json -InputObject $o -Compress)); [Console]::Out.Flush() }
$ids = @(__IDS__)
if (__RESTORE__) {
  Say @{ Stage = 'restore-start' }
  try {
    Checkpoint-Computer -Description 'Before Driver Checker updates' -RestorePointType 'MODIFY_SETTINGS' -WarningAction SilentlyContinue -WarningVariable warn
    if ($warn) { Say @{ Stage = 'restore'; Ok = $false; Error = [string]$warn[0] } }
    else { Say @{ Stage = 'restore'; Ok = $true } }
  } catch { Say @{ Stage = 'restore'; Ok = $false; Error = $_.Exception.Message } }
}
$session = New-Object -ComObject Microsoft.Update.Session
$session.ClientApplicationID = 'Driver Checker'
$found = $session.CreateUpdateSearcher().Search("IsInstalled=0 and Type='Driver' and IsHidden=0")
$chosen = @($found.Updates | Where-Object { $ids -contains $_.Identity.UpdateID })
$total = $chosen.Count
$reboot = $false
$i = 0
foreach ($u in $chosen) {
  $i++
  $id = $u.Identity.UpdateID
  try {
    Say @{ Stage = 'download'; Index = $i; Total = $total; Title = $u.Title }
    if (-not $u.EulaAccepted) { $u.AcceptEula() }
    $coll = New-Object -ComObject Microsoft.Update.UpdateColl
    [void]$coll.Add($u)
    $downloader = $session.CreateUpdateDownloader()
    $downloader.Updates = $coll
    $dl = $downloader.Download()
    if ($dl.ResultCode -ne 2 -and $dl.ResultCode -ne 3) {
      Say @{ Stage = 'done'; Index = $i; Total = $total; Title = $u.Title; ID = $id; Result = [int]$dl.ResultCode; Error = 'Download failed' }
      continue
    }
    Say @{ Stage = 'install'; Index = $i; Total = $total; Title = $u.Title }
    $installer = $session.CreateUpdateInstaller()
    $installer.Updates = $coll
    $res = $installer.Install()
    if ($res.RebootRequired) { $reboot = $true }
    Say @{ Stage = 'done'; Index = $i; Total = $total; Title = $u.Title; ID = $id; Result = [int]$res.ResultCode }
  } catch {
    Say @{ Stage = 'done'; Index = $i; Total = $total; Title = $u.Title; ID = $id; Result = 4; Error = $_.Exception.Message }
  }
}
Say @{ Stage = 'finished'; Total = $total; Reboot = $reboot }
"""

AMD_VERSION_SCRIPT = r"""
$key = (Get-PnpDeviceProperty -InstanceId '__ID__' -KeyName DEVPKEY_Device_Driver).Data
$v = (Get-ItemProperty -Path "HKLM:\SYSTEM\CurrentControlSet\Control\Class\$key" -ErrorAction SilentlyContinue).RadeonSoftwareVersion
ConvertTo-Json -InputObject @($v) -Compress
"""

RESTORE_SCRIPT = r"""
try {
  Checkpoint-Computer -Description 'Before Driver Checker updates' -RestorePointType 'MODIFY_SETTINGS' -WarningAction SilentlyContinue -WarningVariable warn
  if ($warn) { ConvertTo-Json -InputObject @{ Ok = $false; Error = [string]$warn[0] } -Compress }
  else { ConvertTo-Json -InputObject @{ Ok = $true } -Compress }
} catch { ConvertTo-Json -InputObject @{ Ok = $false; Error = $_.Exception.Message } -Compress }
"""

SIGNATURE_SCRIPT = r"""
$s = Get-AuthenticodeSignature -LiteralPath '__PATH__'
ConvertTo-Json -InputObject ([pscustomobject]@{ Status = [string]$s.Status; Signer = [string]$s.SignerCertificate.Subject }) -Compress
"""

NV_DOWNLOAD_HOSTS = {"us.download.nvidia.com", "international.download.nvidia.com", "download.nvidia.com"}

GUID_RE = re.compile(r"^[0-9a-fA-F-]{36}$")
NO_WINDOW = getattr(subprocess, "CREATE_NO_WINDOW", 0)


def _ps_args(script):
    return ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-Command", PS_PREFIX + script]


def _clean_ps_error(text):
    """Pulls the useful line out of a PowerShell error dump."""
    lines = [l.strip() for l in text.splitlines() if l.strip()]
    for line in lines:
        if not line.startswith(("At line", "+", "CategoryInfo", "FullyQualifiedErrorId")):
            return line[:300]
    return "PowerShell failed."


def _as_list(value):
    """PowerShell sometimes sends one item instead of a list, or wraps lists."""
    if value is None:
        return []
    if isinstance(value, dict) and "value" in value:
        value = value["value"]
    if isinstance(value, list):
        return value
    return [value]


# --------------------------------------------------------------------------
# Startup programs: finds what starts with Windows, including the places
# Task Manager doesn't show (scheduled tasks and background services)
# --------------------------------------------------------------------------

STARTUP_SCRIPT = r"""
$ErrorActionPreference = 'SilentlyContinue'
$extraServices = @(__SERVICES__)
$items = New-Object System.Collections.ArrayList

function Get-ExePath([string]$cmd) {
  if ([string]::IsNullOrWhiteSpace($cmd)) { return $null }
  $c = [Environment]::ExpandEnvironmentVariables($cmd.Trim())
  $p = $null
  if ($c.StartsWith('"')) {
    $end = $c.IndexOf('"', 1)
    if ($end -gt 1) { $p = $c.Substring(1, $end - 1) } else { $p = $c.Trim('"') }
  } elseif ($c -match '^(.+?\.(exe|com|bat|cmd|vbs|js|ps1|lnk|dll))(\s|,|$)') {
    $p = $Matches[1]
  } else {
    $p = ($c -split '\s+')[0]
  }
  # For rundll32, the real program is the DLL it loads
  if ($p -match '(?i)rundll32(\.exe)?$' -and $c -match '(?i)rundll32(\.exe)?"?\s+"?([^,"]+)') {
    $p = $Matches[2].Trim()
  }
  if ($p -and -not [IO.Path]::IsPathRooted($p)) {
    $found = Get-Command $p -CommandType Application | Select-Object -First 1
    if ($found) { $p = $found.Source }
  }
  return $p
}

function Get-FileInfo([string]$path) {
  $info = @{ Company = $null; Description = $null }
  try {
    if ($path -and (Test-Path -LiteralPath $path -PathType Leaf)) {
      $v = (Get-Item -LiteralPath $path).VersionInfo
      $info.Company = $v.CompanyName
      $info.Description = $v.FileDescription
    }
  } catch {}
  return $info
}

# What's running now, and which programs have open internet connections
$pidsByPath = @{}
foreach ($proc in (Get-CimInstance Win32_Process)) {
  if ($proc.ExecutablePath) {
    $k = $proc.ExecutablePath.ToLower()
    if (-not $pidsByPath.ContainsKey($k)) { $pidsByPath[$k] = @() }
    $pidsByPath[$k] += [int]$proc.ProcessId
  }
}
$conns = @{}
foreach ($c in (Get-NetTCPConnection -State Established)) {
  if (@('127.0.0.1', '::1') -notcontains [string]$c.RemoteAddress) {
    $id = [int]$c.OwningProcess
    $conns[$id] = 1 + [int]$conns[$id]
  }
}

function Add-StartupItem($fields) {
  $path = $fields.Path
  if (-not $fields.ContainsKey('Pids')) {
    $pidList = @()
    if ($path -and $pidsByPath.ContainsKey($path.ToLower())) { $pidList = $pidsByPath[$path.ToLower()] }
    $fields.Pids = $pidList
  }
  $n = 0
  foreach ($i in $fields.Pids) { if ($i) { $n += [int]$conns[[int]$i] } }
  $fields.Running = (@($fields.Pids | Where-Object { $_ }).Count -gt 0)
  $fields.Connections = $n
  $fields.Missing = [bool]($path -and [IO.Path]::IsPathRooted($path) -and -not (Test-Path -LiteralPath $path))
  if (-not $fields.ContainsKey('Publisher')) {
    $info = Get-FileInfo $path
    $fields.Publisher = $info.Company
    $fields.Description = $info.Description
  }
  [void]$items.Add([pscustomobject]$fields)
}

# 1. Registry Run entries (Task Manager shows these)
$approvedRoot = 'Software\Microsoft\Windows\CurrentVersion\Explorer\StartupApproved'
$runKeys = @(
  @{ Path = 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Run'; Approved = "HKCU:\$approvedRoot\Run"; Source = 'Registry, your account' },
  @{ Path = 'HKLM:\Software\Microsoft\Windows\CurrentVersion\Run'; Approved = "HKLM:\$approvedRoot\Run"; Source = 'Registry, all users' },
  @{ Path = 'HKLM:\Software\WOW6432Node\Microsoft\Windows\CurrentVersion\Run'; Approved = "HKLM:\$approvedRoot\Run32"; Source = 'Registry, all users (32-bit)' }
)
foreach ($rk in $runKeys) {
  $key = Get-Item -LiteralPath $rk.Path
  if (-not $key) { continue }
  $approved = Get-Item -LiteralPath $rk.Approved
  foreach ($name in $key.GetValueNames()) {
    if (-not $name) { continue }
    $cmd = [string]$key.GetValue($name)
    $state = $null
    if ($approved) { $state = $approved.GetValue($name) }
    $off = ($state -is [byte[]]) -and ($state.Length -gt 0) -and (($state[0] % 2) -eq 1)
    Add-StartupItem @{ Kind = 'Sign-in app'; Source = $rk.Source; Name = $name; Command = $cmd; Path = (Get-ExePath $cmd)
                Enabled = (-not $off); ApprovedKey = $rk.Approved; ValueName = $name; When = @('At sign-in') }
  }
}

# 2. Startup folders (Task Manager shows these)
$shell = New-Object -ComObject WScript.Shell
$folders = @(
  @{ Path = [Environment]::GetFolderPath('Startup'); Approved = "HKCU:\$approvedRoot\StartupFolder"; Source = 'Startup folder, your account' },
  @{ Path = [Environment]::GetFolderPath('CommonStartup'); Approved = "HKLM:\$approvedRoot\StartupFolder"; Source = 'Startup folder, all users' }
)
foreach ($f in $folders) {
  if (-not $f.Path) { continue }
  $approved = Get-Item -LiteralPath $f.Approved
  foreach ($file in (Get-ChildItem -LiteralPath $f.Path -File)) {
    if ($file.Name -eq 'desktop.ini') { continue }
    $cmd = '"' + $file.FullName + '"'
    if ($file.Extension -eq '.lnk') {
      $lnk = $shell.CreateShortcut($file.FullName)
      if ($lnk.TargetPath) { $cmd = ('"' + $lnk.TargetPath + '" ' + $lnk.Arguments).Trim() }
    }
    $state = $null
    if ($approved) { $state = $approved.GetValue($file.Name) }
    $off = ($state -is [byte[]]) -and ($state.Length -gt 0) -and (($state[0] % 2) -eq 1)
    Add-StartupItem @{ Kind = 'Sign-in app'; Source = $f.Source; Name = $file.BaseName; Command = $cmd; Path = (Get-ExePath $cmd)
                Enabled = (-not $off); ApprovedKey = $f.Approved; ValueName = $file.Name; When = @('At sign-in') }
  }
}

# 3. Scheduled tasks (Task Manager doesn't show these)
foreach ($t in (Get-ScheduledTask)) {
  if ($t.TaskPath -like '\Microsoft\*') { continue }
  $when = @()
  foreach ($tr in $t.Triggers) {
    if (-not $tr) { continue }
    switch ($tr.CimClass.CimClassName) {
      'MSFT_TaskLogonTrigger' { $when += 'At sign-in' }
      'MSFT_TaskBootTrigger' { $when += 'At startup' }
      'MSFT_TaskIdleTrigger' { $when += 'When idle' }
      'MSFT_TaskSessionStateChangeTrigger' { $when += 'When you unlock' }
      'MSFT_TaskEventTrigger' { $when += 'On a system event' }
      'MSFT_TaskDailyTrigger' { $when += 'Daily' }
      'MSFT_TaskWeeklyTrigger' { $when += 'Weekly' }
      default { $when += 'On a schedule' }
    }
    if ($tr.Repetition -and $tr.Repetition.Interval) { $when += ('repeat:' + $tr.Repetition.Interval) }
  }
  $action = @($t.Actions | Where-Object { $_.Execute }) | Select-Object -First 1
  $path = $null
  $cmd = '(runs a built-in Windows action)'
  if ($action) {
    $exe = ([Environment]::ExpandEnvironmentVariables([string]$action.Execute)).Trim().Trim('"')
    $cmd = ('"' + $exe + '" ' + $action.Arguments).Trim()
    $path = Get-ExePath $cmd
  }
  Add-StartupItem @{ Kind = 'Scheduled task'; Source = 'Task Scheduler' + $t.TaskPath.TrimEnd('\'); Name = $t.TaskName
              Command = $cmd; Path = $path; Enabled = ([string]$t.State -ne 'Disabled')
              TaskPath = $t.TaskPath; TaskName = $t.TaskName; When = $when }
}

# 4. Background services from companies other than Microsoft (Task Manager doesn't show these)
foreach ($s in (Get-CimInstance Win32_Service)) {
  $listed = $extraServices -contains $s.Name
  if ($s.StartMode -ne 'Auto' -and -not $listed) { continue }
  $path = Get-ExePath $s.PathName
  $info = Get-FileInfo $path
  if (-not $listed) {
    if ($info.Company -like '*Microsoft*') { continue }
    if (-not $info.Company -and $path -and $path.ToLower().StartsWith($env:windir.ToLower())) { continue }
  }
  $delayed = (Get-ItemProperty -LiteralPath ('HKLM:\SYSTEM\CurrentControlSet\Services\' + $s.Name)).DelayedAutostart -eq 1
  $pidList = @()
  if ($s.ProcessId) { $pidList = @([int]$s.ProcessId) }
  $when = 'At startup'
  if ($delayed) { $when = 'Soon after startup' }
  Add-StartupItem @{ Kind = 'Service'; Source = 'Windows services'; Name = $s.DisplayName; Service = $s.Name
              Command = $s.PathName; Path = $path; Enabled = ($s.StartMode -eq 'Auto'); Delayed = $delayed
              Pids = $pidList; When = @($when); Publisher = $info.Company; Description = $info.Description }
}

ConvertTo-Json -InputObject @($items) -Depth 4 -Compress
"""

KIND_APP = "Sign-in app"
KIND_TASK = "Scheduled task"
KIND_SERVICE = "Service"

ADVICE_KEEP = "Keep"
ADVICE_OFF = "Safe to turn off"
ADVICE_CHOICE = "Your choice"

# Checked in order; the first match wins. Each rule: (advice, words to look for, reason).
STARTUP_RULES = [
    (ADVICE_KEEP, ["vanguard", "vgc.exe", "vgk", "easyanticheat", "easy anti-cheat", "battleye", "faceit",
                   "anticheat", "anti-cheat", "punkbuster", "nprotect"],
     "Anti-cheat. Games that use it won't start without it."),
    (ADVICE_KEEP, ["securityhealth", "windows security", "defender", "malwarebytes", "norton", "bitdefender",
                   "kaspersky", "eset nod", "ekrn", "egui.exe", "avast", "avg ", "sophos", "webroot", "trend micro", "mcafee", "antivirus"],
     "Security software. It protects your PC."),
    (ADVICE_KEEP, ["hp system event", "hp hotkey", "hotkey", "fn key", "hpkeyboard"],
     "Makes your laptop's special keys (volume, brightness, Fn) work."),
    (ADVICE_KEEP, ["dptf", "dynamic tuning", "ipfsvc", "innovation platform framework", "dynamic platform",
                   "thermal", "esif", "intel(r) power", "power management", "fan control service"],
     "Manages your laptop's heat, fans and power. Turning it off can slow games or make the fans loud."),
    (ADVICE_KEEP, ["nvdisplay.container", "nvidia display container", "amd external events", "igfxem", "igfxcui",
                   "intel(r) graphics command", "atiesrxx", "atieclxx"],
     "Runs your graphics card's control panel and display features."),
    (ADVICE_OFF, ["steam", "epicgames", "epic games", "battle.net", "blizzard", "eadesktop", "ea app", "origin",
                  "ubisoft", "upc.exe", "uplay", "galaxyclient", "gog galaxy", "riotclient", "riot client",
                  "rockstar", "jagex", "launcher"],
     "Game launcher. It opens when you start a game; at startup it can download updates and use your network."),
    (ADVICE_OFF, ["discord", "spotify", "teams", "skype", "zoom", "slack", "whatsapp", "telegram", "messenger",
                  "ituneshelper", "itunes", "copilot", "cortana", "msedge"],
     "Starts with Windows just to wait in the background. Open it when you need it."),
    (ADVICE_OFF, ["adobe", "ccxprocess", "adobegcinvoker", "acrobat", "agsservice", "creative cloud"],
     "Adobe background helper. Adobe apps still work when you open them."),
    (ADVICE_OFF, ["hp support assistant", "hpsa", "touchpoint", "hp analytics", "hp insights", "hp jumpstart",
                  "hp registration", "hp app helper", "hpcomm", "telemetry", "analytics", "diagtrack", "ccleaner",
                  "jusched", "java"],
     "Tracking, ads or a helper you don't need running all the time."),
    (ADVICE_OFF, ["updat"],
     "Only checks for updates. The program still updates itself when you open it."),
    (ADVICE_CHOICE, ["onedrive", "dropbox", "googledrivefs", "google drive", "icloud", "box drive", "mega", "sync"],
     "Cloud sync. It can upload and download in the background and use your network. "
     "Turn it off if you don't need files to sync all the time."),
    (ADVICE_CHOICE, ["razer", "synapse", "icue", "corsair", "lghub", "g hub", "steelseries", "armoury", "armory",
                     "aura", "msi center", "dragon center", "omen", "nahimic", "alienware", "wallpaper",
                     "rainmeter", "nzxt", "openrgb", "hyperx", "afterburner", "rtss", "rivatuner"],
     "Needed for RGB lighting, macros, fan control or sound effects. Turn off if you don't use those."),
    (ADVICE_CHOICE, ["nvidia app", "nvcontainer", "geforce experience", "nvidia share", "nvbackend",
                     "radeon software", "amd software", "radeonsoftware", "cncmd"],
     "Graphics app: overlay, recording and driver alerts. Turning it off doesn't slow your games or "
     "change your driver."),
    (ADVICE_KEEP, ["realtek", "rtkaud", "dolby", "dts", "waves", "synaptics", "elan", "etdctrl", "touchpad",
                   "bluetooth", "igfx", "intel graphics", "intel(r) graphics", "nvdisplay", "display container",
                   "amd external events", "thunderbolt", "dptf", "dynamic tuning", "iastor", "rapid storage", "smartsound",
                   "conexant", "audio"],
     "Runs your sound, touchpad, Bluetooth or graphics."),
    (ADVICE_CHOICE, ["vpn", "nordvpn", "expressvpn", "proton", "tailscale", "wireguard"],
     "VPN. Keep it if you want it connected every time you sign in."),
    (ADVICE_CHOICE, ["hp smart", "printer", "scan", "epson", "canon", "brother"],
     "Printer helper. Printing usually works without it."),
]


def startup_advice(item):
    if item.get("Missing"):
        return ADVICE_OFF, "Its program no longer exists, so it does nothing except slow down sign-in."
    text = " ".join(str(item.get(k) or "") for k in ("Name", "Command", "Publisher", "Description", "TaskName", "Service"))
    text = text.lower()
    for advice, words, reason in STARTUP_RULES:
        if any(w in text for w in words):
            return advice, reason
    if "microsoft" in (item.get("Publisher") or "").lower():
        return ADVICE_KEEP, "Part of Windows or another Microsoft program."
    return ADVICE_CHOICE, "Not on the known list. Right-click and pick 'Search online' if you're not sure what it is."


def is_game_launcher(item):
    return startup_advice(item)[1].startswith("Game launcher")


def when_text(when):
    words = []
    for w in _as_list(when):
        w = str(w)
        if w.startswith("repeat:"):
            m = re.match(r"P(?:(\d+)D)?(?:T(?:(\d+)H)?(?:(\d+)M)?)?", w[7:])
            if m:
                days, hours, mins = (int(x) if x else 0 for x in m.groups())
                if days:
                    w = "Every day" if days == 1 else f"Every {days} days"
                elif hours:
                    w = "Every hour" if hours == 1 else f"Every {hours} hours"
                elif mins:
                    w = f"Every {mins} min"
                else:
                    continue
        if w not in words:
            words.append(w)
    # "Every hour" says more than "Daily" when both appear
    if any(x.startswith("Every") for x in words):
        words = [x for x in words if x not in ("Daily", "On a schedule")]
    return ", ".join(words) or "On a schedule"


def ps_quote(text):
    return "'" + str(text).replace("'", "''") + "'"


def startup_needs_admin(item):
    return item.get("Kind") in (KIND_TASK, KIND_SERVICE) or str(item.get("ApprovedKey") or "").startswith("HKLM")


def startup_changes_file():
    folder = os.path.join(os.environ.get("APPDATA") or os.path.expanduser("~"), "DriverChecker")
    os.makedirs(folder, exist_ok=True)
    return os.path.join(folder, "startup_changes.json")


def load_startup_changes():
    try:
        with open(startup_changes_file(), encoding="utf-8") as f:
            return json.load(f)
    except (OSError, ValueError):
        return {"services": {}}


def save_startup_changes(data):
    with open(startup_changes_file(), "w", encoding="utf-8") as f:
        json.dump(data, f, indent=2)


class StartupMixin:
    """Startup program actions for the real Windows backend."""

    def list_startup(self):
        services = load_startup_changes().get("services", {})
        names = ",".join(ps_quote(n) for n in services) or "''"
        items = self.run(STARTUP_SCRIPT.replace("__SERVICES__", names))
        for item in items:
            item["Pids"] = [p for p in _as_list(item.get("Pids")) if p]
        return items

    def set_startup(self, item, enabled):
        kind = item.get("Kind")
        if kind == KIND_APP:
            flag = 2 if enabled else 3
            key = ps_quote(item["ApprovedKey"])
            self.run(f"""
$k = {key}
if (-not (Test-Path -LiteralPath $k)) {{ New-Item -Path $k -Force | Out-Null }}
New-ItemProperty -LiteralPath $k -Name {ps_quote(item['ValueName'])} -PropertyType Binary -Value ([byte[]]({flag},0,0,0,0,0,0,0,0,0,0,0)) -Force | Out-Null
""")
        elif kind == KIND_TASK:
            verb = "Enable" if enabled else "Disable"
            self.run(f"{verb}-ScheduledTask -TaskPath {ps_quote(item['TaskPath'])} "
                     f"-TaskName {ps_quote(item['TaskName'])} | Out-Null")
        elif kind == KIND_SERVICE:
            changes = load_startup_changes()
            services = changes.setdefault("services", {})
            name = item["Service"]
            if enabled:
                mode = services.get(name, "delayed-auto" if item.get("Delayed") else "auto")
            else:
                services.setdefault(name, "delayed-auto" if item.get("Delayed") else "auto")
                mode = "demand"  # starts only when something needs it
            result = subprocess.run(["sc.exe", "config", name, "start=", mode], capture_output=True,
                                    text=True, errors="replace", creationflags=NO_WINDOW)
            if result.returncode != 0:
                raise RuntimeError(f"Windows refused to change {item.get('Name')} (error {result.returncode}).")
            if enabled:
                services.pop(name, None)
            save_startup_changes(changes)

    def end_startup(self, item):
        if item.get("Kind") == KIND_SERVICE:
            self.run(f"Stop-Service -Name {ps_quote(item['Service'])} -Force")
        elif item.get("Pids"):
            self.run("Stop-Process -Id " + ",".join(str(int(p)) for p in item["Pids"]) + " -Force")

    def open_location(self, path):
        subprocess.Popen(f'explorer /select,"{path}"')


class DemoStartupMixin:
    def list_startup(self):
        time.sleep(1.0)
        if not hasattr(self, "startup_state"):
            def item(kind, name, publisher, cmd, when, running=False, conns=0, missing=False, **extra):
                return {"Kind": kind, "Name": name, "Publisher": publisher, "Command": cmd,
                        "Path": cmd.split('"')[1] if cmd.startswith('"') else cmd, "When": when,
                        "Enabled": True, "Running": running, "Connections": conns, "Missing": missing,
                        "Pids": [1000 + len(name)] if running else [], "Source": extra.pop("Source", "Registry, your account"),
                        **extra}
            self.startup_state = [
                item(KIND_APP, "Steam", "Valve Corporation", '"C:\\Program Files (x86)\\Steam\\steam.exe" -silent', ["At sign-in"], True, 6),
                item(KIND_APP, "Discord", "Discord Inc.", '"C:\\Users\\you\\AppData\\Local\\Discord\\Update.exe" --processStart Discord.exe', ["At sign-in"], True, 4),
                item(KIND_APP, "OneDrive", "Microsoft Corporation", '"C:\\Program Files\\Microsoft OneDrive\\OneDrive.exe" /background', ["At sign-in"], True, 3),
                item(KIND_APP, "EpicGamesLauncher", "Epic Games, Inc.", '"C:\\Program Files (x86)\\Epic Games\\Launcher\\EpicGamesLauncher.exe" -silent', ["At sign-in"], True, 2),
                item(KIND_APP, "SecurityHealth", "Microsoft Corporation", '"C:\\Windows\\System32\\SecurityHealthSystray.exe"', ["At sign-in"], True, 0, Source="Registry, all users"),
                item(KIND_APP, "RtkAudUService", "Realtek Semiconductor", '"C:\\Windows\\System32\\RtkAudUService64.exe" -background', ["At sign-in"], True, 0, Source="Registry, all users"),
                item(KIND_APP, "OldToolbar", None, '"C:\\Program Files\\OldToolbar\\toolbar.exe"', ["At sign-in"], missing=True),
                item(KIND_TASK, "GoogleUpdaterTaskSystem", "Google LLC", '"C:\\Program Files (x86)\\Google\\GoogleUpdater\\updater.exe" --wake', ["At sign-in", "repeat:PT1H"], TaskPath="\\", TaskName="GoogleUpdaterTaskSystem", Source="Task Scheduler"),
                item(KIND_TASK, "HP Support Assistant Quick Start", "HP Inc.", '"C:\\Program Files (x86)\\HP\\HP Support Framework\\HPSF.exe" /quickstart', ["At sign-in"], TaskPath="\\HP\\", TaskName="HP Support Assistant Quick Start", Source="Task Scheduler\\HP"),
                item(KIND_TASK, "AdobeGCInvoker-1.0", "Adobe Inc.", '"C:\\Program Files (x86)\\Common Files\\Adobe\\AdobeGCClient\\AGCInvokerUtility.exe"', ["Daily"], TaskPath="\\", TaskName="AdobeGCInvoker-1.0", Source="Task Scheduler"),
                item(KIND_SERVICE, "HP Analytics service", "HP Inc.", '"C:\\Windows\\System32\\DriverStore\\FileRepository\\hpanalyticscomp.inf\\x64\\TouchpointAnalyticsClientService.exe"', ["At startup"], True, 2, Service="HpTouchpointAnalyticsService", Source="Windows services"),
                item(KIND_SERVICE, "Razer Synapse Service", "Razer Inc.", '"C:\\Program Files (x86)\\Razer\\Synapse3\\Service\\Razer Synapse Service.exe"', ["Soon after startup"], True, 1, Service="Razer Synapse Service", Source="Windows services"),
                item(KIND_SERVICE, "NVIDIA Display Container LS", "NVIDIA Corporation", '"C:\\Windows\\System32\\DriverStore\\FileRepository\\nv_dispi.inf\\Display.NvContainer\\NVDisplay.Container.exe"', ["At startup"], True, 0, Service="NVDisplay.ContainerLocalSystem", Source="Windows services"),
                item(KIND_SERVICE, "Riot Vanguard", "Riot Games, Inc.", '"C:\\Program Files\\Riot Vanguard\\vgc.exe"', ["At startup"], True, 1, Service="vgc", Source="Windows services"),
            ]
        return [dict(i) for i in self.startup_state]

    def _find(self, item):
        return next(i for i in self.startup_state if i["Name"] == item["Name"])

    def set_startup(self, item, enabled):
        time.sleep(0.2)
        self._find(item)["Enabled"] = enabled

    def end_startup(self, item):
        time.sleep(0.2)
        found = self._find(item)
        found.update(Running=False, Connections=0, Pids=[])

    def open_location(self, path):
        messagebox.showinfo(APP_NAME, f"Demo mode: this would show\n{path}")


class StartupWindow(tk.Toplevel):
    COLUMNS = ("state", "name", "publisher", "kind", "when", "running", "advice")

    def __init__(self, app):
        super().__init__(app)
        self.app = app
        self.backend = app.backend
        self.items = []
        self.busy = False
        self.title("Startup Programs" + (" (demo)" if self.backend.demo else ""))
        self.configure(bg=GRAY)
        width = min(app.px(1100), int(self.winfo_screenwidth() * 0.92))
        height = min(app.px(680), int(self.winfo_screenheight() * 0.85))
        self.geometry(f"{width}x{height}")
        self.minsize(min(app.px(760), width), min(app.px(460), height))
        self.filter_var = tk.StringVar(value="all")
        self._build()
        self.after(200, self.scan)

    def _build(self):
        app = self.app
        band = tk.Frame(self, bg=NAVY)
        band.pack(fill="x")
        tk.Label(band, text="Startup Programs", bg=NAVY, fg=WHITE, font=app.font_title, padx=10, pady=6).pack(side="left")
        tk.Label(band, text="Everything that starts with Windows, including what Task Manager doesn't show.",
                 bg=NAVY, fg=WHITE, font=app.font, padx=10).pack(side="left")

        bar = tk.Frame(self, bg=GRAY, padx=8, pady=8)
        bar.pack(fill="x")
        self.off_btn = Win31Button(bar, text="Turn Off", font=app.font_bold, command=lambda: self.change_selected(False))
        self.off_btn.pack(side="left")
        self.on_btn = Win31Button(bar, text="Turn On", font=app.font_bold, command=lambda: self.change_selected(True))
        self.on_btn.pack(side="left", padx=(6, 0))
        tk.Frame(bar, bg=DARK, width=2, height=app.px(26)).pack(side="left", padx=12)
        self.suggest_btn = Win31Button(bar, text="Turn Off All Suggested", font=app.font_bold, command=self.turn_off_suggested)
        self.suggest_btn.pack(side="left")
        self.end_btn = Win31Button(bar, text="End It Now", font=app.font, command=self.end_selected)
        self.end_btn.pack(side="left", padx=(6, 0))
        self.rescan_btn = Win31Button(bar, text="Rescan", font=app.font, command=self.scan)
        self.rescan_btn.pack(side="right")

        row2 = tk.Frame(self, bg=GRAY, padx=8)
        row2.pack(fill="x")
        tk.Label(row2, text="Show:", bg=GRAY, fg=BLACK, font=app.font).pack(side="left", padx=(0, 4))
        for value, label in (("all", "Everything"), ("suggested", "Suggested to turn off"),
                             ("running", "Running now"), ("online", "Using the internet now")):
            tk.Radiobutton(row2, text=label, value=value, variable=self.filter_var, command=self.refresh,
                           bg=GRAY, activebackground=GRAY, fg=BLACK, selectcolor=WHITE,
                           font=app.font, highlightthickness=0).pack(side="left", padx=(0, 6))

        self.summary = tk.Label(self, text="Looking...", bg=GRAY, fg=BLACK, font=app.font_bold,
                                anchor="w", padx=8, pady=4)
        self.summary.pack(fill="x")

        well = tk.Frame(self, bg=WHITE, relief="sunken", bd=2)
        well.pack(fill="both", expand=True, padx=8, pady=(6, 0))
        self.tree = ttk.Treeview(well, columns=self.COLUMNS, show="headings", selectmode="extended")
        headings = {"state": "Starts", "name": "Name", "publisher": "Publisher", "kind": "Type",
                    "when": "When", "running": "Running Now", "advice": "Suggestion"}
        self.weights = {"state": 55, "name": 230, "publisher": 160, "kind": 105, "when": 140, "running": 125, "advice": 120}
        for col in self.COLUMNS:
            self.tree.heading(col, text=headings[col], anchor="w")
            self.tree.column(col, width=app.px(self.weights[col]), minwidth=app.px(40), stretch=False,
                             anchor="center" if col == "state" else "w")
        self.tree.tag_configure("suggest", foreground=NAVY, font=app.font_bold)
        self.tree.tag_configure("off", foreground=DARK)
        self.tree.tag_configure("normal", foreground=BLACK)
        vsb = ttk.Scrollbar(well, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=vsb.set)
        vsb.pack(side="right", fill="y")
        self.tree.pack(side="left", fill="both", expand=True)
        self.tree.bind("<Configure>", self.fit_columns)
        self.tree.bind("<<TreeviewSelect>>", lambda e: self.show_details())
        self.tree.bind("<Button-3>", self.show_menu)
        self.tree.bind("<Shift-F10>", self.show_menu)
        self.tree.bind("<Double-1>", lambda e: self.toggle_selected())

        status = tk.Frame(self, bg=GRAY, padx=4, pady=4)
        status.pack(fill="x", side="bottom", before=well)
        self.status = tk.Label(status, text="Ready", bg=GRAY, fg=BLACK, font=app.font,
                               relief="sunken", bd=1, anchor="w", padx=6)
        self.status.pack(side="left", fill="x", expand=True)
        self.progress = ttk.Progressbar(status, style="W31.Horizontal.TProgressbar", length=app.px(160), mode="indeterminate")
        self.progress.pack(side="right", padx=(6, 0))

        box = tk.LabelFrame(self, text=" Details ", bg=GRAY, fg=BLACK, font=app.font_bold,
                            relief="groove", bd=2, padx=8, pady=4)
        box.pack(fill="x", padx=8, pady=6, side="bottom", before=well)
        self.details = tk.Label(box, text="Pick an item to see what it is. Changes take effect the next time you sign in; "
                                "'End It Now' closes a program right away.", bg=GRAY, fg=BLACK, font=app.font,
                                justify="left", anchor="nw", height=5)
        self.details.pack(fill="x")
        self.details.bind("<Configure>", lambda e: self.details.config(wraplength=e.width - 10))

    def fit_columns(self, event):
        total = sum(self.weights.values())
        for col, weight in self.weights.items():
            self.tree.column(col, width=max(self.app.px(40), int(event.width * weight / total)))

    # ---- background work ----

    def run_task(self, work, done, text):
        self.set_busy(True, text)

        def worker():
            try:
                result, error = work(), None
            except Exception as exc:
                result, error = None, exc
            self.app.events.put(lambda: self._finish(done, result, error))

        threading.Thread(target=worker, daemon=True).start()

    def _finish(self, done, result, error):
        if not self.winfo_exists():
            return
        self.set_busy(False)
        done(result, error)

    def set_busy(self, busy, text=None):
        self.busy = busy
        for b in (self.off_btn, self.on_btn, self.suggest_btn, self.end_btn, self.rescan_btn):
            b.config(state="disabled" if busy else "normal")
        self.config(cursor="watch" if busy else "")
        if busy:
            self.progress.config(mode="indeterminate")
            self.progress.start(12)
        else:
            self.progress.stop()
            self.progress.config(mode="determinate", value=0)
        if text:
            self.status.config(text=text)

    def ensure_admin(self, items):
        if not any(startup_needs_admin(i) for i in items) or self.backend.is_admin():
            return True
        if messagebox.askyesno("Startup Programs", "Changing services, scheduled tasks and programs that start "
                               "for all users needs administrator rights.\n\nRestart Driver Checker as administrator?",
                               parent=self):
            if self.backend.relaunch_as_admin():
                self.app.destroy()
        return False

    # ---- scanning ----

    def scan(self):
        if self.busy:
            return

        def done(items, error):
            if error:
                self.status.config(text="Scan stopped.")
                messagebox.showerror("Startup Programs", str(error), parent=self)
                return
            for item in items:
                item["Advice"], item["Reason"] = startup_advice(item)
            self.items = items
            self.refresh()
            self.status.config(text="Done. Bold blue items are safe to turn off. "
                                    "Changes take effect the next time you sign in.")

        self.run_task(self.backend.list_startup, done,
                      "Looking at sign-in apps, startup folders, scheduled tasks and services...")

    # ---- list ----

    def visible(self, item):
        f = self.filter_var.get()
        if f == "suggested":
            return item["Enabled"] and item["Advice"] == ADVICE_OFF
        if f == "running":
            return item.get("Running")
        if f == "online":
            return (item.get("Connections") or 0) > 0
        return True

    def refresh(self):
        selected = set(self.tree.selection())
        self.tree.delete(*self.tree.get_children())
        order = {ADVICE_OFF: 0, ADVICE_CHOICE: 1, ADVICE_KEEP: 2}

        def sort_key(pair):
            item = pair[1]
            return (not item["Enabled"], order.get(item["Advice"], 3), -(item.get("Connections") or 0),
                    (item.get("Name") or "").lower())

        for i, item in sorted(enumerate(self.items), key=sort_key):
            if not self.visible(item):
                continue
            conns = item.get("Connections") or 0
            running = f"Online ({conns} link{'s' if conns > 1 else ''})" if conns else ("Running" if item.get("Running") else "")
            if not item["Enabled"]:
                tag = "off"
            elif item["Advice"] == ADVICE_OFF:
                tag = "suggest"
            else:
                tag = "normal"
            self.tree.insert("", "end", iid=str(i), tags=(tag,), values=(
                "On" if item["Enabled"] else "Off", item.get("Name") or "-", item.get("Publisher") or "Unknown",
                item.get("Kind"), when_text(item.get("When")), running, item["Advice"]))
        for iid in selected:
            if self.tree.exists(iid):
                self.tree.selection_add(iid)

        on = [i for i in self.items if i["Enabled"]]
        suggested = [i for i in on if i["Advice"] == ADVICE_OFF]
        online = [i for i in self.items if (i.get("Connections") or 0) > 0]
        hidden = [i for i in self.items if i.get("Kind") in (KIND_TASK, KIND_SERVICE)]
        self.summary.config(text=f"{len(self.items)} startup items   |   {len(on)} turned on   |   "
                                 f"{len(suggested)} suggested to turn off   |   {len(online)} using the internet now   |   "
                                 f"{len(hidden)} that Task Manager doesn't show")
        self.suggest_btn.config(state="normal" if suggested and not self.busy else "disabled")

    def selected_items(self):
        return [self.items[int(iid)] for iid in self.tree.selection()]

    def show_details(self):
        items = self.selected_items()
        if not items:
            return
        item = items[0]
        lines = [f"{item.get('Name')}  -  {item.get('Publisher') or 'unknown publisher'}"
                 + (f"  ({item['Description']})" if item.get("Description") else "")]
        where = item.get("Source") or ""
        if item.get("Kind") == KIND_TASK:
            where += "  (Task Manager doesn't show this)"
        elif item.get("Kind") == KIND_SERVICE:
            where += f"  (service name: {item.get('Service')}; Task Manager doesn't show this)"
        lines.append(f"Starts from: {where}")
        lines.append(f"Runs: {item.get('Command') or '-'}")
        conns = item.get("Connections") or 0
        if conns:
            lines.append(f"Running now with {conns} open internet connection(s). This can use bandwidth during games.")
        elif item.get("Running"):
            lines.append("Running now, but not using the internet at the moment.")
        lines.append(f"{item['Advice']}: {item['Reason']}")
        if item.get("Kind") == KIND_SERVICE:
            lines.append("Turning off a service sets it to start only when needed. Turning it on restores how it was.")
        if len(items) > 1:
            lines.append(f"({len(items)} items picked)")
        self.details.config(text="\n".join(lines))

    # ---- actions ----

    def change(self, items, enabled, then=None):
        items = [i for i in items if i["Enabled"] != enabled]
        if not items or self.busy or not self.ensure_admin(items):
            return

        def work():
            problems = []
            for item in items:
                try:
                    self.backend.set_startup(item, enabled)
                    item["Enabled"] = enabled
                except Exception as error:
                    problems.append(f"{item.get('Name')}: {error}")
            return problems

        def done(problems, error):
            self.refresh()
            if error or problems:
                messagebox.showwarning("Startup Programs", "Some items didn't change:\n\n"
                                       + "\n".join(problems or [str(error)]), parent=self)
            word = "on" if enabled else "off"
            self.status.config(text=f"Turned {word} {len(items) - len(problems or [])} item(s). "
                                    "This takes effect the next time you sign in.")
            if then:
                then()

        self.run_task(work, done, "Turning on..." if enabled else "Turning off...")

    def change_selected(self, enabled):
        items = self.selected_items()
        if not items:
            messagebox.showinfo("Startup Programs", "Pick one or more items in the list first.", parent=self)
            return
        keep = [i for i in items if not enabled and i["Advice"] == ADVICE_KEEP and i["Enabled"]]
        if keep and not messagebox.askyesno("Startup Programs", "These are marked Keep:\n\n"
                                            + "\n".join(f"  -  {i['Name']}: {i['Reason']}" for i in keep)
                                            + "\n\nTurn them off anyway?", parent=self):
            return
        self.change(items, enabled, then=(lambda: self.offer_end(items)) if not enabled else None)

    def toggle_selected(self):
        items = self.selected_items()
        if items:
            self.change_selected(not items[0]["Enabled"])

    def turn_off_suggested(self):
        items = [i for i in self.items if i["Enabled"] and i["Advice"] == ADVICE_OFF]
        if not items:
            return
        names = "\n".join(f"  -  {i['Name']}" for i in items[:15])
        if len(items) > 15:
            names += f"\n  ...and {len(items) - 15} more"
        if messagebox.askyesno("Startup Programs", f"Turn off {len(items)} item(s) that don't need to start "
                               f"with Windows?\n\n{names}\n\nYou can turn any of them back on later.", parent=self):
            self.change(items, False, then=lambda: self.offer_end(items))

    def offer_end(self, items):
        running = [i for i in items if not i["Enabled"] and i.get("Running")]
        # Never close game launchers on their own: that can log you out or break a running game
        launchers = [i for i in running if is_game_launcher(i)]
        running = [i for i in running if not is_game_launcher(i)]
        note = ""
        if launchers:
            note = ("\n\nLeft open (close these yourself when you're done playing): "
                    + ", ".join(i["Name"] for i in launchers))
        if not running:
            if launchers:
                self.status.config(text="Turned off. Game launchers stay open until you close them.")
            return
        names = "\n".join(f"  -  {i['Name']}" for i in running)
        if messagebox.askyesno("Startup Programs", f"These are running right now:\n\n{names}\n\n"
                               "Close them now too? This frees up your network and memory right away. "
                               "Save any work in them first." + note, parent=self):
            self.end(running)

    def end_selected(self):
        items = [i for i in self.selected_items() if i.get("Running")]
        if not items:
            messagebox.showinfo("Startup Programs", "Pick something that's running now.", parent=self)
            return
        keep = [i for i in items if i["Advice"] == ADVICE_KEEP]
        launchers = [i for i in items if is_game_launcher(i)]
        warning = ""
        if keep:
            warning += "These are marked Keep: " + ", ".join(i["Name"] for i in keep) + ".\n\n"
        if launchers:
            warning += ("Closing a game launcher while it's open can log you out or break a game that's "
                        "running. Close your games first.\n\n")
        names = "\n".join(f"  -  {i['Name']}" for i in items)
        if not messagebox.askyesno("Startup Programs", f"Close these now?\n\n{names}\n\n{warning}"
                                   "Save any work in them first.", parent=self):
            return
        self.end(items)

    def end(self, items):
        if self.busy or not self.ensure_admin([i for i in items if i.get("Kind") == KIND_SERVICE]):
            return

        def work():
            problems = []
            for item in items:
                try:
                    self.backend.end_startup(item)
                    item.update(Running=False, Connections=0)
                except Exception as error:
                    problems.append(f"{item.get('Name')}: {error}")
            return problems

        def done(problems, error):
            self.refresh()
            if error or problems:
                messagebox.showwarning("Startup Programs", "Some programs didn't close:\n\n"
                                       + "\n".join(problems or [str(error)]), parent=self)
            self.status.config(text=f"Closed {len(items) - len(problems or [])} program(s).")

        self.run_task(work, done, "Closing...")

    def show_menu(self, event):
        if event.type == tk.EventType.ButtonPress:
            row = self.tree.identify_row(event.y)
            x, y = event.x_root, event.y_root
            if row and row not in self.tree.selection():
                self.tree.selection_set(row)
        else:
            sel = self.tree.selection()
            row = sel[0] if sel else ""
            bbox = self.tree.bbox(row) if row else None
            x = self.tree.winfo_rootx() + (bbox[0] + 40 if bbox else 40)
            y = self.tree.winfo_rooty() + (bbox[1] + bbox[3] if bbox else 40)
        if not row:
            return
        item = self.items[int(row)]
        state = "disabled" if self.busy else "normal"
        app = self.app
        menu = tk.Menu(self, tearoff=0, bg=GRAY, fg=BLACK, activebackground=NAVY, activeforeground=WHITE,
                       disabledforeground=DARK, font=app.font, relief="raised", bd=2)
        if item["Enabled"]:
            menu.add_command(label="Turn off at startup", font=app.font_bold, state=state,
                             command=lambda: self.change_selected(False))
        else:
            menu.add_command(label="Turn on at startup", font=app.font_bold, state=state,
                             command=lambda: self.change_selected(True))
        menu.add_command(label="End it now", state=state if item.get("Running") else "disabled",
                         command=self.end_selected)
        menu.add_separator()
        menu.add_command(label="Open file location", state="normal" if item.get("Path") and not item.get("Missing") else "disabled",
                         command=lambda: self.backend.open_location(item["Path"]))
        menu.add_command(label="Search online", command=lambda: self.search_online(item))
        menu.add_command(label="Copy command", command=lambda: self.copy(item.get("Command") or ""))
        try:
            menu.tk_popup(x, y)
        finally:
            menu.grab_release()
        return "break"

    def search_online(self, item):
        exe = os.path.basename(str(item.get("Path") or "").replace("\\", "/"))
        query = f"what is {item.get('Name')} {exe} startup".strip()
        url = "https://www.bing.com/search?q=" + quote(query)
        if self.backend.demo:
            messagebox.showinfo("Startup Programs", f"Demo mode: this would open\n{url}", parent=self)
        else:
            webbrowser.open(url)

    def copy(self, text):
        self.clipboard_clear()
        self.clipboard_append(text)
        self.status.config(text="Copied.")


class WindowsBackend(StartupMixin):
    demo = False

    def run(self, script):
        result = subprocess.run(
            _ps_args(script), capture_output=True, text=True,
            encoding="utf-8", errors="replace", creationflags=NO_WINDOW,
        )
        if result.returncode != 0:
            raise RuntimeError(_clean_ps_error(result.stderr))
        out = result.stdout.strip()
        return _as_list(json.loads(out)) if out else []

    def list_devices(self):
        devices = self.run(DEVICES_SCRIPT)
        for d in devices:
            d["HardwareIDs"] = [x for x in _as_list(d.get("HardwareIDs")) if x]
            d["CompatibleIDs"] = [x for x in _as_list(d.get("CompatibleIDs")) if x]
        return devices

    def find_updates(self):
        try:
            return self.run(SEARCH_SCRIPT)
        except RuntimeError as error:
            raise RuntimeError(
                f"Windows Update didn't answer: {error}\n\n"
                "Make sure you're online and the Windows Update service is turned on."
            )

    def install(self, update_ids, restore_point, on_event):
        ids = [i for i in update_ids if GUID_RE.match(i)]
        script = (INSTALL_SCRIPT
                  .replace("__IDS__", ",".join(f"'{i}'" for i in ids) or "''")
                  .replace("__RESTORE__", "$true" if restore_point else "$false"))
        proc = subprocess.Popen(
            _ps_args(script), stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
            text=True, encoding="utf-8", errors="replace", creationflags=NO_WINDOW,
        )
        other = []
        for line in proc.stdout:
            line = line.strip()
            if line.startswith("{"):
                try:
                    on_event(json.loads(line))
                    continue
                except json.JSONDecodeError:
                    pass
            if line:
                other.append(line)
        if proc.wait() != 0:
            raise RuntimeError(_clean_ps_error("\n".join(other)))

    def is_admin(self):
        try:
            return bool(ctypes.windll.shell32.IsUserAnAdmin())
        except Exception:
            return False

    def relaunch_as_admin(self):
        """Asks Windows to restart this program with admin rights. True if it started."""
        if getattr(sys, "frozen", False):
            exe, params = sys.executable, subprocess.list2cmdline(sys.argv[1:])
        else:
            exe = sys.executable.replace("python.exe", "pythonw.exe")
            if not os.path.exists(exe):
                exe = sys.executable
            params = subprocess.list2cmdline([os.path.abspath(sys.argv[0])] + sys.argv[1:])
        code = ctypes.windll.shell32.ShellExecuteW(None, "runas", exe, params, None, 1)
        return code > 32

    def open_device_manager(self):
        os.startfile("devmgmt.msc")

    def open_device_properties(self, device_id):
        subprocess.Popen(["rundll32.exe", "devmgr.dll,DeviceProperties_RunDLL", "/DeviceID", device_id])

    def reinstall_device(self, device_id):
        """Removes the device, then has Windows detect it and set it up again."""
        for args in (["pnputil", "/remove-device", device_id], ["pnputil", "/scan-devices"]):
            result = subprocess.run(args, capture_output=True, text=True, errors="replace", creationflags=NO_WINDOW)
            if result.returncode not in (0, 3010):  # 3010 = restart needed
                lines = (result.stdout or result.stderr or "").strip().splitlines()
                raise RuntimeError(lines[-1] if lines else "pnputil failed.")
        time.sleep(3)  # give Windows a moment to finish setting the device up

    def latest_driver(self, vendor, card_name):
        if vendor == "NVIDIA":
            return latest_nvidia(card_name)
        if vendor == "AMD":
            return latest_amd()
        if vendor == "Intel":
            return latest_intel()
        raise LookupError("Unknown graphics maker.")

    def create_restore_point(self):
        try:
            out = self.run(RESTORE_SCRIPT)
            return out[0] if out else {"Ok": False, "Error": "no answer"}
        except Exception as error:
            return {"Ok": False, "Error": str(error)}

    def install_nvidia(self, url, restore_point, on_event):
        """Downloads NVIDIA's installer, checks NVIDIA signed it, and runs it silently. Returns the exit code."""
        parsed = urlparse(url)
        if parsed.scheme != "https" or parsed.hostname not in NV_DOWNLOAD_HOSTS:
            raise RuntimeError(f"Refusing to download from an unexpected address: {url}")
        if restore_point:
            on_event({"Stage": "restore-start"})
            result = self.create_restore_point()
            on_event({"Stage": "restore", **result})

        folder = os.path.join(os.environ.get("TEMP") or os.path.expanduser("~"), "DriverChecker")
        os.makedirs(folder, exist_ok=True)
        path = os.path.join(folder, os.path.basename(parsed.path))
        if not os.path.exists(path):
            part = path + ".part"
            request = urllib.request.Request(url, headers=BROWSER_HEADERS)
            with urllib.request.urlopen(request, timeout=60) as response, open(part, "wb") as out:
                total = int(response.headers.get("Content-Length") or 0)
                done = 0
                last = 0
                while True:
                    chunk = response.read(1024 * 1024)
                    if not chunk:
                        break
                    out.write(chunk)
                    done += len(chunk)
                    if done - last >= 8 * 1024 * 1024:
                        last = done
                        on_event({"Stage": "nv-download", "Done": done, "Total": total})
            if total and os.path.getsize(part) != total:
                os.remove(part)
                raise RuntimeError("The download was cut short. Try again.")
            os.replace(part, path)

        on_event({"Stage": "nv-verify"})
        sig = self.run(SIGNATURE_SCRIPT.replace("__PATH__", path.replace("'", "''")))
        sig = sig[0] if sig else {}
        if sig.get("Status") != "Valid" or "NVIDIA Corporation" not in (sig.get("Signer") or ""):
            os.remove(path)
            raise RuntimeError("The download isn't signed by NVIDIA, so it was deleted and not installed.")

        on_event({"Stage": "nv-install"})
        code = subprocess.run([path, "-s", "-noreboot"]).returncode
        try:
            os.remove(path)  # frees about 1 GB
        except OSError:
            pass
        return code

    def amd_software_version(self, device_id):
        """AMD stores its Adrenalin version (like 26.11.2) next to the driver settings."""
        try:
            out = self.run(AMD_VERSION_SCRIPT.replace("__ID__", device_id.replace("'", "''")))
            return out[0] if out and out[0] else None
        except Exception:
            return None


# --------------------------------------------------------------------------
# Demo backend: fake data so you can try the window on any computer
# --------------------------------------------------------------------------

class DemoBackend(DemoStartupMixin):
    demo = True

    def __init__(self):
        self.installed = set()

    def list_devices(self):
        time.sleep(1.0)

        def dev(name, cls, maker, version, date, hwid, err=0):
            return {"Name": name, "Class": cls, "Maker": maker, "Provider": maker,
                    "Version": version, "Date": date, "DeviceID": hwid + "\\4&1A2B3C&0",
                    "HardwareIDs": [hwid], "CompatibleIDs": [], "ErrorCode": err}

        gpu_ver, gpu_date = ("32.0.15.6614", "2026-10-30") if "u1" in self.installed else ("31.0.15.3623", "2025-06-12")
        if "nv" in self.installed:
            gpu_ver, gpu_date = "32.0.16.2140", "2026-11-24"
        wifi_ver, wifi_date = ("23.110.0.5", "2026-09-02") if "u2" in self.installed else ("22.200.0.6", "2024-03-14")
        return [
            dev("NVIDIA GeForce RTX 4060", "DISPLAY", "NVIDIA", gpu_ver, gpu_date, "PCI\\VEN_10DE&DEV_2882"),
            dev("Intel(R) UHD Graphics 770", "DISPLAY", "Intel Corporation", "31.0.101.5186", "2026-01-22", "PCI\\VEN_8086&DEV_4680"),
            dev("Intel(R) Wi-Fi 6E AX211 160MHz", "NET", "Intel Corporation", wifi_ver, wifi_date, "PCI\\VEN_8086&DEV_51F0"),
            dev("Realtek PCIe 2.5GbE Family Controller", "NET", "Realtek", "10.68.815.2023", "2025-08-15", "PCI\\VEN_10EC&DEV_8125"),
            dev("Realtek High Definition Audio", "MEDIA", "Realtek", "6.0.9600.1", "2025-11-03", "HDAUDIO\\FUNC_01&VEN_10EC"),
            dev("NVIDIA High Definition Audio", "MEDIA", "NVIDIA", "1.4.0.1", "2024-09-19", "HDAUDIO\\FUNC_01&VEN_10DE"),
            dev("Samsung SSD 990 PRO 2TB", "DISKDRIVE", "(Standard disk drives)", "10.0.26100.1", "2006-06-21", "SCSI\\DiskSamsung_SSD_990"),
            dev("Standard NVM Express Controller", "SCSIADAPTER", "Microsoft", "10.0.26100.2454", "2006-06-21", "PCI\\VEN_144D&DEV_A80C"),
            dev("HID Keyboard Device", "KEYBOARD", "(Standard keyboards)", "10.0.26100.1", "2006-06-21", "HID\\VID_046D&PID_C33F"),
            dev("HID-compliant mouse", "MOUSE", "Microsoft", "10.0.26100.1", "2006-06-21", "HID\\VID_046D&PID_C08B"),
            dev("Intel(R) Bluetooth(R)", "BLUETOOTH", "Intel Corporation", "23.60.0.1", "2024-05-27", "USB\\VID_8087&PID_0033"),
            dev("USB Root Hub (USB 3.0)", "USB", "(Standard USB HUBs)", "10.0.26100.1", "2006-06-21", "USB\\ROOT_HUB30"),
            dev("Intel(R) Management Engine Interface", "SYSTEM", "Intel", "2406.5.5.0", "2024-04-11", "PCI\\VEN_8086&DEV_7AE8"),
            dev("Intel(R) Management Engine WMI Provider", "SYSTEM", "Intel", "2435.5.12.0", "2026-05-06", "PCI\\VEN_8086&DEV_7AEB")
            if "u4" in self.installed else
            dev("PCI Simple Communications Controller", None, None, None, None, "PCI\\VEN_8086&DEV_7AEB", err=28),
            dev("Logitech BRIO", "CAMERA", "Logitech", "1.0.85.0", "2025-02-10", "USB\\VID_046D&PID_085E", err=0 if "u3" in self.installed else 43),
            dev("Generic PnP Monitor", "MONITOR", "(Standard monitor types)", "10.0.26100.1", "2006-06-21", "MONITOR\\DEL4321"),
        ]

    def find_updates(self):
        time.sleep(2.0)
        all_updates = [
            {"ID": "u1", "Title": "NVIDIA - Display - 32.0.15.6614", "HardwareID": "PCI\\VEN_10DE&DEV_2882",
             "Model": "NVIDIA GeForce RTX 4060", "Provider": "NVIDIA", "Class": "Display", "Date": "2026-10-30", "SizeMB": 742.3},
            {"ID": "u2", "Title": "Intel Corporation - Net - 23.110.0.5", "HardwareID": "PCI\\VEN_8086&DEV_51F0",
             "Model": "Intel(R) Wi-Fi 6E AX211 160MHz", "Provider": "Intel", "Class": "Net", "Date": "2026-09-02", "SizeMB": 48.1},
            {"ID": "u3", "Title": "Logitech - Camera - 2.3.9.0", "HardwareID": "USB\\VID_046D&PID_085E",
             "Model": "Logitech BRIO", "Provider": "Logitech", "Class": "Camera", "Date": "2026-07-18", "SizeMB": 12.6},
            {"ID": "u4", "Title": "Intel - System - 2435.5.12.0", "HardwareID": "PCI\\VEN_8086&DEV_7AEB",
             "Model": "Intel(R) Management Engine WMI Provider", "Provider": "Intel", "Class": "System", "Date": "2026-05-06", "SizeMB": 3.2},
        ]
        return [u for u in all_updates if u["ID"] not in self.installed]

    def install(self, update_ids, restore_point, on_event):
        if restore_point:
            on_event({"Stage": "restore-start"})
            time.sleep(1.0)
            on_event({"Stage": "restore", "Ok": True})
        titles = {u["ID"]: u["Title"] for u in self.find_updates()}
        total = len(update_ids)
        for i, uid in enumerate(update_ids, 1):
            on_event({"Stage": "download", "Index": i, "Total": total, "Title": titles.get(uid, uid)})
            time.sleep(1.0)
            on_event({"Stage": "install", "Index": i, "Total": total, "Title": titles.get(uid, uid)})
            time.sleep(1.0)
            self.installed.add(uid)
            on_event({"Stage": "done", "Index": i, "Total": total, "Title": titles.get(uid, uid), "ID": uid, "Result": 2})
        on_event({"Stage": "finished", "Total": total, "Reboot": "u1" in update_ids})

    def is_admin(self):
        return True

    def relaunch_as_admin(self):
        return False

    def open_device_manager(self):
        messagebox.showinfo(APP_NAME, "Demo mode: this would open Device Manager.")

    def open_device_properties(self, device_id):
        messagebox.showinfo(APP_NAME, f"Demo mode: this would open the Device Manager page for\n{device_id}")

    def reinstall_device(self, device_id):
        time.sleep(1.5)

    def latest_driver(self, vendor, card_name):
        time.sleep(0.5)
        if vendor == "NVIDIA":
            return {"Latest": "621.40", "Date": "2026-11-24", "Url": "https://www.nvidia.com/en-us/drivers/details/288690/",
                    "Download": "https://us.download.nvidia.com/Windows/621.40/621.40-desktop-win10-win11-64bit-international-dch-whql.exe",
                    "Size": "1.04 GB"}
        if vendor == "Intel":
            return {"Latest": "32.0.101.8629", "Date": None, "Url": INTEL_DRIVERS_URL}
        raise LookupError("Demo mode has no data for this maker.")

    def amd_software_version(self, device_id):
        return None

    def install_nvidia(self, url, restore_point, on_event):
        if restore_point:
            on_event({"Stage": "restore-start"})
            time.sleep(0.5)
            on_event({"Stage": "restore", "Ok": True})
        total = 1040 * 1024 * 1024
        for i in range(1, 11):
            time.sleep(0.25)
            on_event({"Stage": "nv-download", "Done": total * i // 10, "Total": total})
        on_event({"Stage": "nv-verify"})
        time.sleep(0.5)
        on_event({"Stage": "nv-install"})
        time.sleep(1.5)
        self.installed.add("nv")
        return 0


# --------------------------------------------------------------------------
# Data helpers
# --------------------------------------------------------------------------

def merge_updates(devices, updates):
    """Attaches each Windows Update driver to the devices it was made for."""
    for d in devices:
        d["Update"] = None
        d["_ids"] = {x.lower() for x in d.get("HardwareIDs", []) + d.get("CompatibleIDs", [])}

    rows = list(devices)
    for u in updates:
        hwid = (u.get("HardwareID") or "").lower()
        model = (u.get("Model") or "").lower()
        matches = [d for d in devices if hwid and hwid in d["_ids"]]
        if not matches and model:
            matches = [d for d in devices if (d.get("Name") or "").lower() == model]
        for d in matches:
            d["Update"] = u
        if not matches:
            # An update for hardware Windows sees but we couldn't pin to one device
            rows.append({
                "Name": u.get("Model") or u.get("Title"), "Class": u.get("Class"),
                "Maker": u.get("Provider"), "Provider": None, "Version": None, "Date": None,
                "DeviceID": u.get("HardwareID") or "", "HardwareIDs": [], "CompatibleIDs": [],
                "ErrorCode": 0, "Update": u, "_ids": set(),
            })
    return rows


def device_status(d, checked):
    code = d.get("ErrorCode") or 0
    if d.get("Update"):
        return ST_UPDATE
    if (d.get("Gpu") or {}).get("Newer"):
        return ST_MAKER
    if code == 28:
        return ST_NODRIVER
    if code in (22, 29):
        return ST_DISABLED
    if code:
        return ST_PROBLEM
    return ST_OK if checked else ST_UNKNOWN


# Windows' internal device groups, in plain words
TYPE_NAMES = {
    "AUDIOENDPOINT": "Speaker / mic", "AUDIOPROCESSINGOBJECT": "Audio effects", "MEDIA": "Sound",
    "BATTERY": "Battery", "BIOMETRIC": "Fingerprint / face", "BLUETOOTH": "Bluetooth",
    "CAMERA": "Camera", "COMPUTE": "AI chip", "COMPUTEACCELERATOR": "AI chip", "DISKDRIVE": "Disk",
    "DISPLAY": "Graphics", "EXTENSION": "Driver add-on", "FIRMWARE": "Firmware",
    "HDC": "Storage controller", "SCSIADAPTER": "Storage controller", "HIDCLASS": "Input device",
    "IMAGE": "Scanner / camera", "KEYBOARD": "Keyboard", "MONITOR": "Monitor", "MOUSE": "Mouse / touchpad",
    "NET": "Network", "NETSERVICE": "Network", "NETTRANS": "Network", "NETCLIENT": "Network",
    "PORTS": "Ports", "PRINTER": "Printer", "PRINTQUEUE": "Printer", "PROCESSOR": "Processor",
    "SECURITYDEVICES": "Security chip", "SENSOR": "Sensor", "SMARTCARDREADER": "Card reader",
    "SOFTWARECOMPONENT": "Software part", "SOFTWAREDEVICE": "Software device", "SYSTEM": "System",
    "UCM": "USB-C", "USB": "USB", "USBDEVICE": "USB", "VOLUME": "Storage", "VOLUMESNAPSHOT": "Storage",
    "WPD": "Phone / portable", "MTD": "Memory card", "SDHOST": "Card reader", "MEMORYTECHNOLOGYDRIVER": "Memory card",
}


def type_name(device_class):
    if not device_class:
        return "-"
    return TYPE_NAMES.get(device_class.upper().replace(" ", ""), device_class.title())


def age_text(date_text):
    if not date_text:
        return "unknown"
    try:
        days = (datetime.now() - datetime.strptime(date_text, "%Y-%m-%d")).days
    except ValueError:
        return "unknown"
    if days < 60:
        return f"{days} days"
    if days < 730:
        return f"{days // 30} months"
    return f"{days / 365.25:.0f} years"


def gpu_vendor(d):
    ids = " ".join([d.get("DeviceID") or ""] + d.get("HardwareIDs", [])).upper()
    for key, (name, url) in GPU_VENDORS.items():
        if key in ids:
            return name, url
    return None, None


def nvidia_version(windows_version):
    """Turns a Windows-style NVIDIA version (32.0.15.6614) into NVIDIA's format (566.14)."""
    parts = (windows_version or "").split(".")
    if len(parts) < 4:
        return windows_version
    digits = (parts[2] + parts[3])[-5:]
    return f"{digits[:3]}.{digits[3:]}"


# --------------------------------------------------------------------------
# Graphics check: asks NVIDIA, AMD and Intel for their newest driver
# --------------------------------------------------------------------------

BROWSER_HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
                  "(KHTML, like Gecko) Chrome/130.0 Safari/537.36",
    "Accept": "text/html,application/xhtml+xml,application/xml,application/json;q=0.9,*/*;q=0.8",
    "Accept-Language": "en-US,en;q=0.9",
}
NV_PRODUCTS_URL = "https://www.nvidia.com/Download/API/lookupValueSearch.aspx?TypeID=3"
NV_DRIVER_URL = ("https://gfwsl.geforce.com/services_toolkit/services/com/nvidia/services/AjaxDriverService.php"
                 "?func=DriverManualLookup&psid={psid}&pfid={pfid}&osID=57&languageCode=1033&beta=0"
                 "&isWHQL=1&dltype=-1&dch=1&upCRD=0&qnf=0&sort1=1&numberOfResults=1")
AMD_DRIVERS_URL = "https://www.amd.com/en/support/download/drivers.html"
INTEL_DRIVERS_URL = "https://www.intel.com/content/www/us/en/download/785597/intel-arc-iris-xe-graphics-windows.html"


def fetch(url):
    request = urllib.request.Request(url, headers=BROWSER_HEADERS)
    with urllib.request.urlopen(request, timeout=25) as response:
        return response.read().decode("utf-8", errors="replace")


def version_tuple(text):
    return tuple(int(x) for x in re.findall(r"\d+", text or ""))


def plain_card_name(name):
    name = (name or "").lower().replace("(r)", "").replace("(tm)", "")
    name = re.sub(r"^\s*nvidia\s+", "", name)
    return re.sub(r"\s+", " ", name).strip()


def latest_nvidia(card_name):
    """Finds your card in NVIDIA's product list, then asks NVIDIA's driver search for its newest driver."""
    root = ET.fromstring(fetch(NV_PRODUCTS_URL))
    wanted = plain_card_name(card_name)
    for item in root.iter("LookupValue"):
        if plain_card_name(item.findtext("Name")) == wanted:
            series, product = item.get("ParentID"), item.findtext("Value")
            break
    else:
        raise LookupError(f"NVIDIA's driver search doesn't list '{card_name}'.")
    data = json.loads(fetch(NV_DRIVER_URL.format(psid=series, pfid=product)))
    info = data["IDS"][0]["downloadInfo"]
    date = datetime.strptime(info["ReleaseDateTime"].strip(), "%a %b %d, %Y").strftime("%Y-%m-%d")
    return {"Latest": info["Version"], "Date": date,
            "Url": info.get("DetailsURL") or GPU_VENDORS["VEN_10DE"][1],
            "Name": unquote(info.get("Name") or ""),
            "Download": info.get("DownloadURL"), "Size": info.get("DownloadURLFileSize")}


def latest_amd():
    """Reads the newest Adrenalin version from the installer link on AMD's driver page."""
    page = fetch(AMD_DRIVERS_URL)
    found = re.findall(r"adrenalin-edition-(\d+\.\d+\.\d+)-[a-z]+-(\d{6})", page)
    if not found:
        raise LookupError("AMD's page didn't list a version.")
    version, stamp = max(found, key=lambda f: version_tuple(f[0]))
    return {"Latest": version, "Date": f"20{stamp[:2]}-{stamp[2:4]}-{stamp[4:]}", "Url": AMD_DRIVERS_URL}


def latest_intel():
    """Reads the newest version from Intel's Arc and Iris Xe graphics driver page."""
    page = fetch(INTEL_DRIVERS_URL)
    found = set(re.findall(r"\b(3\d\.0\.101\.\d{4})\b", page))
    if not found:
        raise LookupError("Intel's page didn't list a version.")
    return {"Latest": max(found, key=version_tuple), "Date": None, "Url": INTEL_DRIVERS_URL}


def graphics_cards(devices):
    return [d for d in devices if (d.get("Class") or "").upper() == "DISPLAY" and gpu_vendor(d)[0]]


def check_graphics(devices, backend):
    """Compares each graphics card's driver with the maker's newest one. Keyed by DeviceID."""
    results = {}
    for d in graphics_cards(devices):
        vendor, page = gpu_vendor(d)
        page = INTEL_DRIVERS_URL if vendor == "Intel" else page
        result = {"Vendor": vendor, "Newer": None, "Url": page, "Note": ""}
        installed = d.get("Version") or ""
        try:
            info = backend.latest_driver(vendor, d.get("Name"))
            result.update(info)
            if vendor == "NVIDIA":
                installed = nvidia_version(installed)
                result["Newer"] = version_tuple(info["Latest"]) > version_tuple(installed)
            elif vendor == "Intel":
                parts = version_tuple(installed)
                if len(parts) == 4 and parts[0] < 32 and parts[3] < 3000:
                    result["Note"] = ("This older Intel chip (6th to 10th gen) uses a separate driver "
                                      "that Intel no longer updates often. Windows Update covers it.")
                else:
                    result["Newer"] = version_tuple(info["Latest"]) > parts
            elif vendor == "AMD":
                software = backend.amd_software_version(d.get("DeviceID") or "")
                if software:
                    installed = software
                    result["Newer"] = version_tuple(info["Latest"]) > version_tuple(software)
                elif d.get("Date") and info.get("Date"):
                    # No Adrenalin version on record: compare dates, allowing for build time
                    release = datetime.strptime(info["Date"], "%Y-%m-%d") - timedelta(days=21)
                    result["Newer"] = datetime.strptime(d["Date"], "%Y-%m-%d") < release
                    result["Note"] = "Compared by date, since this PC doesn't record the AMD Software version."
        except urllib.error.HTTPError as error:
            result["Error"] = f"{vendor}'s site turned down the automatic check (error {error.code})."
        except urllib.error.URLError:
            result["Error"] = f"couldn't reach {vendor}'s site. Check your internet connection."
        except Exception as error:
            result["Error"] = str(error) or error.__class__.__name__
        result["Installed"] = installed
        results[d.get("DeviceID")] = result
    return results


# --------------------------------------------------------------------------
# The window
# --------------------------------------------------------------------------

GRAY = "#C0C0C0"
DARK = "#808080"
WHITE = "#FFFFFF"
BLACK = "#000000"
NAVY = "#000080"
RED = "#800000"
GREEN = "#006000"


def pick_font(root):
    from tkinter import font
    families = set(font.families(root))
    for name in ("MS Sans Serif", "Microsoft Sans Serif", "Arial", "Helvetica", "DejaVu Sans"):
        if name in families:
            return name
    return "TkDefaultFont"


class Win31Button(tk.Button):
    def __init__(self, master, **kw):
        kw.setdefault("bg", GRAY)
        kw.setdefault("activebackground", GRAY)
        kw.setdefault("fg", BLACK)
        kw.setdefault("disabledforeground", DARK)
        kw.setdefault("relief", "raised")
        kw.setdefault("bd", 3)
        kw.setdefault("padx", 12)
        kw.setdefault("pady", 3)
        kw.setdefault("highlightthickness", 1)
        kw.setdefault("highlightbackground", BLACK)
        kw.setdefault("highlightcolor", BLACK)
        super().__init__(master, **kw)


class DriverCheckerApp(tk.Tk):
    COLUMNS = ("pick", "status", "device", "class", "version", "date", "update")

    def __init__(self, backend):
        super().__init__()
        self.backend = backend
        self.devices = []
        self.rows = []
        self.checked = False
        self.selected_updates = set()
        self.gpu_results = {}
        self.startup_win = None
        self.busy = False
        self.events = queue.Queue()

        self.title(APP_NAME + (" (demo)" if backend.demo else ""))
        # Windows display scaling (125%, 150%...) enlarges text; scale pixel sizes to match
        self.scale = max(1.0, self.winfo_fpixels("1i") / 96)
        width = min(self.px(1100), int(self.winfo_screenwidth() * 0.92))
        height = min(self.px(700), int(self.winfo_screenheight() * 0.85))
        self.geometry(f"{width}x{height}")
        self.minsize(min(self.px(760), width), min(self.px(480), height))
        if sys.platform == "win32" and (width < self.px(1100) or height < self.px(700)):
            self.state("zoomed")  # small screen: use all of it
        self.configure(bg=GRAY)

        family = pick_font(self)
        self.font = (family, 9)
        self.font_bold = (family, 9, "bold")
        self.font_title = (family, 12, "bold")

        self.restore_var = tk.BooleanVar(value=True)
        self.auto_var = tk.BooleanVar(value=False)
        self.filter_var = tk.StringVar(value="all")

        self._style()
        self._build_menu()
        self._build()
        self.after(100, self._poll)
        self.after(300, self.start_full_scan)

    def px(self, n):
        return int(n * self.scale)

    # ---- look ----

    def _style(self):
        s = ttk.Style(self)
        s.theme_use("clam")
        s.configure("Treeview", background=WHITE, fieldbackground=WHITE, foreground=BLACK,
                    font=self.font, rowheight=self.px(22), borderwidth=0)
        s.map("Treeview", background=[("selected", NAVY)], foreground=[("selected", WHITE)])
        s.configure("Treeview.Heading", background=GRAY, foreground=BLACK, font=self.font_bold,
                    relief="raised", borderwidth=2, padding=(4, 3))
        s.map("Treeview.Heading", background=[("active", GRAY)], relief=[("pressed", "sunken")])
        for orient in ("Vertical", "Horizontal"):
            s.configure(f"{orient}.TScrollbar", background=GRAY, troughcolor="#DFDFDF",
                        arrowcolor=BLACK, bordercolor=BLACK, lightcolor=WHITE, darkcolor=DARK,
                        relief="raised", gripcount=0)
        s.configure("W31.Horizontal.TProgressbar", background=NAVY, troughcolor=WHITE,
                    bordercolor=DARK, lightcolor=NAVY, darkcolor=NAVY, thickness=self.px(14))

    def _build_menu(self):
        opts = dict(bg=GRAY, fg=BLACK, activebackground=NAVY, activeforeground=WHITE,
                    font=self.font, tearoff=0, relief="raised", bd=1)
        bar = tk.Menu(self, **opts)
        file_menu = tk.Menu(bar, **opts)
        file_menu.add_command(label="Scan for Updates", command=self.start_full_scan, accelerator="F5")
        file_menu.add_command(label="Install Checked Updates", command=self.start_install)
        file_menu.add_separator()
        file_menu.add_command(label="Startup Programs", command=self.open_startup)
        file_menu.add_command(label="Open Device Manager", command=self.open_device_manager)
        file_menu.add_separator()
        file_menu.add_command(label="Exit", command=self.destroy)
        bar.add_cascade(label="File", menu=file_menu)

        options = tk.Menu(bar, **opts)
        options.add_checkbutton(label="Create a restore point before installing", variable=self.restore_var)
        options.add_checkbutton(label="Install updates automatically after each scan", variable=self.auto_var)
        bar.add_cascade(label="Options", menu=options)

        help_menu = tk.Menu(bar, **opts)
        help_menu.add_command(label="How It Works", command=self.show_help)
        help_menu.add_command(label="About", command=self.show_about)
        bar.add_cascade(label="Help", menu=help_menu)
        self.config(menu=bar)
        self.bind("<F5>", lambda e: self.start_full_scan())

    def _build(self):
        # Navy title band
        band = tk.Frame(self, bg=NAVY, bd=0)
        band.pack(fill="x")
        tk.Label(band, text="Driver Checker", bg=NAVY, fg=WHITE, font=self.font_title,
                 padx=10, pady=6).pack(side="left")
        tk.Label(band, text="Drivers from Windows Update and your graphics card maker. No ads, no fees.",
                 bg=NAVY, fg=WHITE, font=self.font, padx=10).pack(side="left")
        self.admin_label = tk.Label(band, bg=NAVY, fg=WHITE, font=self.font_bold, padx=10)
        self.admin_label.pack(side="right")
        self._update_admin_label()

        # Toolbar
        bar = tk.Frame(self, bg=GRAY, padx=8, pady=8)
        bar.pack(fill="x")
        self.scan_btn = Win31Button(bar, text="1.  Scan for Updates", font=self.font_bold,
                                    command=self.start_full_scan)
        self.scan_btn.pack(side="left")
        self.install_btn = Win31Button(bar, text="2.  Install Checked", font=self.font_bold,
                                       command=self.start_install, state="disabled")
        self.install_btn.pack(side="left", padx=(8, 0))
        tk.Frame(bar, bg=DARK, width=2, height=self.px(26)).pack(side="left", padx=12)
        self.all_btn = Win31Button(bar, text="Check All", font=self.font, command=self.check_all)
        self.all_btn.pack(side="left")
        self.none_btn = Win31Button(bar, text="Check None", font=self.font, command=self.check_none)
        self.none_btn.pack(side="left", padx=(6, 0))

        # Second row: what to show, plus helper buttons
        row2 = tk.Frame(self, bg=GRAY, padx=8)
        row2.pack(fill="x")
        tk.Label(row2, text="Show:", bg=GRAY, fg=BLACK, font=self.font).pack(side="left", padx=(0, 4))
        for value, label in (("all", "Everything"), ("attention", "Needs attention")):
            tk.Radiobutton(row2, text=label, value=value, variable=self.filter_var, command=self.refresh_list,
                           bg=GRAY, activebackground=GRAY, fg=BLACK, selectcolor=WHITE,
                           font=self.font, highlightthickness=0).pack(side="left", padx=(0, 6))
        self.devmgr_btn = Win31Button(row2, text="Device Manager", font=self.font,
                                      command=self.open_device_manager)
        self.devmgr_btn.pack(side="right")
        self.startup_btn = Win31Button(row2, text="Startup Programs", font=self.font_bold,
                                       command=self.open_startup)
        self.startup_btn.pack(side="right", padx=(0, 6))
        self.gpu_btn = Win31Button(row2, text="Install Graphics Driver", font=self.font,
                                   command=self.check_graphics_now, state="disabled")
        self.gpu_btn.pack(side="right", padx=(0, 6))

        # Summary line
        self.summary = tk.Label(self, text="Starting...", bg=GRAY, fg=BLACK, font=self.font_bold,
                                anchor="w", padx=8, pady=4)
        self.summary.pack(fill="x")

        # Driver list in a sunken well
        well = tk.Frame(self, bg=WHITE, relief="sunken", bd=2)
        well.pack(fill="both", expand=True, padx=8, pady=(6, 0))
        self.tree = ttk.Treeview(well, columns=self.COLUMNS, show="headings", selectmode="browse")
        headings = {"pick": "Install", "status": "Status", "device": "Device", "class": "Type",
                    "version": "Installed", "date": "Driver Date", "update": "Available Update"}
        widths = {"pick": 60, "status": 100, "device": 260, "class": 115, "version": 120, "date": 90, "update": 260}
        for col in self.COLUMNS:
            self.tree.heading(col, text=headings[col], anchor="w")
            self.tree.column(col, width=self.px(widths[col]), minwidth=self.px(40),
                             stretch=False, anchor="center" if col == "pick" else "w")
        self.col_weights = widths
        self.tree.bind("<Configure>", self.fit_columns)
        self.tree.tag_configure("update", foreground=NAVY, font=self.font_bold)
        self.tree.tag_configure("problem", foreground=RED)
        self.tree.tag_configure("ok", foreground=BLACK)
        self.tree.tag_configure("dim", foreground=DARK)
        vsb = ttk.Scrollbar(well, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=vsb.set)
        vsb.pack(side="right", fill="y")
        self.tree.pack(side="left", fill="both", expand=True)
        self.tree.bind("<<TreeviewSelect>>", lambda e: self.show_details())
        self.tree.bind("<Button-1>", self.on_click)
        self.tree.bind("<Double-1>", lambda e: self.toggle_selected())
        self.tree.bind("<space>", lambda e: self.toggle_selected())
        self.tree.bind("<Button-3>", self.show_row_menu)
        self.tree.bind("<Shift-F10>", self.show_row_menu)
        try:
            self.tree.bind("<App>", self.show_row_menu)  # the keyboard's menu key (Windows)
        except tk.TclError:
            pass

        # Details box
        box = tk.LabelFrame(self, text=" Details ", bg=GRAY, fg=BLACK, font=self.font_bold,
                            relief="groove", bd=2, padx=8, pady=4)
        box.pack(fill="x", padx=8, pady=6, side="bottom", before=well)
        self.details = tk.Label(box, text="Pick a device in the list to see more about it.",
                                bg=GRAY, fg=BLACK, font=self.font, justify="left", anchor="nw", height=5)
        self.details.pack(fill="x")
        self.details.bind("<Configure>", lambda e: self.details.config(wraplength=e.width - 10))

        # Status bar
        status = tk.Frame(self, bg=GRAY, padx=4, pady=4)
        status.pack(fill="x", side="bottom", before=box)
        self.status = tk.Label(status, text="Ready", bg=GRAY, fg=BLACK, font=self.font,
                               relief="sunken", bd=1, anchor="w", padx=6)
        self.status.pack(side="left", fill="x", expand=True)
        self.progress = ttk.Progressbar(status, style="W31.Horizontal.TProgressbar",
                                        length=self.px(200), mode="determinate")
        self.progress.pack(side="right", padx=(6, 0))

    def fit_columns(self, event):
        """Shares the list's width between the columns so none spill off the edge."""
        total = sum(self.col_weights.values())
        for col, weight in self.col_weights.items():
            self.tree.column(col, width=max(self.px(40), int(event.width * weight / total)))

    def _update_admin_label(self):
        if self.backend.is_admin():
            self.admin_label.config(text="Administrator")
        else:
            self.admin_label.config(text="Not administrator")

    # ---- background work ----

    def run_task(self, work, done, status_text, progress_mode="indeterminate"):
        """Runs work() on a thread; calls done(result, error) on the UI thread."""
        self.set_busy(True, status_text, progress_mode)

        def worker():
            try:
                result, error = work(), None
            except Exception as exc:
                result, error = None, exc
            self.events.put(lambda: (self.set_busy(False), done(result, error)))

        threading.Thread(target=worker, daemon=True).start()

    def _poll(self):
        try:
            while True:
                self.events.get_nowait()()
        except queue.Empty:
            pass
        self.after(100, self._poll)

    def set_busy(self, busy, text=None, progress_mode="indeterminate"):
        self.busy = busy
        state = "disabled" if busy else "normal"
        for b in (self.scan_btn, self.all_btn, self.none_btn):
            b.config(state=state)
        self.gpu_btn.config(state="disabled" if busy or not graphics_cards(self.rows) else "normal")
        self.install_btn.config(state="disabled" if busy or not self.selected_updates else "normal")
        self.config(cursor="watch" if busy else "")
        if busy:
            self.progress.config(mode=progress_mode, value=0)
            if progress_mode == "indeterminate":
                self.progress.start(12)
        else:
            self.progress.stop()
            self.progress.config(mode="determinate", value=0)
        if text:
            self.status.config(text=text)

    # ---- scanning ----

    def start_full_scan(self):
        if self.busy:
            return

        def work():
            devices = self.backend.list_devices()
            self.events.put(lambda: self._show_devices(devices))
            self.events.put(lambda: self.status.config(
                text="Asking Windows Update for drivers made for your hardware. This can take a minute or two..."))
            updates = self.backend.find_updates()
            gpu = {}
            if graphics_cards(devices):
                self.events.put(lambda: self.status.config(
                    text="Asking NVIDIA, AMD and Intel for their newest graphics drivers..."))
                gpu = check_graphics(devices, self.backend)
            return devices, updates, gpu

        self.run_task(work, self._scan_done, "Reading the drivers on this PC...")

    def _show_devices(self, devices):
        self.devices = devices
        self.rows = merge_updates(devices, [])
        self.checked = False
        self.refresh_list()

    def _scan_done(self, result, error):
        if error:
            self.status.config(text="Scan stopped.")
            messagebox.showerror(APP_NAME, str(error))
            return
        devices, updates, gpu = result
        self.devices = devices
        self.gpu_results = gpu
        self.rows = merge_updates(devices, updates)
        self.checked = True
        self.selected_updates = {u["ID"] for u in updates}
        self.refresh_list()
        count = len(updates)
        makers = sorted({g["Vendor"] for g in gpu.values() if g.get("Newer")})
        maker_note = (f" {' and '.join(makers)} also {'have' if len(makers) > 1 else 'has'} a newer graphics driver: "
                      "click Install Graphics Driver.") if makers else ""
        if count:
            self.status.config(text=f"Found {count} driver update(s). Uncheck any you want to skip, then click Install Checked." + maker_note)
        elif makers:
            self.status.config(text="Windows Update has nothing newer." + maker_note)
        else:
            self.status.config(text="Windows Update has no newer drivers for this PC. You're up to date.")
        self.install_btn.config(state="normal" if self.selected_updates else "disabled")
        if count and self.auto_var.get():
            self.start_install(confirm=False)

    # ---- list ----

    def refresh_list(self):
        selected = self.tree.selection()
        self.tree.delete(*self.tree.get_children())

        def sort_key(d):
            return (STATUS_ORDER.index(device_status(d, self.checked)),
                    (d.get("Class") or "~").upper(), (d.get("Name") or "").lower())

        for d in self.rows:
            d["Gpu"] = self.gpu_results.get(d.get("DeviceID"))
        shown = 0
        for i, d in sorted(enumerate(self.rows), key=lambda x: sort_key(x[1])):
            status = device_status(d, self.checked)
            if self.filter_var.get() == "attention" and status not in NEEDS_ATTENTION:
                continue
            u = d.get("Update")
            pick = ("[X]" if u["ID"] in self.selected_updates else "[ ]") if u else ""
            version = d.get("Version") or "-"
            if version != "-" and gpu_vendor(d)[0] == "NVIDIA" and (d.get("Class") or "").upper() == "DISPLAY":
                version = nvidia_version(version)
            update_text = ""
            if u:
                update_text = u.get("Title") or "Update"
                if u.get("Date"):
                    update_text += f"  ({u['Date']})"
            elif status == ST_MAKER:
                g = d["Gpu"]
                update_text = f"{g['Vendor']} {g['Latest']}" + (f"  ({g['Date']})" if g.get("Date") else "") + " - from maker"
            elif d.get("Gpu"):
                g = d["Gpu"]
                if g.get("Error"):
                    update_text = f"Couldn't check {g['Vendor']}'s site"
                elif g.get("Newer") is False:
                    update_text = f"Newest from {g['Vendor']} ({g['Latest']})"
            tag = {ST_UPDATE: "update", ST_MAKER: "update", ST_PROBLEM: "problem", ST_NODRIVER: "problem",
                   ST_DISABLED: "dim"}.get(status, "ok")
            self.tree.insert("", "end", iid=str(i), tags=(tag,), values=(
                pick, status, d.get("Name") or "-", type_name(d.get("Class") or (u or {}).get("Class")),
                version, d.get("Date") or "-", update_text))
            shown += 1

        for iid in selected:
            if self.tree.exists(iid):
                self.tree.selection_set(iid)
                self.tree.see(iid)
        self._update_summary()
        self.gpu_btn.config(state="normal" if graphics_cards(self.rows) and not self.busy else "disabled")
        if not shown and self.rows:
            self.details.config(text="Nothing needs your attention. Pick 'Everything' to see all drivers.")

    def _update_summary(self):
        updates = {d["Update"]["ID"] for d in self.rows if d.get("Update")}
        problems = sum(1 for d in self.rows if (d.get("ErrorCode") or 0) not in (0, 22, 29))
        drivers = sum(1 for d in self.rows if d.get("Version"))
        parts = [f"{drivers} drivers installed"]
        if self.checked:
            parts.append(f"{len(updates)} update(s) ready" if updates else "no Windows Update drivers")
        else:
            parts.append("updates not checked yet")
        makers = sum(1 for g in self.gpu_results.values() if g.get("Newer"))
        if makers:
            parts.append(f"{makers} graphics update(s) from maker")
        parts.append(f"{problems} device problem(s)" if problems else "no device problems")
        self.summary.config(text="   |   ".join(parts))

    def on_click(self, event):
        if self.tree.identify_region(event.x, event.y) != "cell":
            return
        if self.tree.identify_column(event.x) == "#1":
            row = self.tree.identify_row(event.y)
            if row:
                self.tree.selection_set(row)
                self.toggle_row(row)
                return "break"

    def toggle_selected(self):
        for iid in self.tree.selection():
            self.toggle_row(iid)

    def toggle_row(self, iid):
        if self.busy:
            return
        u = self.rows[int(iid)].get("Update")
        if not u:
            return
        if u["ID"] in self.selected_updates:
            self.selected_updates.discard(u["ID"])
        else:
            self.selected_updates.add(u["ID"])
        self.refresh_list()
        self.install_btn.config(state="normal" if self.selected_updates else "disabled")

    def show_row_menu(self, event):
        if event.type == tk.EventType.ButtonPress:
            row = self.tree.identify_row(event.y)
            x, y = event.x_root, event.y_root
        else:  # keyboard: menu key or Shift+F10
            sel = self.tree.selection()
            row = sel[0] if sel else ""
            bbox = self.tree.bbox(row) if row else None
            x = self.tree.winfo_rootx() + (bbox[0] + 40 if bbox else 40)
            y = self.tree.winfo_rooty() + (bbox[1] + bbox[3] if bbox else 40)
        if not row:
            return
        self.tree.selection_set(row)
        self.tree.focus(row)
        d = self.rows[int(row)]
        status = device_status(d, self.checked)
        u, g = d.get("Update"), d.get("Gpu")
        state = "disabled" if self.busy else "normal"

        menu = tk.Menu(self, tearoff=0, bg=GRAY, fg=BLACK, activebackground=NAVY, activeforeground=WHITE,
                       disabledforeground=DARK, font=self.font, relief="raised", bd=2)
        if u:
            menu.add_command(label="Install this update", font=self.font_bold, state=state,
                             command=lambda: self.start_install(only=[u["ID"]]))
            picked = u["ID"] in self.selected_updates
            menu.add_command(label="Uncheck (skip this update)" if picked else "Check (include in Install Checked)",
                             state=state, command=lambda: self.toggle_row(row))
        if g and g.get("Newer"):
            bold = self.font if u else self.font_bold
            if g["Vendor"] == "NVIDIA" and g.get("Download"):
                menu.add_command(label=f"Install NVIDIA driver {g['Latest']} (newest, from NVIDIA)", font=bold,
                                 state=state, command=lambda: self.confirm_nvidia_install(d.get("DeviceID"), g))
            else:
                menu.add_command(label=f"Get {g['Vendor']} driver {g['Latest']} (opens their site)",
                                 font=bold, command=lambda: self.open_url(g["Url"]))
        if not u and not (g and g.get("Newer")) and (d.get("Version") or status in (ST_PROBLEM, ST_NODRIVER)):
            text = "No newer driver found" if self.checked else "Not checked yet: click Scan for Updates"
            menu.add_command(label=text, state="disabled")

        if (d.get("ErrorCode") or 0) not in (0, 22, 29) and d.get("DeviceID"):
            menu.add_command(label="Reinstall this device (fixes many errors)", state=state,
                             command=lambda: self.start_reinstall(d))
        if d.get("HardwareIDs") or d.get("Version"):
            menu.add_separator()
            menu.add_command(label="Open in Device Manager",
                             command=lambda: self.backend.open_device_properties(d.get("DeviceID")))
            menu.add_command(label="Copy hardware ID", command=lambda: self.copy_text(
                (d.get("HardwareIDs") or [d.get("DeviceID")])[0]))
        try:
            menu.tk_popup(x, y)
        finally:
            menu.grab_release()
        return "break"

    def copy_text(self, text):
        self.clipboard_clear()
        self.clipboard_append(text or "")
        self.status.config(text=f"Copied: {text}")

    def open_url(self, url):
        if self.backend.demo:
            messagebox.showinfo(APP_NAME, f"Demo mode: this would open {url}")
        else:
            webbrowser.open(url)

    def confirm_nvidia_install(self, device_id, g):
        size = f" ({g['Size']})" if g.get("Size") else ""
        if messagebox.askyesno(APP_NAME, f"You have: {g['Installed']}\nNVIDIA has: {g['Latest']}\n\n"
                               f"Download{size} and install it now?\n\n"
                               "Your settings stay as they are. The screen may go black for a "
                               "few seconds while the driver switches over."):
            self.start_nvidia_install(device_id, g)

    def start_reinstall(self, d):
        if self.busy or not self.ensure_admin():
            return
        name = d.get("Name") or "this device"
        if not messagebox.askyesno(APP_NAME, f"Reinstall {name}?\n\nWindows removes the device, then finds it "
                                   "again and sets it up fresh. This fixes many device errors. The device stops "
                                   "working for a few seconds."):
            return
        device_id = d.get("DeviceID")

        def work():
            self.backend.reinstall_device(device_id)
            devices = self.backend.list_devices()
            return next((x for x in devices if x.get("DeviceID") == device_id), None)

        def done(after, error):
            if error:
                messagebox.showerror(APP_NAME, f"Reinstalling {name} stopped: {error}")
                return
            code = (after or {}).get("ErrorCode") or 0
            if after and not code:
                messagebox.showinfo(APP_NAME, f"{name} is working now.")
            elif after:
                messagebox.showwarning(APP_NAME, f"{name} still has a problem: "
                                       f"{DEVICE_ERRORS.get(code, f'code {code}')}\n\nRestart your PC and scan again.")
            else:
                messagebox.showinfo(APP_NAME, f"Windows hasn't found {name} again yet. Restart your PC and scan again.")
            self.start_full_scan()

        self.run_task(work, done, f"Reinstalling {name}...")

    def check_all(self):
        self.selected_updates = {d["Update"]["ID"] for d in self.rows if d.get("Update")}
        self.refresh_list()
        self.install_btn.config(state="normal" if self.selected_updates else "disabled")

    def check_none(self):
        self.selected_updates = set()
        self.refresh_list()
        self.install_btn.config(state="disabled")

    def show_details(self):
        sel = self.tree.selection()
        if not sel:
            return
        d = self.rows[int(sel[0])]
        status = device_status(d, self.checked)
        lines = []
        maker = d.get("Maker") or "unknown maker"
        lines.append(f"{d.get('Name') or 'Unknown device'}  -  {maker}")
        if d.get("Class"):
            lines.append(f"Type: {type_name(d['Class'])} (Windows group: {d['Class'].title()})")
        if (d.get("Class") or "").upper() == "IMAGE" and re.search(r"envy|officejet|deskjet|laserjet|pixma|epson|brother|printer|mfp", (d.get("Name") or "").lower()):
            lines.append("This is the scanner part of an all-in-one printer. The printer part is listed separately.")
        if d.get("Version"):
            shown = d["Version"]
            if gpu_vendor(d)[0] == "NVIDIA" and (d.get("Class") or "").upper() == "DISPLAY":
                shown = f"{nvidia_version(shown)} (Windows calls it {d['Version']})"
            lines.append(f"Installed driver: version {shown}, dated {d.get('Date') or 'unknown'} "
                         f"({age_text(d.get('Date'))} old), from {d.get('Provider') or 'unknown'}.")
        else:
            lines.append("Installed driver: none.")

        code = d.get("ErrorCode") or 0
        u = d.get("Update")
        if u:
            size = f", {u['SizeMB']} MB" if u.get("SizeMB") else ""
            lines.append(f"Update ready: {u.get('Title')} (dated {u.get('Date') or 'unknown'}{size}). "
                         "Windows Update made this for your exact hardware.")
        elif status == ST_OK:
            lines.append("Windows Update has nothing newer for this device.")
        elif status == ST_UNKNOWN:
            lines.append("Not checked against Windows Update yet.")
        if code:
            lines.append(f"Problem (code {code}): {DEVICE_ERRORS.get(code, 'See Device Manager for details.')}")

        vendor, _ = gpu_vendor(d)
        if vendor and (d.get("Class") or "").upper() == "DISPLAY":
            g = d.get("Gpu")
            if not g:
                lines.append(f"Not checked with {vendor} yet. Click 'Install Graphics Driver'.")
            elif g.get("Error"):
                lines.append(f"Couldn't check {vendor}'s site: {g['Error']}")
            elif g.get("Newer"):
                when = f", released {g['Date']}" if g.get("Date") else ""
                lines.append(f"{vendor} has a newer driver: {g['Latest']}{when}. You have {g['Installed']}. "
                             "Click 'Install Graphics Driver' or right-click this row to get it.")
            elif g.get("Newer") is False:
                lines.append(f"Checked with {vendor}: you have their newest driver ({g['Latest']}).")
            if g and g.get("Note"):
                lines.append(g["Note"])
        if not u and (d.get("Date") or "").startswith("2006-06-21"):
            lines.append("This is a built-in Windows driver. Its 2006 date is normal; Windows updates it with the system.")
        self.details.config(text="\n".join(lines))

    # ---- installing ----

    def start_install(self, confirm=True, only=None):
        wanted = set(only) if only else self.selected_updates
        if self.busy or not wanted:
            return
        if not self.ensure_admin():
            return

        chosen = [d["Update"] for d in self.rows if d.get("Update") and d["Update"]["ID"] in wanted]
        chosen = list({u["ID"]: u for u in chosen}.values())
        if confirm:
            names = "\n".join(f"  -  {u.get('Title')}" for u in chosen[:12])
            if len(chosen) > 12:
                names += f"\n  ...and {len(chosen) - 12} more"
            restore = "\n\nA restore point gets made first, so you can undo this." if self.restore_var.get() else ""
            if not messagebox.askyesno(APP_NAME, f"Install {len(chosen)} driver update(s)?\n\n{names}{restore}"):
                return

        ids = [u["ID"] for u in chosen]
        results = []
        total = len(ids)

        def on_event(ev):
            self.events.put(lambda: self._install_event(ev, total, results))

        def work():
            self.backend.install(ids, self.restore_var.get(), on_event)
            return results

        self.run_task(work, self._install_done, "Getting ready to install...", progress_mode="determinate")

    def ensure_admin(self):
        """True if running as admin. Otherwise offers to restart as admin."""
        if self.backend.is_admin():
            return True
        if messagebox.askyesno(APP_NAME, "Installing drivers needs administrator rights.\n\n"
                               "Restart Driver Checker as administrator?"):
            if self.backend.relaunch_as_admin():
                self.destroy()
        return False

    def _install_event(self, ev, total, results):
        stage = ev.get("Stage")
        steps = max(total * 2, 1)
        if stage == "restore-start":
            self.status.config(text="Making a restore point (this can take a minute)...")
        elif stage == "restore":
            if not ev.get("Ok"):
                results.append(("Restore point", f"not made: {ev.get('Error') or 'unknown reason'}"))
        elif stage == "download":
            self.progress["value"] = (ev["Index"] - 1) * 2 / steps * 100
            self.status.config(text=f"Downloading {ev['Index']} of {ev['Total']}: {ev.get('Title')}")
        elif stage == "install":
            self.progress["value"] = ((ev["Index"] - 1) * 2 + 1) / steps * 100
            self.status.config(text=f"Installing {ev['Index']} of {ev['Total']}: {ev.get('Title')}")
        elif stage == "done":
            self.progress["value"] = ev["Index"] * 2 / steps * 100
            text = RESULT_TEXT.get(ev.get("Result"), "Unknown result")
            if ev.get("Error"):
                text += f" ({ev['Error']})"
            results.append((ev.get("Title"), text))
        elif stage == "finished":
            self.progress["value"] = 100
            results.append(("__reboot__", bool(ev.get("Reboot"))))

    def _install_done(self, results, error):
        if error:
            messagebox.showerror(APP_NAME, f"Installing stopped: {error}")
            self.status.config(text="Installing stopped.")
            return
        reboot = any(t == "__reboot__" and r for t, r in results)
        lines = [f"{t}:  {r}" for t, r in results if t != "__reboot__"]
        message = "\n".join(lines) or "Nothing was installed. The updates may already be in place."
        if reboot:
            message += "\n\nRestart your PC to finish. Restart now?"
            if messagebox.askyesno(APP_NAME, message):
                if self.backend.demo:
                    messagebox.showinfo(APP_NAME, "Demo mode: this would restart your PC.")
                else:
                    subprocess.Popen(["shutdown", "/r", "/t", "5"], creationflags=NO_WINDOW)
                    self.destroy()
                    return
        else:
            messagebox.showinfo(APP_NAME, message)
        self.selected_updates = set()
        self.start_full_scan()

    # ---- other buttons ----

    def check_graphics_now(self):
        if self.busy:
            return
        devices = self.devices

        def work():
            return check_graphics(devices, self.backend)

        self.run_task(work, self._graphics_done, "Asking NVIDIA, AMD and Intel for their newest graphics drivers...")

    def _graphics_done(self, results, error):
        if error:
            messagebox.showerror(APP_NAME, f"The graphics check stopped: {error}")
            return
        self.gpu_results = results
        self.refresh_list()
        self.status.config(text="Graphics check done.")
        names = {d.get("DeviceID"): d.get("Name") for d in self.devices}
        newer = [(k, g) for k, g in results.items() if g.get("Newer")]
        for key, g in newer:
            when = f" (released {g['Date']})" if g.get("Date") else ""
            if g["Vendor"] == "NVIDIA" and g.get("Download"):
                size = f" ({g['Size']})" if g.get("Size") else ""
                if messagebox.askyesno(APP_NAME, f"{names.get(key)}\n\nYou have: {g['Installed']}\n"
                                       f"NVIDIA has: {g['Latest']}{when}\n\n"
                                       f"Download{size} and install it now?\n\n"
                                       "Your settings stay as they are. The screen may go black for a "
                                       "few seconds while the driver switches over."):
                    self.start_nvidia_install(key, g)
                    return
            if messagebox.askyesno(APP_NAME, f"{names.get(key)}\n\nYou have: {g['Installed']}\n"
                                   f"{g['Vendor']} has: {g['Latest']}{when}\n\n"
                                   f"Open {g['Vendor']}'s download page?"):
                if self.backend.demo:
                    messagebox.showinfo(APP_NAME, f"Demo mode: this would open {g['Url']}")
                else:
                    webbrowser.open(g["Url"])
        if not newer:
            lines = []
            for key, g in results.items():
                if g.get("Error"):
                    lines.append(f"{names.get(key)}: couldn't check ({g['Error']})")
                elif g.get("Newer") is False:
                    lines.append(f"{names.get(key)}: up to date ({g['Installed']})")
                else:
                    lines.append(f"{names.get(key)}: {g.get('Note') or 'no answer from the maker'}")
            messagebox.showinfo(APP_NAME, "\n\n".join(lines) or "No graphics card found.")
            for key, g in results.items():
                if g.get("Error") and not self.backend.demo and messagebox.askyesno(
                        APP_NAME, f"Open {g['Vendor']}'s driver page to check by hand?"):
                    webbrowser.open(g["Url"])

    def start_nvidia_install(self, device_id, g):
        if self.busy or not self.ensure_admin():
            return
        backend = self.backend

        def on_event(ev):
            self.events.put(lambda: self._nvidia_event(ev, g))

        def work():
            code = backend.install_nvidia(g["Download"], self.restore_var.get(), on_event)
            on_event({"Stage": "nv-confirm"})
            devices = backend.list_devices()
            card = next((d for d in devices if d.get("DeviceID") == device_id), None)
            return code, nvidia_version(card.get("Version")) if card else None

        self.nv_notes = []
        self.run_task(work, lambda r, e: self._nvidia_done(r, e, g), "Getting ready...", progress_mode="determinate")

    def _nvidia_event(self, ev, g):
        stage = ev.get("Stage")
        if stage == "restore-start":
            self.status.config(text="Making a restore point (this can take a minute)...")
        elif stage == "restore" and not ev.get("Ok"):
            self.nv_notes.append(f"Restore point not made: {ev.get('Error') or 'unknown reason'}")
        elif stage == "nv-download":
            mb, total = ev["Done"] // 1048576, ev["Total"] // 1048576
            if total:
                self.progress["value"] = ev["Done"] / ev["Total"] * 100
                self.status.config(text=f"Downloading NVIDIA {g['Latest']}: {mb} of {total} MB")
            else:
                self.status.config(text=f"Downloading NVIDIA {g['Latest']}: {mb} MB")
        elif stage == "nv-verify":
            self.progress["value"] = 100
            self.status.config(text="Checking that NVIDIA signed the download...")
        elif stage == "nv-install":
            self.progress.config(mode="indeterminate")
            self.progress.start(12)
            self.status.config(text=f"Installing NVIDIA {g['Latest']}. This takes a few minutes; "
                                    "the screen may go black for a moment.")
        elif stage == "nv-confirm":
            self.status.config(text="Checking which driver is installed now...")

    def _nvidia_done(self, result, error, g):
        notes = "\n\n" + "\n".join(self.nv_notes) if self.nv_notes else ""
        if error:
            self.status.config(text="NVIDIA install stopped.")
            messagebox.showerror(APP_NAME, f"The NVIDIA install stopped: {error}{notes}")
            return
        code, now = result
        if now and version_tuple(now) >= version_tuple(g["Latest"]):
            self.status.config(text=f"NVIDIA {now} installed.")
            if messagebox.askyesno(APP_NAME, f"NVIDIA {now} is installed.{notes}\n\n"
                                   "Restart your PC to finish? (Recommended)"):
                if self.backend.demo:
                    messagebox.showinfo(APP_NAME, "Demo mode: this would restart your PC.")
                else:
                    subprocess.Popen(["shutdown", "/r", "/t", "5"], creationflags=NO_WINDOW)
                    self.destroy()
                    return
        else:
            self.status.config(text="The NVIDIA install didn't finish.")
            messagebox.showwarning(APP_NAME, f"NVIDIA's installer finished (code {code}), but the driver "
                                   f"is still {now or 'unknown'}.\n\nRestart your PC and scan again. If it's "
                                   "still old, use 'Install Graphics Driver' to open NVIDIA's page instead." + notes)
        self.start_full_scan()

    def open_device_manager(self):
        self.backend.open_device_manager()

    def open_startup(self):
        if self.startup_win is not None and self.startup_win.winfo_exists():
            self.startup_win.deiconify()
            self.startup_win.lift()
            return
        self.startup_win = StartupWindow(self)

    def show_help(self):
        messagebox.showinfo("How It Works", (
            "1. Scan for Updates reads every driver on this PC, then asks Windows Update "
            "which newer drivers exist for your exact hardware.\n\n"
            "2. Updates come checked. Uncheck any you want to skip (click the [X]).\n\n"
            "3. Install Checked makes a restore point, then downloads and installs each update.\n\n"
            "Right-click any device to install just its update, reinstall a broken device, "
            "or open it in Device Manager.\n\n"
            "Startup Programs shows everything that starts with Windows, including scheduled tasks "
            "and background services that Task Manager doesn't show, and what's using the internet "
            "right now. Turn off what you don't need to free up your network for games.\n\n"
            "Status meanings:\n"
            "  Update ready - Windows Update has a newer driver for this device\n"
            "  Maker update - NVIDIA, AMD or Intel has a newer graphics driver\n"
            "  Problem - the device has an error; an update or Device Manager can fix it\n"
            "  No driver - Windows has no driver installed for this device\n"
            "  Up to date - Windows Update has nothing newer\n\n"
            "Graphics cards: NVIDIA, AMD and Intel release drivers faster than Windows Update, "
            "so each scan also asks them for their newest driver. Click 'Install Graphics Driver' "
            "to check again. For NVIDIA it downloads the driver, checks NVIDIA signed it, and "
            "installs it. For AMD and Intel it opens the maker's download page.\n\n"
            "To undo an update: search the Start menu for 'Create a restore point', "
            "click System Restore, and pick the 'Before Driver Checker updates' point."))

    def show_about(self):
        messagebox.showinfo("About", "Driver Checker\n\nA small, free driver updater.\n"
                            "Updates come from Microsoft's Windows Update service.\nNo ads. No accounts. No fees.")


def main():
    demo = "--demo" in sys.argv
    if not demo and sys.platform != "win32":
        print("This tool only runs on Windows. Try: python driver_checker.pyw --demo")
        return
    if sys.platform == "win32":
        try:
            ctypes.windll.shcore.SetProcessDpiAwareness(1)  # sharp text on high-res screens
        except Exception:
            pass
    app = DriverCheckerApp(DemoBackend() if demo else WindowsBackend())
    app.mainloop()


if __name__ == "__main__":
    main()
