<#
.SYNOPSIS
    Creates separate Outlook (classic) shortcuts per profile (e.g. Work / Personal)
    that can be pinned to the Windows 11 taskbar side by side.

.DESCRIPTION
    For each label (Work, Personal by default) the script:
      1. Asks which Outlook profile belongs to it (pick list of profiles on this PC)
      2. Asks which icon to use (standard Windows "Change Icon" picker)
      3. Creates a shortcut on the Desktop and in the Start menu.

    The shortcuts run a small hidden launcher instead of OUTLOOK.EXE directly:
      - Outlook closed            -> opens Outlook with the chosen profile
      - Same profile already open -> brings Outlook to the front
      - Other profile open        -> asks to close it and switch

    Pointing at the launcher (not OUTLOOK.EXE) also stops Windows 11 from replacing
    the pin with the stock "Outlook (classic)" pin, so custom icons stick.

    Files are installed to %LOCALAPPDATA%\OutlookProfileShortcuts.
    Run as the signed-in user (NOT as administrator).

.PARAMETER Labels
    Shortcut names to create. Default: Work, Personal.

.PARAMETER Uninstall
    Removes the shortcuts and launcher files created by this script.

.EXAMPLE
    powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\New-OutlookProfileShortcuts.ps1

.EXAMPLE
    .\New-OutlookProfileShortcuts.ps1 -Labels 'Work','Personal','Client A'

.EXAMPLE
    .\New-OutlookProfileShortcuts.ps1 -Uninstall
#>
[CmdletBinding()]
param(
    [string[]]$Labels = @('Work', 'Personal'),
    [switch]$Uninstall
)

$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Windows.Forms, System.Drawing
[System.Windows.Forms.Application]::EnableVisualStyles()

$InstallDir   = Join-Path $env:LOCALAPPDATA 'OutlookProfileShortcuts'
$ConfigPath   = Join-Path $InstallDir 'config.json'
$LauncherPs1  = Join-Path $InstallDir 'Switch-OutlookProfile.ps1'
$LauncherVbs  = Join-Path $InstallDir 'Launch.vbs'
$DesktopDir   = [Environment]::GetFolderPath('Desktop')
$StartMenuDir = Join-Path $env:APPDATA 'Microsoft\Windows\Start Menu\Programs'

# ---------------------------------------------------------------------------
# Launcher scripts (written to $InstallDir)
# ---------------------------------------------------------------------------
$LauncherPs1Content = @'
# Switch-OutlookProfile.ps1 - installed by New-OutlookProfileShortcuts.ps1
param([Parameter(Mandatory = $true)][string]$ProfileName)

Add-Type -AssemblyName System.Windows.Forms
$here       = Split-Path -Parent $MyInvocation.MyCommand.Path
$configPath = Join-Path $here 'config.json'
$config     = $null
if (Test-Path $configPath) {
    try { $config = Get-Content $configPath -Raw | ConvertFrom-Json } catch { $config = $null }
}

function Get-Label([string]$Name) {
    if ($config) {
        $match = @($config.Shortcuts) | Where-Object { $_.Profile -eq $Name } | Select-Object -First 1
        if ($match) { return $match.Label }
    }
    return $Name
}

function Get-OutlookExe {
    if ($config -and $config.OutlookPath -and (Test-Path $config.OutlookPath)) { return $config.OutlookPath }
    foreach ($key in 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\OUTLOOK.EXE',
                     'HKCU:\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\OUTLOOK.EXE') {
        $v = (Get-ItemProperty -Path $key -ErrorAction SilentlyContinue).'(default)'
        if ($v) { $v = $v.Trim('"'); if (Test-Path $v) { return $v } }
    }
    return $null
}

function Show-Prompt([string]$Text, [string]$Buttons = 'YesNo', [string]$Icon = 'Question') {
    $owner = New-Object System.Windows.Forms.Form
    $owner.TopMost = $true
    try {
        return [System.Windows.Forms.MessageBox]::Show($owner, $Text, 'Outlook', $Buttons, $Icon)
    } finally { $owner.Dispose() }
}

function Wait-OutlookExit([int]$Seconds) {
    $deadline = (Get-Date).AddSeconds($Seconds)
    while ((Get-Date) -lt $deadline) {
        if (-not (Get-Process -Name OUTLOOK -ErrorAction SilentlyContinue)) { return $true }
        Start-Sleep -Milliseconds 500
    }
    return -not (Get-Process -Name OUTLOOK -ErrorAction SilentlyContinue)
}

function Start-OutlookProfile([string]$Exe) {
    Start-Process -FilePath $Exe -ArgumentList "/profile `"$ProfileName`""
}

$exe = Get-OutlookExe
if (-not $exe) {
    [void](Show-Prompt 'Could not find Outlook (classic) on this PC.' 'OK' 'Error')
    exit 1
}

# Outlook not running -> just open the requested profile
if (-not (Get-Process -Name OUTLOOK -ErrorAction SilentlyContinue)) {
    Start-OutlookProfile $exe
    exit 0
}

# Outlook running -> find out which profile it has open
$app = $null; $current = $null
try {
    $app     = New-Object -ComObject Outlook.Application
    $current = $app.Session.CurrentProfileName
} catch { $current = $null }

function Release-Outlook {
    if ($script:app) {
        try { [void][System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($script:app) } catch {}
        $script:app = $null
    }
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
}

# Same profile already open -> bring it to the front
if ($current -and $current -eq $ProfileName) {
    try {
        $explorer = $app.ActiveExplorer()
        if ($explorer) { $explorer.Activate() } else { $app.Session.GetDefaultFolder(6).Display() }
    } catch {}
    Release-Outlook
    exit 0
}

$target = Get-Label $ProfileName
if ($current) {
    $question = "Outlook is open with your '$(Get-Label $current)' profile.`n`nClose it and switch to '$target'?"
} else {
    $question = "Outlook is already running.`n`nClose it and open '$target'?"
}
if ((Show-Prompt $question) -ne 'Yes') { Release-Outlook; exit 0 }

# Close Outlook cleanly
if ($app) {
    try { $app.Quit() } catch {}
    Release-Outlook
} else {
    Get-Process -Name OUTLOOK -ErrorAction SilentlyContinue | ForEach-Object { [void]$_.CloseMainWindow() }
}

if (-not (Wait-OutlookExit 45)) {
    $force = Show-Prompt ("Outlook is still closing. It may be waiting on an open message or a prompt.`n`n" +
                          "Force it closed? Any unsaved drafts will be lost.") 'YesNo' 'Warning'
    if ($force -ne 'Yes') { exit 0 }
    Stop-Process -Name OUTLOOK -Force -ErrorAction SilentlyContinue
    [void](Wait-OutlookExit 15)
}

Start-Sleep -Seconds 1
Start-OutlookProfile $exe
'@

$LauncherVbsContent = @'
' Launch.vbs - runs Switch-OutlookProfile.ps1 with no console window
Option Explicit
Dim sh, fso, dir, cmd
If WScript.Arguments.Count < 1 Then WScript.Quit 1
Set sh  = CreateObject("WScript.Shell")
Set fso = CreateObject("Scripting.FileSystemObject")
dir = fso.GetParentFolderName(WScript.ScriptFullName)
cmd = "powershell.exe -NoProfile -ExecutionPolicy Bypass -STA -WindowStyle Hidden -File """ & _
      dir & "\Switch-OutlookProfile.ps1"" -ProfileName """ & WScript.Arguments(0) & """"
sh.Run cmd, 0, False
'@

# ---------------------------------------------------------------------------
# Native helpers: set AppUserModelID on a .lnk, and show the Change Icon dialog
# ---------------------------------------------------------------------------
if (-not ('OutlookPin.LnkAumid' -as [type])) {
    Add-Type -TypeDefinition @"
using System;
using System.Text;
using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;

namespace OutlookPin {
    [StructLayout(LayoutKind.Sequential)]
    public struct PropertyKey { public Guid fmtid; public uint pid; }

    [StructLayout(LayoutKind.Sequential)]
    public struct PropVariant { public ushort vt; public ushort r1, r2, r3; public IntPtr p; public IntPtr p2; }

    [ComImport, Guid("886D8EEB-8CF2-4446-8D02-CDBA1DBDCF99"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    public interface IPropertyStore {
        void GetCount(out uint c);
        void GetAt(uint i, out PropertyKey k);
        void GetValue(ref PropertyKey k, out PropVariant v);
        void SetValue(ref PropertyKey k, ref PropVariant v);
        void Commit();
    }

    [ComImport, Guid("00021401-0000-0000-C000-000000000046")]
    public class CShellLink {}

    public static class LnkAumid {
        public static void Set(string path, string id) {
            var link = new CShellLink();
            var pf = (IPersistFile)link;
            pf.Load(path, 2);
            var ps = (IPropertyStore)link;
            var key = new PropertyKey { fmtid = new Guid("9F4C2855-9F79-4B39-A8D0-E1D42DE1D5F3"), pid = 5 };
            var pv = new PropVariant { vt = 31, p = Marshal.StringToCoTaskMemUni(id) };
            try {
                ps.SetValue(ref key, ref pv);
                ps.Commit();
                pf.Save(path, true);
            } finally {
                Marshal.FreeCoTaskMem(pv.p);
            }
        }
    }

    public static class IconPicker {
        [DllImport("shell32.dll", CharSet = CharSet.Unicode)]
        static extern int PickIconDlg(IntPtr hwnd, StringBuilder path, uint cch, ref int index);

        public static string Pick(string startFile) {
            var sb = new StringBuilder(startFile, 260);
            int idx = 0;
            if (PickIconDlg(IntPtr.Zero, sb, 260, ref idx) == 0) return null;
            return Environment.ExpandEnvironmentVariables(sb.ToString()) + "," + idx;
        }
    }
}
"@
}

# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------
function Show-Message {
    param([string]$Text, [string]$Icon = 'Information', [string]$Buttons = 'OK')
    [System.Windows.Forms.MessageBox]::Show($Text, 'Outlook Profile Shortcuts', $Buttons, $Icon)
}

function Get-OutlookPath {
    foreach ($key in 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\OUTLOOK.EXE',
                     'HKCU:\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\OUTLOOK.EXE') {
        $value = (Get-ItemProperty -Path $key -ErrorAction SilentlyContinue).'(default)'
        if ($value) {
            $value = $value.Trim('"')
            if (Test-Path $value) { return $value }
        }
    }
    foreach ($c in "$env:ProgramFiles\Microsoft Office\root\Office16\OUTLOOK.EXE",
                   "${env:ProgramFiles(x86)}\Microsoft Office\root\Office16\OUTLOOK.EXE") {
        if (Test-Path $c) { return $c }
    }
    return $null
}

function Get-OutlookProfiles {
    $key = 'HKCU:\Software\Microsoft\Office\16.0\Outlook\Profiles'
    if (Test-Path $key) {
        Get-ChildItem -Path $key | ForEach-Object { $_.PSChildName } | Sort-Object
    }
}

function Select-OutlookProfile {
    param([string]$Label, [string[]]$Exclude)

    while ($true) {
        $profiles = @(Get-OutlookProfiles | Where-Object { $Exclude -notcontains $_ })

        $form = New-Object System.Windows.Forms.Form
        $form.Text            = "Outlook profile for '$Label'"
        $form.ClientSize      = New-Object System.Drawing.Size(404, 312)
        $form.StartPosition   = 'CenterScreen'
        $form.FormBorderStyle = 'FixedDialog'
        $form.MaximizeBox     = $false
        $form.MinimizeBox     = $false
        $form.TopMost         = $true

        $lbl = New-Object System.Windows.Forms.Label
        $lbl.Location = New-Object System.Drawing.Point(12, 12)
        $lbl.Size     = New-Object System.Drawing.Size(380, 36)
        if ($profiles.Count -gt 0) {
            $lbl.Text = "Which Outlook profile is your $Label profile?`nAfter clicking OK you will choose an icon."
        } else {
            $lbl.Text = "No unused Outlook profiles found. Click 'Manage profiles...' to add one, or Cancel to skip '$Label'."
        }

        $list = New-Object System.Windows.Forms.ListBox
        $list.Location = New-Object System.Drawing.Point(12, 54)
        $list.Size     = New-Object System.Drawing.Size(380, 206)
        foreach ($p in $profiles) { [void]$list.Items.Add($p) }
        if ($list.Items.Count -gt 0) { $list.SelectedIndex = 0 }

        $manage = New-Object System.Windows.Forms.Button
        $manage.Text         = 'Manage profiles...'
        $manage.Location     = New-Object System.Drawing.Point(12, 272)
        $manage.Size         = New-Object System.Drawing.Size(130, 28)
        $manage.DialogResult = [System.Windows.Forms.DialogResult]::Retry

        $ok = New-Object System.Windows.Forms.Button
        $ok.Text         = 'OK'
        $ok.Location     = New-Object System.Drawing.Point(224, 272)
        $ok.Size         = New-Object System.Drawing.Size(80, 28)
        $ok.DialogResult = [System.Windows.Forms.DialogResult]::OK
        $ok.Enabled      = ($list.Items.Count -gt 0)

        $cancel = New-Object System.Windows.Forms.Button
        $cancel.Text         = 'Cancel'
        $cancel.Location     = New-Object System.Drawing.Point(312, 272)
        $cancel.Size         = New-Object System.Drawing.Size(80, 28)
        $cancel.DialogResult = [System.Windows.Forms.DialogResult]::Cancel

        $list.Add_DoubleClick({ if ($list.SelectedItem) { $form.DialogResult = [System.Windows.Forms.DialogResult]::OK } })

        $form.Controls.AddRange(@($lbl, $list, $manage, $ok, $cancel))
        $form.AcceptButton = $ok
        $form.CancelButton = $cancel

        $result = $form.ShowDialog()
        $choice = $list.SelectedItem
        $form.Dispose()

        switch ($result) {
            'OK' {
                if ($choice) { return [string]$choice }
            }
            'Retry' {
                Start-Process -FilePath 'control.exe' -ArgumentList 'mlcfg32.cpl'
                [void](Show-Message "Add or rename profiles in the Mail window that just opened (click 'Show Profiles...').`n`nClick OK here when you're done to refresh the list.")
            }
            default { return $null }
        }
    }
}

function Remove-PreviousInstall {
    if (Test-Path $ConfigPath) {
        try {
            $old = Get-Content $ConfigPath -Raw | ConvertFrom-Json
            foreach ($s in @($old.Shortcuts)) {
                foreach ($dir in $DesktopDir, $StartMenuDir) {
                    $p = Join-Path $dir "$($s.Label).lnk"
                    if (Test-Path $p) { Remove-Item $p -Force }
                }
            }
        } catch {}
    }
}

# ---------------------------------------------------------------------------
# Uninstall
# ---------------------------------------------------------------------------
if ($Uninstall) {
    Remove-PreviousInstall
    if (Test-Path $InstallDir) { Remove-Item $InstallDir -Recurse -Force }
    [void](Show-Message "Removed the Outlook profile shortcuts and launcher.`n`nUnpin any leftover icons from the taskbar.")
    return
}

# ---------------------------------------------------------------------------
# Install
# ---------------------------------------------------------------------------
$outlook = Get-OutlookPath
if (-not $outlook) {
    [void](Show-Message 'Could not find Outlook (classic) on this PC. Install Microsoft 365 Apps / Outlook classic and try again.' 'Error')
    return
}

Remove-PreviousInstall
New-Item -ItemType Directory -Path $InstallDir -Force | Out-Null
Set-Content -Path $LauncherPs1 -Value $LauncherPs1Content -Encoding UTF8
Set-Content -Path $LauncherVbs -Value $LauncherVbsContent -Encoding ASCII
Get-ChildItem $InstallDir | Unblock-File -ErrorAction SilentlyContinue

$wscript = Join-Path $env:WINDIR 'System32\wscript.exe'
$wsh     = New-Object -ComObject WScript.Shell
$created = New-Object System.Collections.Generic.List[object]

foreach ($label in $Labels) {
    $usedProfiles   = @($created | ForEach-Object { $_.Profile })
    $outlookProfile = Select-OutlookProfile -Label $label -Exclude $usedProfiles
    if (-not $outlookProfile) {
        Write-Host "Skipped '$label'." -ForegroundColor Yellow
        continue
    }

    $icon = [OutlookPin.IconPicker]::Pick($outlook)
    if (-not $icon) { $icon = "$outlook,0" }

    $aumid = 'OutlookPin.' + ($label -replace '[^A-Za-z0-9]', '')

    foreach ($dir in $DesktopDir, $StartMenuDir) {
        $lnkPath = Join-Path $dir "$label.lnk"
        if (Test-Path $lnkPath) { Remove-Item $lnkPath -Force }

        $lnk = $wsh.CreateShortcut($lnkPath)
        $lnk.TargetPath       = $wscript
        $lnk.Arguments        = "`"$LauncherVbs`" `"$outlookProfile`""
        $lnk.WorkingDirectory = $InstallDir
        $lnk.IconLocation     = $icon
        $lnk.Description      = "Outlook - $label ($outlookProfile)"
        $lnk.Save()

        [OutlookPin.LnkAumid]::Set($lnkPath, $aumid)
    }

    $created.Add([pscustomobject]@{ Label = $label; Profile = $outlookProfile; Icon = $icon })
    Write-Host "Created '$label' -> profile '$outlookProfile'" -ForegroundColor Green
}

if ($created.Count -eq 0) {
    [void](Show-Message 'No shortcuts were created.' 'Warning')
    return
}

$config = [pscustomobject]@{
    OutlookPath = $outlook
    Shortcuts   = @($created | Select-Object Label, Profile)
}
$config | ConvertTo-Json -Depth 4 | Set-Content -Path $ConfigPath -Encoding UTF8

$summary = ($created | ForEach-Object { "  $($_.Label)  ->  $($_.Profile)" }) -join "`n"
[void](Show-Message ("Created these shortcuts (Desktop and Start menu):`n`n$summary`n`n" +
    "To pin them:`n" +
    "  1. Unpin any existing Outlook icon from the taskbar.`n" +
    "  2. Right-click each new shortcut > Show more options > Pin to taskbar.`n`n" +
    "Clicking a different profile while Outlook is open will offer to close it and switch."))
