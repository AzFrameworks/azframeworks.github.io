#Requires -Version 5.1
<#
.COPYRIGHT
    Copyright (c) 2026 Daniel Metzger. All rights reserved.

.DISCLAIMER
    THIS SCRIPT IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR IMPLIED,
    INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY, FITNESS FOR A
    PARTICULAR PURPOSE, AND NON-INFRINGEMENT. IN NO EVENT SHALL THE AUTHOR BE LIABLE
    FOR ANY CLAIM, DAMAGES, OR OTHER LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT,
    OR OTHERWISE, ARISING FROM, OUT OF, OR IN CONNECTION WITH THE SCRIPT OR THE USE OR
    OTHER DEALINGS IN THE SCRIPT.

    USE AT YOUR OWN RISK.

    Depending on its purpose, this script reads, exports, creates, or modifies
    configuration and resources in the target tenants, subscriptions, and services.

    Before executing this script, you are solely responsible for:
      - Reviewing the full source code and understanding every action it performs.
      - Ensuring you have the appropriate authorisation to access and change the
        target tenants, subscriptions, and services, and to store the data it exports.
      - Testing in a non-production environment before any production use.
      - Complying with your organisation's change management, security, and data
        protection policies.

    All results and changes must be reviewed and validated by qualified personnel
    before any remediation or operational decision is made.

    The author makes no representations or guarantees regarding the suitability of
    this script for any specific purpose, its correct operation in all environments,
    or its compliance with any regulatory, legal, or organisational requirement.
    Cloud service and third-party API behaviour may change without notice.

    Any costs incurred through the use of cloud services accessed or provisioned by
    this script are the sole responsibility of the operator.

.SYNOPSIS
    Upload GPO backups to Microsoft Intune Group Policy Analytics.

.DESCRIPTION
    Presents a folder browser to select a folder containing GPO backups created by
    Backup-GPO or the Group Policy Management Console. Authenticates interactively
    via a private browser window (Edge InPrivate or Chrome Incognito) using MSAL.NET.
    A private window carries no device identity; Conditional Access policies that
    require a compliant or Entra-joined device will block the sign-in.
    Checks which GPOs already exist in Intune GPO Analytics and prompts the operator
    before overwriting. MSAL.NET is loaded from Az.Accounts or MSAL.PS if present.

.NOTES
    Author  : Daniel Metzger
    Requires: PowerShell 5.1+, Intune license
              Delegated permission: DeviceManagementConfiguration.ReadWrite.All
#>

[CmdletBinding()]
param()

#region -- Disclaimer ------------------------------------------------------------

function Confirm-ScriptDisclaimer {
    <#
    .SYNOPSIS
        Shows the disclaimer in a window and ends the run unless the operator accepts it.
        Falls back to a console prompt (type YES) when no window can be shown.
    #>
    param(
        [Parameter(Mandatory)][string]$ScriptName,
        [string]$AdditionalText = ''
    )

    $text = @"
$ScriptName
Author: Daniel Metzger

THIS SCRIPT IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY, FITNESS FOR A PARTICULAR PURPOSE AND NON-INFRINGEMENT. IN NO EVENT SHALL THE AUTHOR BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER LIABILITY ARISING FROM, OUT OF OR IN CONNECTION WITH THE SCRIPT OR ITS USE. USE AT YOUR OWN RISK.

This script is not an official Microsoft product and is not supported under any Microsoft standard support program or service.

Depending on its purpose, this script reads, exports, creates or modifies configuration and resources in the target tenants, subscriptions and services. Before you continue, you are solely responsible for:
  - Reviewing the full source code and understanding every action it performs.
  - Having the authorization to access and change the target tenants, subscriptions and services, and to store the data it exports.
  - Testing in a non-production environment before any production use.
  - Complying with your organization's change management, security and data protection policies.

All results and changes must be reviewed and validated by qualified personnel before any remediation or operational decision is made. Cloud service and third-party API behavior may change without notice. Any costs incurred through cloud services accessed or provisioned by this script are the sole responsibility of the operator.
"@
    if ($AdditionalText) { $text += "`r`n$AdditionalText`r`n" }
    $text = $text -replace "(?<!`r)`n", "`r`n"

    $accepted = $false
    $shown    = $false
    try {
        Add-Type -AssemblyName System.Windows.Forms -ErrorAction Stop
        Add-Type -AssemblyName System.Drawing -ErrorAction Stop
        [System.Windows.Forms.Application]::EnableVisualStyles()

        $dForm                 = New-Object System.Windows.Forms.Form
        $dForm.Text            = "$ScriptName - Disclaimer"
        $dForm.Size            = New-Object System.Drawing.Size(680, 520)
        $dForm.StartPosition   = 'CenterScreen'
        $dForm.FormBorderStyle = 'FixedDialog'
        $dForm.MaximizeBox     = $false
        $dForm.MinimizeBox     = $false
        $dForm.TopMost         = $true
        $dForm.Font            = New-Object System.Drawing.Font('Segoe UI', 9)

        $dText            = New-Object System.Windows.Forms.TextBox
        $dText.Multiline  = $true
        $dText.ReadOnly   = $true
        $dText.ScrollBars = 'Vertical'
        $dText.WordWrap   = $true
        $dText.BackColor  = [System.Drawing.SystemColors]::Window
        $dText.Location   = New-Object System.Drawing.Point(12, 12)
        $dText.Size       = New-Object System.Drawing.Size(640, 370)
        $dText.Text       = $text
        $dForm.Controls.Add($dText)

        $dCheck          = New-Object System.Windows.Forms.CheckBox
        $dCheck.Text     = 'I have read and accept the disclaimer'
        $dCheck.Location = New-Object System.Drawing.Point(12, 394)
        $dCheck.Size     = New-Object System.Drawing.Size(400, 24)
        $dForm.Controls.Add($dCheck)

        $dOk              = New-Object System.Windows.Forms.Button
        $dOk.Text         = 'Continue'
        $dOk.Enabled      = $false
        $dOk.Location     = New-Object System.Drawing.Point(476, 432)
        $dOk.Size         = New-Object System.Drawing.Size(90, 28)
        $dOk.DialogResult = [System.Windows.Forms.DialogResult]::OK
        $dForm.AcceptButton = $dOk
        $dForm.Controls.Add($dOk)

        $dCancel              = New-Object System.Windows.Forms.Button
        $dCancel.Text         = 'Cancel'
        $dCancel.Location     = New-Object System.Drawing.Point(574, 432)
        $dCancel.Size         = New-Object System.Drawing.Size(78, 28)
        $dCancel.DialogResult = [System.Windows.Forms.DialogResult]::Cancel
        $dForm.CancelButton   = $dCancel
        $dForm.Controls.Add($dCancel)

        $dCheck.Add_CheckedChanged({ $dOk.Enabled = $dCheck.Checked })
        $dForm.Add_Shown({ $dCheck.Focus() | Out-Null })

        $accepted = ($dForm.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) -and $dCheck.Checked
        $shown    = $true
        $dForm.Dispose()
    } catch {
        # No window available (for example a non-interactive or non-Windows session): use the console prompt.
        $shown = $false
    }

    if (-not $shown) {
        Write-Host $text -ForegroundColor Yellow
        $answer   = Read-Host 'Type YES to accept the disclaimer and continue'
        $accepted = ($answer -ceq 'YES')
    }

    if (-not $accepted) {
        Write-Host 'Disclaimer not accepted. Exiting without changes.' -ForegroundColor Red
        exit 1
    }
    Write-Host 'Disclaimer accepted.' -ForegroundColor DarkGray
}

#endregion

Confirm-ScriptDisclaimer -ScriptName 'Upload-GpoToIntuneAnalytics.ps1'


Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
[System.Windows.Forms.Application]::EnableVisualStyles()

# ============================================================
#region  HELPER
# ============================================================
function Write-Section {
    param([string]$Title)
    Write-Host ''
    Write-Host ('=' * 60) -ForegroundColor Cyan
    Write-Host "  $Title" -ForegroundColor Cyan
    Write-Host ('=' * 60) -ForegroundColor Cyan
    Write-Host ''
}
#endregion

# ============================================================
#region  PREREQUISITES
# ============================================================
Write-Section 'Prerequisites'

# TLS 1.2 — PSGallery rejects connections on older protocol versions.
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
Write-Host '  TLS 1.2 enforced.' -ForegroundColor Green

# NuGet package provider — required by Install-Module.
$nuget = Get-PackageProvider -Name NuGet -ErrorAction SilentlyContinue
if ($null -eq $nuget -or $nuget.Version -lt [Version]'2.8.5.201') {
    Write-Host '  Installing NuGet package provider...' -ForegroundColor Yellow
    Install-PackageProvider -Name NuGet -MinimumVersion 2.8.5.201 -Force -Scope CurrentUser | Out-Null
    Write-Host '  NuGet package provider installed.' -ForegroundColor Green
} else {
    Write-Host "  NuGet package provider v$($nuget.Version) found." -ForegroundColor Green
}

# MSAL.NET — required for interactive sign-in. Already present when Az.Accounts or
# Microsoft.Graph is loaded. MSAL.PS is used only as a fallback source; it is no
# longer maintained and must not be imported into sessions that already carry a
# different MSAL.NET version.
$msalAssembly = [System.AppDomain]::CurrentDomain.GetAssemblies() |
    Where-Object { $_.GetName().Name -eq 'Microsoft.Identity.Client' } |
    Select-Object -First 1

if ($null -ne $msalAssembly) {
    Write-Host "  MSAL.NET v$($msalAssembly.GetName().Version) already loaded." -ForegroundColor Green
} else {
    Write-Host '  MSAL.NET not found in session — loading via MSAL.PS...' -ForegroundColor Yellow
    if (-not (Get-Module -ListAvailable -Name 'MSAL.PS')) {
        Install-Module -Name 'MSAL.PS' -Scope CurrentUser -Force -AllowClobber -Repository PSGallery
    }
    Import-Module 'MSAL.PS' -ErrorAction Stop
    $msalAssembly = [System.AppDomain]::CurrentDomain.GetAssemblies() |
        Where-Object { $_.GetName().Name -eq 'Microsoft.Identity.Client' } |
        Select-Object -First 1
    Write-Host "  MSAL.NET v$($msalAssembly.GetName().Version) loaded via MSAL.PS." -ForegroundColor Green
}
#endregion

# ============================================================
#region  FOLDER SELECTION
# ============================================================
Write-Section 'GPO Backup Folder'

$folderDlg                    = New-Object System.Windows.Forms.FolderBrowserDialog
$folderDlg.Description        = 'Select the folder containing GPO backups (Backup-GPO output)'
$folderDlg.ShowNewFolderButton = $false

if ($folderDlg.ShowDialog() -ne [System.Windows.Forms.DialogResult]::OK) {
    Write-Host '  Cancelled.' -ForegroundColor Yellow
    exit 0
}
$backupRoot = $folderDlg.SelectedPath
Write-Host "  Folder : $backupRoot" -ForegroundColor Green
#endregion

# ============================================================
#region  GPO BACKUP DISCOVERY
# ============================================================
Write-Section 'Discovering GPO Backups'

function Read-XmlDoc {
    param([string]$Path)
    $doc = New-Object System.Xml.XmlDocument
    $doc.Load($Path)
    return $doc
}

function ConvertTo-GraphDate {
    param([string]$Raw)
    if (-not $Raw) { return (Get-Date).ToUniversalTime().ToString('o') }
    try {
        return ([datetime]::Parse(
            $Raw,
            [System.Globalization.CultureInfo]::InvariantCulture,
            [System.Globalization.DateTimeStyles]::RoundtripKind
        )).ToUniversalTime().ToString('o')
    }
    catch {
        Write-Warning "  Could not parse timestamp '$Raw' — substituting current time."
        return (Get-Date).ToUniversalTime().ToString('o')
    }
}

$guidRx = '^[{(]?[0-9A-Fa-f]{8}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{12}[)}]?$'

# Root Manifest.xml — written by Backup-GPO; contains friendly names and domains.
$manifestLookup = @{}
$rootManifest   = Join-Path $backupRoot 'Manifest.xml'
if (Test-Path $rootManifest) {
    try {
        $mxml = Read-XmlDoc $rootManifest
        foreach ($inst in $mxml.Backups.BackupInst) {
            $rawGuid = $inst.GPOGuid.'#cdata-section'
            if (-not $rawGuid) { $rawGuid = "$($inst.GPOGuid)" }
            $key = $rawGuid.Trim('{}').ToUpper()

            $name   = $inst.GPOFriendlyName.'#cdata-section'
            if (-not $name)   { $name   = "$($inst.GPOFriendlyName)" }
            $domain = $inst.GPODomain.'#cdata-section'
            if (-not $domain) { $domain = "$($inst.GPODomain)" }
            $time   = $inst.BackupTime.'#cdata-section'
            if (-not $time)   { $time   = "$($inst.BackupTime)" }

            $manifestLookup[$key] = [PSCustomObject]@{
                DisplayName = $name
                Domain      = $domain
                BackupTime  = $time
            }
        }
        Write-Host "  Manifest.xml — $($manifestLookup.Count) GPO entries found." -ForegroundColor Gray
    } catch {
        Write-Warning "  Could not parse root Manifest.xml: $_"
    }
}

$localBackups = [System.Collections.Generic.List[PSCustomObject]]::new()

foreach ($dir in Get-ChildItem -Path $backupRoot -Directory) {
    if ($dir.Name -notmatch $guidRx) { continue }

    $folderGuid = $dir.Name.Trim('{}').ToUpper()

    # Content file: gpreport.xml preferred (full settings report); backup.xml as fallback.
    $contentFile = $null
    foreach ($candidate in 'gpreport.xml', 'backup.xml') {
        $p = Join-Path $dir.FullName $candidate
        if (Test-Path $p) {
            $contentFile = $p
            if ($candidate -eq 'backup.xml') {
                Write-Warning "  $($dir.Name) — gpreport.xml not found; backup.xml will be uploaded (GPO Analytics may show no settings)."
            }
            break
        }
    }
    if (-not $contentFile) {
        Write-Warning "  Skipping $($dir.Name) — no gpreport.xml or backup.xml found."
        continue
    }

    # Seed metadata from root Manifest.xml.
    $displayName  = if ($manifestLookup.ContainsKey($folderGuid)) { $manifestLookup[$folderGuid].DisplayName } else { $null }
    $domain       = if ($manifestLookup.ContainsKey($folderGuid)) { $manifestLookup[$folderGuid].Domain }      else { $null }
    $createdTime  = $null
    $modifiedTime = if ($manifestLookup.ContainsKey($folderGuid)) { $manifestLookup[$folderGuid].BackupTime }  else { $null }

    # Enrich from gpreport.xml (may have more precise timestamps and name).
    $gpreportPath = Join-Path $dir.FullName 'gpreport.xml'
    if (Test-Path $gpreportPath) {
        try {
            $gpr = Read-XmlDoc $gpreportPath
            $nsm = New-Object System.Xml.XmlNamespaceManager($gpr.NameTable)
            $nsm.AddNamespace('gp', 'http://www.microsoft.com/GroupPolicy/Settings')

            $nameNode     = $gpr.SelectSingleNode('//gp:GPO/gp:Name', $nsm)
            $createdNode  = $gpr.SelectSingleNode('//gp:GPO/gp:CreatedTime', $nsm)
            $modifiedNode = $gpr.SelectSingleNode('//gp:GPO/gp:ModifiedTime', $nsm)

            # Fallback for GPO reports without namespace prefix.
            if ($null -eq $nameNode)     { $nameNode     = $gpr.SelectSingleNode('/GPO/Name') }
            if ($null -eq $createdNode)  { $createdNode  = $gpr.SelectSingleNode('/GPO/CreatedTime') }
            if ($null -eq $modifiedNode) { $modifiedNode = $gpr.SelectSingleNode('/GPO/ModifiedTime') }

            if (($null -ne $nameNode) -and (-not $displayName)) { $displayName  = $nameNode.InnerText }
            if ($null -ne $createdNode)                          { $createdTime  = $createdNode.InnerText }
            if (($null -ne $modifiedNode) -and (-not $modifiedTime)) { $modifiedTime = $modifiedNode.InnerText }
        } catch {
            Write-Warning "  Could not parse gpreport.xml in $($dir.Name): $_"
        }
    }

    if (-not $displayName) { $displayName = $dir.Name }

    $localBackups.Add([PSCustomObject]@{
        FolderPath    = $dir.FullName
        FolderGuid    = $dir.Name
        GpoGuid       = $folderGuid
        DisplayName   = $displayName
        Domain        = $domain
        CreatedTime   = ConvertTo-GraphDate $createdTime
        ModifiedTime  = ConvertTo-GraphDate $modifiedTime
        ContentFile   = $contentFile
        OverwriteId   = $null
    })
}

if ($localBackups.Count -eq 0) {
    Write-Warning '  No GPO backup folders found in the selected directory.'
    exit 1
}

Write-Host "  Found $($localBackups.Count) GPO backup(s):" -ForegroundColor Green
foreach ($b in $localBackups) {
    Write-Host ("    {0,-48} [{1}]" -f $b.DisplayName, $b.GpoGuid) -ForegroundColor Gray
}
#endregion

# ============================================================
#region  GPO SELECTION
# ============================================================
Write-Section 'GPO Selection'

$selForm                    = New-Object System.Windows.Forms.Form
$selForm.Text               = 'GPO Analytics — Select GPOs to Upload'
$selForm.Size               = New-Object System.Drawing.Size(760, 530)
$selForm.StartPosition      = 'CenterScreen'
$selForm.FormBorderStyle    = 'FixedDialog'
$selForm.MaximizeBox        = $false
$selForm.MinimizeBox        = $false
$selForm.Font               = New-Object System.Drawing.Font('Segoe UI', 9)

$selLbl          = New-Object System.Windows.Forms.Label
$selLbl.Text     = "Select the GPO backups to upload to Intune GPO Analytics.`r`nAll backups are pre-selected; uncheck any you want to skip."
$selLbl.Location = New-Object System.Drawing.Point(12, 12)
$selLbl.Size     = New-Object System.Drawing.Size(724, 36)
$selForm.Controls.Add($selLbl)

$selLv               = New-Object System.Windows.Forms.ListView
$selLv.Location      = New-Object System.Drawing.Point(12, 54)
$selLv.Size          = New-Object System.Drawing.Size(724, 390)
$selLv.View          = [System.Windows.Forms.View]::Details
$selLv.CheckBoxes    = $true
$selLv.FullRowSelect = $true
$selLv.GridLines     = $true

foreach ($hdr in @('GPO Name', 'Last Modified', 'Backup GUID')) {
    $col       = New-Object System.Windows.Forms.ColumnHeader
    $col.Text  = $hdr
    $col.Width = switch ($hdr) { 'GPO Name' { 300 } 'Last Modified' { 140 } default { 272 } }
    $selLv.Columns.Add($col) | Out-Null
}

foreach ($b in $localBackups) {
    $item = New-Object System.Windows.Forms.ListViewItem($b.DisplayName)
    $item.SubItems.Add($b.ModifiedTime) | Out-Null
    $item.SubItems.Add($b.GpoGuid)      | Out-Null
    $item.Checked = $true
    $item.Tag     = $b
    $selLv.Items.Add($item) | Out-Null
}
$selForm.Controls.Add($selLv)

$btnSelAll3          = New-Object System.Windows.Forms.Button
$btnSelAll3.Text     = 'Select All'
$btnSelAll3.Location = New-Object System.Drawing.Point(12, 456)
$btnSelAll3.Size     = New-Object System.Drawing.Size(90, 28)
$btnSelAll3.Add_Click({ foreach ($it in $selLv.Items) { $it.Checked = $true } })
$selForm.Controls.Add($btnSelAll3)

$btnClrAll3          = New-Object System.Windows.Forms.Button
$btnClrAll3.Text     = 'Clear All'
$btnClrAll3.Location = New-Object System.Drawing.Point(110, 456)
$btnClrAll3.Size     = New-Object System.Drawing.Size(90, 28)
$btnClrAll3.Add_Click({ foreach ($it in $selLv.Items) { $it.Checked = $false } })
$selForm.Controls.Add($btnClrAll3)

$btnUpload              = New-Object System.Windows.Forms.Button
$btnUpload.Text         = 'Upload Selected'
$btnUpload.Location     = New-Object System.Drawing.Point(556, 456)
$btnUpload.Size         = New-Object System.Drawing.Size(108, 28)
$btnUpload.DialogResult = [System.Windows.Forms.DialogResult]::OK
$selForm.AcceptButton   = $btnUpload
$selForm.Controls.Add($btnUpload)

$btnSelCancel              = New-Object System.Windows.Forms.Button
$btnSelCancel.Text         = 'Cancel'
$btnSelCancel.Location     = New-Object System.Drawing.Point(672, 456)
$btnSelCancel.Size         = New-Object System.Drawing.Size(68, 28)
$btnSelCancel.DialogResult = [System.Windows.Forms.DialogResult]::Cancel
$selForm.CancelButton      = $btnSelCancel
$selForm.Controls.Add($btnSelCancel)

if ($selForm.ShowDialog() -ne [System.Windows.Forms.DialogResult]::OK) {
    Write-Host '  Cancelled.' -ForegroundColor Yellow
    exit 0
}

$selectedBackups = [System.Collections.Generic.List[PSCustomObject]]::new()
foreach ($it in $selLv.Items) {
    if ($it.Checked) { $selectedBackups.Add($it.Tag) }
}

if ($selectedBackups.Count -eq 0) {
    Write-Host '  No GPOs selected — nothing to do.' -ForegroundColor Yellow
    exit 0
}

$localBackups = $selectedBackups
Write-Host "  Selected $($localBackups.Count) of $($selLv.Items.Count) GPO(s) for upload." -ForegroundColor Green
#endregion

# ============================================================
#region  AUTHENTICATION
# ============================================================
Write-Section 'Authentication'

# Public client ID for Microsoft Graph Command Line Tools.
# Supports delegated access with user sign-in; uses WAM on Windows 10/11.
$graphClientId = '14d82eec-204b-4c2f-b7e8-296a70dab67e'
$graphScopes   = @('https://graph.microsoft.com/DeviceManagementConfiguration.ReadWrite.All')

Write-Host '  Signing in interactively (private browser window opens)...' -ForegroundColor Gray
Write-Host '  Enter your username and password in the browser window.' -ForegroundColor Gray
$msalToken = $null

# Compile a native C# delegate for browser-launching.
# PowerShell scriptblocks cannot be called from MSAL.NET thread-pool threads (no runspace),
# so the browser open logic must live entirely in managed C# code.
if (-not ([System.Management.Automation.PSTypeName]'MsalBrowserHelper').Type) {
    Add-Type -TypeDefinition @'
using System;
using System.Diagnostics;
using System.IO;
using System.Threading.Tasks;

public static class MsalBrowserHelper
{
    public static Func<Uri, Task> PrivateBrowserLauncher()
    {
        return uri => {
            string url = uri.AbsoluteUri;
            string[][] browsers = new string[][] {
                new[] { Environment.GetFolderPath(Environment.SpecialFolder.ProgramFilesX86)      + @"\Microsoft\Edge\Application\msedge.exe",  "--inprivate" },
                new[] { Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles)         + @"\Microsoft\Edge\Application\msedge.exe",  "--inprivate" },
                new[] { Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData) + @"\Microsoft\Edge\Application\msedge.exe",  "--inprivate" },
                new[] { Environment.GetFolderPath(Environment.SpecialFolder.ProgramFilesX86)      + @"\Google\Chrome\Application\chrome.exe",   "--incognito" },
                new[] { Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles)         + @"\Google\Chrome\Application\chrome.exe",   "--incognito" },
                new[] { Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData) + @"\Google\Chrome\Application\chrome.exe",   "--incognito" }
            };
            foreach (var b in browsers)
            {
                if (File.Exists(b[0]))
                {
                    Process.Start(b[0], b[1] + " \"" + url + "\"");
                    return Task.CompletedTask;
                }
            }
            Process.Start(new ProcessStartInfo { FileName = url, UseShellExecute = true });
            return Task.CompletedTask;
        };
    }
}
'@
}

$pca = [Microsoft.Identity.Client.PublicClientApplicationBuilder]::Create($graphClientId)
$pca = $pca.WithAuthority('https://login.microsoftonline.com/common').WithDefaultRedirectUri().Build()

$sysWebOpts = New-Object Microsoft.Identity.Client.SystemWebViewOptions
$sysWebOpts.OpenBrowserAsync = [MsalBrowserHelper]::PrivateBrowserLauncher()

$cts     = [System.Threading.CancellationTokenSource]::new([System.TimeSpan]::FromMinutes(5))
$builder = $pca.AcquireTokenInteractive([string[]]$graphScopes).WithUseEmbeddedWebView($false).WithSystemWebViewOptions($sysWebOpts)
$msalToken = $builder.ExecuteAsync($cts.Token).GetAwaiter().GetResult()

$script:accessToken = $msalToken.AccessToken
Write-Host "  Signed in as   : $($msalToken.Account.Username)" -ForegroundColor Green
Write-Host "  Token expires  : $($msalToken.ExpiresOn.LocalDateTime.ToString('HH:mm'))" -ForegroundColor Gray
$tokenMinutesLeft = [int](($msalToken.ExpiresOn - [DateTimeOffset]::Now).TotalMinutes)
if ($tokenMinutesLeft -lt 20) {
    Write-Warning "  Token expires in $tokenMinutesLeft min — uploads that exceed this window will fail with 401."
}
#endregion

# ============================================================
#region  GRAPH API HELPER
# ============================================================
$graphBase = 'https://graph.microsoft.com/beta'

function Invoke-GraphApi {
    param(
        [string]$Method,
        [string]$Uri,
        [object]$Body     = $null,
        [switch]$AllPages
    )

    $headers = @{ Authorization = "Bearer $script:accessToken" }
    if ($null -ne $Body) { $headers['Content-Type'] = 'application/json' }

    $params = @{
        Method      = $Method
        Headers     = $headers
        ErrorAction = 'Stop'
    }
    if ($null -ne $Body) { $params['Body'] = ($Body | ConvertTo-Json -Depth 20 -Compress) }

    if (-not $AllPages) {
        $params['Uri'] = $Uri
        return Invoke-RestMethod @params
    }

    $all  = [System.Collections.Generic.List[object]]::new()
    $next = $Uri
    while ($next) {
        $params['Uri'] = $next
        $page  = Invoke-RestMethod @params
        $next  = if ($page.PSObject.Properties['@odata.nextLink']) { $page.'@odata.nextLink' } else { $null }
        if ($page.PSObject.Properties['value'] -and $page.value) { foreach ($item in $page.value) { $all.Add($item) } }
    }
    return $all.ToArray()
}
#endregion

# ============================================================
#region  CHECK EXISTING REPORTS
# ============================================================
Write-Section 'Checking Existing GPO Analytics Reports'

Write-Host '  Fetching existing reports from Intune...' -ForegroundColor Gray
$existingReports = Invoke-GraphApi -Method GET -Uri "$graphBase/deviceManagement/groupPolicyMigrationReports" -AllPages
Write-Host "  $($existingReports.Count) existing report(s) found." -ForegroundColor Gray

$byGuid = @{}
$byName = @{}
foreach ($r in $existingReports) {
    $rg = if ($r.PSObject.Properties['groupPolicyBackupOptionalId']) { "$($r.groupPolicyBackupOptionalId)".Trim('{}').ToUpper() } else { '' }
    $rn = if ($r.PSObject.Properties['groupPolicyDisplayName'])      { "$($r.groupPolicyDisplayName)" }                         else { '' }
    if ($rg) { $byGuid[$rg] = $r }
    if ($rn) { $byName[$rn] = $r }
}
#endregion

# ============================================================
#region  CONFLICT DETECTION
# ============================================================
$toUpload  = [System.Collections.Generic.List[PSCustomObject]]::new()
$conflicts = [System.Collections.Generic.List[PSCustomObject]]::new()

foreach ($b in $localBackups) {
    $existing   = $byGuid[$b.GpoGuid]
    $matchType  = 'GUID'
    if ($null -eq $existing) {
        $existing  = $byName[$b.DisplayName]
        $matchType = 'Name only'
    }
    if ($null -ne $existing) {
        $conflicts.Add([PSCustomObject]@{ Backup = $b; Existing = $existing; MatchType = $matchType })
    } else {
        $toUpload.Add($b)
    }
}
#endregion

# ============================================================
#region  OVERWRITE DIALOG
# ============================================================
$skipped = 0

if ($conflicts.Count -gt 0) {
    $form = New-Object System.Windows.Forms.Form
    $form.Text            = 'GPO Analytics — Overwrite Existing Reports?'
    $form.Size            = New-Object System.Drawing.Size(760, 540)
    $form.StartPosition   = 'CenterScreen'
    $form.FormBorderStyle = 'FixedDialog'
    $form.MaximizeBox     = $false
    $form.MinimizeBox     = $false
    $form.Font            = New-Object System.Drawing.Font('Segoe UI', 9)

    $lbl          = New-Object System.Windows.Forms.Label
    $lbl.Text     = "The following GPOs already exist in Intune GPO Analytics.`r`nCheck those you want to overwrite — unchecked GPOs keep their existing report:"
    $lbl.Location = New-Object System.Drawing.Point(12, 12)
    $lbl.Size     = New-Object System.Drawing.Size(724, 36)
    $form.Controls.Add($lbl)

    $lv               = New-Object System.Windows.Forms.ListView
    $lv.Location      = New-Object System.Drawing.Point(12, 54)
    $lv.Size          = New-Object System.Drawing.Size(724, 346)
    $lv.View          = [System.Windows.Forms.View]::Details
    $lv.CheckBoxes    = $true
    $lv.FullRowSelect = $true
    $lv.GridLines     = $true

    foreach ($hdr in @('GPO Name', 'Local Backup Date', 'Existing in Intune', 'Match')) {
        $col       = New-Object System.Windows.Forms.ColumnHeader
        $col.Text  = $hdr
        $col.Width = switch ($hdr) { 'GPO Name' { 270 } 'Match' { 90 } default { 170 } }
        $lv.Columns.Add($col) | Out-Null
    }

    foreach ($c in $conflicts) {
        $intuneDate = ''
        if ($c.Existing.PSObject.Properties['groupPolicyLastModifiedDateTime'] -and $c.Existing.groupPolicyLastModifiedDateTime) {
            try { $intuneDate = ([datetime]$c.Existing.groupPolicyLastModifiedDateTime).ToString('yyyy-MM-dd HH:mm') } catch { }
        }
        $item = New-Object System.Windows.Forms.ListViewItem($c.Backup.DisplayName)
        $item.SubItems.Add($c.Backup.ModifiedTime)                                     | Out-Null
        $item.SubItems.Add($intuneDate)                                                 | Out-Null
        $item.SubItems.Add($c.MatchType)                                                | Out-Null
        $item.Checked = $false
        $item.Tag     = $c
        $lv.Items.Add($item) | Out-Null
    }

    if ($conflicts | Where-Object { $_.MatchType -eq 'Name only' }) {
        $warnLbl          = New-Object System.Windows.Forms.Label
        $warnLbl.Text     = 'Warning: entries marked "Name only" matched by display name, not GUID. Overwriting may delete a report from a different GPO with the same name.'
        $warnLbl.ForeColor = [System.Drawing.Color]::DarkOrange
        $warnLbl.Location = New-Object System.Drawing.Point(12, 406)
        $warnLbl.Size     = New-Object System.Drawing.Size(724, 32)
        $form.Controls.Add($warnLbl)
    }
    $form.Controls.Add($lv)

    $btnSelAll          = New-Object System.Windows.Forms.Button
    $btnSelAll.Text     = 'Select All'
    $btnSelAll.Location = New-Object System.Drawing.Point(12, 450)
    $btnSelAll.Size     = New-Object System.Drawing.Size(90, 28)
    $btnSelAll.Add_Click({ foreach ($it in $lv.Items) { $it.Checked = $true } })
    $form.Controls.Add($btnSelAll)

    $btnClrAll          = New-Object System.Windows.Forms.Button
    $btnClrAll.Text     = 'Clear All'
    $btnClrAll.Location = New-Object System.Drawing.Point(110, 450)
    $btnClrAll.Size     = New-Object System.Drawing.Size(90, 28)
    $btnClrAll.Add_Click({ foreach ($it in $lv.Items) { $it.Checked = $false } })
    $form.Controls.Add($btnClrAll)

    $btnContinue               = New-Object System.Windows.Forms.Button
    $btnContinue.Text          = 'Continue'
    $btnContinue.Location      = New-Object System.Drawing.Point(576, 450)
    $btnContinue.Size          = New-Object System.Drawing.Size(80, 28)
    $btnContinue.DialogResult  = [System.Windows.Forms.DialogResult]::OK
    $form.AcceptButton         = $btnContinue
    $form.Controls.Add($btnContinue)

    $btnCancel              = New-Object System.Windows.Forms.Button
    $btnCancel.Text         = 'Cancel'
    $btnCancel.Location     = New-Object System.Drawing.Point(664, 450)
    $btnCancel.Size         = New-Object System.Drawing.Size(68, 28)
    $btnCancel.DialogResult = [System.Windows.Forms.DialogResult]::Cancel
    $form.CancelButton      = $btnCancel
    $form.Controls.Add($btnCancel)

    if ($form.ShowDialog() -ne [System.Windows.Forms.DialogResult]::OK) {
        Write-Host '  Cancelled.' -ForegroundColor Yellow
        exit 0
    }

    foreach ($it in $lv.Items) {
        $conflict = $it.Tag
        if ($it.Checked) {
            $conflict.Backup.OverwriteId = $conflict.Existing.id
            $toUpload.Add($conflict.Backup)
        } else {
            $skipped++
            Write-Host "  Kept existing  : $($conflict.Backup.DisplayName)" -ForegroundColor DarkGray
        }
    }
}
#endregion

# ============================================================
#region  UPLOAD
# ============================================================
Write-Section 'Uploading to Intune GPO Analytics'

if ($toUpload.Count -eq 0) {
    Write-Host '  Nothing to upload.' -ForegroundColor Yellow
    Write-Host ''
    exit 0
}

$uploaded = 0
$failed   = 0

foreach ($b in $toUpload) {
    Write-Host "  Processing : $($b.DisplayName)..." -ForegroundColor Gray

    $b64  = [Convert]::ToBase64String([System.IO.File]::ReadAllBytes($b.ContentFile))
    $ouDn = if ($b.Domain) { 'DC=' + ($b.Domain.TrimEnd('.') -replace '\.', ',DC=') } else { $b.DisplayName }

    # For overwrites: delete the existing report first, then re-upload.
    if ($b.OverwriteId) {
        Write-Host "    Deleting existing report ($($b.OverwriteId))..." -ForegroundColor Yellow
        try {
            Invoke-GraphApi -Method DELETE -Uri "$graphBase/deviceManagement/groupPolicyMigrationReports/$($b.OverwriteId)"
            Write-Host '    Deleted.' -ForegroundColor Green
        } catch {
            Write-Warning "    Delete failed — skipping upload for $($b.DisplayName): $_"
            $failed++
            continue
        }
    }

    $body = [ordered]@{
        groupPolicyObjectFile = [ordered]@{
            '@odata.type'        = '#microsoft.graph.groupPolicyObjectFile'
            ouDistinguishedName  = $ouDn
            content              = $b64
            lastModifiedDateTime = $b.ModifiedTime
        }
    }

    try {
        $resp   = Invoke-GraphApi -Method POST -Uri "$graphBase/deviceManagement/groupPolicyMigrationReports/createMigrationReport" -Body $body
        $respId = if ($resp.PSObject.Properties['value']) { $resp.value } elseif ($resp.PSObject.Properties['id']) { $resp.id } else { '' }
        Write-Host "    Uploaded.  id = $respId" -ForegroundColor Green
        $uploaded++
    } catch {
        Write-Warning "    Upload failed for $($b.DisplayName): $_"
        $failed++
    }
}
#endregion

# ============================================================
#region  SUMMARY
# ============================================================
Write-Section 'Summary'

Write-Host ("  Uploaded  : {0}" -f $uploaded) -ForegroundColor $(if ($uploaded -gt 0) { 'Green' } else { 'Gray' })
Write-Host ("  Skipped   : {0}" -f $skipped)  -ForegroundColor DarkGray
Write-Host ("  Failed    : {0}" -f $failed)   -ForegroundColor $(if ($failed -gt 0) { 'Red' } else { 'Gray' })
Write-Host ''
if ($uploaded -gt 0) {
    Write-Host '  Review results:  Microsoft Intune → Devices → Manage devices → Group Policy analytics' -ForegroundColor Cyan
}
Write-Host ('=' * 60) -ForegroundColor Cyan
Write-Host ''
#endregion

if ($failed -gt 0) { exit 1 }
