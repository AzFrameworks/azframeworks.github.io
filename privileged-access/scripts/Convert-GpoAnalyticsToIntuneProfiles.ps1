#Requires -Version 7.0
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
    Converts Group Policy Analytics migration reports into Intune configuration profiles.

.DESCRIPTION
    Reads Group Policy migration reports from Microsoft Intune (via Microsoft Graph beta API),
    presents a selection window so the operator can choose which reports to convert, then
    creates a Windows 10 Custom OMA-URI device configuration profile in Intune for each one.
    The operator is prompted to sign in on every run; no Graph session is reused or left open.

.EXAMPLE
    .\Convert-GpoAnalyticsToIntuneProfiles.ps1

    Opens the report selection window, then a window in which the operator chooses the
    scope tag(s) for the new profiles (EUD, PAW or both), then converts the chosen reports.

.EXAMPLE
    .\Convert-GpoAnalyticsToIntuneProfiles.ps1 -WhatIf

    Shows what profiles would be created without making any changes.

.NOTES
    Author  : Daniel Metzger
    Requires: Microsoft.Graph.Authentication module
    API     : Microsoft Graph beta
#>

[CmdletBinding(SupportsShouldProcess)]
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

Confirm-ScriptDisclaimer -ScriptName 'Convert-GpoAnalyticsToIntuneProfiles.ps1'

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

#region ── Prerequisites ────────────────────────────────────────────────────────

$requiredModule = 'Microsoft.Graph.Authentication'

if (-not (Get-Module -ListAvailable -Name $requiredModule)) {
    Write-Host "  Module '$requiredModule' not found. Installing from PSGallery ..." -ForegroundColor Cyan
    try {
        Install-Module -Name $requiredModule -Scope CurrentUser -Force -AllowClobber -ErrorAction Stop
        Write-Host "  Module installed successfully." -ForegroundColor Green
    } catch {
        $exMsg = $_.Exception.Message
        throw "Failed to install '$requiredModule': $exMsg"
    }
}

if (-not (Get-Module -Name $requiredModule)) {
    Write-Host "  Importing module '$requiredModule' ..." -ForegroundColor Cyan
    Import-Module -Name $requiredModule -ErrorAction Stop
    Write-Host "  Module imported." -ForegroundColor Green
}

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
[System.Windows.Forms.Application]::EnableVisualStyles()

#endregion

#region ── Graph Connection ─────────────────────────────────────────────────────

$requiredScopes = @('DeviceManagementConfiguration.ReadWrite.All', 'DeviceManagementRBAC.Read.All')

# Always sign in fresh — no existing session is reused and the session is closed at exit.
$ctx = Get-MgContext
if ($null -ne $ctx) {
    Write-Host '  Closing existing Graph session before sign-in ...' -ForegroundColor Gray
    Disconnect-MgGraph -ErrorAction SilentlyContinue | Out-Null
}

Write-Host '  Opening browser for sign-in ...' -ForegroundColor Cyan
Connect-MgGraph -Scopes $requiredScopes -ErrorAction Stop
$ctx = Get-MgContext
Write-Host "  Connected as: $($ctx.Account) (tenant: $($ctx.TenantId))" -ForegroundColor Green

# Verify that all required scopes are present in the token.
# DeviceManagementConfiguration.ReadWrite.All requires tenant-level admin consent for the
# Microsoft Graph PowerShell app. If only the read scope was consented previously, write
# operations return 403 even for Global Admins.
$missingScopes = @($requiredScopes | Where-Object { $_ -notin $ctx.Scopes })
if ($missingScopes.Count -gt 0) {
    Write-Host ''
    Write-Warning "The following required scopes are missing from the access token:"
    foreach ($s in $missingScopes) { Write-Warning "    $s" }
    Write-Warning "Profile creation will fail with 403 Forbidden until admin consent is granted."
    Write-Warning "Fix: Azure portal → Enterprise applications → 'Microsoft Graph Command Line Tools' → Permissions → Grant admin consent for your organisation."
    Disconnect-MgGraph -ErrorAction SilentlyContinue | Out-Null
    exit 1
}

#endregion

#region ── Scope Tag Lookup ─────────────────────────────────────────────────────

# Scope tags offered in the scope tag window. Add entries here to offer more tags.
$scopeTagChoices = @(
    [ordered]@{ Name = 'EUD'; Description = 'End-user devices'; Id = $null }
    [ordered]@{ Name = 'PAW'; Description = 'Privileged access workstations'; Id = $null }
)

Write-Host ''
Write-Host "  Looking up scope tags $(($scopeTagChoices | ForEach-Object { $_.Name }) -join ', ') ..." -ForegroundColor Cyan

foreach ($choice in $scopeTagChoices) {
    try {
        $stUri    = "https://graph.microsoft.com/beta/deviceManagement/roleScopeTags?`$filter=displayName eq '$($choice.Name)'"
        $stResult = Invoke-MgGraphRequest -Method GET -Uri $stUri -ErrorAction Stop
        if ($null -ne $stResult.value -and @($stResult.value).Count -gt 0) {
            $choice.Id = [string](@($stResult.value)[0].id)
            Write-Host "  $($choice.Name) scope tag found (id: $($choice.Id))." -ForegroundColor Green
        } else {
            Write-Warning "  $($choice.Name) scope tag not found in this tenant — it cannot be selected."
        }
    } catch {
        $exMsg = $_.Exception.Message
        Write-Warning "  Could not look up $($choice.Name) scope tag: $exMsg — it cannot be selected."
    }
}

$eudScopeTagIds = @()   # filled from the scope tag window; explicit empty removes the default tag

#endregion

#region ── Helper Functions ─────────────────────────────────────────────────────

function Get-GraphErrorDetail {
    param([string]$RawDetails, [string]$FallbackMsg)
    if (-not $RawDetails) { return $FallbackMsg }
    try {
        $errObj = $RawDetails | ConvertFrom-Json
        if ($errObj.PSObject.Properties['error'] -and $errObj.error.PSObject.Properties['message']) {
            return $errObj.error.message
        }
    } catch {}
    return $RawDetails
}

function Get-AllPages {
    <#
    .SYNOPSIS
        Retrieves all pages of a paged Microsoft Graph API response.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [string]$Uri
    )

    $results = [System.Collections.Generic.List[object]]::new()
    do {
        $response = Invoke-MgGraphRequest -Method GET -Uri $Uri -ErrorAction Stop
        # Use bracket notation for hashtables and PSObject.Properties for PSCustomObjects —
        # both are safe under Set-StrictMode -Version Latest when the key is absent.
        $isDict  = $response -is [System.Collections.IDictionary]
        $page    = if ($isDict) { $response['value'] } else { if ($response.PSObject.Properties['value']) { $response.value } else { $null } }
        $nextUri = if ($isDict) { $response['@odata.nextLink'] } else { if ($response.PSObject.Properties['@odata.nextLink']) { $response.'@odata.nextLink' } else { $null } }
        if ($null -ne $page) { foreach ($item in $page) { $results.Add($item) } }
        $Uri = $nextUri
    } while ($Uri)

    return , $results
}

function ConvertTo-OmaSetting {
    <#
    .SYNOPSIS
        Converts a single GPO setting mapping object into an Intune OMA-URI setting hashtable.
    #>
    [CmdletBinding()]
    [OutputType([hashtable])]
    param(
        [Parameter(Mandatory)]
        [object]$SettingMapping
    )

    # settingValue is machine-readable; settingDisplayValue is a human label that may not
    # match what the OMA-URI setting expects. Prefer settingValue; use settingDisplayValue
    # for toggle detection and as a fallback when settingValue is absent.
    $displayVal = if ($null -ne $SettingMapping.settingDisplayValue -and $SettingMapping.settingDisplayValue -ne '') { [string]$SettingMapping.settingDisplayValue } else { '' }
    $machineVal = if ($null -ne $SettingMapping.settingValue        -and $SettingMapping.settingValue        -ne '') { [string]$SettingMapping.settingValue }        else { '' }
    $rawValue   = if ($machineVal -ne '') { $machineVal } elseif ($displayVal -ne '') { $displayVal } else { '' }

    # Resolve display name: prefer settingDisplayName, then settingName, then mdmSettingUri
    $rawDisplayName = ''
    if ($null -ne $SettingMapping.settingDisplayName -and
        $SettingMapping.settingDisplayName -ne '') {
        $rawDisplayName = [string]$SettingMapping.settingDisplayName
    } elseif ($null -ne $SettingMapping.settingName -and
              $SettingMapping.settingName -ne '') {
        $rawDisplayName = [string]$SettingMapping.settingName
    } else {
        $rawDisplayName = [string]$SettingMapping.mdmSettingUri
    }

    # Truncate display name to 200 characters
    $displayName = if ($rawDisplayName.Length -gt 200) {
        $rawDisplayName.Substring(0, 200)
    } else {
        $rawDisplayName
    }

    $omaUri      = [string]$SettingMapping.mdmSettingUri
    $description = "GPO value: $rawValue"

    # Determine OMA type and value
    # a. ADMX-based or Enabled/Disabled toggle
    $isAdmx        = $omaUri -match '/Policy/Config/ADMX_'
    $isToggle      = $displayVal -eq 'Enabled' -or $displayVal -eq 'Disabled' -or $rawValue -eq 'Enabled' -or $rawValue -eq 'Disabled'
    $admxNeedsData = $isAdmx

    # Flag ADMX settings that require data elements (URL, list, number) beyond enabled/disabled.
    # The migration report does not carry those elements, so they must be completed manually.
    if ($admxNeedsData) { $description += ' — ADMX data elements may be incomplete; verify before assigning.' }

    if ($isAdmx -or $isToggle) {
        $isDisabled = $displayVal -eq 'Disabled' -or $rawValue -eq 'Disabled'
        $omaValue   = if ($isDisabled) { '<disabled/>' } else { '<enabled/>' }
        $omaSetting = @{
            '@odata.type' = '#microsoft.graph.omaSettingString'
            displayName   = $displayName
            description   = $description
            omaUri        = $omaUri
            value         = $omaValue
        }
    } else {
        # b. Integer?
        $intVal = $null
        $isInt  = [int]::TryParse($rawValue, [ref]$intVal)

        if ($isInt) {
            $omaSetting = @{
                '@odata.type' = '#microsoft.graph.omaSettingInteger'
                displayName   = $displayName
                description   = $description
                omaUri        = $omaUri
                value         = $intVal
            }
        } else {
            # c. Plain string fallback
            $omaSetting = @{
                '@odata.type' = '#microsoft.graph.omaSettingString'
                displayName   = $displayName
                description   = $description
                omaUri        = $omaUri
                value         = $rawValue
            }
        }
    }

    return $omaSetting
}

function New-CustomOmaProfile {
    <#
    .SYNOPSIS
        Posts a new windows10CustomConfiguration device configuration profile to Intune.
    #>
    [CmdletBinding(SupportsShouldProcess)]
    [OutputType([object])]
    param(
        [Parameter(Mandatory)]
        [string]$DisplayName,

        [Parameter(Mandatory)]
        [string]$Description,

        [Parameter(Mandatory)]
        [object[]]$OmaSettings,

        [string[]]$RoleScopeTagIds = @()
    )

    $body = @{
        '@odata.type'    = '#microsoft.graph.windows10CustomConfiguration'
        displayName      = $DisplayName
        description      = $Description
        omaSettings      = $OmaSettings
        roleScopeTagIds  = $RoleScopeTagIds
    }

    if ($PSCmdlet.ShouldProcess($DisplayName, 'Create Intune Custom OMA-URI Profile')) {
        $uri      = 'https://graph.microsoft.com/beta/deviceManagement/deviceConfigurations'
        $response = Invoke-MgGraphRequest -Method POST -Uri $uri -Body $body -ErrorAction Stop
        return $response
    }

    return $null
}

#endregion

#region ── Write-Access Probe ───────────────────────────────────────────────────

Write-Host ''
Write-Host '══════════════════════════════════════════════════════════════' -ForegroundColor Cyan
Write-Host '  Verifying write access to Intune device configurations ...' -ForegroundColor Cyan

if ($WhatIfPreference) {
    Write-Host '  [WhatIf] Write access probe skipped.' -ForegroundColor Yellow
} else {
    $authTestName = "TEMP_WriteTest_$([System.Guid]::NewGuid().ToString('N').Substring(0,8))"
    $authTestBody = @{
        '@odata.type'   = '#microsoft.graph.windows10CustomConfiguration'
        displayName     = $authTestName
        description     = 'Temporary write-access test, deleted immediately.'
        omaSettings     = @()
        roleScopeTagIds = @()
    }

    try {
        $authTestProfile = Invoke-MgGraphRequest -Method POST `
            -Uri         'https://graph.microsoft.com/beta/deviceManagement/deviceConfigurations' `
            -Body        $authTestBody `
            -ErrorAction Stop
        Invoke-MgGraphRequest -Method DELETE `
            -Uri         "https://graph.microsoft.com/beta/deviceManagement/deviceConfigurations/$($authTestProfile.id)" `
            -ErrorAction SilentlyContinue | Out-Null
        Write-Host '  Write access confirmed.' -ForegroundColor Green
    } catch {
        $rawDetails = if ($null -ne $_.ErrorDetails) { $_.ErrorDetails.Message } else { $null }
        $is403      = ($rawDetails -match '403') -or ($_.Exception.Message -match '403')

        if ($is403) {
            # Attempt admin consent via private browser (Edge InPrivate / Chrome Incognito) to
            # bypass WAM cached tokens. MSAL is loaded in an isolated .NET load context by
            # Microsoft.Graph.Authentication, so [TypeName] literals fail — use reflection.
            Write-Host "  Write access returned 403 — requesting admin consent for tenant $($ctx.TenantId) via private browser ..." -ForegroundColor Yellow
            Write-Host '  Sign in as a Global Admin for that tenant and approve the permission request. The window times out in 2 minutes.' -ForegroundColor Yellow

            $consentDone = $false
            try {
                $msalAssembly = [System.AppDomain]::CurrentDomain.GetAssemblies() |
                    Where-Object { $_.GetName().Name -eq 'Microsoft.Identity.Client' } |
                    Select-Object -First 1
                if ($null -eq $msalAssembly) { throw 'MSAL assembly not loaded.' }

                $pcaBuilderType = $msalAssembly.GetType('Microsoft.Identity.Client.PublicClientApplicationBuilder')
                $sysWebOptsType = $msalAssembly.GetType('Microsoft.Identity.Client.SystemWebViewOptions')
                $promptType     = $msalAssembly.GetType('Microsoft.Identity.Client.Prompt')

                if (-not ([System.Management.Automation.PSTypeName]'ConsentBrowserOpener').Type) {
                    Add-Type -TypeDefinition @'
using System;
using System.Diagnostics;
using System.IO;
using System.Threading.Tasks;
public static class ConsentBrowserOpener {
    public static Task Open(Uri uri) {
        string[] edgePaths = {
            System.Environment.ExpandEnvironmentVariables(@"%ProgramFiles(x86)%\Microsoft\Edge\Application\msedge.exe"),
            System.Environment.ExpandEnvironmentVariables(@"%ProgramFiles%\Microsoft\Edge\Application\msedge.exe")
        };
        string[] chromePaths = {
            System.Environment.ExpandEnvironmentVariables(@"%ProgramFiles%\Google\Chrome\Application\chrome.exe"),
            System.Environment.ExpandEnvironmentVariables(@"%ProgramFiles(x86)%\Google\Chrome\Application\chrome.exe"),
            System.Environment.ExpandEnvironmentVariables(@"%LocalAppData%\Google\Chrome\Application\chrome.exe")
        };
        foreach (var path in edgePaths) {
            if (File.Exists(path)) {
                try { Process.Start(new ProcessStartInfo(path, "--inprivate " + uri.AbsoluteUri) { UseShellExecute = true }); return Task.CompletedTask; } catch {}
            }
        }
        foreach (var path in chromePaths) {
            if (File.Exists(path)) {
                try { Process.Start(new ProcessStartInfo(path, "--incognito " + uri.AbsoluteUri) { UseShellExecute = true }); return Task.CompletedTask; } catch {}
            }
        }
        Process.Start(new ProcessStartInfo(uri.AbsoluteUri) { UseShellExecute = true });
        return Task.CompletedTask;
    }
}
'@
                }

                $sysWebOpts   = [Activator]::CreateInstance($sysWebOptsType)
                $openProp     = $sysWebOptsType.GetProperty('OpenBrowserAsync')
                $funcType     = [System.Func[[System.Uri],[System.Threading.Tasks.Task]]]
                $openDelegate = [System.Delegate]::CreateDelegate($funcType, [ConsentBrowserOpener].GetMethod('Open'))
                $openProp.SetValue($sysWebOpts, $openDelegate)

                $consentPrompt  = $promptType.GetField('Consent', [System.Reflection.BindingFlags]'Public,Static').GetValue($null)
                $graphClientId  = '14d82eec-204b-4c2f-b7e8-296a70dab67e'
                $graphScopes    = [string[]]@('DeviceManagementConfiguration.ReadWrite.All', 'DeviceManagementRBAC.Read.All')
                $pca            = $pcaBuilderType::Create($graphClientId).WithRedirectUri('http://localhost').WithAuthority("https://login.microsoftonline.com/$($ctx.TenantId)").Build()
                $consentBuilder = $pca.AcquireTokenInteractive($graphScopes).WithUseEmbeddedWebView($false).WithSystemWebViewOptions($sysWebOpts).WithPrompt($consentPrompt)
                $cts            = [System.Threading.CancellationTokenSource]::new(120000)
                $consentResult  = $consentBuilder.ExecuteAsync($cts.Token).GetAwaiter().GetResult()

                if ($null -ne $consentResult -and $null -ne $consentResult.AccessToken) {
                    $consentDone  = $true
                    $consentToken = $consentResult.AccessToken
                    Write-Host '  Consent granted — reconnecting with new token ...' -ForegroundColor Cyan
                }
            } catch [System.OperationCanceledException] {
                Write-Warning '  Consent sign-in timed out (2 minutes). Re-run the script to try again.'
            } catch {
                Write-Warning "  Consent flow failed: $($_.Exception.Message)"
            }

            if ($consentDone) {
                # The Graph module still holds the pre-consent cached token. Reconnect using
                # the token we just obtained so we bypass WAM's stale cache entirely.
                Disconnect-MgGraph -ErrorAction SilentlyContinue | Out-Null
                $secureToken = ConvertTo-SecureString $consentToken -AsPlainText -Force
                Connect-MgGraph -AccessToken $secureToken -ErrorAction Stop

                try {
                    $authTestProfile2 = Invoke-MgGraphRequest -Method POST `
                        -Uri         'https://graph.microsoft.com/beta/deviceManagement/deviceConfigurations' `
                        -Body        $authTestBody `
                        -ErrorAction Stop
                    Invoke-MgGraphRequest -Method DELETE `
                        -Uri         "https://graph.microsoft.com/beta/deviceManagement/deviceConfigurations/$($authTestProfile2.id)" `
                        -ErrorAction SilentlyContinue | Out-Null
                    Write-Host '  Write access confirmed.' -ForegroundColor Green
                } catch {
                    $rd2    = if ($null -ne $_.ErrorDetails) { $_.ErrorDetails.Message } else { $null }
                    $detail = Get-GraphErrorDetail -RawDetails $rd2 -FallbackMsg $_.Exception.Message
                    Write-Warning "  Write access still failed after consent: $detail"
                    Write-Warning '  Possible causes:'
                    Write-Warning '    1. Intune RBAC: the account lacks a role with DeviceManagementConfiguration write permission.'
                    Write-Warning '       Check: Intune portal → Tenant administration → Roles → All roles.'
                    Write-Warning '    2. Conditional Access: a policy is blocking this app or device from write operations.'
                    Disconnect-MgGraph -ErrorAction SilentlyContinue | Out-Null
                    exit 1
                }
            } else {
                $detail = Get-GraphErrorDetail -RawDetails $rawDetails -FallbackMsg $_.Exception.Message
                Write-Warning "  Write access test failed: $detail"
                Write-Warning '  Possible causes:'
                Write-Warning '    1. Intune RBAC: the account lacks a role with DeviceManagementConfiguration write permission.'
                Write-Warning '       Check: Intune portal → Tenant administration → Roles → All roles.'
                Write-Warning '    2. Conditional Access: a policy is blocking this app or device from write operations.'
                Write-Warning '    3. Admin consent not granted for DeviceManagementConfiguration.ReadWrite.All.'
                Write-Warning '       Fix: Entra ID → Enterprise applications → "Microsoft Graph Command Line Tools" → Permissions → Grant admin consent.'
                Disconnect-MgGraph -ErrorAction SilentlyContinue | Out-Null
                exit 1
            }
        } else {
            $detail = Get-GraphErrorDetail -RawDetails $rawDetails -FallbackMsg $_.Exception.Message
            Write-Warning "  Write access test failed: $detail"
            Disconnect-MgGraph -ErrorAction SilentlyContinue | Out-Null
            exit 1
        }
    }
}

#endregion

#region ── Fetch GPO Migration Reports ──────────────────────────────────────────

Write-Host ''
Write-Host '══════════════════════════════════════════════════════════════' -ForegroundColor Cyan
Write-Host '  Fetching Group Policy Analytics migration reports ...'       -ForegroundColor Cyan
Write-Host '══════════════════════════════════════════════════════════════' -ForegroundColor Cyan

$reportsUri  = 'https://graph.microsoft.com/beta/deviceManagement/groupPolicyMigrationReports'
$allReports  = Get-AllPages -Uri $reportsUri

Write-Host "  Total reports fetched: $($allReports.Count)" -ForegroundColor Cyan

$qualifyingReports = @($allReports | Where-Object {
    $null -ne $_.supportedSettingsCount -and ([int]$_.supportedSettingsCount) -gt 0
})

if ($qualifyingReports.Count -eq 0) {
    Write-Warning 'No reports with migratable settings found (supportedSettingsCount > 0). Nothing to convert.'
    Disconnect-MgGraph -ErrorAction SilentlyContinue | Out-Null
    return
}

Write-Host "  Reports with migratable settings: $($qualifyingReports.Count)" -ForegroundColor Green
Write-Host ''

#endregion

#region ── GPO Selection ────────────────────────────────────────────────────────

Write-Host '══════════════════════════════════════════════════════════════' -ForegroundColor Cyan
Write-Host '  Select reports to convert'                                   -ForegroundColor Cyan
Write-Host '══════════════════════════════════════════════════════════════' -ForegroundColor Cyan

$selForm                    = New-Object System.Windows.Forms.Form
$selForm.Text               = 'GPO Analytics — Select Reports to Convert'
$selForm.Size               = New-Object System.Drawing.Size(760, 530)
$selForm.StartPosition      = 'CenterScreen'
$selForm.FormBorderStyle    = 'FixedDialog'
$selForm.MaximizeBox        = $false
$selForm.MinimizeBox        = $false
$selForm.Font               = New-Object System.Drawing.Font('Segoe UI', 9)

$selLbl          = New-Object System.Windows.Forms.Label
$selLbl.Text     = "Select the GPO Analytics reports to convert to Intune configuration profiles.`r`nAll qualifying reports are pre-selected; uncheck those you want to skip."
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

foreach ($hdr in @('GPO Name', 'Supported Settings', 'Total Settings')) {
    $col       = New-Object System.Windows.Forms.ColumnHeader
    $col.Text  = $hdr
    $col.Width = switch ($hdr) { 'GPO Name' { 400 } default { 158 } }
    $selLv.Columns.Add($col) | Out-Null
}

foreach ($report in $qualifyingReports) {
    $supported = if ($null -ne $report.supportedSettingsCount) { [string]([int]$report.supportedSettingsCount) } else { '0' }
    $total     = if ($null -ne $report.totalSettingsCount)     { [string]([int]$report.totalSettingsCount) }     else { '0' }
    $item = New-Object System.Windows.Forms.ListViewItem([string]$report.displayName)
    $item.SubItems.Add($supported) | Out-Null
    $item.SubItems.Add($total)     | Out-Null
    $item.Checked = $true
    $item.Tag     = $report
    $selLv.Items.Add($item) | Out-Null
}
$selForm.Controls.Add($selLv)

$btnSelAll              = New-Object System.Windows.Forms.Button
$btnSelAll.Text         = 'Select All'
$btnSelAll.Location     = New-Object System.Drawing.Point(12, 456)
$btnSelAll.Size         = New-Object System.Drawing.Size(90, 28)
$btnSelAll.Add_Click({ foreach ($it in $selLv.Items) { $it.Checked = $true } })
$selForm.Controls.Add($btnSelAll)

$btnClrAll              = New-Object System.Windows.Forms.Button
$btnClrAll.Text         = 'Clear All'
$btnClrAll.Location     = New-Object System.Drawing.Point(110, 456)
$btnClrAll.Size         = New-Object System.Drawing.Size(90, 28)
$btnClrAll.Add_Click({ foreach ($it in $selLv.Items) { $it.Checked = $false } })
$selForm.Controls.Add($btnClrAll)

$btnConvert              = New-Object System.Windows.Forms.Button
$btnConvert.Text         = 'Convert Selected'
$btnConvert.Location     = New-Object System.Drawing.Point(564, 456)
$btnConvert.Size         = New-Object System.Drawing.Size(120, 28)
$btnConvert.DialogResult = [System.Windows.Forms.DialogResult]::OK
$selForm.AcceptButton    = $btnConvert
$selForm.Controls.Add($btnConvert)

$btnSelCancel              = New-Object System.Windows.Forms.Button
$btnSelCancel.Text         = 'Cancel'
$btnSelCancel.Location     = New-Object System.Drawing.Point(692, 456)
$btnSelCancel.Size         = New-Object System.Drawing.Size(68, 28)
$btnSelCancel.DialogResult = [System.Windows.Forms.DialogResult]::Cancel
$selForm.CancelButton      = $btnSelCancel
$selForm.Controls.Add($btnSelCancel)

if ($selForm.ShowDialog() -ne [System.Windows.Forms.DialogResult]::OK) {
    Write-Host '  Cancelled.' -ForegroundColor Yellow
    Disconnect-MgGraph -ErrorAction SilentlyContinue | Out-Null
    exit 0
}

$selectedReports = [System.Collections.Generic.List[object]]::new()
foreach ($it in $selLv.Items) {
    if ($it.Checked) { $selectedReports.Add($it.Tag) }
}

if ($selectedReports.Count -eq 0) {
    Write-Host '  No reports selected — nothing to convert.' -ForegroundColor Yellow
    Disconnect-MgGraph -ErrorAction SilentlyContinue | Out-Null
    exit 0
}

Write-Host "  Selected $($selectedReports.Count) of $($qualifyingReports.Count) report(s) for conversion." -ForegroundColor Green

#region ── Scope Tag Selection ──────────────────────────────────────────────────

$availableTags = @($scopeTagChoices | Where-Object { $null -ne $_.Id })

if ($availableTags.Count -eq 0) {
    Write-Warning '  Neither scope tag exists in this tenant — profiles will be created without a custom scope tag (default scope tag removed).'
} else {
    $tagForm                 = New-Object System.Windows.Forms.Form
    $tagForm.Text            = 'GPO Analytics — Select Scope Tags'
    $tagForm.Size            = New-Object System.Drawing.Size(470, 290)
    $tagForm.StartPosition   = 'CenterScreen'
    $tagForm.FormBorderStyle = 'FixedDialog'
    $tagForm.MaximizeBox     = $false
    $tagForm.MinimizeBox     = $false
    $tagForm.Font            = New-Object System.Drawing.Font('Segoe UI', 9)

    $tagLbl          = New-Object System.Windows.Forms.Label
    $tagLbl.Text     = "Select the scope tag(s) to apply to the $($selectedReports.Count) new profile(s).`r`nOnly administrators whose role assignment includes a selected tag can see and manage the profiles."
    $tagLbl.Location = New-Object System.Drawing.Point(12, 12)
    $tagLbl.Size     = New-Object System.Drawing.Size(430, 52)
    $tagForm.Controls.Add($tagLbl)

    $tagChecks = @()
    $y = 72
    foreach ($choice in $scopeTagChoices) {
        $cb          = New-Object System.Windows.Forms.CheckBox
        $cb.Location = New-Object System.Drawing.Point(20, $y)
        $cb.Size     = New-Object System.Drawing.Size(420, 26)
        $cb.Tag      = $choice
        if ($null -ne $choice.Id) {
            $cb.Text    = "$($choice.Name)  —  $($choice.Description)"
            $cb.Checked = ($choice.Name -eq 'EUD')
        } else {
            $cb.Text    = "$($choice.Name)  —  $($choice.Description) (not found in this tenant)"
            $cb.Enabled = $false
        }
        $tagForm.Controls.Add($cb)
        $tagChecks += $cb
        $y += 32
    }

    $btnTagOk              = New-Object System.Windows.Forms.Button
    $btnTagOk.Text         = 'Apply Selected'
    $btnTagOk.Location     = New-Object System.Drawing.Point(238, 200)
    $btnTagOk.Size         = New-Object System.Drawing.Size(120, 28)
    $btnTagOk.DialogResult = [System.Windows.Forms.DialogResult]::OK
    $tagForm.AcceptButton  = $btnTagOk
    $tagForm.Controls.Add($btnTagOk)

    $btnTagCancel              = New-Object System.Windows.Forms.Button
    $btnTagCancel.Text         = 'Cancel'
    $btnTagCancel.Location     = New-Object System.Drawing.Point(366, 200)
    $btnTagCancel.Size         = New-Object System.Drawing.Size(76, 28)
    $btnTagCancel.DialogResult = [System.Windows.Forms.DialogResult]::Cancel
    $tagForm.CancelButton      = $btnTagCancel
    $tagForm.Controls.Add($btnTagCancel)

    # At least one scope tag must be selected before the profiles can be created.
    $updateTagOk = { $btnTagOk.Enabled = (@($tagChecks | Where-Object { $_.Checked }).Count -gt 0) }
    foreach ($cb in $tagChecks) { $cb.Add_CheckedChanged($updateTagOk) }
    & $updateTagOk

    if ($tagForm.ShowDialog() -ne [System.Windows.Forms.DialogResult]::OK) {
        Write-Host '  Cancelled.' -ForegroundColor Yellow
        Disconnect-MgGraph -ErrorAction SilentlyContinue | Out-Null
        exit 0
    }

    $selectedTags   = @($tagChecks | Where-Object { $_.Checked } | ForEach-Object { $_.Tag })
    $eudScopeTagIds = @($selectedTags | ForEach-Object { [string]$_.Id })
    Write-Host "  Scope tag(s) for all new profiles: $(($selectedTags | ForEach-Object { $_.Name }) -join ', ')" -ForegroundColor Green
}

#endregion

#endregion

#region ── Process Each GPO ─────────────────────────────────────────────────────

# Summary collection
$summaryRows = [System.Collections.Generic.List[hashtable]]::new()

$totalGpos   = @($selectedReports).Count
$gpoIndex    = 0

foreach ($report in $selectedReports) {
    $gpoIndex++
    $gpoName       = [string]$report.displayName
    $reportId      = [string]$report.id
    $totalCount    = if ($null -ne $report.totalSettingsCount)     { [int]$report.totalSettingsCount }     else { 0 }
    $supportedCount= if ($null -ne $report.supportedSettingsCount) { [int]$report.supportedSettingsCount } else { 0 }

    $profileName = $gpoName

    Write-Progress -Activity 'Converting GPO Migration Reports' `
                   -Status    "Processing: $gpoName ($gpoIndex of $totalGpos)" `
                   -PercentComplete ([math]::Round(($gpoIndex - 1) / $totalGpos * 100))

    Write-Host "  [$gpoIndex/$totalGpos] $gpoName" -ForegroundColor Cyan

    #region Existence check ───────────────────────────────────────────────────

    $escapedName = $profileName -replace "'", "''"

    $existsUri    = "https://graph.microsoft.com/beta/deviceManagement/deviceConfigurations?`$filter=displayName eq '$escapedName'"
    $existsResult = Invoke-MgGraphRequest -Method GET -Uri $existsUri -ErrorAction Stop
    if ($null -ne $existsResult.value -and @($existsResult.value).Count -gt 0) {
        Write-Host "    Profile '$profileName' already exists — skipping." -ForegroundColor Yellow
        $summaryRows.Add(@{
            GpoName          = $gpoName
            ProfileCreated   = 'Skipped (already exists)'
            SettingsMigrated = 0
            SettingsSkipped  = 0
        })
        continue
    }

    #endregion

    #region Fetch per-setting detail ─────────────────────────────────────────

    $settingMappings = $null

    # Primary attempt: expand inline
    try {
        $encodedId  = [Uri]::EscapeDataString($reportId)
        $primaryUri = "https://graph.microsoft.com/beta/deviceManagement/groupPolicyMigrationReports('$encodedId')?`$expand=GroupPolicySettingMappings"
        $detail     = Invoke-MgGraphRequest -Method GET -Uri $primaryUri -ErrorAction Stop

        if ($null -ne $detail.groupPolicySettingMappings) {
            $settingMappings = @($detail.groupPolicySettingMappings)
        } else {
            $settingMappings = @()
        }
    } catch {
        $exMsg      = $_.Exception.Message
        $rawDetails = if ($null -ne $_.ErrorDetails) { $_.ErrorDetails.Message } else { $null }
        $detail     = if ($rawDetails) {
            try {
                $errObj = $rawDetails | ConvertFrom-Json
                if ($errObj.PSObject.Properties['error'] -and
                    $errObj.error.PSObject.Properties['message']) {
                    $errObj.error.message
                } else { $rawDetails }
            } catch { $rawDetails }
        } else { $exMsg }

        Write-Warning "    Primary fetch failed for '$gpoName': $detail — trying fallback ..."

        # Fallback attempt: paged child collection
        try {
            $fallbackUri     = "https://graph.microsoft.com/beta/deviceManagement/groupPolicyMigrationReports/$reportId/groupPolicySettingMappings"
            $settingMappings = @(Get-AllPages -Uri $fallbackUri)
        } catch {
            $exMsg2      = $_.Exception.Message
            $rawDetails2 = if ($null -ne $_.ErrorDetails) { $_.ErrorDetails.Message } else { $null }
            $detail2     = if ($rawDetails2) {
                try {
                    $errObj2 = $rawDetails2 | ConvertFrom-Json
                    if ($errObj2.PSObject.Properties['error'] -and
                        $errObj2.error.PSObject.Properties['message']) {
                        $errObj2.error.message
                    } else { $rawDetails2 }
                } catch { $rawDetails2 }
            } else { $exMsg2 }

            Write-Warning "    Fallback fetch also failed for '$gpoName': $detail2 — skipping this GPO."

            $summaryRows.Add(@{
                GpoName          = $gpoName
                ProfileCreated   = 'No (fetch error)'
                SettingsMigrated = 0
                SettingsSkipped  = $supportedCount
            })
            continue
        }
    }

    #endregion

    #region Filter and convert settings ──────────────────────────────────────

    $omaSettings  = [System.Collections.Generic.List[hashtable]]::new()
    $skippedCount = 0
    # HashSet guards against duplicate OMA-URIs within the same profile.
    # Comparison is case-insensitive and trims whitespace — Intune normalises URIs before checking.
    $seenUris = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)

    foreach ($mapping in $settingMappings) {
        $isMdmSupported = $false
        if ($null -ne $mapping.isMdmSupported) {
            $isMdmSupported = [bool]$mapping.isMdmSupported
        }

        $rawUri    = if ($null -ne $mapping.mdmSettingUri) { ([string]$mapping.mdmSettingUri).Trim() } else { '' }
        $hasMdmUri = $rawUri -ne ''

        if (-not $isMdmSupported -or -not $hasMdmUri) {
            $skippedCount++
            continue
        }

        if (-not $seenUris.Add($rawUri)) {
            Write-Warning "    Duplicate OMA-URI skipped: $rawUri"
            $skippedCount++
            continue
        }

        try {
            $omaSetting = ConvertTo-OmaSetting -SettingMapping $mapping
            $omaSettings.Add($omaSetting)
        } catch {
            $exMsg = $_.Exception.Message
            Write-Warning "    Failed to convert setting '$($mapping.settingName)': $exMsg — skipping."
            [void]$seenUris.Remove($rawUri)   # allow retry if URI was unique but conversion failed
            $skippedCount++
        }
    }

    Write-Host "    Settings converted: $($omaSettings.Count)  |  Skipped: $skippedCount" -ForegroundColor Cyan

    #endregion

    #region Create Intune profile ────────────────────────────────────────────

    if ($omaSettings.Count -eq 0) {
        Write-Warning "    No convertible settings found for '$gpoName'. Profile not created."
        $summaryRows.Add(@{
            GpoName          = $gpoName
            ProfileCreated   = 'No (no OMA settings)'
            SettingsMigrated = 0
            SettingsSkipped  = $skippedCount
        })
        continue
    }

    $profileDescription = (
        "Migrated from Group Policy Analytics. GPO: $gpoName. " +
        "$($omaSettings.Count) of $totalCount settings migrated. " +
        "Review OMA-URI values before assigning to devices."
    )

    $profileCreated = $false

    try {
        $newProfile = New-CustomOmaProfile `
            -DisplayName     $profileName `
            -Description     $profileDescription `
            -OmaSettings     $omaSettings.ToArray() `
            -RoleScopeTagIds $eudScopeTagIds

        if ($null -ne $newProfile) {
            Write-Host "    Profile created: $profileName (id: $($newProfile.id))" -ForegroundColor Green
            $profileCreated = $true
        } else {
            Write-Host "    [WhatIf] Would create profile '$profileName' with $($omaSettings.Count) OMA-URI settings." -ForegroundColor Yellow
        }
    } catch {
        $rawDetails = if ($null -ne $_.ErrorDetails) { $_.ErrorDetails.Message } else { $null }
        $detail     = Get-GraphErrorDetail -RawDetails $rawDetails -FallbackMsg $_.Exception.Message
        Write-Warning "    Failed to create profile for '$gpoName': $detail"
        $summaryRows.Add(@{
            GpoName          = $gpoName
            ProfileCreated   = 'No (POST error)'
            SettingsMigrated = $omaSettings.Count
            SettingsSkipped  = $skippedCount
        })
        continue
    }

    $summaryRows.Add(@{
        GpoName          = $gpoName
        ProfileCreated   = if ($profileCreated) { 'Yes' } else { 'WhatIf' }
        SettingsMigrated = $omaSettings.Count
        SettingsSkipped  = $skippedCount
    })

    #endregion
}

Write-Progress -Activity 'Converting GPO Migration Reports' -Completed

#endregion

#region ── Summary Table ────────────────────────────────────────────────────────

Write-Host ''
Write-Host '══════════════════════════════════════════════════════════════' -ForegroundColor Cyan
Write-Host '  Summary'                                                      -ForegroundColor Cyan
Write-Host '══════════════════════════════════════════════════════════════' -ForegroundColor Cyan

$summaryRows |
    ForEach-Object {
        [PSCustomObject]@{
            'GPO Name'         = $_.GpoName
            'Profile Created'  = $_.ProfileCreated
            'Settings Migrated'= $_.SettingsMigrated
            'Settings Skipped' = $_.SettingsSkipped
        }
    } |
    Format-Table -AutoSize |
    Out-String |
    Write-Host

Write-Host '══════════════════════════════════════════════════════════════' -ForegroundColor Cyan

Disconnect-MgGraph -ErrorAction SilentlyContinue | Out-Null
Write-Host '  Graph session disconnected.' -ForegroundColor Gray
Write-Host '  If this run was interrupted before this point, run Disconnect-MgGraph or close this window to end the session.' -ForegroundColor Gray

$failedCount = @($summaryRows | Where-Object { $_.ProfileCreated -like 'No (*' }).Count
if ($failedCount -gt 0) { exit 1 }

Write-Host '  Done.' -ForegroundColor Green

#endregion
