<#
.SYNOPSIS
  Registers the NSPA Application Customizers (Global Chrome + Theme) once per site collection,
  so the root site and every subsite, including subsites created later, get them.

.DESCRIPTION
  The package is deployed with skipFeatureDeployment = true ("Make this solution available to all
  sites"): the web parts are available in every site without adding the app, but the customizers are
  not activated anywhere by the package. This script adds them as Site-scoped UserCustomActions
  (one per customizer, read from nspa-customizers.json), which SharePoint applies to every web of
  the site collection.

  Cleanup (skip with -SkipCleanup): packages up to 1.0.0.x activated the customizers per site with
  a web feature (sharepoint/assets/elements.xml). On every web of the site collection the script
  deactivates that feature and removes Web-scoped custom actions of the same customizers, otherwise
  they would run twice (duplicate header and footer). The app itself can stay installed.

  Idempotent: an existing Site-scoped registration is replaced with the properties of the JSON file,
  so run it again after changing them. Use -WhatIf to see what would change.
  Requires SharePointPnPPowerShell2019 and Site Collection Administrator rights.

.PARAMETER SiteUrls
  Site collection URLs (the root web of each site collection).

.PARAMETER Remove
  Removes the Site-scoped registrations instead (the customizers stop running in the site collection).

.EXAMPLE
  .\Register-NspaCustomizers.ps1 -SiteUrls https://intranet.nspa.local, https://intranet.nspa.local/sites/procurement
.EXAMPLE
  .\Register-NspaCustomizers.ps1 -SiteUrls https://intranet.nspa.local/sites/procurement -WhatIf
#>
[CmdletBinding(SupportsShouldProcess = $true)]
param(
  [Parameter(Mandatory = $true)][string[]]$SiteUrls,
  [string]$ConfigPath = (Join-Path $PSScriptRoot 'nspa-customizers.json'),
  [System.Management.Automation.PSCredential]$Credential,
  [switch]$SkipCleanup,
  [switch]$Remove
)

$ErrorActionPreference = 'Stop'
$location = 'ClientSideExtension.ApplicationCustomizer'

if (-not (Get-Module -Name SharePointPnPPowerShell2019)) {
  Import-Module SharePointPnPPowerShell2019 -DisableNameChecking
}

$config = Get-Content -Raw -Path $ConfigPath -Encoding UTF8 | ConvertFrom-Json
$componentIds = @($config.customizers | ForEach-Object { ([guid]$_.componentId).ToString() })
$legacyFeatureId = [guid]$config.legacyFeatureId

if (-not $Credential -and $env:SP_USERNAME -and $env:SP_PASSWORD) {
  $secure = ConvertTo-SecureString $env:SP_PASSWORD -AsPlainText -Force
  $Credential = New-Object System.Management.Automation.PSCredential($env:SP_USERNAME, $secure)
}

function Connect-NspaWeb([string]$url) {
  if ($Credential) { Connect-PnPOnline -Url $url -Credentials $Credential }
  else { Connect-PnPOnline -Url $url -CurrentCredentials }
}

function Test-NspaAction($action) {
  return $action.ClientSideComponentId -and ($componentIds -contains ([guid]$action.ClientSideComponentId).ToString())
}

# Site-scoped registrations: removed, then added again with the current properties
function Set-SiteRegistrations([string]$siteUrl) {
  Connect-NspaWeb $siteUrl
  $existing = @(Get-PnPCustomAction -Scope Site | Where-Object { Test-NspaAction $_ })
  foreach ($action in $existing) {
    if ($PSCmdlet.ShouldProcess($siteUrl, "Remove site custom action '$($action.Title)'")) {
      Remove-PnPCustomAction -Identity $action.Id -Scope Site -Force
    }
  }
  if ($Remove) { return }
  foreach ($c in $config.customizers) {
    $properties = $c.properties | ConvertTo-Json -Compress -Depth 10
    if ($PSCmdlet.ShouldProcess($siteUrl, "Register '$($c.title)' for the site collection")) {
      Add-PnPCustomAction -Name $c.name -Title $c.title -Location $location `
        -ClientSideComponentId $c.componentId -ClientSideComponentProperties $properties -Scope Site | Out-Null
      Write-Host "  registered $($c.title)"
    }
  }
}

# Per-web activations left by the old package (web feature + Web-scoped custom actions)
function Clear-WebActivations([string]$siteUrl) {
  Connect-NspaWeb $siteUrl
  $webUrls = @($siteUrl) + @(Get-PnPSubWebs -Recurse | ForEach-Object { $_.Url })
  foreach ($webUrl in $webUrls) {
    Connect-NspaWeb $webUrl
    $feature = Get-PnPFeature -Scope Web | Where-Object { $_.DefinitionId -eq $legacyFeatureId }
    if ($feature -and $PSCmdlet.ShouldProcess($webUrl, 'Deactivate the old NSPA web feature')) {
      Disable-PnPFeature -Identity $legacyFeatureId -Scope Web -Force
      Write-Host "  $webUrl - old web feature deactivated"
    }
    foreach ($action in @(Get-PnPCustomAction -Scope Web | Where-Object { Test-NspaAction $_ })) {
      if ($PSCmdlet.ShouldProcess($webUrl, "Remove web custom action '$($action.Title)'")) {
        Remove-PnPCustomAction -Identity $action.Id -Scope Web -Force
        Write-Host "  $webUrl - web custom action '$($action.Title)' removed"
      }
    }
  }
}

foreach ($siteUrl in $SiteUrls) {
  $siteUrl = $siteUrl.Trim().TrimEnd('/')
  if (-not $siteUrl) { continue }
  Write-Host "Site collection $siteUrl"
  Set-SiteRegistrations $siteUrl
  if (-not $SkipCleanup -and -not $Remove) { Clear-WebActivations $siteUrl }
}

Write-Host 'Done.'
