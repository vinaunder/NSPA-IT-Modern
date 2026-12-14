<#
.SYNOPSIS
  Publishes nspa-intranet.sppkg to a SharePoint Server 2019 / SE App Catalog and, optionally,
  installs or upgrades the app on a list of sites.

.DESCRIPTION
  Uses the SharePointPnPPowerShell2019 module (ALM cmdlets: Add-PnPApp, Install-PnPApp, Update-PnPApp),
  which works with SharePoint Server 2019 and Subscription Edition.
  Must run on a machine that can reach the farm (a self-hosted build agent/runner inside the network).

  Credentials, in this order:
    1. -Credential
    2. environment variables SP_USERNAME / SP_PASSWORD (pipeline secrets)
    3. -CurrentCredentials (the Windows account running the script / agent service)

.PARAMETER AppCatalogUrl
  URL of the App Catalog site (Scope Tenant), or of the site collection with a site collection app catalog (Scope Site).

.PARAMETER PackagePath
  Path to the .sppkg (default: sharepoint/solution/nspa-intranet.sppkg).

.PARAMETER SiteUrls
  Sites where the app is installed (if missing) or upgraded (if a newer version was published). Use the root
  site of each site collection: from there the customizers reach every subsite (README, section 10).
  Without it, the package is only published (sites are upgraded manually from Site contents).

.EXAMPLE
  .\Deploy-NspaPackage.ps1 -AppCatalogUrl https://intranet.nspa.local/sites/apps -CurrentCredentials

.EXAMPLE
  $env:SP_USERNAME = 'NSPA\svc-spfx-deploy'; $env:SP_PASSWORD = '<password>'
  .\Deploy-NspaPackage.ps1 -AppCatalogUrl https://intranet.nspa.local/sites/apps `
    -SiteUrls https://intranet.nspa.local, https://intranet.nspa.local/sites/procurement
#>
[CmdletBinding()]
param(
  [Parameter(Mandatory = $true)][string]$AppCatalogUrl,
  [string]$PackagePath = (Join-Path $PSScriptRoot '..\sharepoint\solution\nspa-intranet.sppkg'),
  [string[]]$SiteUrls = @(),
  [ValidateSet('Tenant', 'Site')][string]$Scope = 'Tenant',
  [System.Management.Automation.PSCredential]$Credential,
  [switch]$CurrentCredentials
)

$ErrorActionPreference = 'Stop'

# --- PnP PowerShell for SharePoint 2019 / SE ---------------------------------------------------
if (-not (Get-Module -ListAvailable -Name SharePointPnPPowerShell2019)) {
  Write-Host 'Installing SharePointPnPPowerShell2019 (CurrentUser)...'
  [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
  Install-Module SharePointPnPPowerShell2019 -Scope CurrentUser -Force -AllowClobber
}
Import-Module SharePointPnPPowerShell2019 -DisableNameChecking

# --- Credentials --------------------------------------------------------------------------------
if (-not $Credential -and -not $CurrentCredentials -and $env:SP_USERNAME -and $env:SP_PASSWORD) {
  $secure = ConvertTo-SecureString $env:SP_PASSWORD -AsPlainText -Force
  $Credential = New-Object System.Management.Automation.PSCredential($env:SP_USERNAME, $secure)
}
if (-not $Credential -and -not $CurrentCredentials) {
  throw 'No credentials: pass -Credential, set SP_USERNAME / SP_PASSWORD, or use -CurrentCredentials.'
}

function Connect-NspaSite([string]$url) {
  if ($CurrentCredentials) { Connect-PnPOnline -Url $url -CurrentCredentials }
  else { Connect-PnPOnline -Url $url -Credentials $Credential }
}

# --- Publish -------------------------------------------------------------------------------------
$PackagePath = (Resolve-Path $PackagePath).Path
Write-Host "Package:     $PackagePath"
Write-Host "App Catalog: $AppCatalogUrl ($Scope)"

Connect-NspaSite $AppCatalogUrl
# -Publish = "Deploy" in the App Catalog; -SkipFeatureDeployment = "Make this solution available to all sites"
# (web parts in every site and subsite); -Overwrite replaces the previous version of the same package
$app = Add-PnPApp -Path $PackagePath -Scope $Scope -Publish -SkipFeatureDeployment -Overwrite
Write-Host "Published:   $($app.Title) (id $($app.Id), version $($app.AppCatalogVersion))"

# --- Install / upgrade on sites ------------------------------------------------------------------
foreach ($site in $SiteUrls) {
  Connect-NspaSite $site
  $state = Get-PnPApp -Identity $app.Id -Scope $Scope
  if (-not $state.InstalledVersion) {
    Write-Host "Installing on $site"
    Install-PnPApp -Identity $app.Id -Scope $Scope
  }
  elseif ($state.CanUpgrade) {
    Write-Host "Upgrading $site ($($state.InstalledVersion) -> $($state.AppCatalogVersion))"
    Update-PnPApp -Identity $app.Id -Scope $Scope
  }
  else {
    Write-Host "Up to date: $site ($($state.InstalledVersion))"
  }
}

Write-Host 'Done.'
