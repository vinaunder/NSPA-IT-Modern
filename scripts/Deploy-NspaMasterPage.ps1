<#
.SYNOPSIS
  Publica a master page NSPA (páginas clássicas) num site collection SharePoint Server 2019 / SE.

.DESCRIPTION
  1. Substitui {{SiteUrl}} pelo URL relativo do site collection.
  2. Envia NspaMinimal.master, nspa-masterpage.css e nspa-logo.png para _catalogs/masterpage/nspa/.
  3. Publica e aprova os arquivos (quando a galeria usa versão principal ou aprovação).
  4. Com -Apply, aplica a master page ao site (MasterUrl e CustomMasterUrl).
  Requer o módulo SharePointPnPPowerShell2019 (ou um módulo PnP compatível com SE).

  Páginas modernas ignoram master pages: nelas o cabeçalho e o rodapé vêm do Application Customizer.

.EXAMPLE
  .\Deploy-NspaMasterPage.ps1 -SiteUrl https://intranet.nspa.local/sites/procurement -Apply
.EXAMPLE
  .\Deploy-NspaMasterPage.ps1 -SiteUrl https://intranet.nspa.local/sites/procurement -Revert
#>
param(
  [Parameter(Mandatory = $true)][string]$SiteUrl,
  [switch]$Apply,
  [switch]$Revert
)

$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
$source = Join-Path $root 'sharepoint\masterpage'
$logo = Join-Path $root 'src\assets\brand\nspa-logo.png'

Connect-PnPOnline -Url $SiteUrl -CurrentCredentials
$site = Get-PnPSite -Includes ServerRelativeUrl
$siteRelative = $site.ServerRelativeUrl.TrimEnd('/')
$web = Get-PnPWeb -Includes ServerRelativeUrl

if ($Revert) {
  Set-PnPMasterPage -MasterPageServerRelativeUrl "$siteRelative/_catalogs/masterpage/seattle.master" `
    -CustomMasterPageServerRelativeUrl "$siteRelative/_catalogs/masterpage/seattle.master"
  Write-Host "seattle.master restored on $($web.ServerRelativeUrl)"
  return
}

# Token replacement into a temp copy (UTF-8 with BOM, as SharePoint expects for .master)
$temp = Join-Path ([IO.Path]::GetTempPath()) 'nspa-masterpage'
New-Item -ItemType Directory -Force -Path $temp | Out-Null
foreach ($name in 'NspaMinimal.master', 'nspa-masterpage.css') {
  $text = [IO.File]::ReadAllText((Join-Path $source $name)).Replace('{{SiteUrl}}', $siteRelative)
  [IO.File]::WriteAllText((Join-Path $temp $name), $text, (New-Object Text.UTF8Encoding $true))
}
Copy-Item $logo (Join-Path $temp 'nspa-logo.png') -Force
Copy-Item (Join-Path $source 'nspa-navigation.js') (Join-Path $temp 'nspa-navigation.js') -Force

$folder = '_catalogs/masterpage/nspa'
Resolve-PnPFolder -SiteRelativePath $folder | Out-Null

foreach ($name in 'nspa-masterpage.css', 'nspa-navigation.js', 'nspa-logo.png', 'NspaMinimal.master') {
  Write-Host "Uploading $name"
  $file = Add-PnPFile -Path (Join-Path $temp $name) -Folder $folder -Checkout
  Set-PnPFileCheckedIn -Url $file.ServerRelativeUrl -CheckinType MajorCheckIn -Comment 'NSPA master page'
  # Galleries with content approval need the file approved, otherwise only editors see the master page
  try {
    $f = Get-PnPFile -Url $file.ServerRelativeUrl
    $f.Approve('NSPA master page')
    $f.Context.ExecuteQuery()
  } catch { <# approval not enabled on the gallery #> }
}

if ($Apply) {
  $url = "$siteRelative/$folder/NspaMinimal.master"
  Set-PnPMasterPage -MasterPageServerRelativeUrl $url -CustomMasterPageServerRelativeUrl $url
  Write-Host "NspaMinimal.master applied to $($web.ServerRelativeUrl). Undo with -Revert."
} else {
  Write-Host 'Uploaded. Run again with -Apply to use it on this site.'
}
