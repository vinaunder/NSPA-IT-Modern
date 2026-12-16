<#
.SYNOPSIS
  Cria as listas usadas pelas Web Parts NSPA (SharePoint Server 2019 / SE).

.DESCRIPTION
  Espelha os modelos de src/models/*: mesmos nomes internos, tipos e índices.
  Ao mudar um modelo, atualize também este script e docs/sharepoint-lists.md.
  Idempotente: listas e colunas existentes são mantidas.
  Requer o módulo SharePointPnPPowerShell2019 (ou um módulo PnP compatível com SE).

.PARAMETER SampleData
  Preenche as listas criadas com os mesmos dados de src/mocks (só listas vazias).

.PARAMETER Navigation
  Cria só as listas "Global Navigation" (src/models/navigation) e "NSPA Site Notices"
  (src/models/notices). Rode no site que guarda a navegação — por padrão a raiz do site
  collection, depois a raiz "/", que é onde o customizer procura.

.EXAMPLE
  .\Provision-NspaLists.ps1 -SiteUrl https://intranet.nspa.local/sites/procurement -SampleData
.EXAMPLE
  .\Provision-NspaLists.ps1 -SiteUrl https://intranet.nspa.local -Navigation -SampleData
#>
param(
  [Parameter(Mandatory = $true)][string]$SiteUrl,
  [switch]$SampleData,
  [switch]$Navigation
)

$ErrorActionPreference = 'Stop'
Connect-PnPOnline -Url $SiteUrl -CurrentCredentials

function Get-ChoicesXml([string[]]$choices) {
  return '<CHOICES>' + (($choices | ForEach-Object { "<CHOICE>$_</CHOICE>" }) -join '') + '</CHOICES>'
}

# name, displayName, type, required, indexed, choices — same as IFieldDefinition in src/models/ListSchema.ts
function Get-FieldXml($f) {
  $req = if ($f.Required) { 'TRUE' } else { 'FALSE' }
  $attrs = "Name=`"$($f.Name)`" StaticName=`"$($f.Name)`" DisplayName=`"$($f.DisplayName)`" Required=`"$req`""
  switch ($f.Type) {
    'Text'     { return "<Field Type=`"Text`" $attrs />" }
    'Note'     { return "<Field Type=`"Note`" $attrs NumLines=`"6`" RichText=`"FALSE`" />" }
    'Number'   { return "<Field Type=`"Number`" $attrs />" }
    'Boolean'  { return "<Field Type=`"Boolean`" $attrs><Default>0</Default></Field>" }
    'DateTime' { return "<Field Type=`"DateTime`" $attrs Format=`"$(if ($f.IncludeTime) { 'DateTime' } else { 'DateOnly' })`" />" }
    'Choice'   { return "<Field Type=`"Choice`" $attrs>$(Get-ChoicesXml $f.Choices)</Field>" }
    'User'     { return "<Field Type=`"User`" $attrs UserSelectionMode=`"PeopleOnly`" />" }
    'URL'      { return "<Field Type=`"URL`" $attrs Format=`"$(if ($f.Picture) { 'Image' } else { 'Hyperlink' })`" />" }
  }
}

function F($name, $displayName, $type, [switch]$Required, [switch]$Indexed, [string[]]$Choices, [switch]$Picture, [switch]$IncludeTime) {
  return @{ Name = $name; DisplayName = $displayName; Type = $type; Required = [bool]$Required; Indexed = [bool]$Indexed; Choices = $Choices; Picture = [bool]$Picture; IncludeTime = [bool]$IncludeTime }
}

# --- Models (src/models/*) ---------------------------------------------------
$lists = @(
  @{ Title = 'Procurement Opportunities'; Url = 'Lists/ProcurementOpportunities'; Fields = @(   # opportunities/Opportunity.ts
      (F 'NspaReference' 'Reference' 'Text' -Required),
      (F 'NspaType' 'Type' 'Choice' -Required -Indexed -Choices 'RFP', 'FBO', 'NPO'),
      (F 'NspaOwner' 'Owner' 'User'),
      (F 'NspaClosingDate' 'Closing date' 'DateTime' -Required -Indexed),
      (F 'NspaStatus' 'Status' 'Choice' -Required -Indexed -Choices 'Active', 'Pending', 'Closed', 'Overdue'),
      (F 'NspaCategory' 'Category' 'Text'),
      (F 'NspaAudience' 'Audience label' 'Text'),
      (F 'NspaNoticeUrl' 'Notice' 'URL'),
      (F 'NspaDocumentUrl' 'Related document' 'URL')) },
  @{ Title = 'Celebrations'; Url = 'Lists/Celebrations'; Fields = @(                         # celebrations/Celebration.ts
      (F 'NspaCelebrationType' 'Type' 'Choice' -Required -Choices 'Birthday', 'Anniversary', 'Newcomer', 'Award'),
      (F 'NspaSubtitle' 'Subtitle' 'Text'),
      (F 'NspaEventDate' 'Date' 'DateTime' -Required -Indexed),
      (F 'NspaPublished' 'Published (consent given)' 'Boolean' -Required -Indexed)) },
  @{ Title = 'Supplier Registration Steps'; Url = 'Lists/SupplierRegistrationSteps'; Fields = @(  # supplierSteps/SupplierStep.ts
      (F 'NspaStepState' 'State' 'Choice' -Required -Choices 'Complete', 'Current', 'Upcoming'),
      (F 'NspaSortOrder' 'Order' 'Number' -Required)) },
  @{ Title = 'FAQ'; Url = 'Lists/FAQ'; Fields = @(                                           # faq/FaqItem.ts
      (F 'NspaAnswer' 'Answer' 'Note' -Required),
      (F 'NspaSortOrder' 'Order' 'Number')) },
  @{ Title = 'Highlights'; Url = 'Lists/Highlights'; Fields = @(                             # highlights/Highlight.ts
      (F 'NspaImage' 'Image' 'URL' -Picture),
      (F 'NspaLink' 'Link' 'URL'),
      (F 'NspaSortOrder' 'Order' 'Number')) },
  @{ Title = 'Procurement KPIs'; Url = 'Lists/ProcurementKPIs'; Fields = @(                  # kpis/Kpi.ts
      (F 'NspaKpiValue' 'Headline value' 'Text' -Required),
      (F 'NspaChartType' 'Chart' 'Choice' -Required -Choices 'Bars', 'Line', 'Donut'),
      (F 'NspaChartLabels' 'Labels' 'Text' -Required),
      (F 'NspaChartValues' 'Values' 'Text' -Required),
      (F 'NspaUnit' 'Unit' 'Text'),
      (F 'NspaSortOrder' 'Order' 'Number')) },
  @{ Title = 'NSPA Locations'; Url = 'Lists/NspaLocations'; Fields = @(                      # locations/Location.ts
      (F 'NspaDescription' 'Description' 'Text' -Required),
      (F 'NspaMapX' 'Map X (0-968)' 'Number' -Required),
      (F 'NspaMapY' 'Map Y (0-320)' 'Number' -Required)) },
  @{ Title = 'Supplier Requests'; Url = 'Lists/SupplierRequests'; Fields = @(                # supplierRequests/SupplierRequest.ts
      (F 'NspaCategory' 'Taxonomy' 'Text' -Required),
      (F 'NspaReviewer' 'Assigned reviewer' 'User')) },
  @{ Title = 'Controlled Documents'; Url = 'ControlledDocuments'; Template = 'DocumentLibrary'; Fields = @(  # libraryDocuments/LibraryDocument.ts
      (F 'NspaClassification' 'Classification' 'Text' -Required -Indexed)) },
  @{ Title = 'Issues Log'; Url = 'Lists/IssuesLog'; Fields = @(                               # issues/Issue.ts
      (F 'NspaReference' 'Reference' 'Text'),
      (F 'NspaOwner' 'Owner' 'User'),
      (F 'NspaPriority' 'Priority' 'Choice' -Choices 'High', 'Medium', 'Low'),
      (F 'NspaStatus' 'Status' 'Choice' -Required -Indexed -Choices 'Active', 'Pending', 'Closed', 'Overdue')) },
  @{ Title = 'Announcements'; Url = 'Lists/NspaAnnouncements'; Fields = @(                     # news/NewsItem.ts
      (F 'NspaPublishDate' 'Publish date' 'DateTime' -Required -Indexed),
      (F 'NspaExpires' 'Expires' 'DateTime'),
      (F 'NspaCategory' 'Category' 'Text'),
      (F 'NspaAudience' 'Audience label' 'Text'),
      (F 'NspaSource' 'Source' 'Text'),
      (F 'NspaImage' 'Image' 'URL' -Picture),
      (F 'NspaLink' 'Article link' 'URL'),
      (F 'NspaSummary' 'Summary' 'Note'),
      (F 'NspaPinned' 'Pinned' 'Boolean')) },
  @{ Title = 'Events'; Url = 'Lists/NspaEvents'; Template = 'Events'; Fields = @(            # events/EventItem.ts (built-in calendar columns + category)
      (F 'NspaEventCategory' 'Event category' 'Choice' -Choices 'Briefing', 'Deadline', 'Agency update')) },
  @{ Title = 'Quick Links'; Url = 'Lists/QuickLinks'; Fields = @(                             # quickLinks/QuickLink.ts
      (F 'NspaUrl' 'URL' 'URL' -Required),
      (F 'NspaIcon' 'Icon' 'Choice' -Choices 'world', 'file', 'brief', 'headset', 'people', 'shield', 'calendar'),
      (F 'NspaNewTab' 'Open in a new tab' 'Boolean'),
      (F 'NspaSortOrder' 'Order' 'Number')) },
  @{ Title = 'Hero'; Url = 'Lists/NspaHero'; Fields = @(                                       # hero/HeroItem.ts
      (F 'NspaImage' 'Image' 'URL' -Required -Picture),
      (F 'NspaEyebrow' 'Label' 'Text'),
      (F 'NspaDescription' 'Description' 'Note'),
      (F 'NspaLinkText' 'Link text' 'Text'),
      (F 'NspaLink' 'Link' 'URL'),
      (F 'NspaSortOrder' 'Order' 'Number')) },
  @{ Title = 'Discussions'; Url = 'Lists/NspaDiscussions'; Template = 'DiscussionBoard'; Fields = @(  # discussions/Discussion.ts (built-in columns + pinned)
      (F 'NspaPinned' 'Pinned' 'Boolean')) },
  @{ Title = 'NSPA Tour Steps'; Url = 'Lists/NspaTourSteps'; Fields = @(                      # tour/TourStep.ts (welcome tour)
      (F 'NspaBody' 'Text' 'Note' -Required),
      (F 'NspaImage' 'Image' 'URL' -Picture),
      (F 'NspaSortOrder' 'Order' 'Number')) },
  # Welcome tour: one item per user and tour version (Title = tour key). Users read/edit their own items
  # only, and site visitors get Contribute on this list (PerUser, below).
  @{ Title = 'NSPA Tour Completions'; Url = 'Lists/NspaTourCompletions'; PerUser = $true; Fields = @() }  # tour/TourStep.ts
)

$navigationList = @{ Title = 'Global Navigation'; Url = 'Lists/GlobalNavigation'; Fields = @(      # navigation/NavigationLink.ts
    (F 'NspaUrl' 'URL' 'URL' -Required),
    (F 'NspaArea' 'Area' 'Choice' -Required -Indexed -Choices 'Global navigation', 'Footer'),
    (F 'NspaParent' 'Parent' 'Text'),
    (F 'NspaSortOrder' 'Order' 'Number')) }
# Site notices (NSPA Global Chrome, top of every page) live next to the Global Navigation list
$noticesList = @{ Title = 'NSPA Site Notices'; Url = 'Lists/NspaSiteNotices'; Fields = @(          # notices/SiteNotice.ts
    (F 'NspaNoticeType' 'Type' 'Choice' -Required -Choices 'Critical', 'Warning', 'Maintenance', 'Information'),
    (F 'NspaShowFrom' 'Show from' 'DateTime' -IncludeTime),
    (F 'NspaShowUntil' 'Show until' 'DateTime' -IncludeTime),
    (F 'NspaLink' 'More information' 'URL'),
    (F 'NspaDismissible' 'Users can close it' 'Boolean')) }
if ($Navigation) { $lists = @($navigationList, $noticesList) }

$created = @{}
foreach ($l in $lists) {
  $list = Get-PnPList -Identity $l.Url -ErrorAction SilentlyContinue
  if (-not $list) {
    Write-Host "Creating list $($l.Title)"
    $template = if ($l.Template) { $l.Template } else { 'GenericList' }
    $list = New-PnPList -Title $l.Title -Url $l.Url -Template $template -OnQuickLaunch
  }
  foreach ($f in $l.Fields) {
    if (-not (Get-PnPField -List $l.Url -Identity $f.Name -ErrorAction SilentlyContinue)) {
      Write-Host "  + $($f.Name)"
      Add-PnPFieldFromXml -List $l.Url -FieldXml (Get-FieldXml $f) | Out-Null
    }
    if ($f.Indexed) { Set-PnPField -List $l.Url -Identity $f.Name -Values @{ Indexed = $true } | Out-Null }
  }
  # Show the model's columns in the default view
  $view = Get-PnPView -List $l.Url | Where-Object { $_.DefaultView } | Select-Object -First 1
  if ($view -and $l.Fields.Count) {
    $nameColumn = if ($l.Template -eq 'DocumentLibrary') { @('DocIcon', 'LinkFilename', 'Modified', 'Editor') } else { @('LinkTitle') }
    Set-PnPView -List $l.Url -Identity $view.Id -Fields ($nameColumn + ($l.Fields | ForEach-Object { $_.Name })) | Out-Null
  }
  if ($l.PerUser) {
    # Item-level permissions: read and edit only the items the user created
    $perUser = Get-PnPList -Identity $l.Url
    $perUser.ReadSecurity = 2
    $perUser.WriteSecurity = 2
    $perUser.Update()
    Invoke-PnPQuery
    # Visitors may add their own item: own permissions with Contribute for the visitors group
    $visitors = Get-PnPGroup -AssociatedVisitorGroup
    Set-PnPList -Identity $l.Url -BreakRoleInheritance -CopyRoleAssignments | Out-Null
    Set-PnPListPermission -Identity $l.Url -Group $visitors.Title -AddRole 'Contribute' | Out-Null
    Write-Host "  item-level permissions; Contribute for $($visitors.Title)"
  }
  $created[$l.Url] = ((Get-PnPList -Identity $l.Url).ItemCount -eq 0)
}

# --- Sample data (same as src/mocks) — only into empty lists -------------------
function Add-Items([string]$url, [hashtable[]]$items) {
  if (-not $created[$url]) { Write-Host "  $url already has items: skipped"; return }
  foreach ($i in $items) { Add-PnPListItem -List $url -Values $i | Out-Null }
  Write-Host "  ${url}: $($items.Count) sample items"
}

if ($SampleData) {
  Write-Host 'Adding sample items (src/mocks)'
  $today = Get-Date
  if ($Navigation) {
    $g = 'Global navigation'
    Add-Items 'Lists/GlobalNavigation' @(                                      # src/mocks/navigation.mock.ts
      @{ Title = 'Procurement'; NspaUrl = '/sites/procurement, Procurement'; NspaArea = $g; NspaSortOrder = 1 },
      @{ Title = 'Support Partnerships'; NspaUrl = '/sites/support-partnerships, Support Partnerships'; NspaArea = $g; NspaSortOrder = 2 },
      @{ Title = 'CEPS'; NspaUrl = '/sites/ceps, CEPS'; NspaArea = $g; NspaSortOrder = 3 },
      @{ Title = 'NAMP'; NspaUrl = '/sites/namp, NAMP'; NspaArea = $g; NspaSortOrder = 4 },
      @{ Title = 'Departments'; NspaUrl = '#, Departments'; NspaArea = $g; NspaSortOrder = 5 },
      @{ Title = 'Procurement Office'; NspaUrl = '/sites/procurement, Procurement Office'; NspaArea = $g; NspaParent = 'Departments'; NspaSortOrder = 6 },
      @{ Title = 'Corporate Communications'; NspaUrl = '/sites/communications, Corporate Communications'; NspaArea = $g; NspaParent = 'Departments'; NspaSortOrder = 7 },
      @{ Title = 'Human Resources'; NspaUrl = '/sites/hr, Human Resources'; NspaArea = $g; NspaParent = 'Departments'; NspaSortOrder = 8 },
      @{ Title = 'Finance'; NspaUrl = '/sites/finance, Finance'; NspaArea = $g; NspaParent = 'Departments'; NspaSortOrder = 9 },
      @{ Title = 'Sitemap'; NspaUrl = '/SitePages/Sitemap.aspx, Sitemap'; NspaArea = 'Footer'; NspaSortOrder = 10 },
      @{ Title = 'Terms of Use'; NspaUrl = '/SitePages/Terms-of-use.aspx, Terms of Use'; NspaArea = 'Footer'; NspaSortOrder = 11 },
      @{ Title = 'Accessibility'; NspaUrl = '/SitePages/Accessibility.aspx, Accessibility'; NspaArea = 'Footer'; NspaSortOrder = 12 })
  }
  else {
  Add-Items 'Lists/ProcurementOpportunities' @(
    @{ Title = 'Facilities maintenance services'; NspaReference = 'RFP-026'; NspaType = 'RFP'; NspaClosingDate = $today.AddDays(7); NspaStatus = 'Active'; NspaCategory = 'Facilities'; NspaAudience = 'Suppliers' },
    @{ Title = 'Supplier outreach for facilities'; NspaReference = 'FBO-041'; NspaType = 'FBO'; NspaClosingDate = $today.AddDays(11); NspaStatus = 'Pending'; NspaCategory = 'Facilities'; NspaAudience = 'Suppliers' },
    @{ Title = 'Workplace support services'; NspaReference = 'NPO-014'; NspaType = 'NPO'; NspaClosingDate = $today.AddDays(-3); NspaStatus = 'Closed'; NspaCategory = 'Operations'; NspaAudience = 'All staff' },
    @{ Title = 'Fuel logistics framework'; NspaReference = 'RFP-031'; NspaType = 'RFP'; NspaClosingDate = $today.AddDays(21); NspaStatus = 'Active'; NspaCategory = 'Logistics'; NspaAudience = 'Procurement' },
    @{ Title = 'Airlift ground handling'; NspaReference = 'FBO-044'; NspaType = 'FBO'; NspaClosingDate = $today.AddDays(25); NspaStatus = 'Active'; NspaCategory = 'Operations'; NspaAudience = 'Suppliers' },
    @{ Title = 'Network security assessment'; NspaReference = 'RFP-019'; NspaType = 'RFP'; NspaClosingDate = $today.AddDays(-10); NspaStatus = 'Overdue'; NspaCategory = 'ICT'; NspaAudience = 'Procurement' },
    @{ Title = 'Medical supplies framework'; NspaReference = 'NPO-017'; NspaType = 'NPO'; NspaClosingDate = $today.AddDays(40); NspaStatus = 'Pending'; NspaCategory = 'Logistics'; NspaAudience = 'Suppliers' })
  Add-Items 'Lists/Celebrations' @(
    @{ Title = 'May birthdays'; NspaCelebrationType = 'Birthday'; NspaSubtitle = 'Amélie Laurent · 19 May'; NspaEventDate = $today; NspaPublished = $true },
    @{ Title = '5 years with the Agency'; NspaCelebrationType = 'Anniversary'; NspaSubtitle = 'Daniel Morgan · 20 May'; NspaEventDate = $today; NspaPublished = $true },
    @{ Title = 'Welcome to Procurement'; NspaCelebrationType = 'Newcomer'; NspaSubtitle = 'Luca Weber · Procurement Office'; NspaEventDate = $today; NspaPublished = $true },
    @{ Title = 'Peer recognition'; NspaCelebrationType = 'Award'; NspaSubtitle = 'Supplier support team · Service excellence'; NspaEventDate = $today; NspaPublished = $true })
  Add-Items 'Lists/SupplierRegistrationSteps' @(
    @{ Title = 'NCAGE'; NspaStepState = 'Complete'; NspaSortOrder = 1 },
    @{ Title = 'Source File'; NspaStepState = 'Current'; NspaSortOrder = 2 },
    @{ Title = 'Declaration of Eligibility'; NspaStepState = 'Upcoming'; NspaSortOrder = 3 },
    @{ Title = 'RFP / eBid'; NspaStepState = 'Upcoming'; NspaSortOrder = 4 })
  Add-Items 'Lists/NspaTourSteps' @(                                          # src/mocks/tourSteps.mock.ts
    @{ Title = 'Welcome to the NSPA intranet'; NspaBody = "This short tour shows where to find news, documents and the tools you use every day.`nIt takes about a minute."; NspaSortOrder = 1 },
    @{ Title = 'Find your way with the NSPA Network bar'; NspaBody = 'The bar at the top of every page links to the main areas of the intranet. Point at a menu to see its pages.'; NspaSortOrder = 2 },
    @{ Title = 'Stay informed'; NspaBody = 'News and announcements on the home page are updated every day. Open "All news" to search older posts.'; NspaSortOrder = 3 },
    @{ Title = 'Search everything'; NspaBody = 'Use the search box in the header to find pages, documents and people across the intranet.'; NspaSortOrder = 4 },
    @{ Title = 'Need help?'; NspaBody = 'The links in the footer lead to IT support, the FAQ and useful contacts. You can take this tour again from the home page.'; NspaSortOrder = 5 })
  Add-Items 'Lists/FAQ' @(
    @{ Title = 'How do I register as a supplier?'; NspaAnswer = 'Start with NCAGE, then submit a Source File and follow the eligibility guidance.'; NspaSortOrder = 1 },
    @{ Title = 'What are FBO, NPO and RFP?'; NspaAnswer = 'Sample answer — replace with the approved definitions from the Procurement Office.'; NspaSortOrder = 2 },
    @{ Title = 'Where are Industry Days published?'; NspaAnswer = 'Sample answer — link to the official Industry Days events page.'; NspaSortOrder = 3 })
  Add-Items 'Lists/Highlights' @(
    @{ Title = 'Explore NSPA capabilities'; NspaSortOrder = 1 },
    @{ Title = 'Upcoming Industry Days'; NspaSortOrder = 2 },
    @{ Title = 'Supplier registration guidance'; NspaSortOrder = 3 })
  Add-Items 'Lists/ProcurementKPIs' @(
    @{ Title = 'Opportunities by type'; NspaKpiValue = '24'; NspaChartType = 'Bars'; NspaChartLabels = 'RFP,FBO,NPO'; NspaChartValues = '12,7,5'; NspaSortOrder = 1 },
    @{ Title = 'Average review time'; NspaKpiValue = '12 days'; NspaChartType = 'Line'; NspaChartLabels = 'Jan,Feb,Mar,Apr,May'; NspaChartValues = '19,17,15,14,12'; NspaSortOrder = 2 },
    @{ Title = 'Aged opportunities'; NspaKpiValue = '82%'; NspaChartType = 'Donut'; NspaChartLabels = 'On track,Overdue'; NspaChartValues = '82,18'; NspaUnit = '%'; NspaSortOrder = 3 })
  Add-Items 'Lists/NspaLocations' @(
    @{ Title = 'Capellen (HQ)'; NspaDescription = 'Capellen, Luxembourg · Agency headquarters'; NspaMapX = 733; NspaMapY = 171.3 },
    @{ Title = 'Versailles (CEPS)'; NspaDescription = 'Versailles, France · CEPS'; NspaMapX = 714.6; NspaMapY = 176.8 },
    @{ Title = 'Pápa (Airlift)'; NspaDescription = 'Pápa, Hungary · Airlift'; NspaMapX = 787.6; NspaMapY = 186.4 },
    @{ Title = 'Taranto (SOC)'; NspaDescription = 'Taranto, Italy · SOC'; NspaMapX = 786.5; NspaMapY = 231 })
  Add-Items 'Lists/IssuesLog' @(                                                  # src/mocks/issues.mock.ts
    @{ Title = 'Supplier profile needs review'; NspaReference = 'ISS-043'; NspaStatus = 'Pending' },
    @{ Title = 'Missing document metadata'; NspaReference = 'ISS-048'; NspaStatus = 'Active' },
    @{ Title = 'Update the Industry Day page'; NspaReference = 'ISS-052'; NspaStatus = 'Closed' })
  Add-Items 'Lists/NspaAnnouncements' @(                                          # src/mocks/news.mock.ts (no images: add them in the list)
    @{ Title = 'Inside the Agency''s support mission'; NspaCategory = 'Agency news'; NspaAudience = 'All staff'; NspaSource = 'Corporate Communications'; NspaPublishDate = $today.AddDays(-1) },
    @{ Title = 'Supplier guidance and upcoming Industry Day'; NspaCategory = 'Procurement'; NspaAudience = 'Suppliers'; NspaSource = 'Procurement Office'; NspaPublishDate = $today.AddDays(-5) },
    @{ Title = 'Programme update: working across borders'; NspaCategory = 'Programmes'; NspaAudience = 'All staff'; NspaSource = 'Programme Office'; NspaPublishDate = $today.AddDays(-8) },
    @{ Title = 'Portal maintenance on 25 June'; NspaCategory = 'Operational notice'; NspaAudience = 'All staff'; NspaSource = 'Digital Services'; NspaPublishDate = $today.AddDays(-2); NspaPinned = $true
       NspaSummary = 'The intranet will be unavailable from 18:00 to 20:00 CEST. Save your work before the maintenance window begins.' },
    @{ Title = 'Updated supplier onboarding guidance'; NspaCategory = 'Procurement'; NspaAudience = 'Suppliers'; NspaSource = 'Procurement Office'; NspaPublishDate = $today.AddDays(-4)
       NspaSummary = 'The revised guide clarifies evidence requirements and includes the new supplier registration checklist.' },
    @{ Title = 'Quarterly operations briefing'; NspaCategory = 'Agency update'; NspaAudience = 'All staff'; NspaSource = 'Operations Directorate'; NspaPublishDate = $today.AddDays(-6)
       NspaSummary = 'The next briefing will cover service performance and priorities for the coming quarter.' })
  $m = $today.Date.AddDays(1 - $today.Day)                                         # first day of this month (calendar sample)
  Add-Items 'Lists/NspaEvents' @(                                                 # src/mocks/events.mock.ts (dates moved to the future / this month)
    @{ Title = 'Supplier Industry Day'; Location = 'Capellen / Online'; EventDate = $today.Date.AddDays(14).AddHours(9.5); EndDate = $today.Date.AddDays(14).AddHours(16); NspaEventCategory = 'Briefing' },
    @{ Title = 'Source File briefing'; Location = 'Online'; EventDate = $today.Date.AddDays(28).AddHours(14); EndDate = $today.Date.AddDays(28).AddHours(15); NspaEventCategory = 'Briefing' },
    @{ Title = 'Supplier briefing'; Location = 'Capellen'; EventDate = $m.AddDays(1).AddHours(10); EndDate = $m.AddDays(1).AddHours(11); NspaEventCategory = 'Briefing' },
    @{ Title = 'Operations review'; Location = 'Online'; EventDate = $m.AddDays(9).AddHours(14); EndDate = $m.AddDays(9).AddHours(15.5); NspaEventCategory = 'Briefing' },
    @{ Title = 'Bid review closes'; EventDate = $m.AddDays(18).AddHours(9); EndDate = $m.AddDays(18).AddHours(17); NspaEventCategory = 'Deadline' },
    @{ Title = 'Portal maintenance'; EventDate = $m.AddDays(24).AddHours(18); EndDate = $m.AddDays(24).AddHours(20); NspaEventCategory = 'Agency update' })
  $ql = @(@('ePortal', 'world'), @('Source File', 'file'), @('eBid', 'brief'), @('IT Helpdesk', 'headset'),
          @('Staff Directory', 'people'), @('Integrity', 'shield'), @('Industry Days', 'calendar'), @('Policies', 'file'))
  $order = 0
  Add-Items 'Lists/QuickLinks' @($ql | ForEach-Object {                           # src/mocks/quickLinks.mock.ts (URLs: replace the placeholders)
    $order++; @{ Title = $_[0]; NspaUrl = "$SiteUrl, $($_[0])"; NspaIcon = $_[1]; NspaSortOrder = $order } })
  Write-Host '  ControlledDocuments: upload files and fill in Classification (no sample files).'
  Write-Host '  Hero: add 3 items with images (1 = main feature, 2-3 = tiles). Discussions: start threads in the board.'
  }
}

if ($Navigation) {
  Write-Host 'Done. The Global Chrome customizer reads Lists/GlobalNavigation from this site.'
} else {
  Write-Host 'Done. Select each list in its web part (Edit web part > Data source).'
}
