# Pre-requisites:
# Ensure you are using PowerShell 7.x or higher
# Install-Module -Name PnP.PowerShell -Scope CurrentUser
# Import-Module PnP.PowerShell
# Register-PnPEntraIDAppForInteractiveLogin -ApplicationName "PnP.PowerShell" -Tenant <tenantName>.onmicrosoft.com

#Sets up the variables and connects to the SharePoint tenant
$ClientId = "" # Application (client) ID of the registered Azure AD App
$TenantName = Read-Host "Enter the tenant name (e.g. if the sharepoint url is contoso.sharepoint.com, enter 'contoso')"
$SiteURL = "https://$TenantName.sharepoint.com"
Connect-IPPSSession #Needed for Getting retention labels
Connect-PnPOnline -Url $SiteURL -Interactive -ClientId $ClientId

#Use this if you want to process a csv file instead of selecting from a grid view
# $sites = Import-Csv -Path "<NameOfFile>.csv"
# foreach($site in $sites){
#     Write-Host "Processing site: $($site.Site) and applying label: $($site.Label) to library: $($site.Library)"
#     Connect-PnPOnline -url $site.Site -Interactive -ClientId $ClientId
#     Get-PnPList -Identity $site.Library | Select Title, DefaultComplianceTag, ComplianceTagEnabled
#     Set-PnPRetentionLabel -List $site.Library -Label $site.Label -SyncToItems $true
#     } 

# #Gathers the list of all SPO Sites and allows the user to select one from a grid view
[array]$Sites = (Get-PnPTenantSite | Out-GridView -PassThru)
Write-Host "You have chosen to process $($Sites.count) site(s)"

# #Gathers the list of Retention labels and allows the user to select one from a grid view
$Label = (Get-ComplianceTag | Select Name | Out-GridView -PassThru)
Write-Host "You have chosen to process $Label.Name label"

# #Gathers the list of Libraries from the sites and applies the selected Retention label to the selected libraries
foreach($site in $sites){
    Connect-PnPOnline -url $site.url -Interactive -ClientId $ClientId
    [array]$Libraries = get-pnplist | ?{$_.basetype -eq "DocumentLibrary" -and (!$_.hidden)} | select  title,id| Out-GridView -OutputMode Single -Title "Select one or more libraries to apply the label $($label.tagname) to"
    foreach($library in $libraries){
    Set-PnPRetentionLabel -List $library.title -Label $Label.Name -SyncToItems $true
    } 
}

