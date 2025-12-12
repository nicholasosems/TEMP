<#
.SYNOPSIS
Audit Entra ID (Azure AD) groups listed in a CSV file by retrieving group metadata, owners, and members.
Optimized with a user cache to avoid repeated Graph lookups. Exports a detailed report to CSV.

.OUTPUTS
Entra_Cloud_Groups_SharePoint_Audit_Report_<timestamp>.csv

.PREREQS
- Microsoft.Graph PowerShell SDK
Permissions:
- Graph: Group.Read.All, User.Read.All
Authentication:
- Connect-MgGraph must be established before running the script.

.DESCRIPTION
1. Validates and loads a CSV file (`sharepoint-groups.csv`) from the script directory.
2. Preloads all users (Id → UPN) from Microsoft Graph for faster member resolution.
3. Iterates through each group:
   - Retrieves members (direct or transitive based on `$UseTransitive`).
   - Filters only user objects and maps their UPNs from the cache.
   - Retrieves group owners and resolves their DisplayNames.
4. Builds a report with:
   - Group name, ID, description, creation date
   - Owners (comma-separated)
   - Member count and UPN list
5. Exports the report to a timestamped CSV file.

.ERROR HANDLING
- Stops if CSV is missing or user cache cannot be built.
- Logs warnings for failed member/owner retrieval but continues processing.

#>

# Connect to Microsoft Graph API using the access token
#Connect-MgGraph -AccessToken $graphToken
$ApplicationClientId = $env:CLIENT_ID # Application (Client) ID
$ApplicationClientSecret = $env:CLIENT_SECRET # Application Secret Value
$TenantId = $env:TENANT_ID # Tenant ID

# Convert the Client Secret to a Secure String
$SecureClientSecret = ConvertTo-SecureString -String $ApplicationClientSecret -AsPlainText -Force

# Create a PSCredential Object Using the Client ID and Secure Client Secret
$ClientSecretCredential = New-Object -TypeName System.Management.Automation.PSCredential -ArgumentList $ApplicationClientId, $SecureClientSecret
# Connect to Microsoft Graph Using the Tenant ID and Client Secret Credential
Connect-MgGraph -TenantId $TenantId -ClientSecretCredential $ClientSecretCredential

# ---- settings you can tweak ----
$UseTransitive = $false  # $true = include nested members; $false = direct members only
# --------------------------------
# 1) Load groups from CSV
# Build full path to the CSV in the same folder as the script
$fileName = "sharepoint-groups.csv"
$filePath = Join-Path -Path $PSScriptRoot -ChildPath $fileName

Write-Host "Looking for CSV at: $filePath" -ForegroundColor Yellow

# Validate and import
if (-not (Test-Path -Path $filePath)) {
   Write-Warning "CSV not found at $filePath"
   Write-Host "Files in ADScripts:" -ForegroundColor Cyan
   Get-ChildItem -Path $PSScriptRoot
   throw "CSV missing. Ensure the file is copied to ADScripts before running."
}

$groups = Import-Csv -Path $filePath
Write-Host "Loaded $($groups.Count) groups." -ForegroundColor Green

$groups | Format-List


if (-not $groups) { Write-Host "No groups found." -ForegroundColor Yellow; return }
# 2) SPEEDUP: preload all users once (Id -> UPN), avoids per-member Get-MgUser calls
Write-Host "Building user cache (Id -> UPN)..." -ForegroundColor Cyan
try {
   $userMap = @{}
   $users = Get-MgUser -All -Property Id, UserPrincipalName -ErrorAction SilentlyContinue
   foreach ($u in $users) {
      if ($u.Id) { $userMap[$u.Id] = $u.UserPrincipalName }
   }
   Write-Host "Built user cache: $($userMap.Count) entries" -ForegroundColor Green
}
catch {
   Write-Warning "Failed to build user cache from Microsoft Graph: $_"
   throw "Cannot continue without user cache. Ensure Graph connectivity and required permissions (Group.Read.All, User.Read.All)."
}
# 3) Process groups
$rows = New-Object System.Collections.Generic.List[object]
$total = $groups.Count
$idx = 0
foreach ($g in $groups) {
   $idx++; Write-Progress -Activity "Processing groups" -Status $g.DisplayName -PercentComplete (($idx / $total) * 100)
   # Members (users only), transitive or direct based on your flag
   try {
      if ($UseTransitive) {
         $objs = Get-MgGroupTransitiveMember -GroupId $g.Id -All -ErrorAction Stop
      }
      else {
         $objs = Get-MgGroupMember -GroupId $g.Id -All -ErrorAction Stop
      }
   }
   catch {
      Write-Warning "Failed to retrieve members for group '$($g.DisplayName)' ($($g.Id)): $_"
      $objs = @()
   }
   # Keep only user object IDs (SDK may surface type in different places)
   $userIds = $objs | Where-Object {
      $_.ODataType -eq '#microsoft.graph.user' -or
      $_.'@odata.type' -eq '#microsoft.graph.user' -or
      $_.AdditionalProperties.'@odata.type' -eq '#microsoft.graph.user'
   } | Select-Object -ExpandProperty Id -Unique

   #Get group owners
   $groupOwner = @()
   try {
      $groupOwner = Get-MgGroupOwner -GroupId $g.Id -ErrorAction Stop |
      ForEach-Object {
         $ownerObj = $_
         try {
            Get-MgUser -UserId $ownerObj.Id -ErrorAction Stop | Select-Object DisplayName
         }
         catch {
            if ($ownerObj.DisplayName) { [PSCustomObject]@{DisplayName = $ownerObj.DisplayName } }
            else { [PSCustomObject]@{DisplayName = "Unknown" } }
         }
      }
   }
   catch {
      Write-Warning "Failed to retrieve owners for group '$($g.DisplayName)' ($($g.Id)): $_"
      $groupOwner = @()
   }
   # Extract principal owner(s) or default to "N/A"
   if ($groupOwner.Count -gt 0) { 
      $owner = ($groupOwner | Select-Object -ExpandProperty DisplayName) -join ',' 
   } 
   else { $owner = "N/A" }

   # Map Id -> UPN from cache (no per-user Graph calls)
   $upns = foreach ($uid in $userIds) { if ($userMap.ContainsKey($uid)) { $userMap[$uid] } }
   $rows.Add([pscustomobject]@{
         GroupName           = $g.DisplayName
         GroupId             = $g.Id
         GroupDescription    = $g.Description
         GroupOwner          = $owner
         CreatedDateTime_UTC = $g.CreatedDateTime
         GroupMemberCount    = ($upns | Where-Object { $_ }).Count
         GroupMembers        = ($upns -join '; ')
      })
}

$rows | Format-List

# Export to CSV (optional)
$suffix = Get-Date -Format "MMddyyHHmm"
$file = "Entra_Cloud_Groups_SharePoint_Audit_Report_$suffix.csv"

try {
   $rows | Export-Csv -Path $file -NoTypeInformation -ErrorAction SilentlyContinue
   Write-Host "Exported data to $file"
   Write-Host "Total Cloud groups: $($rows.Count)" -ForegroundColor Green
}
catch {
   Write-Warning "Failed to export data to CSV. Error: $_"
}
Write-Host "Script completed."
