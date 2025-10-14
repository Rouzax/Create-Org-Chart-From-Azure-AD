<#
.SYNOPSIS
Builds an Excel org chart from Azure AD managers and their hierarchies.

.DESCRIPTION
Connects to Azure AD and gathers each specified manager's hierarchy. Exports a master worksheet
and one worksheet per team. Carries forward “Expertise” and “Role” values from any existing workbook,
supports friendly Team Name mappings, applies global text wrap and vertical centering, and sets
deterministic column widths. Writes to a temporary file and then replaces the destination to
reduce file-lock issues (e.g., OneDrive).

.PARAMETER ExcelFilePath
Path to an existing Excel file to read carry-over content and optional configuration sheets from.
Also used to derive the versioned output filename.

.PARAMETER Managers
One or more manager emails or UPNs to serve as roots of the exported hierarchy.

.EXAMPLE
.\Create-Org-Chart-From-Azure-AD.ps1 -ExcelFilePath "C:\Charts\All Team Members.xlsx" -Managers "alice@contoso.com","bob@contoso.com"
#>

[CmdletBinding()]
param (
    [Parameter(Mandatory = $true)]
    [ValidateNotNullOrEmpty()]
    [string]$ExcelFilePath,

    [Parameter(Mandatory = $true)]
    [ValidateNotNullOrEmpty()]
    [string[]]$Managers
)

# --- Derive a versioned output filename from the input name ---
$InputFile = $ExcelFilePath
$inputFileName = [System.IO.Path]::GetFileNameWithoutExtension($InputFile)
$extension = [System.IO.Path]::GetExtension($InputFile)
$directory = [System.IO.Path]::GetDirectoryName($InputFile)

$pattern = '^(?<chartName>.+?)\s*-\s*v(?<version>\d+\.\d+)\s*-\s*(?<date>\d{4}\.\d{2}\.\d{2})$'
if ($inputFileName -match $pattern) {
    $chartName = $matches.chartName.Trim()
    $oldVersion = [decimal]$matches.version
    $newVersion = "{0:N1}" -f ($oldVersion + 0.1)
} else {
    $chartName = $inputFileName
    $newVersion = "0.1"
}
$today = (Get-Date).ToString("yyyy.MM.dd")
$newFileName = "$chartName - v$newVersion - $today$extension"
$OutputFile = Join-Path $directory $newFileName

Write-Verbose "Input file:  $InputFile"
Write-Verbose "Output file: $OutputFile"

# --- Environment & modules ---
if ($PSVersionTable.PSEdition -eq "Core") {
    Write-Error "Run this script in Windows PowerShell. Connect-AzureAD is not available on PowerShell Core."
    exit
}

try {
    Import-Module AzureAD -ErrorAction Stop 
} catch {
    Write-Error "AzureAD module not found."; exit 
}
try {
    Import-Module ImportExcel -ErrorAction Stop 
} catch {
    Write-Error "ImportExcel module not found."; exit 
}

# ----------------------------------------------------------
# Helpers
# ----------------------------------------------------------

function Invoke-WithRetry {
    <#
.SYNOPSIS
Executes a scriptblock with retries on transient I/O failures.

.PARAMETER Action
The scriptblock to invoke.

.PARAMETER Retries
Maximum attempts. Default: 6.

.PARAMETER DelayMs
Delay between attempts (ms). Default: 750.
#>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [scriptblock]$Action,
        [int]$Retries = 6,
        [int]$DelayMs = 750
    )
    for ($i = 1; $i -le $Retries; $i++) {
        try {
            & $Action; return 
        } catch {
            $msg = $_.Exception.Message
            $transient = ($msg -match 'Error saving file' -or
                $msg -match 'used by another process' -or
                $msg -match 'sharing violation' -or
                $msg -match 'IO')
            if ($i -lt $Retries -and $transient) {
                Start-Sleep -Milliseconds $DelayMs
                continue
            }
            throw
        }
    }
}

function Get-SafeSheetName {
    <#
.SYNOPSIS
Returns a sanitized Excel worksheet name (valid chars, trimmed to 31, non-empty).
#>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][string]$Name)
    $safe = $Name -replace '[:\\\/\?\*\[\]]', ' ' -replace '\p{C}', ' '
    $safe = ($safe -replace '\s+', ' ').Trim()
    if ($safe.Length -gt 31) {
        $safe = $safe.Substring(0, 31) 
    }
    if ([string]::IsNullOrWhiteSpace($safe)) {
        $safe = 'Team' 
    }
    return $safe
}

function Resolve-UniqueSheetNames {
    <#
.SYNOPSIS
Ensures worksheet names are unique within Excel's 31-character limit.
#>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][string[]]$Names)
    $seen = @{}
    $result = @()
    foreach ($n in $Names) {
        $base = $n
        $final = $base
        $i = 2
        while ($seen.ContainsKey($final)) {
            $candidate = "$base ($i)"
            if ($candidate.Length -gt 31) {
                $trimLen = 31 - (" ($i)".Length)
                if ($trimLen -lt 1) {
                    $trimLen = 1 
                }
                $candidate = $base.Substring(0, $trimLen) + " ($i)"
            }
            $final = $candidate
            $i++
        }
        $seen[$final] = $true
        $result += $final
    }
    return , $result
}

function Enable-WrapAndCenterAll {
    <#
.SYNOPSIS
Applies wrap and vertical center alignment to all used cells, clears custom row heights,
and flags the workbook to recalc on open so wrapped rows auto-grow.
#>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][string]$Path)

    $pkg = Open-ExcelPackage -Path $Path
    try {
        # Nudge Excel to recompute row heights on open
        $pkg.Workbook.FullCalcOnLoad = $true

        foreach ($ws in $pkg.Workbook.Worksheets) {
            if (-not $ws.Dimension) {
                continue 
            }
            $addr = $ws.Dimension.Address

            # Wrap + vertical center everywhere
            $ws.Cells[$addr].Style.WrapText = $true
            $ws.Cells[$addr].Style.VerticalAlignment = 'Center'

            # Allow Excel to auto-size row heights
            for ($r = $ws.Dimension.Start.Row; $r -le $ws.Dimension.End.Row; $r++) {
                $ws.Row($r).CustomHeight = $false
            }
        }
    } finally {
        Close-ExcelPackage $pkg
    }
}

function Optimize-ExcelLayout {
    <#
.SYNOPSIS
Auto-fits columns, then applies fixed widths for specific headers.
#>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][string]$Path)

    # Fixed widths per header where present
    $HeaderWidth = @{
        'Section'              = 20
        'Details'              = 50
        'Display Name'         = 28
        'Email Address'        = 33
        'Expertise'            = 40
        'Role'                 = 30
        'Team'                 = 25
        'Manager Display Name' = 25
        'Manager Email'        = 33
        'Manager Country'      = 20
    }

    $pkg = Open-ExcelPackage -Path $Path
    try {
        foreach ($ws in $pkg.Workbook.Worksheets) {
            if (-not $ws.Dimension) {
                continue 
            }

            # Auto-fit everything with sane min/max
            $ws.Cells[$ws.Dimension.Address].AutoFitColumns(20, 60)

            # Enforce requested fixed widths based on header row
            $startCol = $ws.Dimension.Start.Column
            $endCol = $ws.Dimension.End.Column
            for ($c = $startCol; $c -le $endCol; $c++) {
                $header = $ws.Cells[1, $c].Text
                if ([string]::IsNullOrWhiteSpace($header)) {
                    continue 
                }
                if ($HeaderWidth.ContainsKey($header)) {
                    $ws.Column($c).Width = $HeaderWidth[$header]
                }
            }
        }
    } finally {
        Close-ExcelPackage $pkg
    }
}

# --- AAD caches & resolvers ---

$UserCache = @{}
$ManagerCache = @{}
$DirectReportCache = @{}

function Get-EmailLower {
    <#
.SYNOPSIS
Returns a user's email address in lowercase (Mail, fallback to UPN).
#>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][object]$User)
    if (-not $User) {
        return "" 
    }
    if ($User.Mail) {
        return $User.Mail.ToLower() 
    }
    if ($User.UserPrincipalName) {
        return $User.UserPrincipalName.ToLower() 
    }
    return ""
}

function Clean-EmailText {
    <#
.SYNOPSIS
Normalizes an email value read from Excel (handles mailto HYPERLINK formulas).
#>
    [CmdletBinding()]
    param([AllowNull()][string]$Email)
    if (-not $Email) {
        return "" 
    }
    if ($Email -match '^=HYPERLINK\("mailto:(.+?)",') {
        return $matches[1].ToLower() 
    }
    return $Email.ToLower()
}

function Cache-UserByAllKeys {
    <#
.SYNOPSIS
Caches a user by ObjectId, Mail, and UPN (lowercased).
#>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][object]$User)
    if (-not $User) {
        return 
    }
    $UserCache[$User.ObjectId] = $User
    $mail = if ($User.Mail) {
        $User.Mail.ToLower() 
    } else {
        $null 
    }
    $upn = if ($User.UserPrincipalName) {
        $User.UserPrincipalName.ToLower() 
    } else {
        $null 
    }
    if ($mail) {
        $UserCache[$mail] = $User 
    }
    if ($upn) {
        $UserCache[$upn] = $User 
    }
}

function Get-UserCached {
    <#
.SYNOPSIS
Gets an AAD user by ObjectId or address with caching.
#>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][string]$IdOrAddress)
    $key = $IdOrAddress
    $lower = $IdOrAddress.ToLower()
    if ($UserCache.ContainsKey($key)) {
        return $UserCache[$key] 
    }
    if ($UserCache.ContainsKey($lower)) {
        return $UserCache[$lower] 
    }
    try {
        $u = Get-AzureADUser -ObjectId $IdOrAddress -ErrorAction Stop 
    } catch {
        $u = $null 
    }
    $UserCache[$key] = $u
    if ($key -ne $lower) {
        $UserCache[$lower] = $u 
    }
    if ($u) {
        Cache-UserByAllKeys -User $u 
    }
    return $u
}

function Get-ManagerCached {
    <#
.SYNOPSIS
Gets a user's manager with caching.
#>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][string]$ObjectId)
    if (-not $ObjectId) {
        return $null 
    }
    if (-not $ManagerCache.ContainsKey($ObjectId)) {
        try {
            $mgr = Get-AzureADUserManager -ObjectId $ObjectId -ErrorAction SilentlyContinue 
        } catch {
            $mgr = $null 
        }
        if ($mgr) {
            Cache-UserByAllKeys -User $mgr 
        }
        $ManagerCache[$ObjectId] = $mgr
    }
    return $ManagerCache[$ObjectId]
}

function Get-DirectReportsCached {
    <#
.SYNOPSIS
Gets a user's direct reports with caching.
#>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][string]$ObjectId)
    if (-not $ObjectId) {
        return @() 
    }
    if (-not $DirectReportCache.ContainsKey($ObjectId)) {
        try {
            $drs = @(Get-AzureADUserDirectReport -ObjectId $ObjectId -ErrorAction SilentlyContinue) 
        } catch {
            $drs = @() 
        }
        foreach ($dr in $drs) {
            Cache-UserByAllKeys -User $dr 
        }
        $DirectReportCache[$ObjectId] = $drs
    }
    return $DirectReportCache[$ObjectId]
}

function Get-TeamNameForManager {
    <#
.SYNOPSIS
Resolves a friendly team name for a manager from the Team Names map.
#>
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][object]$ManagerUser)
    $mgrEmail = Get-EmailLower $ManagerUser
    if (-not [string]::IsNullOrWhiteSpace($mgrEmail) -and $TeamNameMap.ContainsKey($mgrEmail)) {
        return $TeamNameMap[$mgrEmail]
    }
    return $null
}

function Get-UserHierarchy {
    <#
.SYNOPSIS
Recursively collects a user's hierarchy for export rows.
#>
    [CmdletBinding()]
    param ([Parameter(Mandatory = $true)][object]$User)

    $results = @()
    $directReports = Get-DirectReportsCached -ObjectId $User.ObjectId
    if ($directReports) {
        foreach ($dr in $directReports) {
            $teamValue = $dr.Team
            $mappedTeam = Get-TeamNameForManager -ManagerUser $User
            if (-not [string]::IsNullOrWhiteSpace($mappedTeam)) {
                $teamValue = $mappedTeam
            } elseif ([string]::IsNullOrWhiteSpace($teamValue)) {
                $teamValue = $User.DisplayName
            }

            $record = [PSCustomObject]@{
                'Display Name'         = $dr.DisplayName
                'Email Address'        = (Get-EmailLower $dr)
                'Country'              = $dr.Country
                'Expertise'            = ''
                'Role'                 = ''
                'Team'                 = $teamValue
                'Manager Display Name' = $User.DisplayName
                'Manager Email'        = (Get-EmailLower $User)
                'Manager Country'      = $User.Country
            }

            $results += $record
            $results += Get-UserHierarchy -User $dr
        }
    }
    return $results
}

function New-UserTemplateRow {
    <#
.SYNOPSIS
Returns an empty user row for header creation when data is empty.
#>
    [CmdletBinding()]
    param()
    return [pscustomobject]@{
        'Display Name'         = ''
        'Email Address'        = ''
        'Country'              = ''
        'Expertise'            = ''
        'Role'                 = ''
        'Team'                 = ''
        'Manager Display Name' = ''
        'Manager Email'        = ''
        'Manager Country'      = ''
    }
}

function New-ReadmeRows {
    <#
.SYNOPSIS
Creates the README rows for end-users of the workbook.
#>
    [CmdletBinding()]
    param()

    return @(
        [pscustomobject]@{
            Section = "What is this?"
            Details = "This workbook shows the team structure synced from Azure AD. 'All Team Members' lists everyone; each team also has its own sheet."
        }
        [pscustomobject]@{
            Section = "What can I safely edit?"
            Details = "On the individual team sheets, you may edit ONLY the 'Expertise' and 'Role' columns. Your changes will be remembered and rolled up into 'All Team Members' next time."
        }
        [pscustomobject]@{
            Section = "Do not edit"
            Details = "Do not edit the 'All Team Members' sheet (it is regenerated). Avoid changing headers, column order, or adding/deleting columns on any sheet."
        }
        [pscustomobject]@{
            Section = "Team names"
            Details = "Use the 'Team Names' sheet to map a manager's email to a friendly team name. If left blank, the manager's Display Name is used for the team and sheet name."
        }
        [pscustomobject]@{
            Section = "Abbreviations"
            Details = "Use the 'Product Abbreviations' sheet to keep short codes and their full names. If it didn't exist, a 2-column template is created."
        }
        [pscustomobject]@{
            Section = "How your edits persist"
            Details = "Edits are matched by 'Email Address'. If Mail is empty, the user's UPN is used. Mailto hyperlinks are cleaned automatically so matches work."
        }
        [pscustomobject]@{
            Section = "Multi-line entries"
            Details = "You can add multiple lines in a cell (Alt+Enter). Cells are set to Wrap Text and vertical middle alignment."
        }
        [pscustomobject]@{
            Section = "Updates & versioning"
            Details = "Each run refreshes Azure AD data, merges your 'Expertise' and 'Role' edits by email, and saves a new version (vX.Y) with today's date. Old, unused team sheets may be removed."
        }
        [pscustomobject]@{
            Section = "Sheet order"
            Details = "README, All Team Members, Team sheets, Team Names, Product Abbreviations (last)."
        }
    )
}


# ----------------------------------------------------------
# Connect to Azure AD
# ----------------------------------------------------------
Connect-AzureAD

# ----------------------------------------------------------
# Load existing workbook data (optional)
# ----------------------------------------------------------
if (Test-Path $InputFile) {
    try {
        $existingUsers = Import-Excel -Path $InputFile -WorksheetName "All Team Members" -ErrorAction SilentlyContinue
    } catch {
        Write-Error "Error importing 'All Team Members' from '$InputFile': $($_.Exception.Message)"
        exit
    }
} else {
    Write-Warning "Input file not found at '$InputFile'. A new workbook will be created."
    $existingUsers = @()
}

# Product Abbreviations (optional)
$abbreviations = $null
$abbrevSheetExists = $false
$inSheets = @()
if (Test-Path $InputFile) {
    try {
        $inSheets = @(Get-ExcelSheetInfo -Path $InputFile | Select-Object -ExpandProperty Name) 
    } catch {
        $inSheets = @() 
    }
    if ($inSheets -contains 'Product Abbreviations') {
        try {
            $abbreviations = Import-Excel -Path $InputFile -WorksheetName "Product Abbreviations" -ErrorAction Stop
            $abbrevSheetExists = $true
        } catch {
            $abbrevSheetExists = $false 
        }
    }
}
if (-not $abbrevSheetExists) {
    $abbreviations = @([pscustomobject]@{ 'Abbreviation' = ''; 'Full Name' = '' })
}

# Normalize imported emails from existing PM sheet
if ($existingUsers) {
    foreach ($user in $existingUsers) {
        $user.'Email Address' = Clean-EmailText $user.'Email Address'
    }
}

# ----------------------------------------------------------
# Team Names mapping
# ----------------------------------------------------------
$TeamNames = $null
$teamNamesSheetExists = $false
$TeamNameMap = @{}   # manager email (lowercase) -> team name

if (Test-Path $InputFile) {
    if (-not $inSheets -or $inSheets.Count -eq 0) {
        try {
            $inSheets = @(Get-ExcelSheetInfo -Path $InputFile | Select-Object -ExpandProperty Name) 
        } catch {
            $inSheets = @() 
        }
    }
    if ($inSheets -contains 'Team Names') {
        try {
            $TeamNames = Import-Excel -Path $InputFile -WorksheetName "Team Names" -ErrorAction Stop
            $teamNamesSheetExists = $true
        } catch {
            $teamNamesSheetExists = $false 
        }
    }
}
if (-not $teamNamesSheetExists) {
    $TeamNames = @([pscustomobject]@{ 'Manager Email' = ''; 'Team Name' = '' })
}
foreach ($row in $TeamNames) {
    $m = Clean-EmailText $row.'Manager Email'
    $t = [string]$row.'Team Name'
    if (-not [string]::IsNullOrWhiteSpace($m) -and -not [string]::IsNullOrWhiteSpace($t)) {
        $TeamNameMap[$m] = $t
    }
}

# ----------------------------------------------------------
# Build carry-over map (from any existing team-like sheets)
# ----------------------------------------------------------
$CarryOver = @{}  # email -> @{ Expertise="..."; Role="..." }

if (Test-Path $InputFile) {
    if (-not $inSheets) {
        try {
            $inSheets = @(Get-ExcelSheetInfo -Path $InputFile | Select-Object -ExpandProperty Name) 
        } catch {
            $inSheets = @() 
        }
    }
    $exclude = @('README', 'Product Abbreviations', 'Team Names')
    $teamLikeSheets = $inSheets | Where-Object { $exclude -notcontains $_ }

    foreach ($sheet in $teamLikeSheets) {
        try {
            $rows = Import-Excel -Path $InputFile -WorksheetName $sheet -ErrorAction SilentlyContinue 
        } catch {
            $rows = @() 
        }
        foreach ($r in $rows) {
            $email = Clean-EmailText $r.'Email Address'
            if ([string]::IsNullOrWhiteSpace($email)) {
                continue 
            }
            if (-not $CarryOver.ContainsKey($email)) {
                $CarryOver[$email] = @{} 
            }
            if ($r.PSObject.Properties.Name -contains 'Expertise') {
                $prodVal = [string]$r.Expertise
                if (-not [string]::IsNullOrWhiteSpace($prodVal)) {
                    $CarryOver[$email]['Expertise'] = $prodVal 
                }
            }
            if ($r.PSObject.Properties.Name -contains 'Role') {
                $roleVal = [string]$r.Role
                if (-not [string]::IsNullOrWhiteSpace($roleVal)) {
                    $CarryOver[$email]['Role'] = $roleVal 
                }
            }
        }
    }
}

# ----------------------------------------------------------
# Collect hierarchies
# ----------------------------------------------------------
$updatedUsers = @()
foreach ($managerEmail in $Managers) {
    $manager = Get-UserCached -IdOrAddress $managerEmail
    if (-not $manager) {
        Write-Warning "Manager '$managerEmail' not found. Skipping."
        continue
    }

    $mgrManager = Get-ManagerCached -ObjectId $manager.ObjectId
    $rootTeam = Get-TeamNameForManager -ManagerUser $manager
    if ([string]::IsNullOrWhiteSpace($rootTeam)) {
        $rootTeam = if ($manager.Team) {
            $manager.Team 
        } else {
            $manager.DisplayName 
        }
    }

    $managerRecord = [PSCustomObject]@{
        'Display Name'         = $manager.DisplayName
        'Email Address'        = (Get-EmailLower $manager)
        'Country'              = $manager.Country
        'Expertise'            = ''
        'Role'                 = ''
        'Team'                 = $rootTeam
        'Manager Display Name' = if ($mgrManager) {
            $mgrManager.DisplayName 
        } else {
            "" 
        }
        'Manager Email'        = if ($mgrManager) {
            (Get-EmailLower $mgrManager) 
        } else {
            "" 
        }
        'Manager Country'      = if ($mgrManager) {
            $mgrManager.Country 
        } else {
            "" 
        }
    }

    $updatedUsers += $managerRecord
    $updatedUsers += Get-UserHierarchy -User $manager
}

# Merge carry-over Expertise/Role by email
foreach ($u in $updatedUsers) {
    $email = $u.'Email Address'
    if ([string]::IsNullOrWhiteSpace($email)) {
        continue 
    }
    if ($CarryOver.ContainsKey($email)) {
        $co = $CarryOver[$email]
        if ($co.ContainsKey('Expertise')) {
            $u.'Expertise' = $co['Expertise'] 
        }
        if ($co.ContainsKey('Role')) {
            $u.'Role' = $co['Role'] 
        }
    }
}

# Sort and group by team (sheet grouping)
$updatedUsers = $updatedUsers | Sort-Object 'Manager Display Name', 'Display Name'
$teams = $updatedUsers | Group-Object -Property { $_.'Team' }

# Resolve sanitized, unique sheet names for teams
$rawNames = $teams | ForEach-Object { Get-SafeSheetName -Name $_.Name }
$uniqueNames = Resolve-UniqueSheetNames -Names $rawNames
for ($i = 0; $i -lt $teams.Count; $i++) {
    $teams[$i] | Add-Member -NotePropertyName SafeSheetName -NotePropertyValue $uniqueNames[$i] -Force
}

# ----------------------------------------------------------
# Export workbook (ORDER: README → All Team Members → Team sheets → Team Names → Product Abbreviations)
# ----------------------------------------------------------

# Build in a temporary file to reduce save conflicts
$tempFile = Join-Path $env:TEMP ([System.IO.Path]::GetFileName($OutputFile))

# README
Invoke-WithRetry {
    Export-Excel -Path $tempFile -WorksheetName "README" -InputObject (New-ReadmeRows) -ClearSheet -AutoSize -FreezeTopRow -AutoFilter -TableStyle 'Light9'
}

# All Team Members (ensure not empty)
if (-not $updatedUsers -or $updatedUsers.Count -eq 0) {
    $updatedUsers = @(New-UserTemplateRow) 
}
Invoke-WithRetry {
    Export-Excel -Path $tempFile -WorksheetName "All Team Members" -InputObject $updatedUsers -ClearSheet -AutoSize -FreezeTopRow -AutoFilter -TableStyle 'Light9'
}

# Team sheets
foreach ($team in $teams) {
    $sheetName = $team.SafeSheetName
    $data = if ($team.Group -and $team.Group.Count -gt 0) {
        $team.Group 
    } else {
        @(New-UserTemplateRow) 
    }
    Invoke-WithRetry {
        Export-Excel -Path $tempFile -WorksheetName $sheetName -InputObject $data -ClearSheet -AutoSize -FreezeTopRow -AutoFilter -TableStyle 'Light9'
    }
}

# Team Names (now at the end, just before Abbreviations)
Invoke-WithRetry {
    Export-Excel -Path $tempFile -WorksheetName "Team Names" -InputObject $TeamNames -ClearSheet -AutoSize -FreezeTopRow -AutoFilter -TableStyle 'Light9'
}

# Remove legacy sheets not in the current set (keep desired final order members)
if (Get-Command Get-ExcelSheetInfo -ErrorAction SilentlyContinue) {
    $allSheetsOut = Get-ExcelSheetInfo -Path $tempFile | Select-Object -ExpandProperty Name
    $newTeamSheetNames = $teams | ForEach-Object { $_.SafeSheetName }
    $keepSheets = @("README", "All Team Members") + $newTeamSheetNames + @("Team Names", "Product Abbreviations")
    $sheetsToRemove = $allSheetsOut | Where-Object { $keepSheets -notcontains $_ }
    foreach ($sheet in $sheetsToRemove) {
        if (Get-Command Remove-Worksheet -ErrorAction SilentlyContinue) {
            Invoke-WithRetry { Remove-Worksheet -Path $tempFile -WorksheetName $sheet -ErrorAction SilentlyContinue }
        } else {
            Write-Warning "Remove-Worksheet cmdlet not found. Skipping removal of sheet '$sheet'."
        }
    }
} else {
    Write-Warning "Get-ExcelSheetInfo cmdlet not found. Skipping removal of extra worksheets."
}

# Product Abbreviations (last)
Invoke-WithRetry {
    Export-Excel -Path $tempFile -WorksheetName "Product Abbreviations" -InputObject $abbreviations -ClearSheet -AutoSize -FreezeTopRow -AutoFilter -TableStyle 'Light9'
}

# Global wrap + vertical centering (+auto-height nudge)
Invoke-WithRetry { Enable-WrapAndCenterAll -Path $tempFile }

# Column sizing: auto-fit + fixed widths for specific headers
Invoke-WithRetry { Optimize-ExcelLayout -Path $tempFile }

# Replace destination with the built temp file
Invoke-WithRetry { Move-Item -LiteralPath $tempFile -Destination $OutputFile -Force }

Write-Output @"
Excel file updated successfully.
README added. Team Names mapping applied for sheet names and Team column.
Expertise & Role carried over from team sheets and merged into 'All Team Members'.
New version file: $OutputFile
"@
