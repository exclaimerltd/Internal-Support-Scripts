<#
.SYNOPSIS
    Bulk-updates user attributes from a CSV, with an interactive column-mapping step.

.DESCRIPTION
    1. Reads the CSV header row.
    2. Shows a mapping window where you pick, for each CSV column, the directory
       attribute it should update (columns are auto-matched where names are obvious).
       You also choose which column identifies the user (UPN, email, sAMAccountName
       or employee ID).
    3. Optionally saves the mapping to a JSON file so the next run can reuse it.
    4. Updates the users. Dry run is ticked by default, so nothing changes until
       you untick it.

    Works with on-premises Active Directory (RSAT ActiveDirectory module) or
    Microsoft Entra ID (Microsoft Graph PowerShell SDK).

    Cell rules:  blank = leave unchanged,  [CLEAR] = remove the current value,
                 ';' separates multiple values (e.g. other email addresses).
    Dates accept yyyy-MM-dd or dd/MM/yyyy.

.PARAMETER CsvPath
    The CSV file to import.

.PARAMETER Directory
    ActiveDirectory or EntraID. If omitted, you choose in the mapping window.

.PARAMETER MappingFile
    JSON mapping file. Loaded into the window if it exists; written after you
    click Continue. With -NoPrompt it is loaded and used as-is.

.PARAMETER NoPrompt
    Skip the window and confirmation (for scheduled/unattended runs). Needs -MappingFile.

.PARAMETER NoGui
    Use console prompts instead of the window (also used automatically off Windows).

.PARAMETER LogPath
    Summary results CSV (one row per user). A second file with the same name plus
    '-Changes' lists every attribute per user with its old and new value.
    If omitted, both files are saved in a new "Exclaimer-ddMMyyyy-HHmmss" folder under the
    user's Downloads folder (falls back to C:\Temp), the same as AddInChecks.ps1.

.PARAMETER WhatIf
    Dry run: look up users and report what would change, without changing anything.

.EXAMPLE
    .\Update-UserAttributes.ps1 -CsvPath .\users.csv

.EXAMPLE
    .\Update-UserAttributes.ps1 -CsvPath .\users.csv -MappingFile .\hr-feed.json -NoPrompt -WhatIf

.NOTES
    Never put passwords in the CSV. Always dry-run on a few test users first.
    Entra ID: needs Microsoft.Graph.Users and the User.ReadWrite.All permission.
    Entra extension attributes and most identity fields can only be changed in the
    cloud for cloud-only users; synced users must be changed in on-premises AD.
#>
[CmdletBinding()]
param(
    [string]$CsvPath,

    [ValidateSet('ActiveDirectory', 'EntraID')]
    [string]$Directory,

    [string]$MappingFile,
    [switch]$NoPrompt,
    [switch]$NoGui,
    [switch]$WhatIf,

    [string]$LogPath
)

$ErrorActionPreference = 'Stop'
$script:skip = '(skip this column)'

# Tolerate paths passed with stray surrounding quotes (e.g. via a wrapper command)
# and treat [ ] ( ) literally rather than as wildcards.
function Format-PathInput { param([string]$Text) if ($Text) { $Text.Trim().Trim([char[]]@('"', "'")).Trim() } else { '' } }

$CsvPath = Format-PathInput $CsvPath
if ($MappingFile) { $MappingFile = Format-PathInput $MappingFile }

# No path supplied: ask in plain English (Enter opens a file browser where available)
if (-not $CsvPath) {
    $canBrowse = (-not $NoGui) -and ($PSVersionTable.PSEdition -eq 'Desktop' -or $IsWindows)
    while ($true) {
        Write-Host ''
        $hint = if ($canBrowse) { ' (or press Enter to browse)' } else { '' }
        $answer = Format-PathInput (Read-Host "Please enter the path to the CSV file$hint")
        if (-not $answer -and $canBrowse) {
            Add-Type -AssemblyName System.Windows.Forms
            $dlg = New-Object System.Windows.Forms.OpenFileDialog
            $dlg.Title = 'Select the CSV file'
            $dlg.Filter = 'CSV files (*.csv)|*.csv|All files (*.*)|*.*'
            if ($dlg.ShowDialog() -eq 'OK') { $answer = $dlg.FileName }
        }
        if (-not $answer) { Write-Host 'No file selected.'; continue }
        if (Test-Path -LiteralPath $answer -PathType Leaf) { $CsvPath = $answer; break }
        Write-Host "Sorry, I couldn't find a file at: $answer" -ForegroundColor Yellow
    }
}
if (-not (Test-Path -LiteralPath $CsvPath -PathType Leaf)) {
    throw "CSV file not found: $CsvPath"
}

# =============================================================================
# Attribute catalogue
#   AD    = LDAP attribute (or @Special token handled in code); $null = not available in AD
#   Entra = Microsoft Graph property (or @Manager);             $null = not available in Entra
# =============================================================================
function New-Field {
    param($Id, $Label, $Type, $AD, $Entra, $EntraGroup, $Alias)
    [pscustomobject]@{
        Id = $Id; Label = $Label; Type = $Type; AD = $AD; Entra = $Entra
        EntraGroup = $EntraGroup; Alias = @($Alias)
    }
}

$script:catalog = @(
    New-Field 'DisplayName'       'Display name'                        'String' 'displayName'                 'displayName'       $null @('name', 'fullname')
    New-Field 'GivenName'         'First name (given name)'             'String' 'givenName'                   'givenName'         $null @('firstname', 'forename')
    New-Field 'Surname'           'Last name (surname)'                 'String' 'sn'                          'surname'           $null @('lastname', 'familyname')
    New-Field 'MailNickname'      'Mail nickname'                       'String' 'mailNickname'                'mailNickname'      $null @()
    New-Field 'Mail'              'Email address'                       'String' 'mail'                        'mail'              $null @('email', 'emailaddress', 'workemail', 'emailid', 'mailaddress', 'primaryemail', 'primaryemailaddress', 'emailaddr')
    New-Field 'Description'       'Description'                         'String' 'description'                 $null               $null @()
    New-Field 'Website'           'Website (web page)'                  'String' 'wWWHomePage'                 $null               $null @('web', 'webpage', 'homepage', 'url', 'websiteurl')
    New-Field 'JobTitle'          'Job title'                           'String' 'title'                       'jobTitle'          $null @('title', 'position', 'role')
    New-Field 'Department'        'Department'                          'String' 'department'                  'department'        $null @('dept', 'team')
    New-Field 'CompanyName'       'Company'                             'String' 'company'                     'companyName'       $null @('company', 'organisation', 'organization')
    New-Field 'Division'          'Division'                            'String' 'division'                    'division'          'employeeOrgData' @()
    New-Field 'CostCenter'        'Cost center'                         'String' $null                         'costCenter'        'employeeOrgData' @('costcentre')
    New-Field 'EmployeeId'        'Employee ID'                         'String' 'employeeID'                  'employeeId'        $null @('empid', 'staffid', 'staffnumber')
    New-Field 'EmployeeNumber'    'Employee number'                     'String' 'employeeNumber'              $null               $null @()
    New-Field 'EmployeeType'      'Employee type'                       'String' 'employeeType'                'employeeType'      $null @('contracttype')
    New-Field 'EmployeeHireDate'  'Hire date'                           'Date'   $null                         'employeeHireDate'  $null @('hiredate', 'startdate')
    New-Field 'Manager'           'Manager (identified by the match key)' 'String' '@Manager'                  '@Manager'          $null @('manager', 'manageremail', 'linemanager', 'reportsto')
    New-Field 'OfficeLocation'    'Office'                              'String' 'physicalDeliveryOfficeName'  'officeLocation'    $null @('office', 'location', 'site')
    New-Field 'StreetAddress'     'Street address'                      'String' 'streetAddress'               'streetAddress'     $null @('address', 'street')
    New-Field 'City'              'City'                                'String' 'l'                           'city'              $null @('town')
    New-Field 'State'             'State / county'                      'String' 'st'                          'state'             $null @('county', 'region', 'province')
    New-Field 'PostalCode'        'Postal code'                         'String' 'postalCode'                  'postalCode'        $null @('postcode', 'zip', 'zipcode')
    New-Field 'Country'           'Country (name)'                      'String' 'co'                          'country'           $null @('countryname')
    New-Field 'CountryCode'       'Country code, 2-letter (Entra: usage location)' 'String' '@Country'        'usageLocation'     $null @('countrycode', 'usagelocation')
    New-Field 'MobilePhone'       'Mobile phone'                        'String' 'mobile'                      'mobilePhone'       $null @('mobile', 'cell', 'mobilenumber')
    New-Field 'BusinessPhone'     'Business phone'                      'Phone'  'telephoneNumber'             'businessPhones'    $null @('phone', 'telephone', 'telephonenumber', 'workphone', 'officephone', 'phonenumber')
    New-Field 'HomePhone'         'Home phone'                          'String' 'homePhone'                   $null               $null @()
    New-Field 'FaxNumber'         'Fax number'                          'String' 'facsimileTelephoneNumber'    'faxNumber'         $null @('fax')
    New-Field 'OtherMails'        'Other email addresses (; separated)' 'Array'  $null                         'otherMails'        $null @('personalemail', 'alternateemail', 'alternateemailaddress', 'othermail', 'othermails')
    New-Field 'PreferredLanguage' 'Preferred language'                  'String' 'preferredLanguage'           'preferredLanguage' $null @('language')
    New-Field 'AccountEnabled'    'Account enabled (true/false)'        'Bool'   '@Enabled'                    'accountEnabled'    $null @('enabled')
    New-Field 'ShowInAddressList' 'Show in address list (true/false)'   'Bool'   $null                         'showInAddressList' $null @()
)
1..15 | ForEach-Object {
    $script:catalog += New-Field "ExtensionAttribute$_" "Extension attribute $_" 'String' "extensionAttribute$_" "extensionAttribute$_" 'onPremisesExtensionAttributes' @()
}

# Attributes that can identify a user
$script:keyDefs = @(
    [pscustomobject]@{ Id = 'UserPrincipalName'; Label = 'User principal name'; AD = 'userPrincipalName'; Entra = 'userPrincipalName' }
    [pscustomobject]@{ Id = 'SamAccountName';    Label = 'sAMAccountName';      AD = 'sAMAccountName';    Entra = $null }
    [pscustomobject]@{ Id = 'Mail';              Label = 'Email address';       AD = 'mail';              Entra = 'mail' }
    [pscustomobject]@{ Id = 'EmployeeId';        Label = 'Employee ID';         AD = 'employeeID';        Entra = 'employeeId' }
)

$script:dirLabels = [ordered]@{
    EntraID         = 'Microsoft Entra ID (cloud)'
    ActiveDirectory = 'Active Directory (on-premises)'
}
$script:dirIds = @($script:dirLabels.Keys)   # drop-down order; first entry is the default

# =============================================================================
# Helpers
# =============================================================================
function Get-Norm { param([string]$Text) ($Text.ToLower() -replace '[^a-z0-9]', '') }

function Get-Fields {
    param([string]$Dir)
    $prop = if ($Dir -eq 'ActiveDirectory') { 'AD' } else { 'Entra' }
    @($script:catalog | Where-Object { $null -ne $_.$prop })
}

function Get-KeyDefs {
    param([string]$Dir)
    $prop = if ($Dir -eq 'ActiveDirectory') { 'AD' } else { 'Entra' }
    @($script:keyDefs | Where-Object { $null -ne $_.$prop })
}

function Get-SuggestedMapping {
    param($Headers, [string]$Dir, [string]$ExcludeColumn)
    $map = @{}
    $used = @{}
    $fields = Get-Fields $Dir
    foreach ($h in $Headers) {
        $n = Get-Norm $h
        foreach ($f in $fields) {
            if ($used.ContainsKey($f.Id)) { continue }
            $cands = @($f.Id, $f.Label) + $f.Alias | ForEach-Object { Get-Norm $_ }
            if ($cands -contains $n) { $map[$h] = $f.Id; $used[$f.Id] = $true; break }
        }
    }
    $map
}

function Get-SuggestedKey {
    param($Headers, [string]$Dir)
    $valid = Get-KeyDefs $Dir | ForEach-Object { $_.Id }
    $rules = @(
        @{ Id = 'UserPrincipalName'; Names = @('userprincipalname', 'upn') }
        @{ Id = 'SamAccountName';    Names = @('samaccountname', 'username', 'logon', 'logonname') }
        @{ Id = 'Mail';              Names = @('mail', 'email', 'emailaddress', 'workemail') }
        @{ Id = 'EmployeeId';        Names = @('employeeid', 'empid', 'staffid') }
    )
    foreach ($r in $rules) {
        if ($valid -notcontains $r.Id) { continue }
        foreach ($h in $Headers) {
            if ($r.Names -contains (Get-Norm $h)) { return @{ Column = $h; KeyId = $r.Id } }
        }
    }
    $null
}

function Test-MappingState {
    # Returns an error message, or $null when the state is usable.
    param($State, $Headers)
    if (-not $State.Directory) { return 'Choose a directory.' }
    if (-not $State.KeyColumn -or $Headers -notcontains $State.KeyColumn) { return 'Choose the CSV column that identifies each user.' }
    if (-not $State.KeyId -or ((Get-KeyDefs $State.Directory | ForEach-Object { $_.Id }) -notcontains $State.KeyId)) {
        return "That match attribute is not available for $($script:dirLabels[$State.Directory])."
    }
    if ($State.Map.Count -eq 0) { return 'Map at least one column to an attribute.' }
    $valid = Get-Fields $State.Directory | ForEach-Object { $_.Id }
    $seen = @{}
    foreach ($h in $State.Map.Keys) {
        if ($Headers -notcontains $h) { return "Mapped column '$h' is not in the CSV." }
        $id = $State.Map[$h]
        if ($valid -notcontains $id) { return "'$id' (column '$h') is not available for $($script:dirLabels[$State.Directory])." }
        if ($seen.ContainsKey($id)) { return "Columns '$($seen[$id])' and '$h' are both mapped to '$id'." }
        $seen[$id] = $h
    }
    $null
}

function Save-MappingFile {
    param([string]$Path, $State)
    [pscustomobject]@{
        Directory = $State.Directory
        KeyColumn = $State.KeyColumn
        KeyAttribute = $State.KeyId
        Map = $State.Map
    } | ConvertTo-Json -Depth 4 | Set-Content -LiteralPath $Path -Encoding UTF8
}

function Read-MappingFile {
    param([string]$Path)
    $j = Get-Content -LiteralPath $Path -Raw | ConvertFrom-Json
    $map = @{}
    if ($j.Map) { $j.Map.PSObject.Properties | ForEach-Object { $map[$_.Name] = [string]$_.Value } }
    @{ Directory = $j.Directory; KeyColumn = $j.KeyColumn; KeyId = $j.KeyAttribute; Map = $map; DryRun = $true }
}

function ConvertTo-TypedValue {
    param([string]$Raw, [string]$Type, [string]$Label)
    switch ($Type) {
        'Array' { return , @($Raw -split ';' | ForEach-Object { $_.Trim() } | Where-Object { $_ }) }
        'Phone' {
            # Single value: AD telephoneNumber is single-valued and Graph businessPhones accepts only one number
            $parts = @($Raw -split ';' | ForEach-Object { $_.Trim() } | Where-Object { $_ })
            if ($parts.Count -gt 1) { throw "$Label accepts only one number (got '$Raw')." }
            return [string]$parts[0]
        }
        'Bool' {
            switch -Regex ($Raw.ToLower()) {
                '^(true|yes|y|1)$' { return $true }
                '^(false|no|n|0)$' { return $false }
                default { throw "$Label must be true/false (got '$Raw')." }
            }
        }
        'Date' {
            $d = [datetime]::MinValue
            $formats = [string[]]@('yyyy-MM-dd', 'dd/MM/yyyy', 'yyyy-MM-ddTHH:mm:ssZ')
            $styles = [Globalization.DateTimeStyles]::AssumeUniversal -bor [Globalization.DateTimeStyles]::AdjustToUniversal
            if (-not [datetime]::TryParseExact($Raw, $formats, [Globalization.CultureInfo]::InvariantCulture, $styles, [ref]$d)) {
                throw "$Label must be yyyy-MM-dd or dd/MM/yyyy (got '$Raw')."
            }
            return $d.ToString('yyyy-MM-ddTHH:mm:ssZ')
        }
        default { return $Raw }
    }
}

# =============================================================================
# Directory access
# =============================================================================
function Find-DirUser {
    param([string]$Dir, [string]$KeyId, [string]$Value, [string[]]$Properties)
    if ($Value -match '[*\\]') { throw "Match value '$Value' contains an unsupported character (* or \)." }
    $def = $script:keyDefs | Where-Object { $_.Id -eq $KeyId }
    $esc = $Value.Replace("'", "''")

    if ($Dir -eq 'ActiveDirectory') {
        $ad = @{}
        if ($Properties) { $ad.Properties = $Properties }
        $found = @(Get-ADUser -Filter "$($def.AD) -eq '$esc'" @ad)
    }
    else {
        $mg = @{}
        if ($Properties) { $mg.Property = $Properties }
        if ($KeyId -eq 'UserPrincipalName') {
            $found = @(Get-MgUser -UserId $Value -ErrorAction Stop @mg)
        }
        else {
            $found = @(Get-MgUser -Filter "$($def.Entra) eq '$esc'" -ConsistencyLevel eventual -CountVariable cnt @mg)
        }
    }

    if ($found.Count -eq 0) { throw "No user found where $KeyId = '$Value'." }
    if ($found.Count -gt 1) { throw "$($found.Count) users match $KeyId = '$Value'; refusing to guess." }
    $found[0]
}

function Get-ReadProperties {
    # Directory properties to request so the current ("old") values can be reported.
    param([string]$Dir, $Fields)
    $list = New-Object System.Collections.Generic.List[string]
    # Graph returns only the selected properties, so ask for the identifiers explicitly
    if ($Dir -ne 'ActiveDirectory') { $list.Add('id'); $list.Add('userPrincipalName') }
    foreach ($f in $Fields) {
        if ($Dir -eq 'ActiveDirectory') {
            switch ($f.AD) {
                '@Manager' { $list.Add('manager') }
                '@Enabled' { }
                '@Country' { $list.Add('c') }
                default    { $list.Add($f.AD) }
            }
        }
        else {
            if ($f.Entra -eq '@Manager') { continue }
            if ($f.EntraGroup) { $list.Add($f.EntraGroup) } else { $list.Add($f.Entra) }
        }
    }
    @($list | Select-Object -Unique)
}

function Format-Current {
    param($Value)
    if ($null -eq $Value) { return '' }
    if ($Value -is [datetime]) { return $Value.ToString('yyyy-MM-dd') }
    if ($Value -is [System.Collections.IEnumerable] -and $Value -isnot [string]) { return (@($Value) -join '; ') }
    "$Value"
}

function Get-CurrentValue {
    param([string]$Dir, $User, $Field)
    try {
        if ($Dir -eq 'ActiveDirectory') {
            switch ($Field.AD) {
                '@Manager' { return (Format-Current $User.manager) }
                '@Enabled' { return (Format-Current $User.Enabled) }
                '@Country' { return (Format-Current $User.c) }
                default    { return (Format-Current $User.($Field.AD)) }
            }
        }
        if ($Field.Entra -eq '@Manager') {
            # Read over REST so the result does not depend on the SDK object shape.
            # Only a genuine 404 means 'no manager'; any other failure is shown, not hidden.
            $muid = if ($User.Id) { [string]$User.Id } else { [string]$User.UserPrincipalName }
            try {
                $m = Invoke-MgGraphRequest -Method GET -Uri ('https://graph.microsoft.com/v1.0/users/' + $muid + '/manager?$select=id,mail,userPrincipalName') -ErrorAction Stop
                if ($m.mail) { return [string]$m.mail }
                return [string]$m.userPrincipalName
            }
            catch {
                if ("$($_.Exception.Message) $($_.ErrorDetails.Message)" -match 'NotFound|404|does not exist') { return '' }
                return '(could not read)'
            }
        }
        if ($Field.EntraGroup) { return (Format-Current $User.($Field.EntraGroup).($Field.Entra)) }
        Format-Current $User.($Field.Entra)
    }
    catch { '(could not read)' }
}

function Get-TechName {
    param([string]$Dir, $Field)
    if ($Dir -eq 'ActiveDirectory') {
        switch ($Field.AD) {
            '@Manager' { 'manager' }
            '@Enabled' { 'userAccountControl (Enabled)' }
            '@Country' { 'c / co / countryCode' }
            default    { $Field.AD }
        }
    }
    elseif ($Field.Entra -eq '@Manager') { 'manager' }
    elseif ($Field.EntraGroup) { "$($Field.EntraGroup).$($Field.Entra)" }
    else { $Field.Entra }
}

function Test-SameValue {
    # True when the CSV value would leave the attribute unchanged.
    param([string]$Old, [string]$New, $Field)
    if ($New -eq '[CLEAR]') { return ($Old -eq '') }
    if ($Old -eq '(could not read)') { return $false }
    if ($Field.Type -eq 'Date') {
        $d = [datetime]::MinValue
        $formats = [string[]]@('yyyy-MM-dd', 'dd/MM/yyyy', 'yyyy-MM-ddTHH:mm:ssZ')
        $styles = [Globalization.DateTimeStyles]::AssumeUniversal -bor [Globalization.DateTimeStyles]::AdjustToUniversal
        if ([datetime]::TryParseExact($New, $formats, [Globalization.CultureInfo]::InvariantCulture, $styles, [ref]$d)) {
            $New = $d.ToString('yyyy-MM-dd')
        }
    }
    if ($Field.Type -eq 'Array') {
        $New = (@($New -split ';' | ForEach-Object { $_.Trim() } | Where-Object { $_ }) -join '; ')
    }
    $Old.Trim() -ieq $New.Trim()
}

function Update-DirUser {
    param([string]$Dir, $User, [string]$KeyId, $Items, [bool]$DryRun)
    # $Items: array of @{ Field = <catalog entry>; Value = <string> }
    $names = @($Items | ForEach-Object { $_.Field.Label })

    # Record old and new value for every attribute; only values that differ are written
    $script:lastChanges = New-Object System.Collections.Generic.List[object]
    $script:noChange = $false
    $toWrite = New-Object System.Collections.Generic.List[object]
    foreach ($it in $Items) {
        $old = Get-CurrentValue $Dir $User $it.Field
        $same = Test-SameValue $old $it.Value $it.Field
        $script:lastChanges.Add([pscustomobject]@{
            CsvColumn     = $it.Column
            Attribute     = $it.Field.Label
            TechnicalName = Get-TechName $Dir $it.Field
            OldValue      = $old
            NewValue      = $it.Value
            Changed       = $(if ($same) { 'No' } else { 'Yes' })
            Verified      = ''
            Field         = $it.Field
        })
        if (-not $same) { $toWrite.Add($it) }
    }
    if ($toWrite.Count -eq 0) { $script:noChange = $true; return 'No changes needed; all values already match.' }
    $todo = $toWrite.ToArray()   # new variable instead of re-assigning the $Items parameter
    $names = @($todo | ForEach-Object { $_.Field.Label })

    if ($Dir -eq 'ActiveDirectory') {
        $replace = @{}
        $clear = New-Object System.Collections.Generic.List[string]
        $p = @{}
        foreach ($it in $todo) {
            $f = $it.Field; $raw = $it.Value; $isClear = ($raw -eq '[CLEAR]')
            switch ($f.AD) {
                '@Manager' {
                    if ($isClear) { $clear.Add('manager') }
                    else { $p.Manager = (Find-DirUser $Dir $KeyId $raw).DistinguishedName }
                }
                '@Enabled' {
                    if ($isClear) { throw 'Account enabled cannot be cleared.' }
                    $p.Enabled = ConvertTo-TypedValue $raw 'Bool' $f.Label
                }
                '@Country' {
                    if ($isClear) { $clear.AddRange([string[]]@('c', 'co', 'countryCode')) }
                    else {
                        if ($raw -notmatch '^[A-Za-z]{2}$') { throw "$($f.Label) must be a 2-letter code (got '$raw')." }
                        $p.Country = $raw.ToUpper()
                    }
                }
                default {
                    if ($isClear) { $clear.Add($f.AD) }
                    else { $replace[$f.AD] = ConvertTo-TypedValue $raw $f.Type $f.Label }
                }
            }
        }
        if ($DryRun) { return "Would set: $($names -join ', ')" }
        if ($replace.Count -gt 0) { $p.Replace = $replace }
        if ($clear.Count -gt 0) { $p.Clear = $clear.ToArray() }
        Set-ADUser -Identity $User.DistinguishedName @p
        return "Set: $($names -join ', ')"
    }

    # --- Entra ID ---
    $uid = if ($User.Id) { [string]$User.Id } else { [string]$User.UserPrincipalName }
    if (-not $uid) { throw 'Could not determine the user ID from the lookup; nothing was sent.' }
    $body = @{}
    $nested = @{}
    $managerAction = $null
    foreach ($it in $todo) {
        $f = $it.Field; $raw = $it.Value; $isClear = ($raw -eq '[CLEAR]')
        if ($f.Entra -eq '@Manager') {
            if ($isClear) { $managerAction = @{ Clear = $true } }
            else { $managerAction = @{ Id = (Find-DirUser $Dir $KeyId $raw).Id } }
            continue
        }
        if ($f.Id -eq 'CountryCode') {
            # usageLocation must be a 2-letter ISO code and is not nullable
            if ($isClear) { throw "$($f.Label) cannot be cleared in Entra ID." }
            if ($raw -notmatch '^[A-Za-z]{2}$') { throw "$($f.Label) must be a 2-letter code (got '$raw')." }
            $raw = $raw.ToUpper()
        }
        if ($isClear) { $val = if ($f.Type -eq 'Array' -or $f.Id -eq 'BusinessPhone') { , @() } else { $null } }
        else {
            $val = ConvertTo-TypedValue $raw $f.Type $f.Label
            if ($f.Id -eq 'BusinessPhone') { $val = [string[]]@($val) }   # one-item string array, not a nested array
        }

        if ($f.EntraGroup) {
            if (-not $nested.ContainsKey($f.EntraGroup)) { $nested[$f.EntraGroup] = @{} }
            $nested[$f.EntraGroup][$f.Entra] = $val
        }
        else { $body[$f.Entra] = $val }
    }
    # Graph sets any omitted employeeOrgData value to null, so carry over the current values
    if ($nested.ContainsKey('employeeOrgData') -and -not $DryRun) {
        $cur = Get-MgUser -UserId $uid -Property 'employeeOrgData'
        foreach ($k in 'division', 'costCenter') {
            if (-not $nested['employeeOrgData'].ContainsKey($k)) {
                $nested['employeeOrgData'][$k] = $cur.EmployeeOrgData.$k
            }
        }
    }
    foreach ($g in $nested.Keys) { $body[$g] = $nested[$g] }

    if ($DryRun) { return "Would set: $($names -join ', ')" }
    # Plain REST calls: the JSON we build is exactly what Graph receives, with no SDK type conversion
    $userUri = "https://graph.microsoft.com/v1.0/users/$uid"
    if ($body.Count -gt 0) {
        $json = $body | ConvertTo-Json -Depth 5 -Compress
        [void](Invoke-MgGraphRequest -Method PATCH -Uri $userUri -Body $json -ContentType 'application/json')
    }
    if ($managerAction) {
        $managerUri = $userUri + '/manager/$ref'
        # Index the key: on a hashtable, .Clear is also the Clear() method, which is always truthy
        if ($managerAction['Clear']) { [void](Invoke-MgGraphRequest -Method DELETE -Uri $managerUri) }
        else {
            $ref = @{ '@odata.id' = "https://graph.microsoft.com/v1.0/users/$($managerAction.Id)" } | ConvertTo-Json -Compress
            [void](Invoke-MgGraphRequest -Method PUT -Uri $managerUri -Body $ref -ContentType 'application/json')
        }
    }
    "Set: $($names -join ', ')"
}

# =============================================================================
# Mapping UI (Windows Forms)
# =============================================================================
function Get-UiDirectory {
    $script:dirIds[$script:cmbDir.SelectedIndex]
}

function Update-SampleValues {
    # Fill the "Example value" column from the user chosen in the example-user drop-down.
    $idx = $script:cmbSample.SelectedIndex
    if ($idx -lt 0 -or $idx -ge $script:uiRows.Count) { return }
    $r = $script:uiRows[$idx]
    foreach ($row in $script:grid.Rows) {
        $p = $r.PSObject.Properties[[string]$row.Cells['Csv'].Value]
        $row.Cells['Sample'].Value = if ($p) { "$($p.Value)" } else { '' }
    }
}

function Update-SampleChoices {
    # List users (row number + value of the identifying column), keeping the current pick.
    $keep = [Math]::Max($script:cmbSample.SelectedIndex, 0)
    $keyCol = [string]$script:cmbKeyCol.SelectedItem
    $max = [Math]::Min($script:uiRows.Count, 1000)
    $script:cmbSample.BeginUpdate()
    $script:cmbSample.Items.Clear()
    for ($i = 0; $i -lt $max; $i++) {
        $label = ''
        if ($keyCol) { $p = $script:uiRows[$i].PSObject.Properties[$keyCol]; if ($p) { $label = "$($p.Value)" } }
        [void]$script:cmbSample.Items.Add(("{0}: {1}" -f ($i + 1), $label))
    }
    $script:cmbSample.EndUpdate()
    if ($max -gt 0) { $script:cmbSample.SelectedIndex = [Math]::Min($keep, $max - 1) }
}

function Set-GridChoices {
    # Reload the "Maps to" drop-down for the selected directory, keeping valid choices.
    $dir = Get-UiDirectory
    $labels = @($script:skip) + @(Get-Fields $dir | ForEach-Object { $_.Label })
    $script:grid.EndEdit()
    $current = @{}
    foreach ($row in $script:grid.Rows) { $current[$row.Index] = $row.Cells['Maps'].Value }
    foreach ($row in $script:grid.Rows) { $row.Cells['Maps'].Value = $null }
    $col = $script:grid.Columns['Maps']
    $col.Items.Clear()
    $col.Items.AddRange([object[]]$labels)
    foreach ($row in $script:grid.Rows) {
        $v = $current[$row.Index]
        $row.Cells['Maps'].Value = if ($labels -contains $v) { $v } else { $script:skip }
    }
}

function Set-KeyChoices {
    param([string]$PreferredId)
    $dir = Get-UiDirectory
    $defs = Get-KeyDefs $dir
    $script:cmbKeyAttr.Items.Clear()
    foreach ($d in $defs) { [void]$script:cmbKeyAttr.Items.Add($d.Label) }
    $pick = $defs | Where-Object { $_.Id -eq $PreferredId } | Select-Object -First 1
    if (-not $pick) { $pick = $defs | Select-Object -First 1 }
    $script:cmbKeyAttr.SelectedItem = $pick.Label
}

function Set-GridMap {
    param($Map, [string]$Dir)
    $fields = Get-Fields $Dir
    foreach ($row in $script:grid.Rows) {
        $id = $Map[[string]$row.Cells['Csv'].Value]
        $f = $fields | Where-Object { $_.Id -eq $id } | Select-Object -First 1
        $row.Cells['Maps'].Value = if ($f) { $f.Label } else { $script:skip }
    }
}

function Get-UiState {
    $script:grid.EndEdit()
    $dir = Get-UiDirectory
    $fields = Get-Fields $dir
    $map = @{}
    foreach ($row in $script:grid.Rows) {
        $label = $row.Cells['Maps'].Value
        if (-not $label -or $label -eq $script:skip) { continue }
        $f = $fields | Where-Object { $_.Label -eq $label } | Select-Object -First 1
        if ($f) { $map[[string]$row.Cells['Csv'].Value] = $f.Id }
    }
    $keyDef = Get-KeyDefs $dir | Where-Object { $_.Label -eq $script:cmbKeyAttr.SelectedItem } | Select-Object -First 1
    @{
        Directory = $dir
        KeyColumn = [string]$script:cmbKeyCol.SelectedItem
        KeyId     = if ($keyDef) { $keyDef.Id } else { $null }
        Map       = $map
        DryRun    = $script:chkDry.Checked
    }
}

function Show-MappingForm {
    param($Headers, $Rows, $State)

    Add-Type -AssemblyName System.Windows.Forms
    Add-Type -AssemblyName System.Drawing
    [System.Windows.Forms.Application]::EnableVisualStyles()

    $form = New-Object System.Windows.Forms.Form
    $form.Text = 'Map CSV columns to directory attributes'
    $form.Size = New-Object System.Drawing.Size(960, 700)
    $form.StartPosition = 'CenterScreen'
    $form.MinimumSize = New-Object System.Drawing.Size(760, 480)

    # ---- top panel ----
    $top = New-Object System.Windows.Forms.Panel
    $top.Dock = 'Top'; $top.Height = 180

    function New-Label($text, $x, $y, $w) {
        $l = New-Object System.Windows.Forms.Label
        $l.Text = $text; $l.Location = New-Object System.Drawing.Point($x, $y)
        $l.Size = New-Object System.Drawing.Size($w, 20); $l
    }
    function New-Combo($x, $y, $w) {
        $c = New-Object System.Windows.Forms.ComboBox
        $c.DropDownStyle = 'DropDownList'
        $c.Location = New-Object System.Drawing.Point($x, $y)
        $c.Size = New-Object System.Drawing.Size($w, 24); $c
    }

    $top.Controls.Add((New-Label 'Directory:' 12 16 200))
    $script:cmbDir = New-Combo 215 12 300
    [void]$script:cmbDir.Items.AddRange([object[]]@($script:dirLabels.Values))
    $top.Controls.Add($script:cmbDir)

    $top.Controls.Add((New-Label 'Identify users using column:' 12 52 200))
    $script:cmbKeyCol = New-Combo 215 48 300
    foreach ($h in $Headers) { [void]$script:cmbKeyCol.Items.Add($h) }
    $top.Controls.Add($script:cmbKeyCol)

    $top.Controls.Add((New-Label 'matched against:' 530 52 110))
    $script:cmbKeyAttr = New-Combo 645 48 260
    $top.Controls.Add($script:cmbKeyAttr)

    $top.Controls.Add((New-Label 'Example user (for preview):' 12 88 200))
    $script:cmbSample = New-Combo 215 84 300
    $top.Controls.Add($script:cmbSample)

    $script:chkDry = New-Object System.Windows.Forms.CheckBox
    $script:chkDry.Text = 'Dry run - preview only, make no changes (recommended first)'
    $script:chkDry.Location = New-Object System.Drawing.Point(12, 122)
    $script:chkDry.Size = New-Object System.Drawing.Size(520, 22)
    $script:chkDry.Checked = $true
    $top.Controls.Add($script:chkDry)

    $hint = New-Label 'For each CSV column choose the attribute it should update, or leave it as skipped. Blank cells never change anything; [CLEAR] removes a value.' 12 150 900
    $hint.ForeColor = [System.Drawing.Color]::DimGray
    $top.Controls.Add($hint)

    # ---- grid ----
    $script:grid = New-Object System.Windows.Forms.DataGridView
    $script:grid.Dock = 'Fill'
    $script:grid.AllowUserToAddRows = $false
    $script:grid.AllowUserToDeleteRows = $false
    $script:grid.RowHeadersVisible = $false
    $script:grid.AutoSizeColumnsMode = 'Fill'
    $script:grid.SelectionMode = 'CellSelect'
    $script:grid.EditMode = 'EditOnEnter'

    $cCsv = New-Object System.Windows.Forms.DataGridViewTextBoxColumn
    $cCsv.Name = 'Csv'; $cCsv.HeaderText = 'CSV column'; $cCsv.ReadOnly = $true; $cCsv.FillWeight = 30
    $cSample = New-Object System.Windows.Forms.DataGridViewTextBoxColumn
    $cSample.Name = 'Sample'; $cSample.HeaderText = 'Example value (selected user)'; $cSample.ReadOnly = $true; $cSample.FillWeight = 30
    $cMap = New-Object System.Windows.Forms.DataGridViewComboBoxColumn
    $cMap.Name = 'Maps'; $cMap.HeaderText = 'Update this attribute'; $cMap.FillWeight = 40
    $cMap.FlatStyle = 'Standard'
    [void]$script:grid.Columns.Add($cCsv)
    [void]$script:grid.Columns.Add($cSample)
    [void]$script:grid.Columns.Add($cMap)
    $script:grid.add_DataError({ param($s, $e) $e.ThrowException = $false })

    foreach ($h in $Headers) { [void]$script:grid.Rows.Add($h, '', $null) }

    # ---- bottom panel ----
    $bottom = New-Object System.Windows.Forms.Panel
    $bottom.Dock = 'Bottom'; $bottom.Height = 52

    function New-Button($text, $x, $w) {
        $b = New-Object System.Windows.Forms.Button
        $b.Text = $text; $b.Location = New-Object System.Drawing.Point($x, 10)
        $b.Size = New-Object System.Drawing.Size($w, 32); $b
    }
    $btnAuto = New-Button 'Auto-match' 12 100
    $btnLoad = New-Button 'Load mapping...' 120 120
    $btnSave = New-Button 'Save mapping...' 248 120
    $btnOk = New-Button 'Continue' 700 110
    $btnCancel = New-Button 'Cancel' 818 100
    $btnOk.Text = 'Continue  >'
    $btnOk.Font = New-Object System.Drawing.Font($btnOk.Font, [System.Drawing.FontStyle]::Bold)
    foreach ($b in @($btnAuto, $btnLoad, $btnSave, $btnOk, $btnCancel)) { $bottom.Controls.Add($b) }

    # Keep Continue / Cancel pinned to the bottom-right whatever the window size
    $placeButtons = {
        $btnCancel.Left = $bottom.ClientSize.Width - $btnCancel.Width - 16
        $btnOk.Left = $btnCancel.Left - $btnOk.Width - 10
    }
    $bottom.add_Resize($placeButtons)
    $form.add_Shown($placeButtons)
    & $placeButtons

    $form.Controls.Add($script:grid)
    $form.Controls.Add($top)
    $form.Controls.Add($bottom)
    $form.AcceptButton = $null
    $form.CancelButton = $btnCancel

    # ---- initial values ----
    $script:uiRows = @($Rows)
    $startDir = if ($State.Directory) { $State.Directory } else { $script:dirIds[0] }
    $script:cmbDir.SelectedIndex = [Math]::Max([array]::IndexOf($script:dirIds, $startDir), 0)
    Set-GridChoices
    if ($State.KeyColumn -and $Headers -contains $State.KeyColumn) { $script:cmbKeyCol.SelectedItem = $State.KeyColumn }
    elseif ($Headers.Count -gt 0) { $script:cmbKeyCol.SelectedIndex = 0 }
    Set-KeyChoices $State.KeyId
    Set-GridMap $State.Map $startDir
    $script:chkDry.Checked = [bool]$State.DryRun
    Update-SampleChoices
    Update-SampleValues    # handlers aren't attached yet, so fill the example values explicitly

    # ---- events (attached after the initial fill so they do not fire early) ----
    $script:cmbKeyCol.add_SelectedIndexChanged({ Update-SampleChoices })
    $script:cmbSample.add_SelectedIndexChanged({ Update-SampleValues })

    $script:cmbDir.add_SelectedIndexChanged({
        $oldKey = (Get-UiState).KeyId
        Set-GridChoices
        Set-KeyChoices $oldKey
    })

    $btnAuto.add_Click({
        $dir = Get-UiDirectory
        $hdrs = @($script:cmbKeyCol.Items | ForEach-Object { [string]$_ })
        $k = Get-SuggestedKey $hdrs $dir
        if ($k) { $script:cmbKeyCol.SelectedItem = $k.Column; Set-KeyChoices $k.KeyId }
        Set-GridMap (Get-SuggestedMapping $hdrs $dir ([string]$script:cmbKeyCol.SelectedItem)) $dir
    })

    $btnLoad.add_Click({
        $dlg = New-Object System.Windows.Forms.OpenFileDialog
        $dlg.Filter = 'Mapping files (*.json)|*.json|All files (*.*)|*.*'
        if ($dlg.ShowDialog() -ne 'OK') { return }
        try {
            $s = Read-MappingFile $dlg.FileName
            $script:cmbDir.SelectedIndex = [Math]::Max([array]::IndexOf($script:dirIds, $s.Directory), 0)
            if ($script:cmbKeyCol.Items -contains $s.KeyColumn) { $script:cmbKeyCol.SelectedItem = $s.KeyColumn }
            Set-KeyChoices $s.KeyId
            Set-GridMap $s.Map (Get-UiDirectory)
        }
        catch { [void][System.Windows.Forms.MessageBox]::Show("Could not load mapping: $($_.Exception.Message)") }
    })

    $btnSave.add_Click({
        $dlg = New-Object System.Windows.Forms.SaveFileDialog
        $dlg.Filter = 'Mapping files (*.json)|*.json'
        $dlg.FileName = 'attribute-mapping.json'
        if ($dlg.ShowDialog() -eq 'OK') { Save-MappingFile $dlg.FileName (Get-UiState) }
    })

    $btnOk.add_Click({
        $s = Get-UiState
        $err = Test-MappingState $s $script:uiHeaders
        if ($err) { [void][System.Windows.Forms.MessageBox]::Show($err, 'Check the mapping'); return }
        $script:uiResult = $s
        $form.DialogResult = [System.Windows.Forms.DialogResult]::OK
        $form.Close()
    })

    $script:uiHeaders = $Headers
    $script:uiResult = $null
    [void]$form.ShowDialog()
    $script:uiResult
}

# =============================================================================
# Console fallback (no GUI)
# =============================================================================
function Read-MappingConsole {
    param($Headers, $State)

    $dir = $State.Directory
    if (-not $dir) {
        Write-Host "`n1) $($script:dirLabels['EntraID'])`n2) $($script:dirLabels['ActiveDirectory'])"
        $dir = if ((Read-Host 'Directory [1]') -eq '2') { 'ActiveDirectory' } else { 'EntraID' }
    }

    Write-Host "`nCSV columns:"
    for ($i = 0; $i -lt $Headers.Count; $i++) { Write-Host ("  {0,2}) {1}" -f ($i + 1), $Headers[$i]) }
    $sk = Get-SuggestedKey $Headers $dir
    $defIdx = if ($sk) { $Headers.IndexOf($sk.Column) + 1 } else { 1 }
    $n = Read-Host "Which column identifies each user? [$defIdx]"
    if (-not $n) { $n = $defIdx }
    $keyCol = $Headers[[int]$n - 1]

    $keyDefs = @(Get-KeyDefs $dir)
    for ($i = 0; $i -lt $keyDefs.Count; $i++) { Write-Host ("  {0}) {1}" -f ($i + 1), $keyDefs[$i].Label) }
    $defKey = 1
    if ($sk) { $defKey = [array]::IndexOf(@($keyDefs | ForEach-Object { $_.Id }), $sk.KeyId) + 1 }
    $kn = Read-Host "Match '$keyCol' against which attribute? [$defKey]"
    if (-not $kn) { $kn = $defKey }
    $keyId = $keyDefs[[int]$kn - 1].Id

    $fields = @(Get-Fields $dir)
    Write-Host "`nAttributes:"
    for ($i = 0; $i -lt $fields.Count; $i++) { Write-Host ("  {0,2}) {1}" -f ($i + 1), $fields[$i].Label) }
    $suggest = Get-SuggestedMapping $Headers $dir $keyCol
    $map = @{}
    Write-Host "`nFor each column enter an attribute number, 0 to skip, or press Enter to accept the suggestion."
    foreach ($h in $Headers) {
        $sugId = $suggest[$h]
        $sugIdx = 0
        if ($sugId) { $sugIdx = [array]::IndexOf(@($fields | ForEach-Object { $_.Id }), $sugId) + 1 }
        $ans = Read-Host ("'{0}' -> [{1}]" -f $h, $(if ($sugIdx) { "$sugIdx $($fields[$sugIdx - 1].Label)" } else { '0 skip' }))
        if ($ans -eq '') { $ans = $sugIdx }
        if ([int]$ans -gt 0) { $map[$h] = $fields[[int]$ans - 1].Id }
    }
    $dry = (Read-Host 'Dry run only? [Y/n]') -notmatch '^(n|no)$'
    @{ Directory = $dir; KeyColumn = $keyCol; KeyId = $keyId; Map = $map; DryRun = $dry }
}

# =============================================================================
# Main
# =============================================================================
$rows = @(Import-Csv -LiteralPath $CsvPath)
if ($rows.Count -eq 0) { throw 'CSV is empty.' }
$headers = @($rows[0].PSObject.Properties.Name)

# Starting state: mapping file (if it exists) or auto-suggestions
$state = $null
if ($MappingFile -and (Test-Path -LiteralPath $MappingFile)) { $state = Read-MappingFile $MappingFile }
if ($NoPrompt -and -not $state) { throw '-NoPrompt needs an existing -MappingFile.' }

if (-not $state) {
    $dir = if ($Directory) { $Directory } else { 'EntraID' }
    $sk = Get-SuggestedKey $headers $dir
    $keyCol = if ($sk) { $sk.Column } else { $null }
    $state = @{
        Directory = if ($Directory) { $Directory } else { $null }
        KeyColumn = $keyCol
        KeyId     = if ($sk) { $sk.KeyId } else { $null }
        Map       = Get-SuggestedMapping $headers $dir $keyCol
        DryRun    = $true
    }
}
if ($Directory) { $state.Directory = $Directory }
if ($WhatIf) { $state.DryRun = $true }

if (-not $NoPrompt) {
    $useGui = (-not $NoGui) -and ($PSVersionTable.PSEdition -eq 'Desktop' -or $IsWindows)
    if ($useGui) {
        $script:uiResult = $null
        $null = Show-MappingForm -Headers $headers -Rows $rows -State $state
        if (-not $script:uiResult) {
            Write-Host 'You closed the form without continuing - nothing was changed.' -ForegroundColor Yellow
            return
        }
        $state = $script:uiResult
    }
    else {
        $state = Read-MappingConsole -Headers $headers -State $state
    }
    if ($MappingFile) { Save-MappingFile $MappingFile $state; Write-Host "Mapping saved to $MappingFile" }
}
if ($WhatIf) { $state.DryRun = $true }

$problem = Test-MappingState $state $headers
if ($problem) { throw $problem }

# Results location (same logic as AddInChecks.ps1):
# <user profile>\Downloads\Exclaimer-ddMMyyyy-HHmmss, falling back to C:\Temp\Exclaimer-ddMMyyyy-HHmmss.
# Skipped when -LogPath is given.
if (-not $LogPath) {
    $downloadsPath = [System.IO.Path]::Combine([Environment]::GetFolderPath('UserProfile'), 'Downloads')
    $outputFolderName = "Exclaimer-$(Get-Date -Format 'ddMMyyyy-HHmmss')"
    $outputFolder = Join-Path $downloadsPath $outputFolderName

    $outputReady = $false
    if (Test-Path -Path $downloadsPath) {
        try {
            if (-not (Test-Path -Path $outputFolder)) {
                New-Item -Path $outputFolder -ItemType Directory -Force -ErrorAction Stop | Out-Null
            }
            $writeTest = Join-Path $outputFolder ".write_test_$([guid]::NewGuid().ToString('N'))"
            New-Item -Path $writeTest -ItemType File -Force -ErrorAction Stop | Out-Null
            Remove-Item -Path $writeTest -Force -ErrorAction SilentlyContinue
            $outputReady = $true
        }
        catch {
            Write-Host "Unable to write to '$outputFolder'. Falling back to C:\Temp\$outputFolderName." -ForegroundColor Yellow
        }
    }
    if (-not $outputReady) {
        $outputFolder = Join-Path 'C:\Temp' $outputFolderName
        if (-not (Test-Path -Path $outputFolder)) {
            New-Item -Path $outputFolder -ItemType Directory -Force | Out-Null
        }
    }
    $LogPath = Join-Path $outputFolder "UserUpdate-Results-$(Get-Date -Format 'yyyyMMdd-HHmmss').csv"
}

$dir = $state.Directory
$dryRun = [bool]$state.DryRun
$fieldById = @{}
Get-Fields $dir | ForEach-Object { $fieldById[$_.Id] = $_ }

# Show the plan and confirm before a live run
Write-Host "`nDirectory : $($script:dirLabels[$dir])"
Write-Host "Match on  : CSV column '$($state.KeyColumn)' = $($state.KeyId)"
Write-Host "Mode      : $(if ($dryRun) { 'DRY RUN (no changes)' } else { 'LIVE - changes will be written' })"
Write-Host "Logs      : $(Split-Path -Parent $LogPath)"
$state.Map.GetEnumerator() | Sort-Object Name | ForEach-Object {
    $note = if ($_.Name -eq $state.KeyColumn -and $_.Value -eq $state.KeyId) { '  (used to find the user - not changed)' } else { '' }
    Write-Host ("  {0,-28} -> {1}{2}" -f $_.Name, $fieldById[$_.Value].Label, $note)
}
if (-not $dryRun -and -not $NoPrompt) {
    $ans = Read-Host "`nType YES to update $($rows.Count) row(s)"
    if ($ans -cne 'YES') { Write-Host 'You did not type YES - nothing was changed.' -ForegroundColor Yellow; return }
}

# Connect
if ($dir -eq 'ActiveDirectory') {
    if (-not (Get-Module -ListAvailable -Name ActiveDirectory)) {
        throw 'ActiveDirectory module not found. Install RSAT: Active Directory Domain Services tools.'
    }
    Import-Module ActiveDirectory
}
else {
    if (-not (Get-Module -ListAvailable -Name Microsoft.Graph.Users)) {
        throw 'Microsoft.Graph.Users not found. Install with: Install-Module Microsoft.Graph -Scope CurrentUser'
    }
    Import-Module Microsoft.Graph.Users
    if (-not (Get-MgContext)) { Connect-MgGraph -Scopes 'User.ReadWrite.All' -NoWelcome }
}

# Process
$results = New-Object System.Collections.Generic.List[object]
$changeLog = New-Object System.Collections.Generic.List[object]
$readProps = Get-ReadProperties $dir @($state.Map.Values | ForEach-Object { $fieldById[$_] })
$i = 0
foreach ($row in $rows) {
    $i++
    $key = "$($row.PSObject.Properties[$state.KeyColumn].Value)".Trim()
    $status = 'Updated'
    $detail = ''
    $script:lastChanges = @()
    $script:noChange = $false
    try {
        if ($key -eq '') { throw "Blank value in '$($state.KeyColumn)'." }
        Write-Progress -Activity 'Updating users' -Status $key -PercentComplete (($i / $rows.Count) * 100)

        $items = @()
        foreach ($h in $headers) {   # CSV column order, so the report reads in a predictable order
            if (-not $state.Map.ContainsKey($h)) { continue }
            # The identifying column is never rewritten with its own value
            if ($h -eq $state.KeyColumn -and $state.Map[$h] -eq $state.KeyId) { continue }
            $val = "$($row.PSObject.Properties[$h].Value)".Trim()
            if ($val -eq '') { continue }
            $items += @{ Field = $fieldById[$state.Map[$h]]; Value = $val; Column = $h }
        }

        if ($items.Count -eq 0) {
            $status = 'Skipped'; $detail = 'No values to update.'
        }
        else {
            $user = Find-DirUser $dir $state.KeyId $key $readProps
            $detail = Update-DirUser -Dir $dir -User $user -KeyId $state.KeyId -Items $items -DryRun $dryRun
            if ($dryRun) { $status = 'DryRun' }
            elseif (-not $script:noChange) {
                # Read the user back and confirm each value that was written
                Start-Sleep -Seconds 3
                $after = Find-DirUser $dir $state.KeyId $key $readProps
                $bad = 0
                foreach ($c in $script:lastChanges) {
                    if ($c.Changed -ne 'Yes') { continue }
                    $isMgr = ($c.Field.AD -eq '@Manager') -or ($c.Field.Entra -eq '@Manager')
                    if ($isMgr -and ($dir -eq 'ActiveDirectory' -or $state.KeyId -ne 'Mail')) { $c.Verified = 'n/a'; continue }
                    $now = Get-CurrentValue $dir $after $c.Field
                    if (Test-SameValue $now $c.NewValue $c.Field) { $c.Verified = 'Yes' } else { $c.Verified = 'No'; $bad++ }
                }
                if ($bad -gt 0) { $status = 'Unverified'; $detail += " | $bad value(s) did not read back as written" }
            }
            if ($script:noChange) { $status = 'NoChange' }
        }
    }
    catch {
        $status = 'Failed'
        $detail = $_.Exception.Message
        if ($_.ErrorDetails -and $_.ErrorDetails.Message) { $detail += ' | ' + $_.ErrorDetails.Message }
        $where = (@($_.ScriptStackTrace -split "`n" | Select-Object -First 3) -join ' < ')
        if ($where) { $detail += " | at $where" }
        Write-Warning "$key : $detail"
    }
    $results.Add([pscustomobject]@{ Row = $i; Key = $key; Status = $status; Detail = $detail })
    foreach ($c in $script:lastChanges) {
        $changeLog.Add([pscustomobject]@{
            Row = $i; Key = $key; Status = $status
            CsvColumn = $c.CsvColumn; Attribute = $c.Attribute; TechnicalName = $c.TechnicalName
            OldValue = $c.OldValue; NewValue = $c.NewValue; Changed = $c.Changed; Verified = $c.Verified
            Error = $(if ($status -eq 'Failed') { $detail } else { '' })
        })
    }
}
Write-Progress -Activity 'Updating users' -Completed

# Report
$results | Export-Csv -Path $LogPath -NoTypeInformation -Encoding UTF8
$ChangeLogPath = ($LogPath -replace '\.csv$', '') + '-Changes.csv'
if ($changeLog.Count -gt 0) { $changeLog | Export-Csv -Path $ChangeLogPath -NoTypeInformation -Encoding UTF8 }
Write-Host ''
$results | Group-Object Status | ForEach-Object { Write-Host ('{0,-8} {1}' -f $_.Name, $_.Count) }
Write-Host "Log written to: $LogPath" -ForegroundColor Yellow
if ($changeLog.Count -gt 0) { Write-Host "Change detail written to: $ChangeLogPath" -ForegroundColor Cyan }
