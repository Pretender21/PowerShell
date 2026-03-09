Clear-Host
$TenantID = '???'
$Cert_Thumbprint = '86d252cb155b329a3aa66071ae6833cbbfdcb55c'
$AppID = '??'
try
{
    Write-Host "Getting Certificate..." -nonewline -ForegroundColor DarkGray
    $Cert = Get-ChildItem 'Cert:\CurrentUser\My' | Where-Object{$_.Thumbprint -eq $Cert_Thumbprint}
    Write-Host "OK" -ForegroundColor Green
}
catch
{
    Write-Host "ERROR" -ForegroundColor Red
}
#Import-Module Microsoft.Graph.Beta
#Update-Module Microsoft.Graph.Beta
try
{
    Write-Host "Connecting Graph..." -ForegroundColor DarkGray -NoNewline
    Connect-MgGraph -TenantId $TenantID -ClientId $AppID -Certificate $Cert -NoWelcome
    Write-Host "OK" -ForegroundColor Green
}
catch 
{
    Write-Host "ERROR" -ForegroundColor Red
}

#$CA_Policy = Get-MgIdentityConditionalAccessPolicy -Filter "Id eq '90e2e767-afb4-42d4-a1b5-cb1fd2c6e4a7'"
try
{
    Write-Host "Getting Policies Info..." -ForegroundColor DarkGray -NoNewline
    $CA_Policies = Get-MgBetaIdentityConditionalAccessPolicy -all
    Write-Host "OK" -ForegroundColor Green
    Write-Host "Getting Apps Info..." -ForegroundColor DarkGray -NoNewline
    $AllApps = Get-MgBetaServicePrincipal -All -Property Id, AppId, DisplayName
    Write-Host "OK" -ForegroundColor Green
    Write-Host "Getting Authentication Context..." -ForegroundColor DarkGray -NoNewline
    $AuthenticationContext = Get-MgBetaIdentityConditionalAccessAuthenticationContextClassReference -All
    $ContextPerAction = (Invoke-MgGraphRequest -Uri 'https://graph.microsoft.com/beta/roleManagement/directory/resourceNamespaces/microsoft.directory/resourceActions?$filter=isAuthenticationContextSettable eq true&$select=name,authenticationContextId').value | Where-Object {$_.authenticationContextId}
    Write-Host "OK" -ForegroundColor Green
}
catch
{
    Write-Host "ERROR" -ForegroundColor Red
}

#$CA_Policies | where-object {$_.DisplayName -eq "[TEST] New settings for session controls"}
#Get-MgServicePrincipal -Filter "id eq '9a2db875-0591-4c58-84f3-5aa262f2e427'"
#Variable
$date = $(Get-Date -Format "MM_dd_yyyy")
$AD_UsersGroups = @()
$Apps = @()
$FileOutputName = "C:\Users\adminzk\Desktop\CA Policies\CA_Policies_" + $date  + ".csv"

$CA_Export = [PSCustomObject]@()

$all = $CA_Policies.Count
$i = 0
foreach ($CA_Policy in $CA_Policies)
{
    $progress = [math]::Round($i++/$all*100,0)
    $str = "" + $progress + "%"
    Write-Host "`rParsing Polices... " -ForegroundColor DarkGray -NoNewline
    Write-Host $str -NoNewline -ForegroundColor Yellow
    #$CA_Policy = $CA_Policies[46]
    #USERS/GROUPS/ROLES
    $UserGroup_Inc = $null
    $UserGroup_Inc = $CA_Policy.Conditions.Users.IncludeUsers | Where-Object {$_ -ne "None"}
    $UserGroup_Inc += $CA_Policy.Conditions.Users.IncludeGroups
    $UserGroup_Inc += $CA_Policy.Conditions.Users.IncludeRoles
    $UserGroup_Inc = $UserGroup_Inc | Where-Object {$_ -ne ""}
    $UserGroup_Exc = $null
    $UserGroup_Exc = $CA_Policy.Conditions.Users.ExcludeUsers
    $UserGroup_Exc += $CA_Policy.Conditions.Users.ExcludeGroups
    $UserGroup_Exc += $CA_Policy.Conditions.Users.ExcludeRoles
    $UserGroup_Exc = $UserGroup_Exc | Where-Object {$_ -ne ""}
    $AD_UsersGroups += $UserGroup_Exc
    $AD_UsersGroups += $UserGroup_Inc
    if($CA_Policy.Conditions.Users.IncludeGuestsOrExternalUsers.GuestOrExternalUserTypes){$UserGroup_Inc += $CA_Policy.Conditions.Users.IncludeGuestsOrExternalUsers.GuestOrExternalUserTypes.Split(",",[System.StringSplitOptions]::RemoveEmptyEntries)}
    if($CA_Policy.Conditions.Users.ExcludeGuestsOrExternalUsers.GuestOrExternalUserTypes){$UserGroup_Exc += $CA_Policy.Conditions.Users.ExcludeGuestsOrExternalUsers.GuestOrExternalUserTypes.Split(",",[System.StringSplitOptions]::RemoveEmptyEntries)}
    if($CA_Policy.Conditions.ClientApplications.IncludeServicePrincipals)
    {
        #$UserGroup_Inc += "`r`n"
        $UserGroup_Inc += $CA_Policy.Conditions.ClientApplications.IncludeServicePrincipals.Split(",",[System.StringSplitOptions]::RemoveEmptyEntries)
    }
    if($CA_Policy.Conditions.ClientApplications.ExcludeServicePrincipals)
    {
        #$UserGroup_Exc += "`r`n"
        $UserGroup_Exc += $CA_Policy.Conditions.ClientApplications.ExcludeServicePrincipals.Split(",",[System.StringSplitOptions]::RemoveEmptyEntries)
    }

    
    #$CA_Policy.Conditions.ClientApplications | FL -Property *
    #APPS 

    $Apps += $CA_Policy.Conditions.Applications.IncludeApplications
    $Apps += $CA_Policy.Conditions.Applications.ExcludeApplications
    $SPNs += $CA_Policy.Conditions.ClientApplications.IncludeServicePrincipals
    $SPNs += $CA_Policy.Conditions.ClientApplications.ExcludeServicePrincipals
    
    #LOCATIONS
    $Location_Inc = $Null
    $Location_Exc = $Null 
    $Location_Inc = $CA_Policy.Conditions.Locations.includelocations
    $Location_Exc = $CA_Policy.Conditions.Locations.Excludelocations

    #DEVICES
    $Device_Inc = $null
    $Device_Exc = $null
    $Device_Inc = $CA_Policy.Conditions.Devices.IncludeDevices
    $Device_Exc = $CA_Policy.Conditions.Devices.ExcludeDevices
    $Device_Filters = $null
    #$Device_Filters = $CA_Policy.Conditions.Devices.DeviceFilter.Rule
    try
    {
        if($CA_Policy.Conditions.Devices.DeviceFilter.Rule)
        {
            $Device_Filters = $("[" + $CA_Policy.Conditions.Devices.DeviceFilter.Mode + "]" + $($CA_Policy.Conditions.Devices.DeviceFilter.Rule).tostring())
        }
    }
    catch
    {
        write-host "74" -ForegroundColor Red;break script
    }


    #PLATFORMS
    $Platform_Inc = $Null
    $Platform_Exc = $Null 
    $Platform_Inc = $CA_Policy.Conditions.Platforms.IncludePlatforms
    $Platform_Exc = $CA_Policy.Conditions.Platforms.ExcludePlatforms

    
    #Get-MgPolicyAuthenticationFlowPolicy | FL -Property *
    #$CA_Policy.Conditions.authenticationFlows| FL -Property *
    #SESSION RESTRICTIONS
    [array]$Session_Restrictions = $null
    $Session_Restrictions += $("SignInFrequency: " + $(if($CA_Policy.SessionControls.SignInFrequency.IsEnabled){"$($CA_Policy.SessionControls.SignInFrequency.Value) $($CA_Policy.SessionControls.SignInFrequency.Type) [" + $($CA_Policy.SessionControls.SignInFrequency.AuthenticationType) + "]"}else{"Disabled"}))
    $Session_Restrictions += $("PersistentBrowser " +$(If($CA_Policy.SessionControls.PersistentBrowser.IsEnabled){"[Enabled]: "}else{": Disabled"})), $CA_Policy.SessionControls.PersistentBrowser.Mode  -join " "
    $Session_Restrictions += $("Disable resilience defaults: " + $(If($CA_Policy.SessionControls.DisableResilienceDefaults){"Enabled"}else{"Disabled"})) 
    $Session_Restrictions += $("Use app enforced restrictions: " + $(If($CA_Policy.SessionControls.ApplicationEnforcedRestrictions -eq ""){"Enabled"}else{"Disabled"}))
    $Session_Restrictions += $("Continuous access evaluation: " + $(If($CA_Policy.SessionControls.ContinuousAccessEvaluation.Mode -eq "strictLocation"){"Strict location"}else{"Disabled"}))
    $Session_Restrictions += $("Use Conditional Access App Control: " + $(If($CA_Policy.SessionControls.CloudAppSecurity.IsEnabled){
        $state = $CA_Policy.SessionControls.CloudAppSecurity.CloudAppSecurityType
        if ($state -eq "mcasConfigured"){"Use custom policy..."}
        elseif($state -eq "monitorOnly"){"Monitor only"}
        elseif($state -eq "blockDownloads"){"Block downloads"}
        else{$state}
    }else{"Disabled"}))

    
    if($CA_Policy.SessionControls.AdditionalProperties)
    {
        foreach($CASessionAddProperty in $CA_Policy.SessionControls.AdditionalProperties.GetEnumerator())
        {
            if(($CASessionAddProperty.Key -eq "secureSignInSession") -and ($CASessionAddProperty.Value.Values[0])){$Session_Restrictions += "Require token protection for sign-in sessions: Enabled"}else{{$Session_Restrictions += "Require token protection for sign-in sessions: Disabled"}}       
        }
    }else{"None"}
    #$CA_Policy.DisplayName
    $AuthContextPerRule = $null
    if($CA_Policy.Conditions.Applications.IncludeAuthenticationContextClassReferences)
    {
        $AuthContextPerRule = ($($AuthenticationContext | Where-Object{$_.Id -eq $($CA_Policy.Conditions.Applications.IncludeAuthenticationContextClassReferences)}).DisplayName + ":`r`n")
        $AuthContextPerRule += ($($ContextPerAction | Where-Object{$_.authenticationContextId -eq $($CA_Policy.Conditions.Applications.IncludeAuthenticationContextClassReferences)}).Name -join "`r`n")
    }

    $CA_Export += New-Object PSObject -Property([ordered] @{ 
        Name                            = $CA_Policy.DisplayName;
        Status                          = $CA_Policy.State;
        
        Grant                           = $($CA_Policy.GrantControls.BuiltInControls + $CA_Policy.GrantControls.CustomAuthenticationFactors) -join " $($CA_Policy.GrantControls.Operator) ";
        CustomControls                  = ($CA_Policy.GrantControls.CustomAuthenticationFactors -join "`r`n");
        'Authentication Strength MFA'   = $CA_Policy.GrantControls.AuthenticationStrength.DisplayName;
        'Session Restrictions'          = ($Session_Restrictions -join "`r`n");
        
        CloudAppSecurity                = $CA_Policy.SessionControls.CloudAppSecurity.IsEnabled
        ContinuousAccessEvaluation      = $CA_Policy.SessionControls.ContinuousAccessEvaluation.Mode        
        
        TermsOfUse                      = ($CA_Policy.GrantControls.TermsOfUse -join "`r`n");

        DateModified                    = $CA_Policy.ModifiedDateTime;
        UsersInclude                    = ($UserGroup_Inc -join "`r`n");
        UsersExclude                    = ($UserGroup_Exc -join "`r`n");
        ApplicationsIncluded            = ($CA_Policy.Conditions.Applications.IncludeApplications -join "`r`n");
        ApplicationsExcluded            = ($CA_Policy.Conditions.Applications.ExcludeApplications -join "`r`n");
        AuthenticationContext           = $AuthContextPerRule
        
        userActions                     = ($CA_Policy.Conditions.Applications.IncludeUserActions -join "`r`n");
        UserRisk                        = ($CA_Policy.Conditions.UserRiskLevels -join "`r`n");
        SignInRisk                      = ($CA_Policy.Conditions.SignInRiskLevels -join "`r`n");
        PlatformsInclude                = ($Platform_Inc -join "`r`n");
        PlatformsExclude                = ($Platform_Exc -join "`r`n");
        LocationsIncluded               = ($Location_Inc -join "`r`n");
        LocationsExcluded               = ($Location_Exc -join "`r`n");
        ClientApps                      = ($CA_Policy.Conditions.ClientAppTypes -join "`r`n");
        DevicesIncluded                 = ($Device_Inc -join "`r`n");
        DevicesExcluded                 = ($Device_Exc -join "`r`n");
        DeviceFilters                   = ($Device_Filters -join "`r`n");    
    })
}
Write-Host "`rParsing Polices... " -ForegroundColor DarkGray -NoNewline
Write-Host "100%" -ForegroundColor Green

$json = $CA_Export | ConvertTo-Json -Depth 4

#USERS SID to NAme
Write-Host "`rID to Names for Users... " -ForegroundColor DarkGray -NoNewline
try
{
    $CustomDef = @("All", "GuestsOrExternalUsers","None")
    $Types = @("user","group")
    $AD_Names = @{}
    $AD_Search = $AD_UsersGroups | Where-Object {!($_ -in $CustomDef)} | Get-Unique

    if($AD_Search.count -lt 1000)
    {
        $AD_Names = Get-MgDirectoryObjectById -ids $AD_Search -type $Types | ForEach-Object {$json = $json -replace "$($_.Id)", "$($_.AdditionalProperties.displayName)"}
    }else #workaround for more than 1000 identifiers
    {
        for($1k = 0; $1k -lt [math]::ceiling($AD_Search.count / 1000);)
        {
            $limit = $($1k*1000+999)
            if($limit -gt $($AD_Search.count-1)){$limit = $($AD_Search.count-1)}
            [Array]$AD_Names_Split = $null
            for($cnt = $($1k*1000); $cnt -le $limit;)
            {
                $AD_Names_Split += $AD_Search[$cnt]
                $cnt++
            }
            $AD_Names_Split = $AD_Names_Split | Get-Unique
            Get-MgDirectoryObjectById -ids $AD_Names_Split -type $Types | ForEach-Object {$json = $json -replace "$($_.Id)", "$($_.AdditionalProperties.displayName)"}
            $1k++
            Write-host "." -ForegroundColor red -NoNewline
        }
    }
    $CustomDef = $null
    Write-Host "100%" -ForegroundColor Green
}
catch 
{
    Write-Host "ERROR" -ForegroundColor Red
}

#APPS GUID to Names
try
{
    $i = 0
    $Apps = $Apps | Sort-Object | Get-Unique
    $Scope = $null
    $Scope = $AllApps | Where-Object { $_.AppId -in $Apps }
    $all = $Scope.count
    $Scope | ForEach-Object {
        $json = $json -replace "$($_.AppId)", "$($_.DisplayName)"
        $progress = [math]::Round($i++/$all*100,0)
        $str = "" + $progress + "%"
        Write-Host "`rIDs to Names for Apps... " -ForegroundColor DarkGray -NoNewline
        Write-Host $str -NoNewline -ForegroundColor Yellow
    }
    Write-Host "`rIDs to Names for Apps... " -ForegroundColor DarkGray -NoNewline
    Write-Host '100%' -ForegroundColor Green
}
catch 
{
    Write-Host "`rIDs to Names for Apps... " -ForegroundColor DarkGray -NoNewline
    Write-Host 'ERROR' -ForegroundColor Red
}
#SPN ID to Names
try{
    $i = 0
    $SPNs = $SPNs | Sort-Object | Get-Unique
    $Scope = $null
    $Scope = $AllApps | Where-Object { $_.Id -in $SPNs}
    $all = $Scope.count
    $Scope | ForEach-Object {
        $json = $json -replace "$($_.Id)", "$($_.DisplayName)"
        $progress = [math]::Round($i++/$all*100,0)
        $str = "" + $progress + "%"
        Write-Host "`rIDs to Names for SPNs... " -ForegroundColor DarkGray -NoNewline
        Write-Host $str -NoNewline -ForegroundColor Yellow    
    }
    Write-Host "`rIDs to Names for SPNs... " -ForegroundColor DarkGray -NoNewline
    Write-Host '100%' -ForegroundColor Green
}
catch 
{
    Write-Host "`rIDs to Names for SPNs... " -ForegroundColor DarkGray -NoNewline
    Write-Host 'ERROR' -ForegroundColor Red
}
#NAMED LOCATIONS GUID to Names
try
{
    $i = 0
    $SPNs = $SPNs | Sort-Object | Get-Unique
    $Scope = $null
    $Scope = Get-MgIdentityConditionalAccessNamedLocation
    $all = $Scope.count
    $Scope | ForEach-Object {
        $json = $json -replace "$($_.Id)", "$($_.DisplayName)"
        $progress = [math]::Round($i++/$all*100,0)
        $str = "" + $progress + "%"
        Write-Host "`rIDs to Names for Named Locations... " -ForegroundColor DarkGray -NoNewline
        Write-Host $str -NoNewline -ForegroundColor Yellow     
    }
    Write-Host "`rIDs to Names for Named Locations... " -ForegroundColor DarkGray -NoNewline
    Write-Host '100%' -ForegroundColor Green
}
catch
{
    Write-Host "`rIDs to Names for Named Locations... " -ForegroundColor DarkGray -NoNewline
    Write-Host 'ERROR' -ForegroundColor Red
}
#AGREEMENT
Get-MgAgreement | ForEach-Object {$json = $json -replace "$($_.Id)", "$($_.DisplayName)"}
#ROLES GIUD to Names
try
{
    $i = 0
    $SPNs = $SPNs | Sort-Object | Get-Unique
    $Scope = $null
    $Scope = Get-MgDirectoryRoleTemplate
    $all = $Scope.count
    $Scope | ForEach-Object {
        $json = $json -replace "$($_.Id)", "$($_.DisplayName)"
        $progress = [math]::Round($i++/$all*100,0)
        $str = "" + $progress + "%"
        Write-Host "`rIDs to Names for Azure Roles... " -ForegroundColor DarkGray -NoNewline
        Write-Host $str -NoNewline -ForegroundColor Yellow     
    }
    Write-Host "`rIDs to Names for Azure Roles... "  -ForegroundColor DarkGray -NoNewline
    Write-Host '100%' -ForegroundColor Green
}
catch
{
    Write-Host "`rIDs to Names for Azure Roles... "  -ForegroundColor DarkGray -NoNewline
    Write-Host 'ERROR' -ForegroundColor Red
}
try
{
    Write-Host "Converting structure..."  -ForegroundColor DarkGray -NoNewline
    $CA_Export = $json | ConvertFrom-Json
    Write-Host 'OK' -ForegroundColor Green
    Write-Host "Exporting to CVS ["   -ForegroundColor DarkGray -NoNewline
    Write-Host $FileOutputName   -ForegroundColor White -NoNewline
    Write-Host "]..."  -ForegroundColor DarkGray -NoNewline
    $CA_Export | ConvertTo-Csv | Out-File $FileOutputName
    Write-Host 'OK' -ForegroundColor Green
}
catch
{
    Write-Host 'ERROR' -ForegroundColor Red
}


#### new context
$Scope | ConvertTo-Csv | Out-File 'NamedLocations2025.1.csv'


$ContextPerAction = (Invoke-MgGraphRequest -Uri 'https://graph.microsoft.com/beta/roleManagement/directory/resourceNamespaces/microsoft.directory/resourceActions?$filter=isAuthenticationContextSettable eq true&$select=id,name,authenticationContextId,isAuthenticationContextSettable').value | Where-Object {$_.authenticationContextId}
$CA_Policy = $CA_Policies | where-object {$_.DisplayName -eq "[TEST Z] auth context"}
$CA_Policies.DisplayName

$ContextPerAction

$