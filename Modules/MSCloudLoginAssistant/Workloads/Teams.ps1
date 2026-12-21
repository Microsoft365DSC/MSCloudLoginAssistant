function Get-MSCloudLoginTeamsEnvironmentParameters
{
    [CmdletBinding()]
    [OutputType([System.Collections.Hashtable])]
    param(
        [Parameter()]
        [System.String]
        $EnvironmentName
    )

    $teamsEnvironmentNames = @{
        AzureUSGovernment = 'TeamsGCCH'
        USGovernmentDoD   = 'TeamsDOD'
        AzureDOD          = 'TeamsDOD'
        AzureChinaCloud   = 'TeamsChina'
    }

    if ($teamsEnvironmentNames.ContainsKey($EnvironmentName))
    {
        return @{ TeamsEnvironmentName = $teamsEnvironmentNames[$EnvironmentName] }
    }

    return @{}
}

function Connect-MSCloudLoginTeamsCustomEnvironment
{
    [CmdletBinding()]
    param()

    if ($null -eq $Script:CustomEnvConfig.CustomTeamsEndpoints -or -not $Script:CustomEnvConfig.CustomEnvironment)
    {
        return $false
    }

    if ($PSVersionTable.PSVersion.Major -gt 5)
    {
        throw 'Custom Environment connections to Microsoft Teams are only supported in PowerShell 5. Please run this module in PowerShell 5 to connect to Microsoft Teams in a custom environment.'
    }

    Set-TeamsEnvironmentConfig -EndpointUris $Script:CustomEnvConfig.CustomTeamsEndpoints
    Connect-MicrosoftTeams -ApplicationId $Script:MSCloudLoginConnectionProfile.Teams.ApplicationId `
        -TenantId $Script:MSCloudLoginConnectionProfile.Teams.TenantId `
        -CertificateThumbprint $Script:MSCloudLoginConnectionProfile.Teams.CertificateThumbprint
    return $true
}

function Connect-MSCloudLoginTeams
{
    [CmdletBinding()]
    param()

    $ProgressPreference = 'SilentlyContinue'
    $source = 'Connect-MSCloudLoginTeams'

    if (Test-MSCloudLoginConnectionReusable -WorkloadProfile $Script:MSCloudLoginConnectionProfile.Teams `
            -ProbeScript $Script:MSCloudLoginConnectionProbes.Teams `
            -Source $source)
    {
        return
    }

    Add-MSCloudLoginAssistantEvent -Message 'No Active Connections to Microsoft Teams were found.' -Source $source

    if ($Script:MSCloudLoginConnectionProfile.Teams.AuthenticationType -eq 'ServicePrincipalWithThumbprint')
    {
        Add-MSCloudLoginAssistantEvent -Message "Connecting to Microsoft Teams using AzureAD Application {$($Script:MSCloudLoginConnectionProfile.Teams.ApplicationId)}" -Source $source
        if ($null -ne $Script:MSCloudLoginConnectionProfile.Teams.GraphScope -and `
            $null -ne $Script:MSCloudLoginConnectionProfile.Teams.TeamsScope -and `
            $null -ne $Script:MSCloudLoginConnectionProfile.Teams.TokenUrl -and `
            $null -eq $Script:CustomEnvConfig.CustomTeamsEndpoints)
        {
            $graphAccessToken = Get-MSCloudLoginAccessToken -ConnectionUri $Script:MSCloudLoginConnectionProfile.Teams.GraphScope `
                -AuthorizationUrl $Script:MSCloudLoginConnectionProfile.Teams.AuthorizationUrl `
                -AzureADAuthorizationEndpointUri $Script:MSCloudLoginConnectionProfile.Teams.TokenUrl `
                -ApplicationId $Script:MSCloudLoginConnectionProfile.Teams.ApplicationId `
                -TenantId $Script:MSCloudLoginConnectionProfile.Teams.TenantId `
                -CertificateThumbprint $Script:MSCloudLoginConnectionProfile.Teams.CertificateThumbprint

            $teamsAccessToken = Get-MSCloudLoginAccessToken -ConnectionUri $Script:MSCloudLoginConnectionProfile.Teams.TeamsScope `
                -AuthorizationUrl $Script:MSCloudLoginConnectionProfile.Teams.AuthorizationUrl `
                -AzureADAuthorizationEndpointUri $Script:MSCloudLoginConnectionProfile.Teams.TokenUrl `
                -ApplicationId $Script:MSCloudLoginConnectionProfile.Teams.ApplicationId `
                -TenantId $Script:MSCloudLoginConnectionProfile.Teams.TenantId `
                -CertificateThumbprint $Script:MSCloudLoginConnectionProfile.Teams.CertificateThumbprint
            $Script:MSCloudLoginConnectionProfile.Teams.AccessTokens = @($graphAccessToken, $teamsAccessToken)

            try
            {
                Connect-MicrosoftTeams -AccessTokens @($graphAccessToken, $teamsAccessToken) -ErrorAction Stop | Out-Null
            }
            catch
            {
                $Script:MSCloudLoginConnectionProfile.Teams.Connected = $false
                Add-MSCloudLoginAssistantEvent -Message "Failed to connect to Microsoft Teams with Certificate Thumbprint: $($_.Exception.Message)" -Source $source -EntryType 'Error'
                throw
            }
            Add-MSCloudLoginAssistantEvent -Message 'Successfully connected to the Microsoft Graph API using Certificate Thumbprint' -Source $source

            $tokenExpiresOn = @($graphAccessToken, $teamsAccessToken | ForEach-Object { Get-MSCloudLoginAccessTokenExpiry -Token $_ } | Where-Object { $null -ne $_ } | Sort-Object)[0]
            $Script:MSCloudLoginConnectionProfile.Teams.CompleteConnection($false, $tokenExpiresOn)
        }
        else
        {
            if (-not (Connect-MSCloudLoginTeamsCustomEnvironment))
            {
                try
                {
                    $ConnectionParams = @{
                        ApplicationId         = $Script:MSCloudLoginConnectionProfile.Teams.ApplicationId
                        TenantId              = $Script:MSCloudLoginConnectionProfile.Teams.TenantId
                        CertificateThumbprint = $Script:MSCloudLoginConnectionProfile.Teams.CertificateThumbprint
                    }

                    $ConnectionParams += Get-MSCloudLoginTeamsEnvironmentParameters `
                        -EnvironmentName $Script:MSCloudLoginConnectionProfile.Teams.EnvironmentName

                    Connect-MicrosoftTeams @ConnectionParams -ErrorAction Stop | Out-Null
                }
                catch
                {
                    $Script:MSCloudLoginConnectionProfile.Teams.Connected = $false
                    Add-MSCloudLoginAssistantEvent -Message "Failed to connect to Microsoft Teams with Certificate Thumbprint: $($_.Exception.Message)" -Source $source -EntryType 'Error'
                    throw
                }
            }

            $Script:MSCloudLoginConnectionProfile.Teams.CompleteConnection()
        }
    }
    elseif ($Script:MSCloudLoginConnectionProfile.Teams.AuthenticationType -eq 'ServicePrincipalWithPath')
    {
        Add-MSCloudLoginAssistantEvent -Message "Connecting to Microsoft Teams using AzureAD Application {$($Script:MSCloudLoginConnectionProfile.Teams.ApplicationId)}" -Source $source
        try
        {
            $certificate = Get-MSCloudLoginCertificate -CertificatePath $Script:MSCloudLoginConnectionProfile.Teams.CertificatePath `
                -CertificatePassword $Script:MSCloudLoginConnectionProfile.Teams.CertificatePassword
            Connect-MicrosoftTeams -ApplicationId $Script:MSCloudLoginConnectionProfile.Teams.ApplicationId `
                -TenantId $Script:MSCloudLoginConnectionProfile.Teams.TenantId `
                -Certificate $certificate `
                -ErrorAction Stop | Out-Null
        }
        catch
        {
            $Script:MSCloudLoginConnectionProfile.Teams.Connected = $false
            Add-MSCloudLoginAssistantEvent -Message "Failed to connect to Microsoft Teams with Certificate Path: $($_.Exception.Message)" -Source $source -EntryType 'Error'
            throw
        }
        $Script:MSCloudLoginConnectionProfile.Teams.CompleteConnection()
    }
    elseif ($Script:MSCloudLoginConnectionProfile.Teams.AuthenticationType -eq 'Credentials' -or
        $Script:MSCloudLoginConnectionProfile.Teams.AuthenticationType -eq 'CredentialsWithTenantId')
    {

        try
        {
            $ConnectionParams = @{
                Credential = $Script:MSCloudLoginConnectionProfile.Teams.Credentials
            }

            $ConnectionParams += Get-MSCloudLoginTeamsEnvironmentParameters `
                -EnvironmentName $Script:MSCloudLoginConnectionProfile.Teams.EnvironmentName
            if (-not [String]::IsNullOrEmpty($Script:MSCloudLoginConnectionProfile.Teams.TenantId))
            {
                $ConnectionParams['TenantId'] = $Script:MSCloudLoginConnectionProfile.Teams.TenantId
            }
            else
            {
                $ConnectionParams['TenantId'] = $Script:MSCloudLoginConnectionProfile.Teams.Credentials.Username.Split('@')[1]
            }

            Add-MSCloudLoginAssistantEvent -Message 'Connecting to Microsoft Teams using credentials.' -Source $source
            Add-MSCloudLoginAssistantEvent -Message "Params: $($ConnectionParams | Out-String)" -Source $source
            Add-MSCloudLoginAssistantEvent -Message "User: $($Script:MSCloudLoginConnectionProfile.Teams.Credentials.Username)" -Source $source
            Connect-MicrosoftTeams @ConnectionParams -ErrorAction Stop
            $Script:MSCloudLoginConnectionProfile.Teams.CompleteConnection()
        }
        catch
        {
            # TODO: 'One or more errors occurred.' is the generic AggregateException message and is
            # far too broad as an MFA indicator; kept for backwards compatibility.
            if ((Test-MSCloudLoginMFARequiredError -ErrorRecord $_ -AdditionalPatterns @('One or more errors occurred.')) -and -not (Assert-IsNonInteractiveShell))
            {
                Add-MSCloudLoginAssistantEvent -Message "Account requires MFA: $($_.Exception.Message)" -Source $source
                Connect-MSCloudLoginTeamsMFA
            }
            else
            {
                $Script:MSCloudLoginConnectionProfile.Teams.Connected = $false
                Add-MSCloudLoginAssistantEvent -Message "Failed to connect to Microsoft Teams with Credentials: $($_.Exception.Message)" -Source $source -EntryType 'Error'
                throw
            }
        }
    }
    elseif ($Script:MSCloudLoginConnectionProfile.Teams.AuthenticationType -eq 'Identity')
    {
        $ConnectionParams = @{
            Identity = $true
        }

        # Without TenantId, the tenant is read from the token, which fails on PowerShell 5.1.
        $tenantId = $Script:MSCloudLoginConnectionProfile.Teams.TenantId
        if ([System.String]::IsNullOrEmpty($tenantId))
        {
            try
            {
                $graphEndpointInfo = Get-MSCloudLoginEndpointInfo -Workload 'MicrosoftGraph' -EnvironmentName $Script:MSCloudLoginConnectionProfile.Teams.EnvironmentName
                $managedIdentityToken = Get-AuthToken -Identity -Resource $graphEndpointInfo.ResourceUrl.TrimEnd('/')
                $tenantId = (Get-MSCloudLoginAccessTokenClaims -Token $managedIdentityToken).tid
            }
            catch
            {
                Add-MSCloudLoginAssistantEvent -Message "Could not read the tenant from the managed identity token: $($_.Exception.Message)" -Source $source -EntryType 'Warning'
            }
        }

        if (-not [System.String]::IsNullOrEmpty($tenantId))
        {
            $tenantGuid = Get-MSCloudLoginTenantGuid -TenantId $tenantId
            if ([System.String]::IsNullOrEmpty($tenantGuid))
            {
                $tenantGuid = $tenantId
            }
            $ConnectionParams.TenantId = $tenantGuid
        }

        Add-MSCloudLoginAssistantEvent -Message 'Connecting to Microsoft Teams using Managed Identity' -Source $source
        Connect-MicrosoftTeams @ConnectionParams -ErrorAction Stop
        $Script:MSCloudLoginConnectionProfile.Teams.CompleteConnection()
    }
    elseif ($Script:MSCloudLoginConnectionProfile.Teams.AuthenticationType -eq 'AccessTokens')
    {
        $tokenValues = @()
        foreach ($tokenInfo in $Script:MSCloudLoginConnectionProfile.Teams.AccessTokens)
        {
            if ($null -ne $tokenInfo)
            {
                $tokenValues += Get-MSCloudLoginAccessTokenValue -Token $tokenInfo
            }
        }
        $ConnectionParams = @{
            AccessTokens = $tokenValues
        }
        Add-MSCloudLoginAssistantEvent -Message 'Connecting to Microsoft Teams using Access Token' -Source $source
        Connect-MicrosoftTeams @ConnectionParams -ErrorAction Stop
        $Script:MSCloudLoginConnectionProfile.Teams.CompleteConnection()
    }
    else
    {
        throw "Authentication type '$($Script:MSCloudLoginConnectionProfile.Teams.AuthenticationType)' is not supported for workload 'MicrosoftTeams'."
    }

    Set-MSCloudLoginProcessConnectionIdentity -Workload 'Teams' `
        -Identity (Get-MSCloudLoginConnectionIdentity -WorkloadProfile $Script:MSCloudLoginConnectionProfile.Teams)
    $Script:MSCloudLoginTeamsVerifiedTime = [System.DateTime]::UtcNow
    return
}

function Connect-MSCloudLoginTeamsMFA
{
    [CmdletBinding()]
    param()

    $source = 'Connect-MSCloudLoginTeamsMFA'

    try
    {
        $ConnectionParams = Get-MSCloudLoginTeamsEnvironmentParameters `
            -EnvironmentName $Script:MSCloudLoginConnectionProfile.Teams.EnvironmentName
        $ConnectionParams['TenantId'] = $Script:MSCloudLoginConnectionProfile.Teams.TenantId
        Add-MSCloudLoginAssistantEvent -Message 'Disconnecting from Microsoft Teams' -Source $source
        Disconnect-MicrosoftTeams | Out-Null

        Add-MSCloudLoginAssistantEvent -Message 'Connecting to Microsoft Teams using MFA credentials' -Source $source
        Connect-MicrosoftTeams @ConnectionParams -ErrorAction Stop | Out-Null
        $Script:MSCloudLoginConnectionProfile.Teams.CompleteConnection($true)
    }
    catch
    {
        Add-MSCloudLoginAssistantEvent -Message "Error from MFA logic Path: $_" -Source $source -EntryType 'Error'
        $Script:MSCloudLoginConnectionProfile.Teams.Connected = $false
        throw
    }
}

function Disconnect-MSCloudLoginTeams
{
    [CmdletBinding()]
    param()

    $source = 'Disconnect-MSCloudLoginTeams'

    if ($Script:MSCloudLoginConnectionProfile.Teams.Connected)
    {
        Add-MSCloudLoginAssistantEvent -Message 'Attempting to disconnect from Microsoft Teams' -Source $source
        Disconnect-MicrosoftTeams | Out-Null
        $Script:MSCloudLoginConnectionProfile.Teams.Connected = $false
        Set-MSCloudLoginProcessConnectionIdentity -Workload 'Teams'
        $Script:MSCloudLoginTeamsVerifiedTime = $null
        Add-MSCloudLoginAssistantEvent -Message 'Successfully disconnected from Microsoft Teams' -Source $source
    }
    else
    {
        Add-MSCloudLoginAssistantEvent -Message 'No connections to Microsoft Teams were found.' -Source $source
    }
}
