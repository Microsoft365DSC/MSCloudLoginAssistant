function Connect-MSCloudLoginMicrosoftPlaces
{
    [CmdletBinding()]
    param()

    $source = 'Connect-MSCloudLoginMicrosoftPlaces'

    if (Test-MSCloudLoginConnectionReusable -WorkloadProfile $Script:MSCloudLoginConnectionProfile.MicrosoftPlaces `
            -ProbeScript $Script:MSCloudLoginConnectionProbes.MicrosoftPlaces `
            -Source $source)
    {
        return
    }

    if ($PSVersionTable.PSVersion -lt [System.Version]'7.4')
    {
        throw 'Microsoft Places requires PowerShell 7.4 or later.'
    }

    Connect-MSCloudLoginRESTWorkload -WorkloadName 'MicrosoftPlaces' `
        -AuthorizationUrl $Script:MSCloudLoginConnectionProfile.MicrosoftPlaces.AuthorizationUrl `
        -Scope $Script:MSCloudLoginConnectionProfile.MicrosoftPlaces.Scope `
        -ClientId $Script:MSCloudLoginConnectionProfile.MicrosoftPlaces.ClientId `
        -SupportedAuthMethods @('AccessTokens', 'Credentials', 'CredentialsWithTenantId', 'ServicePrincipalWithPath', 'ServicePrincipalWithThumbprint')

    $accessToken = $Script:MSCloudLoginConnectionProfile.MicrosoftPlaces.AccessToken -replace '^Bearer\s+', ''
    $claims = Get-MSCloudLoginAccessTokenClaims -Token $accessToken
    $userName = $claims.oid
    if ($null -ne $claims.upn)
    {
        $userName = $claims.upn
    }

    try
    {
        # The module accepts an access token only for the TDS environment and keeps it for the next
        # environment it connects to.
        Connect-MicrosoftPlaces -Environment 'TDS' -AccessToken $accessToken -SmtpAddress $userName -TenantId $claims.tid -ErrorAction Stop | Out-Null
        Connect-MicrosoftPlaces -Environment $Script:MSCloudLoginConnectionProfile.MicrosoftPlaces.PlacesEnvironment -ErrorAction Stop | Out-Null
    }
    catch
    {
        $Script:MSCloudLoginConnectionProfile.MicrosoftPlaces.Connected = $false
        Add-MSCloudLoginAssistantEvent -Message "Failed to connect to Microsoft Places: $($_.Exception.Message)" -Source $source -EntryType 'Error'
        throw
    }

    Set-MSCloudLoginProcessConnectionIdentity -Workload 'MicrosoftPlaces' `
        -Identity (Get-MSCloudLoginConnectionIdentity -WorkloadProfile $Script:MSCloudLoginConnectionProfile.MicrosoftPlaces)
}

function Disconnect-MSCloudLoginMicrosoftPlaces
{
    [CmdletBinding()]
    param()

    if ($Script:MSCloudLoginConnectionProfile.MicrosoftPlaces.Connected)
    {
        Disconnect-MicrosoftPlaces | Out-Null
        Set-MSCloudLoginProcessConnectionIdentity -Workload 'MicrosoftPlaces'
    }

    Disconnect-MSCloudLoginRESTWorkload -WorkloadName 'MicrosoftPlaces'
}
