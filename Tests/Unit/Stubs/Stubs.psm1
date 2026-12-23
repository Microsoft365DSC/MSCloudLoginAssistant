# Stubs for MSCloudLoginAssistant unit tests.
# These stub functions prevent calls to real external modules during testing.

function Start-ThreadJob
{
    [CmdletBinding()]
    param (
        [Parameter(Mandatory = $true)] [ScriptBlock] $ScriptBlock,
        [Parameter()] [Object[]] $ArgumentList
    )
}

function Connect-AzAccount
{
    [CmdletBinding()]
    param (
        [Parameter()] [PSCredential] $Credential,
        [Parameter()] [String]       $TenantId,
        [Parameter()] [String]       $Subscription,
        [Parameter()] [String]       $Environment,
        [Parameter()] [Switch]       $Identity,
        [Parameter()] [Switch]       $ServicePrincipal,
        [Parameter()] [String]       $CertificateThumbprint,
        [Parameter()] [String]       $ApplicationId,
        [Parameter()] [SecureString] $CertificatePassword,
        [Parameter()] [String]       $CertificatePath,
        [Parameter()] [String]       $AccessToken,
        [Parameter()] [String]       $AccountId,
        [Parameter()] [String]       $Scope
    )
}

function Disconnect-AzAccount
{
    [CmdletBinding()]
    param (
        [Parameter()] [String] $Username,
        [Parameter()] [String] $TenantId,
        [Parameter()] [String] $Scope
    )
}

function Connect-ExchangeOnline
{
    [CmdletBinding()]
    param (
        [Parameter()] [PSCredential] $Credential,
        [Parameter()] [String]       $ConnectionUri,
        [Parameter()] [String]       $AzureADAuthorizationEndpointUri,
        [Parameter()] [String]       $ExchangeEnvironmentName,
        [Parameter()] [String]       $Organization,
        [Parameter()] [String]       $AppId,
        [Parameter()] [String]       $CertificateThumbprint,
        [Parameter()] [String]       $CertificateFilePath,
        [Parameter()] [SecureString] $CertificatePassword,
        [Parameter()] [Switch]       $ManagedIdentity,
        [Parameter()] [String[]]     $CommandName,
        [Parameter()] [Switch]       $ShowBanner,
        [Parameter()] [Switch]       $ShowProgress,
        [Parameter()] [Switch]       $SkipLoadingCmdletHelp,
        [Parameter()] [String]       $AccessToken,
        [Parameter()] [String]       $DelegatedOrganization,
        [Parameter()] [String]       $UserPrincipalName
    )
}

function Disconnect-ExchangeOnline
{
    [CmdletBinding()]
    param (
        [Parameter()] [String[]] $ConnectionId,
        [Parameter()] [Switch] $Confirm
    )
}

function Connect-MgGraph
{
    [CmdletBinding()]
    param (
        [Parameter()] [String]       $TenantId,
        [Parameter()] [String[]]     $Scopes,
        [Parameter()] [String]       $ClientId,
        [Parameter()] [String]       $CertificateThumbprint,
        [Parameter()] [String]       $Environment,
        [Parameter()] [SecureString] $AccessToken,
        [Parameter()] [PSCredential] $ClientSecretCredential,
        [Parameter()] [System.Security.Cryptography.X509Certificates.X509Certificate2] $Certificate,
        [Parameter()] [Switch]       $NoWelcome
    )
}

function Disconnect-MgGraph
{
    [CmdletBinding()]
    param ()
}

function Connect-PnPOnline
{
    [CmdletBinding()]
    param (
        [Parameter()] [String]       $Url,
        [Parameter()] [PSCredential] $Credentials,
        [Parameter()] [String]       $ClientId,
        [Parameter()] [String]       $ClientSecret,
        [Parameter()] [String]       $Tenant,
        [Parameter()] [String]       $Thumbprint,
        [Parameter()] [String]       $CertificatePath,
        [Parameter()] [SecureString] $CertificatePassword,
        [Parameter()] [String]       $AzureEnvironment,
        [Parameter()] [String]       $AzureADLoginEndPoint,
        [Parameter()] [String]       $MicrosoftGraphEndPoint,
        [Parameter()] [Switch]       $ManagedIdentity,
        [Parameter()] [String]       $AccessToken,
        [Parameter()] [String]       $Region,
        [Parameter()] [Switch]       $Interactive,
        [Parameter()] [Switch]       $UseWebLogin,
        [Parameter()] [Switch]       $ForceAuthentication
    )
}

function Disconnect-PnPOnline
{
    [CmdletBinding()]
    param ()
}

function Register-PnPManagementShellAccess
{
    [CmdletBinding()]
    param ()
}

function Connect-MicrosoftTeams
{
    [CmdletBinding()]
    param (
        [Parameter()] [PSCredential] $Credential,
        [Parameter()] [String]       $TenantId,
        [Parameter()] [String]       $ApplicationId,
        [Parameter()] [String]       $CertificateThumbprint,
        [Parameter()] [Switch]       $Identity,
        [Parameter()] [String[]]     $AccessTokens,
        [Parameter()] [System.Security.Cryptography.X509Certificates.X509Certificate2] $Certificate,
        [Parameter()] [String]       $TeamsEnvironmentName
    )
}

function Disconnect-MicrosoftTeams
{
    [CmdletBinding()]
    param ()
}

function Connect-MicrosoftPlaces
{
    [CmdletBinding()]
    param (
        [Parameter()] [String]       $Environment,
        [Parameter()] [String]       $AccessToken,
        [Parameter()] [String]       $SmtpAddress,
        [Parameter()] [String]       $TenantId,
        [Parameter()] [PSCredential] $Credential
    )
}

function Disconnect-MicrosoftPlaces
{
    [CmdletBinding()]
    param ()
}

function Get-MgContext
{
    [CmdletBinding()]
    param ()
}

function Invoke-MgGraphRequest
{
    [CmdletBinding()]
    param (
        [Parameter()] [String] $Uri,
        [Parameter()] [String] $Method
    )
}

function Get-MgEnvironment
{
    [CmdletBinding()]
    param (
        [Parameter()] [String] $Name
    )
}

function Add-MgEnvironment
{
    [CmdletBinding()]
    param (
        [Parameter()] [String] $Name,
        [Parameter()] [String] $GraphEndpoint,
        [Parameter()] [String] $AzureADEndPoint
    )
}

function Connect-IPPSSession
{
    [CmdletBinding()]
    param (
        [Parameter()] [PSCredential] $Credential,
        [Parameter()] [String]       $ConnectionUri,
        [Parameter()] [String]       $AzureADAuthorizationEndpointUri,
        [Parameter()] [String]       $AppId,
        [Parameter()] [String]       $Organization,
        [Parameter()] [String]       $DelegatedOrganization,
        [Parameter()] [String]       $UserPrincipalName,
        [Parameter()] [String]       $CertificateThumbprint,
        [Parameter()] [String]       $CertificateFilePath,
        [Parameter()] [SecureString] $CertificatePassword,
        [Parameter()] [String[]]     $CommandName,
        [Parameter()] [String]       $AccessToken,
        [Parameter()] [Switch]       $EnableSearchOnlySession,
        [Parameter()] [Switch]       $ShowBanner
    )
}

function Get-AcceptedDomain
{
    [CmdletBinding()]
    param ()
}

function Get-OrganizationConfig
{
    [CmdletBinding()]
    param ()
}

function Get-ComplianceSearch
{
    [CmdletBinding()]
    param ()
}

function Import-PSSession
{
    [CmdletBinding()]
    param (
        [Parameter(Position = 0)] [Object] $Session,
        [Parameter()] [Switch] $DisableNameChecking,
        [Parameter()] [Switch] $AllowClobber
    )
}

function Get-AzContext
{
    [CmdletBinding()]
    param ()
}

function Set-TeamsEnvironmentConfig
{
    [CmdletBinding()]
    param (
        [Parameter()] [System.Collections.Hashtable] $EndpointUris
    )
}

function Add-PowerAppsAccount
{
    [CmdletBinding()]
    param (
        [Parameter()] [String] $Endpoint,
        [Parameter()] [String] $TenantID,
        [Parameter()] [String] $ApplicationId,
        [Parameter()] [String] $ClientSecret,
        [Parameter()] [String] $CertificateThumbprint,
        [Parameter()] [String] $Username,
        [Parameter()] [String] $Password
    )
}

function Remove-PowerAppsAccount
{
    [CmdletBinding()]
    param ()
}

function Get-ConnectionInformation
{
    [CmdletBinding()]
    param ()
}

function Get-PnPContext
{
    [CmdletBinding()]
    param ()
}

function Get-PnPConnection
{
    [CmdletBinding()]
    param ()
}

function Get-MgBetaOrganization
{
    [CmdletBinding()]
    param ()
}

function Get-AuthToken
{
    [CmdletBinding()]
    param (
        [Parameter()] [String] $AuthorizationUrl,
        [Parameter()] [PSCredential] $Credentials,
        [Parameter()] [String] $TenantId,
        [Parameter()] [String] $ClientId,
        [Parameter()] [String] $ClientSecret,
        [Parameter()] [String] $CertificateThumbprint,
        [Parameter()] [SecureString] $CertificatePassword,
        [Parameter()] [String] $CertificatePath,
        [Parameter()] [Switch] $DeviceCode,
        [Parameter()] [Switch] $Identity,
        [Parameter()] [String] $RefreshToken,
        [Parameter()] [String] $Resource,
        [Parameter()] [String] $Scope,
        [Parameter()] [String] $TokenEndpoint
    )
    return @{ access_token = 'test-token' }
}

function Get-CsTeamsCallingPolicy
{
    [CmdletBinding()]
    param()
}
