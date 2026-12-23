#Requires -Modules Pester

Describe 'Connect-M365Tenant for Microsoft Places' -Skip:($PSVersionTable.PSVersion -lt [System.Version]'7.4') {
    BeforeAll {
        Import-Module ./Tests/Unit/Stubs/Stubs.psm1 -Force -Global -WarningAction SilentlyContinue
        Import-Module ./Modules/MSCloudLoginAssistant/MSCloudLoginAssistant.psd1 -Force

        $payload = [System.Convert]::ToBase64String([System.Text.Encoding]::UTF8.GetBytes((@{
                        tid = '11111111-1111-1111-1111-111111111111'
                        upn = 'admin@contoso.onmicrosoft.com'
                        exp = [System.DateTimeOffset]::UtcNow.AddHours(1).ToUnixTimeSeconds()
                    } | ConvertTo-Json -Compress))).TrimEnd('=').Replace('+', '-').Replace('/', '_')
        $script:accessToken = "header.$payload.signature"
        $script:credential = [System.Management.Automation.PSCredential]::new('admin@contoso.onmicrosoft.com', (ConvertTo-SecureString -String (New-Guid).Guid -AsPlainText -Force))
    }

    BeforeEach {
        InModuleScope 'MSCloudLoginAssistant' -Parameters @{ AccessToken = $script:accessToken } {
            param ($AccessToken)

            $Script:MSCloudLoginConnectionProfile = $null
            $Script:placesTestToken = $AccessToken
            Set-MSCloudLoginProcessConnectionIdentity -Workload 'MicrosoftPlaces'
            $Script:CloudEnvironmentInfo = [PSCustomObject]@{ token_endpoint = 'https://login.microsoftonline.com/t/oauth2/v2.0/token' }
            $Script:MSCloudLoginTriedGetEnvironment = $true
            Mock -CommandName Add-MSCloudLoginAssistantEvent -MockWith { }
            Mock -CommandName Connect-MicrosoftPlaces -MockWith { }
            Mock -CommandName Disconnect-MicrosoftPlaces -MockWith { }
            Mock -CommandName Get-AuthToken -MockWith { return @{ token_type = 'Bearer'; access_token = $Script:placesTestToken } }
        }
    }

    It 'Should hand the token to the module and reuse the connection' {
        InModuleScope 'MSCloudLoginAssistant' -Parameters @{ Credential = $script:credential } {
            param ($Credential)

            Connect-M365Tenant -Workload 'MicrosoftPlaces' -Credential $Credential
            Connect-M365Tenant -Workload 'MicrosoftPlaces' -Credential $Credential

            (Get-MSCloudLoginConnectionProfile -Workload 'MicrosoftPlaces').Connected | Should -BeTrue
            Should -Invoke Get-AuthToken -Exactly 1
            Should -Invoke Connect-MicrosoftPlaces -Exactly 1 -ParameterFilter {
                $Environment -eq 'TDS' -and
                $AccessToken -eq $Script:placesTestToken -and
                $SmtpAddress -eq 'admin@contoso.onmicrosoft.com' -and
                $TenantId -eq '11111111-1111-1111-1111-111111111111'
            }
            Should -Invoke Connect-MicrosoftPlaces -Exactly 1 -ParameterFilter { $Environment -eq 'MultiTenant' }
        }
    }

    It 'Should use the device code flow when the account requires MFA' {
        InModuleScope 'MSCloudLoginAssistant' -Parameters @{ Credential = $script:credential } {
            param ($Credential)

            Mock -CommandName Get-AuthToken -ParameterFilter { -not $DeviceCode } -MockWith { throw 'AADSTS50076: multi-factor authentication required' }

            Connect-M365Tenant -Workload 'MicrosoftPlaces' -Credential $Credential

            Should -Invoke Get-AuthToken -Exactly 1 -ParameterFilter { $DeviceCode -and $ClientId -eq '05c7489d-bc20-4405-a3b4-cf0743f090ca' }
            (Get-MSCloudLoginConnectionProfile -Workload 'MicrosoftPlaces').MultiFactorAuthentication | Should -BeTrue
        }
    }

    It 'Should reconnect after another runspace connected with a different identity' {
        InModuleScope 'MSCloudLoginAssistant' -Parameters @{ Credential = $script:credential } {
            param ($Credential)

            Connect-M365Tenant -Workload 'MicrosoftPlaces' -Credential $Credential
            Set-MSCloudLoginProcessConnectionIdentity -Workload 'MicrosoftPlaces' -Identity 'other'
            Connect-M365Tenant -Workload 'MicrosoftPlaces' -Credential $Credential

            Should -Invoke Get-AuthToken -Exactly 2
        }
    }

    It 'Should throw for the China cloud and leave the workload disconnected' {
        InModuleScope 'MSCloudLoginAssistant' -Parameters @{ Credential = $script:credential } {
            param ($Credential)

            $Script:CloudEnvironmentInfo = [PSCustomObject]@{ token_endpoint = 'https://login.partner.microsoftonline.cn/t/oauth2/token' }

            { Connect-M365Tenant -Workload 'MicrosoftPlaces' -Credential $Credential } |
                Should -Throw "*'MicrosoftPlaces' in environment 'AzureChinaCloud'*"
            (Get-MSCloudLoginConnectionProfile -Workload 'MicrosoftPlaces').Connected | Should -BeFalse
        }
    }

    It 'Should disconnect the module session' {
        InModuleScope 'MSCloudLoginAssistant' -Parameters @{ Credential = $script:credential } {
            param ($Credential)

            Connect-M365Tenant -Workload 'MicrosoftPlaces' -Credential $Credential
            Reset-MSCloudLoginConnectionProfileContext -Workload 'MicrosoftPlaces'

            Should -Invoke Disconnect-MicrosoftPlaces -Exactly 1
        }
    }
}
