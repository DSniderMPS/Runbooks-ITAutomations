<#   Webhook URL.   If changes, record it here for future referencing
  
  https://a820bc96-f0d4-4a0e-a996-c8a1db4b8416.webhook.eus.azure-automation.net/webhooks?token=gIs2edOKPnb4GC3fFm2fryUykeIesCv2PXISrpGj52E%3d
 
#>


param
(
    [Parameter(Mandatory=$false)]
    [object] $WebhookData

)

Try {

    write-output "start"
    write-output ("object type: {0}" -f $WebhookData.gettype())
    write-output $WebhookData
    write-output "end"

    $ProjectNumber = (Convertfrom-json -InputObject $WebhookData.RequestBody).WBS1

    write-output "Project Number: $ProjectNumber"

}
Catch {

    write-output "Webhook is not being used..."
}

# Nothing to do without a project number - stop before connecting to anything
if ([string]::IsNullOrWhiteSpace($ProjectNumber)) {
    Write-Output "No project number (WBS1) was supplied. Exiting."
    return
}
$ProjectNumber = "$ProjectNumber".Trim()


start-sleep -seconds 60   # This gives the Newforma project startup time to complete and have the folders created

<#################################################################################################

    Setup

##################################################################################################>

    $ErrorActionPreference = 'Continue'

    # Windows PowerShell 5.1 may default to older TLS versions; make sure TLS 1.2 is enabled
    [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12

    # Needed to edit the .docx package directly
    Add-Type -AssemblyName System.IO.Compression
    Add-Type -AssemblyName System.IO.Compression.FileSystem

    # Needed to run the file work with the share account's network credentials
    if (-not ('NetLogon' -as [type])) {
        $netLogonCode = @(
            'using System;'
            'using System.Runtime.InteropServices;'
            'public static class NetLogon {'
            '    [DllImport("advapi32.dll", SetLastError = true, CharSet = CharSet.Unicode)]'
            '    public static extern bool LogonUser(string user, string domain, string password,'
            '                                        int logonType, int logonProvider, out IntPtr token);'
            '}'
        ) -join "`n"
        Add-Type -TypeDefinition $netLogonCode
    }

    Import-Module Az.Accounts

    $TenantId   = "2f2f3064-9dcf-49ea-a3ca-341498ba0cea"
    $AppId      = "413af4fa-ba8b-4671-b724-28316367dc3e"
    $Thumbprint = "F7132556ADC49014DCE8ECD838B27E7C43C4ED74"


    #Notification URL - IT alerts channel.
    $WebhookURL = "https://default2f2f30649dcf49eaa3ca341498ba0c.ea.environment.api.powerplatform.com:443/powerautomate/automations/direct/workflows/194aa69bcc994a0cafb4ec1e47cff9de/triggers/manual/paths/invoke?api-version=1&sp=%2Ftriggers%2Fmanual%2Frun&sv=1.0&sig=7aJPxwEU_-k7B8a9G9WaJjhMyetIK2EF2R1hSFdZcYM"


    #Set up email notifications. It will use a logic app named "Send_IT_Email"
    $LogicAppURL = "https://prod-57.eastus.logic.azure.com:443/workflows/6b556e09885f49fcbb5ab904a0265a8d/triggers/When_an_HTTP_request_is_received/paths/invoke?api-version=2016-10-01&sp=%2Ftriggers%2FWhen_an_HTTP_request_is_received%2Frun&sv=1.0&sig=eA-bW3ox4bYk-ybuZz57GtIfmr5bdwNlDSHMaOBSRc4"
    $ITEmail = 'dsnider@mcmillanpazdansmith.com,rjaquez@mcmillanpazdansmith.com'



    Connect-AzAccount `
        -ServicePrincipal `
        -TenantID $TenantId `
        -ApplicationId $AppId `
        -CertificateThumbprint $Thumbprint `
        -ErrorAction Stop | Out-Null

    $database = "MPSvp"


    # Retrieve VP credentials to get a token
    $VaultName = "Paylocity-Key-Vault"
    $Global:username     = Get-AzKeyVaultSecret -VaultName $vaultName -Name "VisionUser" -AsPlainText -ErrorAction Stop
    $Global:password     = Get-AzKeyVaultSecret -VaultName $vaultName -Name "VisionPW" -AsPlainText -ErrorAction Stop
    $Global:ClientID     = Get-AzKeyVaultSecret -VaultName $vaultName -Name "VantagePointClientID" -AsPlainText -ErrorAction Stop
    $Global:ClientSecret = Get-AzKeyVaultSecret -VaultName $vaultName -Name "VantagePointClientSecret" -AsPlainText -ErrorAction Stop
    $Global:BaseURL      = Get-AzKeyVaultSecret -VaultName $vaultName -Name "VantagePointAPIURL" -AsPlainText -ErrorAction Stop

    # The hybrid worker runs as SYSTEM, which the file server won't serve.
    # The file work runs with this domain account's network credentials (see Invoke-WithNetworkCredential).
    $ShareUser = Get-AzKeyVaultSecret -VaultName $VaultName -Name "FileShareUser" -AsPlainText -ErrorAction Stop
    $SharePW   = (Get-AzKeyVaultSecret -VaultName $VaultName -Name "FileSharePW" -ErrorAction Stop).SecretValue   # stays a SecureString
    $ShareCred = New-Object System.Management.Automation.PSCredential($ShareUser, $SharePW)

    $ShareUNC = '\\mcmillanpazdansmith.com\s'


    # Body for the VantagePoint token request (sent in the main script)
    $body = @{

    username = $Username
    password = $Password
    Client_ID = $ClientID
    Client_Secret = $ClientSecret
    database = $database
    Integrated = 'N'
    grant_type = 'password'

    }


    $TimeStamp = [System.TimeZoneInfo]::ConvertTimeFromUtc([DateTime]::UtcNow.AddSeconds(20), [System.TimeZoneInfo]::FindSystemTimeZoneById("Eastern Standard Time")).ToString("s")


    # ----------------------------
    # Audit object
    # ----------------------------
    $Audit = [ordered]@{
        date = get-date
        Actions = @()

    }

    #This variable will save any error messages for output later.
    $StatusMessage = "Success"


<#################################################################################################

    Work order configuration

##################################################################################################>

    $script:WoConfig = @{
        ShareRoot      = "$ShareUNC\projects"
        TemplatePath   = "$ShareUNC\IT\scripts\VantagePoint API\Project scripts\MPS Architects P.C. .docx"
        SearchDepth    = 2     # levels below ShareRoot to search for the project folder
        OutputSubPath  = 'File Cabinet\1.0_Proj Management\1-2 Owner - Arch Contract'
        FileNameFormat = '{0}_WorkOrder_{1}.docx'   # {0} = project number, {1} = create date
        FileDateFormat = 'yyyy-MM-dd'               # date in the file name
        DocDateFormat  = 'MMMM d, yyyy'             # dates written inside the document
    }

    # Text in the template  ->  value to put there ($p = $VPProject)
    $script:WoReplacements = [ordered]@{
        '{{CreateDate}}'    = { param($p) if ($p.CreateDate) { ([datetime]$p.CreateDate).ToString($script:WoConfig.DocDateFormat) } }
        '{{ProjectNumber}}' = { param($p) $p.WBS1 }
        '{{Date}}'          = { param($p) if ($p.CreateDate) { ([datetime]$p.CreateDate).ToString($script:WoConfig.DocDateFormat) } }
        '{{LongName}}'      = { param($p) $p.LongName }
        '{{State}}'         = { param($p) $p.State }
    }


<#################################################################################################

    Helper functions

##################################################################################################>

    function Invoke-WithNetworkCredential {
        # Runs a script block using $Credential for network access only (like "runas /netonly").
        # It gets its own logon session, so it can't clash with SYSTEM's existing connections.
        param(
            [Parameter(Mandatory)][pscredential]$Credential,
            [Parameter(Mandatory)][scriptblock]$ScriptBlock
        )

        $net   = $Credential.GetNetworkCredential()
        $token = [IntPtr]::Zero

        # 9 = LOGON32_LOGON_NEW_CREDENTIALS, 3 = LOGON32_PROVIDER_WINNT50
        if (-not [NetLogon]::LogonUser($net.UserName, $net.Domain, $net.Password, 9, 3, [ref]$token)) {
            throw "LogonUser failed for $($Credential.UserName): Win32 error $([Runtime.InteropServices.Marshal]::GetLastWin32Error())"
        }

        $handle = New-Object Microsoft.Win32.SafeHandles.SafeAccessTokenHandle($token)
        try {
            [System.Security.Principal.WindowsIdentity]::RunImpersonated($handle, [Action]$ScriptBlock)
        }
        finally {
            $handle.Dispose()
        }
    }


    function Write-DebugLine {
        # Write-Host (not Write-Output) so the message never becomes part of a function's return value
        param([string]$Message)
        Write-Host "Line $($MyInvocation.ScriptLineNumber): $Message"
    }


    function Find-ProjectFolder {
        # Returns the folder whose name contains the project number (leading zeros ignored).
        # If several match, returns the most recently modified one.
        [CmdletBinding()]
        param([Parameter(Mandatory)][string]$ProjectNumber)

        Write-DebugLine "Finding $ProjectNumber ..."

        # Ignore leading zeros: 00025077.00 also finds folders named 025077.00 (and vice versa)
        $core = $ProjectNumber.TrimStart('0')

        # Any number of leading zeros, but not part of a longer number (025077 must not match 1025077)
        $pattern = '(?<!\d)0*' + [regex]::Escape($core) + '(?!\d)'

        $found = @(
            Get-ChildItem -Path $script:WoConfig.ShareRoot -Directory -Recurse `
                          -Depth ($script:WoConfig.SearchDepth - 1) `
                          -Filter "*$core*" -ErrorAction SilentlyContinue -ErrorVariable gciErrors |
                Where-Object { $_.Name -match $pattern }
        )

        # Report a real access or network error instead of "no folder found"
        if ($found.Count -eq 0 -and $gciErrors) {
            throw "Folder search failed under $($script:WoConfig.ShareRoot): $($gciErrors[0].Exception.Message)"
        }
        if ($found.Count -eq 0) {
            throw "No folder containing '$ProjectNumber' (ignoring leading zeros) found under $($script:WoConfig.ShareRoot)."
        }

        # If there are several, use the most recently modified one
        $chosen = $found | Sort-Object LastWriteTime -Descending | Select-Object -First 1

        if ($found.Count -gt 1) {
            $list = ($found | Sort-Object LastWriteTime -Descending |
                     ForEach-Object { "  {0:yyyy-MM-dd HH:mm}  {1}" -f $_.LastWriteTime, $_.FullName }) -join "`n"
            Write-Warning "$($found.Count) folders match '$ProjectNumber'. Using the most recently modified:`n$list"
        }
        $chosen
    }


    function Set-DocxText {
        # Replaces placeholder text inside a .docx file (body, headers, footers, footnotes, endnotes).
        param(
            [Parameter(Mandatory)][string]$Path,
            [Parameter(Mandatory)][System.Collections.IDictionary]$Values
        )

        $zip = [System.IO.Compression.ZipFile]::Open($Path, [System.IO.Compression.ZipArchiveMode]::Update)
        try {
            $parts = @($zip.Entries | Where-Object {
                $_.FullName -match '^word/(document|header\d*|footer\d*|footnotes|endnotes)\.xml$'
            })

            foreach ($entry in $parts) {
                $reader = New-Object System.IO.StreamReader($entry.Open())
                $xml = $reader.ReadToEnd()
                $reader.Close()

                $original = $xml
                foreach ($key in $Values.Keys) {
                    # Escape &, <, > etc. so values like "Smith & Jones" don't break the document
                    $xml = $xml.Replace($key, [System.Security.SecurityElement]::Escape([string]$Values[$key]))
                }

                if ($xml -match '\{\{') {
                    Write-Warning "Unreplaced {{...}} text remains in $($entry.FullName). A placeholder may be misspelled or split by formatting in the template."
                }

                if ($xml -ne $original) {
                    Write-Verbose "  Updated $($entry.FullName)"
                    $stream = $entry.Open()
                    $stream.SetLength(0)
                    $writer = New-Object System.IO.StreamWriter($stream, (New-Object System.Text.UTF8Encoding($false)))
                    $writer.Write($xml)
                    $writer.Close()
                }
            }
        }
        finally {
            $zip.Dispose()
        }
    }


    function New-VpProjectDocument {
        <#
        .SYNOPSIS
            Creates a Work Order in the project's Owner - Arch Contract folder from $VPProject data.
        .EXAMPLE
            New-VpProjectDocument -ProjectNumber $VPProject.WBS1
        #>
        [CmdletBinding(SupportsShouldProcess)]
        [OutputType([System.IO.FileInfo])]
        param(
            [Parameter(Mandatory, Position = 0)]
            [ValidateNotNullOrEmpty()]
            [string]$ProjectNumber,

            [switch]$Force   # overwrite if the file already exists
        )

        Write-DebugLine "Starting main function"

        $ProjectNumber = $ProjectNumber.Trim()

        # $VPProject comes from the calling scope
        if (-not $VPProject) {
            throw '$VPProject is not set. Retrieve the project from Vantagepoint before calling this function.'
        }
        if ($VPProject.WBS1 -and $VPProject.WBS1.Trim() -ne $ProjectNumber) {
            throw "`$VPProject is project '$($VPProject.WBS1)', not '$ProjectNumber'."
        }
        if (-not $VPProject.CreateDate) {
            throw "`$VPProject has no CreateDate for project '$ProjectNumber'."
        }
        try   { $createDate = [datetime]$VPProject.CreateDate }
        catch { throw "Could not read CreateDate '$($VPProject.CreateDate)' as a date for project '$ProjectNumber'." }

        if (-not (Test-Path -LiteralPath $script:WoConfig.TemplatePath)) {
            throw "Template not found: $($script:WoConfig.TemplatePath)"
        }

        # 1. Locate project folder (most recently modified if there are several) and output location
        $folder = Find-ProjectFolder -ProjectNumber $ProjectNumber
        Write-Verbose "Project folder: $($folder.FullName)"

        $outDir   = Join-Path $folder.FullName $script:WoConfig.OutputSubPath
        $fileName = $script:WoConfig.FileNameFormat -f $ProjectNumber, $createDate.ToString($script:WoConfig.FileDateFormat)
        $outPath  = Join-Path $outDir $fileName

        if ($outPath.Length -gt 255) {
            throw "Output path is $($outPath.Length) characters, over the 255 limit: $outPath"
        }
        if ((Test-Path -LiteralPath $outPath) -and -not $Force) {
            throw "File already exists: $outPath (use -Force to overwrite)"
        }

        # 2. Build the replacement values
        $values = [ordered]@{}
        foreach ($key in $script:WoReplacements.Keys) {
            $values[$key] = [string](& $script:WoReplacements[$key] $VPProject)
            if (-not $values[$key]) { Write-Warning "No value for $key on project $ProjectNumber." }
        }

        if (-not $PSCmdlet.ShouldProcess($outPath, 'Create Work Order')) { return }

        if (-not (Test-Path -LiteralPath $outDir)) {
            Write-Warning "Creating missing folder: $outDir"
            New-Item -ItemType Directory -Path $outDir -Force -ErrorAction Stop | Out-Null
        }

        # 3. Copy the template to a local temp file, fill it in, then copy to the project folder
        $tempPath = Join-Path $env:TEMP ("WorkOrder_{0}.docx" -f [guid]::NewGuid())
        try {
            Copy-Item -LiteralPath $script:WoConfig.TemplatePath -Destination $tempPath -ErrorAction Stop
            Write-Verbose "Filling placeholders in $tempPath"
            Set-DocxText -Path $tempPath -Values $values

            Write-Verbose "Copying to $outPath"
            Copy-Item -LiteralPath $tempPath -Destination $outPath -Force -ErrorAction Stop
            Write-Verbose "Saved $outPath"
            Get-Item -LiteralPath $outPath
        }
        finally {
            Remove-Item -LiteralPath $tempPath -ErrorAction SilentlyContinue
        }
    }



<#################################################################################################

    And now the main script

##################################################################################################>


try {
    # VantagePoint token
    Write-Output "Getting VantagePoint token..."
    $tokenHeaders = @{ 'content-type' = 'application/x-www-form-urlencoded' }
    $AccessToken = (Invoke-RestMethod "$BaseURL/token" -Method Post -Body $body -Headers $tokenHeaders -ErrorAction Stop).access_token
    if (-not $AccessToken) { throw "Vantagepoint token request returned no access_token." }

    $headers = @{ Authorization = "Bearer $AccessToken" }

    # VantagePoint project record
    Write-Output "Retrieving project $ProjectNumber..."
    $URL = "$BaseURL/project/$([uri]::EscapeDataString($ProjectNumber))"
    $VPProject = Invoke-RestMethod $URL -Method Get -Headers $headers -ErrorAction Stop
    if ($VPProject -is [array]) { $VPProject = $VPProject[0] }

    # File work runs with the domain account's network identity
    Write-Output "Creating work order..."
    $script:WoResult = $null
    Invoke-WithNetworkCredential -Credential $ShareCred -ScriptBlock {
        $script:WoResult = New-VpProjectDocument -ProjectNumber $ProjectNumber
    }
    Write-Output "Created: $($script:WoResult.FullName)"
}
catch {
    $StatusMessage = "$ProjectNumber : $($_.Exception.GetBaseException().Message)"
    Write-Error $StatusMessage
}

Write-Output "Status: $StatusMessage"