<#   Webhook URL.   If changes, record it here for future referencing
     (Treat the URL like a password: anyone who has it can run this runbook.
      Consider recording it in the Key Vault instead of here.)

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




<#################################################################################################

    Setup

##################################################################################################>

    $ErrorActionPreference = 'Continue'

    # Needed to edit the .docx package directly
    Add-Type -AssemblyName System.IO.Compression
    Add-Type -AssemblyName System.IO.Compression.FileSystem

    Connect-AzAccount -identity

      #Set up VantagePoint and retrieve access token
    Import-Module VantagePoint

    #Retrieve VantagePoint credentials
    $VaultName = "Paylocity-Key-Vault"
    $Global:username = Get-AzKeyVaultSecret -VaultName $vaultName -Name "VisionUser" -AsPlainText
    $Global:password = Get-AzKeyVaultSecret -VaultName $vaultName -Name "VisionPW" -AsPlainText
    $Global:ClientID = Get-AzKeyVaultSecret -VaultName $vaultName -Name "VantagePointClientID" -AsPlainText
    $Global:ClientSecret = Get-AzKeyVaultSecret -VaultName $vaultName -Name "VantagePointClientSecret" -AsPlainText
    $VPBaseURL = Get-AzKeyVaultSecret -VaultName $vaultName -Name "VantagePointAPIURL" -AsPlainText

    #Set VantagePoint database for token retrieval
    $database = "MPSvp"

    #Get VantagePoint token
    $Params = @{
    username = $Username
    password = $Password
    ClientID = $ClientID
    ClientSecret = $ClientSecret
    database = $database
    BaseURL = $VPBaseURL
    }


    #Retrieve token for subsequent VantagePoint API calls
    Write-output "Getting VantagePoint token..."
    $VPAccessToken = Get-VantagePointToken @Params



        $VPHeaders = New-Object "System.Collections.Generic.Dictionary[[String],[String]]"
        $VPHeaders.Add("content-type", "application/json")
        $VPHeaders.Add("Authorization", "Bearer $VPAccessToken")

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
        ShareRoot      = '\\mps\s\projects'
        SearchDepth    = 2     # levels below ShareRoot to search for the project folder
        TemplatePath   = '\\mps\s\IT\scripts\VantagePoint API\Project scripts\MPS Architects P.C. .docx'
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

    function Write-DebugLine {

        param([string]$Message)

        Write-Output "Line $($MyInvocation.ScriptLineNumber): $Message"

    }

    function Find-ProjectFolder {
        # Returns the folder whose name contains the project number (leading zeros ignored).
        # If several match, returns the most recently modified one.
        [CmdletBinding()]
        param([Parameter(Mandatory)][string]$ProjectNumber)

        # Ignore leading zeros: 00025077.00 also finds folders named 025077.00 (and vice versa)
        $core = $ProjectNumber.TrimStart('0')

        # Any number of leading zeros, but not part of a longer number (025077 must not match 1025077)
        $pattern = '(?<!\d)0*' + [regex]::Escape($core) + '(?!\d)'

        $found = @(
            Get-ChildItem -Path $script:WoConfig.ShareRoot -Directory -Recurse `
                        -Depth ($script:WoConfig.SearchDepth - 1) `
                        -Filter "*$core*" -ErrorAction SilentlyContinue |
                Where-Object { $_.Name -match $pattern }
        )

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
            New-Item -ItemType Directory -Path $outDir -Force | Out-Null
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

            $URL = "$VPBaseURL/project/$([uri]::EscapeDataString($ProjectNumber))"

            $VPProject = Invoke-RestMethod $URL -Method Get -headers $VPheaders -ErrorAction Stop

            # The API can return a single-item array; use the record itself
            if ($VPProject -is [array]) { $VPProject = $VPProject[0] }

            $file = New-VpProjectDocument -ProjectNumber $ProjectNumber
            Write-Output "Created: $($file.FullName)"
        }
        catch {
            $StatusMessage = "$ProjectNumber : $($_.Exception.Message)"
            Write-Error $StatusMessage
        }