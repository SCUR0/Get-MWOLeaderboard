<#
.SYNOPSIS

    Use to pull leaderboard data off mwomercs.com

.DESCRIPTION
	Parses data from mwomercs.com leaderboards. Due to the nature of having to parse many pages from a website's output,
it should be expected to take a long time because pages are requested sequentially.

.PARAMETER Credential
    MWO email and password to login to mwomercs.com

.PARAMETER Global
    Grab global leaderboards. If no leaderboard parameter specified all will be pulled

.PARAMETER Light
    Grab light leaderboards. If no leaderboard parameter specified all will be pulled

.PARAMETER Medium
    Grab medium leaderboards. If no leaderboard parameter specified all will be pulled

.PARAMETER Heavy
    Grab heavy leaderboards. If no leaderboard parameter specified all will be pulled

.PARAMETER Assault
    Grab assault leaderboards. If no leaderboard parameter specified all will be pulled

.PARAMETER Season
    The season that you would like to parse.

.PARAMETER Savepath
    Output path for parsed CSVs. If not provided the script will use current directory

.PARAMETER WaitThrottle
    The number of milliseconds to wait between each page request to avoid overwhelming the server. Defaults to 75.
#>


[cmdletbinding()]
param (
    [switch]$Global,
    [switch]$Light,
    [switch]$Medium,
    [switch]$Heavy,
    [switch]$Assault,
    [System.Management.Automation.PSCredential]$Credential,
    [Parameter(Mandatory=$True)]
    [string]$Season,
    $SavePath,
    [int]$WaitThrottle = 75
)

function ParseTable {
    param(
        [Parameter(Mandatory = $true)]
        [Microsoft.PowerShell.Commands.HtmlWebResponseObject]$WebRequest,
        [Parameter(Mandatory = $true)]
        [string[]]$Headers
    )

    if (-not $WebRequest.ParsedHtml) {
        Write-Error "ParsedHtml is not available on this response object."
        return
    }

    $Tables = @($WebRequest.ParsedHtml.getElementsByTagName("table"))
    if ($Tables.Count -eq 0) {
        Write-Error "An Error was encountered while trying to pull element by tag name table."
        return
    }

    $Table = $Tables[0]
    foreach ($Row in $Table.rows) {
        $CellValues = @($Row.cells | ForEach-Object {
            $_.innerText.Trim()
        })

        if ($CellValues.Count -eq $Headers.Count) {
            $IsHeaderRow = $true
            for ($i = 0; $i -lt $Headers.Count; $i++) {
                if ($CellValues[$i] -cne $Headers[$i]) {
                    $IsHeaderRow = $false
                    break
                }
            }
            if ($IsHeaderRow) {
                continue
            }
        }

        $Record = [ordered]@{}
        for ($i = 0; $i -lt $CellValues.Count -and $i -lt $Headers.Count; $i++) {
            $Record[$Headers[$i]] = $CellValues[$i] -replace ',', ''
        }
        [pscustomobject]$Record
    }
}

#Set SSL to updated version
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12


if (!$Credential){
    #request password if left out of parameter
    $Credential = Get-Credential -Username "email@domain" -Message "MWOMercs.com login"
}

if ((!$Credential.UserName) -or (!$Credential.GetNetworkCredential().Password)){
    Write-Error "Username and password is required"
    exit
}

#Configuration varriables
if (!$SavePath){
    $SavePath = (Get-Location).Path
}


if ($Global -or $Light -or $Medium -or $Heavy -or $Assault){
    $Leaderboards = @{}
    if ($Global){
        $Leaderboards['Global']  = 0
    }
    if ($Light){
        $Leaderboards['Light']   = 1
    }
    if ($Medium){
        $Leaderboards['Medium']  = 2
    }
    if ($Heavy){
        $Leaderboards['Heavy']   = 3
    }
    if ($Assault){
        $Leaderboards['Assault'] = 4
    }
}else{
    $Leaderboards =@{
        "Global" = 0
        "Light"  = 1
        "Medium" = 2
        "Heavy"  = 3
        "Assault"= 4
    }
}

#checks to make sure documents path is clear for parse
Foreach ($Class in $Leaderboards.GetEnumerator()){
    $ClassDocumentPath ="$($SavePath)\$($Class.Name)_$Season.csv"
    If (Test-Path $ClassDocumentPath){
        Write-Error "$($Class.Name)_$Season file already exists!"
        Write-Output "Remove file at $ClassDocumentPath and restart script."
        exit
    }
}


#Pull web object
$r = Invoke-WebRequest -Uri('https://mwomercs.com/login') -SessionVariable mwo
$form = $r.Forms | Where-Object { $_.Action -like '*login*' -and $_.Method -eq 'post' } | Select-Object -First 1
$form.fields['email'] = $Credential.UserName
$form.fields['password'] = $Credential.GetNetworkCredential().Password

#set cookies
$sortcookie = New-Object System.Net.Cookie   
$sortcookie.Name = "leaderboard__rank_by"
$sortcookie.Value = "0"
$sortcookie.Domain = ".mwomercs.com"
$mwo.Cookies.Add($sortcookie);



#Submit loginform
Invoke-WebRequest -Uri ('https://mwomercs.com/login') -WebSession $mwo -Method POST -Body $form.Fields | Out-Null
Write-Verbose "Parse request initialized." -Verbose
start-sleep 2

#Pull leaderboards sequentially and append each page to its CSV.
foreach ($Class in $Leaderboards.GetEnumerator()) {
    $page= 0
    $leaderboardpage = $null
    $FirstParse = $true
    $CsvInitialized = $false
    $ClassDocumentPath = Join-Path $SavePath "$($Class.Name)_$Season.csv"
    $Headers = @()
    Write-Verbose "Parsing $($Class.Name)..." -Verbose
    while ($true) {
        $Rows = $null
        $NoResults = $false

        for ($Attempt = 1; $Attempt -le 5; $Attempt++) {
            try {
                if ($WaitThrottle) {
                    Start-Sleep -Milliseconds $WaitThrottle
                }

                $SavedProgressPreference = $ProgressPreference
                try {
                    $ProgressPreference = 'SilentlyContinue'
                    $leaderboardpage = Invoke-WebRequest `
                        -Uri "https://mwomercs.com/profile/leaderboards/quickplay?type=$($Class.Value)&season=$Season&page=$page&rank_by=0" `
                        -WebSession $mwo `
                        -ErrorAction Stop
                }
                finally {
                    $ProgressPreference = $SavedProgressPreference
                }

                if ($leaderboardpage.Content -match '(?i)No\s+results\s+found') {
                    $NoResults = $true
                    break
                }

                if ($FirstParse) {
                    $Tables = @($leaderboardpage.ParsedHtml.getElementsByTagName("table"))
                    if ($Tables.Count -eq 0 -or $Tables[0].rows.Count -eq 0) {
                        throw "No table header was found in the leaderboard response."
                    }
                    $Headers = @($Tables[0].rows[0].cells | ForEach-Object {
                        $_.innerText.Trim()
                    })
                    $Rows = @(ParseTable -WebRequest $leaderboardpage -Headers $Headers -ErrorAction Stop)
                }
                else {
                    $Rows = @(ParseTable -WebRequest $leaderboardpage -Headers $Headers -ErrorAction Stop)
                }

                if ($Rows.Count -eq 0) {
                    throw "The page contained no leaderboard rows and did not report 'No results found'."
                }

                break
            }
            catch {
                if ($Attempt -eq 5) {
                    throw "Unable to fetch or parse page $page for $($Class.Name) after 5 attempts: $($_.Exception.Message)"
                }

                Write-Warning "Error fetching or parsing page $page for $($Class.Name). Retry $Attempt of 5."
                Start-Sleep -Seconds 30
            }
        }

        if ($NoResults) {
            break
        }

        if ($CsvInitialized) {
            $Rows | Export-Csv -Path $ClassDocumentPath -NoTypeInformation -Append -Delimiter "`t"
        }
        else {
            $Rows | Export-Csv -Path $ClassDocumentPath -NoTypeInformation -Delimiter "`t"
            $CsvInitialized = $true
        }

        $FirstParse = $false
        $page++
    }
    Write-Verbose "$($Class.Name) saved to $ClassDocumentPath" -Verbose
}