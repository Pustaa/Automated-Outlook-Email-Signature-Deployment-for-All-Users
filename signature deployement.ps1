<#
.SYNOPSIS
  Deploy Outlook Desktop signature files (.htm, .rtf, .txt) for the current user based on their Office attribute.
.DESCRIPTION
  - Tries to retrieve user attributes from on-prem AD (Get-ADUser).
  - Falls back to Microsoft Graph (Get-MgUser) if AD is not available.
  - Replaces placeholders in an HTML template and writes .htm/.rtf/.txt files to %APPDATA%\Microsoft\Signatures\<SignatureName>*
  - Copies an optional logo to the signature folder and references it locally.
  - Sets default signature via registry for the highest Office version detected.
  - Idempotent and logs operations.

.NOTES
  - Intended to run in user context.
  - Requires permissions to read AD or Graph as appropriate.
  - Test in a pilot before org-wide rollout.
#>

#region Configuration - EDIT THESE PATHS / NAMES
# Template file (HTML) with placeholders like {{DisplayName}}, {{Title}}, {{Office}}, {{Phone}}, {{Email}}
$HtmlTemplatePath = "C:\Deploy\templates\SignatureTemplate.html"

# Optional logo file referenced in template with local filename (e.g. "logo.png") -- will be copied to signature folder
$LogoSourcePath = "C:\Deploy\templates\logo.png"   # Set to $null if none

# Signature file base name (will create .htm/.rtf/.txt)
$SignatureBaseName = "CompanySignature"

# Log file for script operations
$LogFile = "$env:LOCALAPPDATA\SignatureDeployment\signature_deploy.log"
#endregion

#region Helper functions
function Write-Log {
    param([string]$Message, [string]$Level = "INFO")
    $t = (Get-Date).ToString("yyyy-MM-dd HH:mm:ss")
    $line = "$t [$Level] $Message"
    $dir = Split-Path $LogFile -Parent
    if (-not (Test-Path $dir)) { New-Item -Path $dir -ItemType Directory -Force | Out-Null }
    Add-Content -Path $LogFile -Value $line
    Write-Output $line
}

function Get-ADAttributes {
    <#
    Attempts to get AD attributes for the current user using Get-ADUser.
    Returns a hashtable or $null if AD lookup not available or fails.
    #>
    try {
        if (-not (Get-Module -ListAvailable -Name ActiveDirectory)) {
            Write-Log "ActiveDirectory module not available." "DEBUG"
            return $null
        }
        Import-Module ActiveDirectory -ErrorAction Stop
        $sam = $env:USERNAME
        $u = Get-ADUser -Identity $sam -Properties DisplayName,GivenName,SN,Title,TelephoneNumber,Office,Mail -ErrorAction Stop
        $ht = @{
            DisplayName = $u.DisplayName
            FirstName   = $u.GivenName
            LastName    = $u.SN
            Title       = $u.Title
            Phone       = $u.TelephoneNumber
            Office      = $u.Office
            Mail        = $u.Mail
        }
        Write-Log "Retrieved attributes from AD for $sam." "INFO"
        return $ht
    } catch {
        Write-Log "AD lookup failed: $($_.Exception.Message)" "WARN"
        return $null
    }
}

function Get-GraphAttributes {
    <#
    Attempts to get user attributes via Microsoft Graph using Get-MgUser.
    Requires Microsoft.Graph.Users module and an authenticated session.
    Returns hashtable or $null.
    #>
    try {
        if (-not (Get-Module -ListAvailable -Name Microsoft.Graph.Users)) {
            Write-Log "Microsoft.Graph module not installed. Attempting to Import-Module Microsoft.Graph..." "DEBUG"
            Import-Module Microsoft.Graph -ErrorAction SilentlyContinue
        }
        # Try current connection
        try {
            $me = Get-MgUser -UserId "me" -Property "displayName,givenName,surname,jobTitle,businessPhones,officeLocation,mail"
        } catch {
            Write-Log "Not connected to Microsoft Graph. Trying interactive Connect-MgGraph..." "INFO"
            Connect-MgGraph -Scopes "User.Read"
            $me = Get-MgUser -UserId "me" -Property "displayName,givenName,surname,jobTitle,businessPhones,officeLocation,mail"
        }
        $ht = @{
            DisplayName = $me.DisplayName
            FirstName   = $me.GivenName
            LastName    = $me.Surname
            Title       = $me.JobTitle
            Phone       = ($me.BusinessPhones | Select-Object -First 1)
            Office      = $me.OfficeLocation
            Mail        = $me.Mail
        }
        Write-Log "Retrieved attributes from Microsoft Graph for user." "INFO"
        return $ht
    } catch {
        Write-Log "Graph lookup failed: $($_.Exception.Message)" "WARN"
        return $null
    }
}

function Get-UserAttributes {
    # Try AD first
    $attrs = Get-ADAttributes
    if ($attrs) { return $attrs }

    # Fallback to Graph
    $attrs = Get-GraphAttributes
    if ($attrs) { return $attrs }

    # Final fallback: local environment variables
    Write-Log "Falling back to environment/user profile for basic attributes." "INFO"
    return @{
        DisplayName = (Get-WmiObject -Class Win32_ComputerSystem).UserName
        FirstName   = $env:USERNAME
        LastName    = ""
        Title       = ""
        Phone       = ""
        Office      = ""
        Mail        = ""
    }
}

function Ensure-SignatureFolder {
    param([string]$BaseName)
    $sigDir = Join-Path $env:APPDATA "Microsoft\Signatures"
    if (-not (Test-Path $sigDir)) {
        New-Item -Path $sigDir -ItemType Directory -Force | Out-Null
        Write-Log "Created signature folder: $sigDir" "INFO"
    }
    return $sigDir
}

function Create-SignatureFiles {
    param(
        [hashtable]$User,
        [string]$BaseName,
        [string]$HtmlTemplatePath,
        [string]$LogoPath
    )

    $sigDir = Ensure-SignatureFolder -BaseName $BaseName
    $htmlOut = Join-Path $sigDir ($BaseName + ".htm")
    $rtfOut  = Join-Path $sigDir ($BaseName + ".rtf")
    $txtOut  = Join-Path $sigDir ($BaseName + ".txt")

    # Read template
    if (-not (Test-Path $HtmlTemplatePath)) {
        Write-Log "HTML template not found at $HtmlTemplatePath" "ERROR"
        throw "HTML template missing."
    }
    $html = Get-Content -Path $HtmlTemplatePath -Raw -ErrorAction Stop

    # If logo provided, copy into signature dir and replace placeholder {{LogoFile}}
    if ($LogoPath -and (Test-Path $LogoPath)) {
        $logoFileName = Split-Path $LogoPath -Leaf
        $destLogo = Join-Path $sigDir $logoFileName
        Copy-Item -Path $LogoPath -Destination $destLogo -Force
        Write-Log "Copied logo to $destLogo" "INFO"
        # In template use {{LogoFile}} to reference local image
        $html = $html -replace "{{LogoFile}}", $logoFileName
    } else {
        $html = $html -replace "{{LogoFile}}", ""
    }

    # Placeholder replacements
    $replacements = @{
        "{{DisplayName}}" = ($User.DisplayName  -replace '\r|\n','')
        "{{FirstName}}"   = ($User.FirstName    -replace '\r|\n','')
        "{{LastName}}"    = ($User.LastName     -replace '\r|\n','')
        "{{Title}}"       = ($User.Title        -replace '\r|\n','')
        "{{Office}}"      = ($User.Office       -replace '\r|\n','')
        "{{Phone}}"       = ($User.Phone        -replace '\r|\n','')
        "{{Email}}"       = ($User.Mail         -replace '\r|\n','')
    }

    foreach ($k in $replacements.Keys) {
        $html = $html -replace [regex]::Escape($k), [System.Text.RegularExpressions.Regex]::Escape($replacements[$k])
    }

    # Create HTML file
    Set-Content -Path $htmlOut -Value $html -Encoding UTF8
    Write-Log "Wrote HTML signature to $htmlOut" "INFO"

    # Create TXT fallback (plain text)
    $txt = @()
    $txt += $User.DisplayName
    if ($User.Title) { $txt += $User.Title }
    if ($User.Office) { $txt += "Office: $($User.Office)" }
    if ($User.Phone)  { $txt += "Phone: $($User.Phone)" }
    if ($User.Mail)   { $txt += "Email: $($User.Mail)" }
    $txt -join "`r`n" | Set-Content -Path $txtOut -Encoding UTF8
    Write-Log "Wrote TXT signature to $txtOut" "INFO"

    # Create simple RTF fallback (very basic)
    $rtfContent = "{\rtf1\ansi " + ($txt -replace "`r`n","\par ") + " }"
    Set-Content -Path $rtfOut -Value $rtfContent -Encoding Ascii
    Write-Log "Wrote RTF signature to $rtfOut" "INFO"

    return @{
        Html = $htmlOut
        Rtf  = $rtfOut
        Txt  = $txtOut
    }
}

function Get-OfficeRegistryPaths {
    # Detect installed Office versions from registry and return the highest version hive path fragment
    $base = "HKCU:\Software\Microsoft\Office"
    $versions = @()
    try {
        if (Test-Path $base) {
            Get-ChildItem -Path $base -ErrorAction SilentlyContinue | ForEach-Object {
                if ($_ -and ($_.PSChildName -match '^\d+(\.\d+)?$')) { $versions += $_.PSChildName }
            }
        }
    } catch {}
    if ($versions.Count -eq 0) { return @("16.0") } # default to 16.0 (Office 2016/365)
    # pick max
    $max = ($versions | Sort-Object {[version]$_} -Descending)[0]
    return @($max)
}

function Set-OutlookSignatureRegistry {
    param([string]$SigName)
    # Set NewSignature and ReplySignature under HKCU\Software\Microsoft\Office\<version>\Common\MailSettings
    $versions = Get-OfficeRegistryPaths
    foreach ($v in $versions) {
        $regPath = "HKCU:\Software\Microsoft\Office\$v\Common\MailSettings"
        try {
            if (-not (Test-Path $regPath)) {
                New-Item -Path $regPath -Force | Out-Null
            }
            Set-ItemProperty -Path $regPath -Name "NewSignature" -Value $SigName -ErrorAction Stop
            Set-ItemProperty -Path $regPath -Name "ReplySignature" -Value $SigName -ErrorAction Stop
            Write-Log "Set default signature to '$SigName' in registry path $regPath" "INFO"
        } catch {
            Write-Log "Failed to set registry signature for version $v: $($_.Exception.Message)" "WARN"
        }
    }
}

#endregion

#region Main
Write-Log "=== Signature deployment started for user $env:USERNAME ===" "INFO"

# 1) Get user attributes (AD -> Graph -> fallback)
$userAttrs = Get-UserAttributes

# 2) Determine signature template choice based on Office attribute (simple mapping example)
# You can expand this mapping or load from a JSON mapping file
$office = $userAttrs.Office
Write-Log "User Office attribute: '$office'" "DEBUG"

# Example mapping: adjust to your logic
$mapping = @{
    "Casablanca" = $SignatureBaseName
    "Paris"      = $SignatureBaseName
    "Default"    = $SignatureBaseName
}
$chosen = $mapping[$office]
if (-not $chosen) { $chosen = $mapping["Default"] }

# 3) Create signature files
try {
    $files = Create-SignatureFiles -User $userAttrs -BaseName $SignatureBaseName -HtmlTemplatePath $HtmlTemplatePath -LogoPath $LogoSourcePath
} catch {
    Write-Log "Failed to create signature files: $($_.Exception.Message)" "ERROR"
    throw
}

# 4) Set default signature in registry
Set-OutlookSignatureRegistry -SigName $SignatureBaseName

Write-Log "=== Signature deployment completed successfully ===" "INFO"
#endregion
