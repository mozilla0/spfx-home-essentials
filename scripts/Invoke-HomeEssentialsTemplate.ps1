#Requires -Version 7.2
#Requires -Modules PnP.PowerShell

<#
.SYNOPSIS
    Richtet eine Intranet-Startseite mit den Home-Essentials-Webparts ein: Startseite, Navigation,
    Header, Fusszeile und optional ein Site-Theme – über ein PnP-Provisioning-Template.

.DESCRIPTION
    1. Meldet sich an der Site an (Zertifikat, sonst interaktiv mit eigener App-Registrierung).
    2. Prüft, ob die Webparts von spfx-home-essentials auf der Site verfügbar sind.
    3. Sichert den Ist-Zustand (Navigation, Startseite, Web-Einstellungen) als PnP-Template und
       die Navigationsknoten zusätzlich als CSV.
    4. Wendet optional ein Tenant-Theme an.
    5. Wendet das Template an (Navigation wird ersetzt, Startseite überschrieben, fehlende
       Zielseiten angelegt).

    Mit -WhatIf werden nur Anmeldung, Prüfung und Sicherung ausgeführt.

.PARAMETER SiteUrl
    URL der Intranet-Site, z. B. https://contoso.sharepoint.com/sites/intranet

.PARAMETER ClientId
    App-Registrierung für PnP.PowerShell.

.PARAMETER Tenant
    Tenant (contoso.onmicrosoft.com); nur bei Zertifikatsanmeldung nötig.

.PARAMETER CertificatePath
    PFX-Datei für die App-Anmeldung. Ohne Angabe wird interaktiv angemeldet.

.PARAMETER TemplatePath
    PnP-Template; Standard: ../provisioning/home-essentials.xml

.PARAMETER ParameterFile
    JSON-Datei mit Template-Parametern (z. B. TimeAppUrl, TimeApiUrl). Werte aus -Parameters gehen vor.

.PARAMETER Parameters
    Template-Parameter als Hashtable.

.PARAMETER ThemeName
    Name eines Tenant-Themes, das zusätzlich angewendet wird (z. B. «Contoso Nacht»).

.PARAMETER BackupFolder
    Ablage für Sicherung und Protokoll; Standard: ./backup

.EXAMPLE
    ./Invoke-HomeEssentialsTemplate.ps1 -SiteUrl https://contoso.sharepoint.com/sites/intranet `
        -ClientId 00000000-0000-0000-0000-000000000000 -ParameterFile ./home-essentials.parameters.json -WhatIf

.EXAMPLE
    ./Invoke-HomeEssentialsTemplate.ps1 -SiteUrl https://contoso.sharepoint.com/sites/intranet `
        -ClientId $appId -Tenant contoso.onmicrosoft.com -CertificatePath ./pnp.pfx `
        -Parameters @{ TimeAppUrl = 'https://zeit.contoso.ch'; TimeApiUrl = 'https://zeit.contoso.ch/api' } `
        -ThemeName 'Contoso'
#>
[CmdletBinding(SupportsShouldProcess)]
param(
    [Parameter(Mandatory)][ValidatePattern('^https://[^/]+\.sharepoint\.com/')][string] $SiteUrl,
    [Parameter(Mandatory)][string] $ClientId,
    [string] $Tenant,
    [string] $CertificatePath,
    [SecureString] $CertificatePassword,
    [string] $TemplatePath = (Join-Path $PSScriptRoot '..' 'provisioning' 'home-essentials.xml'),
    [string] $ParameterFile,
    [hashtable] $Parameters = @{},
    [string] $ThemeName,
    [string] $BackupFolder = (Join-Path (Get-Location) 'backup')
)

$ErrorActionPreference = 'Stop'

# Komponenten-IDs der Webparts aus spfx-home-essentials
$RequiredComponents = [ordered]@{
    '5499963b-c71c-46bb-b3f2-032fbc8df230' = 'Begrüssung mit Suche'
    'f67ba747-8b49-498e-a539-f9228c0d9d8d' = 'Mein Tag'
    'f3164d78-f61e-4c14-bcc3-8277efcd275c' = 'Team'
    '9557e3e4-be06-4be9-83cc-090cf4b9f853' = 'Zeiterfassung'
}

$stamp = Get-Date -Format 'yyyyMMdd-HHmmss'
New-Item -ItemType Directory -Path $BackupFolder -Force | Out-Null
$logFile = Join-Path $BackupFolder "home-essentials-$stamp.log"
$summary = [ordered]@{ Gesichert = 0; Geaendert = 0; Warnungen = 0; Fehler = 0 }

function Write-Log {
    param([string] $Message, [ValidateSet('INFO', 'WARN', 'ERROR', 'OK')][string] $Level = 'INFO')
    $line = '{0} [{1}] {2}' -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $Level, $Message
    Add-Content -Path $logFile -Value $line
    $color = @{ INFO = 'Gray'; WARN = 'Yellow'; ERROR = 'Red'; OK = 'Green' }[$Level]
    Write-Host $line -ForegroundColor $color
    if ($Level -eq 'WARN') { $summary.Warnungen++ }
    if ($Level -eq 'ERROR') { $summary.Fehler++ }
}

function Invoke-WithRetry {
    param([scriptblock] $Action, [string] $What, [int] $MaxAttempts = 5)
    for ($attempt = 1; ; $attempt++) {
        try {
            return & $Action
        }
        catch {
            $msg = $_.Exception.Message
            $throttled = $msg -match '429|503|throttl|Too many requests|Server Unavailable'
            if (-not $throttled -or $attempt -ge $MaxAttempts) { throw }
            $wait = [math]::Min(120, [math]::Pow(2, $attempt) * 5)
            Write-Log "$What wurde gedrosselt (Versuch $attempt/$MaxAttempts), warte $wait s …" 'WARN'
            Start-Sleep -Seconds $wait
        }
    }
}

function Get-NavigationRows {
    param($Nodes, [string] $ParentTitle = '')
    foreach ($node in $Nodes) {
        [pscustomobject]@{ Ebene = $(if ($ParentTitle) { 2 } else { 1 }); Uebergeordnet = $ParentTitle; Titel = $node.Title; Url = $node.Url; Id = $node.Id }
        $full = Get-PnPNavigationNode -Id $node.Id
        if ($full.Children.Count -gt 0) {
            Get-NavigationRows -Nodes $full.Children -ParentTitle $node.Title
        }
    }
}

try {
    # --- Parameter zusammenführen -------------------------------------------------------------
    if (-not (Test-Path $TemplatePath)) { throw "Template nicht gefunden: $TemplatePath" }
    $templateParameters = @{}
    if ($ParameterFile) {
        $json = Get-Content -Path $ParameterFile -Raw | ConvertFrom-Json -AsHashtable
        foreach ($key in $json.Keys) { $templateParameters[$key] = [string] $json[$key] }
    }
    foreach ($key in $Parameters.Keys) { $templateParameters[$key] = [string] $Parameters[$key] }
    foreach ($key in @('TimeAppUrl', 'TimeApiUrl', 'SupportUrl', 'PrivacyUrl')) {
        if ($templateParameters[$key] -and $templateParameters[$key] -notmatch '^https://') {
            throw "Parameter $key muss mit https:// beginnen: $($templateParameters[$key])"
        }
    }
    Write-Log "Template: $TemplatePath"
    Write-Log ("Parameter: " + (($templateParameters.Keys | Sort-Object | ForEach-Object { "$_=$($templateParameters[$_])" }) -join '; '))

    # --- Anmeldung ----------------------------------------------------------------------------
    $connect = @{ Url = $SiteUrl; ClientId = $ClientId }
    if ($CertificatePath) {
        if (-not $Tenant) { throw 'Für die Zertifikatsanmeldung wird -Tenant benötigt.' }
        $connect.Tenant = $Tenant
        $connect.CertificatePath = $CertificatePath
        if ($CertificatePassword) { $connect.CertificatePassword = $CertificatePassword }
    }
    else {
        $connect.Interactive = $true
    }
    Connect-PnPOnline @connect
    $web = Get-PnPWeb -Includes WebTemplate, Configuration
    Write-Log "Angemeldet an «$($web.Title)» ($($web.WebTemplate)#$($web.Configuration))" 'OK'
    if ("$($web.WebTemplate)#$($web.Configuration)" -ne 'SITEPAGEPUBLISHING#0') {
        Write-Log 'Die Site ist keine Kommunikationswebsite. Header-Layout und Mega-Menü können abweichen.' 'WARN'
    }

    # --- Webparts verfügbar? ------------------------------------------------------------------
    $probe = Get-PnPPage -Identity 'Home.aspx' -ErrorAction SilentlyContinue
    if (-not $probe) { $probe = Get-PnPPage -Identity (Get-PnPHomePage).Split('/')[-1] -ErrorAction SilentlyContinue }
    if ($probe) {
        $available = (Get-PnPPageComponent -Page $probe -ListAvailable).Id | ForEach-Object { "$_".Trim('{}').ToLowerInvariant() }
        foreach ($id in $RequiredComponents.Keys) {
            if ($available -notcontains $id) {
                Write-Log "Webpart «$($RequiredComponents[$id])» ($id) ist auf der Site nicht verfügbar. Ist spfx-home-essentials im App-Katalog bereitgestellt?" 'WARN'
            }
        }
    }
    else {
        Write-Log 'Keine bestehende Seite gefunden; die Verfügbarkeit der Webparts wird nicht geprüft.' 'WARN'
    }

    # --- Sicherung ----------------------------------------------------------------------------
    $backupTemplate = Join-Path $BackupFolder "ist-zustand-$stamp.xml"
    Invoke-WithRetry -What 'Sicherung' -Action {
        Get-PnPSiteTemplate -Out $backupTemplate -Handlers Navigation, PageContents, WebSettings -Force
    }
    $summary.Gesichert++
    Write-Log "Ist-Zustand gesichert: $backupTemplate (zurückspielen mit Invoke-PnPSiteTemplate)" 'OK'

    $navCsv = Join-Path $BackupFolder "navigation-$stamp.csv"
    Get-NavigationRows -Nodes (Get-PnPNavigationNode -Location TopNavigationBar) |
        Export-Csv -Path $navCsv -NoTypeInformation -Encoding utf8
    $summary.Gesichert++
    Write-Log "Navigation als CSV gesichert: $navCsv" 'OK'

    # --- Theme --------------------------------------------------------------------------------
    if ($ThemeName) {
        if ($PSCmdlet.ShouldProcess($SiteUrl, "Theme «$ThemeName» anwenden")) {
            Invoke-WithRetry -What 'Theme' -Action { Set-PnPWebTheme -Theme $ThemeName -WebUrl $SiteUrl }
            $summary.Geaendert++
            Write-Log "Theme «$ThemeName» angewendet" 'OK'
        }
    }

    # --- Template anwenden --------------------------------------------------------------------
    if ($PSCmdlet.ShouldProcess($SiteUrl, 'Startseite, Navigation, Header und Fusszeile aus dem Template einrichten (Navigation wird ersetzt)')) {
        Invoke-WithRetry -What 'Template' -Action {
            Invoke-PnPSiteTemplate -Path $TemplatePath -Parameters $templateParameters
        }
        $summary.Geaendert++
        Write-Log 'Template angewendet' 'OK'
        Write-Log "Startseite: $SiteUrl/SitePages/$(if ($templateParameters.HomePageName) { $templateParameters.HomePageName } else { 'Home.aspx' })" 'OK'
    }
}
catch {
    Write-Log $_.Exception.Message 'ERROR'
    throw
}
finally {
    Write-Host ''
    Write-Log ("Zusammenfassung – gesichert: {0}, geändert: {1}, Warnungen: {2}, Fehler: {3}" -f `
            $summary.Gesichert, $summary.Geaendert, $summary.Warnungen, $summary.Fehler)
    Write-Log "Protokoll: $logFile"
    try { Disconnect-PnPOnline } catch { Write-Verbose 'Keine offene Verbindung.' }
}
