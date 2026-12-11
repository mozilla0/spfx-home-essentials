# Home Essentials – SPFx-Webparts für Intranet-Startseiten

Vier Webparts für moderne SharePoint-Online-Startseiten. Sie übernehmen die Farben des
Site-Themes (auch in farbigen Abschnitten) und passen damit zu jedem Branding, ohne dass
Farben im Code stehen. Sie laufen in normalen und flexiblen Abschnitten, als Vollseiten-App
und in Microsoft Teams.

| Webpart | Inhalt | Datenquelle |
|---|---|---|
| **Begrüssung mit Suche** | «Guten Morgen, Vorname», Datum, Suchfeld, bis 8 Schnellzugriffe | Graph `/me`, SharePoint-Suche |
| **Mein Tag** | heutige (oder nächste 1–7 Tage) Termine mit «Beitreten», offene Aufgaben | Outlook-Kalender, Planner, To Do |
| **Team** | neue Mitarbeitende (inkl. kommender Eintritte) und Geburtstage, mit Teams-Chat | Entra ID, SharePoint-Benutzerprofil |
| **Zeiterfassung** | Timer für Projekt/Tätigkeit starten und stoppen, Tagessumme, heutige Einträge | jedes System mit der offenen [Timer-API v1](docs/timer-api-v1.openapi.yaml) |

## Voraussetzungen

- SharePoint Online, App-Katalog (Tenant oder Site Collection)
- Zum Bauen: Node.js 22 LTS (SPFx 1.24.2, Build mit Heft)

## Bauen

```bash
npm ci
npm run build          # erzeugt sharepoint/solution/spfx-home-essentials.sppkg
npm start              # lokale Entwicklung mit der gehosteten Workbench
```

## Bereitstellen

```powershell
Connect-PnPOnline -Url https://<tenant>-admin.sharepoint.com -Interactive -ClientId <deine-App-ID>
Add-PnPApp -Path ./sharepoint/solution/spfx-home-essentials.sppkg -Scope Tenant -Publish -Overwrite -SkipFeatureDeployment
```

Danach die API-Berechtigungen genehmigen (SharePoint Admin Center → Erweitert → API-Zugriff):

| Berechtigung (Microsoft Graph, delegiert) | Wofür |
|---|---|
| `User.Read` | Vorname für die Begrüssung |
| `Calendars.Read` | Termine in «Mein Tag» |
| `Tasks.Read` | Planner- und To-Do-Aufgaben |
| `User.Read.All` | neue Mitarbeitende, Geburtstage |
| `GroupMember.Read.All` | nur wenn «Team» auf eine Gruppe eingeschränkt wird |

```powershell
Get-PnPTenantServicePrincipalPermissionRequests |
  Where-Object PackageName -eq 'spfx-home-essentials-client-side-solution' |
  ForEach-Object { Approve-PnPTenantServicePrincipalPermissionRequest -RequestId $_.Id -Force }
```

Alle Abfragen laufen delegiert: Jede Person sieht nur, was sie in Microsoft 365 ohnehin sehen darf.

## Startseite per PnP-Template einrichten

`provisioning/home-essentials.xml` richtet eine komplette Startseite ein (geprüft gegen das
PnP-Provisioning-Schema 2022/09):

- **Startseite** (Layout «Home»): Begrüssung mit Suche in einem betonten Abschnitt; darunter News
  (2/3) neben Zeiterfassung und Mein Tag (1/3); darunter «Zuletzt verwendet», «Hervorgehobener Inhalt»
  und Team
- **Globale Navigation** als Mega-Menü (bestehende Knoten werden ersetzt), Zielseiten werden angelegt,
  falls sie fehlen (bestehende bleiben unverändert)
- **Header** kompakt und betont, **Fusszeile** einfach, Seitenkommentare aus

Anwenden mit Sicherung des Ist-Zustands (Navigation, Startseite, Web-Einstellungen als PnP-Template und CSV):

```powershell
# Probelauf: Anmeldung, Prüfung, Sicherung – keine Änderungen
./scripts/Invoke-HomeEssentialsTemplate.ps1 -SiteUrl https://<tenant>.sharepoint.com/sites/intranet `
  -ClientId <App-ID> -ParameterFile ./provisioning/home-essentials.parameters.example.json -WhatIf

# Ausführen, optional mit Tenant-Theme
./scripts/Invoke-HomeEssentialsTemplate.ps1 -SiteUrl https://<tenant>.sharepoint.com/sites/intranet `
  -ClientId <App-ID> -ParameterFile ./meine-parameter.json -ThemeName 'Mein Theme'
```

| Parameter | Bedeutung |
|---|---|
| `HomePageName`, `HomePageTitle` | Dateiname und Titel der Startseite (wird überschrieben) |
| `HeroLinks` | Schnellzugriffe, Zeilen mit `\n` getrennt: `Titel \| URL \| Icon` |
| `TimeAppName`, `TimeAppUrl` | Name und Adresse der Zeiterfassung (Link und Navigation) |
| `TimeApiUrl`, `TimeApiResource` | Timer-API und Anwendungs-ID-URI; leer = Demo-Modus |
| `FooterName` | Name in der Fusszeile |

Werte dürfen keine Anführungszeichen enthalten, da sie in die JSON-Konfiguration der Webparts eingesetzt
werden. «Zuletzt verwendet» und «Hervorgehobener Inhalt» kommen mit Standardeinstellungen; Filter und
Quellen danach im Eigenschaftenbereich wählen. Die Abschnitte lassen sich in SharePoint jederzeit in
flexible Abschnitte umwandeln.

Rückgängig machen: `Invoke-PnPSiteTemplate -Path ./backup/ist-zustand-<Zeitstempel>.xml`.

Für das Script wird eine App-Registrierung für PnP.PowerShell benötigt (delegiert: SharePoint
`AllSites.FullControl`, bzw. bei Zertifikatsanmeldung Anwendungsberechtigung `Sites.FullControl.All`
oder `Sites.Selected` mit Vollzugriff auf die Intranet-Site). Ausführende Person: Site-Besitzer.

## Hinweise zu den Webparts

### Begrüssung mit Suche
- Leere Begrüssung = automatisch nach Tageszeit; eigene Texte können `{firstName}` enthalten.
- Schnellzugriffe im Eigenschaftenbereich, einer pro Zeile: `Titel | URL | Fluent-UI-Icon`.
  Erlaubt sind nur `https://`-Adressen und relative Pfade.
- Suchbereich: ganze Organisation, diese Website oder eine eigene Suchseite mit `{query}`.
- Darstellung «Transparent» übernimmt die Abschnittsfarbe; so lässt sich der Hero z. B. in einem
  dunklen Abschnitt platzieren.

### Mein Tag
- Planner-Aufgaben öffnen sich in To Do unter «Mir zugewiesen».
- Die Anzeige aktualisiert sich jede Minute («Beitreten» ist während laufender Besprechungen hervorgehoben).

### Team
- **Neue Mitarbeitende** nutzen `employeeHireDate` (empfohlen, z. B. aus dem HR-Provisioning) oder
  das Erstellungsdatum des Kontos. Gefiltert wird serverseitig (erweiterte Abfrage), das skaliert auch in
  grossen Tenants.
- **Geburtstage** kommen aus der Eigenschaft `birthday` (SharePoint-Benutzerprofil). Microsoft Graph gibt sie
  nur einzeln pro Benutzer heraus; das Webpart fragt sie deshalb gebündelt ab (`$batch`) und speichert das
  Ergebnis 12 Stunden im Browser. «Höchstens Benutzer durchsuchen» begrenzt den Aufwand (Standard 1000).
  Das Geburtsjahr wird nie angezeigt.
- Profilbilder kommen über `userphoto.aspx`; ohne Bild erscheinen Initialen.

### Zeiterfassung
Das Webpart enthält keine eigene Datenhaltung. Es spricht mit einem Zeiterfassungssystem, das die
[Timer-API v1](docs/timer-api-v1.openapi.yaml) anbietet (fünf Endpunkte: Zustand, Start, Stopp,
Projekte, Einträge). Ohne konfigurierte URL läuft es im **Demo-Modus** (Daten nur im Browser).

Anbindung mit Entra ID:

1. Für die API eine App-Registrierung mit Anwendungs-ID-URI (z. B. `api://<app-id>`) und dem delegierten
   Scope `user_impersonation` anlegen. Die API prüft Token (Audience = diese App) und ordnet Benutzer über
   `oid` zu.
2. CORS der API für `https://<tenant>.sharepoint.com` öffnen.
3. SharePoint den Zugriff erteilen:
   ```powershell
   Grant-PnPTenantServicePrincipalPermission -Resource "<Anzeigename der API-App>" -Scope "user_impersonation"
   ```
4. Im Webpart Basis-URL, Anmeldung «Entra ID» und Anwendungs-ID-URI eintragen; optional Name und URL
   der Zeiterfassung für den Link «Öffnen in …».

Der Timer gleicht sich alle 60 Sekunden und beim Zurückkehren in den Browser-Tab mit dem System ab;
ein anderswo gestarteter oder gestoppter Timer erscheint also auch auf der Seite.

## Lokalisierung

Deutsch (`de-de`, Schweizer Rechtschreibung) und Englisch (`en-us`, Fallback) unter `src/webparts/*/loc/`.

## Lizenz

MIT – siehe [LICENSE](LICENSE).
