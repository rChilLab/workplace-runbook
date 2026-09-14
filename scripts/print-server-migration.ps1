<#
.SYNOPSIS
    Orchestriert die Migration eines Windows Print-Servers.

.DESCRIPTION
    Modulares Skript für die Print-Server-Migration:
    - Prüft/installiert die Print-Server-Rolle inkl. Management-Tools (Druckverwaltung)
    - Prüft kritische Voraussetzungen (Spooler-, Firewall-, RPC-Dienste)
    - Export/Import der Druckerkonfiguration via PrintBrm.exe
    - Inventar-Export (CSV) und Vergleich Alt- vs. Neu-Server

    Jede Funktion kann einzeln über die entsprechenden Switches aufgerufen werden.
    Ohne Switches wird nur die Hilfe/Usage ausgegeben, es wird nichts verändert.

.PARAMETER CheckPrerequisites
    Prüft Windows-Feature "Print-Server" und kritische Dienste (Spooler, MpsSvc, RpcSs, RpcEptMapper).

.PARAMETER InstallMissingFeatures
    In Kombination mit -CheckPrerequisites: installiert die Print-Server-Rolle inkl. Management-Tools,
    falls nicht vorhanden, und setzt/startet den Spooler-Dienst, falls deaktiviert/gestoppt.

.PARAMETER Export
    Führt PrintBrm.exe -B aus (lokaler Export der aktuellen Serverkonfiguration).

.PARAMETER Import
    Führt PrintBrm.exe -R aus (lokaler Import einer zuvor exportierten Konfiguration).

.PARAMETER ExportCsv
    Exportiert Drucker/Treiber/Ports des lokalen Servers als CSV (Basis für den späteren Vergleich).

.PARAMETER Compare
    Vergleicht zuvor exportierte CSV-Dateien zweier Server (ALT vs. NEU) und zeigt Abweichungen lesbar an.

.PARAMETER ExportFilePath
    Pfad zur .printerExport-Datei (für -Export und -Import). Default: C:\Migration\PrintExport.printerExport

.PARAMETER CsvPath
    Verzeichnis für die CSV-Inventar-Dateien (für -ExportCsv und -Compare). Default: C:\Migration

.PARAMETER Role
    Kennzeichnung für den CSV-Export: 'ALT' oder 'NEU'. Bestimmt den Dateinamen (z. B. Printers_ALT.csv).
    Erforderlich bei -ExportCsv.

.PARAMETER Force
    Übergibt -O FORCE an PrintBrm.exe beim Import (überschreibt vorhandene Objekte).

.EXAMPLE
    # Voraussetzungen prüfen und fehlende Komponenten automatisch installieren
    .\Invoke-PrintServerMigration.ps1 -CheckPrerequisites -InstallMissingFeatures -Verbose

.EXAMPLE
    # Export auf dem alten Server
    .\Invoke-PrintServerMigration.ps1 -Export -ExportFilePath "C:\Migration\PrintExport.printerExport" -Verbose

.EXAMPLE
    # Import auf dem neuen Server
    .\Invoke-PrintServerMigration.ps1 -Import -ExportFilePath "C:\Migration\PrintExport.printerExport" -Force -Verbose

.EXAMPLE
    # Inventar-CSV auf dem alten Server erzeugen
    .\Invoke-PrintServerMigration.ps1 -ExportCsv -CsvPath "C:\Migration" -Role ALT -Verbose

.EXAMPLE
    # Inventar-CSV auf dem neuen Server erzeugen und danach vergleichen (beide CSV-Sets müssen im selben Pfad liegen)
    .\Invoke-PrintServerMigration.ps1 -ExportCsv -CsvPath "C:\Migration" -Role NEU -Verbose
    .\Invoke-PrintServerMigration.ps1 -Compare -CsvPath "C:\Migration" -Verbose

.NOTES
    Kompatibel mit PowerShell 7 sowie Windows PowerShell 5.1.
    Muss als lokaler Administrator in einer erhöhten Session ausgeführt werden.
    PrintBrm.exe-Operationen laufen bewusst lokal (kein -S), um RPC-/Print$-Abhängigkeiten
    zwischen den Servern zu vermeiden (siehe bekannte Fehler 0x800706d9 / 0x800706ba).
#>

[CmdletBinding()]
param(
    [switch]$CheckPrerequisites,
    [switch]$InstallMissingFeatures,

    [switch]$Export,
    [switch]$Import,

    [switch]$ExportCsv,
    [switch]$Compare,

    [string]$ExportFilePath = "C:\Migration\PrintExport.printerExport",
    [string]$CsvPath = "C:\Migration",

    [ValidateSet('ALT', 'NEU')]
    [string]$Role,

    [switch]$Force
)

#region Functions

function Test-PrintServerPrerequisites {
    <#
    .SYNOPSIS
        Prüft Print-Server-Rolle, Management-Tools und kritische Dienste; installiert/startet bei Bedarf nach.
    .PARAMETER InstallMissing
        Installiert fehlende Rolle/Tools und startet gestoppte/deaktivierte kritische Dienste automatisch.
    .EXAMPLE
        Test-PrintServerPrerequisites -InstallMissing -Verbose
    #>
    [CmdletBinding()]
    param(
        [switch]$InstallMissing
    )

    try {
        Write-Verbose "Prüfe Windows-Feature 'Print-Server'..."
        $feature = Get-WindowsFeature -Name Print-Server

        if (-not $feature.Installed) {
            Write-Warning "Print-Server-Rolle ist nicht installiert."
            if ($InstallMissing) {
                Write-Verbose "Installiere Print-Server-Rolle inkl. Management-Tools..."
                Install-WindowsFeature -Name Print-Server -IncludeManagementTools -ErrorAction Stop | Out-Null
                Write-Verbose "Print-Server-Rolle installiert."
            }
            else {
                Write-Warning "Verwende -InstallMissing, um die Rolle automatisch zu installieren."
            }
        }
        else {
            Write-Verbose "Print-Server-Rolle ist bereits installiert."
        }

        Write-Verbose "Prüfe kritische Dienste (Spooler, MpsSvc, RpcSs, RpcEptMapper, LanmanServer, LanmanWorkstation)..."
        $criticalServices = "Spooler", "MpsSvc", "RpcSs", "RpcEptMapper", "LanmanServer", "LanmanWorkstation"

        foreach ($svcName in $criticalServices) {
            $svc = Get-Service -Name $svcName -ErrorAction SilentlyContinue

            if (-not $svc) {
                Write-Warning "Dienst '$svcName' wurde nicht gefunden."
                continue
            }

            if ($svc.Status -ne 'Running' -or $svc.StartType -eq 'Disabled') {
                Write-Warning "Dienst '$svcName' ist Status='$($svc.Status)', StartType='$($svc.StartType)'."
                if ($InstallMissing) {
                    Write-Verbose "Setze '$svcName' auf Automatic und starte den Dienst..."
                    Set-Service -Name $svcName -StartupType Automatic -ErrorAction Stop
                    Start-Service -Name $svcName -ErrorAction Stop
                    Write-Verbose "Dienst '$svcName' läuft jetzt."
                }
                else {
                    Write-Warning "Verwende -InstallMissing, um '$svcName' automatisch zu korrigieren."
                }
            }
            else {
                Write-Verbose "Dienst '$svcName' läuft korrekt (Automatic/Running)."
            }
        }

        Write-Verbose "Prüfe administrative Freigabe 'print`$'..."
        $printShare = Get-SmbShare -Name "print`$" -ErrorAction SilentlyContinue
        if (-not $printShare) {
            Write-Warning "Freigabe 'print`$' nicht gefunden. Ein Neustart des Spooler-Dienstes erstellt diese üblicherweise automatisch."
        }

        [PSCustomObject]@{
            RoleInstalled = (Get-WindowsFeature -Name Print-Server).Installed
            Services      = Get-Service -Name $criticalServices | Select-Object Name, Status, StartType
        }
    }
    catch {
        Write-Error "Fehler bei der Prüfung/Installation der Voraussetzungen: $_"
    }
}

function Export-PrintServerBrm {
    <#
    .SYNOPSIS
        Exportiert die lokale Druckerkonfiguration via PrintBrm.exe (-B) in eine .printerExport-Datei.
    .PARAMETER FilePath
        Zielpfad der .printerExport-Datei.
    .EXAMPLE
        Export-PrintServerBrm -FilePath "C:\Migration\PrintExport.printerExport" -Verbose
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$FilePath
    )

    try {
        $printBrm = Join-Path $env:WINDIR "System32\Spool\Tools\PrintBrm.exe"
        if (-not (Test-Path $printBrm)) {
            throw "PrintBrm.exe wurde unter '$printBrm' nicht gefunden. Ist die Print-Server-Rolle installiert?"
        }

        $targetDir = Split-Path -Path $FilePath -Parent
        if (-not (Test-Path $targetDir)) {
            New-Item -Path $targetDir -ItemType Directory -Force | Out-Null
        }

        Write-Verbose "Starte Export nach '$FilePath'..."
        & $printBrm -B -F $FilePath

        if ($LASTEXITCODE -ne 0) {
            Write-Warning "PrintBrm Export beendet mit Exit Code $LASTEXITCODE. Ausgabe oberhalb prüfen."
        }
        else {
            Write-Verbose "Export erfolgreich abgeschlossen: $FilePath"
        }
    }
    catch {
        Write-Error "Fehler beim Export: $_"
    }
}

function Import-PrintServerBrm {
    <#
    .SYNOPSIS
        Importiert eine .printerExport-Datei via PrintBrm.exe (-R) auf den lokalen Server.
    .PARAMETER FilePath
        Pfad zur .printerExport-Datei.
    .PARAMETER ForceOverwrite
        Übergibt -O FORCE, um vorhandene Objekte zu überschreiben.
    .EXAMPLE
        Import-PrintServerBrm -FilePath "C:\Migration\PrintExport.printerExport" -ForceOverwrite -Verbose
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$FilePath,
        [switch]$ForceOverwrite
    )

    try {
        $printBrm = Join-Path $env:WINDIR "System32\Spool\Tools\PrintBrm.exe"
        if (-not (Test-Path $printBrm)) {
            throw "PrintBrm.exe wurde unter '$printBrm' nicht gefunden. Ist die Print-Server-Rolle installiert?"
        }

        if (-not (Test-Path $FilePath)) {
            throw "Exportdatei '$FilePath' nicht gefunden."
        }

        $spooler = Get-Service -Name Spooler -ErrorAction SilentlyContinue
        if (-not $spooler -or $spooler.Status -ne 'Running') {
            throw "Spooler-Dienst läuft nicht. Vorher Test-PrintServerPrerequisites -InstallMissing ausführen."
        }

        Write-Verbose "Starte Import von '$FilePath'..."

        if ($ForceOverwrite) {
            & $printBrm -R -F $FilePath -O FORCE
        }
        else {
            & $printBrm -R -F $FilePath
        }

        if ($LASTEXITCODE -ne 0) {
            Write-Warning "PrintBrm Import beendet mit Exit Code $LASTEXITCODE. Ausgabe oberhalb auf 'Failed to restore' prüfen."
        }
        else {
            Write-Verbose "Import erfolgreich abgeschlossen."
        }
    }
    catch {
        Write-Error "Fehler beim Import: $_"
    }
}

function Export-PrintServerInventory {
    <#
    .SYNOPSIS
        Exportiert Drucker, Treiber und Ports des lokalen Servers als CSV-Dateien.
    .PARAMETER OutputPath
        Zielverzeichnis für die CSV-Dateien.
    .PARAMETER Label
        Kennzeichnung im Dateinamen, z. B. 'ALT' oder 'NEU'.
    .EXAMPLE
        Export-PrintServerInventory -OutputPath C:\Migration -Label ALT -Verbose
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$OutputPath,
        [Parameter(Mandatory)][ValidateSet('ALT', 'NEU')][string]$Label
    )

    try {
        if (-not (Test-Path $OutputPath)) {
            New-Item -Path $OutputPath -ItemType Directory -Force | Out-Null
        }

        Write-Verbose "Exportiere Drucker..."
        Get-Printer | Select-Object Name, DriverName, PortName, Shared, Published |
            Export-Csv (Join-Path $OutputPath "Printers_$Label.csv") -NoTypeInformation

        Write-Verbose "Exportiere Treiber..."
        Get-PrinterDriver | Select-Object Name, PrinterEnvironment |
            Export-Csv (Join-Path $OutputPath "Drivers_$Label.csv") -NoTypeInformation

        Write-Verbose "Exportiere Ports..."
        Get-PrinterPort | Select-Object Name, PrinterHostAddress |
            Export-Csv (Join-Path $OutputPath "Ports_$Label.csv") -NoTypeInformation

        Write-Verbose "Inventar-Export abgeschlossen: $OutputPath (Label: $Label)"
    }
    catch {
        Write-Error "Fehler beim Inventar-Export: $_"
    }
}

function Compare-PrintServerInventory {
    <#
    .SYNOPSIS
        Vergleicht zuvor exportierte Print-Server-Inventar-CSVs (ALT vs. NEU) mit lesbaren Status-Labels.
    .PARAMETER Path
        Verzeichnis mit den CSV-Dateien (Printers_ALT.csv, Printers_NEU.csv, Drivers_ALT.csv, ...).
    .EXAMPLE
        Compare-PrintServerInventory -Path C:\Migration
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$Path
    )

    function Convert-SideIndicator {
        param($DiffResult)
        $DiffResult | ForEach-Object {
            $status = switch ($_.SideIndicator) {
                "<=" { "Nur auf ALT" }
                "=>" { "Nur auf NEU" }
                default { "Unbekannt" }
            }
            $_ | Select-Object *, @{Name = "Status"; Expression = { $status }} -ExcludeProperty SideIndicator
        }
    }

    try {
        $requiredFiles = "Printers_ALT.csv", "Printers_NEU.csv", "Drivers_ALT.csv", "Drivers_NEU.csv", "Ports_ALT.csv", "Ports_NEU.csv"
        foreach ($file in $requiredFiles) {
            if (-not (Test-Path (Join-Path $Path $file))) {
                throw "Datei '$file' nicht gefunden unter '$Path'. Vorher Export-PrintServerInventory für ALT und NEU ausführen."
            }
        }

        $printerDiff = Compare-Object (Import-Csv (Join-Path $Path "Printers_ALT.csv")) (Import-Csv (Join-Path $Path "Printers_NEU.csv")) -Property Name, DriverName, PortName
        $driverDiff  = Compare-Object (Import-Csv (Join-Path $Path "Drivers_ALT.csv")) (Import-Csv (Join-Path $Path "Drivers_NEU.csv")) -Property Name
        $portDiff    = Compare-Object (Import-Csv (Join-Path $Path "Ports_ALT.csv")) (Import-Csv (Join-Path $Path "Ports_NEU.csv")) -Property Name, PrinterHostAddress

        [PSCustomObject]@{
            PrinterDiff = Convert-SideIndicator $printerDiff
            DriverDiff  = Convert-SideIndicator $driverDiff
            PortDiff    = Convert-SideIndicator $portDiff
        }
    }
    catch {
        Write-Error "Fehler beim Vergleich: $_"
    }
}

#endregion Functions

#region Main

if (-not ($CheckPrerequisites -or $Export -or $Import -or $ExportCsv -or $Compare)) {
    Write-Verbose "Kein Switch angegeben. Nutzung:"
    Get-Help $PSCommandPath -Examples
    return
}

if ($CheckPrerequisites) {
    Test-PrintServerPrerequisites -InstallMissing:$InstallMissingFeatures -Verbose:$VerbosePreference
}

if ($Export) {
    Export-PrintServerBrm -FilePath $ExportFilePath -Verbose:$VerbosePreference
}

if ($Import) {
    Import-PrintServerBrm -FilePath $ExportFilePath -ForceOverwrite:$Force -Verbose:$VerbosePreference
}

if ($ExportCsv) {
    if (-not $Role) {
        Write-Error "-ExportCsv erfordert -Role (ALT oder NEU)."
        return
    }
    Export-PrintServerInventory -OutputPath $CsvPath -Label $Role -Verbose:$VerbosePreference
}

if ($Compare) {
    $result = Compare-PrintServerInventory -Path $CsvPath
    $result.PrinterDiff | Format-Table -AutoSize
    $result.DriverDiff  | Format-Table -AutoSize
    $result.PortDiff    | Format-Table -AutoSize
}

#endregion Main
