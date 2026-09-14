---
id: print-server-migration
title: "Print Server Migration Toolkit"
version: "1.0.0"
tags: ["Windows", "Migration", "Deployment"]
---

Orchestriert die Migration eines Windows Print-Servers: prüft/installiert die Print-Server-Rolle inkl. Management-Tools, prüft kritische Dienste, exportiert/importiert die Druckerkonfiguration via `PrintBrm.exe` und vergleicht ein CSV-Inventar zwischen Alt- und Neu-Server. Jede Funktion ist einzeln über Switches aufrufbar — ohne Switches wird nur die Hilfe ausgegeben, nichts verändert.

## Voraussetzungen

- Windows PowerShell 5.1 oder PowerShell 7
- Lokaler Administrator, erhöhte Session
- Muss **lokal auf dem jeweiligen Server** ausgeführt werden (Export auf ALT, Import auf NEU) — `PrintBrm.exe` läuft bewusst ohne `-S`, um RPC-/`Print$`-Abhängigkeiten zwischen den Servern zu vermeiden (bekannte Fehler `0x800706d9` / `0x800706ba`)

## Parameter

| Parameter                 | Typ    | Pflicht | Beschreibung                                                                 |
| --------------------------- | ------ | ------- | --------------------------------------------------------------------------------- |
| `-CheckPrerequisites`       | switch | nein    | Prüft Print-Server-Rolle und kritische Dienste (Spooler, MpsSvc, RpcSs, RpcEptMapper, LanmanServer, LanmanWorkstation) |
| `-InstallMissingFeatures`   | switch | nein    | In Kombination mit `-CheckPrerequisites`: installiert fehlende Rolle/Tools, startet/korrigiert kritische Dienste |
| `-Export`                   | switch | nein    | Exportiert die lokale Druckerkonfiguration via `PrintBrm.exe -B`                    |
| `-Import`                   | switch | nein    | Importiert eine zuvor exportierte Konfiguration via `PrintBrm.exe -R`               |
| `-ExportCsv`                | switch | nein    | Exportiert Drucker/Treiber/Ports des lokalen Servers als CSV                        |
| `-Compare`                  | switch | nein    | Vergleicht zuvor exportierte CSVs zweier Server (ALT vs. NEU)                       |
| `-ExportFilePath`           | string | nein    | Pfad zur `.printerExport`-Datei (Default: `C:\Migration\PrintExport.printerExport`) |
| `-CsvPath`                  | string | nein    | Verzeichnis für die CSV-Inventar-Dateien (Default: `C:\Migration`)                  |
| `-Role`                     | string | bei `-ExportCsv` | `ALT` oder `NEU` — bestimmt den Dateinamen (z. B. `Printers_ALT.csv`)          |
| `-Force`                    | switch | nein    | Übergibt `-O FORCE` an `PrintBrm.exe` beim Import (überschreibt vorhandene Objekte)  |
| `-Verbose`                  | switch | nein    | Ausführliches Logging via `Write-Verbose`                                          |

## Beispiele

Voraussetzungen prüfen und fehlende Komponenten automatisch installieren:

```powershell
.\Invoke-PrintServerMigration.ps1 -CheckPrerequisites -InstallMissingFeatures -Verbose
```

Export auf dem alten Server:

```powershell
.\Invoke-PrintServerMigration.ps1 -Export -ExportFilePath "C:\Migration\PrintExport.printerExport" -Verbose
```

Import auf dem neuen Server:

```powershell
.\Invoke-PrintServerMigration.ps1 -Import -ExportFilePath "C:\Migration\PrintExport.printerExport" -Force -Verbose
```

Inventar-CSV auf beiden Servern erzeugen und danach vergleichen (CSV-Sets müssen im selben Pfad liegen):

```powershell
.\Invoke-PrintServerMigration.ps1 -ExportCsv -CsvPath "C:\Migration" -Role ALT -Verbose
.\Invoke-PrintServerMigration.ps1 -ExportCsv -CsvPath "C:\Migration" -Role NEU -Verbose
.\Invoke-PrintServerMigration.ps1 -Compare -CsvPath "C:\Migration" -Verbose
```

## Output

Bei `-Compare` drei Tabellen (Drucker, Treiber, Ports), jeweils mit `Status`-Spalte statt des rohen `SideIndicator`:

| Status        | Bedeutung                        |
| --------------- | ----------------------------------- |
| Nur auf ALT     | Objekt existiert nur auf dem alten Server |
| Nur auf NEU     | Objekt existiert nur auf dem neuen Server |

## Hinweise

- Export/Import bewusst **ohne** Remote-Parameter (`-S`) — vermeidet bekannte RPC-Fehler bei server-übergreifenden `PrintBrm`-Operationen.
- `-Import -Force` überschreibt vorhandene Drucker/Treiber/Ports auf dem Zielserver — bei produktiven Migrationen vorher einmal ohne `-Force` testen.
- Der CSV-Vergleich erkennt nur Abweichungen in Name/Treiber/Port bzw. Name/Host-Adresse — inhaltliche Änderungen an Treiber-Einstellungen selbst werden nicht erfasst.
- Ohne jeden Switch gibt das Script nur `Get-Help -Examples` aus und verändert nichts.
