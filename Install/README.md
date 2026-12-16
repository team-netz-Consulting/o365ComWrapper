# Signiertes Release bauen

Im Repository aus einer normalen Windows-PowerShell (5.1 oder neuer) starten:

```powershell
.\Install\Build-Release.ps1
```

Standard: Release, Windows x86, **self-contained**, automatisierte Prüfsuite, Authenticode-Signierung
der eigenen EXE/DLL und der mitgelieferten Installations-/Prüfskripte, SHA-256, RFC3161-Zeitstempel,
anschließende Signaturprüfung und ZIP mit SHA-256-Prüfsumme. Es erfolgt keine Installation oder
Übernahme einer COM-/Excel-Registrierung. Ab 0.1.28 dürfen COM-Export und Calc-Start sowohl mit
normalem als auch mit Administratortoken ausgeführt werden. Der private Signierschlüssel muss
im jeweiligen Buildkonto verfügbar sein.
Auf dem Zielrechner darf der reine COM-Grundtest ab 0.1.1 mit `--diagnose --allow-elevated-diagnostics`
bewusst als Administrator laufen. Dies ist ein manueller Diagnosestub ohne Export/Calc und keine Freigabe
der regulären erhöhten COM-Aktivierung in diesen älteren Versionen. Ab 0.1.28 ist der tatsächliche
Export auch als Administrator über `--serve --excel` möglich; der Diagnosemodus bleibt ohne Export.

Zertifikat: **880D15EC20A7084AEA80EF86ED47DEEEDC6B3F70**, standardmäßig `Cert:\CurrentUser\My`.
Der private Schlüssel muss für das ausführende Konto verfügbar sein. Falls der Schlüsselanbieter eine
Token-/PIN-Abfrage benötigt, diese lokal bestätigen. Das Skript exportiert oder speichert keinen privaten Schlüssel.
Das angegebene Zertifikat wurde lokal gefunden: team-netz Consulting GmbH, Code-Signing-EKU, privater
Schlüssel vorhanden, gültig bis 17.12.2027. Das allein beweist noch keine erfolgreiche Signierung.

EXE, DLL und beide PowerShell-Skripte werden gemeinsam in einem SignTool-Aufruf signiert.
Der Katalog entsteht danach aus den fertigen Dateien und wird in einem zweiten Aufruf signiert.
Das reduziert die Signierprozesse von fünf auf zwei. Das Zeitlimit gilt pro Stapel; bei Bedarf
`-SigningTimeoutSeconds 300` verwenden.

Bei einem **YubiKey mit Yubico Authenticator** steuern der PIV-Schlüssel und der Windows-Smartcard-Treiber
die PIN-Abfragen. Die Stapelsignierung garantiert deshalb keine einmalige Abfrage. Die Schlüsselrichtlinie
`Once` verlangt eine PIN-Verifikation pro PIV-Sitzung, `Always` pro Schlüsseloperation; Slot `9c`
verwendet standardmäßig `Always`. Eine PIV-Sitzung entspricht nicht automatisch einem gesamten Build.
Die Richtlinie eines vorhandenen Schlüssels kann nicht nachträglich geändert werden; sie wird beim
Erzeugen oder Importieren festgelegt. Der Build ändert weder Schlüssel noch Token-Richtlinien und
liest oder speichert keine PIN. Die Touch-Abfrage ist unabhängig von der PIN-Abfrage.
Siehe [Yubico: PIN- und Touch-Richtlinien](https://docs.yubico.com/yesdk/users-manual/application-piv/pin-touch-policies.html)
und [Microsoft: PIV-PIN-Caching im Windows-Treiber](https://learn.microsoft.com/en-us/troubleshoot/windows-client/certificates-and-public-key-infrastructure-pki/registry-keys-smart-card-pin-caching-options-not-available).

Voraussetzungen:

- .NET SDK **10.0.405** oder neuerer Patch derselben 10.0.4xx-Linie (`global.json`: `latestPatch`).
- Windows SDK Signing Tools (`signtool.exe`), automatisch über PATH oder Windows-Kits-Verzeichnisse gesucht.
- Erreichbares NuGet.org und Zugriff auf den konfigurierten Zeitstempeldienst sowie die Zertifikatsprüfung.
- Windows PowerShell-Cmdlets `New-FileCatalog`, `Test-FileCatalog`, `Get-AuthenticodeSignature`, `Compress-Archive`.

```powershell
.\Install\Build-Release.ps1 -CheckPrerequisites
.\Install\Build-Release.ps1 -Version 0.1.30
.\Install\Build-Release.ps1 -CertificateStore LocalMachine
.\Install\Build-Release.ps1 -SignToolPath 'C:\Program Files (x86)\Windows Kits\10\bin\10.0.26100.0\x64\signtool.exe'
.\Install\Build-Release.ps1 -TimestampUrl 'http://timestamp.digicert.com'
.\Install\Build-Release.ps1 -SigningTimeoutSeconds 180
# Bewusst gewählter Ersatzbuild; benötigt auf dem Ziel die .NET-10-x86-Runtime:
.\Install\Build-Release.ps1 -FrameworkDependent
```

`-SkipTests` überspringt die Prüfungen ausdrücklich; der Release-Manifest vermerkt dies.
SignTool-Signierung und -Prüfung haben jeweils ein Zeitlimit (Standard 120 Sekunden). Bei einem blockierten
Token, fehlender PIN-Eingabe oder nicht erreichbaren Diensten wird der eigene SignTool-Prozess beendet;
der Lauf liefert einen Fehler und finalisiert kein Release. Argumentgrenzen und Fehlercodes sind getestet.
`-CheckPrerequisites` prüft SDK-Auswahl, SignTool und Zertifikat, ohne Build oder Signierung. Es testet
weder private Schlüsseloperationen noch Netzwerkzugriff. Kein automatischer Wechsel auf einen unsignierten
Build, einen Build ohne Zeitstempel oder einen framework-dependent Build bei Fehlern.
Die Mobile-Workload-Auflösung wird nur für die Dauer des Skripts deaktiviert; dieses Windows-Konsolenprojekt
benötigt keine Android-/iOS-Workloads. Der ursprüngliche Prozesswert wird danach wiederhergestellt.
`Directory.Build.props` deaktiviert dieselbe Auflösung zusätzlich für die gesamte Solution, auch bei
direkten Projekt-Builds und IDE-Builds. Android-Mono-MSI-Pakete gehören zur Verwaltung bereits installierter
mobiler SDK-Workloads und sind keine Abhängigkeiten dieses Wrappers. Ein ausdrücklich gestartetes
`dotnet workload update` bleibt davon unabhängig und aktualisiert weiterhin installierte Workloads.

Ergebnisse unter `Install\Releases`, Protokolle unter `Install\BuildLogs`. Jeder Lauf erhält einen eigenen
Namen. Vorhandene Releases werden nicht gelöscht oder überschrieben. Bei Fehlern bleibt nur ein als
`.incomplete-...` gekennzeichnetes Arbeitsverzeichnis erhalten; ein solches Verzeichnis nicht ausliefern.

Das fertige Verzeichnis/ZIP enthält:

- `app\`: EXE, DLL, Konfiguration und die publizierten Laufzeit-/Begleitdateien.
- `README.md`, `docs\` und `release-manifest.json` mit Buildinformationen und Dateiprüfsummen.
- `Install\Install-Release.ps1` und `Install\Verify-Release.ps1`, jeweils ebenfalls signiert.
- `o365ComWrapper.cat`: signierter Katalog für alle Release-Inhalte einschließlich JSON und Dokumentation.

Die eigenen PE-Dateien werden mit dem angegebenen Zertifikat signiert. Vorhandene Microsoft-Signaturen
der mitgelieferten Runtime werden beibehalten; der Katalog schützt auch deren unveränderte Inhalte.
JSON-Dateien erhalten keine eingebettete Authenticode-Signatur, sondern sind über den signierten Katalog abgesichert.
Nach dem Entpacken kann die Integrität erneut geprüft werden:

```powershell
.\Install\Verify-Release.ps1 -ReleaseDirectory '.\Install\Releases\o365ComWrapper-...'
```

Eine nachträgliche Änderung der `appsettings.json` führt erwartungsgemäß zu einem Katalogkonflikt.
Vor einer lokalen Anpassung daher zunächst das unveränderte Release prüfen und den Originalstand aufbewahren.

## Geschützt installieren und isoliert prüfen

### Terminalserver und Exporttest ab 0.1.27

Ab 0.1.30 ist `%TEMP%\EMS` die Standardvorlage für Eingaben. Sie wird pro Benutzer/Sitzung
aufgelöst, etwa unter `...\Temp\111\EMS`. Für diese und die bisherige Vorlage
`%LOCALAPPDATA%\Temp\EMS` akzeptiert der Konverter beide konkreten EMS-Unterordner.
Damit funktioniert auch eine beibehaltene alte Standardkonfiguration. Ein ausdrücklich
individuell eingestellter AllowedInputDirectory-Pfad bleibt exklusiv. Der gesamte TEMP-Baum
wird nicht zugelassen. Bei Problemen zeigen --status und COM.Refresh.Input die tatsächlichen
Pfade; Refresh.Failed nennt Eingabedatei und erlaubte Verzeichnisse.

Ab 0.1.29 läuft automatische COM-Aktivierung ohne Konsolenfenster. Dazu einmal zentral die
installierte EXE aktualisieren. Die vorhandene HKLM-Registrierung mit demselben EXE-Pfad bleibt
gültig; kein Autostart-Skript und keine benutzerspezifische Registrierung nötig. Ein manueller
--serve-/--diagnose-Aufruf nutzt weiterhin die aufrufende Konsole. Für interaktive CLI-Status-/
Exitcode-Abfragen in PowerShell ggf. `app\o365ComWrapper.exe --status | Out-Host` verwenden,
damit PowerShell auf das GUI-Programm wartet.

Dateien und HKLM/Registry32-Registrierung werden **einmal für alle Benutzer** installiert.
Kein Benutzer führt selbst --register aus. Nach einer Aktualisierung starten EMS und die COM-EXE
im jeweiligen normalen Benutzerkontext; Calc läuft in derselben Sitzung. Ausgaben und Logs bleiben
unter dem jeweiligen `%LOCALAPPDATA%`, Backups zentral unter `%ProgramData%`.
Keine festen Profilpfade des installierenden Administrators in der gemeinsamen Konfiguration verwenden.
Bei sitzungsabhängigem TEMP ist `%TEMP%\\EMS` ein möglicher AllowedInputDirectory-Wert; er muss
zum tatsächlichen EMS-Eingabepfad passen und wird pro gestarteten Prozess aufgelöst.

Zum Testen des neuen signierten Pakets reicht bei vorhandener Excel-Testregistrierung in der
Sitzung des EMS-Benutzers `.\app\o365ComWrapper.exe --serve --excel` (ab 0.1.28 auch Administrator).
Vorher Diagnosehosts schließen, EMS anschließend in derselben Sitzung neu starten.
Der manuelle Host ersetzt keine dauerhafte Aktualisierung der installierten EXE.
`--serve` und normale COM-Aktivierung erlauben ab 0.1.28 auch das Administratorkonto.
`--diagnose --allow-elevated-diagnostics` zeichnet Refresh nur auf und lehnt den Import ab.
Der tatsächliche EMS-Export und gleichzeitiger Betrieb mit mehreren Benutzern sind noch abzunehmen.

Nach erfolgreichem signiertem Release-Build in einer administrativen PowerShell installieren:

```powershell
.\Install\Install-Release.ps1 -ReleaseDirectory '.\Install\Releases\o365ComWrapper-...'
```

Das Skript kopiert die Release-Dateien nach Program Files (x86), setzt Administratoren/SYSTEM auf Vollzugriff
und Benutzer auf Lesen/Ausführen und prüft Signaturen/Katalog an der geschützten Kopie. Quell-ACLs und
Junctions werden nicht kopiert. Die fertige EXE liegt unter `o365ComWrapper\app\o365ComWrapper.exe`.
Eine bestehende Installation wird nicht überschrieben; keine COM-Registrierung wird automatisch ausgeführt.
Der eigentliche Installationslauf mit erhöhten Rechten ist noch auf dem Testsystem zu prüfen.
Im Binärpaket liegen nur Installations-/Prüfskripte; der Release-Build selbst benötigt den Quellcode-Checkout.

Nur auf einem ausdrücklich isolierten Windows-Testrechner kann aus dem Quellcode-Checkout ein nativer
Registry-Test gestartet werden:

```powershell
.\Install\Test-IsolatedRegistry.ps1 -IsolatedTestMachine
```

Dieser Test benötigt keine Excel-Übernahme. Er arbeitet ausschließlich in einem neuen privaten
`HKCU\Software\o365ComWrapper\Integration\<GUID>`-Zweig und prüft native Typen/Rohbytes und Restore.
Normale Tests setzen den erforderlichen opt-in-Schalter nicht und ändern keine persistenten Registry-Einträge.
Der native Test wurde hier nicht ausgeführt. Die vollständige Abnahme steht in [ACCEPTANCE.md](../docs/ACCEPTANCE.md).

## Umstieg von 0.1.1 auf 0.1.2

Für den nächsten reinen Diagnosetest mit 0.1.26 kann bei bereits vorhandener Excel-Testregistrierung
der neue Host direkt aus dem entpackten, signierten Paket gestartet werden:
`.\app\o365ComWrapper.exe --diagnose --excel --allow-elevated-diagnostics --diagnostic-excel-version 16.0`.
Der letzte Parameter ist eine ausdrücklich gewählte Versionsvorgabe für die Diagnose, keine
Kompatibilitätsfreigabe. Das JSONL nennt `reportedVersion=16.0` und `versionOverride=true`.
Vorher alte Diagnosehosts schließen; EMS danach im selben Benutzer-/Sitzungskontext neu starten.
Dieser manuelle Host registriert die Klassenfabrik nur für seine Laufzeit und ändert keine Registry.
Nach seinem Ende verweist die persistente Registrierung weiterhin auf die bisher installierte EXE.
Für eine dauerhafte Aktualisierung gilt weiterhin Restore vor dem Austausch der Installation.

0.1.2 ergänzt die im Fehlertrace fehlende CurVer-Zuordnung. Dafür wird ein neues, vollständiges
Originalbackup angelegt. Eine noch aktive alte Excel-Testregistrierung zuerst wiederherstellen;
das alte Backup nicht bearbeiten oder löschen.

1. Auf dem Entwicklungsrechner aus dem Quellcode-Checkout in normaler PowerShell
   `.\Install\Build-Release.ps1` ausführen und das fertige signierte 0.1.2-Paket zum Ziel kopieren.
2. EMS schließen und laufende manuelle Diagnosehosts mit Strg+C beenden. Auf dem Ziel administrativ
   mit der bisherigen EXE den Originalzustand wiederherstellen:

   ```powershell
   $wrapper = 'C:\Program Files (x86)\o365ComWrapper\app\o365ComWrapper.exe'
   & $wrapper --restore 337798b714564289b4c506dc8854df0f
   if ($LASTEXITCODE -ne 0) { throw 'Restore fehlgeschlagen; Umstieg anhalten.' }
   & $wrapper --status
   ```

   Die genannte ID gehört zum vom Benutzer gemeldeten Excel-Test auf diesem Zielsystem. Auf anderen
   Systemen die eigene Originalbackup-ID verwenden. Falls zusätzlich die eigene Diagnose-ProgID
   registriert ist, diese vor dem Ordnerwechsel mit `--unregister` wiederherstellen.
3. Die bisherige Konfiguration aufbewahren. Den festen Installationsordner administrativ nach
   `C:\Program Files (x86)\o365ComWrapper-0.1.1-backup` umbenennen; bei vorhandenem Backupordner
   abbrechen und einen freien Namen wählen. Den Ordner unter ProgramData mit den Registry-Backups
   unverändert lassen. Der Installer überschreibt keine vorhandene Installation.
4. Aus dem entpackten, fertigen 0.1.2-Paket dessen `Install\Install-Release.ps1 -ReleaseDirectory <Paketordner>`
   ausführen. Anschließend die Konfiguration prüfen und mit dem neuen `$wrapper` registrieren:

   ```powershell
   & $wrapper --register --excel --takeover-existing
   if ($LASTEXITCODE -ne 0) { throw 'Registrierung fehlgeschlagen.' }
   & $wrapper --status
   & $wrapper --diagnose --excel --allow-elevated-diagnostics
   ```

5. Innerhalb des zehnminütigen Fensters EMS neu starten und „Senden an“ prüfen. Im Status müssen
   Registry32/HKLM `Excel.Application\CurVer` = `Excel.Application.16` und dessen CLSID erscheinen.
   Neues JSONL und gegebenenfalls neuen Procmon-Trace auswerten. Weitere Excel-Methoden sind weiterhin
   nicht implementiert; eine korrigierte Erkennung allein ist keine erfolgreiche Exportabnahme.

## Welches .NET-Paket fehlt?

Die nachfolgende Beschreibung betrifft den ursprünglichen Buildfehler. Die Runtime-Pakete sind inzwischen
vorhanden; Self-contained-Publish und COM-Prozessprobe von 0.1.2 sind erfolgreich geprüft.

Für den eigenständigen Build fehlte **Microsoft.NETCore.App.Runtime.win-x86 10.0.16**. Der aktualisierte
SDK 10.0.405 verlangt diese Runtime-Patchversion. Ein installiertes SDK enthält nicht automatisch alle
Runtime-Pakete für alle Zielarchitekturen. `dotnet restore`/`publish` laden die Pakete normalerweise selbst.
Das Paket nicht als normale PackageReference in die csproj aufnehmen.

Der SDK-Restore kann außerdem die gleichversionierten Pakete
`Microsoft.AspNetCore.App.Runtime.win-x86` und `Microsoft.WindowsDesktop.App.Runtime.win-x86`
abrufen; das Projekt selbst referenziert weder ASP.NET Core noch WPF/WinForms.
Der ursprüngliche Fehler war ein gesperrter Download, keine fehlende Office-Komponente.
`Install\NuGet.Config` verwendet gezielt ausschließlich NuGet.org und benötigt keine privaten Firmenfeeds.

```powershell
dotnet restore .\o365ComWrapper\o365ComWrapper.csproj -r win-x86 -p:SelfContained=true --configfile .\Install\NuGet.Config
```

Der genaue Runtime-Patch folgt dem verwendeten SDK und kann sich bei zukünftigen SDK-Patches ändern.
Das separate .NET-10-Runtime-Installationsprogramm für x86 ist nur für den framework-dependent Ersatzbuild
auf dem Zielsystem erforderlich; es ersetzt beim Self-contained-Publish kein NuGet-Runtime-Paket.

## Prüfstand nach dem SDK-Update

Skriptsyntax und Voraussetzungen wurden geprüft. Der Release-Build mit SDK 10.0.405 und die
erweiterten automatisierten Prüfungen sind erfolgreich; der aktuelle Stand steht im [Testbericht](../docs/TEST-REPORT.md).
Der vollständige Self-contained-/Signierlauf kann erst mit erreichbarem NuGet und zugänglicher Signierumgebung
abgeschlossen werden. Ein erfolgreich signiertes Release wird hier nicht behauptet.

Referenzen: [dotnet publish](https://learn.microsoft.com/en-us/dotnet/core/tools/dotnet-publish),
[SDK-Roll-forward](https://learn.microsoft.com/en-us/dotnet/core/tools/global-json),
[SignTool und SHA-256-Optionen](https://learn.microsoft.com/en-us/windows/win32/seccrypto/signtool).
