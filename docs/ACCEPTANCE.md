# Verbleibende Abnahme auf dem isolierten Testsystem

Stand: Code und automatisierte Kernprüfungen vorhanden. EMS-Kompatibilität, native Installation/Registry,
echte UAC-Dialoge und LibreOffice-Anzeige sind noch nicht abgenommen. Hier wurde keine Excel-Übernahme ausgeführt.

## Voraussetzungen

Ein isolierter Windows-Testrechner/-benutzer mit EMS und LibreOffice, Snapshot/Datensicherung,
signiertes Release-Verzeichnis, Zugriff auf das Codesigning-Zertifikat nur für den Release-Build.
Für den Build werden NuGet.org und der Zeitstempeldienst benötigt; das fertige Self-contained-Paket
benötigt auf dem Ziel keine separat installierte .NET-Runtime. Das bisherige Ersatzpaket ist framework-dependent.

Wenn zunächst mit dem Administrator-Konto getestet wird, kann ab 0.1.1 ohne Registry-Installation in einer
Konsole `app\o365ComWrapper.exe --diagnose --allow-elevated-diagnostics` und in einer zweiten Konsole desselben
Benutzers innerhalb von 30 Sekunden `app\o365ComWrapper.exe --probe` gestartet werden. Der manuelle Stub
zeichnet nur COM-Anforderungen auf. Reguläre Aktivierung/Export und Calc-Start bleiben vom Diagnoseschalter
unberührt. Für die spätere Betriebsabnahme ist weiterhin der tatsächliche EMS-Benutzerkontext zu prüfen.

| Schritt | Ausführung und Nachweis |
|---|---|
| Release | `Install\Build-Release.ps1` im Checkout, danach `Verify-Release.ps1 -ReleaseDirectory <Release>`; nur ein vollständig verifiziertes Paket verwenden |
| Geschützter Installationspfad | Administrative PowerShell: `Install-Release.ps1 -ReleaseDirectory <Release>`; Eigentümer/ACL von EXE, Konfiguration und Elternverzeichnissen prüfen |
| Status | Als tatsächlicher EMS-Standardbenutzer `app\o365ComWrapper.exe --status`; HKCU/HKLM und Registry32/64 dokumentieren |
| Native Registry-Kernprüfung | Im Checkout ausschließlich auf dem isolierten Rechner `Install\Test-IsolatedRegistry.ps1 -IsolatedTestMachine`; Ergebnis/GUID sichern |
| UAC-Abbruch | Als Standardbenutzer `--register` aufrufen, Dialog abbrechen; Exitcode 3 und unveränderte Registry nachweisen |
| Eigene Registrierung | `--register` zulassen; eigene Diagnose-ProgID/CLSID, Backup-ID und administrative Logs sichern; erneut registrieren und identische Originalbackup-ID nachweisen |
| 32-Bit-Auflösung | Automatischer separater `--resolve-registration`-Client während Registrierung; danach als Standardbenutzer `--probe` für COM-Aktivierung und IDispatch |
| Kontowechsel | UAC mit anderem Administratorkonto ausführen; ursprüngliche SID im Audit und lesende Prüfung ihres geladenen Hives nachweisen; bei nicht geladenem Profil muss der Vorgang abbrechen |
| Fremdänderung | Nur eigene Diagnose-Registrierung kontrolliert ändern; `--unregister` muss den Konflikt melden; keine fremden Werte überschreiben |
| Restore | `--restore <backup-id>`; ursprüngliche Werte/Typen bzw. ursprüngliche Abwesenheit und unangetastete andere COM-Registrierungen vergleichen |
| Parser/Calc | Originale EMS-Datei mit `--convert <datei> --open`; Quelldatei unverändert, vollständige Zellwerte und Anzeige in Calc prüfen |
| Mehrere Sitzungen | Zwei Exporte in getrennten Windows-/RDP-Sitzungen; Benutzer/Sitzung im Log, getrennte Ausgaben und vorhandene Calc-Dokumente prüfen |
| EMS-Diagnose | Erst danach bewusst `--register --excel --takeover-existing`; realen EMS-Export auslösen, erstes angefordertes Interface/Member ermitteln und Logs sichern |

Der Wrapper lehnt bekannte Aktivierungsumleitungen (InprocServer32, TreatAs/AutoTreatAs/AutoConvertTo,
AppID mit LocalService/RunAs/RemoteServerName/DllSurrogate/ActivateAtStorage) ab. Solche Befunde nicht
durch pauschales Löschen von Office-Schlüsseln umgehen. Unbekannte Excel-IIDs oder Typinformationen
müssen zuerst auf Machbarkeit geprüft werden.

Das Originalbackup bleibt unverändert. Ein `.active-<ziel>.json`-Journal im geschützten Backupordner
hält die Originalbackup-ID vor der ersten Registry-Mutation fest. Nach Prozessabbruch oder verlorener
Besitzerkennung muss eine erneute Registrierung mit Hinweis auf die ursprüngliche Restore-ID abbrechen.
Wiederherstellung löscht das Journal erst nach erfolgreichem Restore/Audit; Originalbackups bleiben erhalten.

## Benötigte EMS-Befunde

Aus dem Benutzerlog des Diagnoseversuchs werden mindestens benötigt: erste angeforderte IID,
GetIDsOfNames-Namen, eventuell Invoke-DISPID/Flags/VARIANT-Typen und HRESULT sowie der konkret
übergebene Exportpfad. Zellwerte bleiben standardmäßig ausgeschaltet. Falls sie für die Diagnose nötig sind,
`IncludeCellValues` nur bewusst aktivieren; das Diagnosepaket enthält dann möglicherweise schützenswerte Daten.

Ein Fehler am ersten unbekannten Aufruf ist bei diesem Diagnose-Stand erwartbar. Er beweist weder einen
vollständigen Aufrufvertrag noch einen erfolgreich ersetzten Export. Nach jedem tatsächlich gemessenen
Implementierungsschritt den realen Export wiederholen. Keine vermuteten Workbooks-/Range-/Formatierungsaufrufe
als angeblich gemessen implementieren. Abnahme erst bei vollständigem Export ohne EMS-COM-Fehler und
korrekter Anzeige aller Daten in Calc, einschließlich weiterer tatsächlich verlangter Formatierungen.
