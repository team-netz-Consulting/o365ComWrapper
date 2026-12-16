# o365ComWrapper – Umsetzungsplan für Codex in VS Code

## Bearbeitungsstand 16.12.2026

Implementiert: Windows-x86-Projekt, unabhängiger XLSX-Konverter, nativer COM-Diagnoseserver,
Registry-/Backup-/Restore-Code, Konfiguration, Logs und Diagnosepaket. **62 automatisierte Prüfungen
und der Test des veröffentlichten CLI-Builds sind erfolgreich. Kein erfolgreicher EMS-Export nachgewiesen.**

Der gesamte Registrierungsablauf wurde mit einem In-Memory-Registry-Store und echten Backup-/Journaldateien
geprüft, einschließlich Originalbackups, Absturzschutz, Auditfehlern und Rollback. UAC-Abbruch/Argumentweitergabe
sind simuliert geprüft. Calc-Übergabe, Argumente, Benutzer und Sitzung sind mit einem echten Testprozess geprüft;
das ist kein LibreOffice-Anzeigetest. Abgehakte Kernfunktionen bedeuten keine operative Windows-Abnahme. Echte
Registry-Schreibzugriffe, Installation, ACLs unter UAC und Wiederherstellung auf einem Testsystem
sind weiterhin offen. Einträge ohne Haken können bereits Code enthalten, gelten ohne passende Prüfung
aber nicht als erledigt. Die 32-Bit-COM-Prüfung verwendete eine temporäre Klassenfabrik ohne Registry-Installation.

Die veröffentlichte EXE unter `artifacts/publish/win-x86-framework-dependent` benötigt .NET 10 x86.
Die Runtime-Pakete sind inzwischen vorhanden; Self-contained Publish und COM-Probe für 0.1.2 sind erfolgreich. Das finale
Signieren des neuen Pakets scheiterte hier am SignTool-Zeitlimit; kein neues signiertes Release finalisiert.
Signierter Installer, begrenzte SignTool-Aufrufe und opt-in-Tests für eine isolierte native Registry sind
vorbereitet. Installer/ACL/UAC-Kontowechsel, native Registry-Integration und Signierung sind nicht abgenommen.
EMS.EXE, originale Musterdatei und LibreOffice fehlen; die reale Aufrufsequenz und End-to-End-Abnahme
sind deshalb blockiert. Details: [README](../README.md), [Architektur](../docs/ARCHITECTURE.md),
[Testbericht](../docs/TEST-REPORT.md), [verbleibende Abnahme](../docs/ACCEPTANCE.md).

Ab 0.1.1 erlaubt `--diagnose --allow-elevated-diagnostics` einen manuell gestarteten Administrator-
Diagnosestub ohne Tabellenexport oder Calc. Standardaktivierung über Embedding erlaubt diesen Schalter
nicht. Host-Modus und tatsächlicher Erhöhungszustand werden geloggt. Der Benutzer hat den Administrator-
Probelauf für 0.1.1 bestätigt; die Modusgrenzen und die COM-Probe sind außerdem automatisiert geprüft.

## Arbeitsauftrag

Stand 0.1.30: Benutzertrace zeigt erfolgreiche Aktivierung ohne Erhöhung und Abbruch an der
AllowedInputDirectory-Prüfung. Ein sitzungsspezifischer TEMP-Pfad wird als Ursache vermutet;
der genaue Quellordner ist noch zu bestätigen. Standardvorlagen berücksichtigen jetzt `%TEMP%\EMS`
und den bisherigen Profilordner; individuelle Roots bleiben exklusiv. Quellpfad, Roots und TEMP
werden für die Diagnose protokolliert. Drei neue Tests simulieren getrennte Profile/Sitzungen,
konvertieren aus beiden Standardordnern und prüfen weiterhin Pfadgrenzen. Echter Benutzerexport
und gleichzeitige Terminalserversitzungen bleiben vor Ort zu bestätigen.

Stand 0.1.29: Automatischer COM-Start soll kein Fenster über Calc anzeigen. WinExe verhindert
das Anlegen eines Konsolenfensters; Embedding hängt sich an keine Konsole. Manuelle CLI-Befehle
nutzen weiterhin die Elternkonsole, Umleitungen bleiben erhalten. PE-Subsystem und consoleAttached
werden im veröffentlichten Exporttest geprüft. Globale Registrierung und Benutzer-/Sitzungskontext
bleiben bestehen. Installierte EXE einmal zentral aktualisieren.

Stand 0.1.28 / ausdrückliche Benutzeranforderung: Export muss auch im Administratorkonto möglich sein.
Diese Anforderung ersetzt die bisherige pauschale Sperre erhöhten COM-/Export-/Calc-Betriebs.
Normale Activation und --serve erlauben beide Tokenarten. Benutzer, Profil und Sitzung bleiben
erhalten; kein runas und kein Dienstkonto. Diagnose bleibt ohne Export. Die einmalige globale
Installation/Registrierung für alle Terminalserverbenutzer ist davon unabhängig.

Stand 0.1.27: EMS setzt ParseType=1, Pipe und 39 Spaltentypen erfolgreich; danach ist Refresh belegt.
Normaler Benutzerhost/COM-Aktivierung verbinden Refresh mit dem vorhandenen XLSX-Konverter und
Calc-Übergabe bei Visible=True. Diagnosemodi bleiben ohne Import. Der begrenzte Vertrag unterstützt
das gemessene lokale UTF-16-LE-Pipe-Format mit A1 und General/Text; Fehler behaupten keinen Erfolg.
Vier zusätzliche Tests prüfen Modell, Grenzen und einen vollständigen COM-Export/Calc-Testpeer
im Benutzerkontext (insgesamt 59 Fälle). Reale EMS-Folgeaufrufe und echte Calc-Anzeige bleiben offen.
Terminalserver-Anforderung: einmalige Installation/Registrierung für alle Benutzer; Laufzeit,
Pfade und Calc pro Benutzer/Sitzung. Keine pro-Benutzer-Registrierung und kein Dienstkonto.

Benutzerfreigabe vom 15.12.2026: Die wahrscheinlichen nächsten Textimport-Einstellungen sollen
gemeinsam ergänzt werden, da das EMS-Dateiformat bekannt ist. Diese Freigabe erweitert für die
18 in README genannten Diagnoseoptionen die bisherige Beschränkung auf einzeln gemessene Member.
Sie sind in 0.1.26 vorsorglich modelliert und werden gemeinsam geprüft; tatsächliche EMS-Werte
bleiben bis zum nächsten Trace offen. Kein Import-/Refresh-Erfolg darf dadurch vorgetäuscht werden.

Stand 0.1.26: EMS setzt RefreshPeriod=0 erfolgreich; danach ist TextFileParseType belegt.
Der unabhängige Diagnose-Enum 1/2, VT_I2-/VT_I4-Setter, VT_I4-Getter und typisiertes Logging sind
implementiert und werden in Prozessproben geprüft. Tatsächlicher EMS-Wert und Folgeaufrufe sowie
Anwendung auf Textdateien, Import/Refresh und Calc-Start bleiben offen.

Stand 0.1.25: EMS setzt AdjustColumnWidth=True erfolgreich; danach ist RefreshPeriod belegt.
Der unabhängige Diagnose-Minutenwert 0..32767, VT_I2-/VT_I4-Setter, VT_I4-Getter und typisiertes
Logging sind implementiert und werden in Prozessproben geprüft. Tatsächlicher EMS-Wert und
Folgeaufrufe sowie zeitgesteuerter Refresh, Import und Calc-Start bleiben offen.

Stand 0.1.24: EMS setzt SaveData=True erfolgreich; danach ist AdjustColumnWidth belegt.
Der unabhängige Diagnose-Boolean mit Initialwert True, Getter/Setter und typisiertem Logging ist
implementiert und wird in Prozessproben geprüft. Tatsächlicher EMS-Wert und Folgeaufrufe sowie
Anpassung der Spaltenbreiten, Import/Refresh und Calc-Start bleiben offen.

Stand 0.1.23: EMS setzt SavePassword=False erfolgreich; danach ist SaveData belegt.
Der unabhängige Diagnose-Boolean mit Initialwert False, Getter/Setter und typisiertem Logging ist
implementiert und wird in Prozessproben geprüft. Tatsächlicher EMS-Wert und Folgeaufrufe sowie
Anwendung beim Speichern, Import/Refresh und Calc-Start bleiben offen.

Stand 0.1.22: EMS setzt RefreshStyle=0 (Überschreiben) erfolgreich; danach ist SavePassword belegt.
Der unabhängige Diagnose-Boolean mit Initialwert False, Getter/Setter und typisiertem Logging ist
implementiert und wird in Prozessproben geprüft. Tatsächlicher EMS-Wert und Folgeaufrufe sowie
Anwendung beim Speichern, Import/Refresh und Calc-Start bleiben offen.

Stand 0.1.21: EMS setzt RefreshOnFileOpen=False erfolgreich; danach ist RefreshStyle belegt.
Der Diagnose-Enum 0/1/2, VT_I2-/VT_I4-Setter, VT_I4-Getter, Fehlerprüfung und getrennte Zustände sind
implementiert und werden in Prozessproben geprüft. Tatsächlicher EMS-Modus und Folgeaufrufe sowie
Anwendung auf Zeilen/Zellen beim Import und Calc-Start bleiben offen.

Stand 0.1.20: EMS setzt PreserveFormatting=True erfolgreich; danach ist RefreshOnFileOpen belegt.
Der unabhängige Diagnose-Boolean mit Initialwert False, Getter/Setter und typisiertem Logging ist
implementiert und wird in Prozessproben geprüft. Der tatsächliche EMS-Wert und folgende Einstellungen
sowie Öffnen-/Refresh-Verhalten, Import und Calc-Start bleiben offen.

Stand 0.1.19: EMS setzt FillAdjacentFormulas=False erfolgreich; danach ist PreserveFormatting
belegt. Der unabhängige Diagnose-Boolean mit Initialwert True, Getter/Setter und typisiertem Logging
ist implementiert und wird in Prozessproben geprüft. Tatsächlicher EMS-Wert, weitere Einstellungen,
Formatübernahme beim Refresh sowie Import/Calc-Start bleiben offen.

Stand 0.1.18: EMS setzt RowNumbers=False erfolgreich; danach ist FillAdjacentFormulas belegt.
Der unabhängige Diagnose-Boolean, sein Getter/Setter und typisiertes Logging sind implementiert
und in Prozessproben geprüft. Der tatsächliche EMS-Wert und folgende Einstellungen sowie
Formel-/Importverhalten und Calc-Start bleiben offen.

Stand 0.1.17: EMS setzt FieldNames=True erfolgreich; danach ist QueryTable.RowNumbers belegt.
Boolean-Getter/-Setter mit Diagnose-Initialwert False und unabhängigem Zustand sind implementiert
und in Prozessproben geprüft. Tatsächlicher EMS-Wert, weitere Importeinstellungen und deren
Anwendung bei Refresh sowie Calc-Start bleiben offen.

Stand 0.1.16: QueryTable.Name wird von EMS erfolgreich gesetzt; danach ist FieldNames belegt.
Boolean-Getter/-Setter mit Standard True, unabhängigem QueryTable-Zustand und typisiertem Logging
sind implementiert und in Prozessproben geprüft. Der tatsächliche EMS-Wert und die folgenden
Importeinstellungen sowie deren Anwendung beim Import müssen noch erfasst/umgesetzt werden.

Stand 0.1.15: Tatsächliches EMS-QueryTables.Add verwendet TEXT mit bekannter HTML-Quelle, Ziel A1,
ohne SQL und funktioniert diagnostisch. Danach ist QueryTable.Name belegt. BSTR-Getter/-Setter,
Unicode, Diagnose-Längengrenze, Fehlerfälle und datensparsame Name-Protokollierung sind implementiert
und in Prozessproben geprüft. Folgende QueryTable-Member, Import und Calc-Start bleiben offen.

Stand 0.1.14: Worksheet.QueryTables funktioniert. EMS fordert erneut A1 an und danach ist
QueryTables.Add belegt. Eigene Connection-/Destination-/Sql-Bindung und QueryTable-Diagnoseobjekt
sind implementiert; Range-Marshalling, optionale Werte, Fehlerfälle und Lebensdauer sind geprüft.
Keine Verbindung, Abfrage oder Datei wird ausgeführt/gelesen. Tatsächliche EMS-Argumente, weitere
QueryTable-Member und der Import-/Calc-Vertrag bleiben offen.

Stand 0.1.13: Range.Select auf A1 funktioniert im EMS-Zieltest. Danach ist Worksheet.QueryTables
belegt. Die schreibgeschützte Sammlung wird als eigenes Diagnoseobjekt mit stabiler Identität und
referenzgezählter Elternkette geführt. Workbooks.Add wird auf ihr nicht wiederverwendet. Aufrufe
auf QueryTables und damit der tatsächliche Importvertrag müssen noch erfasst werden.

Stand 0.1.12: EMS-Range-Abfrage liefert A1 mit S_OK; danach ist Range.Select belegt. Die
Diagnoseauswahl ohne Zell-/UI-Änderung ist implementiert. Methodensignatur, Fehlerfälle, Ablehnung
auf inaktivem Workbook und Bereinigung werden in Prozessproben geprüft. Der folgende EMS-Aufruf,
Zellinhalte, Import und Calc-Start bleiben offen.

Stand 0.1.11: ProtectContents funktioniert im Zieltest, danach fehlt Application.Range.
Begrenzte A1-Adressprüfung und eigenständiges Range-Diagnoseobjekt mit referenzgezählter Bindung an
das aktive Blatt sind implementiert. Positions-/Namensargumente, optionale Endpunkte, Bereichsgrenzen
und Lebensdauer werden geprüft. Die tatsächliche EMS-Adresse und folgende Range-Member sind noch
unbekannt; Zellinhalte, Import und Calc-Start bleiben offen.

Stand 0.1.10: ActiveSheet funktioniert im EMS-Zieltest. Danach ist Worksheet.ProtectContents in
zwei Versuchen belegt. Der schreibgeschützte Diagnose-Getter liefert VT_BOOL/False; Rückgabetyp,
Objektabgrenzung, abgelehnte Schreibzugriffe/Argumente und Verhalten nach Quit sind in Prozessproben
geprüft. Tatsächlicher EMS-Getter und folgende Blattzugriffe sowie Tabellenimport/Calc-Start bleiben offen.

Stand 0.1.9: Tatsächliches EMS-Add ist ohne Argumente erfolgreich. Danach ist
Application.ActiveSheet belegt. Ein eigenes Worksheet-Diagnoseobjekt pro Workbook, aktive Zuordnung,
Nothing vor Add und die referenzgezählte Worksheet/Workbook/Application-Kette sind implementiert und
in Prozessproben geprüft. Weitere Worksheet-Member sowie Tabellenimport/Calc-Start bleiben offen.

Stand 0.1.8: Workbooks funktioniert im EMS-Zieltest; `add` ist als nächste Methode in zwei Versuchen
belegt. Workbooks.Add liefert nun ein eigenes Workbook-Diagnoseobjekt und akzeptiert den optionalen
Template-Parameter typisiert. Keine Vorlagendatei wird importiert. Prozessproben prüfen Argumente,
Objekttrennung und Lebensdauer. Tatsächliche EMS-Add-Argumente und folgende Workbook-Member sind offen.

Stand 0.1.7: EMS setzt Visible=False erfolgreich; danach sind `workbooks` und `quit` belegt.
Eigenständiges Workbooks-Diagnoseobjekt mit Application-Rückverweis und referenzgezählter Lebensdauer
sowie Diagnose-Quit sind implementiert und über Prozessgrenzen geprüft. Die auf Workbooks benötigte
Methode und ihre Argumente sind weiterhin unbekannt. Kein Tabellenimport/Calc-Start über COM.

Stand 0.1.6: EMS-Test mit Versionsvorgabe 16.0 erreicht `visible`; Screenshot bestätigt Fehler 36,
Zeile 81. Visible wird als lesbarer/schreibbarer Diagnose-Boolean pro Objekt geführt. Kein Fensterstart
oder Tabellenexport durch diese Eigenschaft. Getter/Setter und Fehlerfälle sind in den Prozessproben
geprüft; die tatsächliche EMS-Invoke-Signatur muss nach Namensauflösung noch erfasst werden.

Stand 0.1.5: Passendes Log PID 74020 bestätigt ausschließlich Application/Version mit S_OK.
Expliziter manueller Diagnoseparameter `--diagnostic-excel-version 16.0` erlaubt einen kontrollierten
Versionsvergleich. Vorgabe wird geloggt und ist für automatische Aktivierung gesperrt.
Ob EMS damit weitere Methoden aufruft, muss auf dem Ziel erfasst werden; Export bleibt offen.

Stand 0.1.4: Echtes EMS-JSONL bestätigt Application mit S_OK und danach unbekanntes `version`
(LCID 2048/0/9). Version liefert jetzt die tatsächliche Wrapper-Version als schreibgeschützten BSTR.
COM-Proben prüfen Inhalt, Freigabe, LCIDs und Zugriffsschranken. EMS-Versionsprüfung und weitere
Member sind noch nicht bekannt; keine erfolgreiche Exportabnahme.

Stand 0.1.3: Screenshot belegt `application` in `of_connecttoexcel`, Zeile 72, Fehler 36.
Schreibgeschützte Application-Eigenschaft liefert dasselbe IDispatch-Objekt; echte Prozessprobe
prüft Ergebnisreferenz, Identität und abgelehnte Schreibzugriffe. Weitere EMS-Aufrufe bleiben offen.

Stand 0.1.2: Der aktuelle Fehlertrace belegt fehlendes `Excel.Application\CurVer` bei der
EMS-Erkennung. Registrierung und Backup umfassen jetzt auch `Excel.Application.16\CLSID`.
Alte Originalbackups bleiben unverändert wiederherstellbar; vor einem Wechsel erst alte Registrierung
wiederherstellen. Manuelle Diagnose wartet 600 Sekunden und protokolliert Clientzähler/Shutdown.
Erkennung im EMS und Excel-Methoden sind weiterhin auf dem Ziel zu prüfen.

Implementiere eine Windows-Anwendung namens **o365ComWrapper** mit der ausführbaren Datei `o365ComWrapper.exe`. Sie ersetzt für einen definierten EMS-Export die benötigte Excel-COM-Funktionalität und übergibt die erzeugten Tabellen an LibreOffice Calc. Microsoft Office darf auf dem Zielsystem nicht erforderlich sein. EMS bleibt unverändert; sein Quellcode steht nicht zur Verfügung.

Arbeite die Aufgaben in ihrer Reihenfolge ab. Markiere nur tatsächlich implementierte und geprüfte Aufgaben als erledigt. Halte Annahmen, offene Schnittstellen und Testergebnisse in der Projektdokumentation fest. Ein erfolgreicher Dateikonverter ist noch kein erfolgreicher COM-Ersatz. Keine vollständige Excel-Kompatibilität versprechen.

## Gesicherte Ausgangslage

- Aufrufende Anwendung: `EMS.EXE`, 32 Bit, beobachteter Installationspfad `C:\sfsoftware\EMS`.
- EMS löst den ProgID `Excel.Application` zur CLSID `{00024500-0000-0000-C000-000000000046}` auf und greift auf die 32-Bit-COM-Registrierung zu.
- Excel startet im Mitschnitt mit `/automation -Embedding`.
- Vor der COM-Aktivierung schreibt EMS eine vollständige Exportdatei unter `%LOCALAPPDATA%\Temp\EMS`.
- Beobachteter Name: `Suchliste Arbeitsaufträge_15.12.2026_Administrator.html`. Datum und Benutzer sind variabel.
- Trotz `.html` ist der Inhalt delimitergetrennter Text: UTF-16 LE mit BOM, Trennzeichen `|`, Textbegrenzer `"`, CRLF.
- Musterdatei: 1.824 Byte, Kopfzeile und ein Datensatz, jeweils 39 Nutzspalten und eine zusätzliche leere Spalte durch abschließendes `|`.
- Anschließend liest Excel genau diese Datei. Die COM-Methoden und weitere Formatierungsschritte sind im Procmon-CSV nicht sichtbar.
- Beispiele schützenswerter Werte: `LS1192015`, `24-67152`, `060205*Laugen`, `00:00`, deutsche Datumswerte und `723,34`.
- Registry-Abfragen allein beweisen weder Late Binding noch die vollständige Menge angeforderter Interfaces.

## 1. Projekt und technische Grundlage

- [x] C#/.NET für Windows verwenden; eine aktuell unterstützte LTS-Version anhand offizieller Dokumentation auswählen und in `global.json` fixieren.
- [x] COM-Server als separaten lokalen EXE-Server entwerfen. Nicht davon ausgehen, dass eine beliebige .NET-EXE oder `[ComVisible]` allein einen aktivierbaren COM-EXE-Server ergibt.
- [x] Einen durchgängig unterstützten Weg für COM-Class-Factory, Aktivierungsregistrierung, IDispatch und Marshaling auswählen und in einer Architekturentscheidung dokumentieren.
- [x] Zunächst x86 als Ziel für Diagnose und Auslieferung verwenden. Cross-Bitness ist bei lokalen COM-Servern grundsätzlich möglich, wird aber nicht als Voraussetzung benötigt.
- [x] Selbstständige Windows-x86-Auslieferung ermöglichen; ohne Office, Office-PIAs oder Interop-Assemblies mit Office-Laufzeitabhängigkeit.
- [x] VS-Code-Tasks für Build, Tests und Publish sowie Debug-Konfiguration anlegen.
- [x] Komponenten trennen: CLI/Host, COM, Registry/Backup, Parser/Konverter, LibreOffice-Start und Tests.
- [x] Keine Änderungen an der Registry durch Build, Unit-Tests oder normalen Debug-Start.

## 2. Betriebsarten der EXE

- [x] Ohne Argumente: Konfiguration laden, Registrierung ausschließlich lesend prüfen und verständlichen Status mit möglichen nächsten Schritten anzeigen.
- [x] Fehlt die eigene Registrierung, interaktiven Installationsablauf anbieten: Status anzeigen, erforderliches Backup erstellen, anschließend registrieren.
- [x] `--status`: eigene und vorhandene Excel-Registrierung, Registry-Scope/-View, Dateipfade und LibreOffice-Verfügbarkeit melden; keine Mutation und keine UAC-Abfrage.
- [x] `--register`: Installation/Registrierung; vorhandene Fremdregistrierung nur mit ausdrücklich gewähltem Übernahmemodus ersetzen, z. B. `--takeover-existing`.
- [x] Für `--register`, `--unregister` und `--restore <backup-id>` Administratorrechte prüfen; bei Bedarf dieselbe EXE über UAC mit `runas` und sicher übergebenen Argumenten neu starten.
- [x] UAC-Abbruch als verständlichen Abbruch ohne Registry-Änderungen behandeln. Keine dauerhaft erhöhte Anwendung per Manifest verlangen.
- [x] COM-Aktivierung über `-Embedding` bzw. `/Embedding` unterstützen; beobachtetes `/automation` akzeptieren. In diesem Modus niemals Installationsdialoge oder UAC starten.
- [x] `--convert <datei> [--open]`: Parser/Konverter unabhängig von COM prüfen.
- [x] `--diagnose`: kontrollierter COM-Diagnosemodus auf einem Testsystem; keine stille Installation.
- [x] `--unregister`: ausschließlich eigene Registrierung entfernen, Eigentümerschaft prüfen und Wiederherstellung anbieten bzw. gewählte Restore-Option ausführen.
- [x] `--restore <backup-id>` und `--validate-settings` implementieren.
- [x] Eindeutige Exitcodes für Erfolg, Konfigurationsfehler, fehlende Rechte/UAC-Abbruch, Registry-Konflikt, Backup-/Restore-Fehler, Konvertierungs- und COM-Fehler dokumentieren.

## 3. Registrierung, Backup und Wiederherstellung

- [x] Native Registry-APIs verwenden und HKLM/HKCU sowie Registry32/Registry64 explizit unterscheiden. HKCR ist eine zusammengeführte Ansicht und kein geeignetes Backup-Ziel.
- [x] Vor Änderungen ermitteln, welche ProgID-/CLSID-Schlüssel und Werte effektiv für den 32-Bit-EMS-Prozess gelten, einschließlich möglicher benutzerspezifischer Überschreibungen.
- [x] Eigene Produktidentität/CLSID für Diagnose vorsehen; produktive Zuordnung von `Excel.Application` und der angefragten Excel-CLSID bewusst entwerfen und dokumentieren.
- [x] Nur die minimal erforderlichen Zuordnungen ändern; keine kompletten Office-Registrierungsbäume löschen oder pauschal übernehmen.
- [x] Vor jeder ersten Übernahme vorhandener Einträge ein dauerhaftes, überprüftes Backup sämtlicher tatsächlich zu ändernder Werte/Unterbäume erstellen.
- [x] Fehlen ursprüngliche Schlüssel, diesen Zustand ebenfalls sichern: Restore muss vom Wrapper neu erzeugte Einträge wieder entfernen können.
- [x] Backup mit eindeutiger ID, UTC-Zeit, Version, Rechner, Scope, Registry-View, ursprünglichen Werttypen/-daten und Änderungsmanifest versehen. Integritätsprüfung und gegebenenfalls relevante ACLs berücksichtigen.
- [ ] Restore-Pfad gegen Änderungen durch nicht berechtigte Benutzer schützen. Backup unter `%ProgramData%\o365ComWrapper\Backups` mit passenden ACLs ablegen.
- [x] Backup speichern, erneut einlesen und validieren, bevor die erste Registry-Mutation erfolgt. Bei Backupfehler abbrechen.
- [x] Erstes Originalbackup bei wiederholter Registrierung/Update niemals durch den bereits installierten Wrapper-Zustand ersetzen.
- [x] Eigenen Installationszustand mit Besitzerkennung und verifizierbarem EXE-Pfad erfassen; Wiederholungsregistrierung idempotent ausführen.
- [ ] `LocalServer32` korrekt und mit gequotetem absoluten EXE-Pfad eintragen. EXE nur aus einem administrativ geschützten Installationsordner registrieren.
- [ ] Nach Registrierung effektive Auflösung in einem 32-Bit-Testclient prüfen.
- [x] Bei Teilfehlern anhand des Änderungsmanifests zurückrollen; unvollständiges Rollback ausdrücklich melden.
- [x] Bei Restore/Deinstallation spätere Fremdänderungen erkennen und nicht blind überschreiben; Konflikt mit konkretem Wiederherstellungsweg melden.
- [x] HKCU-Überschreibungen anderer Sitzungen/Benutzer nicht still verändern. Bei Terminalservern Konfigurationskonflikte benennen.
- [x] Auch ohne vorhandenes Office sichern, welche Einträge ursprünglich nicht existierten; neue Registrierung anschließend wieder vollständig entfernbar machen.

## 4. COM-Diagnose vor endgültiger Implementierung

- [ ] Isolierten Testrechner/-benutzer verwenden. Vorhandenes Excel nicht ungesichert überschreiben.
- [x] Aktivierung, angefragte Interface-IDs, `QueryInterface`, `GetIDsOfNames` und `Invoke` mit DISPIDs, Aufruftypen, Argumenttypen und HRESULTs protokollieren.
- [x] Grenzen transparent machen: Ein Diagnose-Stub sieht nur Aufrufe bis zum ersten nicht ausreichend unterstützten Aufruf. Er ist keine automatische vollständige Aufzeichnung eines erfolgreichen Exports.
- [ ] Prüfen, ob EMS Late Binding über IDispatch oder bestimmte Excel-Interfaces/Typinformationen verlangt. VTable-Aufrufe werden nicht automatisch durch IDispatch abgedeckt.
- [ ] Mit minimalen Rückgabeobjekten schrittweise bis zu einem vollständigen Export gelangen und reale Aufrufsequenz dokumentieren.
- [ ] Kandidaten wie Application, Workbooks, Workbook, Worksheet, Range, Visible, DisplayAlerts, Open, Close und Quit nur nach tatsächlicher Anforderung implementieren; Namen sind zunächst Hypothesen.
- [ ] Benötigte optionale Parameter, benannte Argumente, VARIANT/SAFEARRAY, Objektlebensdauer und Fehlersemantik erfassen.
- [ ] Wenn spezielle Interfaces verlangt werden, Machbarkeit neu bewerten und Befund dokumentieren; keine erfolgreiche Kompatibilität vortäuschen.

## 5. COM-Wrapper und Übergabe

- [x] Benötigte Klassenfabrik und Serverlebensdauer einschließlich Registrierung bei COM, Message Pump/Apartment-Modell und geordnetem Shutdown implementieren.
- [ ] Nur gemessene Excel-Funktionen unterstützen und Rückgabeobjekte konsistent halten.
- [x] Unbekannte Methoden mit verständlichem Log und passendem COM-Fehler beantworten; keine pauschalen Erfolgsmeldungen.
- [ ] Den von EMS tatsächlich übergebenen Dateipfad übernehmen. Nicht einfach die neueste Datei eines globalen Ordners öffnen.
- [ ] Unterstützte lokale Exportpfade und Dateiformate validieren; bei ungültigen oder unerwarteten Pfaden klar abbrechen.
- [ ] HTML-Exportdatei über den Parser in eine echte XLSX-Datei überführen und optional in Calc öffnen.
- [ ] Ausgabedatei fertigstellen, bevor der Öffnen-Aufruf Erfolg meldet. Bei Fehlern HRESULT, Benutzerhinweis und Log zusammenführen.
- [ ] Falls EMS weitere Formatierungen nach Open setzt, diese berücksichtigen oder Grenzen ausdrücklich dokumentieren.
- [ ] Mehrere gleichzeitige Exporte und mehrere Windows-/RDP-Sitzungen voneinander isolieren; keine globale einzelne aktive Arbeitsmappe.
- [ ] Ein mögliches `Quit` von EMS darf keine bereits vom Benutzer anderweitig geöffneten Calc-Dokumente schließen.

## 6. Dateiparser und XLSX-Erzeugung

- [x] Streamingfähigen Parser für UTF-16-LE mit BOM, `|`, doppelte Anführungszeichen, leere Werte, escaped Quotes und eingebettete Zeilenumbrüche implementieren oder bewährte Bibliothek konfigurieren.
- [x] Eine abschließende leere Zusatzspalte nur nach konsistenter Prüfung entfernen; echte leere Nutzspalten erhalten.
- [x] Feldanzahl gegen Kopfzeile prüfen; fehlerhafte Zeilen mit Zeilennummer melden.
- [x] Standardmäßig alle Werte explizit als Text schreiben. Keine Formeln aus Werten mit `=`, `+`, `-` oder `@` erzeugen.
- [x] Optionale typisierte Spalten ausschließlich über explizite Spaltenregeln konfigurieren; bei Zahlen/Datum Kultur `de-DE` beachten.
- [x] Führende Nullen, Umlaute, Kennungen, Uhrzeiten, Leerzeichen und mehrzeilige Notizen verlustfrei erhalten.
- [x] XLSX ohne Office über geeignete, lizenzgeprüfte Bibliothek erzeugen. Keine HTML-/Textdatei lediglich in `.xlsx` umbenennen.
- [x] Konfigurierbare Kopfzeile, Autofilter und fixierte erste Zeile vorsehen; Spaltenbreiten begrenzen.
- [x] Im Benutzer-Ausgabeordner atomar über temporäre Datei schreiben; eindeutige Namen bei Kollisionen.
- [x] Quelldatei unverändert lassen. Größenlimits, Readiness-Retry und Timeouts berücksichtigen.

## 7. LibreOffice starten

- [x] Konfigurierten Pfad zu `soffice.exe` verwenden; optional bekannte Installationspfade prüfen.
- [x] Calc mit getrennten Argumenten, ohne Shell-Konkatenation und mit korrekt behandeltem Dateipfad starten.
- [ ] Öffnen im Benutzerkontext der aufrufenden Sitzung; COM-Export darf nicht im erhöhten Installationsprozess laufen.
- [x] Fehlendes LibreOffice verständlich melden; bereits erfolgreich erzeugte XLSX behalten und deren Pfad nennen.
- [x] Keine pauschale Beendigung von `soffice.exe` oder `soffice.bin`.

## 8. appsettings.json

- [x] `appsettings.json` neben der EXE mit stark typisierter Validierung implementieren; bei ungültiger Konfiguration vor Mutationen abbrechen.
- [x] Relative Pfade gegen eine dokumentierte Basis auflösen, Umgebungsvariablen im richtigen Benutzerkontext expandieren.
- [ ] Maschinenkonfiguration administrativ schützen; benutzerbezogene Ausgabe-/Logpfade erst im Exportprozess auflösen.
- [x] Beispielkonfiguration anlegen und jeden Parameter dokumentieren:

```json
{
  "Registration": {
    "Scope": "LocalMachine",
    "RegistryView": "Registry32",
    "BackupDirectory": "%ProgramData%\\o365ComWrapper\\Backups",
    "RequireBackup": true
  },
  "Conversion": {
    "AllowedInputDirectory": "%LOCALAPPDATA%\\Temp\\EMS",
    "Delimiter": "|",
    "Encoding": "utf-16",
    "AllColumnsAsText": true,
    "Culture": "de-DE",
    "OutputDirectory": "%LOCALAPPDATA%\\o365ComWrapper\\Exports",
    "ReadinessTimeoutSeconds": 15,
    "MaxInputBytes": 52428800
  },
  "LibreOffice": {
    "ExecutablePath": "C:\\Program Files\\LibreOffice\\program\\soffice.exe",
    "OpenAfterConversion": true
  },
  "Logging": {
    "Level": "Information",
    "Directory": "%LOCALAPPDATA%\\o365ComWrapper\\Logs",
    "RetentionDays": 14,
    "MaxFileSizeMB": 10,
    "IncludeCellValues": false
  }
}
```

- [x] `RequireBackup=false` nicht als Umgehung einer vorhandenen Fremdregistrierung zulassen; unsichere Konfiguration ablehnen.
- [ ] Administrative Vorgänge getrennt unter `%ProgramData%\o365ComWrapper\Logs` protokollieren, damit UAC mit anderem Administratorkonto Benutzerpfade nicht verwechselt.

## 9. Logging und Diagnose

- [x] Strukturierte, rollierende Logdateien mit Zeitstempel/Zeitzone, Version, PID, Sitzungs-ID, Korrelations-ID, Ereignis und Ergebnis schreiben.
- [ ] Registrierung vorher/nachher, Backup-ID, Restore, COM-Aktivierung/-Fehler, Parserergebnis, Ausgabe und Calc-Start protokollieren.
- [x] Zellwerte standardmäßig nicht loggen. Diagnoseargumente nur nach expliziter Aktivierung und mit dokumentiertem Datenschutzumfang erfassen.
- [x] Größenlimit, Aufbewahrung und gleichzeitige Prozesse unterstützen; keine gemeinsamen Dateien verschiedener Benutzer unsicher mischen.
- [x] Bei Logfehlern Rückfallausgabe anbieten. Registrierungsänderungen ohne nachvollziehbares administratives Audit abbrechen.
- [x] Diagnosepaket mit Konfiguration ohne Geheimnisse, Registry-Status und auswählbaren Logs exportieren; keine Quelldaten automatisch einschließen.

## 10. Prüfungen und Abnahmekriterien

- [x] Parser-Tests: Musterformat, Umlaute, führende Nullen, leere Felder, `|` im Text, escaped Quotes, mehrzeilige Werte, zusätzliche leere Endspalte und beschädigte Zeilen.
- [x] XLSX erneut einlesen und Werte/Zelltypen prüfen, einschließlich formelähnlicher Texte und deutscher Dezimalwerte.
- [x] Registry-Tests für leeren Ausgangszustand, Fremdregistrierung, erneute Registrierung, fehlerhaftes Backup, Teilfehler/Rollback und spätere Fremdänderungen.
- [x] Unit-Tests über abstrahierten Registry-Zugriff; echte Registry-Integrationstests ausschließlich opt-in in isolierter Windows-Testumgebung.
- [ ] 32-Bit-COM-Testclient prüft Aktivierung und tatsächlich benötigte Aufrufsequenz ohne Office.
- [ ] UAC-Abbruch und Administratorkonto-Wechsel prüfen; Export im tatsächlichen EMS-Benutzerkontext, einschließlich Administrator, prüfen.
- [x] End-to-End-Test mit echter EMS-Anwendung und LibreOffice auf einem Rechner ohne Microsoft Office durchführen.
- [ ] Mehrere Exporte, Unicode-/Leerzeichenpfade und parallele Benutzersitzungen prüfen.
- [ ] Backup/Restore stellt ursprüngliche Einträge wieder her bzw. entfernt ursprünglich fehlende Einträge; andere COM-Anwendungen bleiben unberührt.
- [ ] Erfolg erst melden, wenn EMS den Export ohne COM-Fehler beendet, die vollständige Tabelle erzeugt wird und Calc sie korrekt anzeigt.

## 11. Lieferumfang

- [x] Solution und Quellcode samt Dependency-/Lizenzübersicht.
- [x] `o365ComWrapper.exe` als veröffentlichte Windows-x86-Anwendung mit erforderlichen Begleitdateien.
- [x] `appsettings.json`, README mit Installations-, Status-, Diagnose-, Restore- und Deinstallationsbeispielen.
- [x] Architekturentscheidung zur COM-Technik, Liste unterstützter Excel-Aufrufe und bekannte Grenzen.
- [x] Automatisierbarer Build/Publish sowie nachvollziehbarer Testbericht; nicht ausgeführte Windows-/EMS-Tests ausdrücklich kennzeichnen.

## Startanweisung für Codex

> Lies diese todo.md vollständig. Prüfe Repository und vorhandene AGENTS.md. Beginne mit Projektgerüst, Registry-Status/Backup/Restore, Parser und unabhängigem Konverter. Implementiere danach den COM-Diagnosepfad und erweitere ihn anhand tatsächlich beobachteter EMS-Aufrufe. Nutze offizielle Dokumentation für die konkrete COM-Servertechnik. Erzeuge keine fingierten Ergebnisse für Tests, die nur unter Windows mit EMS möglich sind. Führe keine produktive Registry-Übernahme aus; liefere die prüfbare Implementierung und dokumentierte Befehle dafür. Aktualisiere die Checkliste und dokumentiere verbleibende Blocker.
