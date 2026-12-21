# o365ComWrapper

Windows-x86-COM-Wrapper mit begrenztem EMS-TEXT-Export und Diagnosemodus, Stand 0.1.31.

## Programmzweck

o365ComWrapper ermöglicht den Tabellenexport aus der bestehenden Windows-Anwendung EMS nach
LibreOffice Calc. EMS verwendet dafür ursprünglich die COM-Schnittstelle von Microsoft Excel.
Der Wrapper stellt die für den untersuchten EMS-Export benötigten Aufrufe bereit und übernimmt
die Umwandlung der Exportdatei in eine Excel-kompatible `.xlsx`-Datei. Für diesen Exportablauf
ist keine Installation von Microsoft Excel erforderlich.

Der EMS-Export einschließlich Calc-Start wurde vom Anwender auf dem Terminalserver als
Administrator erfolgreich bestätigt. Der unterstützte Umfang richtet sich nach diesem gemessenen
EMS-Ablauf; die vollständige Excel-Objektschnittstelle wird nicht implementiert. Andere
EMS-Exportvarianten und der gleichzeitige Betrieb mehrerer Terminalserverbenutzer sind gesondert
zu prüfen.

### Ablauf eines Exports

1. EMS fordert über `Excel.Application` einen 32-Bit-COM-Server an.
2. Der Wrapper übernimmt die Tabellen- und Textimport-Einstellungen von EMS.
3. Bei `QueryTable.Refresh` liest er die lokale EMS-Datei: UTF-16-LE mit BOM und Pipe-Trennzeichen,
   trotz der Dateiendung `.html`. Der bestätigte Export enthält 39 Spalten.
4. Er erstellt eine `.xlsx`-Datei und berücksichtigt die von EMS übergebenen Text- und
   General-Spaltentypen. Textkennungen behalten beispielsweise führende Nullen.
5. Bei angeforderter Sichtbarkeit öffnet er die fertige Datei in LibreOffice Calc.

Die Quelldatei bleibt unverändert. Ausgaben und Fehler werden protokolliert. Der automatische
COM-Start läuft ab Version 0.1.29 ohne Konsolenfenster.

Der EMS-Import berücksichtigt auch nicht maskierte innere Anführungszeichen in umschlossenen
Textfeldern, wie sie im Fehlerbericht vom 21.12.2026 vorkommen. Diese Zeichen bleiben im Zelltext
erhalten. Regulär verdoppelte Anführungszeichen, eingebettete Pipes und mehrzeilige Zellen
werden weiterhin unterstützt; unvollständig umschlossene Felder führen zu einem Fehler.

Ab Version 0.1.31 erscheint bei erfolgreicher COM-Aktivierung im Exportmodus ein eigenes
Statusfenster in der Benutzersitzung: zuerst „EMS-Export wird vorbereitet …“, beim Warten auf
die Datei ein laufender Balken und anschließend Prozentwerte für Einlesen/Prüfen,
Spaltenbreiten und XLSX-Erstellung. Die Prozentwerte beziehen sich auf die Verarbeitung im
Wrapper; die vorherige Dateierstellung in EMS kann nicht gemessen werden. Das Fenster bleibt
auch während synchroner COM-Aufrufe bedienbar. „Ausblenden“ oder das Schließen des Fensters
bricht den Export nicht ab. Bei einem neuen Export erscheint wieder ein Fenster.

Nach erfolgreicher Übergabe an LibreOffice schließt sich das Fenster automatisch. Wenn EMS
die Sichtbarkeit erst später freigibt, zeigt es bis dahin eine Wartemeldung. Bei deaktiviertem
automatischem Öffnen schließt es nach dem Fertigstellen der XLSX. Import- und Übergabefehler
bleiben bis zum Schließen sichtbar, auch wenn EMS seine COM-Objekte bereits freigegeben hat.
Der Wrapper beendet sich danach über seine normale Leerlauffrist. Diagnosemodus und reine
CLI-Konvertierung öffnen kein Fortschrittsfenster. Eine nicht verfügbare Oberfläche wird
protokolliert und verhindert den Export nicht.

### Einsatz auf einem Terminalserver

Ein Administrator installiert das Programm einmal zentral und registriert es für alle Benutzer
unter **HKLM / Registry32**. Dabei wird die vorhandene Excel-Zuordnung vor einer Übernahme
gesichert, damit sie wiederhergestellt werden kann. Einzelheiten stehen in der
[Installationsanleitung](Install/README.md).

EMS aktiviert anschließend den installierten Wrapper bei Bedarf. COM-Server, Exportdateien,
Logs und Calc laufen im jeweiligen Benutzerkontext und in dessen Sitzung. Auch der Export aus
dem Administratorkonto ist unterstützt. Die Anwendung benötigt keinen Windows-Dienst und keine
Registrierung pro Benutzer.

Standardpfade werden pro Benutzer aufgelöst:

| Inhalt | Standardpfad |
|---|---|
| EMS-Eingabedateien | `%TEMP%\EMS` sowie der bisherige Profilpfad `%LOCALAPPDATA%\Temp\EMS` |
| Fertige Tabellen | `%LOCALAPPDATA%\o365ComWrapper\Exports` |
| Laufzeitprotokolle | `%LOCALAPPDATA%\o365ComWrapper\Logs` |
| Registrierungssicherungen | `%ProgramData%\o365ComWrapper\Backups` |

Die gemeinsame `appsettings.json` legt unter anderem Eingabeverzeichnis, Ausgabeverzeichnis und
LibreOffice-Pfad fest. Auf Terminalservern muss das Eingabeverzeichnis zum tatsächlichen EMS-Pfad
passen; Umgebungsvariablen wie `%TEMP%` werden in der jeweiligen Sitzung ausgewertet.

### Export und Diagnose unterscheiden

Für einen manuellen Exporttest bei vorhandener Registrierung:

```powershell
.\app\o365ComWrapper.exe --serve --excel
```

EMS anschließend im selben Benutzer- und Sitzungskontext starten. Im dauerhaft installierten
Betrieb startet COM den Wrapper automatisch; der manuelle Aufruf entfällt.

`--diagnose` zeichnet COM-Aufrufe auf und führt keinen Dateiimport oder Calc-Start aus.
`--convert <datei> --no-open` prüft die Dateikonvertierung unabhängig von EMS und COM.

### Bestandteile im Git-Repository

Der Ordner [Install](Install/README.md) mit Build-, Installations-, Prüf- und
Wiederherstellungs-Testskripten ist versioniert. Er liegt bereits innerhalb des Repositorys.
Erzeugte Pakete unter `Install/Releases`, Protokolle unter `Install/BuildLogs` und sonstige
Buildartefakte unter `artifacts` sind über `.gitignore` ausgeschlossen.

Technische Details: [Architektur](docs/ARCHITECTURE.md), [Testbericht](docs/TEST-REPORT.md),
[Umsetzungsplan](o365ComWrapper/todo.md) und [verbleibende Betriebsabnahme](docs/ACCEPTANCE.md).

Vorliegendes Binärpaket: `artifacts/publish/win-x86/o365ComWrapper.exe`.
Es enthält die **.NET-10-x86-Runtime**. Self-contained-Publish und COM-Prozessprobe für 0.1.31 sind geprüft.
Die Signierung des vorherigen Releases lief hier ins Zeitlimit;
ein vollständig signiertes neues Paket muss daher lokal mit `Install\Build-Release.ps1` erstellt werden.

## Bauen und ausliefern

Voraussetzung für die Entwicklung: Windows und .NET SDK **10.0.405** oder neuerer Patch derselben
10.0.4xx-Linie, über `global.json` mit `latestPatch` ausgewählt.
.NET 10 ist die gewählte LTS-Linie; Microsoft nennt Support bis November 2028
([Support Policy](https://dotnet.microsoft.com/en-us/platform/support/policy)).

Alternativ führt `.\scripts\Build.ps1` Build, Tests und Self-contained-Publish aus;
`.\scripts\Build.ps1 -FrameworkDependent` erstellt den Ersatzbuild. Mit
`.\scripts\Test-Published.ps1` lässt sich dessen CLI-/COM-Prüfung wiederholen (Standardbenutzer,
ca. 30 Sekunden, ausschließlich eigene flüchtige COM-Klassenfabrik, keine Registry-Installation).

Für ein **signiertes Release** ist `.\Install\Build-Release.ps1` vorgesehen. Es verwendet den Fingerabdruck
`880D15EC20A7084AEA80EF86ED47DEEEDC6B3F70`, erstellt standardmäßig ein Self-contained-x86-Paket und prüft
Signaturen und Zeitstempel. Parameter, Voraussetzungen und fehlende Runtime-Pakete: [Install/README.md](Install/README.md).

Neu vorhanden sind ein geschützter [Installer](Install/Install-Release.ps1), ein explizit isolierter
[nativer Registry-Test](Install/Test-IsolatedRegistry.ps1) und der [Abnahmeablauf](docs/ACCEPTANCE.md).
Der Installer übernimmt keine Excel-Registrierung. Er verifiziert die geschützte Kopie, bevor sie für
Standardbenutzer lesbar wird, und überschreibt keine bestehende Installation.

```powershell
dotnet build o365ComWrapper.slnx -m:1
dotnet run --project tests/o365ComWrapper.Tests
dotnet publish o365ComWrapper/o365ComWrapper.csproj -c Release -r win-x86 --self-contained true -o artifacts/publish/win-x86
# Ersatzbuild mit vorhandener .NET-10-x86-Runtime:
dotnet publish o365ComWrapper/o365ComWrapper.csproj -c Release -r win-x86 --self-contained false -o artifacts/publish/win-x86-framework-dependent
```

VS Code bietet dafür die Tasks `build`, `test`, `publish`. Standard-Debugging führt nur `--status` aus.
Die Tests sind ein paketarmes, ausführbares Prüfprogramm: **`dotnet run` verwenden, nicht `dotnet test`**.
Der Testprozess und sein COM-Testclient laufen x86. Die Tests schreiben keine COM-Registry-Einträge.
Sie registrieren nur während ihrer Laufzeit eine eigene Klassenfabrik in der COM-Klassentabelle.

Das komplette Publish-Verzeichnis einschließlich `appsettings.json` und Runtime-Dateien weitergeben,
nicht nur die EXE. Microsoft Office und eine separat installierte .NET-Runtime sind auf dem Ziel nicht nötig.
Für die Registrierung den kompletten Inhalt als Administrator nach
`C:\Program Files (x86)\o365ComWrapper` kopieren. Der Wrapper prüft EXE-/Konfigurations-ACLs und lehnt
beschreibbare oder umgeleitete Installationspfade ab. Das Programm hat kein dauerhaft erhöhtes Manifest.
Build, Publish, normaler Debug-Start und Tests übernehmen keine produktive Registrierung.

## Status und Dateikonvertierung

0.1.30 berücksichtigt sitzungsspezifische TEMP-Verzeichnisse auf Terminalservern. Beim Benutzerlauf
aus Log `20261216_45880_6c51a1103f53460db82b32469c24ffb5_0.jsonl` wurde COM korrekt als Benutzer
aktiviert; Refresh brach an der Eingabepfad-Prüfung ab. Neuer Standard ist `%TEMP%\EMS`.
Für die Standardvorlagen `%TEMP%\EMS` und `%LOCALAPPDATA%\Temp\EMS` werden beide konkreten
EMS-Unterordner im jeweiligen Benutzerkontext zugelassen. Dadurch bleiben bestehende Installationen
mit der alten Vorlage kompatibel. Ein individuell eingestelltes Verzeichnis bleibt ausschließlich
gültig; es wird nicht um TEMP erweitert. Weder der ganze Temp-Ordner noch andere Benutzerprofile
werden freigegeben. Status und Fehlerlog nennen die aufgelösten Pfade; COM.Refresh.Input protokolliert
Quelldatei, erlaubte Verzeichnisse und TEMP. Die genaue Pfadabweichung des Zielbenutzers ist noch zu bestätigen.

0.1.29 startet den automatisch aktivierten COM-Server ohne Konsolenfenster. Der Windows-Apphost
verwendet das GUI-Subsystem; bei -Embedding oder /Embedding wird keine Konsole angelegt oder
angehängt. Es bleibt kein schwarzes Fenster über Calc stehen. Manuelle CLI-/Diagnoseaufrufe hängen
sich an die vorhandene Konsole; umgeleitete Ausgabe bleibt erhalten. Ohne Elternkonsole öffnet
ein manueller Aufruf bei Bedarf eine eigene Konsole. COM.Activation protokolliert consoleAttached.
PowerShell kann GUI-Programme beim interaktiven Direktaufruf asynchron behandeln; für Status und
Exitcode bei Bedarf `.\app\o365ComWrapper.exe --status | Out-Host` verwenden. Die Build-/Prüfskripte
warten auf die aufgerufenen Prozesse. Die installierte EXE muss für den unsichtbaren COM-Start
aktualisiert werden; eine andere CLSID oder Registrierung pro Benutzer ist nicht erforderlich.

0.1.28 erlaubt den Export ausdrücklich auch als Administrator. `--serve --excel` und normale
COM-Aktivierung laufen mit dem vorhandenen Token des aufrufenden Kontos; XLSX und Calc bleiben
in dessen Profil und Sitzung. Kein automatischer Kontowechsel oder zusätzlicher UAC-Aufruf.
Die bisherige Sperre von erhöhtem COM-Start, Konvertierung und Calc-Start ist entfernt.
`Calc.Start` protokolliert jetzt Benutzer-SID, Sitzung und Erhöhungszustand. `--diagnose` bleibt
unabhängig davon ein Diagnosemodus ohne Export; als Administrator benötigt er weiterhin
`--allow-elevated-diagnostics`. Für einen echten Export immer `--serve --excel` verwenden.

0.1.27 verbindet `QueryTable.Refresh` mit dem XLSX-Konverter. Das Log
`20261215_85644_5a57751f164842d49dc2afa69d6856d3_0.jsonl` belegt xlDelimited=1,
OtherDelimiter="|" und 39 Spaltentypen als SAFEARRAY(I4). Danach fordert EMS Refresh an.
Ein erfolgreicher Refresh im normalen Exporthost erstellt eine XLSX und liefert VT_BOOL True;
bei Visible=True und OpenAfterConversion=True wird sie an Calc übergeben. Sonst wartet die
Übergabe auf Visible=True. Mehrfaches Visible=True öffnet denselben Export nicht erneut.
Unterstützt sind lokale UTF-16-LE-.html-Dateien mit BOM im erlaubten Eingabebaum, A1 als Ziel,
Pipe-Trennzeichen, Startzeile 1, doppelte Anführungszeichen und Spaltentypen General=1/Text=2.
General erkennt de-DE-Dezimalzahlen und Daten im Format d.M.yyyy/dd.MM.yyyy; sonst bleibt Text.
Das ist ein begrenzter EMS-Importvertrag, keine vollständige Excel-General-Konvertierung.
Unbekannte Formate/SQL/Zeichensätze und Fehler erzeugen COM-Fehler, keinen vorgetäuschten Erfolg.

**Terminalserver:** Ein Administrator installiert die Dateien einmal unter Program Files (x86)
und registriert einmal in HKLM/Registry32. Exporthost, Umgebungsvariablen, Eingabepfad, Ausgaben,
Logs und Calc gehören jeweils zum angemeldeten EMS-Benutzer und dessen Sitzung. Kein Dienstkonto
und keine HKCU-Registrierung. `%LOCALAPPDATA%` wird zur Laufzeit je Benutzer aufgelöst; bei
sitzungsspezifischen TEMP-Verzeichnissen kann AllowedInputDirectory zentral auf `%TEMP%\\EMS`
gestellt werden, sofern EMS dort exportiert. Keine absoluten Administrator-Profilpfade eintragen.
Ein realer Test mit mehreren Terminalserversitzungen steht noch aus.

Für den nächsten Exporttest in der Sitzung des **EMS-Benutzers, auch Administrator**, alte Diagnosehosts
schließen und aus dem neuen Paket starten:

```powershell
.\app\o365ComWrapper.exe --serve --excel
```

EMS in derselben Sitzung neu starten und exportieren. Der Host meldet den begrenzten Exportpfad
und die Kompatibilitätsversion 16.0. Das installiert/registriert nichts; die vorhandene Registrierung
bleibt Voraussetzung. Automatische COM-Aktivierung der aktualisierten installierten EXE verwendet
denselben Exportpfad. **`--diagnose` bleibt ohne Dateiexport, auch mit Administrator-Opt-in.**

Nachweise: 62 Testfälle, einschließlich echter COM-Prozessgrenze, 39-Spalten-XLSX und Übergabe an
einen Testprozess mit Prüfung von Benutzer-SID und Sitzung. EMS und eine echte Calc-Oberfläche
sind hier weiterhin nicht verfügbar; eine EMS-End-to-End-Abnahme ist damit nicht erfolgt.
Mit `.\scripts\Test-PublishedRefresh.ps1` lässt sich dieser Exportpfad am Self-contained-Paket
prüfen (aktueller Benutzer einschließlich Administrator, gebauter Testclient erforderlich, eigene flüchtige CLSID ohne Registryänderung).

0.1.26 ergänzt `QueryTable.TextFileParseType` als lesbare und schreibbare Diagnoseoption.
Akzeptiert werden 1 (Trennzeichen, Initialwert) und 2 (feste Spaltenbreiten) als 16-/32-Bit-Integer;
der Getter liefert einen 32-Bit-Integer. EMS setzt RefreshPeriod bereits erfolgreich auf 0.
Die Option steuert noch keinen Dateiimport; Refresh und Calc-Start bleiben offen.

Auf Benutzerwunsch ergänzt 0.1.26 außerdem 18 voraussichtliche Einstellungen gemeinsam:
TextFilePromptOnRefresh, TextFilePlatform, TextFileStartRow, TextFileTextQualifier,
TextFileConsecutiveDelimiter, TextFileTabDelimiter, TextFileSemicolonDelimiter,
TextFileCommaDelimiter, TextFileSpaceDelimiter, TextFileOtherDelimiter, TextFileColumnDataTypes,
TextFileFixedColumnWidths, TextFileDecimalSeparator, TextFileThousandsSeparator,
TextFileTrailingMinusNumbers, TextFileVisualLayout, BackgroundQuery und RefreshWithRefreshAll.
Sie unterstützen typisierte Getter/Setter einschließlich COM-Arrays für Spaltentypen und Breiten.
Diese vorsorglichen Optionen sind noch nicht im EMS-Trace nachgewiesen; ihre Diagnose-Initialwerte
stehen in `Com/DiagnosticServer.TextImport.cs`. `Refresh` wird weiterhin nicht als erfolgreicher
Import vorgetäuscht. So kann der nächste Trace mehrere Importparameter in einem Durchlauf zeigen.

0.1.25 ergänzt `QueryTable.RefreshPeriod` als lesbare und schreibbare numerische Diagnoseoption.
Akzeptiert werden Minutenwerte von 0 bis 32767 als 16-/32-Bit-Integer; der Getter liefert einen
32-Bit-Integer. Diagnose-Initialwert ist 0. EMS setzt AdjustColumnWidth bereits erfolgreich auf True.
Es wird kein Timer gestartet; Dateiimport, Refresh und Calc-Start bleiben offen.

0.1.24 ergänzt `QueryTable.AdjustColumnWidth` als lesbaren und schreibbaren Diagnose-Boolean,
initial True und unabhängig von SaveData und den übrigen Optionen. EMS setzt SaveData bereits
erfolgreich auf True. Die neue Option wird nur im Diagnoseobjekt gespeichert; Spaltenbreiten,
Dateiimport, Refresh, Speichern von Arbeitsmappen und Calc-Start bleiben offen.

0.1.23 ergänzt `QueryTable.SaveData` als lesbaren und schreibbaren Diagnose-Boolean,
initial False und unabhängig von SavePassword und den übrigen Optionen. EMS setzt SavePassword
bereits erfolgreich auf False. Die neue Option wird nur im Diagnoseobjekt gespeichert;
Dateiimport, Refresh, Speichern von Arbeitsmappen und Calc-Start bleiben offen.

0.1.22 ergänzt `QueryTable.SavePassword` als lesbaren und schreibbaren Diagnose-Boolean,
initial False und unabhängig von RefreshStyle und den übrigen Optionen. EMS setzt RefreshStyle
bereits erfolgreich auf 0 (Überschreiben). Die neue Option wird nur im Diagnoseobjekt gespeichert
und als Boolean protokolliert. Dateiimport, Refresh und Speichern von Arbeitsmappen bleiben offen.

0.1.21 ergänzt `QueryTable.RefreshStyle` als lesbare und schreibbare numerische Diagnoseeinstellung.
Akzeptiert werden 0 (Überschreiben), 1 (Zellen einfügen/löschen) und 2 (ganze Zeilen einfügen), jeweils
als 16-/32-Bit-Integer. Der Getter liefert einen 32-Bit-Integer; Diagnose-Initialwert ist 1.
EMS setzt RefreshOnFileOpen bereits erfolgreich auf False. Die neue Einstellung verändert noch keine
Zeilen oder Zellen; ihre tatsächliche Anwendung beim Import/Refresh bleibt offen.

0.1.20 ergänzt `QueryTable.RefreshOnFileOpen` als lesbaren und schreibbaren Diagnose-Boolean,
initial False und unabhängig von den übrigen Optionen. EMS setzt PreserveFormatting bereits
erfolgreich auf True. Der neue Wert wird nur gespeichert und protokolliert; er startet keinen
automatischen Refresh. Dateiimport und Calc-Start sind weiterhin offen.

0.1.19 ergänzt `QueryTable.PreserveFormatting` als lesbaren und schreibbaren Diagnose-Boolean,
initial True und unabhängig von den übrigen Importoptionen. EMS setzt FillAdjacentFormulas bereits
erfolgreich auf False. Die neue Einstellung wird nur gespeichert und protokolliert; Formatierungen
werden noch nicht angewendet. Der nächste Zieltest erfasst den tatsächlichen Wert und folgenden Aufruf.

0.1.18 ergänzt `QueryTable.FillAdjacentFormulas` als lesbaren und schreibbaren Diagnose-Boolean,
initial False und unabhängig von FieldNames/RowNumbers. EMS setzt RowNumbers bereits erfolgreich
auf False. Der neue Wert wird nur gespeichert und protokolliert; Formeln werden noch nicht ausgewertet
oder verändert. Der nächste Zieltest erfasst die tatsächliche Einstellung und den folgenden Aufruf.

0.1.17 ergänzt den belegten Namen `QueryTable.RowNumbers` als lesbaren und schreibbaren
Diagnose-Boolean mit Initialwert False. Er wird unabhängig von FieldNames gespeichert und typisiert
protokolliert. EMS setzt FieldNames bereits erfolgreich auf True. Der nächste Zieltest erfasst den
tatsächlichen RowNumbers-Wert und die folgende Importeinstellung. Ein Refresh wird noch nicht ausgeführt.

0.1.16 ergänzt `QueryTable.FieldNames` als lesbaren und schreibbaren Diagnose-Boolean mit
Standardwert True. Die Einstellung wird pro QueryTable gespeichert und als angeforderter Boolean
protokolliert. Ihre Auswirkung auf tatsächlich importierte Spaltenüberschriften ist noch offen,
da weiterhin kein Refresh/Dateiimport ausgeführt wird.

0.1.15 ergänzt den belegten Namen `QueryTable.Name` als lesbare und schreibbare Zeichenfolge.
Jede Diagnoseabfrage erhält einen Standardnamen; ein gesetzter Name wird unverändert zurückgegeben.
Im Diagnosevertrag sind 1–255 Zeichen ohne NUL zulässig; reine Leerzeichen werden abgelehnt.
Das Name-Ereignis protokolliert standardmäßig nur die Länge, den Inhalt ausschließlich bei Werte-Opt-in.
EMS hat den TEXT-Importaufruf zur bekannten HTML-Datei mit Ziel A1 und ohne SQL bereits erfolgreich
ausgeführt; das Diagnoseobjekt hat die Datei dabei weiterhin nicht importiert.

0.1.14 ergänzt den belegten Namen `QueryTables.Add` mit eigener Argumentbindung für Connection,
Destination und optionales Sql. Der Zielbereich muss ein eigenes Range-Objekt auf demselben Blatt sein.
Ein eigenes QueryTable-Diagnoseobjekt hält Sammlung und Zielbereich am Leben. Connection-/SQL-Werte
werden nur gespeichert; es erfolgt kein Datei-, Datenbank- oder Netzwerkzugriff. COM.QueryTables.Add
protokolliert Verbindungsart, bei TEXT den Dateinamen, Zieladresse und `imported=false`.
Der nächste Zieltest erfasst die tatsächliche EMS-Add-Signatur und weitere QueryTable-Member.

0.1.13 ergänzt `Worksheet.QueryTables`, den nächsten nach erfolgreichem Range.Select belegten Namen.
Das eigene QueryTables-Diagnoseobjekt bleibt an sein Worksheet gebunden und hat eine andere
Memberliste als Workbooks. Eine alleinige Collection-Referenz hält Blatt, Workbook und Application
am Leben. Aufrufe auf der Sammlung müssen noch im nächsten EMS-Test erfasst werden; es wird noch
keine Abfrage ausgeführt und keine Datei importiert.

0.1.12 ergänzt den belegten Aufruf `Range.Select`. EMS fordert zuvor erfolgreich `Range("A1")` an.
Select merkt sich die Auswahl nur im Diagnosemodell und protokolliert Adresse und Worksheet.
Es werden keine Zellen verändert und keine Fenster geöffnet. Eine Range auf einem inzwischen
inaktiven Workbook wird abgelehnt. Auswahlzustand wird bei Add und Quit zurückgesetzt.

0.1.11 ergänzt den belegten Zugriff `Application.Range`. Die Diagnose unterstützt rechteckige
A1-Adressen, absolute Zellbezüge, ganze Zeilen/Spalten und einen optionalen zweiten BSTR-Endpunkt.
Ein eigenes Range-Objekt bleibt an das aktive Blatt gebunden; `COM.Range` protokolliert die normalisierte
Adresse. Benannte Bereiche, Vereinigungen, Schnittmengen und als Argument übergebene Range-Objekte
sind noch nicht implementiert. Es werden keine Zellwerte gelesen oder verändert und keine Dateien importiert.

0.1.10 ergänzt `Worksheet.ProtectContents`, den nächsten in zwei EMS-Versuchen belegten Namen.
Das neue Diagnoseblatt ist ungeschützt; die schreibgeschützte Eigenschaft liefert VT_BOOL/False.
Schreibzugriffe und Argumente werden abgelehnt. Inhaltsschutz ändern, Tabellenimport und Calc-Start
sind weiterhin nicht implementiert. Der nächste Zieltest erfasst den folgenden Worksheet-Aufruf.

0.1.9 ergänzt den belegten Zugriff `Application.ActiveSheet`. Nach Workbooks.Add wird ein eigenes
Worksheet-Diagnoseobjekt für die zuletzt angelegte Arbeitsmappe geliefert. Vor dem ersten Add ist das
Ergebnis Nothing. Das Worksheet hält sein Workbook und darüber die Application bis zur Freigabe am Leben.
Blattinhalt, Dateiimport und Calc-Start sind weiterhin offen; der nächste Zieltest erfasst den benötigten
Member auf dem Worksheet.

0.1.8 ergänzt den nun in zwei EMS-Versuchen belegten Member `Workbooks.Add`. Er liefert ein neues,
eigenständiges Workbook-Diagnoseobjekt mit Application-Rückverweis. Ein optionaler Template-Parameter
wird typisiert erfasst; im Diagnosemodus wird dabei keine Datei importiert. Das Ereignis
`COM.Workbooks.Add` kennzeichnet dies mit `templateImported=false`. Die tatsächlich von EMS übergebenen
Argumenttypen und danach angefragten Workbook-Member müssen im nächsten Zieltest erfasst werden.

0.1.7 ergänzt `Workbooks` als eigenes IDispatch-Diagnoseobjekt und `Quit` als Diagnosebereinigung.
`Workbooks.Application` verweist auf die zugehörige Application; das Kind hält seinen Elternzustand
bis zur Freigabe am Leben. Quit markiert nur diese Application samt Kindern als beendet; andere
Diagnoseobjekte bleiben nutzbar und der Host folgt weiterhin seiner Referenz-/Leerlaufregel.
Open/OpenText und Tabellenimport sind weiterhin offen. Der nächste EMS-Test mit Versionsvorgabe
16.0 erfasst den tatsächlich auf Workbooks benötigten Member.

0.1.6 ergänzt den durch EMS-Log und Fehlerbild (Zeile 81 in `of_connecttoexcel`) belegten Namen
`Visible`. Im Diagnoseserver kann dieser Boolean gelesen und geschrieben werden. Der Zustand wird
pro COM-Objekt gespeichert und als `COM.Visible` protokolliert. Es wird dabei kein Fenster geöffnet.
Der nächste Zieltest verwendet weiterhin `--diagnostic-excel-version 16.0`, um die folgenden Member
zu erfassen. Tabellenimport und Calc-Start über COM sind weiterhin nicht implementiert.

0.1.5 ergänzt einen expliziten manuellen Test der vermuteten EMS-Versionsprüfung:

```powershell
.\app\o365ComWrapper.exe --diagnose --excel --allow-elevated-diagnostics --diagnostic-excel-version 16.0
```

Nur in diesem Diagnoseaufruf liefert `Version` den Testwert `16.0`. Ohne Parameter bleibt es bei der
Wrapper-Version. Automatische COM-Aktivierung akzeptiert den Parameter nicht. Aktivierungslog und Konsole
kennzeichnen die Vorgabe. Dieser Test implementiert keine zusätzlichen Excel-Methoden und startet Calc nicht;
er soll zeigen, ob EMS nach einem anderen Versionswert weitere COM-Aufrufe sendet.

0.1.4 ergänzt die im echten EMS-Log als nächste fehlende Eigenschaft belegte `Version`.
Sie liefert die tatsächliche Wrapper-Version als schreibgeschützten BSTR. Ob EMS diesen Wert
für Versionsvergleiche verwendet, ist noch unbekannt; eine Excel-Versionskompatibilität ist nicht abgenommen.

0.1.3 unterstützt den durch EMS-Fehler 36 in `of_connecttoexcel`, Zeile 72 belegten Zugriff
auf `Application`. Die schreibgeschützte Eigenschaft liefert dasselbe IDispatch-Objekt zurück.
Weitere Namen und nicht unterstützte Aufrufe liefern weiterhin COM-Fehler und werden protokolliert.
Dies implementiert noch keinen Tabellenexport über COM.

0.1.2 ergänzt für die EMS-Erkennung `Excel.Application\CurVer` und `Excel.Application.16\CLSID`
mit vollständigem Backup/Restore. Vor dem Wechsel eine aktive 0.1.0/0.1.1-Excel-Testregistrierung
mit ihrer bisherigen Backup-ID wiederherstellen; anschließend neu registrieren. Die frühere
Backup-Datei bleibt unverändert. Siehe [Umstieg](Install/README.md#umstieg-von-011-auf-012).

Manuelle Diagnose bleibt jetzt zehn Minuten ohne aktive Objekte bereit. Mit
`--diagnose --idle-timeout-seconds 1200` lässt sich das Fenster ausdrücklich einstellen (1–3600 Sekunden).
Heartbeat und Shutdown protokollieren Clientzähler und Beendigungsgrund.

```powershell
.\o365ComWrapper.exe --status
.\o365ComWrapper.exe --validate-settings
.\o365ComWrapper.exe --convert "$env:LOCALAPPDATA\Temp\EMS\Suchliste Arbeitsaufträge_15.12.2026_Administrator.html" --no-open
.\o365ComWrapper.exe --convert "$env:LOCALAPPDATA\Temp\EMS\Suchliste Arbeitsaufträge_15.12.2026_Administrator.html" --open
```

Ohne Argumente erscheint der Status. Nur bei interaktiver Eingabe wird bei fehlender eigener Registrierung
deren Installation angeboten; eine Excel-Übernahme erfolgt dabei nicht. `--status` prüft HKCU/HKLM,
jeweils Registry32/Registry64, ohne UAC. Registry32 ist das Schreibziel; die vier Ansichten werden
getrennt angezeigt. HKCU der jeweiligen Benutzeridentität kann HKLM übersteuern.

Der Konverter akzeptiert ausschließlich lokale `.html`-Dateien unter `AllowedInputDirectory`, keine UNC-,
ADS- oder Reparse-Pfade. Er erwartet UTF-16 LE mit BOM und Pipe-Trennung, nicht echtes HTML.
Während Prüfung und Schreiben bleibt die Quelle exklusiv lesend geöffnet. Dateisperren werden bis zum
Timeout erneut versucht; die Quelldatei bleibt unverändert. Dies setzt voraus, dass EMS die vollständige
Datei vor dem COM-Aufruf schließt, wie in der Todo beschrieben. Es wird keine globale „neueste Datei“ gesucht.

Eine leere Endspalte wird nur entfernt, wenn **jede** Zeile mit einem Trennzeichen endet und das zusätzliche
Feld leer ist. Andere leere Nutzspalten bleiben erhalten. Standardmäßig werden alle Zellen als Text erzeugt,
einschließlich `=`, `+`, `-`, `@`, führender Nullen, Leerzeichen und mehrzeiliger Inhalte. XML-ungültige Zeichen,
zu lange Zellen oder inkonsistente Feldzahlen führen zu einem Fehler mit Zeilenangabe.
Der Konverter schreibt ZIP/XML nach SpreadsheetML und prüft das Ergebnis in Tests mit dem Open XML SDK.
Die Ausgabe wird über eine temporäre Datei atomar fertiggestellt; GUID-Namen verhindern Kollisionen.

`--open` erzwingt den Calc-Start, `--no-open` unterbindet ihn. Ohne beide Schalter gilt `OpenAfterConversion`.
Calc startet mit separaten Argumenten im Benutzerkontext. Ein fehlgeschlagener Start lässt die fertige XLSX
erhalten und meldet ihren Pfad. Ein erfolgreicher Prozessstart beweist noch keine korrekte Anzeige in Calc.
Ein erhöhter Prozess startet Calc nicht. Der Wrapper beendet niemals vorhandene Calc-Prozesse.

## Diagnose und kontrollierte Testinstallation

Zuerst ohne Registry-Installation in zwei Standardbenutzer-Terminals derselben Sitzung testen:

```powershell
# Terminal 1: eigene Diagnose-CLSID, keine Registry-Schreibzugriffe
.\o365ComWrapper.exe --diagnose
# Terminal 2, innerhalb von 10 Minuten:
.\o365ComWrapper.exe --probe
```

Für einen bewusst als Administrator ausgeführten Test kann ab Version 0.1.1 der Diagnoseserver manuell
mit `--diagnose --allow-elevated-diagnostics` gestartet werden. Der zweite Prozess verwendet weiterhin
`--probe`; beide Konsolen müssen im selben Benutzer-/Sitzungskontext laufen. Der Schalter startet keine
UAC-Erhöhung und gilt nur für den manuell gestarteten Diagnosestub mit Aufrufprotokollierung. Er erzeugt
keine Tabellen, startet kein Calc und ist bei `-Embedding`, Registrierung oder Konvertierung nicht zulässig.
Der bisherige Build 0.1.0 kennt diesen Schalter nicht; das neue Release vollständig neu bauen und kopieren.

`--probe` prüft Aktivierung und IDispatch über eine Prozessgrenze, einschließlich der Fehlerantworten für
unbekannte Namen und DISPIDs. Es ist kein EMS-Abnahmetest. Embedding und der Diagnose-Standardmodus
verweigern erhöhte Ausführung; nur der ausdrückliche manuelle Diagnoseschalter erlaubt den Administrator-Test.
Die STA-Message-Pump bleibt aktiv; nach Freigabe aller Objekte und Server-Locks endet der Prozess nach einer
Leerlauffrist. Pro Aktivierung gibt es ein eigenes COM-Objekt, keine globale aktive Arbeitsmappe.

Nur auf einem isolierten Testsystem kann anschließend installiert werden:

```powershell
# Eigene Produktidentität, keine Excel-Übernahme:
.\o365ComWrapper.exe --register
# Als Standardbenutzer, nach der Installation:
.\o365ComWrapper.exe --probe

# Bewusste Excel-Testübernahme; erfordert beide Schalter und geprüftes Backup:
.\o365ComWrapper.exe --register --excel --takeover-existing
.\o365ComWrapper.exe --probe --excel
```

`--register`, `--unregister`, `--restore` fordern bei Bedarf UAC an. Abbruch ergibt Exitcode 3, bevor ein
Schreibvorgang erfolgt. Registry-Übernahmen wurden während der Entwicklung nicht ausgeführt.
Beim UAC-Start wird die ursprüngliche Benutzer-SID intern weitergegeben. Bei einem Kontowechsel wird dessen
bereits geladenes Profil über HKEY_USERS ausschließlich lesend geprüft. Ein nicht geladenes Profil blockiert
die Registrierung; es wird nicht automatisch geladen oder verändert. Auch Overrides des erhöhten Kontos
werden geprüft. Status weiterhin als tatsächlicher EMS-Benutzer erfassen; andere Terminalserver-Sitzungen
separat prüfen. HKCU-Overrides, InprocServer32 und bekannte TreatAs-/AppID-Aktivierungsumleitungen blockieren
die Übernahme. Die automatisierten Tests simulieren UAC-Abbruch/Weitergabe, keinen realen Kontowechsel.

Backups liegen unter `%ProgramData%\o365ComWrapper\Backups`, administrative Logs separat daneben unter `Logs`.
Vor der ersten Änderung wird eine neue Backupdatei exklusiv angelegt, auf Datenträger geflusht und erneut
mit SHA-256-Prüfung eingelesen. Sie enthält Originalwerte samt nativen Typen/Rohbytes, ursprünglich fehlende
Schlüssel, Zielwerte, ID, UTC-Zeit, Version, Rechner, Scope, View und EXE-Pfad. Prüfsumme plus administrative
ACL schützen gegen Beschädigung und unprivilegierte Manipulation; die Prüfsumme ist keine Signatur.
Bestehende Registry-ACLs werden nicht geändert. Es werden nur einzelne Werte geändert, keine Office-Bäume gesichert/gelöscht.
Der Statusmarker verweist immer auf das erste Originalbackup. Wiederholte Registrierung desselben unveränderten
EXE-Pfads ist idempotent. Für einen Pfadwechsel zuerst mit der bisherigen Installation wiederherstellen.
Zusätzlich wird vor der ersten Registry-Mutation ein dauerhaftes `.active-<ziel>.json`-Journal geschrieben.
Es hält die Originalbackup-ID auch bei einem Prozessabbruch vor dem Besitzer-Marker fest. Eine unvollständige
Installation oder ein Wrapper-Pfad ohne verifizierbaren Originalzustand wird nicht als neues Original gesichert.
Zuerst die gemeldete Backup-ID mit `--restore` prüfen/wiederherstellen. Das Journal wird nach erfolgreichem
Restore und Audit entfernt; die Originalbackupdatei bleibt bestehen.

Nach Registrierung prüft ein separater x86-Prozess mit `--resolve-registration [--excel]` die effektive
Zuordnung. Dieser Client liest nur Registry-Werte und aktiviert keinen Export im erhöhten Kontext.
Ein Prüfungsfehler führt zum Rollback. Die tatsächliche COM-Aktivierung weiterhin als Standardbenutzer mit
`--probe` durchführen.

```powershell
.\o365ComWrapper.exe --unregister          # eigene Diagnose-Registrierung mit Original-Restore
.\o365ComWrapper.exe --unregister --excel  # eigene Excel-Testübernahme mit Original-Restore
.\o365ComWrapper.exe --restore <backup-id>
```

Unregister prüft EXE-Pfad, Besitzerkennung und sämtliche Zielwerte. Restore prüft vorab alle Werte auf
Fremdänderungen und akzeptiert bereits wiederhergestellte Werte bei einem Wiederholungsversuch.
Neue Schlüssel werden nur gelöscht, wenn sie leer sind. Bei später hinzugekommenen fremden Werten/Unterbäumen
bleiben diese erhalten und der Vorgang meldet den Konflikt. Das Originalbackup bleibt als Audit bestehen.
Bei Konflikten mit dem gemeldeten Schlüssel und der Backup-ID den Originalzustand administrativ vergleichen;
keine pauschale Registry-Löschung durchführen. Teilfehler beim Installieren werden zurückgerollt;
unvollständiges Rollback wird ausdrücklich mit Backup-ID gemeldet.
Ein exklusives Lockfile serialisiert administrative Wrapper-Vorgänge auch über Sitzungsgrenzen.
Gleichzeitige fremde administrative Registry-Eingriffe sind kein unterstütztes Wartungsszenario;
die nativen Wert-/Leerschlüsselprüfungen und anschließenden Schreibzugriffe sind keine globale Registry-Transaktion.

## Konfiguration

`appsettings.json` liegt neben der EXE. Unbekannte Eigenschaften, ungültige Limits und unsichere
Registrierungsoptionen werden vor Mutationen abgelehnt. Relative Pfade beziehen sich auf das EXE-Verzeichnis;
Umgebungsvariablen werden in der ausführenden Benutzeridentität expandiert. Ausgabe und Benutzerlogs
werden erst im jeweiligen Vorgang aufgelöst. Die Maschinenkonfiguration muss administrativ geschützt bleiben.

| Parameter | Bedeutung |
|---|---|
| Registration.Scope / RegistryView | In dieser Version ausschließlich `LocalMachine` / `Registry32` |
| Registration.BackupDirectory | Fest auf `%ProgramData%\o365ComWrapper\Backups` begrenzt |
| Registration.RequireBackup | Muss `true` sein, auch ohne vorhandenes Office |
| Conversion.AllowedInputDirectory | Erlaubter lokaler Eingabebaum |
| Conversion.Delimiter / Encoding / Culture | Fest `\|`, `utf-16`, `de-DE` |
| Conversion.AllColumnsAsText | Standard `true`; keine automatische Typ-/Formelerkennung |
| Conversion.ColumnTypes | Explizite 1-basierte Spaltennummern als JSON-Schlüssel, Werte `Text`, `Decimal`, `Date` |
| Conversion.OutputDirectory | Ausgabeordner des Benutzers |
| Conversion.ReadinessTimeoutSeconds | Wartezeit bei Dateisperren, 1–300 Sekunden |
| Conversion.MaxInputBytes | Maximale Quelldateigröße, 2 Byte bis 1 GiB; Standard 50 MiB |
| Conversion.Header | Erste Zeile ist Kopfzeile, fett und von Typregeln ausgenommen |
| Conversion.AutoFilter / FreezeFirstRow | Filter bzw. fixierte erste Zeile, nur mit Header |
| Conversion.MaxColumnWidth | Obergrenze 5–255, Standard 60 |
| LibreOffice.ExecutablePath | Bevorzugte `soffice.exe`; danach bekannte Program-Files-Pfade |
| LibreOffice.OpenAfterConversion | Automatisch öffnen; CLI kann mit `--no-open` überschreiben |
| Logging.Level | `Information` oder `Debug`; Pflicht-Diagnoseereignisse werden bei beiden protokolliert |
| Logging.Directory | Benutzerlogordner; administrative Logs verwenden immer ProgramData |
| Logging.RetentionDays / MaxFileSizeMB | 1–365 Tage / 1–100 MiB je Logsegment |
| Logging.IncludeCellValues | Standard `false`; `true` erlaubt rohe COM-Argumentwerte im Invoke-Log |

Beispiel für explizite Typen: `"AllColumnsAsText": false, "ColumnTypes": { "7": "Decimal", "12": "Date" }`.
Nicht genannte Spalten bleiben Text. Datumsformate: `dd.MM.yyyy` bzw. `d.M.yyyy`, ab 01.03.1900.
Dezimalzahlen werden nach de-DE gelesen. Typisierte numerische Zellen unterliegen der Zahlenpräzision
der Tabellenkalkulation; Kennungen und präzisionskritische Werte sollten Text bleiben.

## Logs und Diagnosepaket

Bei einem Konvertierungsfehler wird die bereits geöffnete EMS-Quelldatei unverändert als
`failed-input_<Zeit>_<Prozess>_<Korrelation>_<ID>.html` im Benutzerlogordner gesichert.
Das Ereignis `Conversion.FailedInput.Saved` nennt Originalpfad, Sicherungspfad und Fehler.
Dies gilt für COM-Export und CLI-Konvertierung, auch beim Überschreiten von `MaxInputBytes`.
Nicht zugelassene, fehlende oder nicht lesbare Eingaben können nicht gesichert werden.
Scheitert die Sicherung, wird `Conversion.FailedInput.Failed` protokolliert; der ursprüngliche
Importfehler bleibt erhalten. Die Quelldatei wird nicht verändert oder gelöscht.
Die Sicherungen enthalten vollständige Exportdaten, unabhängig von `IncludeCellValues`,
und werden wie die Protokolle nach `Logging.RetentionDays` beim nächsten Logeintrag entfernt
(standardmäßig 14 Tage). `MaxFileSizeMB` begrenzt nur JSONL-Dateien, nicht die Sicherungen.
Diagnosepakete mit `--include-logs` enthalten weiterhin nur die JSONL-Protokolle;
Quelldateisicherungen bei Bedarf separat weitergeben.

JSONL-Dateien enthalten Zeit mit UTC-Offset, Version, PID, Sitzung, Korrelations-ID, Ereignis und Ergebnis.
Pro Prozess/Lauf eigene Dateien, begrenzte Segmente und zeitliche Aufbewahrung; keine gemeinsamen Logdateien
zwischen Prozessen. Zellwerte werden beim Konvertieren nicht geloggt. Methodennamen, Dateipfade, Benutzernamen
in Pfaden sowie Registry-Befunde können enthalten sein. `IncludeCellValues=true` kann vertrauliche
EMS-Aufrufargumente erfassen und sollte nur bewusst im isolierten Diagnoseversuch gesetzt werden.
QI-Protokolle zeigen die Schnittstellenanfragen, die beim Server tatsächlich ankommen; Proxy-Caches und
vorgeschaltete Windows-Komponenten können Anfragen abfangen. Es gibt keine Garantie für ein vollständiges Client-Trace.

```powershell
.\o365ComWrapper.exe --diagnostic-package .\diagnose.zip
.\o365ComWrapper.exe --diagnostic-package .\diagnose-mit-logs.zip --include-logs
```

Pakete enthalten nur validierte Konfiguration und Registry-Status, auf Wunsch die aktuellen Benutzerlogs.
Keine Quelldateien oder XLSX werden automatisch aufgenommen. Einstellungen haben keine Passwort-/Tokenfelder.
Die Pfade können personenbezogene Angaben enthalten; ein Paket mit aktivierten Argumentlogs entsprechend behandeln.
Administrative Logs werden nicht automatisch in Benutzerpakete übernommen.

| Exitcode | Bedeutung |
|---|---|
| 0 | Angeforderter Vorgang erfolgreich; kein Nachweis einer EMS-Kompatibilität |
| 2 | Konfiguration oder CLI-Argumente ungültig |
| 3 | Rechte-/Installationsschutzfehler oder UAC-Abbruch |
| 4 | Registry-/Eigentümerkonflikt |
| 5 | Backup-, Restore-, Audit- oder Registry-Schreibfehler |
| 6 | Konvertierung oder Calc-Start fehlgeschlagen; vorhandene Ausgabe beachten |
| 7 | COM-Diagnose/Aktivierung fehlgeschlagen |
| 8 | Diagnosepaket fehlgeschlagen |

Die nächste notwendige Arbeit ist ein Diagnoseexport mit der echten EMS-Anwendung auf einem isolierten
System ohne Office. Aus dessen erster Interface-/Methodenanforderung wird der nächste konkrete COM-Vertrag
abgeleitet. Erst nach schrittweiser Umsetzung der gemessenen Sequenz und erfolgreichem Calc-Test ist eine
Abnahme als EMS-Wrapper möglich.
